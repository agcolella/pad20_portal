import hashlib
import uuid
from datetime import datetime, timezone
from typing import Any, Dict, List, Literal, Optional
from sqlalchemy.exc import IntegrityError

import magic
from fastapi import APIRouter, Depends, File, Form, HTTPException, Request, UploadFile
from pydantic import BaseModel
from sqlalchemy import select, text
from sqlalchemy.ext.asyncio import AsyncSession

from app import build_pdfa, canonicalize_jcs
from auth.rbac import require_roles
from config import get_settings
from db.models import IstanzaAllegato, IstanzaCertificazione, Organizzazione, OutboxEvent
from db.session import get_db
from pcp_anac import validate_pcp_tests
from services.anagrafica_lookup import lookup_organizzazione
from services.firma_digitale import verify_digital_signature
from services.pcp_verifier import verifica_schede_pcp_su_pdnd
from services.protocollo_josh import josh_service
from services.storage_s3 import storage_service
from fastapi.responses import Response
import json
from services.signature_verifier import verify_digital_signature

router = APIRouter(prefix="/api/dichiarante", tags=["Portale Dichiarante"])
settings = get_settings()

ALLOWED_MIMES_BY_CATEGORY = {
    "ISTANZA_FIRMATA": {"application/pdf", "application/pkcs7-mime"},
    "DELEGA_FIRMA": {"application/pdf", "application/pkcs7-mime"},
    "EVIDENZA_REQUISITO": {
        "application/pdf",
        "application/pkcs7-mime",
        "application/json",  # <-- aggiungi questa riga
        "text/csv",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    },
    "LOG_PCP": {
        "application/json",  # <-- verifica che ci sia anche qui
        "text/csv",
        "application/pdf",
    },
}

SIGNATURE_REQUIRED_CATEGORIES = {"ISTANZA_FIRMATA", "DELEGA_FIRMA"}


class CreateBozzaRequest(BaseModel):
    organizzazione_id: uuid.UUID
    tipologia: Literal["DICHIARAZIONE_PIATTAFORMA", "NUOVO_COMPONENTE", "AGGIORNAMENTO_COMPONENTE", "RINNOVO"]
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2"
    platform_name: str
    platform_version: str
    declarant_role: str
    checklist_items: List[Dict[str, Any]] = []
    pcp_tests: List[Dict[str, Any]] = []

class SottomettiPayload(BaseModel):
    checklist_items: Optional[List[Dict[str, Any]]] = None
    pcp_tests: Optional[List[Dict[str, Any]]] = None

@router.get("/anagrafica/lookup")
async def api_lookup_anagrafica(
    cf_piva: str,
    session: dict = Depends(require_roles("DICHIARANTE", "ISTRUTTORE_TECNICO")),
):
    return await lookup_organizzazione(cf_piva)


@router.post("/istanze")
async def crea_bozza_istanza(
    body: CreateBozzaRequest,
    session: dict = Depends(require_roles("DICHIARANTE")),
    db: AsyncSession = Depends(get_db),
):
    if str(body.organizzazione_id) not in session.get("organizzazione_ids", []) and "ADMIN_SISTEMA" not in session["roles"]:
        raise HTTPException(status_code=403, detail="Organizzazione non associata all'utente autenticato.")

    now = datetime.now(timezone.utc)
    proto = f"PAD-{now.year}-{uuid.uuid4().hex[:6].upper()}"
    summary = validate_pcp_tests(body.pcp_tests, rules_version=body.rules_version) if body.pcp_tests else {}

    istanza = IstanzaCertificazione(
        protocol_number=proto,
        tipologia=body.tipologia,
        rules_version=body.rules_version,
        stato="BOZZA",
        organizzazione_id=body.organizzazione_id,
        platform_name=body.platform_name,
        platform_version=body.platform_version,
        declarant_cf=session["fiscal_code"],
        declarant_full_name=f"{session.get('given_name', '')} {session.get('family_name', '')}".strip(),
        declarant_role=body.declarant_role,
        checklist_items=body.checklist_items,
        pcp_tests=body.pcp_tests,
        pcp_validation_summary=summary,
    )
    db.add(istanza)
    await db.commit()
    await db.refresh(istanza)
    return {"istanza_id": str(istanza.id), "protocol_number": istanza.protocol_number, "stato": istanza.stato}


@router.post("/istanze/{istanza_id}/allegati")
async def upload_allegato_su_portale(
    istanza_id: uuid.UUID,
    categoria: Literal["LOG_PCP", "EVIDENZA_REQUISITO", "ISTANZA_FIRMATA", "DELEGA_FIRMA"] = Form(...),
    file: UploadFile = File(...),
    session: dict = Depends(require_roles("DICHIARANTE")),
    db: AsyncSession = Depends(get_db),
):
    """
    UNICO punto di acquisizione dei file.
    Valida MIME reale, calcola SHA-256, verifica firma CAdES/PAdES e CF firmatario,
    salva su Object Storage S3/R2. Nessun allegato verrà letto da PEC/protocollo.
    """
    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza:
        raise HTTPException(status_code=404, detail="Istanza non trovata.")
    if str(istanza.organizzazione_id) not in session.get("organizzazione_ids", []):
        raise HTTPException(status_code=403, detail="Accesso negato all'istanza.")
    if istanza.stato not in ("BOZZA", "IN_INTEGRAZIONE"):
        raise HTTPException(
            status_code=409,
            detail=f"Non è possibile caricare allegati nello stato attuale ({istanza.stato}). Richiama prima l'istanza per integrazione.",
        )
    raw_bytes = await file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Il file caricato è vuoto.")

    detected_mime = magic.from_buffer(raw_bytes[:2048], mime=True)
    filename_lower = (file.filename or "").lower()

    # Normalizza text/plain -> application/json solo per file .json sintatticamente validi
    if detected_mime == "text/plain" and filename_lower.endswith(".json"):
        try:
            json.loads(raw_bytes.decode("utf-8"))
            detected_mime = "application/json"
        except Exception:
            pass

    # Normalizza application/octet-stream -> application/pkcs7-mime per file firmati CAdES (.p7m)
    if detected_mime in ("application/octet-stream", "application/pkcs7-mime") and filename_lower.endswith(".p7m"):
        detected_mime = "application/pkcs7-mime"

    if detected_mime not in ALLOWED_MIMES_BY_CATEGORY[categoria]:
        raise HTTPException(
            status_code=422,
            detail=f"Tipo file reale ({detected_mime}) non consentito per {categoria}.",
        )

    # Calcolo SHA-256 e controllo duplicato prima della verifica/upload
    file_sha256 = hashlib.sha256(raw_bytes).hexdigest()
    existing_res = await db.execute(
        select(IstanzaAllegato).where(
            IstanzaAllegato.istanza_id == istanza.id,
            IstanzaAllegato.sha256 == file_sha256,
        )
    )
    if existing_res.scalar_one_or_none():
        raise HTTPException(
            status_code=409,
            detail="Questo file identico (stesso SHA-256) è già stato caricato per questa istanza.",
        )

    sig_required = categoria in ("ISTANZA_FIRMATA", "DELEGA_FIRMA")
    sig_res = None

    if sig_required or detected_mime in ("application/pdf", "application/pkcs7-mime", "application/xml", "text/xml"):
        sig_res = await verify_digital_signature(raw_bytes, file.filename or "", detected_mime)

    # Se la firma è obbligatoria (art. 65 CAD), blocca l'upload se non è valida
    if sig_required and (not sig_res or not sig_res.valid):
        detail_msg = "; ".join(sig_res.errors) if (sig_res and sig_res.errors) else "Firma digitale non valida o assente."
        raise HTTPException(
            status_code=422,
            detail=f"Verifica firma fallita (art. 65 CAD): {detail_msg}",
        )

    # Verifica che il firmatario coincida con l'utente SPID/CIE o con il Legale Rappresentante dell'ente
    if sig_res and sig_res.valid and sig_res.signer_cf:
        org_res = await db.execute(select(Organizzazione).where(Organizzazione.id == istanza.organizzazione_id))
        org = org_res.scalar_one()
        allowed_signers = {
            session["fiscal_code"].upper(),
            (org.cf_rappresentante_legale or "").upper(),
        }
        if sig_res.signer_cf.upper() not in allowed_signers:
            raise HTTPException(
                status_code=422,
                detail=f"Il Codice Fiscale del firmatario ({sig_res.signer_cf}) non corrisponde al dichiarante o al legale rappresentante.",
            )

    # Percorso su Cloudflare R2 organizzato per Organizzazione Associata
    s3_key = f"organizzazioni/{istanza.organizzazione_id}/istanze/{istanza.id}/{file_sha256}_{file.filename}"
    await storage_service.put_bytes(s3_key, raw_bytes, detected_mime)

    plain_s3_key = None
    if sig_res and sig_res.plain_bytes and sig_res.plain_bytes != raw_bytes:
        plain_s3_key = f"organizzazioni/{istanza.organizzazione_id}/istanze/{istanza.id}/plain_{file_sha256}.pdf"
        await storage_service.put_bytes(plain_s3_key, sig_res.plain_bytes, "application/pdf")

    allegato = IstanzaAllegato(
        istanza_id=istanza.id,
        categoria=categoria,
        original_filename=file.filename or "allegato",
        detected_mime=detected_mime,
        size_bytes=len(raw_bytes),
        sha256=file_sha256,
        s3_key=s3_key,
        plain_s3_key=plain_s3_key,
        signature_required=sig_required,
        signature_format=sig_res.signature_format if sig_res else None,
        signature_valid=sig_res.valid if sig_res else False,
        signer_cf=sig_res.signer_cf if sig_res else None,
        signer_cn=sig_res.signer_cn if sig_res else None,
        signature_details=sig_res.raw_details if sig_res else None,
        uploaded_by_cf=session["fiscal_code"],
        revisione=istanza.revisione or 1,
    )
    db.add(allegato)
    try:
        await db.commit()
    except IntegrityError:
        await db.rollback()
        raise HTTPException(
            status_code=409,
            detail="Questo file identico (stesso SHA-256) è già stato caricato per questa istanza.",
        )
    await db.refresh(allegato)

    return {
        "allegato_id": str(allegato.id),
        "categoria": allegato.categoria,
        "filename": allegato.original_filename,
        "sha256": allegato.sha256,
        "s3_key": allegato.s3_key,
        "signature_format": allegato.signature_format,
        "signature_valid": allegato.signature_valid,
        "signer_cf": allegato.signer_cf,
        "trusted_ca": bool(sig_res.trusted_ca) if sig_res else False,
        "revocation_checked": bool(sig_res.revocation_checked) if sig_res else False,
        "warnings": sig_res.warnings if sig_res else [],
    }
@router.post("/istanze/{istanza_id}/verifica-pdnd")
async def precheck_pdnd_dichiarante(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("DICHIARANTE", "ISTRUTTORE_TECNICO")),
    db: AsyncSession = Depends(get_db),
):
    """Permette al Dichiarante di verificare in anticipo l'esito dei test su PDND-ANAC."""
    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza:
        raise HTTPException(status_code=404, detail="Istanza non trovata.")

    esito_live = await verifica_schede_pcp_su_pdnd(istanza.pcp_tests, session["fiscal_code"])
    istanza.pdnd_live_verification = esito_live
    await db.commit()
    return esito_live


@router.post("/istanze/{istanza_id}/sottometti")
async def sottometti_istanza_definitiva(
    istanza_id: uuid.UUID,
    payload: Optional[SottomettiPayload] = None,
    session: dict = Depends(require_roles("DICHIARANTE")),
    db: AsyncSession = Depends(get_db),
):
    """
    Consolida l'istanza, genera il PDF/A-2b riepilogativo con gli hash di tutti gli allegati
    caricati sul portale e protocolla direttamente su Josh (senza allegati PEC).
    """
    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza:
        raise HTTPException(status_code=404, detail="Istanza non trovata.")

    # 1. Verifica che l'istanza sia in stato sottomettibile (BOZZA o IN_INTEGRAZIONE)
    if istanza.stato not in ("BOZZA", "IN_INTEGRAZIONE"):
        raise HTTPException(
            status_code=409,
            detail=f"Impossibile sottomettere l'istanza nello stato attuale ({istanza.stato}). Richiama prima l'istanza per integrazione.",
        )

    rev = istanza.revisione or 1
    is_ripresentazione = rev > 1

    # Aggiorna checklist e test PCP se inviati dal frontend in fase di sottomissione
    if payload is not None:
        if payload.checklist_items is not None:
            istanza.checklist_items = payload.checklist_items
        if payload.pcp_tests is not None:
            istanza.pcp_tests = payload.pcp_tests
        await db.flush()

    # Verifica che ogni requisito con compliance_status = "NO" abbia una motivazione
    missing_motivations = []
    for item in (istanza.checklist_items or []):
        status = str(item.get("compliance_status", "")).strip().upper()
        if status == "NO":
            motivo = (
                item.get("motivazione")
                or item.get("reason")
                or item.get("note")
                or ""
            ).strip()
            if not motivo:
                missing_motivations.append(
                    f"{item.get('certification_class', '?')} / {item.get('requirement_id', '?')}"
                )

    if missing_motivations:
        raise HTTPException(
            status_code=422,
            detail={
                "message": "Specificare obbligatoriamente il motivo (campo 'motivazione' o 'note') per i requisiti con compliance_status='NO'.",
                "requisiti_senza_motivazione": missing_motivations,
            },
        )

    pcp_summary = validate_pcp_tests(istanza.pcp_tests, rules_version=istanza.rules_version)
    pcp_ok = pcp_summary.get("valid_syntax") is True and pcp_summary.get("all_areas_certifiable") is True
    if not pcp_ok:
        raise HTTPException(
            status_code=422,
            detail={
                "message": "Validazione regole PCP ANAC non superata.",
                "summary": pcp_summary,
            },
        )

    res_all = await db.execute(select(IstanzaAllegato).where(IstanzaAllegato.istanza_id == istanza.id))
    allegati = res_all.scalars().all()
    if not any(a.categoria == "ISTANZA_FIRMATA" and a.signature_valid for a in allegati):
        raise HTTPException(
            status_code=422,
            detail="Caricare sul portale l'istanza firmata digitalmente (CAdES o PAdES) prima dell'invio.",
        )

    org_res = await db.execute(select(Organizzazione).where(Organizzazione.id == istanza.organizzazione_id))
    org = org_res.scalar_one()

    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    manifest = {
        "protocol_number": istanza.protocol_number,
        "revisione": rev,
        "rules_version": istanza.rules_version,
        "platform_name": istanza.platform_name,
        "platform_version": istanza.platform_version,
        "items": istanza.checklist_items,
        "pcp_tests": istanza.pcp_tests,
        "allegati_portale": [
            {
                "categoria": a.categoria,
                "filename": a.original_filename,
                "sha256": a.sha256,
                "signature_format": a.signature_format,
                "signer_cf": a.signer_cf,
                "revisione": getattr(a, "revisione", 1),
            }
            for a in allegati
        ],
    }
    payload_sha256 = hashlib.sha256(canonicalize_jcs(manifest)).hexdigest()

    pdfa_bytes = build_pdfa(
        meta={
            "submission_id": str(istanza.id),
            "protocol_number": istanza.protocol_number,
            "revisione": rev,
            "rules_version": istanza.rules_version,
            "platform_name": istanza.platform_name,
            "platform_version": istanza.platform_version,
            "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
            "pcp_sheets_count": len(istanza.pcp_tests),
            "status": "RESUBMITTED_PORTAL_ONLY_FILES" if is_ripresentazione else "SUBMITTED_PORTAL_ONLY_FILES",
        },
        declarant={
            "subject": {"fiscal_code": istanza.declarant_cf, "role": istanza.declarant_role},
            "organization": {"legal_name": org.denominazione, "vat_or_tax_code": org.codice_fiscale_piva, "pec": org.pec},
        },
        payload=manifest,
        payload_sha256=payload_sha256,
        submitted_at=now_iso,
    )
    pdfa_sha256 = hashlib.sha256(pdfa_bytes).hexdigest()

    # 2. Chiave su Cloudflare R2 organizzata per Organizzazione Associata
    pdfa_s3_key = f"organizzazioni/{istanza.organizzazione_id}/istanze/{istanza.id}/manifest_rev{rev}_{pdfa_sha256}.pdf"
    await storage_service.put_bytes(pdfa_s3_key, pdfa_bytes, "application/pdf")

    # 3. Versamento diretto su Protocollo Josh (nuova protocollazione ad ogni sottomissione/revisione)
    if settings.josh_direct_registration:
        allegati_con_bytes = []
        for a in allegati:
            b = await storage_service.get_bytes(a.s3_key)
            allegati_con_bytes.append({"original_filename": a.original_filename, "bytes": b})

        josh_res = await josh_service.registra_istanza_da_portale(
            istanza_meta={
                "protocol_number": istanza.protocol_number,
                "revisione": rev,
                "platform_name": istanza.platform_name,
                "legal_name": org.denominazione,
                "pec": org.pec,
            },
            pdfa_bytes=pdfa_bytes,
            allegati_portale=allegati_con_bytes,
        )
        istanza.josh_id_documento = josh_res["id_documento"]
        istanza.josh_numero_protocollo = josh_res["numero_protocollo"]
        istanza.josh_data_protocollo = datetime.now(timezone.utc)
        istanza.stato = "PROTOCOLLATA"
    else:
        istanza.stato = "SOTTOMESSA"

    istanza.payload_sha256 = payload_sha256
    istanza.pdfa_sha256 = pdfa_sha256
    istanza.pdfa_s3_key = pdfa_s3_key
    istanza.pcp_validation_summary = pcp_summary
    istanza.submitted_at = datetime.now(timezone.utc)

    # 4. Traccia visibile in istanze_messaggi per il Back Office
    if is_ripresentazione:
        prot_info = istanza.josh_numero_protocollo or "in attesa di protocollazione"
        testo_msg = (
            f"[NUOVA SOTTOMISSIONE] Istanza ripresentata (revisione {rev}). "
            f"Nuovo protocollo Josh: {prot_info}."
        )
        await db.execute(
            text("""
                INSERT INTO istanze_messaggi (istanza_id, mittente_cf, mittente_ruolo, testo)
                VALUES (:iid, :cf, 'DICHIARANTE', :testo)
            """),
            {
                "iid": str(istanza.id),
                "cf": session["fiscal_code"],
                "testo": testo_msg,
            },
        )

    await db.commit()
    return {
        "istanza_id": str(istanza.id),
        "protocol_number": istanza.protocol_number,
        "revisione": rev,
        "is_ripresentazione": is_ripresentazione,
        "stato": istanza.stato,
        "josh_numero_protocollo": istanza.josh_numero_protocollo,
        "payload_sha256": payload_sha256,
        "pdfa_sha256": pdfa_sha256,
        "note": "Tutti gli allegati sono stati acquisiti e sigillati sul portale. Non inviare file via PEC.",
    }


@router.get("/istanze/{istanza_id}/manifest.json")
async def download_manifest_json(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("DICHIARANTE", "ISTRUTTORE_TECNICO", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza:
        raise HTTPException(status_code=404, detail="Istanza non trovata.")

    res_all = await db.execute(select(IstanzaAllegato).where(IstanzaAllegato.istanza_id == istanza.id))
    allegati = res_all.scalars().all()

    manifest = {
        "protocol_number": istanza.protocol_number,
        "rules_version": istanza.rules_version,
        "platform_name": istanza.platform_name,
        "platform_version": istanza.platform_version,
        "items": istanza.checklist_items,
        "pcp_tests": istanza.pcp_tests,
        "allegati_portale": [
            {
                "categoria": a.categoria,
                "filename": a.original_filename,
                "sha256": a.sha256,
                "signature_format": a.signature_format,
                "signer_cf": a.signer_cf,
            }
            for a in allegati
        ],
    }

    payload_sha256 = istanza.payload_sha256 or hashlib.sha256(canonicalize_jcs(manifest)).hexdigest()

    verification_bundle = {
        "submission_metadata": {
            "submission_id": str(istanza.id),
            "protocol_number": istanza.protocol_number,
            "rules_version": istanza.rules_version,
            "platform_name": istanza.platform_name,
            "platform_version": istanza.platform_version,
            "status": istanza.stato,
        },
        "declarant_context": {
            "subject": {
                "fiscal_code": istanza.declarant_cf,
                "role": istanza.declarant_role,
            },
        },
        "checklist_payload": manifest,
        "integrity_and_audit": {
            "submission_id": str(istanza.id),
            "protocol_number": istanza.protocol_number,
            "hash_algorithm": "SHA-256",
            "canonicalization": "RFC8785-JCS",
            "payload_sha256": payload_sha256,
            "generated_pdfa_sha256": istanza.pdfa_sha256,
            "pdfa_sha256": istanza.pdfa_sha256,
            "submitted_at": istanza.submitted_at.isoformat() if istanza.submitted_at else None,
        },
    }

    return Response(
        content=canonicalize_jcs(verification_bundle),
        media_type="application/json",
        headers={"Content-Disposition": f'attachment; filename="manifest_{istanza.protocol_number}.json"'},
    )

@router.get("/istanze/{istanza_id}/pdfa")
async def download_pdfa_riepilogo(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("DICHIARANTE", "ISTRUTTORE_TECNICO", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza or not istanza.pdfa_s3_key:
        raise HTTPException(status_code=404, detail="Riepilogo PDF/A-2b non ancora generato.")

    pdfa_bytes = await storage_service.get_bytes(istanza.pdfa_s3_key)
    return Response(
        content=pdfa_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="riepilogo_{istanza.protocol_number}.pdf"'},
    )

@router.get("/istanze")
async def lista_mie_istanze(
    session: dict = Depends(require_roles("DICHIARANTE")),
    db: AsyncSession = Depends(get_db),
):
    org_ids = session.get("organizzazione_ids") or []
    stmt = (
        select(IstanzaCertificazione)
        .where(
            (IstanzaCertificazione.declarant_cf == session["fiscal_code"])
            | (IstanzaCertificazione.organizzazione_id.in_([uuid.UUID(o) for o in org_ids]))
        )
        .order_by(IstanzaCertificazione.created_at.desc())
    )
    res = await db.execute(stmt)
    istanze = res.scalars().all()
    return [
        {
            "id": str(i.id),
            "protocol_number": i.protocol_number,
            "josh_numero_protocollo": i.josh_numero_protocollo,
            "platform_name": i.platform_name,
            "platform_version": i.platform_version,
            "rules_version": i.rules_version,
            "stato": i.stato,
            "note_istruttoria": getattr(i, "note_istruttoria", None),
            "submitted_at": i.submitted_at.isoformat() if i.submitted_at else None,
            "updated_at": i.updated_at.isoformat() if getattr(i, "updated_at", None) else None,
        }
        for i in istanze
    ]

from pydantic import BaseModel
from sqlalchemy import text

class MessaggioPayload(BaseModel):
    testo: str

@router.post("/istanze/{istanza_id}/richiama")
async def richiama_istanza_per_integrazione(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("DICHIARANTE")),
    db: AsyncSession = Depends(get_db),
):
    """Riporta un'istanza già presentata in stato BOZZA per caricare nuovi documenti e ripresentarla."""
    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza:
        raise HTTPException(status_code=404, detail="Istanza non trovata.")
    if str(istanza.organizzazione_id) not in session.get("organizzazione_ids", []):
        raise HTTPException(status_code=403, detail="Accesso negato all'istanza.")

    stati_richiamabili = {"SOTTOMESSA", "PROTOCOLLATA", "IN_ISTRUTTORIA"}
    if istanza.stato not in stati_richiamabili:
        raise HTTPException(
            status_code=409,
            detail=f"Impossibile richiamare l'istanza nello stato attuale ({istanza.stato}).",
        )

    now = datetime.now(timezone.utc)
    vecchio_stato = istanza.stato
    vecchio_josh_protocollo = istanza.josh_numero_protocollo

    # Archivia il protocollo Josh precedente nello storico (se presente)
    if vecchio_josh_protocollo or istanza.josh_id_documento:
        storico = list(istanza.storico_protocolli or [])
        storico.append({
            "revisione": istanza.revisione or 1,
            "stato_precedente": vecchio_stato,
            "josh_id_documento": istanza.josh_id_documento,
            "josh_numero_protocollo": vecchio_josh_protocollo,
            "josh_data_protocollo": istanza.josh_data_protocollo.isoformat() if istanza.josh_data_protocollo else None,
            "submitted_at": istanza.submitted_at.isoformat() if istanza.submitted_at else None,
            "richiamata_at": now.isoformat(),
            "richiamata_da_cf": session["fiscal_code"],
        })
        istanza.storico_protocolli = storico

    # Non toccare istanza.protocol_number (NOT NULL / UNIQUE)
    istanza.josh_id_documento = None
    istanza.josh_numero_protocollo = None
    istanza.josh_data_protocollo = None

    istanza.stato = "BOZZA"
    istanza.revisione = (istanza.revisione or 1) + 1
    istanza.recalled_at = now

    # Registra traccia nella chat/audit condivisa tra Dichiarante e Back Office
    nota_richiamo = (
        f"[RICHIAMO ISTANZA] L'istanza {istanza.protocol_number} è stata richiamata dal dichiarante "
        f"dallo stato {vecchio_stato} (protocollo Josh precedente: {vecchio_josh_protocollo or 'N/D'}) "
        f"per caricamento nuovi documenti (revisione {istanza.revisione}). "
        f"Dovrà essere nuovamente sottomessa e protocollata."
    )
    await db.execute(
        text("""
            INSERT INTO istanze_messaggi (istanza_id, mittente_cf, mittente_ruolo, testo)
            VALUES (:iid, :cf, 'DICHIARANTE', :testo)
        """),
        {
            "iid": str(istanza.id),
            "cf": session["fiscal_code"],
            "testo": nota_richiamo,
        },
    )

    await db.commit()
    await db.refresh(istanza)

    return {
        "istanza_id": str(istanza.id),
        "protocol_number": istanza.protocol_number,
        "stato": istanza.stato,
        "revisione": istanza.revisione,
        "protocollo_precedente": vecchio_josh_protocollo,
        "message": "Istanza richiamata con successo. Ora puoi caricare nuovi documenti e procedere a una nuova sottomissione e protocollazione.",
    }
@router.get("/istanze/{istanza_id}/messaggi")
async def lista_messaggi_istanza(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("DICHIARANTE", "ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO", "ADMIN_SISTEMA")),
    db: AsyncSession = Depends(get_db),
):
    res = await db.execute(
        text("""
            SELECT id, mittente_cf, mittente_ruolo, testo, created_at
            FROM istanze_messaggi
            WHERE istanza_id = :iid
            ORDER BY created_at ASC
        """),
        {"iid": str(istanza_id)},
    )
    rows = res.mappings().all()
    return [
        {
            "id": str(r["id"]),
            "mittente_cf": r["mittente_cf"],
            "mittente_ruolo": r["mittente_ruolo"],
            "testo": r["testo"],
            "created_at": r["created_at"].isoformat() if r["created_at"] else "",
        }
        for r in rows
    ]
@router.post("/istanze/{istanza_id}/messaggi")
async def invia_messaggio_istanza(
    istanza_id: uuid.UUID,
    payload: MessaggioPayload,
    session: dict = Depends(require_roles("DICHIARANTE", "ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO", "ADMIN_SISTEMA")),
    db: AsyncSession = Depends(get_db),
):
    testo_pulito = (payload.testo or "").strip()
    if not testo_pulito:
        raise HTTPException(status_code=422, detail="Il messaggio non può essere vuoto.")

    //roles = session.get("roles") or []
    //is_bo = any(r in roles for r in ["ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO", "ADMIN_SISTEMA"])
    //mittente_ruolo = "BACKOFFICE_AGID" if is_bo else "DICHIARANTE"
    mittente_ruolo = "DICHIARANTE"
    await db.execute(
        text("""
            INSERT INTO istanze_messaggi (istanza_id, mittente_cf, mittente_ruolo, testo)
            VALUES (:iid, :cf, :ruolo, :testo)
        """),
        {
            "iid": str(istanza_id),
            "cf": session["fiscal_code"],
            "ruolo": mittente_ruolo,
            "testo": testo_pulito,
        },
    )
    await db.commit()
    return {"status": "sent", "mittente_ruolo": mittente_ruolo}