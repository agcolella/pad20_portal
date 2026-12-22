import uuid
from datetime import datetime, timedelta, timezone
from typing import Literal, Optional

from fastapi import APIRouter, Depends, HTTPException, Response
from pydantic import BaseModel
from sqlalchemy import select, text
from sqlalchemy.ext.asyncio import AsyncSession

from auth.rbac import require_roles
from db.models import IstanzaAllegato, IstanzaCertificazione, Organizzazione, OutboxEvent
from db.session import get_db
from services.pcp_verifier import verifica_schede_pcp_su_pdnd
from services.storage_s3 import storage_service
from botocore.exceptions import ClientError

router = APIRouter(prefix="/api/istruttoria", tags=["Back-Office Istruttoria AgID"])


class EsitoIstruttoriaRequest(BaseModel):
    esito: Literal["OK_REQ2", "OK_REQ3", "RIFIUTATA"]
    note: str
    durata_mesi_certificazione: int = 12

class NuovoMessaggioRequest(BaseModel):
    testo: str
    oggetto: str = "Comunicazione Istruttoria PAD"


@router.get("/istanze/{istanza_id}/messaggi")
async def lista_messaggi_istruttoria(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    """Restituisce lo storico dei messaggi/comunicazioni PEC relativi all'istanza."""
    res = await db.execute(
        select(OutboxEvent)
        .where(
            OutboxEvent.aggregate_id == istanza_id,
            OutboxEvent.event_type == "PEC_NOTIFY",
        )
        .order_by(OutboxEvent.id.desc())
    )
    eventi = res.scalars().all()
    return [
        {
            "id": str(e.id),
            "oggetto": (e.payload or {}).get("oggetto", "Notifica / Esito"),
            "testo": (e.payload or {}).get("testo") or (e.payload or {}).get("note", ""),
            "mittente": (e.payload or {}).get("mittente", "Sistema"),
            "created_at": e.created_at.isoformat() if getattr(e, "created_at", None) else None,
        }
        for e in eventi
    ]


@router.get("/istanze/{istanza_id}/messaggi")
async def lista_messaggi_istruttoria(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO", "ADMIN_SISTEMA")),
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
            "oggetto": "Back-Office AgID" if r["mittente_ruolo"] == "BACKOFFICE_AGID" else "Dichiarante",
            "mittente": r["mittente_cf"],
            "mittente_cf": r["mittente_cf"],
            "mittente_ruolo": r["mittente_ruolo"],
            "testo": r["testo"],
            "created_at": r["created_at"].isoformat() if r["created_at"] else "",
        }
        for r in rows
    ]


@router.post("/istanze/{istanza_id}/messaggi")
async def invia_messaggio_istruttoria(
    istanza_id: uuid.UUID,
    body: NuovoMessaggioRequest,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO", "ADMIN_SISTEMA")),
    db: AsyncSession = Depends(get_db),
):
    testo = (body.testo or "").strip()
    if not testo:
        raise HTTPException(status_code=400, detail="Il testo del messaggio non può essere vuoto.")

    # 1. Salva nella tabella condivisa della chat bidirezionale
    await db.execute(
        text("""
            INSERT INTO istanze_messaggi (istanza_id, mittente_cf, mittente_ruolo, testo)
            VALUES (:iid, :cf, 'BACKOFFICE_AGID', :testo)
        """),
        {
            "iid": str(istanza_id),
            "cf": session["fiscal_code"],
            "testo": testo,
        },
    )

    # 2. (Opzionale) Accoda anche la notifica PEC su OutboxEvent
    evento = OutboxEvent(
        aggregate_id=istanza_id,
        event_type="PEC_NOTIFY",
        payload={
            "istanza_id": str(istanza_id),
            "oggetto": (body.oggetto or "Comunicazione Istruttoria PAD").strip(),
            "testo": testo,
            "mittente_ruolo": "BACKOFFICE_AGID",
            "mittente_cf": session["fiscal_code"],
        },
    )
    db.add(evento)

    await db.commit()
    return {"status": "sent", "mittente_ruolo": "BACKOFFICE_AGID"}

@router.get("/istanze")
async def lista_istanze_istruttoria(
    stato: Optional[str] = None,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    stmt = select(IstanzaCertificazione).order_by(IstanzaCertificazione.created_at.desc())
    if stato:
        stmt = stmt.where(IstanzaCertificazione.stato == stato)
    res = await db.execute(stmt)
    return [
        {
            "id": str(i.id),
            "protocol_number": i.protocol_number,
            "josh_numero_protocollo": i.josh_numero_protocollo,
            "tipologia": i.tipologia,
            "rules_version": i.rules_version,
            "platform_name": i.platform_name,
            "stato": i.stato,
            "submitted_at": i.submitted_at.isoformat() if i.submitted_at else None,
        }
        for i in res.scalars().all()
    ]


@router.get("/istanze/{istanza_id}/allegati")
async def lista_allegati_istruttoria(
    istanza_id: uuid.UUID,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    """Restituisce l'elenco degli allegati dell'istanza con i link di download diretto da Object Storage."""
    res = await db.execute(
        select(IstanzaAllegato)
        .where(IstanzaAllegato.istanza_id == istanza_id)
        .order_by(IstanzaAllegato.id.asc())
    )
    allegati = res.scalars().all()
    return [
        {
            "id": str(a.id),
            "categoria": a.categoria,
            "filename": a.original_filename,
            "mime": a.detected_mime,
            "size_bytes": a.size_bytes,
            "sha256": a.sha256,
            "signature_format": a.signature_format,
            "signature_valid": a.signature_valid,
            "signer_cf": a.signer_cf,
            "download_url": f"/api/istruttoria/istanze/{istanza_id}/allegati/{a.id}/download",
            "download_plain_url": (
                f"/api/istruttoria/istanze/{istanza_id}/allegati/{a.id}/download?plain=true"
                if a.plain_s3_key else None
            ),
        }
        for a in allegati
    ]


@router.get("/istanze/{istanza_id}/allegati/{allegato_id}/download")
async def download_allegato_portale(
    istanza_id: uuid.UUID,
    allegato_id: uuid.UUID,
    plain: bool = False,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "PROTOCOLLISTA", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    """Scarica direttamente dall'Object Storage del portale (mai dal protocollo/PEC)."""
    res = await db.execute(
        select(IstanzaAllegato).where(
            IstanzaAllegato.id == allegato_id,
            IstanzaAllegato.istanza_id == istanza_id,
        )
    )
    all_obj = res.scalar_one_or_none()
    if not all_obj:
        raise HTTPException(status_code=404, detail="Allegato non trovato.")

    use_plain = plain and bool(all_obj.plain_s3_key)
    key = all_obj.plain_s3_key if use_plain else all_obj.s3_key
    try:
        data = await storage_service.get_bytes(key)
    except FileNotFoundError:
        raise HTTPException(
            status_code=404,
            detail="File non presente nello storage (possibile riavvio del container con storage locale effimero).",
        )
    except ClientError as e:
        error_code = e.response.get("Error", {}).get("Code")
        if error_code == "NoSuchKey":
            raise HTTPException(
                status_code=404,
                detail="File non trovato nel bucket Cloudflare R2 (probabilmente caricato prima della configurazione R2).",
            )
        raise HTTPException(status_code=500, detail=f"Errore storage S3/R2: {error_code}")    
    media_type = "application/octet-stream" if use_plain else (all_obj.detected_mime or "application/octet-stream")

    if use_plain:
        filename = all_obj.original_filename.removesuffix(".p7m")
        if not filename.lower().endswith(".pdf"):
            filename = f"{filename}.pdf"
        filename = f"plain_{filename}"
    else:
        filename = all_obj.original_filename

    return Response(
        content=data,
        media_type=media_type,
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "X-Content-SHA256": all_obj.sha256 or "",
        },
    )

@router.post("/istanze/{istanza_id}/esito")
async def registra_esito_istruttoria(
    istanza_id: uuid.UUID,
    body: EsitoIstruttoriaRequest,
    session: dict = Depends(require_roles("ISTRUTTORE_TECNICO", "DIRIGENTE_FIRMATARIO")),
    db: AsyncSession = Depends(get_db),
):
    if body.esito in {"OK_REQ3", "RIFIUTATA"} and "DIRIGENTE_FIRMATARIO" not in session["roles"] and "ADMIN_SISTEMA" not in session["roles"]:
        raise HTTPException(status_code=403, detail="Solo un Dirigente Firmatario può emettere il provvedimento finale OK_REQ3 o RIFIUTATA.")

    res = await db.execute(select(IstanzaCertificazione).where(IstanzaCertificazione.id == istanza_id))
    istanza = res.scalar_one_or_none()
    if not istanza:
        raise HTTPException(status_code=404, detail="Istanza non trovata.")

    now = datetime.now(timezone.utc)
    istanza.stato = body.esito
    istanza.note_istruttoria = body.note

    if body.esito == "OK_REQ3":
        istanza.data_inizio_certificazione = now
        istanza.data_scadenza_certificazione = now + timedelta(days=30 * body.durata_mesi_certificazione)

    # Accoda evento Outbox per Sync ANAC real-time su PDND + Invio PEC certificata via Josh
    db.add(
        OutboxEvent(
            aggregate_id=istanza.id,
            event_type="ANAC_SYNC",
            payload={"istanza_id": str(istanza.id), "esito": body.esito},
        )
    )
    db.add(
        OutboxEvent(
            aggregate_id=istanza.id,
            event_type="PEC_NOTIFY",
            payload={"istanza_id": str(istanza.id), "esito": body.esito, "note": body.note},
        )
    )

    await db.commit()
    return {"istanza_id": str(istanza.id), "nuovo_stato": istanza.stato, "outbox_queued": True}