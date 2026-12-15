import logging
import uuid
from datetime import datetime, timedelta, timezone
from typing import Any, Dict

import httpx
from sqlalchemy import or_, select

from app import build_pdfa, canonicalize_jcs, compute_sha256
from config import get_settings
from db.models import IstanzaCertificazione, Organizzazione, OutboxEvent
from db.session import AsyncSessionLocal
from services.pdnd_client import pdnd_client
from services.protocollo_josh import josh_service
from workers.broker import broker

logger = logging.getLogger("pad.workers.tasks")
settings = get_settings()

MAX_OUTBOX_RETRIES = 5


def compute_anac_uuid_v5(cf_ente: str, tipo_entita: str, local_id: str) -> str:
    """
    Genera l'identificativo deterministico UUIDv5 retrocompatibile con il Registro ANAC.
    """
    namespace = uuid.UUID(settings.anac_uuid_namespace)
    seed = f"{cf_ente.strip().upper()}_{tipo_entita.strip().lower()}_{local_id.strip()}"
    return str(uuid.uuid5(namespace, seed))


def _build_provvedimento_pdfa(istanza: IstanzaCertificazione, org: Organizzazione, esito: str, note: str) -> bytes:
    """Genera il provvedimento formale in PDF/A-2b da allegare alla PEC di esito istruttoria."""
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    payload = {
        "protocol_number": istanza.protocol_number,
        "rules_version": istanza.rules_version,
        "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
        "items": [
            {
                "certification_class": "CLASSE_3",
                "requirement_id": f"ESITO-{esito}",
                "section": "Provvedimento Istruttorio AgID",
                "description": f"Esito istruttoria istanza {istanza.protocol_number} ({istanza.tipologia})",
                "compliance_status": "SI" if esito in {"OK_REQ2", "OK_REQ3"} else "NO",
                "justification": note or "Esito positivo delle verifiche documentali e tecniche.",
                "evidence_references": [],
            }
        ],
        "pcp_tests": [],
    }
    payload_sha256 = compute_sha256(canonicalize_jcs(payload))
    return build_pdfa(
        meta={
            "submission_id": str(istanza.id),
            "protocol_number": f"PROV-{istanza.protocol_number}",
            "rules_version": istanza.rules_version,
            "platform_name": istanza.platform_name,
            "platform_version": istanza.platform_version,
            "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
            "pcp_sheets_count": 0,
            "status": f"PROVVEDIMENTO_{esito}",
        },
        declarant={
            "identity_provider": "AgID Internal IAM",
            "auth_session": {
                "protocol": "OIDC",
                "issuer": settings.agid_login_issuer,
                "eid_scheme": "AgID Back-Office",
                "origin_idp": "AGID",
                "assertion_id": f"prov-{uuid.uuid4()}",
                "acr": "https://www.spid.gov.it/SpidL2",
                "auth_instant": now_iso,
            },
            "subject": {
                "fiscal_code": istanza.declarant_cf,
                "given_name": "Istruttoria",
                "family_name": "AgID",
                "role": "DIRIGENTE_FIRMATARIO",
            },
            "organization": {
                "legal_name": org.denominazione,
                "vat_or_tax_code": org.codice_fiscale_piva,
                "pec": org.pec,
            },
        },
        payload=payload,
        payload_sha256=payload_sha256,
        submitted_at=now_iso,
    )


async def _handle_anac_sync(istanza: IstanzaCertificazione, org: Organizzazione, event_payload: Dict[str, Any]) -> None:
    """Trasmette in tempo reale ad ANAC tramite PDND gli aggiornamenti di stato (OK_REQ2, OK_REQ3, RIFIUTATA)."""
    component_uuid = istanza.component_uuid_anac or compute_anac_uuid_v5(
        org.codice_fiscale_piva, "componente", str(istanza.id)
    )
    if not istanza.component_uuid_anac:
        istanza.component_uuid_anac = component_uuid

    if not settings.anac_registro_sync_url:
        logger.info("ANAC_SYNC simulato (URL non configurato) per istanza %s -> %s", istanza.protocol_number, istanza.stato)
        return

    voucher = await pdnd_client.get_voucher(settings.pdnd_purpose_id_anac_sync)
    sync_body = {
        "uuidComponente": component_uuid,
        "codiceFiscaleEnte": org.codice_fiscale_piva,
        "denominazioneEnte": org.denominazione,
        "codiceIPA": org.codice_ipa,
        "nomePiattaforma": istanza.platform_name,
        "versionePiattaforma": istanza.platform_version,
        "regimeTecnico": istanza.rules_version,
        "statoCertificazione": istanza.stato,
        "numeroProtocolloAgID": istanza.josh_numero_protocollo or istanza.protocol_number,
        "dataInizioCertificazione": (
            istanza.data_inizio_certificazione.isoformat() if istanza.data_inizio_certificazione else None
        ),
        "dataScadenzaCertificazione": (
            istanza.data_scadenza_certificazione.isoformat() if istanza.data_scadenza_certificazione else None
        ),
        "manifestSha256": istanza.payload_sha256,
    }
    headers = pdnd_client.build_modi_audit_headers(voucher, sync_body, "AGID_ANAC_SYNC_WORKER")

    async with httpx.AsyncClient(timeout=25.0) as client:
        resp = await client.post(
            f"{settings.anac_registro_sync_url.rstrip('/')}/certificazioni",
            json=sync_body,
            headers=headers,
        )
        resp.raise_for_status()


async def _handle_pec_notify(istanza: IstanzaCertificazione, org: Organizzazione, event_payload: Dict[str, Any]) -> None:
    """Protocolla in uscita su Josh e invia la PEC certificata al Titolare/Gestore."""
    esito = event_payload.get("esito", istanza.stato)
    note = event_payload.get("note", istanza.note_istruttoria or "")
    prov_pdf = _build_provvedimento_pdfa(istanza, org, esito, note)

    if esito == "PREAVVISO_SCADENZA":
        scadenza_str = event_payload.get("scadenza", "")
        oggetto = f"Preavviso scadenza certificazione PAD [{istanza.platform_name}] - Scadenza {scadenza_str}"
        corpo_html = (
            f"<p>Gentile {org.denominazione},</p>"
            f"<p>si informa che la certificazione relativa a <b>{istanza.platform_name} v.{istanza.platform_version}</b> "
            f"(Pratica {istanza.protocol_number}) scadrà il giorno <b>{scadenza_str}</b>.</p>"
            f"<p>Sul Portale PAD è già disponibile la bozza precompilata per avviare l'istanza di rinnovo.</p>"
        )
    else:
        oggetto = f"Esito istruttoria certificazione PAD [{istanza.protocol_number}] - Stato: {esito}"
        corpo_html = (
            f"<p>Gentile {org.denominazione},</p>"
            f"<p>l'istruttoria relativa all'istanza <b>{istanza.protocol_number}</b> si è conclusa con esito: "
            f"<b>{esito}</b>.</p><p>Note istruttorie: {note}</p>"
        )

    await josh_service.invia_pec_esito_istruttoria(
        numero_protocollo_ingresso=istanza.josh_numero_protocollo or istanza.protocol_number,
        destinatario_pec=org.pec,
        oggetto=oggetto,
        corpo_html=corpo_html,
        provvedimento_pdf=prov_pdf,
    )


@broker.task(schedule=[{"cron": "*/1 * * * *"}])
async def process_outbox_events() -> Dict[str, int]:
    """
    Worker principale Outbox: elabora in tempo reale gli eventi accodati (ANAC_SYNC, PEC_NOTIFY)
    applicando exponential backoff in caso di indisponibilità temporanea dei servizi esterni.
    """
    now = datetime.now(timezone.utc)
    stats = {"processed": 0, "retried": 0, "failed": 0}

    async with AsyncSessionLocal() as db:
        stmt = (
            select(OutboxEvent)
            .where(
                OutboxEvent.status == "PENDING",
                or_(OutboxEvent.next_retry_at.is_(None), OutboxEvent.next_retry_at <= now),
            )
            .order_by(OutboxEvent.created_at.asc())
            .limit(50)
        )
        res = await db.execute(stmt)
        events = res.scalars().all()

        for ev in events:
            try:
                ist_res = await db.execute(
                    select(IstanzaCertificazione).where(IstanzaCertificazione.id == ev.aggregate_id)
                )
                istanza = ist_res.scalar_one_or_none()
                if not istanza:
                    ev.status = "FAILED"
                    ev.last_error = f"Istanza {ev.aggregate_id} non trovata."
                    stats["failed"] += 1
                    continue

                org_res = await db.execute(
                    select(Organizzazione).where(Organizzazione.id == istanza.organizzazione_id)
                )
                org = org_res.scalar_one()

                if ev.event_type == "ANAC_SYNC":
                    await _handle_anac_sync(istanza, org, ev.payload)
                elif ev.event_type == "PEC_NOTIFY":
                    await _handle_pec_notify(istanza, org, ev.payload)
                else:
                    raise ValueError(f"Tipo evento Outbox non gestito: {ev.event_type}")

                ev.status = "DONE"
                ev.processed_at = datetime.now(timezone.utc)
                ev.last_error = None
                stats["processed"] += 1

            except Exception as exc:
                ev.retry_count += 1
                ev.last_error = str(exc)
                if ev.retry_count >= MAX_OUTBOX_RETRIES:
                    ev.status = "FAILED"
                    stats["failed"] += 1
                    logger.error("Evento Outbox %s fallito definitivamente dopo %d tentativi: %s", ev.id, ev.retry_count, exc)
                else:
                    backoff_minutes = 2 ** ev.retry_count
                    ev.next_retry_at = datetime.now(timezone.utc) + timedelta(minutes=backoff_minutes)
                    stats["retried"] += 1
                    logger.warning("Evento Outbox %s rinviato di %d min: %s", ev.id, backoff_minutes, exc)

        await db.commit()

    return stats