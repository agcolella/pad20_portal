import logging
import uuid
from datetime import datetime, timedelta, timezone

from sqlalchemy import and_, select

from db.models import IstanzaCertificazione, OutboxEvent
from db.session import AsyncSessionLocal
from workers.broker import broker

logger = logging.getLogger("pad.workers.scadenze")

ALERT_DAYS_THRESHOLDS = (60, 30, 15)


@broker.task(schedule=[{"cron": "0 7 * * *"}])
async def check_scadenze_certificazioni() -> dict:
    """
    Job giornaliero schedulato alle 07:00 UTC:
    1. Individua le certificazioni attive (OK_REQ3) in scadenza a 60, 30 e 15 giorni.
    2. Genera automaticamente una bozza di istanza di RINNOVO precompilata (a 60 giorni).
    3. Accoda nell'Outbox la notifica PEC certificata al Titolare/Gestore.
    """
    now = datetime.now(timezone.utc)
    today = now.date()
    target_dates = {today + timedelta(days=d): d for d in ALERT_DAYS_THRESHOLDS}

    summary = {"checked": 0, "alerts_queued": 0, "renewal_drafts_created": 0}

    async with AsyncSessionLocal() as db:
        stmt = select(IstanzaCertificazione).where(
            and_(
                IstanzaCertificazione.stato == "OK_REQ3",
                IstanzaCertificazione.data_scadenza_certificazione.is_not(None),
            )
        )
        res = await db.execute(stmt)
        active_certs = res.scalars().all()
        summary["checked"] = len(active_certs)

        for cert in active_certs:
            exp_date = cert.data_scadenza_certificazione.date()
            if exp_date not in target_dates:
                continue

            days_left = target_dates[exp_date]

            # Evita duplicati se il job viene rieseguito nello stesso giorno
            existing_alert = await db.execute(
                select(OutboxEvent).where(
                    OutboxEvent.aggregate_id == cert.id,
                    OutboxEvent.event_type == "PEC_NOTIFY",
                    OutboxEvent.payload["scadenza"].astext == exp_date.isoformat(),
                    OutboxEvent.payload["days_left"].astext == str(days_left),
                )
            )
            if existing_alert.scalar_one_or_none():
                continue

            # Alla prima soglia (60 gg) predispone in automatico la bozza di rinnovo sul portale
            renewal_protocol = None
            if days_left == 60:
                renewal_protocol = f"PAD-RIN-{now.year}-{uuid.uuid4().hex[:6].upper()}"
                bozza_rinnovo = IstanzaCertificazione(
                    protocol_number=renewal_protocol,
                    tipologia="RINNOVO",
                    rules_version=cert.rules_version,
                    stato="BOZZA",
                    organizzazione_id=cert.organizzazione_id,
                    platform_name=cert.platform_name,
                    platform_version=cert.platform_version,
                    component_uuid_anac=cert.component_uuid_anac,
                    declarant_cf=cert.declarant_cf,
                    declarant_full_name=cert.declarant_full_name,
                    declarant_role=cert.declarant_role,
                    checklist_items=cert.checklist_items,
                    pcp_tests=cert.pcp_tests,
                    pcp_validation_summary=cert.pcp_validation_summary,
                )
                db.add(bozza_rinnovo)
                summary["renewal_drafts_created"] += 1

            db.add(
                OutboxEvent(
                    aggregate_id=cert.id,
                    event_type="PEC_NOTIFY",
                    payload={
                        "istanza_id": str(cert.id),
                        "esito": "PREAVVISO_SCADENZA",
                        "scadenza": exp_date.isoformat(),
                        "days_left": days_left,
                        "renewal_protocol": renewal_protocol,
                    },
                )
            )
            summary["alerts_queued"] += 1

        await db.commit()

    logger.info("Job scadenze completato: %s", summary)
    return summary