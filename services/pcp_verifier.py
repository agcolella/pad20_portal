from typing import Any, Dict, List
import httpx

from config import get_settings
from services.pdnd_client import pdnd_client

settings = get_settings()

SCHEDE_PIANIFICAZIONE = {
    "PL1_1", "PL1_2", "PL1_3", "PL1_4", "PL1_5", "PL1_6", "PL1_7", "PL1_8", "PL1_9",
    "P1_15_1", "PL2_1", "PL2_2", "PL2_3", "PL2_7", "PL2_8", "PL2_9", "P7_3",
}


async def verifica_schede_pcp_su_pdnd(
    pcp_rows: List[Dict[str, Any]],
    actor_cf: str,
) -> Dict[str, Any]:
    """
    Interroga gli e-service PDND-ANAC per verificare gli esiti delle operazioni
    (PI_CONF per pianificazione, AP_CONF e SC_CONF per appalto/aggiudicazione).
    """
    voucher = await pdnd_client.get_voucher(settings.pdnd_purpose_id_pcp)
    risultati: List[Dict[str, Any]] = []

    async with httpx.AsyncClient(timeout=20.0) as client:
        for row in pcp_rows:
            scheda = row.get("scheda", "")
            id_appalto = row.get("id_appalto", "")
            is_pianificazione = scheda in SCHEDE_PIANIFICAZIONE
            operazione = "PI_CONF" if is_pianificazione else "AP_CONF"

            if not settings.anac_pcp_base_url:
                risultati.append({
                    "scheda": scheda,
                    "id_appalto": id_appalto,
                    "operazione": operazione,
                    "esito_pdnd": "VERIFIED_STAGING",
                    "dettaglio": "Endpoint PDND non configurato (modalità simulazione)",
                })
                continue

            query_param = {"idPianificazione": id_appalto} if is_pianificazione else {"idAppalto": id_appalto}
            headers = pdnd_client.build_modi_audit_headers(voucher, query_param, actor_cf)
            r = await client.get(
                f"{settings.anac_pcp_base_url.rstrip('/')}/esito-operazione",
                params={"tipoOperazione": operazione, **query_param},
                headers=headers,
            )
            esito_data = r.json() if r.status_code == 200 else {"error": r.text}

            sc_data = None
            if not is_pianificazione:
                r_sc = await client.get(
                    f"{settings.anac_pcp_base_url.rstrip('/')}/esito-operazione",
                    params={"tipoOperazione": "SC_CONF", **query_param},
                    headers=headers,
                )
                sc_data = r_sc.json() if r_sc.status_code == 200 else {"error": r_sc.text}

            risultati.append({
                "scheda": scheda,
                "id_appalto": id_appalto,
                "operazione": operazione,
                "http_status": r.status_code,
                "esito_ap_pi": esito_data,
                "esito_sc": sc_data,
            })

    return {"checked_count": len(risultati), "results": risultati}