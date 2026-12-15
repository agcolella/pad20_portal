import hashlib
import json
import time
import uuid
from typing import Any, Dict, List

import httpx
import jwt
from config import get_settings

settings = get_settings()

SCHEDE_PIANIFICAZIONE = {
    "PL1_1", "PL1_2", "PL1_3", "PL1_4", "PL1_5", "PL1_6", "PL1_7", "PL1_8", "PL1_9",
    "P1_15_1", "PL2_1", "PL2_2", "PL2_3", "PL2_7", "PL2_8", "PL2_9", "P7_3",
}


class PdndClient:
    def _build_client_assertion(self, purpose_id: str) -> str:
        now = int(time.time())
        claims = {
            "iss": settings.pdnd_client_id,
            "sub": settings.pdnd_client_id,
            "aud": settings.pdnd_audience,
            "purposeId": purpose_id,
            "jti": str(uuid.uuid4()),
            "iat": now,
            "exp": now + 300,
        }
        headers = {"kid": settings.pdnd_kid, "alg": "RS256", "typ": "JWT"}
        return jwt.encode(claims, settings.pdnd_private_key_pem, algorithm="RS256", headers=headers)

    async def get_voucher(self, purpose_id: str) -> str:
        if not settings.pdnd_private_key_pem:
            return "DEMO_PDND_VOUCHER"
        assertion = self._build_client_assertion(purpose_id)
        async with httpx.AsyncClient(timeout=15.0) as client:
            resp = await client.post(
                settings.pdnd_auth_url,
                data={
                    "client_id": settings.pdnd_client_id,
                    "client_assertion": assertion,
                    "client_assertion_type": "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
                    "grant_type": "client_credentials",
                },
            )
            resp.raise_for_status()
            return resp.json()["access_token"]

    def build_modi_audit_headers(self, voucher: str, payload: Dict[str, Any], user_cf: str) -> Dict[str, str]:
        """Pattern ModI AUDIT_REST_01 (Agid-JWT-Signature + Agid-JWT-TrackingEvidence)."""
        headers = {"Authorization": f"Bearer {voucher}", "Content-Type": "application/json"}
        if not settings.pdnd_private_key_pem:
            return headers

        now = int(time.time())
        digest = hashlib.sha256(json.dumps(payload, separators=(",", ":"), sort_keys=True).encode()).hexdigest()
        jwt_headers = {"kid": settings.pdnd_kid, "alg": "RS256", "typ": "JWT"}

        sig_token = jwt.encode(
            {"iss": settings.pdnd_client_id, "aud": settings.anac_pcp_base_url, "iat": now, "exp": now + 300, "jti": str(uuid.uuid4()), "digest": {"alg": "SHA256", "value": digest}},
            settings.pdnd_private_key_pem,
            algorithm="RS256",
            headers=jwt_headers,
        )
        track_token = jwt.encode(
            {"iss": settings.pdnd_client_id, "userID": user_cf, "userLocation": "AGID-PORTAL", "LoA": "SpidL2", "iat": now, "exp": now + 300, "jti": str(uuid.uuid4())},
            settings.pdnd_private_key_pem,
            algorithm="RS256",
            headers=jwt_headers,
        )
        headers["Agid-JWT-Signature"] = sig_token
        headers["Agid-JWT-TrackingEvidence"] = track_token
        return headers


pdnd_client = PdndClient()


async def verifica_schede_pcp_su_pdnd(
    pcp_rows: List[Dict[str, Any]],
    actor_cf: str,
) -> Dict[str, Any]:
    """
    Equivalente asincrono di AgidPDND::getEsitoOperazione (PI_CONF, AP_CONF, SC_CONF).
    Eseguibile sia in pre-check dal Dichiarante sia in fase di esame dall'Istruttore.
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
            r = await client.get(f"{settings.anac_pcp_base_url}/esito-operazione", params={"tipoOperazione": operazione, **query_param}, headers=headers)
            esito_data = r.json() if r.status_code == 200 else {"error": r.text}

            # Se non pianificazione, verifica anche SC_CONF come in RegistroPresenter::renderVerificaDichiarazionePiattaforma
            sc_data = None
            if not is_pianificazione:
                r_sc = await client.get(f"{settings.anac_pcp_base_url}/esito-operazione", params={"tipoOperazione": "SC_CONF", **query_param}, headers=headers)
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