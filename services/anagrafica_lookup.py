from typing import Any, Dict
import httpx
from config import get_settings

settings = get_settings()


async def lookup_organizzazione(cf_or_piva: str) -> Dict[str, Any]:
    """Interroga IPA (PA) e InfoCamere/INI-PEC (Privati) per validare i dati anagrafici."""
    code = cf_or_piva.strip().upper()
    async with httpx.AsyncClient(timeout=12.0) as client:
        # 1. Tentativo su Indice PA (IPA)
        try:
            r_ipa = await client.get(f"{settings.ipa_api_base_url}/enti", params={"cf": code})
            if r_ipa.status_code == 200 and r_ipa.json().get("data"):
                ente = r_ipa.json()["data"][0]
                return {
                    "found": True,
                    "fonte": "IPA",
                    "tipo": "TITOLARE",
                    "denominazione": ente.get("des_amm"),
                    "codice_fiscale_piva": code,
                    "codice_ipa": ente.get("cod_amm"),
                    "pec": ente.get("mail1"),
                }
        except Exception:
            pass

        # 2. Tentativo su InfoCamere / Registro Imprese
        if settings.infocamere_api_base_url:
            try:
                r_ic = await client.get(
                    f"{settings.infocamere_api_base_url}/imprese/{code}",
                    headers={"Authorization": f"Bearer {settings.infocamere_api_token}"},
                )
                if r_ic.status_code == 200:
                    imp = r_ic.json()
                    return {
                        "found": True,
                        "fonte": "INFOCAMERE",
                        "tipo": "GESTORE",
                        "denominazione": imp.get("denominazione"),
                        "codice_fiscale_piva": code,
                        "pec": imp.get("pec"),
                        "cf_rappresentante_legale": imp.get("cfRappresentanteLegale"),
                    }
            except Exception:
                pass

    return {"found": False, "fonte": None, "codice_fiscale_piva": code}