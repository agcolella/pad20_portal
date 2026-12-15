import asyncio
import base64
from datetime import datetime, timezone
from typing import Any, Dict, List
from zeep import Client
from zeep.transports import Transport
import requests

from config import get_settings

settings = get_settings()


class JoshProtocolloService:
    def __init__(self):
        self.wsdl = settings.josh_wsdl_url

    def _get_client(self) -> Client:
        session = requests.Session()
        session.auth = (settings.josh_username, settings.josh_password)
        return Client(self.wsdl, transport=Transport(session=session, timeout=30))

    async def registra_istanza_da_portale(
        self,
        istanza_meta: Dict[str, Any],
        pdfa_bytes: bytes,
        allegati_portale: List[Dict[str, Any]],
    ) -> Dict[str, Any]:
        """
        Versa direttamente nel protocollo Josh l'istanza PDF/A e tutti gli allegati
        caricati sul portale. Elimina completamente l'invio di allegati via PEC.
        """
        if not self.wsdl:
            # Modalità simulata se WSDL non configurato in staging
            now = datetime.now(timezone.utc)
            return {
                "id_documento": f"JOSH-{now.strftime('%Y%m%d%H%M%S')}",
                "numero_protocollo": f"AGID-PROT-{now.year}-{now.strftime('%H%M%S')}",
                "data_protocollo": now.isoformat(),
                "simulated": True,
            }

        def _soap_insert() -> Dict[str, Any]:
            client = self._get_client()
            payload_allegati = [
                {
                    "FileName": f"{istanza_meta['protocol_number']}_Istanza_Riepilogativa.pdf",
                    "ContentBase64": base64.b64encode(pdfa_bytes).decode("ascii"),
                    "Principale": True,
                }
            ]
            for all_item in allegati_portale:
                payload_allegati.append(
                    {
                        "FileName": all_item["original_filename"],
                        "ContentBase64": base64.b64encode(all_item["bytes"]).decode("ascii"),
                        "Principale": False,
                    }
                )

            res = client.service.Documento_Insert(
                CodAOO=settings.josh_aoo_code,
                TipoFlusso="E",
                Oggetto=f"Certificazione PAD [{istanza_meta['protocol_number']}] - {istanza_meta['platform_name']}",
                MittenteDenominazione=istanza_meta["legal_name"],
                MittentePEC=istanza_meta["pec"],
                Allegati={"FileProtocolloDTO": payload_allegati},
            )
            return {
                "id_documento": str(getattr(res, "IdDocumento", "")),
                "numero_protocollo": str(getattr(res, "NumeroProtocollo", "")),
                "data_protocollo": datetime.now(timezone.utc).isoformat(),
                "simulated": False,
            }

        return await asyncio.to_thread(_soap_insert)

    async def invia_pec_esito_istruttoria(
        self,
        numero_protocollo_ingresso: str,
        destinatario_pec: str,
        oggetto: str,
        corpo_html: str,
        provvedimento_pdf: bytes,
    ) -> Dict[str, Any]:
        """Protocolla in uscita su Josh e spedisce PEC certificata al Titolare/Gestore."""
        if not self.wsdl:
            return {"status": "SIMULATED_PEC_SENT", "destinatario": destinatario_pec}

        def _soap_out() -> Dict[str, Any]:
            client = self._get_client()
            res = client.service.Documento_Insert(
                CodAOO=settings.josh_aoo_code,
                TipoFlusso="U",
                Oggetto=oggetto,
                DestinatarioPEC=destinatario_pec,
                RiferimentoProtocollo=numero_protocollo_ingresso,
                InviaPEC=True,
                Allegati={
                    "FileProtocolloDTO": [
                        {
                            "FileName": "Comunicazione_Esito_Istruttoria_AgID.pdf",
                            "ContentBase64": base64.b64encode(provvedimento_pdf).decode("ascii"),
                            "Principale": True,
                        }
                    ]
                },
            )
            return {
                "status": "SENT",
                "numero_protocollo_uscita": str(getattr(res, "NumeroProtocollo", "")),
            }

        return await asyncio.to_thread(_soap_out)


josh_service = JoshProtocolloService()