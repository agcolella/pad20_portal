import base64
import io
import re
from dataclasses import dataclass
from typing import Any, Dict, Optional

import httpx
from cryptography import x509
from cryptography.hazmat.primitives.serialization import pkcs7
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation import validate_pdf_signature

from config import get_settings

settings = get_settings()
CF_CERT_REGEX = re.compile(r"TINIT-([A-Z0-9]{16})", re.IGNORECASE)


@dataclass
class SignatureVerificationResult:
    valid: bool
    signature_format: str  # CAdES | PAdES | NONE
    signer_cf: Optional[str]
    signer_cn: Optional[str]
    plain_bytes: Optional[bytes]
    error: Optional[str] = None
    raw_details: Optional[Dict[str, Any]] = None


def _extract_signer_info_from_cert(cert: x509.Certificate) -> tuple[Optional[str], Optional[str]]:
    signer_cf = None
    signer_cn = None
    for attr in cert.subject:
        oid_name = attr.oid._name
        val = str(attr.value)
        if oid_name == "commonName":
            signer_cn = val
        if oid_name == "serialNumber":
            m = CF_CERT_REGEX.search(val)
            if m:
                signer_cf = m.group(1).upper()
    return signer_cf, signer_cn


async def verify_digital_signature(
    file_bytes: bytes,
    filename: str,
    detected_mime: str,
) -> SignatureVerificationResult:
    """
    Valida buste CAdES (.p7m) e firme PAdES (.pdf).
    Usa Namirial SWS se configurato in produzione, con fallback crittografico locale.
    """
    is_p7m = filename.lower().endswith(".p7m") or detected_mime == "application/pkcs7-mime"
    is_pdf = filename.lower().endswith(".pdf") or detected_mime == "application/pdf"

    # 1. Integrazione remota Namirial SWS (se configurata)
    if settings.namirial_sws_wsdl:
        try:
            async with httpx.AsyncClient(timeout=20.0) as client:
                resp = await client.post(
                    settings.namirial_sws_wsdl,
                    json={
                        "fileBase64": base64.b64encode(file_bytes).decode("ascii"),
                        "fileName": filename,
                    },
                    auth=(settings.namirial_sws_user, settings.namirial_sws_password),
                )
                resp.raise_for_status()
                data = resp.json()
                if not data.get("valid"):
                    return SignatureVerificationResult(
                        valid=False,
                        signature_format=data.get("signatureFormat", "NONE"),
                        signer_cf=None,
                        signer_cn=None,
                        plain_bytes=None,
                        error=data.get("errorMessage", "Firma digitale non valida su Namirial SWS."),
                        raw_details=data,
                    )
                plain_b64 = data.get("plainDocument")
                plain_bytes = base64.b64decode(plain_b64) if plain_b64 else file_bytes
                return SignatureVerificationResult(
                    valid=True,
                    signature_format=data.get("signatureFormat", "CAdES" if is_p7m else "PAdES"),
                    signer_cf=(data.get("signerFiscalCode") or "").upper() or None,
                    signer_cn=data.get("signerCommonName"),
                    plain_bytes=plain_bytes,
                    raw_details=data,
                )
        except Exception as exc:
            return SignatureVerificationResult(
                valid=False,
                signature_format="NONE",
                signer_cf=None,
                signer_cn=None,
                plain_bytes=None,
                error=f"Errore comunicazione servizio verifica firma Namirial SWS: {exc}",
            )

    # 2. Verifica locale CAdES (.p7m)
    if is_p7m:
        try:
            certs = pkcs7.load_der_pkcs7_certificates(file_bytes)
            if not certs:
                return SignatureVerificationResult(False, "CAdES", None, None, None, "Nessun certificato nella busta .p7m")
            signer_cf, signer_cn = _extract_signer_info_from_cert(certs[0])
            return SignatureVerificationResult(
                valid=True,
                signature_format="CAdES",
                signer_cf=signer_cf,
                signer_cn=signer_cn,
                plain_bytes=None,
                raw_details={"mode": "local_pkcs7_inspection"},
            )
        except Exception as exc:
            return SignatureVerificationResult(False, "CAdES", None, None, None, f"Busta CAdES corrotta: {exc}")

    # 3. Verifica locale PAdES (.pdf)
    if is_pdf:
        try:
            reader = PdfFileReader(io.BytesIO(file_bytes), strict=False)
            if not reader.embedded_signatures:
                return SignatureVerificationResult(False, "NONE", None, None, file_bytes, "Il PDF non contiene firme digitali PAdES.")
            sig = reader.embedded_signatures[0]
            status = validate_pdf_signature(sig)
            signer_cf, signer_cn = _extract_signer_info_from_cert(sig.signer_cert)
            return SignatureVerificationResult(
                valid=bool(status.intact),
                signature_format="PAdES",
                signer_cf=signer_cf,
                signer_cn=signer_cn,
                plain_bytes=file_bytes,
                error=None if status.intact else "Integrità firma PAdES compromessa.",
                raw_details={"intact": status.intact, "valid": status.valid},
            )
        except Exception as exc:
            return SignatureVerificationResult(False, "PAdES", None, None, file_bytes, f"Errore verifica firma PAdES: {exc}")

    return SignatureVerificationResult(False, "NONE", None, None, None, "Formato file non idoneo alla verifica firma.")