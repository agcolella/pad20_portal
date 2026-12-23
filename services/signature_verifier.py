import asyncio
import io
import logging
import os
import re
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

import httpx
from asn1crypto import cms, x509 as asn1_x509
from lxml import etree
from pyhanko.pdf_utils.reader import PdfFileReader
from pyhanko.sign.validation import validate_pdf_signature
from pyhanko_certvalidator import ValidationContext
from pyhanko_certvalidator.errors import PathValidationError, RevokedError
from signxml import XMLVerifier

logger = logging.getLogger(__name__)

# Percorso cache locale per i certificati delle CA qualificate estratti dalla TSL
TSL_CACHE_DIR = Path(os.getenv("TSL_CACHE_DIR", "./storage/tsl_cache")).resolve()
TSL_CACHE_FILE = TSL_CACHE_DIR / "trusted_certs.pem"
TSL_CACHE_TTL_SECONDS = int(os.getenv("TSL_CACHE_TTL_SECONDS", 24 * 3600))  # 24 ore

# Endpoint ufficiali Trusted List italiana (AgID)
IT_TSL_URL = os.getenv(
    "IT_TSL_URL",
    "https://eidas.agid.gov.it/TL/TSL-IT.xml",
)

# Se False in dev/staging senza rete verso OCSP/CRL, degrada solo con warning
STRICT_REVOCATION_CHECK = os.getenv("STRICT_REVOCATION_CHECK", "true").lower() == "true"
ALLOW_REVOCATION_FETCH = os.getenv("ALLOW_REVOCATION_FETCH", "true").lower() == "true"

_CF_PATTERN = re.compile(r"(?:TINIT-)?([A-Z]{6}\d{2}[A-Z]\d{2}[A-Z]\d{3}[A-Z])", re.IGNORECASE)


@dataclass
class SignatureVerificationResult:
    valid: bool
    signature_format: str = "NONE"
    signer_cf: Optional[str] = None
    signer_cn: Optional[str] = None
    issuer_cn: Optional[str] = None
    signing_time: Optional[str] = None
    trusted_ca: bool = False
    revocation_checked: bool = False
    plain_bytes: Optional[bytes] = None
    validation_method: str = "internal_pyhanko_tsl"
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    @property
    def raw_details(self) -> dict:
        return {
            "validation_method": self.validation_method,
            "signature_format": self.signature_format,
            "trusted_ca": self.trusted_ca,
            "revocation_checked": self.revocation_checked,
            "issuer_cn": self.issuer_cn,
            "signing_time": self.signing_time,
            "errors": self.errors,
            "warnings": self.warnings,
        }

class TSLTrustStore:
    """Gestisce il download, il parsing e la cache dei certificati CA qualificati dalla TSL AgID."""

    def __init__(self) -> None:
        self._certs: List[asn1_x509.Certificate] = []
        self._last_loaded: float = 0.0
        self._lock = asyncio.Lock()

    def _is_cache_fresh(self) -> bool:
        if not TSL_CACHE_FILE.exists():
            return False
        age = time.time() - TSL_CACHE_FILE.stat().st_mtime
        return age < TSL_CACHE_TTL_SECONDS

    def _parse_tsl_xml_to_pem(self, xml_bytes: bytes) -> Tuple[List[asn1_x509.Certificate], bytes]:
        """Estrae i certificati X.509 dai nodi X509Certificate della TSL (formato ETSI TS 119 612)."""
        import base64

        root = etree.fromstring(xml_bytes)
        ns = {"tsl": "http://uri.etsi.org/02231/v2#"}
        cert_nodes = root.xpath("//tsl:X509Certificate", namespaces=ns)

        certs: List[asn1_x509.Certificate] = []
        pem_chunks: List[bytes] = []
        seen_der = set()

        for node in cert_nodes:
            if not node.text:
                continue
            b64_clean = "".join(node.text.split())
            try:
                der = base64.b64decode(b64_clean)
                if der in seen_der:
                    continue
                cert = asn1_x509.Certificate.load(der)
                certs.append(cert)
                seen_der.add(der)
                pem_b64 = base64.encodebytes(der).decode("ascii")
                pem_chunks.append(
                    f"-----BEGIN CERTIFICATE-----\n{pem_b64}-----END CERTIFICATE-----\n".encode("ascii")
                )
            except Exception:
                continue

        return certs, b"".join(pem_chunks)

    def _load_from_pem_file(self, pem_bytes: bytes) -> List[asn1_x509.Certificate]:
        import base64

        certs: List[asn1_x509.Certificate] = []
        pattern = re.compile(
            rb"-----BEGIN CERTIFICATE-----\s*(.*?)\s*-----END CERTIFICATE-----",
            re.DOTALL,
        )
        for match in pattern.finditer(pem_bytes):
            try:
                der = base64.b64decode(b"".join(match.group(1).split()))
                certs.append(asn1_x509.Certificate.load(der))
            except Exception:
                continue
        return certs

    async def get_trust_roots(self) -> List[asn1_x509.Certificate]:
        async with self._lock:
            # 1. Già in memoria e recente
            if self._certs and (time.time() - self._last_loaded) < TSL_CACHE_TTL_SECONDS:
                return self._certs

            # 2. Cache su disco valida
            if self._is_cache_fresh():
                try:
                    self._certs = self._load_from_pem_file(TSL_CACHE_FILE.read_bytes())
                    self._last_loaded = time.time()
                    logger.info("TSL caricata da cache locale: %d certificati CA.", len(self._certs))
                    return self._certs
                except Exception as exc:
                    logger.warning("Errore lettura cache TSL locale: %s", exc)

            # 3. Download aggiornato dalla TSL AgID
            try:
                TSL_CACHE_DIR.mkdir(parents=True, exist_ok=True)
                async with httpx.AsyncClient(timeout=20.0) as client:
                    resp = await client.get(IT_TSL_URL)
                    resp.raise_for_status()
                certs, pem_bytes = self._parse_tsl_xml_to_pem(resp.content)
                if certs:
                    TSL_CACHE_FILE.write_bytes(pem_bytes)
                    self._certs = certs
                    self._last_loaded = time.time()
                    logger.info("TSL AgID aggiornata da %s: %d certificati CA.", IT_TSL_URL, len(certs))
                    return self._certs
            except Exception as exc:
                logger.warning("Impossibile scaricare TSL da %s: %s", IT_TSL_URL, exc)

            # 4. Fallback alla cache scaduta se presente
            if TSL_CACHE_FILE.exists():
                self._certs = self._load_from_pem_file(TSL_CACHE_FILE.read_bytes())
                self._last_loaded = time.time()
                logger.warning("Uso cache TSL locale scaduta (%d certificati).", len(self._certs))
                return self._certs

            return []


trust_store = TSLTrustStore()


def _extract_cf_from_cert(cert: asn1_x509.Certificate) -> Optional[str]:
    """Estrae il Codice Fiscale italiano (es. TINIT-RSSMRA80A01H501U) dal certificato X.509."""
    subject = cert.subject.native or {}
    candidates = [
        subject.get("serial_number", ""),
        subject.get("common_name", ""),
        str(subject),
    ]
    for raw in candidates:
        if not raw:
            continue
        match = _CF_PATTERN.search(str(raw))
        if match:
            return match.group(1).upper()
    return None


def _build_validation_context(trust_roots: List[asn1_x509.Certificate]) -> ValidationContext:
    return ValidationContext(
        trust_roots=trust_roots if trust_roots else None,
        allow_fetching=ALLOW_REVOCATION_FETCH,
        revocation_mode="hard-fail" if STRICT_REVOCATION_CHECK else "soft-fail",
    )


def _verify_pades_sync(raw_bytes: bytes, trust_roots: List[asn1_x509.Certificate]) -> SignatureVerificationResult:
    try:
        reader = PdfFileReader(io.BytesIO(raw_bytes))
        if not reader.embedded_signatures:
            return SignatureVerificationResult(
                valid=False,
                signature_format="NONE",
                errors=["Il PDF non contiene firme digitali PAdES incorporate."],
            )

        sig = reader.embedded_signatures[-1]
        vc = _build_validation_context(trust_roots)
        status = validate_pdf_signature(sig, vc)

        cert: asn1_x509.Certificate = sig.signer_cert
        signer_cf = _extract_cf_from_cert(cert)
        signer_cn = (cert.subject.native or {}).get("common_name")
        issuer_cn = (cert.issuer.native or {}).get("common_name")
        signing_time = str(status.signer_reported_dt) if status.signer_reported_dt else None

        errors = []
        warnings = []
        if not status.intact:
            errors.append("Integrità del documento PDF compromessa (il file è stato alterato dopo la firma).")
        if not status.valid:
            errors.append("Firma crittografica PAdES non valida.")
        if not status.trusted:
            if trust_roots:
                errors.append("Certificato non attendibile rispetto alla TSL AgID/EU.")
            else:
                warnings.append("TSL non disponibile: catena di fiducia non verificata.")

        return SignatureVerificationResult(
            valid=(len(errors) == 0),
            signature_format="PAdES",
            signer_cf=signer_cf,
            signer_cn=signer_cn,
            issuer_cn=issuer_cn,
            signing_time=signing_time,
            trusted_ca=bool(status.trusted),
            revocation_checked=ALLOW_REVOCATION_FETCH,
            plain_bytes=raw_bytes,
            validation_method="internal_pyhanko_pades_tsl",
            errors=errors,
            warnings=warnings,
        )
    except (PathValidationError, RevokedError) as exc:
        return SignatureVerificationResult(
            valid=False,
            signature_format="PAdES",
            errors=[f"Validazione certificato/revoca PAdES fallita: {exc}"],
        )
    except Exception as exc:
        return SignatureVerificationResult(
            valid=False,
            signature_format="PAdES",
            errors=[f"Errore verifica PAdES: {exc}"],
        )


def _verify_cades_sync(raw_bytes: bytes, trust_roots: List[asn1_x509.Certificate]) -> SignatureVerificationResult:
    try:
        from pyhanko_certvalidator import CertificateValidator

        content_info = cms.ContentInfo.load(raw_bytes)
        if content_info["content_type"].native != "signed_data":
            return SignatureVerificationResult(
                valid=False,
                signature_format="NONE",
                errors=["Il file .p7m non contiene una struttura CMS SignedData valida."],
            )

        signed_data = content_info["content"]
        encap = signed_data["encap_content_info"]
        plain_bytes = encap["content"].native if encap["content"] is not None else None

        certs_in_cms = [
            c.chosen for c in signed_data["certificates"] if c.name == "certificate"
        ]
        if not certs_in_cms:
            return SignatureVerificationResult(
                valid=False,
                signature_format="CAdES",
                plain_bytes=plain_bytes,
                errors=["Nessun certificato del firmatario trovato nella busta CAdES."],
            )

        # Seleziona il certificato foglia (primo signer_info)
        signer_info = signed_data["signer_infos"][0]
        sid = signer_info["sid"].chosen
        signer_cert = certs_in_cms[0]
        for c in certs_in_cms:
            if hasattr(sid, "serial_number") and c.serial_number == sid["serial_number"].native:
                signer_cert = c
                break

        signer_cf = _extract_cf_from_cert(signer_cert)
        signer_cn = (signer_cert.subject.native or {}).get("common_name")
        issuer_cn = (signer_cert.issuer.native or {}).get("common_name")

        errors = []
        warnings = []
        trusted_ca = False
        revocation_checked = False

        if trust_roots:
            try:
                intermediates = [c for c in certs_in_cms if c.dump() != signer_cert.dump()]
                vc = _build_validation_context(trust_roots)
                validator = CertificateValidator(
                    signer_cert,
                    intermediate_certs=intermediates,
                    validation_context=vc,
                )
                asyncio.run(validator.async_validate_usage({"non_repudiation"}))
                trusted_ca = True
                revocation_checked = ALLOW_REVOCATION_FETCH
            except (PathValidationError, RevokedError) as exc:
                errors.append(f"Validazione certificato/revoca CAdES fallita: {exc}")
        else:
            warnings.append("TSL non disponibile: catena di fiducia non verificata.")

        return SignatureVerificationResult(
            valid=(len(errors) == 0),
            signature_format="CAdES",
            signer_cf=signer_cf,
            signer_cn=signer_cn,
            issuer_cn=issuer_cn,
            trusted_ca=trusted_ca,
            revocation_checked=revocation_checked,
            plain_bytes=plain_bytes,
            validation_method="internal_asn1_pyhanko_cades_tsl",
            errors=errors,
            warnings=warnings,
        )
    except Exception as exc:
        return SignatureVerificationResult(
            valid=False,
            signature_format="CAdES",
            errors=[f"Errore verifica CAdES: {exc}"],
        )


def _verify_xades_sync(raw_bytes: bytes) -> SignatureVerificationResult:
    try:
        root = etree.fromstring(raw_bytes)
        verifier = XMLVerifier()
        result = verifier.verify(root)
        signed_data_bytes = etree.tostring(result.signed_xml) if result.signed_xml is not None else raw_bytes
        return SignatureVerificationResult(
            valid=True,
            signature_format="XAdES",
            plain_bytes=signed_data_bytes,
            validation_method="internal_signxml_xades",
        )
    except Exception as exc:
        return SignatureVerificationResult(
            valid=False,
            signature_format="XAdES",
            errors=[f"Errore verifica XAdES: {exc}"],
        )


async def verify_digital_signature(
    raw_bytes: bytes,
    filename: str = "",
    detected_mime: str = "",
) -> SignatureVerificationResult:
    lower = (filename or "").lower()
    mime = (detected_mime or "").lower()
    trust_roots = await trust_store.get_trust_roots()

    if lower.endswith(".p7m") or mime == "application/pkcs7-mime":
        return await asyncio.to_thread(_verify_cades_sync, raw_bytes, trust_roots)
    if lower.endswith(".pdf") or mime == "application/pdf":
        return await asyncio.to_thread(_verify_pades_sync, raw_bytes, trust_roots)
    if lower.endswith(".xml") or mime in ("application/xml", "text/xml"):
        return await asyncio.to_thread(_verify_xades_sync, raw_bytes)

    return SignatureVerificationResult(
        valid=False,
        signature_format="NONE",
        errors=[f"Formato file non supportato per la verifica firma: {filename or detected_mime}"],
    )