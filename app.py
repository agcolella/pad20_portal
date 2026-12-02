# Version: 2.7.0 | Date: 2026-12-02 | File: app.py
# Description: Backend FastAPI Portale Checklist PAD 1.0/2.0 con importazione diretta Excel ANAC (.xlsx),
#              log PDND-PCP (.csv/.json) e validazione rigorosa UUID v4 e timestamp ISO-8601.

import base64
import hashlib
import hmac
import io
import json
import os
import re
import secrets
import sqlite3
import tempfile
import time
import urllib.parse
import uuid
from contextlib import contextmanager
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional

import httpx
import jwt
import pikepdf
from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse
from pydantic import BaseModel, Field, model_validator
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from pcp_anac import (
    export_pcp_to_excel,
    import_pcp_from_excel,
    import_pcp_from_log,
    is_valid_pcp_datetime,
    is_valid_uuid_v4,
    validate_pcp_tests,
)

try:
    import rfc8785
    HAS_RFC8785 = True
except ImportError:
    HAS_RFC8785 = False


# ==============================================================================
# CARICAMENTO AUTOMATICO .env (SE PRESENTE)
# ==============================================================================

_env_file = Path(".env")
if _env_file.exists():
    for _line in _env_file.read_text(encoding="utf-8").splitlines():
        _line = _line.strip()
        if _line and not _line.startswith("#") and "=" in _line:
            _k, _v = _line.split("=", 1)
            os.environ.setdefault(_k.strip(), _v.strip())


# ==============================================================================
# CONFIGURAZIONE AMBIENTE & AGID LOGIN (OIDC / DEMO PUBBLICA)
# ==============================================================================

STORAGE_DIR = Path(os.getenv("PAD_STORAGE_DIR", "./storage")).resolve()
ARTIFACTS_DIR = STORAGE_DIR / "artifacts"
DB_PATH = STORAGE_DIR / "pad_registry.db"
PCP_TEMPLATE_PATH = os.getenv("PCP_TEMPLATE_PATH", "templates/Checklist_PAD_Allegato2_PCP.xlsx")

SESSION_SECRET = os.getenv("PAD_SESSION_SECRET", "").encode("utf-8")
if not SESSION_SECRET:
    SESSION_SECRET = secrets.token_bytes(32)

SESSION_TTL_SECONDS = int(os.getenv("PAD_SESSION_TTL", "7200"))
SESSION_COOKIE_NAME = "pad_agid_session"
OIDC_STATE_COOKIE_NAME = "pad_agid_oidc_tx"
COOKIE_SECURE = os.getenv("PAD_COOKIE_SECURE", "false").lower() == "true"
MAX_DEMO_SUBMISSIONS = int(os.getenv("PAD_MAX_DEMO_SUBMISSIONS", "200"))

AGID_LOGIN_ISSUER = os.getenv("AGID_LOGIN_ISSUER", "https://login.agid.gov.it").rstrip("/")
AGID_LOGIN_CLIENT_ID = os.getenv("AGID_LOGIN_CLIENT_ID", "").strip()
AGID_LOGIN_CLIENT_SECRET = os.getenv("AGID_LOGIN_CLIENT_SECRET", "").strip()
AGID_LOGIN_REDIRECT_URI = os.getenv("AGID_LOGIN_REDIRECT_URI", "").strip()
AGID_LOGIN_SCOPES = os.getenv("AGID_LOGIN_SCOPES", "openid profile fiscal_number").strip()
AGID_LOGIN_ACR_VALUES = os.getenv(
    "AGID_LOGIN_ACR_VALUES",
    "https://www.spid.gov.it/SpidL2 https://www.spid.gov.it/SpidL3 https://www.eid.gov.it/CieL2 https://www.eid.gov.it/CieL3",
).strip()

_demo_env = os.getenv("AGID_LOGIN_DEMO_MODE", "true").lower() == "true"
AGID_LOGIN_DEMO_MODE = _demo_env or (not bool(AGID_LOGIN_CLIENT_ID))

ALLOWED_ORIGINS = [
    o.strip() for o in os.getenv("PAD_ALLOWED_ORIGINS", "*").split(",") if o.strip()
]

JUSTIFICATION_ALLOWED_REGEX = re.compile(r"^[A-Za-z0-9À-ÖØ-öø-ÿ\s.,;:()'\-\/]+$")
CF_REGEX = re.compile(r"^[A-Z]{6}[0-9LMNPQRSTUV]{2}[A-Z][0-9LMNPQRSTUV]{2}[A-Z][0-9LMNPQRSTUV]{3}[A-Z]$")
VAT_OR_CF_REGEX = re.compile(r"^([0-9]{11}|[A-Z0-9]{16})$")
PEC_REGEX = re.compile(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$")

RULES_VERSION_LABELS = {
    "PAD_1.0_CAP_3": "Regole Tecniche v. 1.0 del 01/06/2023 (Capitolo 3)",
    "PAD_2.0_ALLEGATO_2": "Regole Tecniche v. 2.0 (Allegato 2 - Checklist)",
}

_oidc_discovery_cache: Dict[str, Any] = {"fetched_at": 0.0, "doc": None}
_jwks_clients: Dict[str, jwt.PyJWKClient] = {}


# ==============================================================================
# INIZIALIZZAZIONE DATABASE SQLITE (REGISTRO PROTOCOLLO E ARCHIVIO)
# ==============================================================================

def init_storage() -> None:
    STORAGE_DIR.mkdir(parents=True, exist_ok=True)
    ARTIFACTS_DIR.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS submissions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submission_id TEXT UNIQUE NOT NULL,
                protocol_number TEXT UNIQUE NOT NULL,
                rules_version TEXT NOT NULL,
                platform_name TEXT NOT NULL,
                platform_version TEXT NOT NULL,
                legal_name TEXT NOT NULL,
                vat_or_tax_code TEXT NOT NULL,
                pec TEXT NOT NULL,
                declarant_cf TEXT NOT NULL,
                declarant_full_name TEXT NOT NULL,
                declarant_role TEXT NOT NULL,
                auth_provider TEXT NOT NULL,
                payload_sha256 TEXT NOT NULL,
                pdfa_sha256 TEXT NOT NULL,
                submitted_at TEXT NOT NULL,
                json_path TEXT NOT NULL,
                pdf_path TEXT NOT NULL
            );
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_submissions_submitted_at ON submissions(submitted_at DESC);"
        )
        conn.commit()


@contextmanager
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
    finally:
        conn.close()


init_storage()


def prune_old_demo_records() -> None:
    """In modalità demo mantiene al massimo MAX_DEMO_SUBMISSIONS istanze su disco e DB."""
    if not AGID_LOGIN_DEMO_MODE:
        return
    with get_db() as conn:
        rows = conn.execute(
            "SELECT id, json_path, pdf_path FROM submissions ORDER BY id DESC LIMIT -1 OFFSET ?",
            (MAX_DEMO_SUBMISSIONS,),
        ).fetchall()
        for r in rows:
            for p_str in (r["json_path"], r["pdf_path"]):
                try:
                    p = Path(p_str)
                    if p.exists():
                        p.unlink()
                except Exception:
                    pass
            conn.execute("DELETE FROM submissions WHERE id = ?", (r["id"],))
        conn.commit()


# ==============================================================================
# FUNZIONI TOKEN FIRMATI (COOKIE SESSIONE E TRANSAZIONE OIDC PKCE)
# ==============================================================================

def _b64url_encode(raw: bytes) -> str:
    return base64.urlsafe_b64encode(raw).rstrip(b"=").decode("ascii")


def _b64url_decode(data: str) -> bytes:
    padding = "=" * ((4 - len(data) % 4) % 4)
    return base64.urlsafe_b64decode(data + padding)


def sign_cookie_payload(payload: Dict[str, Any], ttl_seconds: int) -> str:
    now = int(time.time())
    body = {**payload, "iat": now, "exp": now + ttl_seconds}
    raw = json.dumps(body, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    b64 = _b64url_encode(raw)
    sig = hmac.new(SESSION_SECRET, b64.encode("ascii"), hashlib.sha256).digest()
    return f"{b64}.{_b64url_encode(sig)}"


def verify_cookie_payload(token: str) -> Optional[Dict[str, Any]]:
    try:
        parts = token.split(".")
        if len(parts) != 2:
            return None
        b64, sig_b64 = parts
        expected_sig = hmac.new(SESSION_SECRET, b64.encode("ascii"), hashlib.sha256).digest()
        if not hmac.compare_digest(_b64url_decode(sig_b64), expected_sig):
            return None
        data = json.loads(_b64url_decode(b64).decode("utf-8"))
        if int(data.get("exp", 0)) < int(time.time()):
            return None
        return data
    except Exception:
        return None


def get_current_agid_session(request: Request) -> Optional[Dict[str, Any]]:
    cookie_val = request.cookies.get(SESSION_COOKIE_NAME)
    if not cookie_val:
        return None
    return verify_cookie_payload(cookie_val)


def require_agid_session(request: Request) -> Dict[str, Any]:
    session = get_current_agid_session(request)
    if not session:
        raise HTTPException(
            status_code=401,
            detail="Sessione SPID / CIE (AgID Login) assente o scaduta. Effettuare l'accesso tramite SPID o CIE.",
        )
    return session


# ==============================================================================
# INTEGRAZIONE OPENID CONNECT — AGID LOGIN (SPID / CIE / eIDAS)
# ==============================================================================

async def get_agid_oidc_discovery() -> Dict[str, Any]:
    now = time.time()
    if _oidc_discovery_cache["doc"] and (now - _oidc_discovery_cache["fetched_at"] < 3600):
        return _oidc_discovery_cache["doc"]

    well_known_url = f"{AGID_LOGIN_ISSUER}/.well-known/openid-configuration"
    async with httpx.AsyncClient(timeout=10.0) as client:
        resp = await client.get(well_known_url)
        resp.raise_for_status()
        doc = resp.json()
        _oidc_discovery_cache["doc"] = doc
        _oidc_discovery_cache["fetched_at"] = now
        return doc


def _normalize_fiscal_code(raw_cf: Optional[str]) -> str:
    if not raw_cf:
        return ""
    cleaned = raw_cf.strip().upper()
    if cleaned.startswith("TINIT-"):
        cleaned = cleaned[6:]
    return cleaned


def _extract_agid_claims(claims: Dict[str, Any]) -> Dict[str, str]:
    raw_cf = (
        claims.get("fiscal_number")
        or claims.get("https://attributes.eid.gov.it/fiscal_number")
        or claims.get("fiscalNumber")
        or ""
    )
    cf = _normalize_fiscal_code(raw_cf)
    given_name = str(claims.get("given_name") or claims.get("name") or "").strip()
    family_name = str(claims.get("family_name") or "").strip()
    email = str(claims.get("email") or "").strip()
    acr = str(claims.get("acr") or "https://www.spid.gov.it/SpidL2").strip()
    origin_idp = str(
        claims.get("idp")
        or claims.get("entity_id")
        or claims.get("iss")
        or AGID_LOGIN_ISSUER
    ).strip()
    assertion_id = str(claims.get("jti") or claims.get("sid") or f"agid-{uuid.uuid4()}").strip()

    acr_lower = acr.lower()
    if "cie" in acr_lower or "cie" in origin_idp.lower():
        eid_scheme = "CIE (Carta d'Identità Elettronica)"
    elif "eidas" in acr_lower or "ficep" in origin_idp.lower():
        eid_scheme = "eIDAS / FICEP"
    else:
        eid_scheme = "SPID"

    return {
        "issuer": AGID_LOGIN_ISSUER,
        "origin_idp": origin_idp,
        "eid_scheme": eid_scheme,
        "acr": acr,
        "assertion_id": assertion_id,
        "fiscal_code": cf,
        "given_name": given_name,
        "family_name": family_name,
        "email": email,
    }


def _resolve_redirect_uri(request: Request) -> str:
    if AGID_LOGIN_REDIRECT_URI:
        return AGID_LOGIN_REDIRECT_URI
    return str(request.url_for("agid_auth_callback"))


# ==============================================================================
# MODELLI PYDANTIC
# ==============================================================================

class DemoAgidLoginRequest(BaseModel):
    eid_scheme: Literal["SPID", "CIE", "eIDAS"] = "SPID"
    origin_idp: str = "https://identity.infocert.it"
    given_name: str = Field(min_length=2, max_length=80)
    family_name: str = Field(min_length=2, max_length=80)
    fiscal_code: str = Field(min_length=16, max_length=16)

    @model_validator(mode="after")
    def validate_cf(self):
        self.fiscal_code = self.fiscal_code.strip().upper()
        if not CF_REGEX.match(self.fiscal_code):
            raise ValueError("Codice Fiscale formalmente non valido (formato atteso: 16 caratteri alfanumerici italiani).")
        return self


class EvidenceRef(BaseModel):
    file_name: str = Field(min_length=1, max_length=255)
    file_sha256: str = Field(pattern=r"^[a-f0-9]{64}$")


class ChecklistItem(BaseModel):
    certification_class: Literal["CLASSE_1", "CLASSE_2", "CLASSE_3"]
    requirement_id: str = Field(min_length=1, max_length=40)
    section: str = Field(min_length=1, max_length=200)
    description: str = Field(min_length=1, max_length=2000)
    compliance_status: Literal["SI", "NO", "NON_APPLICABILE"]
    justification: Optional[str] = None
    evidence_references: List[EvidenceRef] = Field(default_factory=list)

    @model_validator(mode="after")
    def validate_justification(self):
        if self.compliance_status in {"NO", "NON_APPLICABILE"}:
            if not self.justification or len(self.justification.strip()) < 15:
                raise ValueError(
                    f"[{self.certification_class} {self.requirement_id}] Giustificazione obbligatoria "
                    f"(minimo 15 caratteri) per stato '{self.compliance_status}'."
                )
            if not JUSTIFICATION_ALLOWED_REGEX.match(self.justification.strip()):
                raise ValueError(
                    f"[{self.certification_class} {self.requirement_id}] La giustificazione contiene caratteri speciali non ammessi. "
                    f"Sono consentiti solo lettere, numeri, spazi e punteggiatura di base (.,;:()'-/)."
                )
        elif self.justification and self.justification.strip():
            if not JUSTIFICATION_ALLOWED_REGEX.match(self.justification.strip()):
                raise ValueError(
                    f"[{self.certification_class} {self.requirement_id}] Le osservazioni contengono caratteri speciali non ammessi."
                )
        return self


class PcpTestRow(BaseModel):
    area_famiglia: str = Field(min_length=1, max_length=40)
    scheda: str = Field(min_length=1, max_length=30)
    esito: Literal["OK", "KO"]
    versione: str = Field(default="v. 1.0", max_length=20)
    data_ora: str = Field(min_length=16, max_length=35)
    id_appalto: str = Field(min_length=36, max_length=36)

    @model_validator(mode="after")
    def validate_pcp_row_fields(self):
        self.id_appalto = self.id_appalto.strip().lower()
        self.data_ora = self.data_ora.strip()
        if not is_valid_uuid_v4(self.id_appalto):
            raise ValueError(
                f"[{self.scheda}] idAppalto '{self.id_appalto}' non conforme al formato UUID v4 standard ANAC."
            )
        if not is_valid_pcp_datetime(self.data_ora):
            raise ValueError(
                f"[{self.scheda}] data_ora '{self.data_ora}' non valida (formato atteso: ISO-8601 o AAAA-MM-GG hh:mm)."
            )
        return self


class PcpValidationRequest(BaseModel):
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2"
    test_rows: List[Dict[str, Any]] = Field(default_factory=list)


class SubmissionRequest(BaseModel):
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"]
    platform_name: str = Field(min_length=2, max_length=150)
    platform_version: str = Field(min_length=1, max_length=50)
    included_classes: List[Literal["CLASSE_1", "CLASSE_2", "CLASSE_3"]]
    legal_name: str = Field(min_length=2, max_length=200)
    vat_or_tax_code: str = Field(min_length=11, max_length=16)
    pec: str = Field(min_length=5, max_length=150)
    declarant_role: Literal["LEGALE_RAPPRESENTANTE", "DELEGATO_AUTORIZZATO"]
    declaration_statement_accepted: Literal[True]
    items: List[ChecklistItem] = Field(min_length=1, max_length=200)
    pcp_tests: List[PcpTestRow] = Field(min_length=1, max_length=500)
    client_events: List[Dict[str, str]] = Field(default_factory=list)

    @model_validator(mode="after")
    def validate_business_rules(self):
        self.vat_or_tax_code = self.vat_or_tax_code.strip().upper()
        self.pec = self.pec.strip().lower()

        if not VAT_OR_CF_REGEX.match(self.vat_or_tax_code):
            raise ValueError("Partita IVA (11 cifre) o Codice Fiscale Ente (16 caratteri) non valido.")
        if not PEC_REGEX.match(self.pec):
            raise ValueError("Indirizzo PEC formalmente non valido.")

        required_classes = {"CLASSE_1", "CLASSE_2", "CLASSE_3"}
        present_in_items = {item.certification_class for item in self.items}
        missing = required_classes - present_in_items
        if missing:
            raise ValueError(
                f"Prima della firma unica è necessario compilare tutte le classi da 1 a 3. "
                f"Classi mancanti: {', '.join(sorted(missing))}."
            )

        pcp_res = validate_pcp_tests([r.model_dump() for r in self.pcp_tests], rules_version=self.rules_version)
        if not pcp_res["valid_syntax"]:
            raise ValueError(
                f"Errori sintattici nei Test PCP ANAC ({self.rules_version}): " + " | ".join(pcp_res["row_errors"])
            )
        if not pcp_res["all_areas_certifiable"]:
            non_cert = [
                f"{code} ({info['dettaglio']})"
                for code, info in pcp_res["aree"].items()
                if not info["certificabile"]
            ]
            raise ValueError(
                f"Criteri minimi PCP ANAC ({self.rules_version}) non ancora soddisfatti per: " + "; ".join(non_cert)
            )
        return self


# ==============================================================================
# CANONICALIZZAZIONE RFC 8785 E GENERAZIONE PDF/A-2b
# ==============================================================================

def canonicalize_jcs(data: Any) -> bytes:
    if HAS_RFC8785:
        return rfc8785.dumps(data)

    def _sort_recursive(obj: Any) -> Any:
        if isinstance(obj, dict):
            return {k: _sort_recursive(obj[k]) for k in sorted(obj.keys())}
        if isinstance(obj, list):
            return [_sort_recursive(item) for item in obj]
        return obj

    return json.dumps(
        _sort_recursive(data),
        ensure_ascii=False,
        separators=(",", ":"),
        allow_nan=False,
    ).encode("utf-8")


def compute_sha256(raw_bytes: bytes) -> str:
    return hashlib.sha256(raw_bytes).hexdigest()


def _register_fonts() -> tuple[str, str, str]:
    paths = [
        (
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        ),
        ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf", "DejaVuSansMono.ttf"),
    ]
    for reg, bold, mono in paths:
        if os.path.exists(reg) and os.path.exists(bold):
            pdfmetrics.registerFont(TTFont("EmbSans", reg))
            pdfmetrics.registerFont(TTFont("EmbSans-Bold", bold))
            if os.path.exists(mono):
                pdfmetrics.registerFont(TTFont("EmbMono", mono))
                return "EmbSans", "EmbSans-Bold", "EmbMono"
            return "EmbSans", "EmbSans-Bold", "EmbSans"
    raise RuntimeError("Font DejaVuSans non trovati sul sistema (necessari per PDF/A).")


def _find_srgb_icc() -> Optional[bytes]:
    for path in (
        "/usr/share/color/icc/colord/sRGB.icc",
        "/usr/share/color/icc/ghostscript/srgb.icc",
        "/usr/share/color/icc/sRGB.icc",
    ):
        if os.path.exists(path):
            with open(path, "rb") as f:
                return f.read()
    return None


def _escape_xml(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def build_pdfa(
    meta: Dict[str, Any],
    declarant: Dict[str, Any],
    payload: Dict[str, Any],
    payload_sha256: str,
    submitted_at: str,
) -> bytes:
    font_reg, font_bold, font_mono = _register_fonts()
    buf = io.BytesIO()

    rules_label = RULES_VERSION_LABELS.get(meta["rules_version"], meta["rules_version"])
    is_demo = bool(meta.get("demo_mode"))

    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
        title=f"Checklist Unificata PAD ({meta['rules_version']}) - {meta['platform_name']}",
    )

    styles = getSampleStyleSheet()
    s_title = ParagraphStyle(
        "T", parent=styles["Heading1"], fontName=font_bold, fontSize=11,
        textColor=colors.HexColor("#003366"), spaceAfter=3
    )
    s_sub = ParagraphStyle(
        "Sub", parent=styles["Normal"], fontName=font_reg, fontSize=8,
        textColor=colors.HexColor("#475569"), spaceAfter=8
    )
    s_sec = ParagraphStyle(
        "Sec", parent=styles["Heading2"], fontName=font_bold, fontSize=9.5,
        textColor=colors.HexColor("#003366"), spaceBefore=6, spaceAfter=4
    )
    s_cell = ParagraphStyle("C", parent=styles["Normal"], fontName=font_reg, fontSize=7.5, leading=9.5)
    s_bold = ParagraphStyle("CB", parent=s_cell, fontName=font_bold)
    s_mono = ParagraphStyle("M", parent=s_cell, fontName=font_mono, fontSize=7)

    classes_label = ", ".join(meta["included_classes"])
    demo_prefix = "[AMBIENTE DEMO / COLLAUDO] " if is_demo else ""

    story = [
        Paragraph(f"{demo_prefix}CHECKLIST UNIFICATA DI CONFORMITÀ PAD — {_escape_xml(rules_label.upper())}", s_title),
        Paragraph(
            f"Protocollo: <b>{_escape_xml(meta['protocol_number'])}</b> | Firma unica su Classi 1–3 e Test PCP ANAC ex art. 65, c. 1, lett. b) CAD | ID: {meta['submission_id']}",
            s_sub,
        ),
        Paragraph("1. Identificazione Piattaforma, Titolare e Sessione AgID Login (SPID / CIE)", s_sec),
    ]

    subj = declarant["subject"]
    org = declarant["organization"]
    auth = declarant["auth_session"]

    info_rows = [
        [Paragraph("<b>Protocollo / Stato:</b>", s_cell), Paragraph(f"<b>{_escape_xml(meta['protocol_number'])}</b> — {meta['status']}", s_cell)],
        [Paragraph("<b>Regime Tecnico:</b>", s_cell), Paragraph(f"<b>{_escape_xml(rules_label)}</b>", s_cell)],
        [Paragraph("<b>Piattaforma:</b>", s_cell), Paragraph(f"{_escape_xml(meta['platform_name'])} v.{_escape_xml(meta['platform_version'])} — Ambito: <b>{classes_label} + Schede PCP ANAC</b>", s_cell)],
        [Paragraph("<b>Titolare / Gestore:</b>", s_cell), Paragraph(f"{_escape_xml(org['legal_name'])} — P.IVA/CF: {_escape_xml(org['vat_or_tax_code'])} — PEC: {_escape_xml(org['pec'])}", s_cell)],
        [Paragraph("<b>Dichiarante:</b>", s_cell), Paragraph(f"{_escape_xml(subj['given_name'])} {_escape_xml(subj['family_name'])} (CF: {subj['fiscal_code']}) — {subj['role']}", s_cell)],
        [Paragraph("<b>Identity Provider:</b>", s_cell), Paragraph(f"AgID Login ({_escape_xml(auth['issuer'])}) — Schema: {_escape_xml(auth['eid_scheme'])} | IdP: {_escape_xml(auth['origin_idp'])}", s_mono)],
        [Paragraph("<b>Asserzione / ACR:</b>", s_cell), Paragraph(f"ACR: {_escape_xml(auth['acr'])} | Assertion: {_escape_xml(auth['assertion_id'])}", s_mono)],
        [Paragraph("<b>Timestamp (UTC):</b>", s_cell), Paragraph(f"Login: {auth['auth_instant']} | Firma Unica Art. 65 CAD: {submitted_at}", s_mono)],
    ]
    t_info = Table(info_rows, colWidths=[38 * mm, 148 * mm])
    t_info.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F1F5F9")),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("PADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.extend([t_info, Spacer(1, 4 * mm), Paragraph(f"2. Requisiti Tecnici Verificati per Classe ({_escape_xml(rules_label)})", s_sec)])

    req_rows = [[
        Paragraph("<b>Classe / ID</b>", s_bold),
        Paragraph("<b>Requisito / Sezione</b>", s_bold),
        Paragraph("<b>Esito</b>", s_bold),
        Paragraph("<b>Giustificazione / Evidenze</b>", s_bold),
    ]]

    for it in payload["items"]:
        evs = it.get("evidence_references") or []
        ev_str = ""
        if evs:
            ev_str = "<br/><i>Allegati: " + ", ".join(
                f"{_escape_xml(e['file_name'])} [{e['file_sha256'][:10]}...]" for e in evs
            ) + "</i>"
        just = _escape_xml(it.get("justification") or "Conforme")
        req_rows.append([
            Paragraph(f"<b>{it['certification_class']}</b><br/>{_escape_xml(it['requirement_id'])}", s_mono),
            Paragraph(f"<b>{_escape_xml(it['section'])}</b><br/>{_escape_xml(it['description'])}", s_cell),
            Paragraph(f"<b>{it['compliance_status']}</b>", s_cell),
            Paragraph(f"{just}{ev_str}", s_cell),
        ])

    t_req = Table(req_rows, colWidths=[28 * mm, 76 * mm, 22 * mm, 60 * mm], repeatRows=1)
    t_req.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E2E8F0")),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("PADDING", (0, 0), (-1, -1), 3.5),
    ]))
    story.extend([t_req, Spacer(1, 5 * mm)])

    pcp_tests = payload.get("pcp_tests") or []
    next_sec_num = 3
    if pcp_tests:
        pcp_section_title = (
            "3. Schede di Test Interoperabilità PCP ANAC (RT v. 1.0 — Schema Operativo All. 2 par. 3.2)"
            if meta["rules_version"] == "PAD_1.0_CAP_3"
            else "3. Tutte le Schede di Test Interoperabilità PCP ANAC (RT v. 2.0 — Classe 3 All. 2 par. 2.3)"
        )
        story.append(Paragraph(pcp_section_title, s_sec))
        next_sec_num += 1
        pcp_rows = [[
            Paragraph("<b>Area - Famiglia</b>", s_bold),
            Paragraph("<b>Scheda</b>", s_bold),
            Paragraph("<b>Esito</b>", s_bold),
            Paragraph("<b>Ver. / Data-ora</b>", s_bold),
            Paragraph("<b>idAppalto</b>", s_bold),
        ]]
        for t in pcp_tests:
            pcp_rows.append([
                Paragraph(_escape_xml(t.get("area_famiglia", "")), s_mono),
                Paragraph(_escape_xml(t.get("scheda", "")), s_mono),
                Paragraph(f"<b>{_escape_xml(t.get('esito', ''))}</b>", s_cell),
                Paragraph(f"{_escape_xml(t.get('versione', ''))}<br/>{_escape_xml(t.get('data_ora', ''))}", s_mono),
                Paragraph(_escape_xml(t.get("id_appalto", "")), s_mono),
            ])
        t_pcp = Table(pcp_rows, colWidths=[34 * mm, 24 * mm, 16 * mm, 38 * mm, 74 * mm], repeatRows=1)
        t_pcp.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E2E8F0")),
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("PADDING", (0, 0), (-1, -1), 3.5),
        ]))
        story.extend([t_pcp, Spacer(1, 5 * mm)])

    story.append(Paragraph(f"{next_sec_num}. Sottoscrizione Unica e Impronta Crittografica RFC 8785 (JCS)", s_sec))

    seal_rows = [[
        Paragraph(
            f"{demo_prefix}Documento riepilogativo unico comprensivo dei {len(payload['items'])} requisiti delle Classi 1, 2 e 3 "
            f"({_escape_xml(rules_label)}) e di tutte le {len(pcp_tests)} schede di test PCP ANAC, protocollato con n. "
            f"<b>{_escape_xml(meta['protocol_number'])}</b> a seguito di autenticazione federata AgID Login ({_escape_xml(auth['eid_scheme'])}) "
            f"e conferma esplicita unica ex art. 65, comma 1, lett. b) D.Lgs. 82/2005.<br/>"
            f"<b>SHA-256 Payload Unificato (RFC 8785):</b> <font name='{font_mono}'>{payload_sha256}</font>",
            s_cell,
        )
    ]]
    t_seal = Table(seal_rows, colWidths=[186 * mm])
    t_seal.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC")),
        ("BOX", (0, 0), (-1, -1), 0.8, colors.HexColor("#003366")),
        ("PADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(t_seal)

    doc.build(story)
    buf.seek(0)

    out_pdfa = io.BytesIO()
    with pikepdf.open(buf) as pdf:
        with pdf.open_metadata(set_pikepdf_as_editor=False) as xmp:
            xmp["dc:title"] = f"Checklist Unificata PAD ({meta['rules_version']}) - {meta['protocol_number']}"
            xmp["dc:description"] = f"RFC8785 SHA-256: {payload_sha256}"
            xmp["pdfaid:part"] = "2"
            xmp["pdfaid:conformance"] = "B"

        icc = _find_srgb_icc()
        if icc:
            icc_stream = pdf.make_stream(icc)
            icc_stream[pikepdf.Name.N] = 3
            output_intent = pikepdf.Dictionary(
                Type=pikepdf.Name.OutputIntent,
                S=pikepdf.Name.GTS_PDFA1,
                OutputConditionIdentifier="sRGB IEC61966-2.1",
                Info="sRGB IEC61966-2.1",
                DestOutputProfile=icc_stream,
            )
            pdf.Root[pikepdf.Name.OutputIntents] = pikepdf.Array([output_intent])

        pdf.save(out_pdfa)

    return out_pdfa.getvalue()


# ==============================================================================
# APPLICAZIONE FASTAPI
# ==============================================================================

app = FastAPI(
    title="Portale Validazione Checklist PAD 1.0 / 2.0 (SPID / CIE AgID Login & Art. 65 CAD)",
    version="2.7.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["GET", "POST"],
    allow_headers=["*"],
)


@app.get("/health")
async def health():
    return {
        "status": "ok",
        "identity_provider": "AgID Login (SPID / CIE / eIDAS OIDC)",
        "issuer": AGID_LOGIN_ISSUER,
        "demo_mode": AGID_LOGIN_DEMO_MODE,
        "rfc8785_native": HAS_RFC8785,
        "timestamp_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
    }


@app.get("/", response_class=HTMLResponse)
async def index():
    return FileResponse("templates/index.html")


# ------------------------------------------------------------------------------
# ENDPOINT TEST PCP ANAC (CLASSE 3) — VALIDAZIONE, IMPORT EXCEL/LOG ED EXPORT
# ------------------------------------------------------------------------------

@app.post("/api/pcp/validate")
async def api_validate_pcp(body: PcpValidationRequest):
    return validate_pcp_tests(body.test_rows, rules_version=body.rules_version)


@app.post("/api/pcp/import-excel")
async def api_import_pcp_excel(
    excel_file: UploadFile = File(...),
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = Form("PAD_2.0_ALLEGATO_2"),
):
    fname = (excel_file.filename or "").lower()
    if not fname.endswith(".xlsx"):
        raise HTTPException(
            status_code=400,
            detail="Formato non supportato: caricare un file Excel in formato .xlsx.",
        )
    try:
        raw_bytes = await excel_file.read()
        return import_pcp_from_excel(raw_bytes, rules_version=rules_version)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Errore importazione Excel PCP ANAC: {exc}")


@app.post("/api/pcp/import-log")
async def api_import_pcp_log(
    log_file: UploadFile = File(...),
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = Form("PAD_2.0_ALLEGATO_2"),
):
    fname = log_file.filename or ""
    if not fname.lower().endswith((".csv", ".json", ".ndjson", ".log", ".txt")):
        raise HTTPException(
            status_code=400,
            detail="Formato non supportato: caricare un file di log PDND-PCP in formato .csv o .json.",
        )
    try:
        raw_bytes = await log_file.read()
        return import_pcp_from_log(raw_bytes, filename=fname, rules_version=rules_version)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Errore importazione log PDND-PCP: {exc}")


@app.post("/api/pcp/export-excel")
async def api_export_pcp_excel(body: PcpValidationRequest, background_tasks: BackgroundTasks):
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    tmp_path = tmp.name
    tmp.close()

    try:
        export_pcp_to_excel(PCP_TEMPLATE_PATH, tmp_path, body.test_rows, rules_version=body.rules_version)
    except Exception as exc:
        if os.path.exists(tmp_path):
            os.unlink(tmp_path)
        raise HTTPException(status_code=500, detail=f"Errore generazione file Excel PCP ANAC: {exc}")

    background_tasks.add_task(lambda p: os.unlink(p) if os.path.exists(p) else None, tmp_path)
    short_ver = "RT10" if body.rules_version == "PAD_1.0_CAP_3" else "RT20"
    filename = f"Checklist_Classe3_Test_PCP_ANAC_{short_ver}_{datetime.now(timezone.utc).strftime('%Y%m%d_%H%M')}.xlsx"
    return FileResponse(
        tmp_path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=filename,
    )


# ------------------------------------------------------------------------------
# ENDPOINT AUTENTICAZIONE AGID LOGIN (SPID / CIE / eIDAS OIDC + PKCE + DEMO)
# ------------------------------------------------------------------------------

@app.get("/api/auth/me")
async def auth_me(request: Request):
    session = get_current_agid_session(request)
    return {
        "authenticated": session is not None,
        "demo_mode": AGID_LOGIN_DEMO_MODE,
        "issuer": AGID_LOGIN_ISSUER,
        "session": session,
    }


@app.get("/api/auth/login")
async def agid_auth_login(
    request: Request,
    scheme: Optional[Literal["SPID", "CIE", "eIDAS"]] = None,
):
    if AGID_LOGIN_DEMO_MODE:
        raise HTTPException(
            status_code=400,
            detail="Modalità demo attiva (AGID_LOGIN_DEMO_MODE=true): utilizzare la finestra di accesso SPID / CIE.",
        )

    discovery = await get_agid_oidc_discovery()
    auth_endpoint = discovery["authorization_endpoint"]
    redirect_uri = _resolve_redirect_uri(request)

    state = secrets.token_urlsafe(32)
    nonce = secrets.token_urlsafe(32)
    code_verifier = secrets.token_urlsafe(64)
    code_challenge = _b64url_encode(hashlib.sha256(code_verifier.encode("ascii")).digest())

    acr_by_scheme = {
        "SPID": "https://www.spid.gov.it/SpidL2 https://www.spid.gov.it/SpidL3",
        "CIE": "https://www.eid.gov.it/CieL2 https://www.eid.gov.it/CieL3",
        "eIDAS": "http://eidas.europa.eu/LoA/substantial http://eidas.europa.eu/LoA/high",
    }
    acr_values = acr_by_scheme.get(scheme or "", AGID_LOGIN_ACR_VALUES)

    params = {
        "response_type": "code",
        "client_id": AGID_LOGIN_CLIENT_ID,
        "redirect_uri": redirect_uri,
        "scope": AGID_LOGIN_SCOPES,
        "state": state,
        "nonce": nonce,
        "code_challenge": code_challenge,
        "code_challenge_method": "S256",
        "acr_values": acr_values,
        "prompt": "login",
    }

    tx_cookie = sign_cookie_payload(
        {
            "state": state,
            "nonce": nonce,
            "code_verifier": code_verifier,
            "redirect_uri": redirect_uri,
        },
        ttl_seconds=600,
    )

    auth_url = f"{auth_endpoint}?{urllib.parse.urlencode(params)}"
    resp = RedirectResponse(url=auth_url, status_code=302)
    resp.set_cookie(
        key=OIDC_STATE_COOKIE_NAME,
        value=tx_cookie,
        max_age=600,
        httponly=True,
        secure=COOKIE_SECURE,
        samesite="lax",
    )
    return resp


@app.get("/api/auth/callback", name="agid_auth_callback")
async def agid_auth_callback(
    request: Request,
    code: Optional[str] = None,
    state: Optional[str] = None,
    error: Optional[str] = None,
    error_description: Optional[str] = None,
):
    if error:
        err_msg = urllib.parse.quote(f"AgID Login ha restituito errore: {error} ({error_description or ''})")
        return RedirectResponse(url=f"/?auth_error={err_msg}", status_code=302)

    tx_raw = request.cookies.get(OIDC_STATE_COOKIE_NAME)
    tx_data = verify_cookie_payload(tx_raw) if tx_raw else None
    if not tx_data or not code or not state or not hmac.compare_digest(state, tx_data["state"]):
        err_msg = urllib.parse.quote("Transazione OIDC AgID Login non valida o scaduta (state mismatch).")
        return RedirectResponse(url=f"/?auth_error={err_msg}", status_code=302)

    try:
        discovery = await get_agid_oidc_discovery()
        token_endpoint = discovery["token_endpoint"]
        jwks_uri = discovery["jwks_uri"]
        userinfo_endpoint = discovery.get("userinfo_endpoint")

        token_form = {
            "grant_type": "authorization_code",
            "code": code,
            "redirect_uri": tx_data["redirect_uri"],
            "client_id": AGID_LOGIN_CLIENT_ID,
            "code_verifier": tx_data["code_verifier"],
        }
        if AGID_LOGIN_CLIENT_SECRET:
            token_form["client_secret"] = AGID_LOGIN_CLIENT_SECRET

        async with httpx.AsyncClient(timeout=15.0) as client:
            token_resp = await client.post(
                token_endpoint,
                data=token_form,
                headers={"Content-Type": "application/x-www-form-urlencoded"},
            )
            token_resp.raise_for_status()
            tokens = token_resp.json()

            id_token = tokens.get("id_token")
            access_token = tokens.get("access_token")
            if not id_token:
                raise ValueError("Risposta token da AgID Login priva di id_token.")

            if jwks_uri not in _jwks_clients:
                _jwks_clients[jwks_uri] = jwt.PyJWKClient(jwks_uri)
            signing_key = _jwks_clients[jwks_uri].get_signing_key_from_jwt(id_token)

            claims = jwt.decode(
                id_token,
                signing_key.key,
                algorithms=["RS256", "RS384", "RS512", "ES256", "ES384"],
                audience=AGID_LOGIN_CLIENT_ID,
                issuer=discovery.get("issuer", AGID_LOGIN_ISSUER),
            )

            if claims.get("nonce") != tx_data["nonce"]:
                raise ValueError("Verifica nonce OIDC fallita.")

            if userinfo_endpoint and access_token:
                ui_resp = await client.get(
                    userinfo_endpoint,
                    headers={"Authorization": f"Bearer {access_token}"},
                )
                if ui_resp.status_code == 200:
                    claims.update(ui_resp.json())

        extracted = _extract_agid_claims(claims)
        if not extracted["fiscal_code"] or not CF_REGEX.match(extracted["fiscal_code"]):
            raise ValueError("Attributo codice fiscale non presente o non valido nell'asserzione AgID Login.")

        auth_instant = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        session_payload = {
            **extracted,
            "auth_instant": auth_instant,
            "mode": "OIDC_PRODUCTION",
        }

        session_cookie = sign_cookie_payload(session_payload, ttl_seconds=SESSION_TTL_SECONDS)
        resp = RedirectResponse(url="/", status_code=302)
        resp.delete_cookie(OIDC_STATE_COOKIE_NAME)
        resp.set_cookie(
            key=SESSION_COOKIE_NAME,
            value=session_cookie,
            max_age=SESSION_TTL_SECONDS,
            httponly=True,
            secure=COOKIE_SECURE,
            samesite="lax",
        )
        return resp

    except Exception as exc:
        err_msg = urllib.parse.quote(f"Errore verifica token AgID Login: {exc}")
        resp = RedirectResponse(url=f"/?auth_error={err_msg}", status_code=302)
        resp.delete_cookie(OIDC_STATE_COOKIE_NAME)
        return resp


@app.post("/api/auth/demo-session")
async def create_demo_agid_session(body: DemoAgidLoginRequest):
    if not AGID_LOGIN_DEMO_MODE:
        raise HTTPException(
            status_code=403,
            detail="Simulatore disabilitato in produzione (AGID_LOGIN_DEMO_MODE=false).",
        )

    scheme_map = {
        "SPID": ("SPID", "https://www.spid.gov.it/SpidL2"),
        "CIE": ("CIE (Carta d'Identità Elettronica)", "https://www.eid.gov.it/CieL2"),
        "eIDAS": ("eIDAS / FICEP", "http://eidas.europa.eu/LoA/substantial"),
    }
    scheme_label, acr_val = scheme_map[body.eid_scheme]
    auth_instant = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    session_payload = {
        "issuer": AGID_LOGIN_ISSUER,
        "origin_idp": body.origin_idp.strip(),
        "eid_scheme": scheme_label,
        "acr": acr_val,
        "assertion_id": f"agid-demo-{uuid.uuid4()}",
        "fiscal_code": body.fiscal_code,
        "given_name": body.given_name.strip(),
        "family_name": body.family_name.strip(),
        "email": "",
        "auth_instant": auth_instant,
        "mode": "AGID_LOGIN_DEMO",
    }

    session_cookie = sign_cookie_payload(session_payload, ttl_seconds=SESSION_TTL_SECONDS)
    resp = JSONResponse({"authenticated": True, "session": session_payload})
    resp.set_cookie(
        key=SESSION_COOKIE_NAME,
        value=session_cookie,
        max_age=SESSION_TTL_SECONDS,
        httponly=True,
        secure=COOKIE_SECURE,
        samesite="lax",
    )
    return resp


@app.post("/api/auth/logout")
async def agid_logout():
    resp = JSONResponse({"logged_out": True})
    resp.delete_cookie(SESSION_COOKIE_NAME)
    resp.delete_cookie(OIDC_STATE_COOKIE_NAME)
    return resp


# ------------------------------------------------------------------------------
# SOTTOMISSIONE UNICA (CLASSI 1-3 + TUTTE LE SCHEDE PCP ANAC) CON PROTOCOLLAZIONE
# ------------------------------------------------------------------------------

@app.post("/api/submit")
async def submit_checklist(data: SubmissionRequest, request: Request):
    session = require_agid_session(request)

    try:
        now_utc = datetime.now(timezone.utc)
        submitted_at = now_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        submission_id = str(uuid.uuid4())

        client_ip = request.client.host if request.client else "127.0.0.1"
        ua_raw = request.headers.get("user-agent", "unknown")
        ua_hash = compute_sha256(ua_raw.encode("utf-8"))

        with get_db() as conn:
            cur = conn.execute("SELECT COALESCE(MAX(id), 0) + 1 AS next_seq FROM submissions")
            next_seq = cur.fetchone()["next_seq"]

        scheme_upper = session["eid_scheme"].upper()
        scheme_tag = "CIE" if "CIE" in scheme_upper else ("EIDAS" if "EIDAS" in scheme_upper else "SPID")
        prefix = f"DEMO-{scheme_tag}" if AGID_LOGIN_DEMO_MODE else f"PAD-{scheme_tag}"
        protocol_number = f"{prefix}-{now_utc.year}-{next_seq:06d}"

        submission_metadata = {
            "submission_id": submission_id,
            "protocol_number": protocol_number,
            "rules_version": data.rules_version,
            "platform_name": data.platform_name,
            "platform_version": data.platform_version,
            "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
            "pcp_sheets_count": len(data.pcp_tests),
            "status": "DEMO_SUBMITTED_ART65_CAD" if AGID_LOGIN_DEMO_MODE else "SUBMITTED_ART65_CAD",
            "demo_mode": AGID_LOGIN_DEMO_MODE,
        }

        declarant_context = {
            "identity_provider": "AgID Login",
            "auth_session": {
                "protocol": "OIDC",
                "issuer": session["issuer"],
                "eid_scheme": session["eid_scheme"],
                "origin_idp": session["origin_idp"],
                "assertion_id": session["assertion_id"],
                "acr": session["acr"],
                "auth_instant": session["auth_instant"],
            },
            "subject": {
                "fiscal_code": session["fiscal_code"],
                "given_name": session["given_name"],
                "family_name": session["family_name"],
                "role": data.declarant_role,
            },
            "organization": {
                "legal_name": data.legal_name,
                "vat_or_tax_code": data.vat_or_tax_code,
                "pec": data.pec,
            },
        }

        pcp_dump = [r.model_dump() for r in data.pcp_tests]
        checklist_payload: Dict[str, Any] = {
            "rules_version": data.rules_version,
            "declaration_statement_accepted": True,
            "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
            "items": [item.model_dump() for item in data.items],
            "pcp_tests": pcp_dump,
            "pcp_validation_summary": validate_pcp_tests(pcp_dump, rules_version=data.rules_version),
        }

        canonical_bytes = canonicalize_jcs(checklist_payload)
        payload_sha256 = compute_sha256(canonical_bytes)

        pdfa_bytes = build_pdfa(
            meta=submission_metadata,
            declarant=declarant_context,
            payload=checklist_payload,
            payload_sha256=payload_sha256,
            submitted_at=submitted_at,
        )
        pdfa_sha256 = compute_sha256(pdfa_bytes)

        audit_trail = [
            {
                "event_timestamp": session["auth_instant"],
                "event_type": "AGID_LOGIN_OIDC_SUCCESS",
                "actor_ip": client_ip,
                "user_agent_hash": ua_hash,
                "details": f"Autenticazione federata AgID Login ({session['eid_scheme']} - {session['origin_idp']})",
            },
            *data.client_events,
            {
                "event_timestamp": submitted_at,
                "event_type": "ART65_SINGLE_SIGNATURE_CONFIRMATION",
                "actor_ip": client_ip,
                "user_agent_hash": ua_hash,
                "details": (
                    f"Protocollazione {protocol_number} e conferma esplicita unica per "
                    f"{data.rules_version} (Classi 1, 2, 3 e {len(pcp_dump)} schede PCP ANAC) ex art. 65 c. 1 lett. b) CAD"
                ),
            },
        ]

        final_record = {
            "submission_metadata": submission_metadata,
            "declarant_context": declarant_context,
            "checklist_payload": checklist_payload,
            "integrity_and_audit": {
                "canonicalization_alg": "RFC8785-JCS",
                "payload_sha256": payload_sha256,
                "generated_pdfa_sha256": pdfa_sha256,
                "submitted_at": submitted_at,
                "audit_trail": audit_trail,
            },
        }

        short_ver = "RT10" if data.rules_version == "PAD_1.0_CAP_3" else "RT20"
        filename_prefix = f"{protocol_number}_{short_ver}_C1_C3_PCP"
        json_file_path = ARTIFACTS_DIR / f"{submission_id}.json"
        pdf_file_path = ARTIFACTS_DIR / f"{submission_id}.pdf"

        json_file_path.write_text(json.dumps(final_record, indent=2, ensure_ascii=False), encoding="utf-8")
        pdf_file_path.write_bytes(pdfa_bytes)

        with get_db() as conn:
            conn.execute(
                """
                INSERT INTO submissions (
                    submission_id, protocol_number, rules_version, platform_name, platform_version,
                    legal_name, vat_or_tax_code, pec, declarant_cf, declarant_full_name,
                    declarant_role, auth_provider, payload_sha256, pdfa_sha256,
                    submitted_at, json_path, pdf_path
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    submission_id,
                    protocol_number,
                    data.rules_version,
                    data.platform_name,
                    data.platform_version,
                    data.legal_name,
                    data.vat_or_tax_code,
                    data.pec,
                    session["fiscal_code"],
                    f"{session['given_name']} {session['family_name']}",
                    data.declarant_role,
                    f"AgID Login ({session['eid_scheme']})",
                    payload_sha256,
                    pdfa_sha256,
                    submitted_at,
                    str(json_file_path),
                    str(pdf_file_path),
                ),
            )
            conn.commit()

        prune_old_demo_records()

        return {
            "record": final_record,
            "pdfa_base64": base64.b64encode(pdfa_bytes).decode("ascii"),
            "filename_prefix": filename_prefix,
        }

    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ------------------------------------------------------------------------------
# ARCHIVIO ISTANZE PROTOCOLLATE (SEPARATO PER AMBIENTE SPID / CIE) & DOWNLOAD
# ------------------------------------------------------------------------------

@app.get("/api/submissions")
async def list_submissions(
    request: Request,
    limit: int = 50,
    env: Optional[Literal["SPID", "CIE", "EIDAS"]] = None,
):
    safe_limit = max(1, min(limit, 200))
    session = get_current_agid_session(request)

    active_env = env
    if not active_env and session:
        sch = str(session.get("eid_scheme", "")).upper()
        if "CIE" in sch:
            active_env = "CIE"
        elif "EIDAS" in sch:
            active_env = "EIDAS"
        else:
            active_env = "SPID"

    with get_db() as conn:
        if active_env:
            rows = conn.execute(
                """
                SELECT submission_id, protocol_number, rules_version, platform_name, platform_version,
                       legal_name, vat_or_tax_code, declarant_cf, declarant_full_name,
                       auth_provider, payload_sha256, pdfa_sha256, submitted_at
                FROM submissions
                WHERE UPPER(auth_provider) LIKE ?
                ORDER BY id DESC
                LIMIT ?
                """,
                (f"%{active_env}%", safe_limit),
            ).fetchall()
        else:
            rows = conn.execute(
                """
                SELECT submission_id, protocol_number, rules_version, platform_name, platform_version,
                       legal_name, vat_or_tax_code, declarant_cf, declarant_full_name,
                       auth_provider, payload_sha256, pdfa_sha256, submitted_at
                FROM submissions
                ORDER BY id DESC
                LIMIT ?
                """,
                (safe_limit,),
            ).fetchall()
    return {"items": [dict(r) for r in rows]}


@app.get("/api/submissions/{submission_id}/download/{artifact_type}")
async def download_submission_artifact(submission_id: str, artifact_type: Literal["pdf", "json"]):
    with get_db() as conn:
        row = conn.execute(
            "SELECT protocol_number, rules_version, json_path, pdf_path FROM submissions WHERE submission_id = ?",
            (submission_id,),
        ).fetchone()
    if not row:
        raise HTTPException(status_code=404, detail="Istanza non trovata nel registro.")

    short_ver = "RT10" if row["rules_version"] == "PAD_1.0_CAP_3" else "RT20"
    if artifact_type == "pdf":
        p = Path(row["pdf_path"])
        if not p.exists():
            raise HTTPException(status_code=404, detail="File PDF/A-2b non disponibile su disco.")
        return FileResponse(p, media_type="application/pdf", filename=f"{row['protocol_number']}_{short_ver}.pdf")

    p = Path(row["json_path"])
    if not p.exists():
        raise HTTPException(status_code=404, detail="File JSON non disponibile su disco.")
    return FileResponse(p, media_type="application/json", filename=f"{row['protocol_number']}_{short_ver}.json")


# ------------------------------------------------------------------------------
# VERIFICA INTEGRITÀ CRITTOGRAFICA E RISCONTRO REGISTRO
# ------------------------------------------------------------------------------

@app.post("/api/verify")
async def verify_artifacts(
    json_file: UploadFile = File(...),
    pdf_file: Optional[UploadFile] = File(None),
):
    try:
        raw_json = await json_file.read()
        record = json.loads(raw_json.decode("utf-8"))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"File JSON non valido: {exc}")

    if "checklist_payload" not in record or "integrity_and_audit" not in record:
        raise HTTPException(
            status_code=400,
            detail="Struttura JSON non riconosciuta: mancano 'checklist_payload' o 'integrity_and_audit'.",
        )

    audit_block = record["integrity_and_audit"]
    meta_block = record.get("submission_metadata", {})
    declared_payload_hash = audit_block.get("payload_sha256", "")
    recomputed_payload_hash = compute_sha256(canonicalize_jcs(record["checklist_payload"]))
    json_valid = (declared_payload_hash == recomputed_payload_hash)

    archive_check = None
    sub_id = meta_block.get("submission_id")
    if sub_id:
        with get_db() as conn:
            row = conn.execute(
                "SELECT protocol_number, payload_sha256, pdfa_sha256, submitted_at FROM submissions WHERE submission_id = ?",
                (sub_id,),
            ).fetchone()
        if row:
            archive_check = {
                "found_in_registry": True,
                "protocol_number": row["protocol_number"],
                "registered_at": row["submitted_at"],
                "registry_hash_match": (row["payload_sha256"] == recomputed_payload_hash),
            }

    pdf_check = None
    if pdf_file is not None and pdf_file.filename:
        raw_pdf = await pdf_file.read()
        recomputed_pdf_hash = compute_sha256(raw_pdf)
        declared_pdf_hash = audit_block.get("generated_pdfa_sha256")
        pdf_binary_match = (declared_pdf_hash == recomputed_pdf_hash)

        xmp_part = None
        xmp_conformance = None
        xmp_description = ""
        xmp_hash_match = False

        try:
            with pikepdf.open(io.BytesIO(raw_pdf)) as pdf:
                with pdf.open_metadata() as meta:
                    xmp_part = meta.get("pdfaid:part")
                    xmp_conformance = meta.get("pdfaid:conformance")
                    xmp_description = str(meta.get("dc:description") or "")
                    xmp_hash_match = (recomputed_payload_hash in xmp_description)
        except Exception as pdf_exc:
            raise HTTPException(status_code=400, detail=f"Impossibile leggere il PDF: {pdf_exc}")

        pdf_check = {
            "filename": pdf_file.filename,
            "declared_pdfa_sha256": declared_pdf_hash,
            "recomputed_pdfa_sha256": recomputed_pdf_hash,
            "binary_hash_match": pdf_binary_match,
            "pdfa_part": xmp_part,
            "pdfa_conformance": xmp_conformance,
            "xmp_description": xmp_description,
            "xmp_payload_hash_match": xmp_hash_match,
            "overall_pdf_valid": pdf_binary_match and xmp_hash_match and (xmp_part == "2"),
        }

    overall_valid = (
        json_valid
        and (pdf_check["overall_pdf_valid"] if pdf_check else True)
        and (archive_check["registry_hash_match"] if archive_check else True)
    )

    return {
        "overall_valid": overall_valid,
        "submission_metadata": meta_block,
        "declarant_context": record.get("declarant_context", {}),
        "json_verification": {
            "filename": json_file.filename,
            "canonicalization_alg": audit_block.get("canonicalization_alg", "RFC8785-JCS"),
            "declared_payload_sha256": declared_payload_hash,
            "recomputed_payload_sha256": recomputed_payload_hash,
            "payload_hash_match": json_valid,
        },
        "archive_verification": archive_check,
        "pdf_verification": pdf_check,
    }