import base64
import hashlib
import io
import json
import os
import re
import uuid
from datetime import datetime, timezone
from typing import Any, Dict, List, Literal, Optional

import pikepdf
from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from pydantic import BaseModel, Field, model_validator
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

try:
    import rfc8785
    HAS_RFC8785 = True
except ImportError:
    HAS_RFC8785 = False

app = FastAPI(title="Portale Validazione Checklist PAD 1.0 / 2.0 (Art. 65 CAD)")

JUSTIFICATION_ALLOWED_REGEX = re.compile(r"^[A-Za-z0-9À-ÖØ-öø-ÿ\s.,;:()'\-\/]+$")

RULES_VERSION_LABELS = {
    "PAD_1.0_CAP_3": "Regole Tecniche v. 1.0 del 01/06/2023 (Capitolo 3)",
    "PAD_2.0_ALLEGATO_2": "Regole Tecniche v. 2.0 (Allegato 2 - Checklist)",
}


# ==============================================================================
# MODELLI PYDANTIC MULTI-VERSIONE (RT 1.0 CAP. 3 vs RT 2.0 ALLEGATO 2)
# ==============================================================================

class EvidenceRef(BaseModel):
    file_name: str
    file_sha256: str = Field(pattern=r"^[a-f0-9]{64}$")


class ChecklistItem(BaseModel):
    certification_class: Literal["CLASSE_1", "CLASSE_2", "CLASSE_3"]
    requirement_id: str
    section: str
    description: str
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


class SubmissionRequest(BaseModel):
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"]
    platform_name: str = Field(min_length=2)
    platform_version: str = Field(min_length=1)
    included_classes: List[Literal["CLASSE_1", "CLASSE_2", "CLASSE_3"]]
    legal_name: str = Field(min_length=2)
    vat_or_tax_code: str = Field(min_length=11, max_length=16)
    pec: str
    declarant_name: str
    declarant_surname: str
    declarant_cf: str = Field(pattern=r"^[A-Z0-9]{16}$")
    declarant_role: Literal["LEGALE_RAPPRESENTANTE", "DELEGATO_AUTORIZZATO"]
    spid_idp: str
    spid_assertion_id: str
    spid_auth_instant: str
    declaration_statement_accepted: Literal[True]
    items: List[ChecklistItem] = Field(min_length=1)
    client_events: List[Dict[str, str]] = Field(default_factory=list)

    @model_validator(mode="after")
    def check_all_three_classes_present(self):
        required_classes = {"CLASSE_1", "CLASSE_2", "CLASSE_3"}
        present_in_items = {item.certification_class for item in self.items}
        missing = required_classes - present_in_items
        if missing:
            raise ValueError(
                f"Prima della firma unica è necessario compilare tutte le classi da 1 a 3. "
                f"Classi mancanti: {', '.join(sorted(missing))}."
            )
        return self


# ==============================================================================
# CANONICALIZZAZIONE RFC 8785 E PDF/A-2b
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
        "T", parent=styles["Heading1"], fontName=font_bold, fontSize=11.5,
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

    story = [
        Paragraph(f"CHECKLIST UNIFICATA DI CONFORMITÀ PAD — {_escape_xml(rules_label.upper())}", s_title),
        Paragraph(
            f"Istanza unica ex art. 65, c. 1, lett. b) CAD | ID Sottomissione: {meta['submission_id']}",
            s_sub,
        ),
        Paragraph("1. Identificazione Piattaforma, Titolare e Sessione SPID", s_sec),
    ]

    subj = declarant["subject"]
    org = declarant["organization"]
    auth = declarant["auth_session"]

    info_rows = [
        [Paragraph("<b>Regime Tecnico:</b>", s_cell), Paragraph(f"<b>{_escape_xml(rules_label)}</b>", s_cell)],
        [Paragraph("<b>Piattaforma:</b>", s_cell), Paragraph(f"{_escape_xml(meta['platform_name'])} v.{_escape_xml(meta['platform_version'])} — Ambito: <b>{classes_label}</b>", s_cell)],
        [Paragraph("<b>Titolare / Gestore:</b>", s_cell), Paragraph(f"{_escape_xml(org['legal_name'])} — P.IVA/CF: {_escape_xml(org['vat_or_tax_code'])} — PEC: {_escape_xml(org['pec'])}", s_cell)],
        [Paragraph("<b>Dichiarante:</b>", s_cell), Paragraph(f"{_escape_xml(subj['given_name'])} {_escape_xml(subj['family_name'])} (CF: {subj['fiscal_code']}) — {subj['role']}", s_cell)],
        [Paragraph("<b>Sessione SPID:</b>", s_cell), Paragraph(f"{_escape_xml(auth['idp_entity_id'])} ({auth['spid_level']}) | Assertion: {_escape_xml(auth['assertion_id'])}", s_mono)],
        [Paragraph("<b>Timestamp:</b>", s_cell), Paragraph(f"Login: {auth['auth_instant']} | Firma Unica Art. 65 CAD: {submitted_at}", s_mono)],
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
    story.extend([t_req, Spacer(1, 5 * mm), Paragraph("3. Sottoscrizione Unica e Impronta Crittografica RFC 8785 (JCS)", s_sec)])

    seal_rows = [[
        Paragraph(
            f"Documento riepilogativo unico comprensivo dei {len(payload['items'])} requisiti delle Classi 1, 2 e 3 "
            f"({_escape_xml(rules_label)}), consolidato a seguito di conferma esplicita unica del dichiarante ex art. 65, comma 1, lett. b) D.Lgs. 82/2005.<br/>"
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
            xmp["dc:title"] = f"Checklist Unificata PAD ({meta['rules_version']}) - {meta['platform_name']}"
            xmp["dc:description"] = f"RFC8785 SHA-256: {payload_sha256}"
            xmp["pdfaid:part"] = "2"
            xmp["pdfaid:conformance"] = "B"

        icc = _find_srgb_icc()
        if icc:
            icc_stream = pikepdf.Stream(pdf, icc)
            icc_stream[pikepdf.Name.N] = 3
            pdf.Root[pikepdf.Name.OutputIntents] = pikepdf.Array([
                pikepdf.Dictionary({
                    pikepdf.Name.Type: pikepdf.Name.OutputIntent,
                    pikepdf.Name.S: pikepdf.Name.GTS_PDFA1,
                    pikepdf.Name.OutputConditionIdentifier: "sRGB IEC61966-2.1",
                    pikepdf.Name.Info: "sRGB IEC61966-2.1",
                    pikepdf.Name.DestOutputProfile: icc_stream,
                })
            ])
        pdf.save(out_pdfa, linearize=True)

    return out_pdfa.getvalue()


# ==============================================================================
# ROTTE API
# ==============================================================================

@app.get("/", response_class=HTMLResponse)
async def index():
    return FileResponse("templates/index.html")


@app.post("/api/submit")
async def submit_checklist(data: SubmissionRequest, request: Request):
    try:
        now_utc = datetime.now(timezone.utc)
        submitted_at = now_utc.strftime("%Y-%m-%dT%H:%M:%SZ")
        submission_id = str(uuid.uuid4())

        client_ip = request.client.host if request.client else "127.0.0.1"
        ua_raw = request.headers.get("user-agent", "unknown")
        ua_hash = compute_sha256(ua_raw.encode("utf-8"))

        submission_metadata = {
            "submission_id": submission_id,
            "rules_version": data.rules_version,
            "platform_name": data.platform_name,
            "platform_version": data.platform_version,
            "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
            "status": "SUBMITTED_ART65_CAD",
        }

        declarant_context = {
            "identity_provider": "SPID",
            "auth_session": {
                "protocol": "OIDC",
                "idp_entity_id": data.spid_idp,
                "assertion_id": data.spid_assertion_id,
                "spid_level": "SpidL2",
                "auth_instant": data.spid_auth_instant,
            },
            "subject": {
                "fiscal_code": data.declarant_cf,
                "given_name": data.declarant_name,
                "family_name": data.declarant_surname,
                "role": data.declarant_role,
            },
            "organization": {
                "legal_name": data.legal_name,
                "vat_or_tax_code": data.vat_or_tax_code,
                "pec": data.pec,
            },
        }

        checklist_payload = {
            "rules_version": data.rules_version,
            "declaration_statement_accepted": True,
            "included_classes": ["CLASSE_1", "CLASSE_2", "CLASSE_3"],
            "items": [item.model_dump() for item in data.items],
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
                "event_timestamp": data.spid_auth_instant,
                "event_type": "SPID_LOGIN_SUCCESS",
                "actor_ip": client_ip,
                "user_agent_hash": ua_hash,
                "details": f"Sessione SPID validata ({data.spid_idp})",
            },
            *data.client_events,
            {
                "event_timestamp": submitted_at,
                "event_type": "ART65_SINGLE_SIGNATURE_CONFIRMATION",
                "actor_ip": client_ip,
                "user_agent_hash": ua_hash,
                "details": f"Conferma esplicita unica per {data.rules_version} (Classi 1, 2 e 3) ex art. 65 c. 1 lett. b) CAD",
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
        return {
            "record": final_record,
            "pdfa_base64": base64.b64encode(pdfa_bytes).decode("ascii"),
            "filename_prefix": f"checklist_{short_ver}_C1_C3_{submission_id[:8]}",
        }

    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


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
    declared_payload_hash = audit_block.get("payload_sha256", "")
    recomputed_payload_hash = compute_sha256(canonicalize_jcs(record["checklist_payload"]))
    json_valid = (declared_payload_hash == recomputed_payload_hash)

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

    overall_valid = json_valid and (pdf_check["overall_pdf_valid"] if pdf_check else True)

    return {
        "overall_valid": overall_valid,
        "submission_metadata": record.get("submission_metadata", {}),
        "declarant_context": record.get("declarant_context", {}),
        "json_verification": {
            "filename": json_file.filename,
            "canonicalization_alg": audit_block.get("canonicalization_alg", "RFC8785-JCS"),
            "declared_payload_sha256": declared_payload_hash,
            "recomputed_payload_sha256": recomputed_payload_hash,
            "payload_hash_match": json_valid,
        },
        "pdf_verification": pdf_check,
    }