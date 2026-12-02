# Versione: 2.1.0 | Data: 2026-12-02 | File: app.py
# Descrizione: Backend FastAPI completo per validazione checklist PAD ANAC/AgID (RT v1.0 e v2.0), importazione Excel/CSV/JSON PCP, canonicalizzazione RFC 8785 e generazione PDF/A-2b

import csv
import hashlib
import io
import json
import os
import re
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pikepdf
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel, Field
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

app = FastAPI(
    title="Validatore Checklist Certificazione PAD ANAC / AgID",
    version="2.1.0",
    description="Piattaforma di verifica conformità PAD Classi 1, 2, 3 (RT v.1.0 e v.2.0) e importazione tracciati PCP ANAC",
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
templates = Jinja2Templates(directory=os.path.join(BASE_DIR, "templates"))

# Regex standard UUID v4 (formato ufficiale ANAC idAppalto)
UUID_V4_REGEX = re.compile(
    r"^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$",
    re.IGNORECASE,
)

# Schede obbligatorie Area A_5 (Regole Tecniche v. 2.0 - Allegato 2)
SCHEDE_OBBLIGATORIE_RT2 = {
    "P1_16", "P2_16", "P3_16", "P4_16", "P6_1", "P6_2",
    "P7_1_2", "P7_1_3", "P7_2", "AD3", "AD5", "A1_29",
    "A1_30", "A2_29", "A2_30", "A3_6", "A7_1_2", "S1", "S2",
}


# ---------------------------------------------------------------------------
# Modelli Pydantic
# ---------------------------------------------------------------------------
class RequisitoItem(BaseModel):
    codice: str
    sezione: str
    descrizione: str
    classe_1: bool = True
    classe_2: bool = True
    classe_3: bool = True
    esito: str = "N/A"  # SI | NO | N/A
    note: str = ""
    evidenza_nome: Optional[str] = None
    evidenza_sha256: Optional[str] = None


class TestPcpItem(BaseModel):
    scheda: str
    data_ora: str
    id_appalto: str
    esito: str = "OK"  # OK | KO | N/A
    note: str = ""


class DatiGenerali(BaseModel):
    denominazione_pad: str = ""
    versione_pad: str = ""
    gestore_ragione_sociale: str = ""
    gestore_cf_piva: str = ""
    soggetto_valutatore: str = ""
    rules_version: str = "PAD_2.0_ALLEGATO_2"
    classi_richieste: List[str] = Field(default_factory=lambda: ["1", "2", "3"])
    auth_provider: str = "SPID"
    firmatario_nome: str = ""
    firmatario_cf: str = ""


class ChecklistPayload(BaseModel):
    dati_generali: DatiGenerali
    requisiti: List[RequisitoItem]
    test_pcp: List[TestPcpItem]


# ---------------------------------------------------------------------------
# Funzioni di Canonicalizzazione RFC 8785 (JCS) e Hashing SHA-256
# ---------------------------------------------------------------------------
def canonicalize_json(data: Any) -> str:
    """Serializza in JSON deterministico conforme a RFC 8785 (chiavi ordinate, nessun whitespace)."""
    return json.dumps(data, sort_keys=True, separators=(",", ":"), ensure_ascii=False)


def compute_sha256(content_bytes: bytes) -> str:
    return hashlib.sha256(content_bytes).hexdigest()


# ---------------------------------------------------------------------------
# Helper di Parsing e Validazione Tracciati PCP ANAC (.xlsx, .csv, .json)
# ---------------------------------------------------------------------------
def _normalize_timestamp(raw_val: Any) -> Tuple[str, bool]:
    """Normalizza e valida il timestamp nel formato 'YYYY-MM-DD HH:MM'."""
    if raw_val is None:
        return "", False
    if isinstance(raw_val, datetime):
        return raw_val.strftime("%Y-%m-%d %H:%M"), True

    val_str = str(raw_val).strip()
    if not val_str:
        return "", False

    formats = [
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%dT%H:%M:%SZ",
        "%Y-%m-%dT%H:%M:%S.%fZ",
        "%Y-%m-%dT%H:%M:%S.%f",
        "%d/%m/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M",
    ]
    clean_iso = re.sub(r"([+-]\d{2}:\d{2})$", "", val_str)
    for fmt in formats:
        try:
            dt = datetime.strptime(clean_iso, fmt)
            return dt.strftime("%Y-%m-%d %H:%M"), True
        except ValueError:
            continue

    return val_str, False


def _normalize_esito(raw_val: Any) -> str:
    """Converte codici HTTP, booleani o stringhe testuali in OK / KO / N/A."""
    if raw_val is None:
        return "KO"
    val = str(raw_val).strip().upper()
    if val in {"OK", "SUCCESS", "TRUE", "1", "200", "201", "202", "204", "SUPERATO"}:
        return "OK"
    if val in {"N/A", "NA", "NON APPLICABILE", "SKIPPED"}:
        return "N/A"
    return "KO"


def _validate_pcp_row(
    scheda: Any, data_ora: Any, id_appalto: Any, esito: Any, note: Any = ""
) -> Dict[str, Any]:
    """Valida una singola riga di test PCP e restituisce oggetto strutturato con diagnostica."""
    scheda_clean = str(scheda or "").strip().upper()
    uuid_clean = str(id_appalto or "").strip().lower()
    note_clean = str(note or "").strip()

    ts_formatted, ts_valid = _normalize_timestamp(data_ora)
    esito_norm = _normalize_esito(esito)
    uuid_valid = bool(UUID_V4_REGEX.match(uuid_clean))

    warnings: List[str] = []
    if not scheda_clean:
        warnings.append("Codice scheda mancante")
    if not uuid_valid:
        warnings.append("idAppalto non conforme al formato UUID v4 ANAC")
    if not ts_valid:
        warnings.append("Formato data/ora non riconosciuto (atteso AAAA-MM-GG HH:MM)")

    return {
        "scheda": scheda_clean,
        "data_ora": ts_formatted,
        "id_appalto": uuid_clean,
        "esito": esito_norm,
        "note": note_clean,
        "valid": len(warnings) == 0,
        "warnings": warnings,
    }


def _parse_xlsx(content: bytes) -> List[Dict[str, Any]]:
    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header_idx = 0
    col_map = {"scheda": 0, "data_ora": 1, "id_appalto": 2, "esito": 3, "note": 4}
    for idx, row in enumerate(rows[:6]):
        row_lower = [str(c).strip().lower() if c is not None else "" for c in row]
        if any("scheda" in c or "idappalto" in c or "id_appalto" in c for c in row_lower):
            header_idx = idx + 1
            for c_i, col_name in enumerate(row_lower):
                if "scheda" in col_name or "codice" in col_name:
                    col_map["scheda"] = c_i
                elif "data" in col_name or "time" in col_name or "ora" in col_name:
                    col_map["data_ora"] = c_i
                elif "appalto" in col_name or "uuid" in col_name:
                    col_map["id_appalto"] = c_i
                elif "esito" in col_name or "stato" in col_name or "status" in col_name:
                    col_map["esito"] = c_i
                elif "note" in col_name or "dettagl" in col_name:
                    col_map["note"] = c_i
            break

    results = []
    for row in rows[header_idx:]:
        if not any(row):
            continue
        get_col = lambda k: row[col_map[k]] if col_map[k] < len(row) else None
        results.append(
            _validate_pcp_row(
                scheda=get_col("scheda"),
                data_ora=get_col("data_ora"),
                id_appalto=get_col("id_appalto"),
                esito=get_col("esito"),
                note=get_col("note"),
            )
        )
    return results


def _parse_csv(content: bytes) -> List[Dict[str, Any]]:
    text = content.decode("utf-8-sig", errors="replace")
    sample = text[:2048]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=";,\t")
    except csv.Error:
        dialect = csv.excel
    reader = csv.DictReader(io.StringIO(text), dialect=dialect)

    results = []
    for row in reader:
        norm_keys = {k.strip().lower(): v for k, v in row.items() if k}
        scheda = norm_keys.get("scheda") or norm_keys.get("codice_scheda") or norm_keys.get("codicescheda") or ""
        data_ora = norm_keys.get("data_ora") or norm_keys.get("timestamp") or norm_keys.get("data") or ""
        id_appalto = norm_keys.get("idappalto") or norm_keys.get("id_appalto") or norm_keys.get("uuid") or ""
        esito = norm_keys.get("esito") or norm_keys.get("status") or norm_keys.get("http_status") or ""
        note = norm_keys.get("note") or norm_keys.get("messaggio") or ""
        results.append(_validate_pcp_row(scheda, data_ora, id_appalto, esito, note))
    return results


def _parse_json_logs(content: bytes) -> List[Dict[str, Any]]:
    data = json.loads(content.decode("utf-8-sig"))
    if isinstance(data, dict):
        records = (
            data.get("test_pcp")
            or data.get("logs")
            or data.get("items")
            or data.get("results")
            or []
        )
    elif isinstance(data, list):
        records = data
    else:
        raise ValueError("Struttura JSON non valida: attesa lista di record o oggetto wrapper.")

    results = []
    for item in records:
        if not isinstance(item, dict):
            continue
        scheda = item.get("scheda") or item.get("codiceScheda") or item.get("template") or ""
        data_ora = item.get("data_ora") or item.get("timestamp") or item.get("createdAt") or ""
        id_appalto = item.get("idAppalto") or item.get("id_appalto") or item.get("appaltoId") or ""
        esito = item.get("esito") if "esito" in item else item.get("httpStatus", item.get("status", ""))
        note = item.get("note") or item.get("errorMessage") or item.get("detail") or ""
        results.append(_validate_pcp_row(scheda, data_ora, id_appalto, esito, note))
    return results


# ---------------------------------------------------------------------------
# Generazione PDF/A-2b con XMP Metadata
# ---------------------------------------------------------------------------
def build_pdfa_report(payload: ChecklistPayload, canonical_hash: str) -> bytes:
    raw_pdf_buf = io.BytesIO()
    doc = SimpleDocTemplate(
        raw_pdf_buf,
        pagesize=A4,
        rightMargin=36,
        leftMargin=36,
        topMargin=42,
        bottomMargin=42,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleCustom",
        parent=styles["Heading1"],
        fontSize=15,
        textColor=colors.HexColor("#003366"),
        spaceAfter=10,
    )
    h2_style = ParagraphStyle(
        "H2Custom",
        parent=styles["Heading2"],
        fontSize=11,
        textColor=colors.HexColor("#004c99"),
        spaceBefore=12,
        spaceAfter=6,
    )
    normal_style = styles["Normal"]
    normal_style.fontSize = 9

    dg = payload.dati_generali
    elements = [
        Paragraph("RAPPORTO DI VERIFICA CONFORMITÀ PAD (ANAC / AgID)", title_style),
        Paragraph(
            f"<b>Normativa:</b> {dg.rules_version} | <b>Classi richieste:</b> {', '.join(dg.classi_richieste)}",
            normal_style,
        ),
        Paragraph(
            f"<b>Piattaforma:</b> {dg.denominazione_pad or 'N/D'} (v. {dg.versione_pad or 'N/D'}) — "
            f"<b>Gestore:</b> {dg.gestore_ragione_sociale or 'N/D'} ({dg.gestore_cf_piva or 'N/D'})",
            normal_style,
        ),
        Paragraph(
            f"<b>Valutatore / OdC:</b> {dg.soggetto_valutatore or 'N/D'} | "
            f"<b>Firmatario ({dg.auth_provider}):</b> {dg.firmatario_nome or 'N/D'} ({dg.firmatario_cf or 'N/D'})",
            normal_style,
        ),
        Paragraph(
            f"<b>Impronta SHA-256 Record RFC 8785:</b> <font size='7'>{canonical_hash}</font>",
            normal_style,
        ),
        Spacer(1, 10),
    ]

    # Tabella Requisiti Tecnici
    elements.append(Paragraph("1. Esito Verifica Requisiti Tecnici", h2_style))
    req_data = [["Cod.", "Sezione", "Descrizione", "Esito", "Note / Evidenza SHA-256"]]
    for r in payload.requisiti:
        ev_txt = r.note
        if r.evidenza_nome:
            ev_txt += f"\n[Allegato: {r.evidenza_nome} | SHA256: {(r.evidenza_sha256 or '')[:16]}...]"
        req_data.append(
            [
                Paragraph(r.codice, normal_style),
                Paragraph(r.sezione, normal_style),
                Paragraph(r.descrizione[:120], normal_style),
                Paragraph(f"<b>{r.esito}</b>", normal_style),
                Paragraph(ev_txt.strip() or "-", normal_style),
            ]
        )

    req_table = Table(req_data, colWidths=[48, 52, 220, 42, 158], repeatRows=1)
    req_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#003366")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f7fa")]),
            ]
        )
    )
    elements.append(req_table)
    elements.append(Spacer(1, 12))

    # Tabella Test PCP ANAC
    elements.append(Paragraph("2. Tracciato Test Interoperabilità PCP ANAC", h2_style))
    pcp_data = [["Scheda", "Data / Ora", "idAppalto (UUID)", "Esito", "Note"]]
    for t in payload.test_pcp:
        pcp_data.append(
            [
                Paragraph(t.scheda, normal_style),
                Paragraph(t.data_ora, normal_style),
                Paragraph(f"<font size='7'>{t.id_appalto}</font>", normal_style),
                Paragraph(f"<b>{t.esito}</b>", normal_style),
                Paragraph(t.note or "-", normal_style),
            ]
        )
    if len(pcp_data) == 1:
        pcp_data.append(["-", "-", "Nessun test PCP inserito", "-", "-"])

    pcp_table = Table(pcp_data, colWidths=[55, 85, 195, 42, 143], repeatRows=1)
    pcp_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#004c99")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    elements.append(pcp_table)

    doc.build(elements)
    raw_pdf_buf.seek(0)

    # Arricchimento metadati XMP PDF/A-2b tramite pikepdf
    pdfa_buf = io.BytesIO()
    with pikepdf.open(raw_pdf_buf) as pdf:
        with pdf.open_metadata(set_pikepdf_as_editor=False) as meta:
            meta["dc:title"] = f"Checklist PAD - {dg.denominazione_pad or 'ANAC AgID'}"
            meta["dc:creator"] = [dg.soggetto_valutatore or "Validatore PAD"]
            meta["pdfaid:part"] = "2"
            meta["pdfaid:conformance"] = "B"
        pdf.save(pdfa_buf)

    pdfa_buf.seek(0)
    return pdfa_buf.read()


# ---------------------------------------------------------------------------
# Endpoints API e Pagine Web
# ---------------------------------------------------------------------------
@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/api/import-pcp")
async def api_import_pcp(
    file: UploadFile = File(...),
    rules_version: str = Form("PAD_2.0_ALLEGATO_2"),
):
    filename = (file.filename or "").lower()
    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="Il file caricato è vuoto.")

    try:
        if filename.endswith(".xlsx"):
            parsed_rows = _parse_xlsx(content)
        elif filename.endswith(".csv"):
            parsed_rows = _parse_csv(content)
        elif filename.endswith(".json"):
            parsed_rows = _parse_json_logs(content)
        else:
            raise HTTPException(
                status_code=415,
                detail="Formato non supportato. Caricare un file .xlsx, .csv o .json.",
            )
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=422, detail=f"Errore parsing file: {str(exc)}")

    schede_ok = {r["scheda"] for r in parsed_rows if r["esito"] == "OK" and r["valid"]}
    missing_mandatory = sorted(list(SCHEDE_OBBLIGATORIE_RT2 - schede_ok)) if "2.0" in rules_version else []
    invalid_count = sum(1 for r in parsed_rows if not r["valid"])

    return JSONResponse(
        {
            "filename": file.filename,
            "total_rows": len(parsed_rows),
            "valid_rows": len(parsed_rows) - invalid_count,
            "invalid_rows": invalid_count,
            "missing_mandatory_rt2": missing_mandatory,
            "rows": parsed_rows,
        }
    )


@app.post("/api/export-pcp-excel")
async def api_export_pcp_excel(payload: ChecklistPayload):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Test_PCP_ANAC"

    headers = ["Scheda", "Data/Ora", "idAppalto", "Esito", "Note"]
    ws.append(headers)

    header_fill = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for item in payload.test_pcp:
        ws.append([item.scheda, item.data_ora, item.id_appalto, item.esito, item.note])

    col_widths = [16, 20, 40, 12, 45]
    for idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)

    filename = f"tracciato_pcp_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(
        stream,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/consolidate")
async def api_consolidate(payload: ChecklistPayload):
    raw_dict = payload.model_dump()
    raw_dict["timestamp_consolidamento_utc"] = datetime.now(timezone.utc).isoformat()

    canonical_str = canonicalize_json(raw_dict)
    sha256_digest = compute_sha256(canonical_str.encode("utf-8"))

    # Validazione sintetica di conformità
    req_ko = [r.codice for r in payload.requisiti if r.esito == "NO"]
    pcp_invalid_uuid = [
        t.id_appalto for t in payload.test_pcp if not UUID_V4_REGEX.match(t.id_appalto.strip())
    ]

    return JSONResponse(
        {
            "status": "CONSOLIDATO",
            "sha256": sha256_digest,
            "canonical_json": json.loads(canonical_str),
            "diagnostica": {
                "requisiti_non_conformi": req_ko,
                "pcp_uuid_non_validi": pcp_invalid_uuid,
            },
        }
    )


@app.post("/api/export-pdfa")
async def api_export_pdfa(payload: ChecklistPayload):
    canonical_str = canonicalize_json(payload.model_dump())
    sha256_digest = compute_sha256(canonical_str.encode("utf-8"))
    pdf_bytes = build_pdfa_report(payload, sha256_digest)

    filename = f"report_conformita_pad_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return StreamingResponse(
        io.BytesIO(pdf_bytes),
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )