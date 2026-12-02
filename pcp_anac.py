# Version: 2.7.0 | Date: 2026-12-02 | File: pcp_anac.py
# Description: Catalogo schede PCP ANAC, validazione sintattica/semantica (UUID v4, ISO-8601),
#              export Excel e importazione diretta da Excel (.xlsx) e log PDND-PCP (.csv / .json).

import csv
import io
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Set, Tuple

import openpyxl

PCP_CATALOG: Dict[str, Dict[str, Any]] = {
    "A_1": {
        "nome": "A_1 - Pianificazione",
        "criterio_v2": "Almeno 1 scheda OK in PL1 o PL2",
        "criterio_v1": "Almeno 1 scheda OK in PL1 o PL2 (se area dichiarata)",
        "famiglie": {
            "A_1 - PL1": ["PL1_1", "PL1_2", "PL1_3", "PL1_4", "PL1_5", "PL1_6", "PL1_7", "PL1_8", "PL1_9"],
            "A_1 - PL2": ["PL2_1", "PL2_2", "PL2_3", "PL2_7", "PL2_8", "PL2_9"],
            "A_1 - P7": ["P7_3"],
            "A_1 - P1": ["P1_15_1"],
        },
    },
    "A_2": {
        "nome": "A_2 - Affidamento",
        "criterio_v2": "Almeno 1 scheda OK in AD1, AD2, AD3 o AD4",
        "criterio_v1": "Almeno 1 scheda OK in AD1, AD2, AD3 o AD4 (se area dichiarata)",
        "famiglie": {
            "A_2 - A3": ["A3_6"],
            "A_2 - AD1": ["AD1_25", "AD1_26", "AD1_27", "AD1_28"],
            "A_2 - AD2": ["AD2_25", "AD2_26", "AD2_27", "AD2_28"],
            "A_2 - AD3": ["AD3"],
            "A_2 - AD4": ["AD4"],
            "A_2 - AD5": ["AD5"],
        },
    },
    "A_3": {
        "nome": "A_3 - Pubblicazione",
        "criterio_v2": "Almeno 1 scheda OK in P1, P2, P3 o P4",
        "criterio_v1": "Almeno 1 scheda OK in P1, P2, P3 o P4 (se area dichiarata)",
        "famiglie": {
            "A_3 - P1": [
                "P1_10", "P1_11", "P1_12", "P1_13", "P1_14", "P1_15_2", "P1_16",
                "P1_17", "P1_18", "P1_19", "P1_20", "P1_21", "P1_23", "P1_24",
            ],
            "A_3 - P2": [
                "P2_10", "P2_11", "P2_12", "P2_13", "P2_14", "P2_16", "P2_17",
                "P2_18", "P2_19", "P2_20", "P2_21", "P2_23", "P2_24",
            ],
            "A_3 - P3": ["P3_1", "P3_2", "P3_3", "P3_4", "P3_5"],
            "A_3 - P4": ["P4_1", "P4_2", "P4_3", "P4_4", "P4_5", "P4_6"],
            "A_3 - P5": ["P5"],
            "A_3 - P6": ["P6_1", "P6_2"],
            "A_3 - P7": ["P7_1_1", "P7_1_2", "P7_1_3", "P7_2"],
        },
    },
    "A_4": {
        "nome": "A_4 - Aggiudicazione",
        "criterio_v2": "Tutte S1, S2, S3 + almeno 1 tra A1, A2, A3",
        "criterio_v1": "Tutte S1, S2, S3 + almeno 1 tra A1, A2, A3 (se area dichiarata)",
        "famiglie": {
            "A_4 - S3": ["S3"],
            "A_4 - A1": ["A1_29", "A1_30", "A1_31", "A1_32", "A1_33", "A1_34", "A1_35", "A1_36", "A1_37"],
            "A_4 - A2": ["A2_29", "A2_30", "A2_31", "A2_32", "A2_33", "A2_34", "A2_35", "A2_36", "A2_37"],
            "A_4 - A3": ["A3_1", "A3_2", "A3_3", "A3_4", "A3_5"],
            "A_4 - A4": ["A4_1", "A4_2", "A4_3", "A4_4", "A4_5", "A4_6"],
            "A_4 - A7": ["A7.1.1", "A7.1.2"],
            "A_4 - NAG": ["NAG"],
            "A_4 - S1": ["S1"],
            "A_4 - S2": ["S2"],
            "A_4 - SC": ["SC1"],
        },
    },
    "A_5": {
        "nome": "A_5 - Esecuzione",
        "criterio_v2": "Tutte le 8 famiglie con tutte le 19 schede OK",
        "criterio_v1": "Almeno 1 scheda OK nelle famiglie di esecuzione dichiarate",
        "famiglie": {
            "A_5 - SC": ["SC1"],
            "A_5 - I": ["I1"],
            "A_5 - M": ["M1", "M1_40", "M2", "M2_40", "S4"],
            "A_5 - SA": ["SA1"],
            "A_5 - RS": ["RSU1", "ES1", "CS1"],
            "A_5 - SO": ["SO1", "RI1", "SQ1"],
            "A_5 - AC": ["AC1", "IR1"],
            "A_5 - CO": ["CO1", "CO2", "CL1"],
        },
    },
}

# Regex di validazione rigorosa UUID v4 standard ANAC e Data-Ora (ISO-8601 o AAAA-MM-GG hh:mm[:ss])
UUID_V4_REGEX = re.compile(
    r"^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$",
    re.IGNORECASE,
)
UUID_SEARCH_REGEX = re.compile(
    r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}",
    re.IGNORECASE,
)
DATETIME_PCP_REGEX = re.compile(
    r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d{1,6})?)?(?:Z|[+-]\d{2}:?\d{2})?$"
)
REQ_ID_EXTRACT_REGEX = re.compile(r"\[PCP-\s*([A-Z0-9_]+\s*-\s*[A-Z0-9_]+)\s*-\s*([A-Z0-9_.]+)\s*\]", re.IGNORECASE)

# Mappa inversa scheda -> lista delle possibili Area-Famiglia (es. SC1 compare in A_4 - SC e A_5 - SC)
SCHEDA_TO_FAMIGLIE: Dict[str, List[str]] = {}
for _area_code, _area_info in PCP_CATALOG.items():
    for _fam_key, _schede_list in _area_info["famiglie"].items():
        for _sc in _schede_list:
            SCHEDA_TO_FAMIGLIE.setdefault(_sc.upper(), []).append(_fam_key)


def is_valid_uuid_v4(value: str) -> bool:
    return bool(UUID_V4_REGEX.match((value or "").strip()))


def is_valid_pcp_datetime(value: str) -> bool:
    raw = (value or "").strip()
    if not DATETIME_PCP_REGEX.match(raw):
        return False
    try:
        iso_candidate = raw.replace(" ", "T")
        if iso_candidate.endswith("Z"):
            iso_candidate = iso_candidate[:-1] + "+00:00"
        datetime.fromisoformat(iso_candidate)
        return True
    except ValueError:
        return False


def _normalize_area_famiglia(raw_af: str) -> str:
    cleaned = re.sub(r"\s*-\s*", " - ", (raw_af or "").strip())
    return cleaned


def _resolve_area_famiglia(raw_af: str, scheda: str) -> str:
    af_norm = _normalize_area_famiglia(raw_af)
    if af_norm:
        for area_info in PCP_CATALOG.values():
            for fam_key in area_info["famiglie"]:
                if fam_key.upper() == af_norm.upper():
                    return fam_key
    sc_upper = (scheda or "").strip().upper()
    if sc_upper in SCHEDA_TO_FAMIGLIE:
        candidates = SCHEDA_TO_FAMIGLIE[sc_upper]
        if af_norm:
            prefix = af_norm.split(" - ")[0].upper()
            for cand in candidates:
                if cand.upper().startswith(prefix):
                    return cand
        return candidates[0]
    return af_norm


def _normalize_scheda_code(raw_scheda: str) -> str:
    val = (raw_scheda or "").strip()
    if not val:
        return ""
    val_upper = val.upper()
    if val_upper in SCHEDA_TO_FAMIGLIE:
        for area_info in PCP_CATALOG.values():
            for schede_list in area_info["famiglie"].values():
                for canonical in schede_list:
                    if canonical.upper() == val_upper:
                        return canonical
    # Ricerca di un codice scheda noto all'interno di un path o descrizione e-service (es. /esecuzione/M1_40)
    tokens = re.split(r"[^A-Za-z0-9_.]+", val)
    for tok in reversed(tokens):
        t_up = tok.upper()
        if t_up in SCHEDA_TO_FAMIGLIE:
            for area_info in PCP_CATALOG.values():
                for schede_list in area_info["famiglie"].values():
                    for canonical in schede_list:
                        if canonical.upper() == t_up:
                            return canonical
    return val


def _normalize_datetime_value(raw_dt: Any) -> str:
    if isinstance(raw_dt, datetime):
        return raw_dt.strftime("%Y-%m-%d %H:%M")
    val = str(raw_dt or "").strip()
    if not val:
        return ""
    # Supporto formati italiani DD/MM/YYYY HH:MM[:SS]
    m_it = re.match(r"^(\d{2})/(\d{2})/(\d{4})[ T](\d{2}:\d{2})(?::(\d{2}))?$", val)
    if m_it:
        sec = f":{m_it.group(5)}" if m_it.group(5) else ""
        return f"{m_it.group(3)}-{m_it.group(2)}-{m_it.group(1)} {m_it.group(4)}{sec}"
    return val


def _map_outcome_or_http(raw_val: Any) -> str:
    val = str(raw_val or "").strip().upper()
    if val in {"OK", "SUCCESS", "SUCCESSO", "CONFORME", "PASS", "PASSED", "TRUE", "1"}:
        return "OK"
    if val in {"KO", "ERROR", "ERRORE", "FAIL", "FAILED", "NON CONFORME", "FALSE", "0"}:
        return "KO"
    m_http = re.search(r"\b([1-5]\d{2})\b", val)
    if m_http:
        code = int(m_http.group(1))
        if code in (200, 201) or (200 <= code < 300):
            return "OK"
        if code >= 400:
            return "KO"
    return val


def validate_pcp_tests(
    test_rows: List[Dict[str, Any]],
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2",
) -> Dict[str, Any]:
    """
    Valida sintassi (inclusi UUID v4 per idAppalto e ISO-8601 / AAAA-MM-GG hh:mm per data_ora)
    e criteri minimi di certificazione PCP ANAC in funzione della versione delle Regole Tecniche:
      - PAD_2.0_ALLEGATO_2 (RT v. 2.0): tutte le aree A_1..A_5 obbligatorie + 19/19 schede in A_5.
      - PAD_1.0_CAP_3 (RT v. 1.0): certificazione modulare per area funzionale dichiarata.
    """
    is_v1 = rules_version == "PAD_1.0_CAP_3"
    row_errors: List[str] = []
    ok_map: Dict[str, Set[str]] = {}
    declared_areas: Set[str] = set()
    total_ok = 0

    for idx, row in enumerate(test_rows, start=1):
        af = str(row.get("area_famiglia") or "").strip()
        scheda = str(row.get("scheda") or "").strip()
        esito = str(row.get("esito") or "").strip().upper()
        data_ora = str(row.get("data_ora") or "").strip()
        id_appalto = str(row.get("id_appalto") or "").strip()

        row_valid = True

        if not af or " - " not in af:
            row_errors.append(f"Riga #{idx}: Area-Famiglia '{af}' non valida.")
            continue

        area_code = af.split(" - ", 1)[0]
        if area_code not in PCP_CATALOG or af not in PCP_CATALOG[area_code]["famiglie"]:
            row_errors.append(f"Riga #{idx}: Area-Famiglia '{af}' non presente nel catalogo ANAC.")
            continue

        declared_areas.add(area_code)

        allowed_schede = PCP_CATALOG[area_code]["famiglie"][af]
        if scheda not in allowed_schede:
            row_errors.append(f"Riga #{idx}: Scheda '{scheda}' non ammessa per '{af}'.")
            continue

        if esito not in {"OK", "KO"}:
            row_errors.append(f"Riga #{idx} ({scheda}): Esito '{esito}' non valido (ammessi: OK, KO).")
            row_valid = False

        if not id_appalto:
            row_errors.append(f"Riga #{idx} ({scheda}): idAppalto mancante.")
            row_valid = False
        elif not is_valid_uuid_v4(id_appalto):
            row_errors.append(
                f"Riga #{idx} ({scheda}): idAppalto '{id_appalto}' non conforme al formato UUID v4 standard ANAC."
            )
            row_valid = False

        if not data_ora:
            row_errors.append(f"Riga #{idx} ({scheda}): Data-ora mancante.")
            row_valid = False
        elif not is_valid_pcp_datetime(data_ora):
            row_errors.append(
                f"Riga #{idx} ({scheda}): Data-ora '{data_ora}' non valida (atteso ISO-8601 o AAAA-MM-GG hh:mm)."
            )
            row_valid = False

        if row_valid and esito == "OK":
            ok_map.setdefault(af, set()).add(scheda)
            total_ok += 1

    aree_result: Dict[str, Dict[str, Any]] = {}

    def _eval_area(code: str) -> Tuple[bool, str, bool]:
        is_declared = code in declared_areas
        if is_v1 and not is_declared:
            return True, "Non dichiarata per questo componente (N/A RT v. 1.0)", False

        if code == "A_1":
            passed = bool(ok_map.get("A_1 - PL1") or ok_map.get("A_1 - PL2"))
            return passed, "Criterio minimo rispettato" if passed else "Richiesta almeno 1 scheda OK in PL1 o PL2", is_declared
        if code == "A_2":
            passed = any(bool(ok_map.get(f)) for f in ("A_2 - AD1", "A_2 - AD2", "A_2 - AD3", "A_2 - AD4"))
            return passed, "Criterio minimo rispettato" if passed else "Richiesta almeno 1 scheda OK tra AD1, AD2, AD3 o AD4", is_declared
        if code == "A_3":
            passed = any(bool(ok_map.get(f)) for f in ("A_3 - P1", "A_3 - P2", "A_3 - P3", "A_3 - P4"))
            return passed, "Criterio minimo rispettato" if passed else "Richiesta almeno 1 scheda OK tra P1, P2, P3 o P4", is_declared
        if code == "A_4":
            has_s = all(bool(ok_map.get(f)) for f in ("A_4 - S1", "A_4 - S2", "A_4 - S3"))
            has_a = any(bool(ok_map.get(f)) for f in ("A_4 - A1", "A_4 - A2", "A_4 - A3"))
            passed = has_s and has_a
            if passed:
                msg = "Criterio minimo rispettato"
            elif not has_s:
                msg = "Mancano schede OK in S1, S2 o S3"
            else:
                msg = "Manca almeno 1 scheda OK in A1, A2 o A3"
            return passed, msg, is_declared
        if code == "A_5":
            if is_v1:
                a5_ok_count = sum(len(ok_map.get(fam, set())) for fam in PCP_CATALOG["A_5"]["famiglie"])
                passed = a5_ok_count > 0
                return (
                    passed,
                    f"Criterio RT v. 1.0 rispettato ({a5_ok_count} schede OK)" if passed else "Richiesta almeno 1 scheda OK in A_5",
                    is_declared,
                )
            mancanti: List[str] = []
            for fam, schede_list in PCP_CATALOG["A_5"]["famiglie"].items():
                tested = ok_map.get(fam, set())
                for s in schede_list:
                    if s not in tested:
                        mancanti.append(s)
            passed = len(mancanti) == 0
            msg = "Completo (19/19 schede OK)" if passed else f"Mancanti ({len(mancanti)}/19): {', '.join(mancanti[:6])}"
            return passed, msg, is_declared
        return False, "Area sconosciuta", False

    for code, info in PCP_CATALOG.items():
        cert, detail, decl = _eval_area(code)
        aree_result[code] = {
            "nome": info["nome"],
            "criterio": info["criterio_v1"] if is_v1 else info["criterio_v2"],
            "dichiarata": decl,
            "certificabile": cert,
            "dettaglio": detail,
        }

    if is_v1:
        all_certifiable = (len(declared_areas) > 0) and all(v["certificabile"] for v in aree_result.values())
    else:
        all_certifiable = all(v["certificabile"] for v in aree_result.values())

    return {
        "rules_version": rules_version,
        "valid_syntax": len(row_errors) == 0 and len(test_rows) > 0,
        "all_areas_certifiable": all_certifiable,
        "totale_righe": len(test_rows),
        "totale_test_ok": total_ok,
        "row_errors": row_errors,
        "aree": aree_result,
    }


def export_pcp_to_excel(
    template_path: str,
    output_path: str,
    test_rows: List[Dict[str, Any]],
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2",
) -> None:
    """Esporta le sessioni di test PCP ANAC nel template Excel (o genera un workbook formattato)."""
    tpl = Path(template_path)
    if tpl.exists():
        wb = openpyxl.load_workbook(tpl)
        ws = wb.active
        start_row = ws.max_row + 1
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Test_PCP_ANAC"
        ws.append([
            "Regime Regole Tecniche",
            "Area - Famiglia (A - F)",
            "Scheda (S)",
            "ID Requisito",
            "Esito",
            "Versione",
            "Data-ora",
            "idAppalto",
        ])
        start_row = 2

    for idx, r in enumerate(test_rows, start=start_row):
        af = r.get("area_famiglia", "")
        sc = r.get("scheda", "")
        req_id = f"[PCP- {af} - {sc} ]"
        ws.cell(row=idx, column=1, value=rules_version)
        ws.cell(row=idx, column=2, value=af)
        ws.cell(row=idx, column=3, value=sc)
        ws.cell(row=idx, column=4, value=req_id)
        ws.cell(row=idx, column=5, value=r.get("esito", ""))
        ws.cell(row=idx, column=6, value=r.get("versione", "v. 1.0"))
        ws.cell(row=idx, column=7, value=r.get("data_ora", ""))
        ws.cell(row=idx, column=8, value=r.get("id_appalto", ""))

    wb.save(output_path)


# File: pcp_anac.py | Versione: 1.3.0 | Data: 2026-12-02
# Descrizione: Selezione automatica del foglio PCP ANAC, parsing intestazione multi-riga e gestione non bloccante se vuoto

def import_pcp_from_excel(
    file_bytes: bytes,
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2",
) -> Dict[str, Any]:
    """
    Legge un file Excel (.xlsx) PCP ANAC (sia checklist ufficiale AgID/ANAC che tracciato del portale),
    seleziona il foglio corretto dei test PCP, estrae le righe compilate, normalizza i campi
    e restituisce righe + esito validazione immediata.
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

    # 1. Selezione mirata del foglio dei test PCP (evita di leggere 'Intestazione' se è il foglio attivo)
    ws = None
    pcp_sheet_candidates = [
        "Req. di Classe 3 test PCP ANAC",
        "Test PCP ANAC",
        "PCP ANAC",
    ]
    for candidate in pcp_sheet_candidates:
        if candidate in wb.sheetnames:
            ws = wb[candidate]
            break

    if ws is None:
        for name in wb.sheetnames:
            name_low = name.lower()
            if "pcp" in name_low or ("test" in name_low and "classe 3" in name_low):
                ws = wb[name]
                break

    if ws is None:
        ws = wb.active

    # Se il file contiene i fogli tipici PAD 1.0 (es. 'Requisiti di Classe 2-a') e rules_version non è forzato,
    # mantiene compatibilità con la struttura PAD 1.0 se presente
    effective_rules_version = rules_version
    if "Requisiti di Classe 2-a" in wb.sheetnames and rules_version == "PAD_2.0_ALLEGATO_2":
        effective_rules_version = "PAD_1.0_CAP_3"

    rows_iter = list(ws.iter_rows(values_only=True))
    if not rows_iter:
        raise ValueError("Il file Excel caricato risulta vuoto.")

    header_row_idx = 0
    col_map: Dict[str, int] = {}

    header_aliases = {
        "area_famiglia": {"area - famiglia", "area-famiglia", "area famiglia", "area_famiglia", "a - f"},
        "scheda": {"scheda", "scheda (s)", "s", "codice scheda", "tipologia scheda"},
        "req_id": {"id requisito", "requisito", "id_requisito"},
        "esito": {"esito", "stato", "risultato", "esito test"},
        "versione": {"versione", "ver", "versione scheda", "versione schede testate"},
        "data_ora": {"data-ora", "data ora", "data_ora", "timestamp", "data e ora", "data-ora esecuzione"},
        "id_appalto": {"idappalto", "id_appalto", "id appalto", "uuid", "uuid appalto"},
    }

    for r_idx, row_vals in enumerate(rows_iter[:15]):
        matched: Dict[str, int] = {}
        for c_idx, cell_val in enumerate(row_vals):
            if cell_val is None:
                continue
            cell_norm = re.sub(r"\s+", " ", str(cell_val).strip().lower())
            for field_key, aliases in header_aliases.items():
                if any(
                    cell_norm == a
                    or cell_norm.startswith(a + " ")
                    or cell_norm.startswith(a + "(")
                    or f"({a})" in cell_norm
                    for a in aliases
                ):
                    matched.setdefault(field_key, c_idx)

        if len(matched) >= 3:
            header_row_idx = r_idx
            col_map = matched
            # Nel template ufficiale ANAC/AgID l'intestazione è su 2 righe:
            # Riga 1: ID requisito (A1:E1), Esito (F1), Versione (G1), Data-ora (H1), idAppalto (I1)
            # Riga 2: '[PCP-' (A2), 'A - F' (B2), '-' (C2), 'S' (D2), ']' (E2)
            if r_idx + 1 < len(rows_iter):
                next_row = rows_iter[r_idx + 1]
                for c_idx, cell_val in enumerate(next_row):
                    if cell_val is None:
                        continue
                    cell_norm = re.sub(r"\s+", " ", str(cell_val).strip().lower())
                    if cell_norm == "a - f":
                        col_map["area_famiglia"] = c_idx
                        header_row_idx = r_idx + 1
                    elif cell_norm == "s":
                        col_map["scheda"] = c_idx
                        header_row_idx = r_idx + 1
            break

    # Fallback posizionale sul tracciato standard esportato dal portale
    if not col_map:
        col_map = {
            "area_famiglia": 1,
            "scheda": 2,
            "req_id": 3,
            "esito": 4,
            "versione": 5,
            "data_ora": 6,
            "id_appalto": 7,
        }
        header_row_idx = 0

    extracted_rows: List[Dict[str, Any]] = []
    skipped_empty = 0

    for row_vals in rows_iter[header_row_idx + 1 :]:
        if not row_vals or all(v is None or str(v).strip() == "" for v in row_vals):
            skipped_empty += 1
            continue

        def _get_col(key: str) -> Any:
            idx = col_map.get(key)
            if idx is not None and idx < len(row_vals):
                return row_vals[idx]
            return None

        raw_af = str(_get_col("area_famiglia") or "").strip()
        raw_sc = str(_get_col("scheda") or "").strip()
        raw_req_id = str(_get_col("req_id") or "").strip()
        raw_esito = _get_col("esito")
        raw_ver = str(_get_col("versione") or "v. 1.0").strip() or "v. 1.0"
        raw_dt = _get_col("data_ora")
        raw_appalto = str(_get_col("id_appalto") or "").strip()

        # Ignora il segnaposto statico '[PCP-' se la colonna req_id punta alla colonna A del template ANAC
        if raw_req_id in {"[PCP-", "-", "]"}:
            raw_req_id = ""

        if (not raw_af or not raw_sc) and raw_req_id:
            m_req = REQ_ID_EXTRACT_REGEX.search(raw_req_id)
            if m_req:
                raw_af = raw_af or m_req.group(1)
                raw_sc = raw_sc or m_req.group(2)

        scheda = _normalize_scheda_code(raw_sc)
        area_famiglia = _resolve_area_famiglia(raw_af, scheda)
        esito = _map_outcome_or_http(raw_esito)
        data_ora = _normalize_datetime_value(raw_dt)

        # Ignora le righe vuote di template (nel modulo ANAC hanno solo '[PCP-', '-', ']' e tabelle lookup a destra)
        if not area_famiglia and not scheda and not esito and not raw_appalto and not data_ora:
            skipped_empty += 1
            continue

        extracted_rows.append({
            "area_famiglia": area_famiglia,
            "scheda": scheda,
            "esito": esito if esito in {"OK", "KO"} else (esito or "KO"),
            "versione": raw_ver,
            "data_ora": data_ora,
            "id_appalto": raw_appalto,
        })

    validation = validate_pcp_tests(extracted_rows, rules_version=effective_rules_version)
    warning_msg = None
    if not extracted_rows:
        warning_msg = (
            f"Il foglio '{ws.title}' non contiene righe di test PCP compilate "
            "(presenti solo le righe modello)."
        )

    return {
        "source_format": "XLSX",
        "sheet_name": ws.title,
        "rules_version": effective_rules_version,
        "imported_count": len(extracted_rows),
        "skipped_empty_rows": skipped_empty,
        "rows": extracted_rows,
        "validation": validation,
        "warning": warning_msg,
    }

def _extract_first_key(obj: Dict[str, Any], candidate_keys: Tuple[str, ...]) -> Any:
    lower_map = {str(k).lower(): v for k, v in obj.items()}
    for ck in candidate_keys:
        if ck.lower() in lower_map and lower_map[ck.lower()] not in (None, ""):
            return lower_map[ck.lower()]
    return None


def _parse_single_log_entry(entry: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    raw_scheda = _extract_first_key(
        entry,
        (
            "scheda", "codice_scheda", "codicescheda", "tipologiascheda", "tipologia_scheda",
            "eservice", "e_service", "service", "operation", "operazione", "endpoint", "path", "url", "uri"
        ),
    )
    raw_af = _extract_first_key(entry, ("area_famiglia", "areafamiglia", "area", "famiglia"))
    raw_dt = _extract_first_key(
        entry,
        ("data_ora", "dataora", "timestamp", "datetime", "created_at", "event_time", "time", "data", "ts"),
    )
    raw_appalto = _extract_first_key(
        entry,
        ("idappalto", "id_appalto", "appaltoid", "appalto_id", "uuid", "correlation_id", "request_id"),
    )
    raw_status = _extract_first_key(
        entry,
        ("status_code", "http_status", "httpstatus", "status", "code", "esito", "outcome", "result", "response_code"),
    )

    # Supporto oggetti annidati tipici dei log PDND / API Gateway (request / response / payload)
    if isinstance(entry.get("request"), dict):
        req = entry["request"]
        raw_scheda = raw_scheda or _extract_first_key(req, ("scheda", "path", "url", "endpoint", "operation"))
        raw_appalto = raw_appalto or _extract_first_key(req, ("idappalto", "id_appalto", "uuid"))
        if isinstance(req.get("body"), dict):
            raw_appalto = raw_appalto or _extract_first_key(req["body"], ("idappalto", "id_appalto"))
            raw_scheda = raw_scheda or _extract_first_key(req["body"], ("scheda", "codicescheda", "tipologiascheda"))

    if isinstance(entry.get("response"), dict):
        resp = entry["response"]
        raw_status = raw_status or _extract_first_key(resp, ("status_code", "http_status", "status", "code", "esito"))
        raw_appalto = raw_appalto or _extract_first_key(resp, ("idappalto", "id_appalto"))
        if isinstance(resp.get("body"), dict):
            raw_appalto = raw_appalto or _extract_first_key(resp["body"], ("idappalto", "id_appalto"))

    raw_ver = _extract_first_key(entry, ("versione", "version", "api_version")) or "v. 1.0"

    scheda = _normalize_scheda_code(str(raw_scheda or ""))
    if not scheda:
        # Tentativo di estrazione del codice scheda dall'intero record serializzato
        serialized = json.dumps(entry, ensure_ascii=False)
        scheda = _normalize_scheda_code(serialized)

    area_famiglia = _resolve_area_famiglia(str(raw_af or ""), scheda)
    esito = _map_outcome_or_http(raw_status)
    if esito not in {"OK", "KO"}:
        esito = "KO"

    data_ora = _normalize_datetime_value(raw_dt)
    id_appalto = str(raw_appalto or "").strip()

    if not id_appalto:
        # Cerca un UUID nel path/url o nel corpo del log
        serialized = json.dumps(entry, ensure_ascii=False)
        m_uuid = UUID_SEARCH_REGEX.search(serialized)
        if m_uuid:
            id_appalto = m_uuid.group(0)

    if not scheda and not id_appalto:
        return None

    return {
        "area_famiglia": area_famiglia,
        "scheda": scheda,
        "esito": esito,
        "versione": str(raw_ver).strip() or "v. 1.0",
        "data_ora": data_ora,
        "id_appalto": id_appalto,
    }


def import_pcp_from_log(
    file_bytes: bytes,
    filename: str,
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2",
) -> Dict[str, Any]:
    """
    Importa log di chiamate PDND-PCP in formato JSON (array, wrapper object o NDJSON)
    oppure CSV (separatore ';' o ','), mappando HTTP 200/201 -> OK e 4xx/5xx -> KO.
    """
    text = file_bytes.decode("utf-8-sig", errors="replace").strip()
    if not text:
        raise ValueError("Il file di log caricato è vuoto.")

    ext = Path(filename or "").suffix.lower()
    raw_entries: List[Dict[str, Any]] = []
    source_format = "JSON"

    if ext == ".json" or text.startswith("{") or text.startswith("["):
        source_format = "JSON"
        try:
            parsed = json.loads(text)
            if isinstance(parsed, list):
                raw_entries = [item for item in parsed if isinstance(item, dict)]
            elif isinstance(parsed, dict):
                for list_key in ("logs", "records", "items", "entries", "calls", "test_rows", "data"):
                    if isinstance(parsed.get(list_key), list):
                        raw_entries = [item for item in parsed[list_key] if isinstance(item, dict)]
                        break
                if not raw_entries:
                    raw_entries = [parsed]
        except json.JSONDecodeError:
            # Fallback NDJSON (una riga JSON per chiamata)
            for line in text.splitlines():
                line = line.strip()
                if not line:
                    continue
                obj = json.loads(line)
                if isinstance(obj, dict):
                    raw_entries.append(obj)
    else:
        source_format = "CSV"
        sample = text[:4096]
        delimiter = ";" if sample.count(";") >= sample.count(",") else ","
        reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)
        for row in reader:
            if row and any(v is not None and str(v).strip() != "" for v in row.values()):
                raw_entries.append(dict(row))

    extracted_rows: List[Dict[str, Any]] = []
    discarded_count = 0
    for entry in raw_entries:
        parsed_row = _parse_single_log_entry(entry)
        if parsed_row:
            extracted_rows.append(parsed_row)
        else:
            discarded_count += 1

    if not extracted_rows:
        raise ValueError(
            "Nessuna chiamata PCP riconoscibile estratta dal file di log. "
            "Verificare che il file contenga colonne/campi per scheda (o endpoint), timestamp, idAppalto ed esito/status HTTP."
        )

    validation = validate_pcp_tests(extracted_rows, rules_version=rules_version)
    return {
        "source_format": source_format,
        "imported_count": len(extracted_rows),
        "discarded_entries": discarded_count,
        "rows": extracted_rows,
        "validation": validation,
    }