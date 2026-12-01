from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Literal, Set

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


def validate_pcp_tests(
    test_rows: List[Dict[str, Any]],
    rules_version: Literal["PAD_1.0_CAP_3", "PAD_2.0_ALLEGATO_2"] = "PAD_2.0_ALLEGATO_2",
) -> Dict[str, Any]:
    """
    Valida sintassi e criteri minimi di certificazione PCP ANAC in funzione della versione
    delle Regole Tecniche selezionata:
      - PAD_2.0_ALLEGATO_2 (RT v. 2.0): tutte le aree A_1..A_5 obbligatorie + 19/19 schede in A_5.
      - PAD_1.0_CAP_3 (RT v. 1.0): certificazione modulare per area funzionale dichiarata
        (almeno 1 area certificabile; in A_5 basta almeno 1 scheda OK nelle famiglie dichiarate).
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

        if not id_appalto:
            row_errors.append(f"Riga #{idx} ({scheda}): idAppalto mancante.")

        if not data_ora:
            row_errors.append(f"Riga #{idx} ({scheda}): Data-ora mancante.")

        if esito == "OK":
            ok_map.setdefault(af, set()).add(scheda)
            total_ok += 1

    aree_result: Dict[str, Dict[str, Any]] = {}

    def _eval_area(code: str) -> tuple[bool, str, bool]:
        """Restituisce (certificabile, dettaglio, dichiarata)."""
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