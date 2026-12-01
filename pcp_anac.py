import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# Catalogo completo estratto da "Req. di Classe 3 test PCP ANAC" e "Famiglie di funzionalità"
PCP_CATALOG: Dict[str, Dict[str, Any]] = {
    "A_1": {
        "descrizione": "Funzioni di pianificazione della procedura",
        "criterio_testo": "Almeno una scheda con esito OK di almeno una famiglia tra PL1 o PL2.",
        "famiglie": {
            "A_1 - PL1": {
                "descrizione": "Pubblicazione avviso di pre-informazione per procedure pari o sopra soglia in tutti i settori, con invio al TED o sotto soglia con invio al TED",
                "schede": ["PL1_1", "PL1_2", "PL1_3", "PL1_4", "PL1_5", "PL1_6", "PL1_7", "PL1_8", "PL1_9"],
            },
            "A_1 - PL2": {
                "descrizione": "Pubblicazione avviso di pre-informazione per procedure sotto soglia in tutti i settori, senza invio al TED",
                "schede": ["PL2_1", "PL2_2", "PL2_3", "PL2_7", "PL2_8", "PL2_9"],
            },
            "A_1 - P7": {
                "descrizione": "Avviso per la costituzione elenco fornitori",
                "schede": ["P7_3"],
            },
            "A_1 - P1": {
                "descrizione": "Pubblicazione avviso sull’esistenza di un sistema di qualificazione",
                "schede": ["P1_15_1"],
            },
        },
    },
    "A_2": {
        "descrizione": "Funzioni di affidamento",
        "criterio_testo": "Almeno una scheda con esito OK di almeno una famiglia tra AD1, AD2, AD3 o AD4.",
        "famiglie": {
            "A_2 - A3": {
                "descrizione": "Pubblicazione avviso di aggiudicazione relativa ai contratti di affidamento a società in house",
                "schede": ["A3_6"],
            },
            "A_2 - AD1": {
                "descrizione": "Affidamento diretto, valida per i sopra (o sotto soglia) con invio al TED",
                "schede": ["AD1_25", "AD1_26", "AD1_27", "AD1_28"],
            },
            "A_2 - AD2": {
                "descrizione": "Affidamento diretto, valida per i sotto soglia e superiori a 5.000 Euro, senza invio al TED",
                "schede": ["AD2_25", "AD2_26", "AD2_27", "AD2_28"],
            },
            "A_2 - AD3": {
                "descrizione": "Affidamento diretto inferiore al limite massimo dell'affidamento diretto, senza invio al TED",
                "schede": ["AD3"],
            },
            "A_2 - AD4": {
                "descrizione": "Adesione ad accordo quadro o convenzione senza successivo confronto competitivo, senza invio al TED",
                "schede": ["AD4"],
            },
            "A_2 - AD5": {
                "descrizione": "Appalti di importo inferiore a 5.000 Euro, senza invio al TED",
                "schede": ["AD5"],
            },
        },
    },
    "A_3": {
        "descrizione": "Funzioni di pubblicazione",
        "criterio_testo": "Almeno una scheda con esito OK di almeno una famiglia tra P1, P2, P3 o P4.",
        "famiglie": {
            "A_3 - P1": {
                "descrizione": "Pubblicazione bando/avviso per appalti pari o sopra soglia, con invio al TED o sotto soglia con invio al TED",
                "schede": ["P1_10", "P1_11", "P1_12", "P1_13", "P1_14", "P1_15_2", "P1_16", "P1_17", "P1_18", "P1_19", "P1_20", "P1_21", "P1_23", "P1_24"],
            },
            "A_3 - P2": {
                "descrizione": "Pubblicazione bando/avviso per appalti sotto soglia senza invio al TED",
                "schede": ["P2_10", "P2_11", "P2_12", "P2_13", "P2_14", "P2_16", "P2_17", "P2_18", "P2_19", "P2_20", "P2_21", "P2_23", "P2_24"],
            },
            "A_3 - P3": {
                "descrizione": "Pubblicazione avviso di gara relativo ai contratti esclusi, al contraente generale, alla scelta del socio privato nella società mista",
                "schede": ["P3_1", "P3_2", "P3_3", "P3_4", "P3_5"],
            },
            "A_3 - P4": {
                "descrizione": "Procedure di Partenariato Pubblico Privato",
                "schede": ["P4_1", "P4_2", "P4_3", "P4_4", "P4_5", "P4_6"],
            },
            "A_3 - P5": {
                "descrizione": "Appalti soggetti a sola tracciabilità",
                "schede": ["P5"],
            },
            "A_3 - P6": {
                "descrizione": "Adesioni ad accordo quadro o convenzione con successivo confronto competitivo",
                "schede": ["P6_1", "P6_2"],
            },
            "A_3 - P7": {
                "descrizione": "Procedure di avvio di indagine di mercato e RDO da elenco fornitori",
                "schede": ["P7_1_1", "P7_1_2", "P7_1_3", "P7_2"],
            },
        },
    },
    "A_4": {
        "descrizione": "Funzioni di aggiudicazione/affidamento",
        "criterio_testo": "Tutte le famiglie S1, S2 e S3 + almeno una famiglia tra A1, A2 o A3.",
        "famiglie": {
            "A_4 - S3": {
                "descrizione": "Elenco dei soggetti incaricati della progettazione o con incarichi tecnici",
                "schede": ["S3"],
            },
            "A_4 - A1": {
                "descrizione": "Pubblicazione avviso di aggiudicazione sopra soglia, con invio al TED o sotto soglia con invio al TED",
                "schede": ["A1_29", "A1_30", "A1_31", "A1_32", "A1_33", "A1_34", "A1_35", "A1_36", "A1_37"],
            },
            "A_4 - A2": {
                "descrizione": "Pubblicazione avviso di aggiudicazione sotto soglia senza invio al TED",
                "schede": ["A2_29", "A2_30", "A2_31", "A2_32", "A2_33", "A2_34", "A2_35", "A2_36", "A2_37"],
            },
            "A_4 - A3": {
                "descrizione": "Pubblicazione avviso di aggiudicazione relativa ai contratti esclusi, al contraente generale, alla scelta del socio privato nella società mista",
                "schede": ["A3_1", "A3_2", "A3_3", "A3_4", "A3_5"],
            },
            "A_4 - A4": {
                "descrizione": "Pubblicazione avviso di aggiudicazione relativa ai contratti di Partenariato Pubblico Privato",
                "schede": ["A4_1", "A4_2", "A4_3", "A4_4", "A4_5", "A4_6"],
            },
            "A_4 - A7": {
                "descrizione": "Pubblicazione avviso di aggiudicazione procedura negoziata senza bando pari o sopra soglia",
                "schede": ["A7.1.1", "A7.1.2"],
            },
            "A_4 - NAG": {
                "descrizione": "Scheda di avviso di mancata aggiudicazione procedura sottosoglia",
                "schede": ["NAG"],
            },
            "A_4 - S1": {
                "descrizione": "Soggetti che hanno manifestato interesse nelle procedure a due fasi",
                "schede": ["S1"],
            },
            "A_4 - S2": {
                "descrizione": "Offerte ricevute/Invio elenco invitati",
                "schede": ["S2"],
            },
            "A_4 - SC": {
                "descrizione": "Sottoscrizione contratto",
                "schede": ["SC1"],
            },
        },
    },
    "A_5": {
        "descrizione": "Funzioni di esecuzione contratto",
        "criterio_testo": "Tutte le 8 Famiglie di funzionalità con tutte le relative 19 schede testate con esito OK.",
        "famiglie": {
            "A_5 - SC": {"descrizione": "Sottoscrizione contratto", "schede": ["SC1"]},
            "A_5 - I": {"descrizione": "Inizio esecuzione", "schede": ["I1"]},
            "A_5 - M": {"descrizione": "Modifiche contrattuali", "schede": ["M1", "M1_40", "M2", "M2_40", "S4"]},
            "A_5 - SA": {"descrizione": "Stato di Avanzamento", "schede": ["SA1"]},
            "A_5 - RS": {"descrizione": "Subappalto", "schede": ["RSU1", "ES1", "CS1"]},
            "A_5 - SO": {"descrizione": "Sospensione", "schede": ["SO1", "RI1", "SQ1"]},
            "A_5 - AC": {"descrizione": "Contenzioso", "schede": ["AC1", "IR1"]},
            "A_5 - CO": {"descrizione": "Conclusione", "schede": ["CO1", "CO2", "CL1"]},
        },
    },
}


def validate_pcp_tests(test_rows: List[Dict[str, str]]) -> Dict[str, Any]:
    """
    Valuta i test inseriti rispetto ai criteri di certificazione Classe 3 PCP ANAC.
    """
    row_errors: List[str] = []
    ok_by_family: Dict[str, set] = {}

    for idx, row in enumerate(test_rows, start=1):
        af = (row.get("area_famiglia") or "").strip()
        scheda = (row.get("scheda") or "").strip()
        esito = (row.get("esito") or "").strip().upper()
        versione = (row.get("versione") or "").strip()
        data_ora = (row.get("data_ora") or "").strip()
        id_appalto = (row.get("id_appalto") or "").strip()

        if not af or not scheda:
            row_errors.append(f"Riga {idx}: Area-Famiglia e Scheda sono obbligatorie.")
            continue

        area_code = af.split(" - ")[0].strip()
        if area_code not in PCP_CATALOG or af not in PCP_CATALOG[area_code]["famiglie"]:
            row_errors.append(f"Riga {idx}: combinazione '{af}' non prevista dal tracciato ANAC.")
            continue

        valid_schede = PCP_CATALOG[area_code]["famiglie"][af]["schede"]
        if scheda not in valid_schede:
            row_errors.append(f"Riga {idx}: scheda '{scheda}' non valida per '{af}'.")

        if esito not in ("OK", "KO"):
            row_errors.append(f"Riga {idx}: esito '{esito}' non valido (ammessi: OK, KO).")

        if versione and not re.match(r"^v\.\s*\d+\.\d+$", versione, re.IGNORECASE):
            row_errors.append(f"Riga {idx}: versione '{versione}' non conforme al formato 'v. X.Y'.")

        if data_ora:
            try:
                datetime.strptime(data_ora, "%Y-%m-%d %H:%M")
            except ValueError:
                row_errors.append(f"Riga {idx}: data-ora '{data_ora}' non conforme al formato 'AAAA-MM-GG hh:mm'.")

        if not id_appalto:
            row_errors.append(f"Riga {idx}: idAppalto mancante.")

        if esito == "OK":
            ok_by_family.setdefault(af, set()).add(scheda)

    aree_status: Dict[str, Dict[str, Any]] = {}

    a1_ok = bool(ok_by_family.get("A_1 - PL1") or ok_by_family.get("A_1 - PL2"))
    aree_status["A_1"] = {
        "certificabile": a1_ok,
        "dettaglio": "Requisito minimo soddisfatto." if a1_ok else "Manca almeno 1 scheda con esito OK in A_1 - PL1 oppure A_1 - PL2.",
    }

    a2_ok = any(bool(ok_by_family.get(f)) for f in ["A_2 - AD1", "A_2 - AD2", "A_2 - AD3", "A_2 - AD4"])
    aree_status["A_2"] = {
        "certificabile": a2_ok,
        "dettaglio": "Requisito minimo soddisfatto." if a2_ok else "Manca almeno 1 scheda con esito OK tra AD1, AD2, AD3 o AD4.",
    }

    a3_ok = any(bool(ok_by_family.get(f)) for f in ["A_3 - P1", "A_3 - P2", "A_3 - P3", "A_3 - P4"])
    aree_status["A_3"] = {
        "certificabile": a3_ok,
        "dettaglio": "Requisito minimo soddisfatto." if a3_ok else "Manca almeno 1 scheda con esito OK tra P1, P2, P3 o P4.",
    }

    missing_s = [f for f in ["A_4 - S1", "A_4 - S2", "A_4 - S3"] if not ok_by_family.get(f)]
    has_a = any(bool(ok_by_family.get(f)) for f in ["A_4 - A1", "A_4 - A2", "A_4 - A3"])
    a4_ok = (len(missing_s) == 0) and has_a
    msg_a4 = []
    if missing_s:
        msg_a4.append(f"Famiglie obbligatorie mancanti: {', '.join(missing_s)}")
    if not has_a:
        msg_a4.append("Manca almeno 1 scheda OK tra A_4 - A1, A_4 - A2 o A_4 - A3")
    aree_status["A_4"] = {
        "certificabile": a4_ok,
        "dettaglio": "Requisito minimo soddisfatto." if a4_ok else "; ".join(msg_a4) + ".",
    }

    missing_a5 = []
    for fam_key, fam_data in PCP_CATALOG["A_5"]["famiglie"].items():
        tested_ok = ok_by_family.get(fam_key, set())
        diff = [s for s in fam_data["schede"] if s not in tested_ok]
        if diff:
            missing_a5.append(f"{fam_key} ({', '.join(diff)})")
    a5_ok = len(missing_a5) == 0
    aree_status["A_5"] = {
        "certificabile": a5_ok,
        "dettaglio": "Tutte le 19 schede di esecuzione testate con OK." if a5_ok else f"Schede mancanti/non OK: {'; '.join(missing_a5)}.",
    }

    all_areas_ok = all(a["certificabile"] for a in aree_status.values())

    return {
        "valid_syntax": len(row_errors) == 0,
        "all_areas_certifiable": all_areas_ok,
        "row_errors": row_errors,
        "aree": aree_status,
        "totale_righe": len(test_rows),
        "totale_test_ok": sum(len(v) for v in ok_by_family.values()),
    }


def export_pcp_to_excel(
    template_path: Optional[str],
    output_path: str,
    test_rows: List[Dict[str, str]],
) -> str:
    """
    Compila il foglio 'Req. di Classe 3 test PCP ANAC' del template ufficiale AGID se presente;
    in assenza del file template, crea un workbook strutturato conforme al tracciato.
    """
    tpl = Path(template_path) if template_path else None

    if tpl and tpl.exists():
        wb = openpyxl.load_workbook(str(tpl))
        ws = wb["Req. di Classe 3 test PCP ANAC"] if "Req. di Classe 3 test PCP ANAC" in wb.sheetnames else wb.active

        for r in range(3, 503):
            ws.cell(r, 2).value = None
            ws.cell(r, 4).value = None
            ws.cell(r, 6).value = None
            ws.cell(r, 7).value = None
            ws.cell(r, 8).value = None
            ws.cell(r, 9).value = None

        for idx, row in enumerate(test_rows[:500], start=3):
            ws.cell(idx, 2).value = row.get("area_famiglia")
            ws.cell(idx, 4).value = row.get("scheda")
            ws.cell(idx, 6).value = (row.get("esito") or "").upper()
            ws.cell(idx, 7).value = row.get("versione")
            ws.cell(idx, 8).value = row.get("data_ora")
            ws.cell(idx, 9).value = row.get("id_appalto")
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Req. di Classe 3 test PCP ANAC"

        headers = [
            "N.",
            "Area - Famiglia (A - F)",
            "Descrizione Famiglia",
            "Scheda (S)",
            "ID Requisito generato",
            "Esito",
            "Versione",
            "Data-ora",
            "idAppalto",
        ]
        ws.append(headers)
        header_fill = PatternFill(start_color="003366", end_color="003366", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(1, col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for idx, row in enumerate(test_rows[:500], start=1):
            af = (row.get("area_famiglia") or "").strip()
            sc = (row.get("scheda") or "").strip()
            area_code = af.split(" - ")[0].strip() if " - " in af else ""
            fam_desc = PCP_CATALOG.get(area_code, {}).get("famiglie", {}).get(af, {}).get("descrizione", "")
            req_id = f"[PCP- {af} - {sc} ]"
            ws.append([
                idx,
                af,
                fam_desc,
                sc,
                req_id,
                (row.get("esito") or "").upper(),
                row.get("versione"),
                row.get("data_ora"),
                row.get("id_appalto"),
            ])

        col_widths = [6, 22, 48, 14, 28, 10, 12, 18, 38]
        for i, w in enumerate(col_widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(output_path)
    return output_path