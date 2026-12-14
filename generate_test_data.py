import os
import json
import random
import openpyxl
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

# ==========================================
# KONFIGURACE
# ==========================================
EXCEL_PATH = "nejčastěji používané nomenklatury III.xlsx"
OUTPUT_PDF = "test_predavaci_protokol.pdf"
OUTPUT_JSON = "expected_result.json"
SAMPLE_SIZE = 50
RANDOM_SEED = 42          # Nastav na None, pokud chceš při každém spuštění jiný výběr
EXCLUDE_ZDR00058 = True     # True = vynechá ZDR00058 (dle poznámky klienta jde samostatným importem)


def register_czech_font():
    """Najde a zaregistruje TTF font s podporou české diakritiky (Windows / Linux / macOS)."""
    candidates = [
        # Windows
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
        (r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\calibrib.ttf"),
        (r"C:\Windows\Fonts\DejaVuSans.ttf", r"C:\Windows\Fonts\DejaVuSans-Bold.ttf"),
        # Linux
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        ("/usr/share/fonts/truetype/lato/Lato-Regular.ttf", "/usr/share/fonts/truetype/lato/Lato-Bold.ttf"),
        # macOS
        ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
    ]
    for reg_path, bold_path in candidates:
        if os.path.exists(reg_path):
            pdfmetrics.registerFont(TTFont("CustomSans", reg_path))
            if os.path.exists(bold_path):
                pdfmetrics.registerFont(TTFont("CustomSans-Bold", bold_path))
            else:
                pdfmetrics.registerFont(TTFont("CustomSans-Bold", reg_path))
            return "CustomSans", "CustomSans-Bold"
    return "Helvetica", "Helvetica-Bold"


def get_active_nomenclatures(wb):
    """Z listu 'nomenklatury' načte aktivní (nešedivé) kódy nomenklatur a jejich výchozí MJ."""
    ws = wb["nomenklatury"]
    active_mj = {}

    for r in range(5, 71):
        code = ws.cell(r, 1).value
        if code is None or r in (18, 20, 21, 26):
            continue
        code_str = str(code).strip()

        # Detekce šedivého podbarvení řádku (theme 0 se záporným tintem)
        fill = ws.cell(r, 1).fill
        is_gray = False
        if fill and fill.fill_type not in (None, "none"):
            fg = fill.fgColor
            if fg and fg.type == "theme" and fg.theme == 0 and fg.tint and fg.tint < 0:
                is_gray = True

        if is_gray:
            continue

        if EXCLUDE_ZDR00058 and code_str == "ZDR00058":
            continue

        mj_val = str(ws.cell(r, 5).value or "KS").strip()

        # Sloučení duplicitních nomenklatur dle poznámek klienta
        if code_str == "ZDR00024":
            code_str = "602200"
        elif code_str == "ZDR00020":
            code_str = "ZDR01003"

        if code_str not in active_mj:
            active_mj[code_str] = mj_val

    return active_mj


def extract_sheet_items(ws, sheet_name):
    """Vytáhne všechny textové příklady z jednoho listu bez ohledu na odsazení sloupců či hlavičku."""
    clean_sheet = sheet_name.strip()
    target_nom = "602200" if clean_sheet == "PCO" else clean_sheet
    items = []

    # Speciální struktura listu ZDR00020P (metodika § 92e ZDPH, data od řádku 8 ve sloupci B)
    if clean_sheet == "ZDR00020P":
        for r in range(8, ws.max_row + 1):
            desc = ws.cell(r, 2).value
            if desc and isinstance(desc, str) and desc.strip():
                text = " ".join(desc.strip().split())
                items.append((text, target_nom))
        return items

    for r in range(1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(5, ws.max_column + 1))]
        non_empty = [(idx, v) for idx, v in enumerate(vals) if v is not None]
        if len(non_empty) < 2:
            continue

        first_val = str(non_empty[0][1]).strip()
        second_val = str(non_empty[1][1]).strip()

        # Přeskočení hlavičky ("Nomenklatura" | "Název")
        if first_val.lower() == "nomenklatura" or second_val.lower() == "název":
            continue

        text = " ".join(second_val.split())
        if text:
            items.append((text, target_nom))

    return items


def generate_pdf(sampled_items, active_mj, pdf_path):
    """Vygeneruje PDF dokument ve stylu předávacího protokolu EX_Z (bez sloupce nomenklatur)."""
    font_reg, font_bold = register_czech_font()
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
    )

    styles = getSampleStyleSheet()
    style_title = ParagraphStyle("TitleCZ", parent=styles["Heading1"], fontName=font_bold, fontSize=14, alignment=1, spaceAfter=6)
    style_norm = ParagraphStyle("NormCZ", parent=styles["Normal"], fontName=font_reg, fontSize=8, leading=10)
    style_bold = ParagraphStyle("BoldCZ", parent=styles["Normal"], fontName=font_bold, fontSize=8, leading=10)
    style_cell = ParagraphStyle("CellCZ", parent=styles["Normal"], fontName=font_reg, fontSize=7.5, leading=9.5)
    style_hdr = ParagraphStyle("HdrCZ", parent=styles["Normal"], fontName=font_bold, fontSize=7.5, leading=9.5, textColor=colors.white)

    elements = []
    elements.append(Paragraph("PŘEDÁVACÍ PROTOKOL DÍLA (TESTOVACÍ VZOREK)", style_title))
    elements.append(Spacer(1, 3 * mm))

    meta_data = [
        [Paragraph("<b>Objednatel:</b>", style_norm), Paragraph("<b>Dodavatel:</b>", style_norm)],
        [Paragraph("TEST KLIENT, spol. s r.o., Praha 4, IČO: 61246093", style_norm),
         Paragraph("Mark2 Corporation Czech a.s., Praha 1, IČO: 25719751", style_norm)],
        [Paragraph("<b>DUZP:</b> 30.09.2026", style_norm), Paragraph("<b>Číslo zakázky:</b> 13088", style_norm)],
    ]
    meta_table = Table(meta_data, colWidths=[135 * mm, 135 * mm])
    meta_table.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.5, colors.grey),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.lightgrey),
        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
        ("PADDING", (0, 0), (-1, -1), 4),
    ]))
    elements.append(meta_table)
    elements.append(Spacer(1, 4 * mm))

    headers = [
        Paragraph("Pol.", style_hdr),
        Paragraph("Popis položky / Servisní údržba", style_hdr),
        Paragraph("Provozovna / Objekt", style_hdr),
        Paragraph("Datum", style_hdr),
        Paragraph("MJ", style_hdr),
        Paragraph("Středisko", style_hdr),
        Paragraph("Cena bez DPH", style_hdr),
    ]
    table_rows = [headers]

    rng = random.Random(RANDOM_SEED)
    total_sum = 0.0

    for idx, (item_text, nom) in enumerate(sampled_items, start=1):
        price = round(rng.uniform(450.0, 14500.0), 2)
        total_sum += price
        day = rng.randint(1, 30)
        # Konzistentní středisko a MJ podle pravidel dané nomenklatury
        center = rng.choice(["070_A12CZ1", "070_A15CZ2"]) if nom == "602300" else "070_A11CZ4"
        mj = active_mj.get(nom, "KS")

        table_rows.append([
            Paragraph(str(idx), style_cell),
            Paragraph(item_text, style_cell),
            Paragraph(f"Provozovna - {rng.randint(10, 350)}", style_cell),
            Paragraph(f"{day:02d}.09.2026", style_cell),
            Paragraph(mj, style_cell),
            Paragraph(center, style_cell),
            Paragraph(f"{price:,.2f} Kč".replace(",", " "), style_cell),
        ])

    # Součtový řádek (ověří, že ho ICR podle instrukcí ignoruje)
    table_rows.append([
        Paragraph("", style_bold),
        Paragraph("<b>Cena celkem bez DPH:</b>", style_bold),
        Paragraph("", style_bold),
        Paragraph("", style_bold),
        Paragraph("", style_bold),
        Paragraph("", style_bold),
        Paragraph(f"<b>{total_sum:,.2f} Kč</b>".replace(",", " "), style_bold),
    ])

    col_widths = [12 * mm, 128 * mm, 42 * mm, 24 * mm, 14 * mm, 26 * mm, 27 * mm]
    items_table = Table(table_rows, colWidths=col_widths, repeatRows=1)
    items_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, colors.HexColor("#F7F9FC")]),
        ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#E9EDF4")),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("PADDING", (0, 0), (-1, -1), 3.5),
    ]))
    elements.append(items_table)
    elements.append(Spacer(1, 5 * mm))
    elements.append(Paragraph("Dnešního dne dílo předané zhotovitelem objednatel přejímá. &nbsp;&nbsp;&nbsp;&nbsp; Podpis: ______________________", style_norm))

    doc.build(elements)


def main():
    wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True)
    active_mj = get_active_nomenclatures(wb)

    pool = []
    for sheet_name in wb.sheetnames:
        if sheet_name == "nomenklatury":
            continue
        clean_sheet = sheet_name.strip()
        mapped_nom = "602200" if clean_sheet == "PCO" else clean_sheet
        if mapped_nom not in active_mj:
            continue
        sheet_items = extract_sheet_items(wb[sheet_name], sheet_name)
        pool.extend(sheet_items)

    print(f"Celkem načteno {len(pool)} příkladů z aktivních listů ({len(active_mj)} aktivních nomenklatur).")

    rng = random.Random(RANDOM_SEED)
    sampled = rng.sample(pool, k=min(SAMPLE_SIZE, len(pool)))

    # 1. Generování PDF
    generate_pdf(sampled, active_mj, OUTPUT_PDF)
    print(f"PDF vygenerováno: {OUTPUT_PDF}")

    # 2. Generování referenčního JSON (Ground Truth)
    result_obj = {
        "items": [
            {"item": text, "nomenclature": nom}
            for text, nom in sampled
        ]
    }
    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(result_obj, f, ensure_ascii=False, indent=2)
    print(f"JSON vygenerován: {OUTPUT_JSON}")


if __name__ == "__main__":
    main()