"""
gestione_sostituzioni.exporters
Generazione ed esportazione dei prospetti ufficiali:
- Word (.docx) A Colori e Bianco/Nero
- Excel (.xlsx) tramite openpyxl (senza dipendenza obbligatoria da pandas)
- Anteprima di Stampa HTML/PDF e Report Statistiche HTML
"""

import os
import re
import html
import logging
import tempfile
import webbrowser
from datetime import datetime
from typing import List, Tuple, Dict, Any, Optional

from .config import Configuration
from .utils import to_slug

logger = logging.getLogger("GestioneSostituzioni.Exporters")

# --- Librerie opzionali ---

try:
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    import lxml  # noqa: F401
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False
    logger.info("python-docx non disponibile — esportazione Word disabilitata")

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = HAS_OPENPYXL


def set_docx_cell_shading(cell, color_hex):
    """Applica un colore di sfondo a una cella di tabella Word (.docx)."""
    if not color_hex:
        return
    fill = color_hex.lstrip('#').upper()
    try:
        shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill}"/>')
        cell._tc.get_or_add_tcPr().append(shading)
    except Exception as e:
        logger.debug(f"Impossibile applicare sfondo cella Word: {e}")


def compute_off_site_text(raw_target_input: str, abs_text: str, short_text: str,
                          explicit_off_site_text: str = "") -> str:
    """
    Calcola l'elenco dei docenti fuori sede combinando:
    1. Le voci esplicite inserite nel 4° riquadro 'Docenti Fuori Sede' (anche con singole ore);
    2. Eventuali docenti indicati solo nel filtro 'Docente' ma non assenti né in permesso breve.
    """
    entries: List[str] = []
    explicit_slugs = set()

    if explicit_off_site_text and explicit_off_site_text.strip():
        for line in re.split(r'[\n,;]+', explicit_off_site_text):
            cleaned = line.strip()
            if len(cleaned) > 1:
                entries.append(cleaned)
                parts = cleaned.split()
                while len(parts) > 1 and re.match(r'^([1-8][ª°]?(?:\s*-\s*[1-8][ª°]?)?)$', parts[-1].strip()):
                    parts.pop()
                slug = to_slug(" ".join(parts))
                if slug:
                    explicit_slugs.add(slug)

    ui_targets_set = {to_slug(x) for x in re.split(r'[,;]+', raw_target_input) if len(x.strip()) > 2} if raw_target_input else set()
    stats_targets_set = {to_slug(x) for x in re.split(r'[\n,]+', abs_text) if len(x.strip()) > 2}
    short_leaves_set = set()
    for line in short_text.splitlines():
        for entry in line.strip().split(','):
            parts = entry.strip().split()
            if len(parts) >= 2 and any(p.isdigit() for p in parts[1:]):
                s_slug = to_slug(parts[0])
                if s_slug:
                    short_leaves_set.add(s_slug)

    extra_off_site = sorted(ui_targets_set - stats_targets_set - short_leaves_set - explicit_slugs)
    entries.extend(extra_off_site)
    return "\n".join(entries) if explicit_off_site_text.strip() else ", ".join(entries)


def export_to_excel(path: str, rows_with_tags: List[Tuple[Tuple[Any, ...], str]],
                    abs_text: str, off_site_txt: str, short_text: str, cls_text: str,
                    date_label: str = "", day_label: str = ""):
    """Esporta il prospetto in formato Excel (.xlsx) formattato tramite openpyxl."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Prospetto Sostituzioni"

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    subhdr_fill = PatternFill("solid", fgColor="E2E8F0")
    subhdr_font = Font(bold=True, color="0F172A", size=10)

    title_str = f"{Configuration.SCHOOL_NAME} — Prospetto Sostituzioni"
    if day_label or date_label:
        title_str += f" ({day_label} {date_label})".strip()
    ws.merge_cells("A1:D1")
    ws["A1"] = title_str
    ws["A1"].font = Font(bold=True, size=13, color="1E293B")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    summary_rows = [
        ("Docenti Assenti", abs_text),
        ("Docenti Fuori Sede", off_site_txt),
        ("Permessi Brevi", short_text),
        ("Classi Assenti", cls_text),
    ]
    r_idx = 3
    for k_label, val in summary_rows:
        ws.cell(row=r_idx, column=1, value=k_label).font = subhdr_font
        ws.cell(row=r_idx, column=1).fill = subhdr_fill
        ws.cell(row=r_idx, column=1).border = border
        ws.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=4)
        c_val = ws.cell(row=r_idx, column=2, value=val.replace("\n", ", "))
        c_val.alignment = Alignment(wrap_text=True, vertical="top")
        c_val.border = border
        r_idx += 1

    r_idx += 1
    headers = ["Classe", "Ora", "Situazione", "Sostituzione"]
    for c_i, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=r_idx, column=c_i, value=h_text)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center" if c_i <= 2 else "left", vertical="center")
        cell.border = border
    ws.row_dimensions[r_idx].height = 24
    r_idx += 1

    for vals, tag in rows_with_tags:
        bg_hex = Configuration.COLORS.get(tag, "#FFFFFF").lstrip("#")
        row_fill = PatternFill("solid", fgColor=bg_hex)
        for c_i in range(1, 5):
            v = str(vals[c_i - 1]) if c_i - 1 < len(vals) else ""
            cell = ws.cell(row=r_idx, column=c_i, value=v)
            cell.fill = row_fill
            cell.border = border
            cell.alignment = Alignment(
                horizontal="center" if c_i <= 2 else "left",
                vertical="center",
                wrap_text=True
            )
            if c_i == 1:
                cell.font = Font(bold=True, size=10)
        ws.row_dimensions[r_idx].height = 24
        r_idx += 1

    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 36
    ws.column_dimensions["D"].width = 52
    wb.save(path)
    logger.info(f"Excel esportato con successo: {path}")


def export_to_word(path: str, mode: str, rows_with_tags: List[Tuple[Tuple[Any, ...], str]],
                   teacher_txt: str, day_txt: str, date_txt: str,
                   abs_txt: str, off_site_txt: str, short_txt: str, cls_abs_txt: str,
                   logo_path: Optional[str] = None):
    """Esporta il prospetto in formato Word (.docx) a colori o in bianco e nero."""
    if not HAS_DOCX:
        raise RuntimeError("Libreria python-docx non disponibile.")

    doc = Document()
    header = doc.sections[0].header
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.text = Configuration.SCHOOL_NAME

    if logo_path and os.path.exists(logo_path):
        p_logo = header.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.add_run().add_picture(logo_path, width=Inches(1.2))

    disp_date = date_txt or datetime.now().strftime('%d/%m/%Y')
    doc.add_heading(f"Prospetto Sostituzioni — {disp_date}", 0)
    doc.add_paragraph(f"Giorno: {day_txt}   |   Docenti: {teacher_txt or 'Tutti gli assenti'}")

    # 1. Tabella Riepilogo Assenze
    table_s = doc.add_table(rows=2, cols=4)
    table_s.style = 'Table Grid'
    hdr_s = table_s.rows[0].cells
    hdr_s_titles = ["Docenti Assenti", "Docenti Fuori Sede", "Permessi Brevi", "Classi Assenti"]
    for i, title in enumerate(hdr_s_titles):
        hdr_s[i].text = title
        p_c = hdr_s[i].paragraphs[0]
        p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p_c.runs:
            run.bold = True
            run.font.size = Pt(10)
        set_docx_cell_shading(hdr_s[i], "#E3F2FD" if mode == "color" else "#EEEEEE")

    row_s = table_s.rows[1].cells
    for i, val in enumerate([abs_txt, off_site_txt, short_txt, cls_abs_txt]):
        row_s[i].text = val
        for p_c in row_s[i].paragraphs:
            for run in p_c.runs:
                run.font.size = Pt(9.5)

    for row in table_s.rows:
        for cell in row.cells:
            cell.width = Inches(1.7)

    doc.add_paragraph("\n")

    # 2. Tabella Principale Sostituzioni
    table = doc.add_table(rows=1, cols=4)
    table.style = 'Table Grid'
    hdr = table.rows[0].cells
    for i, title in enumerate(["Classe", "Ora", "Situazione", "Sostituzione"]):
        hdr[i].text = title
        p_c = hdr[i].paragraphs[0]
        if i in (0, 1):
            p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p_c.runs:
            run.bold = True
            run.font.size = Pt(10.5)
            if mode == "color":
                run.font.color.rgb = RGBColor(255, 255, 255)
        set_docx_cell_shading(hdr[i], "#1565C0" if mode == "color" else "#E0E0E0")

    for vals, tag in rows_with_tags:
        row = table.add_row().cells
        bg_color = Configuration.COLORS.get(tag) if mode == "color" else None
        for i in range(4):
            val_str = str(vals[i]) if i < len(vals) else ""
            row[i].text = val_str
            p_c = row[i].paragraphs[0]
            if i in (0, 1):
                p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p_c.runs:
                    if i == 0:
                        run.bold = True
                    run.font.size = Pt(10)
            else:
                for p_sub in row[i].paragraphs:
                    for run in p_sub.runs:
                        run.font.size = Pt(9.5)
            if bg_color:
                set_docx_cell_shading(row[i], bg_color)

    col_widths = [Inches(1.0), Inches(0.6), Inches(2.2), Inches(3.0)]
    for row in table.rows:
        for i, w in enumerate(col_widths):
            row.cells[i].width = w

    doc.add_paragraph(f"\n© {Configuration.APP_AUTHOR}", style='Quote')
    doc.save(path)
    logger.info(f"Word esportato ({mode}): {path}")


def generate_print_preview_html(rows_with_tags: List[Tuple[Tuple[Any, ...], str]],
                                teacher_txt: str, day_txt: str, date_txt: str,
                                abs_txt: str, off_site_txt: str, short_txt: str, cls_abs_txt: str,
                                logo_path: Optional[str] = None) -> str:
    """Genera l'HTML sicuro (con html.escape) per l'anteprima di stampa / PDF."""
    esc = html.escape
    txt_ass = esc(abs_txt).replace('\n', '<br>')
    txt_per = esc(short_txt).replace('\n', '<br>')
    txt_cla = esc(cls_abs_txt).replace('\n', '<br>')
    txt_off = esc(off_site_txt).replace('\n', '<br>')
    disp_date = esc(date_txt or datetime.now().strftime('%d/%m/%Y'))
    logo_src = f"file://{os.path.abspath(logo_path)}" if (logo_path and os.path.exists(logo_path)) else ""

    css_rules = "\n".join(
        f"tr.{k} td {{ background-color: {v}; }}" for k, v in Configuration.COLORS.items()
    )

    rows_html = []
    for vals, tag in rows_with_tags:
        c0 = esc(str(vals[0])) if len(vals) > 0 else ""
        c1 = esc(str(vals[1])) if len(vals) > 1 else ""
        c2 = esc(str(vals[2])) if len(vals) > 2 else ""
        c3 = esc(str(vals[3])).replace("\n", "<br>") if len(vals) > 3 else ""
        safe_tag = re.sub(r'[^a-z_]', '', str(tag))
        rows_html.append(
            f"<tr class='{safe_tag}'><td><b>{c0}</b></td>"
            f"<td style='text-align:center'>{c1}</td><td>{c2}</td><td>{c3}</td></tr>"
        )

    return f"""<!DOCTYPE html>
<html lang="it"><head><meta charset="utf-8"><title>Prospetto Sostituzioni - {disp_date}</title>
<style>
body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; padding: 24px; color: #0F172A; }}
.header {{ text-align: center; border-bottom: 3px solid #1565C0; padding-bottom: 12px; margin-bottom: 18px; }}
.logo {{ max-height: 90px; display: block; margin: 0 auto 6px auto; }}
h1 {{ color: #1565C0; margin: 4px 0; font-size: 22px; }}
h3 {{ margin: 4px 0; color: #334155; font-size: 15px; }}
table {{ width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13.5px; }}
th, td {{ border: 1px solid #94A3B8; padding: 8px 10px; text-align: left; vertical-align: top; }}
th {{ background-color: #1E293B; color: white; }}
.summary-table th {{ background-color: #E2E8F0; color: #0F172A; text-align: center; }}
{css_rules}
@media print {{ body {{ padding: 0; }} }}
</style></head><body>
<div class="header">
    {'<img src="' + logo_src + '" class="logo">' if logo_src else ''}
    <h1>{esc(Configuration.SCHOOL_NAME)}</h1>
    <h3>Prospetto Sostituzioni — {esc(day_txt)} {disp_date}</h3>
    {f'<small>Filtro Docenti: {esc(teacher_txt)}</small>' if teacher_txt else ''}
</div>
<table class="summary-table">
    <tr><th width="25%">Docenti Assenti</th><th width="25%">Docenti Fuori Sede</th><th width="25%">Permessi Brevi</th><th width="25%">Classi Assenti</th></tr>
    <tr><td>{txt_ass or '—'}</td><td>{txt_off or '—'}</td><td>{txt_per or '—'}</td><td>{txt_cla or '—'}</td></tr>
</table>
<table>
    <tr><th width="14%">Classe</th><th width="8%" style="text-align:center">Ora</th><th width="34%">Situazione</th><th width="44%">Sostituzione</th></tr>
    {"".join(rows_html)}
</table>
<div style="text-align:center; margin-top:20px; color:#64748B; font-size:12px">© {esc(Configuration.APP_AUTHOR)} — {esc(Configuration.APP_NAME)} v{esc(Configuration.APP_VERSION)}</div>
<script>window.print()</script>
</body></html>"""


def generate_stats_html(w_pct: float, m_pct: float, t_pct: float, total_hours: int, agg_details: Dict[str, int]) -> str:
    """Genera il report HTML delle statistiche assenze (con html.escape)."""
    esc = html.escape
    rows_html = ""
    for name, hours in sorted(agg_details.items(), key=lambda x: x[1], reverse=True):
        rows_html += f"<tr><td>{esc(str(name))}</td><td><b>{int(hours)}</b></td></tr>"

    return f"""<!DOCTYPE html>
<html lang="it"><head><meta charset="utf-8"><title>Statistiche Assenze Docenti</title>
<style>
body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; padding: 24px; color: #0F172A; }}
.header {{ text-align: center; border-bottom: 2px solid #1E293B; margin-bottom: 20px; padding-bottom: 10px; }}
.kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 12px; margin: 16px 0; }}
.stat-box {{ border: 1px solid #CBD5E1; border-radius: 8px; padding: 12px; background-color: #F8FAFC; text-align: center; }}
.stat-box .val {{ font-size: 22px; font-weight: 700; color: #0284C7; }}
table {{ width: 100%; border-collapse: collapse; margin-top: 16px; }}
th, td {{ border: 1px solid #CBD5E1; padding: 8px 12px; text-align: left; }}
th {{ background-color: #1E293B; color: white; }}
tr:nth-child(even) {{ background-color: #F8FAFC; }}
</style></head><body>
<div class="header">
    <h1>Statistiche Assenze Docenti</h1>
    <p>{esc(Configuration.SCHOOL_NAME)} — Data report: {datetime.now().strftime('%d/%m/%Y')}</p>
</div>
<div class="kpi-grid">
    <div class="stat-box"><div>Settimanale</div><div class="val">{w_pct}%</div></div>
    <div class="stat-box"><div>Mensile</div><div class="val">{m_pct}%</div></div>
    <div class="stat-box"><div>Totale Anno</div><div class="val">{t_pct}%</div></div>
    <div class="stat-box"><div>Monte Ore Totale</div><div class="val">{total_hours}</div></div>
</div>
<h3>Dettaglio Ore Assenza per Docente</h3>
<table>
    <tr><th>Docente (Slug / Nominativo)</th><th>Ore Totali Assenza</th></tr>
    {rows_html or '<tr><td colspan="2">Nessun dato registrato</td></tr>'}
</table>
<div style="text-align:center; margin-top:20px; color:#64748B; font-size:12px">© {esc(Configuration.APP_AUTHOR)}</div>
<script>window.print()</script>
</body></html>"""


def open_html_in_browser(html_content: str, temp_files_registry: List[str]) -> str:
    """Salva l'HTML in un file temporaneo, lo registra per la pulizia e lo apre nel browser."""
    with tempfile.NamedTemporaryFile(delete=False, suffix='.html', mode='w', encoding='utf-8') as f:
        f.write(html_content)
    temp_files_registry.append(f.name)
    webbrowser.open('file://' + f.name)
    return f.name
