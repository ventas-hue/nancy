import streamlit as st
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import OrderedDict
from io import BytesIO
import datetime

# ─── Page config ───
st.set_page_config(
    page_title="Consolidador de Reportes",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─── Custom CSS ───
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');

:root {
    --navy: #1B2A4A;
    --blue: #2F5496;
    --light-blue: #D6E4F0;
    --green: #548235;
    --orange: #C55A11;
    --red: #C00000;
}

.main .block-container {
    padding-top: 2rem;
    max-width: 1100px;
}

h1, h2, h3 { font-family: 'Inter', sans-serif; }

.hero-header {
    background: linear-gradient(135deg, #1B2A4A 0%, #2F5496 50%, #44546A 100%);
    color: white;
    padding: 2.5rem 2rem;
    border-radius: 16px;
    margin-bottom: 2rem;
    text-align: center;
    box-shadow: 0 10px 40px rgba(27,42,74,0.3);
}
.hero-header h1 {
    font-size: 2.2rem;
    font-weight: 800;
    margin: 0;
    letter-spacing: -0.5px;
}
.hero-header p {
    font-size: 1rem;
    opacity: 0.85;
    margin-top: 0.5rem;
}

.kpi-card {
    background: white;
    border-radius: 12px;
    padding: 1.2rem;
    text-align: center;
    box-shadow: 0 2px 12px rgba(0,0,0,0.06);
    border-top: 4px solid;
    transition: transform 0.2s;
}
.kpi-card:hover { transform: translateY(-2px); }
.kpi-value {
    font-size: 2.2rem;
    font-weight: 800;
    font-family: 'Inter', sans-serif;
    line-height: 1.1;
}
.kpi-label {
    font-size: 0.7rem;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 1px;
    color: #808080;
    margin-top: 0.3rem;
}

.upload-zone {
    background: linear-gradient(135deg, #f8f9ff 0%, #e8ecf7 100%);
    border: 2px dashed #2F5496;
    border-radius: 16px;
    padding: 2rem;
    text-align: center;
    margin-bottom: 1.5rem;
}

.patient-row {
    display: flex;
    align-items: center;
    padding: 0.5rem 1rem;
    border-bottom: 1px solid #f0f0f0;
    font-size: 0.9rem;
}
.patient-row:nth-child(even) { background: #f7f9fc; }

.section-title {
    background: linear-gradient(90deg, #2F5496, #44546A);
    color: white;
    padding: 0.6rem 1.2rem;
    border-radius: 8px;
    font-weight: 600;
    font-size: 0.95rem;
    margin: 1.5rem 0 0.8rem 0;
}

.bar-q1 {
    background: #A9D18E;
    height: 20px;
    display: inline-block;
    border-radius: 3px 0 0 3px;
}
.bar-q2 {
    background: #F4B183;
    height: 20px;
    display: inline-block;
    border-radius: 0 3px 3px 0;
}

.footer-bar {
    background: #f2f2f2;
    padding: 1rem;
    border-radius: 8px;
    text-align: center;
    color: #808080;
    font-size: 0.8rem;
    margin-top: 2rem;
}

.success-box {
    background: linear-gradient(135deg, #e2efda, #c6e0b4);
    border-left: 5px solid #548235;
    padding: 1.5rem;
    border-radius: 8px;
    margin: 1rem 0;
}
</style>
""", unsafe_allow_html=True)

# ─── Color palette for Excel ───
NAVY = '1B2A4A'
DARK_BLUE = '1F3864'
MED_BLUE = '2F5496'
STEEL = '44546A'
LIGHT_BLUE = 'D6E4F0'
SOFT_BLUE = 'BDD7EE'
ICE = 'E9EFF7'
GREEN_DARK = '375623'
GREEN_MED = '548235'
GREEN_LIGHT = 'E2EFDA'
GREEN_ACCENT = 'A9D18E'
ORANGE_DARK = 'C55A11'
ORANGE_LIGHT = 'FCE4D6'
ORANGE_ACCENT = 'F4B183'
RED_ACCENT = 'C00000'
GOLD = 'BF8F00'
WHITE = 'FFFFFF'
GRAY_BG = 'F2F2F2'
GRAY_TEXT = '808080'
GRAY_DARK = '404040'
BLACK = '000000'

border_light = Border(bottom=Side(style='thin', color='D9D9D9'))
border_med = Border(
    left=Side(style='thin', color='B4C6E7'),
    right=Side(style='thin', color='B4C6E7'),
    top=Side(style='thin', color='B4C6E7'),
    bottom=Side(style='thin', color='B4C6E7')
)


def fill_range(ws, r1, c1, r2, c2, fill_color=None, font_obj=None, border_obj=None, align=None):
    f = PatternFill('solid', fgColor=fill_color) if fill_color else None
    for r in range(r1, r2+1):
        for c in range(c1, c2+1):
            cell = ws.cell(row=r, column=c)
            if f: cell.fill = f
            if font_obj: cell.font = font_obj
            if border_obj: cell.border = border_obj
            if align: cell.alignment = align


def make_kpi_card_excel(ws, row, col, value, label, color, width=3):
    end_col = col + width - 1
    for c in range(col, end_col + 1):
        ws.cell(row=row, column=c).fill = PatternFill('solid', fgColor=color)
        ws.cell(row=row, column=c).border = Border(top=Side(style='thick', color=color))
    ws.row_dimensions[row].height = 4

    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=end_col)
    cell = ws.cell(row=row+1, column=col)
    cell.value = value
    cell.font = Font(name='Arial', bold=True, size=26, color=color)
    cell.alignment = Alignment(horizontal='center', vertical='center')
    fill_range(ws, row+1, col, row+1, end_col, GRAY_BG)
    ws.row_dimensions[row+1].height = 42

    ws.merge_cells(start_row=row+2, start_column=col, end_row=row+2, end_column=end_col)
    cell = ws.cell(row=row+2, column=col)
    cell.value = label
    cell.font = Font(name='Arial', size=8, bold=True, color=GRAY_TEXT)
    cell.alignment = Alignment(horizontal='center', vertical='top')
    fill_range(ws, row+2, col, row+2, end_col, GRAY_BG)
    for c in range(col, end_col + 1):
        ws.cell(row=row+2, column=c).border = Border(bottom=Side(style='thin', color='D9D9D9'))


def make_section_header_excel(ws, row, col, end_col, text):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    cell = ws.cell(row=row, column=col)
    cell.value = text
    cell.font = Font(name='Arial', bold=True, size=11, color=WHITE)
    cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    fill_range(ws, row, col, row, end_col, MED_BLUE)
    ws.row_dimensions[row].height = 28


def extract_patients(file_bytes):
    """Extract patients from uploaded Excel file."""
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True, read_only=False)
    ws = wb[wb.sheetnames[0]]

    municipio = ""
    periodo = ""
    empresa = ""

    for row in ws.iter_rows(min_row=1, max_row=10, max_col=20):
        for cell in row:
            if cell.value:
                val = str(cell.value).strip()
                if 'periodo' in val.lower():
                    periodo = val.replace('Periodo que se informa:', '').replace('Periodo que se informa', '').strip()
                if 'operativa' in val.lower() or 'igsa' in val.lower():
                    empresa = val
                if cell.column >= 5 and cell.row in [5, 6] and val not in ['Municipio:', 'Municipio', 'Estado :', 'Michoacán', '']:
                    if not municipio and len(val) < 40:
                        municipio = val

    header_row = None
    for row in ws.iter_rows(min_row=1, max_row=15, max_col=30):
        for cell in row:
            if cell.value and 'apellido paterno' in str(cell.value).strip().lower():
                header_row = cell.row
                break
        if header_row:
            break

    if not header_row:
        wb.close()
        return [], municipio, periodo, empresa

    col_map = {}
    for cell in ws[header_row]:
        if cell.value:
            col_map[str(cell.value).strip().lower()] = cell.column

    total_col = col_map.get('total')
    col_ap_pat = col_map.get('apellido paterno')
    col_ap_mat = col_map.get('apellido materno')
    col_nombre = col_map.get('nombre(s)', col_map.get('nombre'))
    col_diag = col_map.get('diagnostico', col_map.get('diagnóstico'))
    col_edad = col_map.get('edad')
    col_unidad = col_map.get('unidad')
    col_muni = col_map.get('municipio')
    max_col = max(col_map.values()) if col_map else 30

    patients = []
    for row in ws.iter_rows(min_row=header_row + 1, max_col=max_col):
        rd = {c.column: c.value for c in row}
        ap = rd.get(col_ap_pat, '') if col_ap_pat else ''
        if not ap or str(ap).strip() == '' or str(ap).strip().lower() in ['total', 'total general']:
            continue
        total = rd.get(total_col, 0) if total_col else 0
        if total is None:
            total = 0
        patients.append({
            'ap_paterno': str(ap).strip(),
            'ap_materno': str(rd.get(col_ap_mat, '') or '').strip(),
            'nombre': str(rd.get(col_nombre, '') or '').strip(),
            'diagnostico': str(rd.get(col_diag, '') or '').strip(),
            'edad': rd.get(col_edad, '') if col_edad else '',
            'unidad': str(rd.get(col_unidad, '') or '').strip(),
            'municipio': str(rd.get(col_muni, '') or '').strip() or municipio,
            'sesiones': total if isinstance(total, (int, float)) else 0,
        })
    wb.close()
    return patients, municipio, periodo, empresa


def make_key(p):
    return (p['ap_paterno'].upper(), p['ap_materno'].upper(), p['nombre'].upper())


def create_consolidated_excel(patients, sede_name, month_name, year, per1, per2, empresa, total_q1, total_q2):
    """Create the consolidated Excel workbook with Dashboard + Data sheets."""
    total_all = total_q1 + total_q2
    num_patients = len(patients)
    avg_sessions = total_all / num_patients if num_patients else 0
    max_total = max((p['q1'] + p['q2'] for p in patients), default=0)

    # Diagnostico stats
    diag_count = {}
    for p in patients:
        d = p['diagnostico'] if p['diagnostico'] else 'Sin diagnóstico'
        diag_count[d] = diag_count.get(d, 0) + 1
    diag_sorted = sorted(diag_count.items(), key=lambda x: -x[1])

    # Unidad stats
    unidad_count = {}
    unidad_sesiones = {}
    for p in patients:
        u = p['unidad'] if p['unidad'] else 'Sin unidad'
        unidad_count[u] = unidad_count.get(u, 0) + 1
        unidad_sesiones[u] = unidad_sesiones.get(u, 0) + p['q1'] + p['q2']
    unidad_sorted = sorted(unidad_count.items(), key=lambda x: -x[1])

    wb = openpyxl.Workbook()

    # ===== DASHBOARD SHEET =====
    ds = wb.active
    ds.title = "DASHBOARD"
    ds.sheet_properties.tabColor = NAVY

    ds.column_dimensions['A'].width = 2
    for c in range(2, 19):
        ds.column_dimensions[get_column_letter(c)].width = 10
    ds.column_dimensions['B'].width = 4
    ds.column_dimensions['R'].width = 2

    # Header bar
    fill_range(ds, 1, 1, 1, 18, NAVY)
    ds.row_dimensions[1].height = 6

    ds.merge_cells('B2:Q2')
    ds['B2'] = sede_name
    ds['B2'].font = Font(name='Arial', bold=True, size=22, color=WHITE)
    ds['B2'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
    fill_range(ds, 2, 1, 2, 18, NAVY)
    ds.row_dimensions[2].height = 40

    ds.merge_cells('B3:Q3')
    ds['B3'] = f'REPORTE CONSOLIDADO MENSUAL  |  {month_name} {year}  |  Estado: Michoacán'
    ds['B3'].font = Font(name='Arial', size=10, color=SOFT_BLUE)
    ds['B3'].alignment = Alignment(horizontal='left', indent=1)
    fill_range(ds, 3, 1, 3, 18, DARK_BLUE)
    ds.row_dimensions[3].height = 24

    fill_range(ds, 4, 1, 4, 18, MED_BLUE)
    ds.row_dimensions[4].height = 3

    # KPI Cards
    ds.row_dimensions[5].height = 8
    make_kpi_card_excel(ds, 6, 2, num_patients, 'PACIENTES', DARK_BLUE, 3)
    make_kpi_card_excel(ds, 6, 6, total_q1, 'SESIONES QUINCENA 1', GREEN_MED, 3)
    make_kpi_card_excel(ds, 6, 10, total_q2, 'SESIONES QUINCENA 2', ORANGE_DARK, 3)
    make_kpi_card_excel(ds, 6, 14, total_all, 'TOTAL SESIONES', RED_ACCENT, 3)
    ds.row_dimensions[9].height = 6

    # Secondary KPIs
    ds.merge_cells('B10:D10')
    ds['B10'] = f'{avg_sessions:.1f}'
    ds['B10'].font = Font(name='Arial', bold=True, size=18, color=MED_BLUE)
    ds['B10'].alignment = Alignment(horizontal='center')
    ds.merge_cells('B11:D11')
    ds['B11'] = 'PROMEDIO / PACIENTE'
    ds['B11'].font = Font(name='Arial', size=8, color=GRAY_TEXT)
    ds['B11'].alignment = Alignment(horizontal='center')

    if total_q1 > 0:
        delta = ((total_q2 - total_q1) / total_q1) * 100
    else:
        delta = 0
    arrow = "+" if delta >= 0 else ""
    ds.merge_cells('F10:H10')
    ds['F10'] = f'{arrow}{delta:.1f}%'
    ds['F10'].font = Font(name='Arial', bold=True, size=18, color=GREEN_MED if delta >= 0 else RED_ACCENT)
    ds['F10'].alignment = Alignment(horizontal='center')
    ds.merge_cells('F11:H11')
    ds['F11'] = 'VARIACIÓN Q1 → Q2'
    ds['F11'].font = Font(name='Arial', size=8, color=GRAY_TEXT)
    ds['F11'].alignment = Alignment(horizontal='center')

    top_p = max(patients, key=lambda p: p['q1'] + p['q2'])
    ds.merge_cells('J10:P10')
    ds['J10'] = f'{top_p["ap_paterno"]} {top_p["ap_materno"]} {top_p["nombre"]}'
    ds['J10'].font = Font(name='Arial', bold=True, size=11, color=DARK_BLUE)
    ds['J10'].alignment = Alignment(horizontal='center')
    ds.merge_cells('J11:P11')
    ds['J11'] = f'PACIENTE CON MÁS SESIONES ({top_p["q1"] + top_p["q2"]})'
    ds['J11'].font = Font(name='Arial', size=8, color=GRAY_TEXT)
    ds['J11'].alignment = Alignment(horizontal='center')

    ds.row_dimensions[12].height = 10

    # Top 15
    r = 13
    make_section_header_excel(ds, r, 2, 17, 'TOP 15 PACIENTES POR SESIONES')
    r += 1

    ds.merge_cells(f'B{r}:E{r}')
    ds[f'B{r}'] = 'PACIENTE'
    ds[f'F{r}'] = 'Q1'
    ds[f'G{r}'] = 'Q2'
    ds.merge_cells(f'H{r}:M{r}')
    ds[f'H{r}'] = 'DISTRIBUCIÓN'
    ds.merge_cells(f'N{r}:O{r}')
    ds[f'N{r}'] = 'TOTAL'
    ds.merge_cells(f'P{r}:Q{r}')
    ds[f'P{r}'] = '% DEL TOTAL'

    for c in range(2, 18):
        cell = ds.cell(row=r, column=c)
        cell.font = Font(name='Arial', bold=True, size=9, color=STEEL)
        cell.fill = PatternFill('solid', fgColor='E8ECF1')
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = Border(bottom=Side(style='thin', color=MED_BLUE))
    ds.row_dimensions[r].height = 22

    top15 = sorted(patients, key=lambda p: p['q1'] + p['q2'], reverse=True)[:15]

    for i, p in enumerate(top15):
        r += 1
        name = f'{p["ap_paterno"]} {p["ap_materno"]}, {p["nombre"]}'
        tot = p['q1'] + p['q2']
        pct = (tot / total_all * 100) if total_all > 0 else 0

        ds.merge_cells(f'B{r}:E{r}')
        ds[f'B{r}'] = name[:40]
        ds[f'B{r}'].font = Font(name='Arial', size=9, color=GRAY_DARK)
        ds[f'B{r}'].alignment = Alignment(indent=1)

        ds[f'F{r}'] = p['q1']
        ds[f'F{r}'].font = Font(name='Arial', size=9, color=GREEN_DARK)
        ds[f'F{r}'].alignment = Alignment(horizontal='center')
        ds[f'F{r}'].fill = PatternFill('solid', fgColor=GREEN_LIGHT)

        ds[f'G{r}'] = p['q2']
        ds[f'G{r}'].font = Font(name='Arial', size=9, color=ORANGE_DARK)
        ds[f'G{r}'].alignment = Alignment(horizontal='center')
        ds[f'G{r}'].fill = PatternFill('solid', fgColor=ORANGE_LIGHT)

        if max_total > 0:
            q1_cols = max(0, round((p['q1'] / max_total) * 6))
            q2_cols = max(0, round((p['q2'] / max_total) * 6))
            for c in range(8, 8 + q1_cols):
                ds.cell(row=r, column=c).fill = PatternFill('solid', fgColor=GREEN_ACCENT)
            for c in range(8 + q1_cols, 8 + q1_cols + q2_cols):
                ds.cell(row=r, column=c).fill = PatternFill('solid', fgColor=ORANGE_ACCENT)
            for c in range(8 + q1_cols + q2_cols, 14):
                ds.cell(row=r, column=c).fill = PatternFill('solid', fgColor='ECECEC')

        ds.merge_cells(f'N{r}:O{r}')
        ds[f'N{r}'] = tot
        ds[f'N{r}'].font = Font(name='Arial', bold=True, size=10, color=DARK_BLUE)
        ds[f'N{r}'].alignment = Alignment(horizontal='center')

        ds.merge_cells(f'P{r}:Q{r}')
        ds[f'P{r}'] = f'{pct:.1f}%'
        ds[f'P{r}'].font = Font(name='Arial', size=9, color=GRAY_DARK)
        ds[f'P{r}'].alignment = Alignment(horizontal='center')

        if i % 2 == 0:
            for c in [2,3,4,5,14,15,16,17]:
                ds.cell(row=r, column=c).fill = PatternFill('solid', fgColor='F7F9FC')

        for c in range(2, 18):
            ds.cell(row=r, column=c).border = border_light
        ds.row_dimensions[r].height = 20

    r += 2

    # Diagnósticos y Unidades
    make_section_header_excel(ds, r, 2, 8, 'DIAGNÓSTICOS')
    make_section_header_excel(ds, r, 10, 17, 'UNIDADES')
    r += 1

    ds.merge_cells(f'B{r}:E{r}')
    ds[f'B{r}'] = 'DIAGNÓSTICO'
    ds.merge_cells(f'F{r}:G{r}')
    ds[f'F{r}'] = 'PACIENTES'
    ds[f'H{r}'] = '%'
    for c in range(2, 9):
        ds.cell(row=r, column=c).font = Font(name='Arial', bold=True, size=9, color=STEEL)
        ds.cell(row=r, column=c).fill = PatternFill('solid', fgColor='E8ECF1')
        ds.cell(row=r, column=c).alignment = Alignment(horizontal='center')
        ds.cell(row=r, column=c).border = Border(bottom=Side(style='thin', color=MED_BLUE))

    ds.merge_cells(f'J{r}:M{r}')
    ds[f'J{r}'] = 'UNIDAD'
    ds.merge_cells(f'N{r}:O{r}')
    ds[f'N{r}'] = 'PACIENTES'
    ds.merge_cells(f'P{r}:Q{r}')
    ds[f'P{r}'] = 'SESIONES'
    for c in range(10, 18):
        ds.cell(row=r, column=c).font = Font(name='Arial', bold=True, size=9, color=STEEL)
        ds.cell(row=r, column=c).fill = PatternFill('solid', fgColor='E8ECF1')
        ds.cell(row=r, column=c).alignment = Alignment(horizontal='center')
        ds.cell(row=r, column=c).border = Border(bottom=Side(style='thin', color=MED_BLUE))

    max_rows = max(len(diag_sorted), len(unidad_sorted))
    for i in range(max_rows):
        r += 1
        if i < len(diag_sorted):
            diag, cnt = diag_sorted[i]
            pct = (cnt / num_patients * 100) if num_patients else 0
            ds.merge_cells(f'B{r}:E{r}')
            ds[f'B{r}'] = diag
            ds[f'B{r}'].font = Font(name='Arial', size=9, color=GRAY_DARK)
            ds[f'B{r}'].alignment = Alignment(indent=1)
            ds.merge_cells(f'F{r}:G{r}')
            ds[f'F{r}'] = cnt
            ds[f'F{r}'].font = Font(name='Arial', bold=True, size=9, color=DARK_BLUE)
            ds[f'F{r}'].alignment = Alignment(horizontal='center')
            ds[f'H{r}'] = f'{pct:.0f}%'
            ds[f'H{r}'].font = Font(name='Arial', size=9, color=GRAY_TEXT)
            ds[f'H{r}'].alignment = Alignment(horizontal='center')

        if i < len(unidad_sorted):
            uni, cnt = unidad_sorted[i]
            ses = unidad_sesiones.get(uni, 0)
            ds.merge_cells(f'J{r}:M{r}')
            ds[f'J{r}'] = uni[:30]
            ds[f'J{r}'].font = Font(name='Arial', size=9, color=GRAY_DARK)
            ds[f'J{r}'].alignment = Alignment(indent=1)
            ds.merge_cells(f'N{r}:O{r}')
            ds[f'N{r}'] = cnt
            ds[f'N{r}'].font = Font(name='Arial', bold=True, size=9, color=DARK_BLUE)
            ds[f'N{r}'].alignment = Alignment(horizontal='center')
            ds.merge_cells(f'P{r}:Q{r}')
            ds[f'P{r}'] = ses
            ds[f'P{r}'].font = Font(name='Arial', bold=True, size=9, color=MED_BLUE)
            ds[f'P{r}'].alignment = Alignment(horizontal='center')

        for c in range(2, 18):
            ds.cell(row=r, column=c).border = border_light
        ds.row_dimensions[r].height = 18

    r += 2
    ds.merge_cells(f'B{r}:Q{r}')
    ds[f'B{r}'] = f'Generado automáticamente  |  {empresa or "OPERATIVA HOSPITALARIA SJ"}'
    ds[f'B{r}'].font = Font(name='Arial', size=8, italic=True, color=GRAY_TEXT)
    ds[f'B{r}'].alignment = Alignment(horizontal='center')
    ds.sheet_view.showGridLines = False

    # ===== DATA SHEET =====
    wd = wb.create_sheet("DATOS")
    wd.sheet_properties.tabColor = GREEN_MED

    wd.merge_cells('A1:K1')
    wd['A1'] = empresa or 'OPERATIVA HOSPITALARIA SJ, S.A. DE C.V'
    wd['A1'].font = Font(name='Arial', bold=True, size=12, color=DARK_BLUE)
    wd['A1'].alignment = Alignment(horizontal='center')

    wd.merge_cells('A2:K2')
    wd['A2'] = f'CONSOLIDADO MENSUAL  |  {sede_name}  |  {month_name} {year}'
    wd['A2'].font = Font(name='Arial', bold=True, size=11, color=MED_BLUE)
    wd['A2'].alignment = Alignment(horizontal='center')

    wd.merge_cells('A3:K3')
    periodos = per1
    if per2:
        periodos += f'  +  {per2}'
    wd['A3'] = periodos
    wd['A3'].font = Font(name='Arial', size=9, italic=True, color=GRAY_TEXT)
    wd['A3'].alignment = Alignment(horizontal='center')

    headers = ['No.', 'Apellido Paterno', 'Apellido Materno', 'Nombre(s)',
               'Diagnóstico', 'Edad', 'Unidad', 'Municipio',
               'Sesiones Q1', 'Sesiones Q2', 'TOTAL']

    for col, h in enumerate(headers, 1):
        cell = wd.cell(row=5, column=col, value=h)
        cell.font = Font(name='Arial', bold=True, size=10, color=WHITE)
        cell.fill = PatternFill('solid', fgColor=MED_BLUE)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
        cell.border = border_med

    for idx, p in enumerate(patients, 1):
        r = idx + 5
        vals = [idx, p['ap_paterno'], p['ap_materno'], p['nombre'],
                p['diagnostico'], p['edad'], p['unidad'], p['municipio'], p['q1'], p['q2']]
        for col, val in enumerate(vals, 1):
            cell = wd.cell(row=r, column=col, value=val)
            cell.font = Font(name='Arial', size=10)
            cell.border = border_med
            if col == 9:
                cell.fill = PatternFill('solid', fgColor=GREEN_LIGHT)
                cell.alignment = Alignment(horizontal='center')
            elif col == 10:
                cell.fill = PatternFill('solid', fgColor=ORANGE_LIGHT)
                cell.alignment = Alignment(horizontal='center')

        cell = wd.cell(row=r, column=11, value=f'=I{r}+J{r}')
        cell.font = Font(name='Arial', bold=True, size=10)
        cell.border = border_med
        cell.alignment = Alignment(horizontal='center')
        cell.number_format = '#,##0'

        if idx % 2 == 0:
            for col in range(1, 9):
                wd.cell(row=r, column=col).fill = PatternFill('solid', fgColor=ICE)

    tr = len(patients) + 6
    wd.merge_cells(f'A{tr}:H{tr}')
    cell = wd.cell(row=tr, column=1, value='TOTAL GENERAL')
    cell.font = Font(name='Arial', bold=True, size=11, color=WHITE)
    cell.fill = PatternFill('solid', fgColor=RED_ACCENT)
    cell.alignment = Alignment(horizontal='right')
    cell.border = border_med
    for c in range(2, 9):
        wd.cell(row=tr, column=c).fill = PatternFill('solid', fgColor=RED_ACCENT)
        wd.cell(row=tr, column=c).border = border_med

    for col, letter in [(9, 'I'), (10, 'J'), (11, 'K')]:
        cell = wd.cell(row=tr, column=col, value=f'=SUM({letter}6:{letter}{tr-1})')
        cell.font = Font(name='Arial', bold=True, size=11, color=WHITE)
        cell.fill = PatternFill('solid', fgColor=RED_ACCENT)
        cell.alignment = Alignment(horizontal='center')
        cell.border = border_med
        cell.number_format = '#,##0'

    widths = [5, 18, 18, 22, 12, 7, 28, 16, 12, 12, 12]
    for i, w in enumerate(widths, 1):
        wd.column_dimensions[get_column_letter(i)].width = w

    wd.freeze_panes = 'A6'
    wd.auto_filter.ref = f'A5:K{tr-1}'

    # Save to BytesIO
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


# ═══════════════════════════════════════════════════════════════════
#                          STREAMLIT UI
# ═══════════════════════════════════════════════════════════════════

# Hero Header
st.markdown("""
<div class="hero-header">
    <h1>📊 Consolidador de Reportes</h1>
    <p>Sube las dos quincenas → Genera el reporte consolidado con dashboard profesional</p>
</div>
""", unsafe_allow_html=True)

# Sidebar
with st.sidebar:
    st.markdown("### ⚙️ Configuración")
    sede_name = st.text_input("🏥 Nombre de la Sede", value="", placeholder="Ej: APATZINGAN CALIDAD")
    month_name = st.selectbox("📅 Mes", [
        "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
        "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"
    ])
    year = st.number_input("📆 Año", min_value=2020, max_value=2030, value=datetime.datetime.now().year)
    st.markdown("---")
    st.markdown("""
    <div style='text-align:center; color:#808080; font-size:0.8rem;'>
        <b>Consolidador v2.0</b><br>
        Operativa Hospitalaria SJ
    </div>
    """, unsafe_allow_html=True)

# Upload area
col1, col2 = st.columns(2)

with col1:
    st.markdown("""<div style='background:#e2efda; padding:0.8rem; border-radius:10px; text-align:center; border-left:4px solid #548235;'>
        <b style='color:#375623;'>📄 QUINCENA 1</b><br><span style='font-size:0.8rem; color:#808080;'>Días 1-15 del mes</span>
    </div>""", unsafe_allow_html=True)
    file_q1 = st.file_uploader("Subir archivo Quincena 1", type=["xlsx", "xlsm"], key="q1", label_visibility="collapsed")

with col2:
    st.markdown("""<div style='background:#fce4d6; padding:0.8rem; border-radius:10px; text-align:center; border-left:4px solid #C55A11;'>
        <b style='color:#C55A11;'>📄 QUINCENA 2</b><br><span style='font-size:0.8rem; color:#808080;'>Días 16-30/31 del mes</span>
    </div>""", unsafe_allow_html=True)
    file_q2 = st.file_uploader("Subir archivo Quincena 2", type=["xlsx", "xlsm"], key="q2", label_visibility="collapsed")

st.markdown("<br>", unsafe_allow_html=True)

# Process button
if file_q1 and file_q2:
    if st.button("🚀 GENERAR CONSOLIDADO", use_container_width=True, type="primary"):
        with st.spinner("Procesando archivos..."):
            # Extract
            bytes_q1 = file_q1.read()
            bytes_q2 = file_q2.read()

            q1_patients, muni1, per1, emp1 = extract_patients(bytes_q1)
            q2_patients, muni2, per2, emp2 = extract_patients(bytes_q2)
            empresa = emp1 or emp2

            if not q1_patients and not q2_patients:
                st.error("❌ No se encontraron pacientes en ninguno de los archivos. Verifica el formato.")
            else:
                # Merge
                merged = OrderedDict()
                for p in q1_patients:
                    k = make_key(p)
                    merged[k] = {**p, 'q1': p['sesiones'], 'q2': 0}
                for p in q2_patients:
                    k = make_key(p)
                    if k in merged:
                        merged[k]['q2'] = p['sesiones']
                    else:
                        merged[k] = {**p, 'q1': 0, 'q2': p['sesiones']}

                patients = list(merged.values())
                total_q1 = sum(p['q1'] for p in patients)
                total_q2 = sum(p['q2'] for p in patients)
                total_all = total_q1 + total_q2
                num_patients = len(patients)
                avg_sessions = total_all / num_patients if num_patients else 0

                # ── Show dashboard preview ──
                st.markdown("""<div class="success-box">
                    ✅ <b>Consolidado generado exitosamente</b>
                </div>""", unsafe_allow_html=True)

                # KPI Cards
                k1, k2, k3, k4 = st.columns(4)
                with k1:
                    st.markdown(f"""<div class="kpi-card" style="border-top-color:#1B2A4A;">
                        <div class="kpi-value" style="color:#1B2A4A;">{num_patients}</div>
                        <div class="kpi-label">Pacientes</div>
                    </div>""", unsafe_allow_html=True)
                with k2:
                    st.markdown(f"""<div class="kpi-card" style="border-top-color:#548235;">
                        <div class="kpi-value" style="color:#548235;">{total_q1:,}</div>
                        <div class="kpi-label">Sesiones Q1</div>
                    </div>""", unsafe_allow_html=True)
                with k3:
                    st.markdown(f"""<div class="kpi-card" style="border-top-color:#C55A11;">
                        <div class="kpi-value" style="color:#C55A11;">{total_q2:,}</div>
                        <div class="kpi-label">Sesiones Q2</div>
                    </div>""", unsafe_allow_html=True)
                with k4:
                    st.markdown(f"""<div class="kpi-card" style="border-top-color:#C00000;">
                        <div class="kpi-value" style="color:#C00000;">{total_all:,}</div>
                        <div class="kpi-label">Total Sesiones</div>
                    </div>""", unsafe_allow_html=True)

                st.markdown("<br>", unsafe_allow_html=True)

                # Secondary metrics
                s1, s2, s3 = st.columns(3)
                with s1:
                    st.metric("Promedio / Paciente", f"{avg_sessions:.1f}")
                with s2:
                    if total_q1 > 0:
                        delta_val = ((total_q2 - total_q1) / total_q1) * 100
                    else:
                        delta_val = 0
                    st.metric("Variación Q1 → Q2", f"{delta_val:+.1f}%")
                with s3:
                    top_p = max(patients, key=lambda p: p['q1'] + p['q2'])
                    st.metric("Paciente con más sesiones",
                              f"{top_p['ap_paterno']} {top_p['nombre'][:10]}",
                              f"{top_p['q1'] + top_p['q2']} sesiones")

                # Top patients table
                st.markdown('<div class="section-title">🏆 TOP 15 PACIENTES POR SESIONES</div>', unsafe_allow_html=True)

                top15 = sorted(patients, key=lambda p: p['q1'] + p['q2'], reverse=True)[:15]
                table_data = []
                for i, p in enumerate(top15, 1):
                    tot = p['q1'] + p['q2']
                    pct = (tot / total_all * 100) if total_all > 0 else 0
                    table_data.append({
                        "#": i,
                        "Paciente": f"{p['ap_paterno']} {p['ap_materno']}, {p['nombre']}",
                        "Q1": p['q1'],
                        "Q2": p['q2'],
                        "Total": tot,
                        "%": f"{pct:.1f}%"
                    })

                st.dataframe(table_data, use_container_width=True, hide_index=True)

                # Diagnostics and Units side by side
                dc1, dc2 = st.columns(2)

                with dc1:
                    st.markdown('<div class="section-title">🩺 DIAGNÓSTICOS</div>', unsafe_allow_html=True)
                    diag_count = {}
                    for p in patients:
                        d = p['diagnostico'] if p['diagnostico'] else 'Sin diagnóstico'
                        diag_count[d] = diag_count.get(d, 0) + 1
                    diag_data = [{"Diagnóstico": k, "Pacientes": v, "%": f"{v/num_patients*100:.0f}%"}
                                 for k, v in sorted(diag_count.items(), key=lambda x: -x[1])]
                    st.dataframe(diag_data, use_container_width=True, hide_index=True)

                with dc2:
                    st.markdown('<div class="section-title">🏨 UNIDADES</div>', unsafe_allow_html=True)
                    uni_count = {}
                    uni_ses = {}
                    for p in patients:
                        u = p['unidad'] if p['unidad'] else 'Sin unidad'
                        uni_count[u] = uni_count.get(u, 0) + 1
                        uni_ses[u] = uni_ses.get(u, 0) + p['q1'] + p['q2']
                    uni_data = [{"Unidad": k, "Pacientes": v, "Sesiones": uni_ses[k]}
                                for k, v in sorted(uni_count.items(), key=lambda x: -x[1])]
                    st.dataframe(uni_data, use_container_width=True, hide_index=True)

                # Generate Excel
                excel_output = create_consolidated_excel(
                    patients, sede_name or "SEDE", month_name, year,
                    per1, per2, empresa, total_q1, total_q2
                )

                st.markdown("<br>", unsafe_allow_html=True)
                st.download_button(
                    label="📥 DESCARGAR CONSOLIDADO EXCEL",
                    data=excel_output,
                    file_name=f"CONSOLIDADO_{sede_name or 'MENSUAL'}_{month_name}_{year}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    type="primary"
                )

                st.markdown(f"""<div class="footer-bar">
                    Generado automáticamente  |  {empresa or 'OPERATIVA HOSPITALARIA SJ'}  |  {datetime.datetime.now().strftime('%d/%m/%Y %H:%M')}
                </div>""", unsafe_allow_html=True)

elif file_q1 or file_q2:
    st.info("📎 Sube ambos archivos (Quincena 1 y Quincena 2) para continuar.")
else:
    st.markdown("""
    <div style='text-align:center; padding:3rem; color:#808080;'>
        <p style='font-size:3rem;'>📂</p>
        <p style='font-size:1.1rem;'>Sube los dos archivos de quincena para comenzar</p>
        <p style='font-size:0.85rem;'>Formatos aceptados: .xlsx, .xlsm</p>
    </div>
    """, unsafe_allow_html=True)
