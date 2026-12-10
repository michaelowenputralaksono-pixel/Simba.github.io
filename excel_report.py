"""Pembuat laporan Excel per shift (layout fresh + grafik)."""
import os
from datetime import datetime, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.properties import PageSetupProperties

NAMA_BARANG = os.environ.get("NAMA_BARANG", "Barang")   # ganti: "Botol", "Paket", dst.

# Palet warna
TEAL, TEAL_DARK, TEAL_LIGHT = "0F766E", "134E4A", "E6F4F1"
AMBER, SLATE, GRAY_LINE = "F59E0B", "475569", "D5DEDC"
FONT = "Arial"


def fill(color):
    return PatternFill("solid", start_color=color)


def build_workbook(rows, shift_no, start, end, path):
    s0, e0 = start.replace(tzinfo=None), end.replace(tzinfo=None)
    wb = Workbook()

    # ===================== SHEET DATA =====================
    ds = wb.active
    ds.title = "Data"
    ds.sheet_properties.tabColor = AMBER
    ds.sheet_view.showGridLines = False
    thin = Side(style="thin", color=GRAY_LINE)
    for c, h in enumerate(["No", "Waktu Terdeteksi", "Shift"], 1):
        cell = ds.cell(row=1, column=c, value=h)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = fill(TEAL)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ds.row_dimensions[1].height = 24
    for i, t in enumerate(rows, 1):
        r = i + 1
        ds.cell(row=r, column=1, value=i)
        ds.cell(row=r, column=2, value=t).number_format = "dd/mm/yyyy hh:mm:ss"
        ds.cell(row=r, column=3, value=shift_no)
        for c in (1, 2, 3):
            cell = ds.cell(row=r, column=c)
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(horizontal="center")
            cell.border = Border(bottom=thin)
            if i % 2 == 0:
                cell.fill = fill("F4FAF8")
    ds.column_dimensions["A"].width = 8
    ds.column_dimensions["B"].width = 24
    ds.column_dimensions["C"].width = 9
    ds.freeze_panes = "A2"
    ds.auto_filter.ref = f"A1:C{max(len(rows) + 1, 2)}"
    last = max(len(rows) + 1, 2)

    # ===================== SHEET RINGKASAN =====================
    ws = wb.create_sheet("Ringkasan", 0)
    ws.sheet_properties.tabColor = TEAL
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col in "BCDEFGHIJKLM":
        ws.column_dimensions[col].width = 11.5
    ws.column_dimensions["N"].width = 2
    ws.column_dimensions["O"].hidden = True          # kolom bantu (jam mulai)

    # ---- Banner judul ----
    ws.merge_cells("B2:M2")
    ws.merge_cells("B3:M3")
    ws["B2"] = f"LAPORAN HASIL SORTIR {NAMA_BARANG.upper()}"
    ws["B2"].font = Font(name=FONT, size=20, bold=True, color="FFFFFF")
    ws["B3"] = (f"Shift {shift_no}   |   {s0:%d %b %Y}   |   "
                f"{s0:%H:%M} - {e0:%H:%M} WIB   |   Durasi 8 jam")
    ws["B3"].font = Font(name=FONT, size=10, color="B7E4DC")
    for r in (2, 3):
        for c in range(2, 14):
            ws.cell(row=r, column=c).fill = fill(TEAL_DARK)
        ws.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 38
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 10

    # ---- Tabel per jam (dibuat dulu agar kartu KPI bisa merujuk) ----
    T0 = 11                       # baris header tabel
    first, lastr, tot = T0 + 1, T0 + 8, T0 + 9
    rng_cnt = f"$C${first}:$C${lastr}"

    # ---- Kartu KPI ----
    cards = [
        ("B", "D", "TOTAL BARANG", f"=C{tot}", "#,##0", f'="terhitung selama shift"'),
        ("E", "G", "RATA-RATA PER JAM", f"=C{tot}/8", "#,##0.0", '="barang / jam"'),
        ("H", "J", "JAM TERSIBUK", f"=INDEX($B${first}:$B${lastr},MATCH(MAX({rng_cnt}),{rng_cnt},0))",
         "@", f'=MAX({rng_cnt})&" barang"'),
        ("K", "M", "JAM TERSEPI", f"=INDEX($B${first}:$B${lastr},MATCH(MIN({rng_cnt}),{rng_cnt},0))",
         "@", f'=MIN({rng_cnt})&" barang"'),
    ]
    accent = [TEAL, AMBER, "0E7490", SLATE]
    for (c1, c2, label, val, fmt, note), acc in zip(cards, accent):
        for r in (5, 6, 7):
            ws.merge_cells(f"{c1}{r}:{c2}{r}")
        ws[f"{c1}5"], ws[f"{c1}6"], ws[f"{c1}7"] = label, val, note
        ws[f"{c1}5"].font = Font(name=FONT, size=9, bold=True, color=SLATE)
        ws[f"{c1}6"].font = Font(name=FONT, size=22, bold=True, color=acc)
        ws[f"{c1}6"].number_format = fmt
        ws[f"{c1}7"].font = Font(name=FONT, size=9, color="64748B")
        for r in (5, 6, 7):
            ws[f"{c1}{r}"].alignment = Alignment(horizontal="center", vertical="center")
            for col in range(ord(c1), ord(c2) + 1):
                cell = ws[f"{chr(col)}{r}"]
                cell.fill = fill(TEAL_LIGHT)
                cell.border = Border(top=Side(style="thick", color=acc) if r == 5 else None)
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 38
    ws.row_dimensions[7].height = 20
    ws.row_dimensions[8].height = 14

    # ---- Judul seksi ----
    ws["B9"] = "Rincian Per Jam"
    ws["B9"].font = Font(name=FONT, size=13, bold=True, color=TEAL_DARK)
    ws.row_dimensions[9].height = 22
    ws.row_dimensions[10].height = 4

    # ---- Header tabel ----
    for c, h in zip("BCDE", ["Jam", "Jumlah", "Kumulatif", "% Total"]):
        cell = ws[f"{c}{T0}"]
        cell.value = h
        cell.font = Font(name=FONT, bold=True, color="FFFFFF", size=10)
        cell.fill = fill(TEAL)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws["O" + str(T0)] = "Mulai (kolom bantu)"
    ws.row_dimensions[T0].height = 22

    for h in range(8):
        r = first + h
        a, b = s0 + timedelta(hours=h), s0 + timedelta(hours=h + 1)
        ws[f"B{r}"] = f"{a:%H:%M} - {b:%H:%M}"
        ws[f"O{r}"] = a
        ws[f"O{r}"].number_format = "dd/mm/yyyy hh:mm"
        ws[f"C{r}"] = (f'=COUNTIFS(Data!$B$2:$B${last},">="&$O{r},'
                       f'Data!$B$2:$B${last},"<"&($O{r}+1/24))')
        ws[f"D{r}"] = f"=SUM($C${first}:C{r})"
        ws[f"E{r}"] = f"=IF($C${tot}=0,0,C{r}/$C${tot})"
        ws[f"E{r}"].number_format = "0.0%"
        for c in "BCDE":
            cell = ws[f"{c}{r}"]
            cell.font = Font(name=FONT, size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(bottom=thin)
            if h % 2 == 1:
                cell.fill = fill("F4FAF8")
            if c in "CD":
                cell.number_format = "#,##0"
        ws.row_dimensions[r].height = 20

    ws[f"B{tot}"], ws[f"C{tot}"] = "TOTAL", f"=SUM(C{first}:C{lastr})"
    ws[f"D{tot}"], ws[f"E{tot}"] = "", f"=SUM(E{first}:E{lastr})"
    ws[f"C{tot}"].number_format = "#,##0"
    ws[f"E{tot}"].number_format = "0.0%"
    for c in "BCDE":
        cell = ws[f"{c}{tot}"]
        cell.font = Font(name=FONT, bold=True, color=TEAL_DARK)
        cell.fill = fill("CDE9E4")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[tot].height = 22

    # ---- Grafik 1: batang jumlah per jam ----
    cats = Reference(ws, min_col=2, min_row=first, max_row=lastr)
    bar = BarChart()
    bar.type = "col"
    bar.title = "Jumlah Barang per Jam"
    bar.add_data(Reference(ws, min_col=3, min_row=T0, max_row=lastr), titles_from_data=True)
    bar.set_categories(cats)
    bar.legend = None
    bar.gapWidth = 55
    bar.series[0].graphicalProperties = GraphicalProperties(solidFill=TEAL)
    bar.series[0].graphicalProperties.line.noFill = True
    bar.dataLabels = DataLabelList()
    bar.dataLabels.showVal = True
    for a in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(bar.dataLabels, a, False)
    bar.y_axis.title = "Barang"
    bar.y_axis.majorGridlines.spPr = GraphicalProperties()
    bar.y_axis.majorGridlines.spPr.line.solidFill = "E2E8F0"
    bar.roundedCorners = False
    bar.title.overlay = False
    bar.y_axis.title.overlay = False
    bar.x_axis.delete = False
    bar.y_axis.delete = False
    bar.height, bar.width = 8.4, 15.2
    ws.add_chart(bar, f"G{T0 - 2}")

    # ---- Grafik 2: garis kumulatif ----
    CH2 = tot + 2
    ws[f"B{CH2}"] = "Akumulasi Selama Shift"
    ws[f"B{CH2}"].font = Font(name=FONT, size=13, bold=True, color=TEAL_DARK)
    line = LineChart()
    line.title = "Total Barang Terkumpul (Kumulatif)"
    line.add_data(Reference(ws, min_col=4, min_row=T0, max_row=lastr), titles_from_data=True)
    line.set_categories(cats)
    line.legend = None
    s = line.series[0]
    s.graphicalProperties.line.solidFill = AMBER
    s.graphicalProperties.line.width = 32000
    s.marker.symbol = "circle"
    s.marker.size = 7
    s.marker.graphicalProperties = GraphicalProperties(solidFill=AMBER)
    s.marker.graphicalProperties.line.solidFill = AMBER
    s.smooth = False
    line.y_axis.title = "Barang"
    line.y_axis.majorGridlines.spPr = GraphicalProperties()
    line.y_axis.majorGridlines.spPr.line.solidFill = "E2E8F0"
    line.roundedCorners = False
    line.title.overlay = False
    line.y_axis.title.overlay = False
    line.x_axis.delete = False
    line.y_axis.delete = False
    line.height, line.width = 8, 26.2
    ws.add_chart(line, f"B{CH2 + 1}")

    foot = CH2 + 18
    ws[f"B{foot}"] = (f"Dibuat otomatis {datetime.now():%d/%m/%Y %H:%M} dari sistem web sortir. "
                      "Data mentah ada di sheet 'Data'.")
    ws[f"B{foot}"].font = Font(name=FONT, size=8, italic=True, color="94A3B8")

    # Cetak: landscape, muat 1 halaman lebar
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.save(path)


