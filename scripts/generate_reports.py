import os
import datetime
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import weasyprint

FLOORS = ["LANTAI 1", "LANTAI 2", "LANTAI 3"]
DEFAULT_API_URL = (
    "https://script.google.com/macros/s/"
    "AKfycbzODHTPi9VM4Lt-BqhyjbrgfKH7dAlyZBRSBtOv8Zs4oJyZMrKwDzDAHLlf5yjQ2Wq7gQ/exec"
)
FALLBACK_XLSX = "monitoring-pekerjaan-2026-12-24 (1).xlsx"
OUT_DIR = "reports"


def normalize_room_no(val):
    s = str(val or "").strip().lstrip("#")
    if not s:
        return ""
    return s.zfill(3) if s.isdigit() else s.upper()


def escape_html(val):
    return (
        str(val or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def fetch_rows_from_api(api_url):
    resp = requests.get(api_url, timeout=60)
    resp.raise_for_status()
    payload = resp.json()
    if isinstance(payload, dict) and payload.get("ok") is False:
        raise RuntimeError(payload.get("error") or "API returned ok:false")
    rows = payload.get("rows") or payload.get("data") or []
    if not rows:
        raise RuntimeError("API returned empty rows")
    return rows


def build_data_from_rows(rows):
    status_map = {}
    summary = {fl: {"total": 0, "done": 0, "rooms": set()} for fl in FLOORS}
    items_by_floor = {fl: [] for fl in FLOORS}
    seen_items = {fl: set() for fl in FLOORS}
    rooms_by_floor = {fl: [] for fl in FLOORS}
    seen_rooms = {fl: set() for fl in FLOORS}

    for r in rows:
        fl = str(r.get("Lantai") or r.get("floor") or "").strip().upper()
        if fl not in summary:
            continue
        no_norm = normalize_room_no(r.get("No. Ruangan") or r.get("noRuangan"))
        nama = str(r.get("Nama Ruangan") or r.get("namaRuangan") or "").strip()
        item = str(r.get("Item Pekerjaan") or r.get("item") or "").strip().upper()
        status = str(r.get("Status") or r.get("status") or "").strip().lower()
        if not nama or not item:
            continue

        is_done = status == "selesai" or r.get("done") is True
        status_map[(fl, no_norm, item)] = is_done
        summary[fl]["total"] += 1
        summary[fl]["rooms"].add(no_norm)
        if is_done:
            summary[fl]["done"] += 1

        if item not in seen_items[fl]:
            seen_items[fl].add(item)
            items_by_floor[fl].append(item)

        rk = (no_norm, nama)
        if rk not in seen_rooms[fl]:
            seen_rooms[fl].add(rk)
            rooms_by_floor[fl].append(rk)

    return status_map, summary, items_by_floor, rooms_by_floor


def build_data_from_xlsx(path):
    wb_src = openpyxl.load_workbook(path, data_only=True)
    ws_det = wb_src["Checklist_Detail"]
    rows = []
    headers = [ws_det.cell(1, c).value for c in range(1, ws_det.max_column + 1)]
    for r in range(2, ws_det.max_row + 1):
        row_obj = {headers[c - 1]: ws_det.cell(r, c).value for c in range(1, len(headers) + 1) if headers[c - 1]}
        rows.append(row_obj)
    return build_data_from_rows(rows)


def build_excel(status_map, summary, items_by_floor, rooms_by_floor, out_path, date_str):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    navy_fill = PatternFill("solid", fgColor="0F3561")
    sub_navy_fill = PatternFill("solid", fgColor="1E4E8C")
    floor_banner_fill = PatternFill("solid", fgColor="FCE4D6")
    header_fill = PatternFill("solid", fgColor="E2E8F0")
    green_fill = PatternFill("solid", fgColor="86EFAC")
    amber_fill = PatternFill("solid", fgColor="FEF3C7")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    white_fill = PatternFill("solid", fgColor="FFFFFF")

    thin = Side(style="thin", color="CBD5E1")
    med_navy = Side(style="medium", color="0F3561")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_head = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    ws_sum = wb.create_sheet("Ringkasan")
    ws_sum.views.sheetView[0].showGridLines = True
    ws_sum.merge_cells("A1:G1")
    ws_sum["A1"] = "REKAP MONITORING PENYELESAIAN PEKERJAAN"
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws_sum["A1"].fill = navy_fill
    ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[1].height = 30

    ws_sum.merge_cells("A2:G2")
    ws_sum["A2"] = f"Tanggal Laporan: {date_str}  |  Sumber: Otomatis API / Checklist_Detail"
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="334155")

    sum_headers = ["Lantai", "Jumlah Ruangan", "Total Item", "Selesai", "Belum Selesai", "Progress (%)", "Status Visual"]
    for c_idx, h in enumerate(sum_headers, 1):
        cell = ws_sum.cell(4, c_idx, h)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = sub_navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_head
    ws_sum.row_dimensions[4].height = 24

    for i, fl in enumerate(FLOORS, start=5):
        st = summary[fl]
        tot, done = st["total"], st["done"]
        pct = done / tot if tot else 0.0
        vals = [fl, len(st["rooms"]), tot, done, tot - done, pct, "DALAM PROGRES" if done > 0 else "BELUM MULAI"]
        for c_idx, v in enumerate(vals, 1):
            cell = ws_sum.cell(i, c_idx, v)
            cell.border = border_cell
            cell.font = Font(name="Calibri", size=10, bold=(c_idx in (1, 6, 7)), color="0F172A")
            if c_idx == 1:
                cell.fill = floor_banner_fill
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            elif c_idx in (6, 7):
                if c_idx == 6:
                    cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = green_fill if pct >= 0.5 else amber_fill
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = white_fill
        ws_sum.row_dimensions[i].height = 22

    tot_rooms = sum(len(summary[fl]["rooms"]) for fl in FLOORS)
    tot_items = sum(summary[fl]["total"] for fl in FLOORS)
    tot_done = sum(summary[fl]["done"] for fl in FLOORS)
    tot_pct = tot_done / tot_items if tot_items else 0.0
    tot_vals = ["TOTAL", tot_rooms, tot_items, tot_done, tot_items - tot_done, tot_pct, f"{tot_pct * 100:.1f}% TERCAPAI"]
    for c_idx, v in enumerate(tot_vals, 1):
        cell = ws_sum.cell(8, c_idx, v)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF" if c_idx == 1 else "0F172A")
        cell.fill = navy_fill if c_idx == 1 else header_fill
        cell.border = border_head
        if c_idx == 6:
            cell.number_format = "0.0%"
        cell.alignment = Alignment(horizontal="center" if c_idx != 1 else "left", vertical="center")
    ws_sum.row_dimensions[8].height = 24

    for c_idx, w in enumerate([18, 16, 14, 14, 16, 16, 20], 1):
        ws_sum.column_dimensions[get_column_letter(c_idx)].width = w

    for fl in FLOORS:
        item_cols = items_by_floor[fl]
        rooms = sorted(rooms_by_floor[fl], key=lambda x: x[0])
        ws = wb.create_sheet(fl)
        ws.views.sheetView[0].showGridLines = True
        last_col = 2 + len(item_cols)

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        c1 = ws.cell(1, 1, f"MONITORING PENYELESAIAN PEKERJAAN — {fl}")
        c1.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        c1.fill = navy_fill
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 26

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
        c2 = ws.cell(2, 1, "Legenda: √ (Hijau) = Selesai  |  Kosong = Belum Selesai")
        c2.font = Font(name="Calibri", size=9, bold=True, color="0F172A")
        c2.fill = floor_banner_fill
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20

        for c_idx, h in enumerate(["NO", "NAMA RUANGAN"] + item_cols, 1):
            hc = ws.cell(4, c_idx, h)
            hc.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF" if c_idx <= 2 else "0F172A")
            hc.fill = sub_navy_fill if c_idx <= 2 else header_fill
            hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            hc.border = border_head
        ws.row_dimensions[4].height = 34

        for idx, (no_norm, nm_str) in enumerate(rooms):
            r_idx = 5 + idx
            row_fill = zebra_fill if idx % 2 == 1 else white_fill
            c_no = ws.cell(r_idx, 1, no_norm)
            c_no.font = Font(name="Calibri", size=9, bold=True, color="0F172A")
            c_no.alignment = Alignment(horizontal="center", vertical="center")
            c_no.fill = row_fill
            c_no.border = border_cell

            c_nm = ws.cell(r_idx, 2, nm_str)
            c_nm.font = Font(name="Calibri", size=9, color="0F172A")
            c_nm.alignment = Alignment(horizontal="left", vertical="center")
            c_nm.fill = row_fill
            c_nm.border = border_cell

            for c_offset, it_name in enumerate(item_cols):
                c_idx = 3 + c_offset
                done = status_map.get((fl, no_norm, it_name), False)
                cell = ws.cell(r_idx, c_idx, "√" if done else "")
                cell.font = Font(name="Calibri", size=10, bold=True, color="14532D" if done else "64748B")
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = green_fill if done else row_fill
                cell.border = border_cell
            ws.row_dimensions[r_idx].height = 19

        ws.column_dimensions["A"].width = 7
        ws.column_dimensions["B"].width = 34
        for c_idx in range(3, last_col + 1):
            ws.column_dimensions[get_column_letter(c_idx)].width = 14
        ws.freeze_panes = "C5"

    wb.save(out_path)


def build_pdf(status_map, summary, items_by_floor, rooms_by_floor, out_path, date_str):
    tot_rooms = sum(len(summary[fl]["rooms"]) for fl in FLOORS)
    tot_items = sum(summary[fl]["total"] for fl in FLOORS)
    tot_done = sum(summary[fl]["done"] for fl in FLOORS)
    tot_pct = (tot_done / tot_items * 100.0) if tot_items else 0.0

    html = [
        """<!DOCTYPE html><html lang="id"><head><meta charset="UTF-8"><style>
        @page { size: A4 landscape; margin: 12mm; }
        body { font-family: Arial, sans-serif; color: #0f172a; margin: 0; font-size: 8.5pt; }
        .header { background: #0f3561; color: #fff; padding: 12px 16px; border-radius: 6px; margin-bottom: 10px; }
        .kpi-row { display: flex; gap: 8px; margin-bottom: 12px; }
        .kpi { flex: 1; border: 1px solid #cbd5e1; border-radius: 6px; padding: 8px 10px; background: #f8fafc; }
        .kpi .lbl { font-size: 7.5pt; color: #64748b; text-transform: uppercase; font-weight: bold; }
        .kpi .val { font-size: 14pt; font-weight: bold; color: #0f3561; margin-top: 2px; }
        table { width: 100%; border-collapse: collapse; margin-bottom: 12px; }
        th { background: #1e4e8c; color: #fff; padding: 5px 6px; border: 1px solid #94a3b8; font-size: 7pt; }
        td { padding: 4px 6px; border: 1px solid #cbd5e1; font-size: 7pt; }
        .floor-title { background: #fce4d6; font-weight: bold; padding: 6px 10px; border-left: 4px solid #0f3561; margin-bottom: 6px; }
        .done { background: #86efac; color: #14532d; font-weight: bold; text-align: center; }
        .pending { background: #fef3c7; color: #92400e; text-align: center; }
        .num { text-align: center; }
        .page-break { page-break-before: always; }
        </style></head><body>""",
        f'<div class="header"><h1 style="margin:0;font-size:14pt;">Laporan Monitoring Penyelesaian Pekerjaan</h1>'
        f'<p style="margin:4px 0 0;font-size:8.5pt;color:#cbd5e1;">Tanggal Rekap: {date_str} &bull; Sumber: Otomatis API / Checklist_Detail</p></div>',
        '<div class="kpi-row">'
        f'<div class="kpi"><div class="lbl">Total Ruangan</div><div class="val">{tot_rooms}</div></div>'
        f'<div class="kpi"><div class="lbl">Total Checklist Item</div><div class="val">{tot_items:,}</div></div>'
        f'<div class="kpi"><div class="lbl">Item Selesai</div><div class="val">{tot_done:,}</div></div>'
        f'<div class="kpi"><div class="lbl">Progress Keseluruhan</div><div class="val">{tot_pct:.1f}%</div></div>'
        "</div>",
        "<table><thead><tr><th>Lantai</th><th>Ruangan</th><th>Total Item</th><th>Selesai</th><th>Belum</th><th>Progress</th></tr></thead><tbody>",
    ]

    for fl in FLOORS:
        st = summary[fl]
        pct = (st["done"] / st["total"] * 100.0) if st["total"] else 0.0
        cls = "done" if pct >= 50 else "pending"
        html.append(
            f"<tr><td><b>{escape_html(fl)}</b></td><td class='num'>{len(st['rooms'])}</td>"
            f"<td class='num'>{st['total']}</td><td class='num'>{st['done']}</td>"
            f"<td class='num'>{st['total'] - st['done']}</td><td class='{cls}'>{pct:.1f}%</td></tr>"
        )
    html.append("</tbody></table>")

    for fl in FLOORS:
        item_cols = items_by_floor[fl]
        rooms = sorted(rooms_by_floor[fl], key=lambda x: x[0])
        html.append(f'<div class="page-break"></div><div class="floor-title">{escape_html(fl)} — Matriks Ruangan</div>')
        html.append("<table><thead><tr><th>NO</th><th>NAMA RUANGAN</th>")
        html.extend(f"<th>{escape_html(ic)}</th>" for ic in item_cols)
        html.append("</tr></thead><tbody>")

        for no_norm, nm_str in rooms:
            html.append(f"<tr><td class='num'>{escape_html(no_norm)}</td><td>{escape_html(nm_str)}</td>")
            for ic in item_cols:
                done = status_map.get((fl, no_norm, ic), False)
                html.append("<td class='done'>√</td>" if done else "<td></td>")
            html.append("</tr>")
        html.append("</tbody></table>")

    html.append("</body></html>")
    weasyprint.HTML(string="".join(html)).write_pdf(out_path)


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    date_str = datetime.date.today().isoformat()
    api_url = os.getenv("API_URL") or DEFAULT_API_URL

    try:
        rows = fetch_rows_from_api(api_url)
        status_map, summary, items_by_floor, rooms_by_floor = build_data_from_rows(rows)
    except Exception as exc:
        print(f"API gagal ({exc}), pakai fallback {FALLBACK_XLSX}")
        status_map, summary, items_by_floor, rooms_by_floor = build_data_from_xlsx(FALLBACK_XLSX)

    excel_out = os.path.join(OUT_DIR, f"Monitoring_Pekerjaan_Berwarna_{date_str}.xlsx")
    pdf_out = os.path.join(OUT_DIR, f"Monitoring_Pekerjaan_Berwarna_{date_str}.pdf")

    build_excel(status_map, summary, items_by_floor, rooms_by_floor, excel_out, date_str)
    build_pdf(status_map, summary, items_by_floor, rooms_by_floor, pdf_out, date_str)
    print(f"Generated: {excel_out} & {pdf_out}")


if __name__ == "__main__":
    main()
