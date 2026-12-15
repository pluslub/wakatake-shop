import csv
import os
import re
from datetime import datetime
from tkinter import filedialog, messagebox

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

NO_DEPT = '（部署なし）'


def read_csv(csv_path: str) -> dict:
    """部署別CSV → {部署名: {氏名: 合計金額}}"""
    dept_data = {}
    with open(csv_path, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
        cols = set(reader.fieldnames or [])
        if not {'部署名', '氏名', '合計金額(税込)'}.issubset(cols):
            raise ValueError(
                '部署別CSVを選択してください。\n'
                'WordPressの「部署別CSVをダウンロード」で出力したファイルを選択してください。'
            )
        for row in reader:
            dept = row.get('部署名', '').strip() or NO_DEPT
            name = row.get('氏名', '').strip()
            amount_str = row.get('合計金額(税込)', '0').strip().replace(',', '')
            if not name:
                continue
            try:
                amount = float(amount_str)
            except ValueError:
                amount = 0.0
            dept_data.setdefault(dept, {})
            dept_data[dept][name] = dept_data[dept].get(name, 0.0) + amount
    return dept_data


def create_excel(dept_data: dict, output_path: str) -> None:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(fill_type='solid', fgColor='2563EB')
    subtotal_font = Font(bold=True, color='1F2937')
    subtotal_fill = PatternFill(fill_type='solid', fgColor='E5E7EB')
    total_font = Font(bold=True, size=12)
    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def put_header(ws, titles):
        for col_idx, title in enumerate(titles, start=1):
            cell = ws.cell(row=2, column=col_idx, value=title)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border
        ws.row_dimensions[2].height = 25

    def put_title(ws, text):
        ws.merge_cells('A1:B1')
        ws['A1'].value = text
        ws['A1'].font = Font(bold=True, size=12)
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 50

    def put_amount_row(ws, row, label, amount, font=None, fill=None):
        c1 = ws.cell(row=row, column=1, value=label)
        c2 = ws.cell(row=row, column=2, value=round(amount))
        c2.number_format = '#,##0'
        c2.alignment = Alignment(horizontal='right', vertical='center')
        for cell in (c1, c2):
            cell.border = border
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
        ws.row_dimensions[row].height = 20

    depts = sorted(dept_data.keys())
    subtotals = {
        dept: sum(dept_data[dept].values()) for dept in depts
    }

    # 全体まとめシート（部署ごとの小計と総合計）
    ws = wb.create_sheet(title='全体まとめ')
    put_title(ws, '部署別 購入金額まとめ')
    put_header(ws, ['部署名', '購入金額(税込)'])
    row = 3
    for dept in depts:
        put_amount_row(ws, row, dept, subtotals[dept])
        row += 1
    put_amount_row(ws, row, '【総合計】', sum(subtotals.values()),
                   font=total_font, fill=subtotal_fill)
    ws.row_dimensions[row].height = 25
    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 16

    # 部署ごとのシート（氏名と金額、小計付き）
    for dept in depts:
        sheet_name = re.sub(r'[\\/*?:\[\]]', '', dept)[:31]
        ws = wb.create_sheet(title=sheet_name)
        put_title(ws, dept)
        put_header(ws, ['氏名', '購入金額(税込)'])

        row = 3
        for name in sorted(dept_data[dept].keys()):
            put_amount_row(ws, row, name, dept_data[dept][name])
            row += 1

        put_amount_row(ws, row, '【小計】', subtotals[dept],
                       font=subtotal_font, fill=subtotal_fill)
        ws.row_dimensions[row].height = 22

        ws.column_dimensions['A'].width = 20
        ws.column_dimensions['B'].width = 16

    wb.save(output_path)


def run() -> None:
    csv_path = filedialog.askopenfilename(
        title='部署別CSVを選択してください',
        filetypes=[('CSVファイル', '*.csv'), ('すべてのファイル', '*.*')],
    )
    if not csv_path:
        return

    try:
        dept_data = read_csv(csv_path)
    except Exception as e:
        messagebox.showerror('エラー', f'CSV読み込みエラー:\n{e}')
        return

    if not dept_data:
        messagebox.showerror('エラー', 'CSVにデータがありません')
        return

    now = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_path = os.path.join(os.path.dirname(csv_path), f'部署別氏名金額一覧_{now}.xlsx')

    try:
        create_excel(dept_data, output_path)
    except Exception as e:
        messagebox.showerror('エラー', f'Excel出力エラー:\n{e}')
        return

    messagebox.showinfo('完了', f'出力完了:\n{output_path}')
    os.startfile(output_path)


if __name__ == '__main__':
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    run()
    root.destroy()
