"""商品別 部署一覧（2026-12-18）

部署別CSVを読み込み、商品ごとに「どの部署に何個」を一覧にする。
商品の並びは部署別商品一覧・納品書と同じ（カテゴリー順 → カテゴリー内は注文書の順番）。
"""
import os
from datetime import datetime
from tkinter import filedialog, messagebox

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break

import item_order
# 1ページに入る高さ（pt）。A4縦・余白標準で実測約770pt。少し余裕を持たせる
PAGE_HEIGHT = 750
DEFAULT_ROW_HEIGHT = 15

from dept_product_list import (
    UNCATEGORIZED, category_sort_key, read_dept_csv, ask_name_to_code,
)


def build_product_data(dept_data: dict) -> dict:
    """{部署名: {商品名: 数量}} → {商品名: {部署名: 数量}}"""
    product_data = {}
    for dept, items in dept_data.items():
        for name, qty in items.items():
            if qty:
                product_data.setdefault(name, {})[dept] = qty
    return product_data


def run() -> None:
    csv_path = filedialog.askopenfilename(
        title='部署別CSVを選択してください（WordPressの「部署別CSVをダウンロード」）',
        filetypes=[('CSVファイル', '*.csv'), ('すべてのファイル', '*.*')],
    )
    if not csv_path:
        return

    loaded = read_dept_csv(csv_path)
    if loaded is None:
        return
    dept_data, name_to_category, use_categories = loaded

    tmpl_order = item_order.load_template_order()
    name_to_code = ask_name_to_code(csv_path)
    if name_to_code is None:
        return

    product_data = build_product_data(dept_data)
    unmatched_names = set()
    grouped = {}  # {カテゴリー: [商品名, ...]}
    for name in product_data:
        category = name_to_category.get(name)
        if category is None:
            if use_categories:
                unmatched_names.add(name)
            category = UNCATEGORIZED
        grouped.setdefault(category, []).append(name)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '商品別部署一覧'

    thin = Side(style='thin')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')
    category_font = Font(bold=True, size=12, color='1F2937')
    category_fill = PatternFill(fill_type='solid', fgColor='E5E7EB')
    product_font = Font(bold=True, size=12, color='FFFFFF')
    product_fill = PatternFill(fill_type='solid', fgColor='2563EB')
    total_fill = PatternFill(fill_type='solid', fgColor='DBEAFE')

    ws.merge_cells('A1:C1')
    ws['A1'].value = '商品別 部署一覧'
    ws['A1'].font = Font(bold=True, size=14)
    ws['A1'].alignment = center
    ws.row_dimensions[1].height = 30

    row = 2
    first_category = True
    page_used = 30  # タイトル行

    def new_page():
        nonlocal page_used
        # 直前は「合計行 → 空き行」。空き行だけが次のページにはみ出して白紙ページに
        # ならないよう、合計行（row-2）の直後で改ページする（空き行は次ページの先頭へ）
        ws.row_breaks.append(Break(id=row - 2))
        page_used = DEFAULT_ROW_HEIGHT
    for category in sorted(grouped.keys(), key=category_sort_key):
        if use_categories:
            # カテゴリーごとに改ページ（最初のカテゴリーは除く）
            if not first_category:
                new_page()
            first_category = False
            ws.merge_cells(f'A{row}:C{row}')
            c = ws.cell(row=row, column=1, value=category)
            c.font = category_font
            c.fill = category_fill
            c.alignment = Alignment(horizontal='left', vertical='center')
            ws.row_dimensions[row].height = 24
            row += 2
            page_used += 24 + DEFAULT_ROW_HEIGHT

        names = sorted(
            grouped[category],
            key=lambda n: item_order.sort_key(tmpl_order, n, name_to_code.get(n, '')),
        )
        for name in names:
            depts = product_data[name]
            total = sum(depts.values())

            # 商品の途中でページが分かれないように、入りきらなければ改ページ
            block_h = 22 + 18 * len(depts) + DEFAULT_ROW_HEIGHT
            if page_used > 0 and page_used + block_h > PAGE_HEIGHT:
                new_page()
            page_used += block_h + DEFAULT_ROW_HEIGHT

            # 商品名の見出し（商品名＋合計数量）
            ws.merge_cells(f'A{row}:B{row}')
            c = ws.cell(row=row, column=1, value=name)
            c.font = product_font
            c.fill = product_fill
            c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            c = ws.cell(row=row, column=3, value=f'計 {total}')
            c.font = product_font
            c.fill = product_fill
            c.alignment = center
            for col in (1, 2, 3):
                ws.cell(row=row, column=col).border = border
            ws.row_dimensions[row].height = 22
            row += 1

            for i, dept in enumerate(sorted(depts.keys()), start=1):
                ws.cell(row=row, column=1, value=i).alignment = center
                ws.cell(row=row, column=2, value=dept)
                ws.cell(row=row, column=3, value=depts[dept]).alignment = center
                for col in (1, 2, 3):
                    ws.cell(row=row, column=col).border = border
                ws.row_dimensions[row].height = 18
                row += 1

            # 合計行（数量の合計を式で入れる）
            first_dept_row = row - len(depts)
            ws.cell(row=row, column=2, value=f'合計（{len(depts)}部署）').alignment = Alignment(horizontal='right')
            ws.cell(row=row, column=3, value=f'=SUM(C{first_dept_row}:C{row - 1})').alignment = center
            for col in (1, 2, 3):
                cell = ws.cell(row=row, column=col)
                cell.border = border
                cell.fill = total_fill
                cell.font = Font(bold=True)
            row += 2  # 商品の間に1行あける

    ws.column_dimensions['A'].width = 5
    ws.column_dimensions['B'].width = 50
    ws.column_dimensions['C'].width = 10

    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f'A1:C{max(row - 1, 1)}'
    ws.oddFooter.center.text = '&P / &N'

    now = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_path = os.path.join(os.path.dirname(csv_path), f'商品別部署一覧_{now}.xlsx')
    try:
        wb.save(output_path)
    except Exception as e:
        messagebox.showerror('エラー', f'Excel出力エラー:\n{e}')
        return

    msg = f'出力完了（{len(product_data)}品）:\n{output_path}'
    if unmatched_names:
        sample = '\n'.join(sorted(unmatched_names)[:10])
        more = f'\n...他{len(unmatched_names) - 10}件' if len(unmatched_names) > 10 else ''
        msg += (
            f'\n\n※カテゴリーが特定できず「{UNCATEGORIZED}」に分類された商品が'
            f'{len(unmatched_names)}件あります:\n{sample}{more}'
        )
    messagebox.showinfo('完了', msg)
    os.startfile(output_path)


if __name__ == '__main__':
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    run()
    root.destroy()
