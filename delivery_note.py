import csv
import glob
import os
import sys
import shutil
from datetime import datetime
from tkinter import filedialog, messagebox

import openpyxl

# カテゴリー順は部署別商品一覧と共通（CATEGORY_ORDER は dept_product_list.py で管理）
from dept_product_list import CATEGORY_ORDER, category_sort_key, parse_items
import item_order  # カテゴリーの中は注文書（テンプレート/発注書/）の順番に並べる

TEMPLATE_NAME = 'ダイキン用納品書（総まとめ）.xlsx'
DATA_START_ROW = 8
DATA_END_ROW = 167

# 納品書用CSVにはカテゴリー列が無いため、同じフォルダの次のCSVからカテゴリーを読み取る（先にあるものを優先）
CATEGORY_SOURCE_PATTERNS = ('注文書用*.csv', '部署別*.csv', 'カテゴリ別*.csv')
NO_CATEGORY = '（カテゴリー不明）'


def get_template_path() -> str:
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, 'テンプレート', TEMPLATE_NAME)


def read_delivery_csv(filepath: str) -> list:
    rows = []
    with open(filepath, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        # BOM がヘッダーに残る場合に除去
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿') for k in reader.fieldnames]
        for row in reader:
            name = row.get('商品名', '').strip()
            unit_price = row.get('単価(税込)', '0').strip().replace(',', '')
            qty = row.get('合計数量', '0').strip().replace(',', '')
            if not name:
                continue
            try:
                rows.append({
                    'name': name,
                    'code': (row.get('商品コード') or '').strip(),
                    'unit_price': int(float(unit_price)),
                    'qty': int(float(qty)),
                })
            except ValueError:
                continue
    return rows


def _pick_category(value: str) -> str:
    """「若竹会 | チョコレート」のように複数ある場合は、表示順の早いカテゴリーを使う"""
    cats = [c.strip() for c in value.split('|') if c.strip()]
    if not cats:
        return ''
    return sorted(cats, key=category_sort_key)[0]


def read_category_map(filepath: str) -> tuple:
    """注文書用CSV・部署別CSV・カテゴリ別CSV → ({商品コード: カテゴリー}, {商品名: カテゴリー})
    どれでもないCSVなら ValueError"""
    by_code, by_name = {}, {}
    with open(filepath, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
        cols = set(reader.fieldnames or [])
        if {'商品名', 'カテゴリ'}.issubset(cols):           # 注文書用CSV
            for row in reader:
                name = (row.get('商品名') or '').strip()
                cat = _pick_category(row.get('カテゴリ') or '')
                code = (row.get('商品コード') or '').strip()
                if name and cat:
                    by_name.setdefault(name, cat)
                    if code:
                        by_code.setdefault(code, cat)
        elif '商品内容' in cols:                            # 部署別CSV・カテゴリ別CSV
            for row in reader:
                for name, cat, _qty in parse_items((row.get('商品内容') or '').strip()):
                    if cat:
                        by_name.setdefault(name, cat)
        else:
            raise ValueError('カテゴリーの入ったCSV（注文書用・部署別・カテゴリ別）ではありません。')
    return by_code, by_name


def find_category_source(base_dir: str):
    """同じフォルダから、カテゴリーを読み取れる一番新しいCSVを探す（無ければ None）"""
    for pattern in CATEGORY_SOURCE_PATTERNS:
        files = glob.glob(os.path.join(base_dir, pattern))
        if files:
            return max(files, key=os.path.getmtime)
    return None


def sort_by_category(data: list, by_code: dict, by_name: dict, order=None) -> tuple:
    """商品をカテゴリー順（カテゴリーの中は注文書の順番、注文書に無い商品は最後に商品名順）に並べ替える。
    戻り値: (並べ替えたリスト, カテゴリーが分からなかった商品名のリスト)"""
    unknown = []
    for row in data:
        cat = by_code.get(row['code']) if row['code'] else None
        cat = cat or by_name.get(row['name'])
        if not cat:
            unknown.append(row['name'])
            cat = NO_CATEGORY
        row['category'] = cat

    order = order if order is not None else item_order.load_template_order()

    def key(row):
        cat_key = ((len(CATEGORY_ORDER) + 1, '') if row['category'] == NO_CATEGORY
                   else category_sort_key(row['category']))
        return (cat_key, item_order.sort_key(order, row['name'], row['code']))

    return sorted(data, key=key), unknown


def fill_template(template_path: str, data: list, output_path: str) -> None:
    shutil.copy2(template_path, output_path)
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active

    # 納品日を今日に更新
    ws['C2'] = f'納品日　{datetime.now().strftime("%Y/%m/%d")}'

    # データ行をクリア（B〜E列のみ）
    for r in range(DATA_START_ROW, DATA_END_ROW + 1):
        ws.cell(row=r, column=2).value = None
        ws.cell(row=r, column=3).value = None
        ws.cell(row=r, column=4).value = None
        ws.cell(row=r, column=5).value = None

    # CSVデータを書き込む
    for i, row in enumerate(data):
        r = DATA_START_ROW + i
        if r > DATA_END_ROW:
            break
        ws.cell(row=r, column=2).value = row['name']
        ws.cell(row=r, column=3).value = row['unit_price']
        ws.cell(row=r, column=4).value = row['qty']
        ws.cell(row=r, column=5).value = f'=C{r}*D{r}'

    wb.save(output_path)


def run() -> None:
    template_path = get_template_path()
    if not os.path.exists(template_path):
        messagebox.showerror('エラー', f'テンプレートが見つかりません:\n{template_path}')
        return

    csv_path = filedialog.askopenfilename(
        title='納品書用CSVを選択してください',
        filetypes=[('CSVファイル', '*.csv'), ('すべてのファイル', '*.*')],
    )
    if not csv_path:
        return

    try:
        data = read_delivery_csv(csv_path)
    except Exception as e:
        messagebox.showerror('エラー', f'CSV読み込みエラー:\n{e}')
        return

    if not data:
        dept_cols = {"部署名", "氏名", "注文番号"}
        try:
            with open(csv_path, encoding='utf-8-sig', newline='') as _f:
                import csv as _csv
                _reader = _csv.DictReader(_f)
                _cols = set(_reader.fieldnames or [])
        except Exception:
            _cols = set()
        if dept_cols.issubset(_cols):
            messagebox.showerror('エラー', '部署別CSVが選択されています。\nWordPressの「納品書用に出力」でダウンロードしたCSVを選択してください。')
        elif 'カテゴリ' in _cols and '単価(税込)' not in _cols:
            messagebox.showerror('エラー', '注文書用CSVが選択されています。\nWordPressの「納品書用に出力」でダウンロードしたCSVを選択してください。')
        else:
            messagebox.showerror('エラー', 'CSVにデータがありません')
        return

    now = datetime.now().strftime('%Y%m%d_%H%M%S')
    base_dir = os.path.dirname(csv_path)
    output_path = os.path.join(base_dir, f'納品書_{now}.xlsx')

    # カテゴリー順に並べ替える（カテゴリーは同じフォルダの注文書用CSVなどから読み取る）
    notes = []
    source = find_category_source(base_dir)
    if source is None:
        source = filedialog.askopenfilename(
            title='カテゴリー順に並べるため、注文書用CSV（または部署別CSV）を選択してください'
                  '（キャンセルで並べ替えなし）',
            filetypes=[('CSVファイル', '*.csv'), ('すべてのファイル', '*.*')],
            initialdir=base_dir,
        )
    if source:
        try:
            by_code, by_name = read_category_map(source)
            data, unknown = sort_by_category(data, by_code, by_name)
            notes.append(f'カテゴリー順に並べました（カテゴリーは {os.path.basename(source)} から読み取り）')
            if unknown:
                sample = '\n'.join(unknown[:10])
                more = f'\n...他{len(unknown) - 10}件' if len(unknown) > 10 else ''
                notes.append(f'※カテゴリーが分からず最後に並べた商品が{len(unknown)}件あります:\n{sample}{more}')
        except Exception as e:
            notes.append(f'※カテゴリーを読み取れなかったため、並べ替えていません:\n{e}')
    else:
        notes.append('※カテゴリーのCSVが選ばれなかったため、並べ替えていません')

    if len(data) > DATA_END_ROW - DATA_START_ROW + 1:
        notes.append(f'※商品が{len(data)}件あり、納品書の行数（{DATA_END_ROW - DATA_START_ROW + 1}行）を超えた分は書き込まれていません')

    try:
        fill_template(template_path, data, output_path)
    except Exception as e:
        messagebox.showerror('エラー', f'Excel出力エラー:\n{e}')
        return

    messagebox.showinfo('完了', f'出力完了:\n{output_path}\n\n' + '\n\n'.join(notes))
    os.startfile(output_path)


if __name__ == '__main__':
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    run()
    root.destroy()
