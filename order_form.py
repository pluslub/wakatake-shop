import csv
import os
import re
import sys
import unicodedata
from datetime import datetime
from tkinter import filedialog, messagebox

import openpyxl

# テンプレートは テンプレート/発注書/ サブフォルダに配置
TEMPLATE_SUBFOLDER = '発注書'

# 注文書の書き込み位置は、テンプレートの見出しから自動判定する（シーズンごとの設定不要）
#   見出し行 … 「商品名/品名」と「数量/注文数/個数」が両方ある行
#   商品の行 … 見出しの下から「小計」「合計」の行の手前まで
NAME_HEADERS = {'商品名', '品名'}
QTY_HEADERS = {'数量', '注文数', '個数', '注文数量'}
CODE_HEADER_KEYWORD = 'コード'
END_KEYWORDS = ('小計', '合計')
HEADER_SEARCH_ROWS = 40


def normalize(s: str) -> str:
    """全角→半角・空白正規化（表記ゆれ吸収）"""
    return ' '.join(unicodedata.normalize('NFKC', s).split())


def get_template_dir() -> str:
    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        base_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_dir, 'テンプレート', TEMPLATE_SUBFOLDER)


def read_delivery_csv(filepath: str) -> tuple:
    """注文書用CSV → ({商品コード: 数量}, {正規化商品名: 数量})"""
    qty_by_code = {}
    qty_by_name = {}
    with open(filepath, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
        cols = set(reader.fieldnames or [])
        dept_cols = {'部署名', '氏名', '注文番号'}
        if dept_cols.issubset(cols):
            raise ValueError(
                '部署別CSVが選択されています。\n'
                'WordPressの「注文書用に出力」でダウンロードしたCSVを選択してください。'
            )
        if '単価(税込)' in cols or '合計金額(税込)' in cols:
            raise ValueError(
                '納品書用CSVが選択されています。\n'
                'WordPressの「注文書用に出力」でダウンロードしたCSVを選択してください。'
            )
        for row in reader:
            name    = row.get('商品名', '').strip()
            code    = row.get('商品コード', '').strip()
            qty_str = row.get('合計数量', '0').strip().replace(',', '')
            if not name:
                continue
            try:
                qty = int(float(qty_str))
            except ValueError:
                qty = 0
            if code:
                qty_by_code[code] = qty_by_code.get(code, 0) + qty
            qty_by_name[normalize(name)] = qty_by_name.get(normalize(name), 0) + qty
    return qty_by_code, qty_by_name


def _header_text(value) -> str:
    """見出し比較用：全角→半角・空白と改行を除去"""
    if value is None:
        return ''
    return ''.join(unicodedata.normalize('NFKC', str(value)).split())


def _merged_range(ws, row: int, col: int):
    """セルを含む結合範囲（なければ None）"""
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return rng
    return None


def detect_layout(ws) -> list:
    """
    見出しから書き込み位置を自動判定する。
    戻り値: [(品名列, 商品コード列 or None, 個数列, 開始行, 終了行), ...]（列は番号）
    見出しが見つからない場合は ValueError
    """
    for header_row in range(1, min(ws.max_row, HEADER_SEARCH_ROWS) + 1):
        names, qtys, codes = [], [], []
        for col in range(1, ws.max_column + 1):
            text = _header_text(ws.cell(row=header_row, column=col).value)
            if text in NAME_HEADERS:
                names.append(col)
            elif text in QTY_HEADERS:
                qtys.append(col)
            elif CODE_HEADER_KEYWORD in text:
                codes.append(col)
        if not names or not qtys:
            continue

        # 見出しが縦に結合されている場合は、その下から商品の行
        header_bottom = header_row
        for col in names + qtys:
            rng = _merged_range(ws, header_row, col)
            if rng:
                header_bottom = max(header_bottom, rng.max_row)

        layouts = []
        for i, name_header_col in enumerate(names):
            next_name = names[i + 1] if i + 1 < len(names) else ws.max_column + 1
            qty_col = next((c for c in qtys if name_header_col < c < next_name), None)
            if qty_col is None:
                continue
            code_col = next((c for c in codes if name_header_col < c < qty_col), None)

            # 商品の行：見出しの下から「小計」「合計」の行の手前まで
            start_row = header_bottom + 1
            end_row = ws.max_row
            for r in range(start_row, ws.max_row + 1):
                row_text = ''.join(
                    _header_text(ws.cell(row=r, column=c).value)
                    for c in range(name_header_col, qty_col + 1)
                )
                if any(k in row_text for k in END_KEYWORDS):
                    end_row = r - 1
                    break

            # 「商品名」見出しが複数列に結合されている場合（例：A列=番号、B列=商品名）、
            # 文字の商品名が一番多い列を品名列とする
            name_col = name_header_col
            rng = _merged_range(ws, header_row, name_header_col)
            if rng and rng.max_col > rng.min_col:
                def text_count(c):
                    return sum(
                        1 for r in range(start_row, end_row + 1)
                        if isinstance(ws.cell(row=r, column=c).value, str)
                        and not ws.cell(row=r, column=c).value.strip().isdigit()
                        and _merged_range(ws, r, c) is None
                    )
                name_col = max(range(rng.min_col, rng.max_col + 1), key=text_count)

            layouts.append((name_col, code_col, qty_col, start_row, end_row))

        if layouts:
            return layouts

    raise ValueError(
        '注文書の見出しが見つかりません。\n'
        f'「{"」「".join(sorted(NAME_HEADERS))}」と「{"」「".join(sorted(QTY_HEADERS))}」の'
        '見出しがある表にしてください。'
    )


def _loose(s: str) -> str:
    """ゆるい照合用：カッコ・記号・空白を除いた文字だけにする（例：「エコたわし（大）」→「エコたわし大」）"""
    return ''.join(ch for ch in normalize(s) if ch.isalnum())


def find_qty(name_val, code_val, qty_by_code: dict, qty_by_name: dict):
    """
    商品コード → 商品名（完全一致→スペース無視→記号無視→前方一致）の順で数量を探す。
    戻り値: (数量, 照合に使ったキー) / 見つからなければ (None, None)
    """
    if code_val:
        code = str(code_val).strip()
        if code in qty_by_code:
            return qty_by_code[code], ('code', code)
    tmpl = normalize(str(name_val))
    if tmpl in qty_by_name:
        return qty_by_name[tmpl], ('name', tmpl)
    tmpl_ns = tmpl.replace(' ', '')
    for csv_name, v in qty_by_name.items():
        if csv_name.replace(' ', '') == tmpl_ns:
            return v, ('name', csv_name)
    tmpl_loose = _loose(tmpl)
    if tmpl_loose:
        for csv_name, v in qty_by_name.items():
            if _loose(csv_name) == tmpl_loose:
                return v, ('name', csv_name)
    for csv_name, v in qty_by_name.items():
        if csv_name.startswith(tmpl) and len(csv_name) > len(tmpl) and csv_name[len(tmpl)] == ' ':
            return v, ('name', csv_name)
    return None, None


def read_csv_items(filepath: str) -> list:
    """注文書用CSV → [(正規化商品名, 商品コード, カテゴリ), ...]（書き込み漏れチェック用）"""
    items = []
    with open(filepath, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
        for row in reader:
            name = (row.get('商品名') or '').strip()
            if name:
                items.append((normalize(name), (row.get('商品コード') or '').strip(),
                              (row.get('カテゴリ') or '').strip()))
    return items


def fill_template(template_path: str, qty_by_code: dict, qty_by_name: dict, output_path: str) -> tuple:
    """テンプレートに個数を書き込み、(マッチ数, 総商品数, 使ったCSVのキー) を返す。見出しが無ければ ValueError"""
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active
    layouts = detect_layout(ws)

    matched = 0
    total = 0
    used = set()
    for name_col, code_col, qty_col, start_row, end_row in layouts:
        for r in range(start_row, end_row + 1):
            name_val = ws.cell(row=r, column=name_col).value
            # 空欄・見出し行（結合セル）・番号だけのセルは商品ではない
            if name_val is None or _merged_range(ws, r, name_col) is not None:
                continue
            if not str(name_val).strip() or str(name_val).strip().isdigit():
                continue
            total += 1
            code_val = ws.cell(row=r, column=code_col).value if code_col else None
            qty, key = find_qty(name_val, code_val, qty_by_code, qty_by_name)
            if qty is not None:
                ws.cell(row=r, column=qty_col).value = qty
                matched += 1
                used.add(key)

    wb.save(output_path)
    return matched, total, used


def run() -> None:
    template_dir = get_template_dir()

    csv_path = filedialog.askopenfilename(
        title='注文書用CSVを選択してください',
        filetypes=[('CSVファイル', '*.csv'), ('すべてのファイル', '*.*')],
    )
    if not csv_path:
        return

    try:
        qty_by_code, qty_by_name = read_delivery_csv(csv_path)
        csv_items = read_csv_items(csv_path)
    except Exception as e:
        messagebox.showerror('エラー', f'CSV読み込みエラー:\n{e}')
        return

    if not qty_by_name:
        messagebox.showerror('エラー', 'CSVにデータがありません')
        return

    now = datetime.now().strftime('%Y%m%d_%H%M%S')
    base_dir = os.path.dirname(csv_path)
    output_paths = []
    total_matched = 0
    total_items = 0

    all_templates = [
        f for f in os.listdir(template_dir)
        if f.endswith('.xlsx') and not f.startswith('~$')  # Excelで開いている時の一時ファイルは除外
    ]
    warnings = []
    used = set()
    done_templates = []
    for fname in all_templates:
        template_path = os.path.join(template_dir, fname)
        stem = os.path.splitext(fname)[0]
        out_path = os.path.join(base_dir, f'{stem}_{now}.xlsx')
        try:
            matched, items, used_keys = fill_template(template_path, qty_by_code, qty_by_name, out_path)
        except ValueError as e:
            warnings.append(f'【{fname}】\n{e}')
            continue
        except Exception as e:
            messagebox.showerror('エラー', f'{fname} の処理中にエラー:\n{e}')
            return
        total_matched += matched
        total_items += items
        output_paths.append(out_path)
        used |= used_keys
        done_templates.append(fname)

    # 書き込み漏れチェック：CSVの商品が注文書のどこにも書き込まれていなければ警告する
    # （若竹会・サロンドロワイヤル・ナイスユニなど、カテゴリに関係なく全商品が対象）
    missing = []
    for name, code, category in csv_items:
        if ('code', code) in used or ('name', name) in used:
            continue
        detail = '・'.join(x for x in (category, f'コード {code}' if code else '') if x)
        missing.append(f'・{name}' + (f'（{detail}）' if detail else ''))
    if missing:
        warnings.append(
            '次の商品は注文書の中に同じ商品名が見つからず、個数を入力できませんでした。\n'
            '注文書に手で記入するか、商品名の表記を確認してください。\n' + '\n'.join(missing)
        )

    if warnings:
        messagebox.showwarning('確認してください', '\n\n'.join(warnings))

    if not output_paths:
        messagebox.showerror('エラー', '出力できる注文書がありませんでした\nテンプレート/発注書/ フォルダを確認してください')
        return

    messagebox.showinfo(
        '完了',
        f'{len(output_paths)}件の注文書を出力しました\n'
        f'個数入力: {total_matched} / {total_items} 商品'
    )
    for path in output_paths:
        os.startfile(path)


if __name__ == '__main__':
    import tkinter as tk
    root = tk.Tk()
    root.withdraw()
    run()
    root.destroy()
