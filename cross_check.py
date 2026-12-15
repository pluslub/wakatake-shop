"""
クロスチェックスクリプト
部署別CSV（注文1件ずつの明細）と注文書用CSV（商品ごとの合計）を
別経路同士で突き合わせ、数量の一致・不一致を報告します。

- 部署別CSV: WooCommerce APIで注文単位に出力（商品内容 = 「商品名[カテゴリ] xN」形式）
- 注文書用CSV: SQLで商品ごとに集計
両方とも対象ステータスは processing/completed なので、一致していれば集計は正しい。
不一致があれば、部署別CSV側の注文番号から原因の注文を特定できます。
"""
import csv
import os
import re
import unicodedata
from tkinter import filedialog, messagebox, Tk

ITEM_RE = re.compile(r'^(.+)\[(.*)\]\s+x(\d+)$')
LEGACY_RE = re.compile(r'^(.+)\s+x(\d+)$')


def normalize(s: str) -> str:
    return ' '.join(unicodedata.normalize('NFKC', str(s)).split())


def parse_items(item_str: str):
    """商品内容の文字列 → [(商品名, 数量), ...]"""
    result = []
    for part in item_str.split(' | '):
        part = part.strip()
        m = ITEM_RE.match(part)
        if m:
            result.append((m.group(1).strip(), int(m.group(3))))
            continue
        m = LEGACY_RE.match(part)
        if m:
            result.append((m.group(1).strip(), int(m.group(2))))
    return result


def read_dept_csv(filepath):
    """部署別CSV → ({正規化商品名: 合計数量}, {正規化商品名: [注文番号,...]}, {正規化商品名: 表示名})"""
    qty = {}
    orders = {}
    display = {}
    with open(filepath, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
        cols = set(reader.fieldnames or [])
        if not {'注文番号', '商品内容'}.issubset(cols):
            raise ValueError(
                'このファイルは部署別CSVではありません。\n'
                'WordPressの「部署別に出力」でダウンロードしたCSVを選択してください。'
            )
        for row in reader:
            order_no = row.get('注文番号', '').strip()
            item_str = row.get('商品内容', '').strip()
            if not item_str:
                continue
            for name, q in parse_items(item_str):
                key = normalize(name)
                qty[key] = qty.get(key, 0) + q
                orders.setdefault(key, []).append(f'#{order_no} x{q}')
                display.setdefault(key, name)
    return qty, orders, display


def read_order_form_csv(filepath):
    """注文書用CSV → ({正規化商品名: 合計数量}, {正規化商品名: 表示名})"""
    qty = {}
    display = {}
    with open(filepath, encoding='utf-8-sig', newline='') as f:
        reader = csv.DictReader(f)
        if reader.fieldnames:
            reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
        cols = set(reader.fieldnames or [])
        if {'注文番号', '氏名'}.issubset(cols):
            raise ValueError(
                '部署別CSVが選択されています。\n'
                'WordPressの「注文書用に出力」でダウンロードしたCSVを選択してください。'
            )
        if '合計数量' not in cols:
            raise ValueError(
                'このファイルは注文書用CSVではありません。\n'
                'WordPressの「注文書用に出力」でダウンロードしたCSVを選択してください。'
            )
        for row in reader:
            name = row.get('商品名', '').strip()
            qty_str = row.get('合計数量', '0').strip().replace(',', '')
            if not name:
                continue
            try:
                q = int(float(qty_str))
            except ValueError:
                q = 0
            key = normalize(name)
            qty[key] = qty.get(key, 0) + q
            display.setdefault(key, name)
    return qty, display


def check(dept_path, form_path):
    dept_qty, dept_orders, dept_disp = read_dept_csv(dept_path)
    form_qty, form_disp = read_order_form_csv(form_path)

    print(f'部署別CSV : {os.path.basename(dept_path)} （{len(dept_qty)}商品）')
    print(f'注文書用CSV: {os.path.basename(form_path)} （{len(form_qty)}商品）\n')

    all_keys = sorted(set(dept_qty) | set(form_qty))
    ok = ng = 0

    for key in all_keys:
        d = dept_qty.get(key)
        f = form_qty.get(key)
        name = dept_disp.get(key) or form_disp.get(key) or key

        if d is not None and f is not None:
            if d == f:
                print(f'  [OK] {name} = {d}')
                ok += 1
            else:
                print(f'  [NG] 数量不一致: {name} (部署別={d}, 注文書用={f})')
                print(f'       内訳: {", ".join(dept_orders[key])}')
                ng += 1
        elif d is not None:
            print(f'  [NG] 注文書用CSVに無い: {name} (部署別={d})')
            print(f'       内訳: {", ".join(dept_orders[key])}')
            ng += 1
        else:
            print(f'  [NG] 部署別CSVに無い: {name} (注文書用={f})')
            ng += 1

    dept_total = sum(dept_qty.values())
    form_total = sum(form_qty.values())
    print(f'\n{"=" * 60}')
    print(f'総数量  部署別: {dept_total}個 / 注文書用: {form_total}個')
    print(f'結果    [OK]{ok}件  [NG]{ng}件')
    if ng == 0 and dept_total == form_total:
        print('-> 完全一致。集計は正しいです！')
    else:
        print('-> 不一致があります。内訳の注文番号を管理画面で確認してください。')
        print('   ※部署別CSVが「全部署」選択でエクスポートされているか確認')


def main():
    root = Tk()
    root.withdraw()

    dept_path = filedialog.askopenfilename(
        title='① 部署別CSVを選択（全部署でエクスポートしたもの）',
        filetypes=[('CSV', '*.csv'), ('すべて', '*.*')],
    )
    if not dept_path:
        return

    form_path = filedialog.askopenfilename(
        title='② 注文書用CSVを選択',
        filetypes=[('CSV', '*.csv'), ('すべて', '*.*')],
        initialdir=os.path.dirname(dept_path),
    )
    if not form_path:
        return

    try:
        check(dept_path, form_path)
    except ValueError as e:
        messagebox.showerror('エラー', str(e))
        return

    input('\nEnterキーで終了...')


if __name__ == '__main__':
    main()
