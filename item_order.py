"""
注文書（テンプレート/発注書/ の申込書・発注書）に載っている商品の並び順を読み取り、
納品書・部署別商品一覧で「カテゴリーの中を注文書の順番に並べる」ために使う。

- 並び順はテンプレートのファイル名順 → 表の中の上から順（左右2列の表は左列→右列）
- 照合は注文書作成と同じ考え方：商品コード → 商品名（空白無視・記号無視）→ 前方一致（一番長いもの）
- 注文書に載っていない商品は None（呼び出し側でカテゴリーの最後に商品名順で並べる）
"""
import os

import openpyxl

import order_form


def _loose(s: str) -> str:
    return order_form._loose(s)


class TemplateOrder:
    def __init__(self):
        self.by_code = {}   # {商品コード: 順番}
        self.by_loose = {}  # {記号・空白を除いた商品名: 順番}

    def __len__(self):
        return len(self.by_code) + len(self.by_loose)

    def position(self, name: str, code: str = ''):
        """商品の注文書上の順番（見つからなければ None）"""
        if code and code in self.by_code:
            return self.by_code[code]
        key = _loose(name)
        if not key:
            return None
        if key in self.by_loose:
            return self.by_loose[key]
        # 前方一致：注文書の商品名が CSV の商品名の頭に一致するもの（例：「楽しみま専科(小)」⇔「楽しみま専科（小・170g）」）
        best = None
        for tmpl_key, pos in self.by_loose.items():
            if key.startswith(tmpl_key) and (best is None or len(tmpl_key) > len(best[0])):
                best = (tmpl_key, pos)
        return best[1] if best else None


def load_template_order(template_dir: str = None) -> TemplateOrder:
    """テンプレート/発注書/ の全 .xlsx から商品の並び順を読む（読めないファイルは飛ばす）"""
    order = TemplateOrder()
    template_dir = template_dir or order_form.get_template_dir()
    if not os.path.isdir(template_dir):
        return order
    files = sorted(
        f for f in os.listdir(template_dir)
        if f.endswith('.xlsx') and not f.startswith('~$')
    )
    pos = 0
    for fname in files:
        try:
            ws = openpyxl.load_workbook(os.path.join(template_dir, fname)).active
            layouts = order_form.detect_layout(ws)
        except Exception:
            continue
        for name_col, code_col, _qty_col, start_row, end_row in layouts:
            for r in range(start_row, end_row + 1):
                name_val = ws.cell(row=r, column=name_col).value
                if name_val is None or order_form._merged_range(ws, r, name_col) is not None:
                    continue
                name = str(name_val).strip()
                if not name or name.isdigit():
                    continue
                pos += 1
                if code_col:
                    code_val = ws.cell(row=r, column=code_col).value
                    if code_val is not None and str(code_val).strip():
                        order.by_code.setdefault(str(code_val).strip(), pos)
                key = _loose(name)
                if key:
                    order.by_loose.setdefault(key, pos)
    return order


CODE_SOURCE_PATTERNS = ('注文書用*.csv', '納品書*.csv')


def find_code_sources(base_dir: str) -> list:
    """同じフォルダの注文書用CSV・納品書用CSV（それぞれ一番新しいもの）のパス一覧"""
    import glob
    found = []
    for pattern in CODE_SOURCE_PATTERNS:
        files = glob.glob(os.path.join(base_dir, pattern))
        if files:
            found.append(max(files, key=os.path.getmtime))
    return found


def load_name_to_code_from_files(paths) -> dict:
    """注文書用CSV・納品書用CSVから {商品名: 商品コード} を作る（商品名・商品コード列が無いファイルは飛ばす）"""
    import csv
    result = {}
    for path in paths:
        try:
            with open(path, encoding='utf-8-sig', newline='') as f:
                reader = csv.DictReader(f)
                if reader.fieldnames:
                    reader.fieldnames = [k.lstrip('﻿').strip() for k in reader.fieldnames]
                for row in reader:
                    name = (row.get('商品名') or '').strip()
                    code = (row.get('商品コード') or '').strip()
                    if name and code:
                        result.setdefault(name, code)
        except Exception:
            continue
    return result


def load_name_to_code(base_dir: str) -> dict:
    """同じフォルダの注文書用CSV・納品書用CSVから {商品名: 商品コード} を作る。
    部署別CSVには商品コードが無いので、部署別商品一覧で注文書と照合するときに使う（無ければ空）"""
    return load_name_to_code_from_files(find_code_sources(base_dir))


def sort_key(order: TemplateOrder, name: str, code: str = '') -> tuple:
    """カテゴリーの中での並べ替えキー：注文書の順番 → 注文書に無い商品は最後に商品名順"""
    p = order.position(name, code)
    return (0, p, '') if p is not None else (1, 0, name)
