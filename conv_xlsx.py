"""Excel（.xlsx）→ Markdown。シートごとに見出しと表を作る。"""
import datetime

import openpyxl

from conv_text import md_table


def _fmt(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute, v.second) == (0, 0, 0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def convert(path, kind, sink, result, **options):
    values = openpyxl.load_workbook(path, data_only=True)        # 式の結果（最後に保存された値）
    formulas = openpyxl.load_workbook(path, data_only=False)
    parts = []
    no_cache = 0
    for ws in values.worksheets:
        if ws.sheet_state != "visible":
            result.warnings.append("非表示のシート「%s」は省きました。" % ws.title)
            continue
        rows = [[_fmt(c) for c in row] for row in ws.iter_rows(values_only=True)]
        # 末尾の空行・空列を落とす（Excel は使っていない範囲を持ちがち）
        while rows and not any(rows[-1]):
            rows.pop()
        width = max((max((i + 1 for i, c in enumerate(r) if c), default=0) for r in rows), default=0)
        rows = [r[:width] for r in rows]
        fws = formulas[ws.title]
        for row in fws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and ws[c.coordinate].value is None:
                    no_cache += 1
        if ws.merged_cells.ranges:
            result.warnings.append("シート「%s」に結合したマスがあります（%d 範囲）。結合の左上以外は空欄になります。"
                                   % (ws.title, len(ws.merged_cells.ranges)))
        if getattr(ws, "_images", None):
            result.warnings.append("シート「%s」の画像 %d 点は変換していません。" % (ws.title, len(ws._images)))
        if getattr(ws, "_charts", None):
            result.warnings.append("シート「%s」のグラフ %d 点は変換していません。" % (ws.title, len(ws._charts)))
        body = md_table(rows) if rows else "（空のシートです）"
        parts.append("## %s\n\n%s" % (ws.title, body))
    if no_cache:
        result.warnings.append("計算結果が保存されていない数式が %d か所あり、空欄になっています（Excel で一度開いて保存し直すと、値が入ります）。" % no_cache)
    result.markdown = "\n\n".join(parts)
    result.warnings.append("各シートの 1 行目を表の見出しとして扱いました。")
