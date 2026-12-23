import types

import conv_pdf


def _run(monkeypatch, pages):
    page = lambda: types.SimpleNamespace(width=600.0, height=800.0)
    fakes = [page() for _ in pages]
    by_id = {id(p): ls for p, ls in zip(fakes, pages)}
    monkeypatch.setattr(conv_pdf, "_extract_pages", lambda path, la: iter(fakes))
    monkeypatch.setattr(conv_pdf, "_lines_of", lambda p: by_id[id(p)])
    monkeypatch.setattr(conv_pdf, "_segments", lambda p: [])
    result = types.SimpleNamespace(warnings=[])
    conv_pdf.convert("x.pdf", "pdf", None, result)
    return result


def _line(text, size, y):
    return conv_pdf._Line(text, size, 50.0, 800.0 - y - size, 800.0 - y, None)


def test_束ねた_PDF_は_1ページ目の表題を見出しにする(monkeypatch):
    p1 = [_line("第1回理事会議案", 18.0, 50)] + [_line("本文の行です。" * 4, 10.5, 100 + 20 * i) for i in range(10)]
    rest = [[_line("資料の行です。" * 5, s, 50 + 30 * i) for i, s in enumerate((8.0, 9.0, 9.6, 11.0, 12.0, 13.0, 14.5, 16.0, 17.0))]]
    r = _run(monkeypatch, [p1] + rest)
    assert "# 第1回理事会議案" in r.markdown
    assert sum(1 for l in r.markdown.splitlines() if l.startswith("#")) == 1
    assert any("1 ページ目だけ" in w for w in r.warnings)


def test_1ページ目も大きさがばらつけば_見出しは作らない(monkeypatch):
    p1 = [_line("OCR の行です。" * 5, 8.0 + i * 1.3, 50 + 30 * i) for i in range(10)]
    r = _run(monkeypatch, [p1])
    assert not any(l.startswith("#") for l in r.markdown.splitlines())
    assert any("見出しは作りませんでした" in w for w in r.warnings)
