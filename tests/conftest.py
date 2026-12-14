"""試験用の文書を、その場で作る（バイナリを同梱しない）。"""
import io
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def png_bytes(color=(200, 30, 30)):
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (40, 30), color).save(buf, "PNG")
    return buf.getvalue()


@pytest.fixture
def png(tmp_path):
    p = tmp_path / "a.png"
    p.write_bytes(png_bytes())
    return str(p)
