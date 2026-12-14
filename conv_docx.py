"""Word（.docx）→ Markdown。mammoth で意味のある HTML にしてから、HTML 変換を通す。"""
import mammoth

from conv_html import html_to_markdown


def convert(path, kind, sink, result, **options):
    def image_handler(image):
        with image.open() as f:
            data = f.read()
        ext = (image.content_type or "image/png").split("/")[-1]
        return {"src": sink.add(data, ext), "alt": image.alt_text or "画像"}

    with open(path, "rb") as f:
        out = mammoth.convert_to_html(f, convert_image=mammoth.images.img_element(image_handler))
    seen = set()
    for msg in out.messages:
        text = msg.message
        if text not in seen:           # 同じ知らせが何十回も出るので、1 回にまとめる
            seen.add(text)
            result.warnings.append("Word: %s" % text)
    result.markdown = html_to_markdown(out.value, sink, result, base_note=False)
    if not result.markdown.strip():
        result.warnings.append("本文が見つかりませんでした（空の文書、または図形・テキストボックスだけの文書です）。")
