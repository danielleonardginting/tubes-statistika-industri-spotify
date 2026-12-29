"""
Konversi panduan_tulis_tangan.md -> Panduan_Tulis_Tangan_Statistika_Industri.pdf
Menggunakan PyMuPDF Story (HTML/CSS -> A4 PDF) + font DejaVu Sans/Mono
agar seluruh simbol matematika Unicode dan subscript tampil bersih tanpa glitch.
"""

import html
import os
import re
import tempfile
import matplotlib
import pymupdf

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MD_PATH = os.path.join(BASE_DIR, "panduan_tulis_tangan.md")
PDF_OUT = os.path.join(BASE_DIR, "Panduan_Tulis_Tangan_Statistika_Industri.pdf")
FONT_DIR = os.path.join(os.path.dirname(matplotlib.__file__), "mpl-data", "fonts", "ttf")

_STAT_SUB_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:"
    r"(?P<b1>χ²|t'|t|F|f|z|e|S|r)_\((?P<s1>[^)]+)\)"
    r"|(?P<b2>χ²|t'|t|F|f|z|e|S|r)_(?P<s2>hitung|tabel|kritis|bawah|atas|min|baru|b)\b"
    r")"
)


def prettify_math_html(escaped_text: str) -> str:
    """Konversi H0/H1 dan notasi statistik underscore menjadi <sub> bersih di HTML."""
    escaped_text = re.sub(r"\bH0\b", "H₀", escaped_text)
    escaped_text = re.sub(r"\bH1\b", "H₁", escaped_text)

    def repl(m):
        b = m.group("b1") if m.group("b1") is not None else m.group("b2")
        s = m.group("s1") if m.group("s1") is not None else m.group("s2")
        s = s.replace(" ; ", "; ")
        return f"{b}<sub>{s}</sub>"

    return _STAT_SUB_RE.sub(repl, escaped_text)


def inline_md(text: str) -> str:
    code_tokens = []

    def repl_code(m):
        idx = len(code_tokens)
        inner = prettify_math_html(html.escape(m.group(1)))
        code_tokens.append(f"<code>{inner}</code>")
        return f"\x00CODE{idx}\x00"

    text = re.sub(r"`([^`]+)`", repl_code, text)
    text = prettify_math_html(html.escape(text))
    text = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", text)
    text = text.replace("-&gt;", "→")
    for idx, tok in enumerate(code_tokens):
        text = text.replace(f"\x00CODE{idx}\x00", tok)
    return text


def md_to_html_body(md_text: str) -> str:
    lines = md_text.splitlines()
    out = []
    i = 0
    n = len(lines)

    while i < n:
        ln = lines[i]
        stripped = ln.strip()

        if not stripped or stripped == "---":
            i += 1
            continue

        # Code block ```
        if stripped.startswith("```"):
            code_lines = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                raw_ln = lines[i][3:] if lines[i].startswith("   ") else lines[i]
                code_lines.append(prettify_math_html(html.escape(raw_ln)).replace("-&gt;", "→"))
                i += 1
            i += 1
            out.append("<pre>" + "\n".join(code_lines) + "</pre>")
            continue

        # H1
        if stripped.startswith("# "):
            out.append(f'<div class="doc-header"><h1>{inline_md(stripped[2:])}</h1>')
            out.append('<div class="doc-sub">Tugas Besar Statistika Industri &bull; Kelas SI-49-03 &bull; Program Studi S1 Sistem Informasi, Telkom University (2026)</div></div>')
            i += 1
            continue

        # H2 (Lembar 1..6 -> halaman baru)
        if stripped.startswith("## "):
            out.append(f'<h2 class="lembar-title page-break">{inline_md(stripped[3:])}</h2>')
            i += 1
            continue

        # H3
        if stripped.startswith("### "):
            out.append(f"<h3>{inline_md(stripped[4:])}</h3>")
            i += 1
            continue

        # Blockquote
        if stripped.startswith("> "):
            bq_lines = []
            while i < n and lines[i].strip().startswith(">"):
                content = lines[i].strip()[1:].strip()
                if content:
                    bq_lines.append(inline_md(content))
                i += 1
            out.append('<div class="callout">' + "<br/>".join(bq_lines) + "</div>")
            continue

        # Tabel Markdown (TANPA <thead> agar MuPDF Story tidak memunculkan ghost-header!)
        if stripped.startswith("|") and i + 1 < n and lines[i + 1].strip().startswith("|") and "---" in lines[i + 1]:
            tbl_lines = []
            while i < n and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            headers = [c.strip() for c in tbl_lines[0].strip("|").split("|")]
            aligns_raw = [c.strip() for c in tbl_lines[1].strip("|").split("|")]
            aligns = []
            for a in aligns_raw:
                if a.startswith(":") and a.endswith(":"):
                    aligns.append("center")
                elif a.endswith(":"):
                    aligns.append("right")
                else:
                    aligns.append("left")

            t_html = ['<table><tr class="hdr-row">']
            for h in headers:
                t_html.append(f"<th>{inline_md(h)}</th>")
            t_html.append("</tr>")
            for r_idx, r_ln in enumerate(tbl_lines[2:]):
                cells = [c.strip() for c in r_ln.strip("|").split("|")]
                is_total = any(c.startswith("**Total") or c.startswith("**Jumlah") for c in cells)
                row_cls = ' class="total-row"' if is_total else (' class="alt-row"' if r_idx % 2 == 1 else "")
                t_html.append(f"<tr{row_cls}>")
                for c_idx, c_val in enumerate(cells):
                    al = aligns[c_idx] if c_idx < len(aligns) else "left"
                    t_html.append(f'<td style="text-align:{al};">{inline_md(c_val)}</td>')
                t_html.append("</tr>")
            t_html.append("</table>")
            out.append("".join(t_html))
            continue

        # Checklist items
        if stripped.startswith("- [ ] "):
            items = []
            while i < n and lines[i].strip().startswith("- [ ] "):
                items.append(f'<li><span class="chk">&#9744;</span> {inline_md(lines[i].strip()[6:])}</li>')
                i += 1
            out.append('<ul class="checklist">' + "".join(items) + "</ul>")
            continue

        # Bullet list
        if stripped.startswith("- "):
            items = []
            while i < n and lines[i].strip().startswith("- ") and not lines[i].strip().startswith("- [ ] "):
                items.append(f"<li>{inline_md(lines[i].strip()[2:])}</li>")
                i += 1
            out.append("<ul>" + "".join(items) + "</ul>")
            continue

        # Numbered steps -> pertahankan nomor asli (1..6) meski dipisah oleh <pre> atau tabel!
        m_num = re.match(r"^(\d+)\.\s+(.*)$", stripped)
        if m_num:
            num_str, rest = m_num.group(1), m_num.group(2)
            out.append(f'<div class="step"><span class="step-num">{num_str}.</span> {inline_md(rest)}</div>')
            i += 1
            continue

        # Paragraf biasa
        out.append(f"<p>{inline_md(stripped)}</p>")
        i += 1

    return "\n".join(out)


def build_pdf():
    with open(MD_PATH, "r", encoding="utf-8") as f:
        md_text = f.read()

    # Pecah per bagian (Pengantar + Lembar 1..6) pada garis pemisah '---'
    # lalu render tiap bagian dalam pymupdf.Story terpisah agar bebas artefak tabel MuPDF!
    raw_sections = [sec.strip() for sec in re.split(r"(?m)^---\s*$", md_text) if sec.strip()]

    css = """
    @font-face {
        font-family: "DejaVuSans";
        src: url("DejaVuSans.ttf");
        font-weight: normal;
        font-style: normal;
    }
    @font-face {
        font-family: "DejaVuSans";
        src: url("DejaVuSans-Bold.ttf");
        font-weight: bold;
        font-style: normal;
    }
    @font-face {
        font-family: "DejaVuSans";
        src: url("DejaVuSans-Oblique.ttf");
        font-weight: normal;
        font-style: italic;
    }
    @font-face {
        font-family: "DejaVuMono";
        src: url("DejaVuSansMono.ttf");
        font-weight: normal;
        font-style: normal;
    }
    @font-face {
        font-family: "DejaVuMono";
        src: url("DejaVuSansMono-Bold.ttf");
        font-weight: bold;
        font-style: normal;
    }

    body {
        font-family: "DejaVuSans", sans-serif;
        font-size: 9.0pt;
        line-height: 1.44;
        color: #1F2933;
        margin: 0;
        padding: 0;
    }
    .doc-header {
        background-color: #8B1E24;
        color: #FFFFFF;
        padding: 14px 16px;
        margin-bottom: 12px;
    }
    .doc-header h1 {
        font-size: 13.5pt;
        margin: 0 0 4px 0;
        color: #FFFFFF;
        line-height: 1.3;
    }
    .doc-sub {
        font-size: 8.5pt;
        color: #F4DCDC;
    }
    h2.lembar-title {
        font-size: 11.2pt;
        color: #FFFFFF;
        background-color: #8B1E24;
        padding: 7px 11px;
        margin: 0 0 7px 0;
    }
    h3 {
        font-size: 9.6pt;
        color: #8B1E24;
        margin: 8px 0 4px 0;
        border-bottom: 1px solid #E2C6C8;
        padding-bottom: 2px;
    }
    p {
        margin: 3.5px 0 5.5px 0;
        text-align: justify;
    }
    .step {
        margin: 3px 0 4px 14px;
        text-indent: -14px;
        text-align: justify;
    }
    .step-num {
        font-weight: bold;
        color: #8B1E24;
        margin-right: 3px;
    }
    .callout {
        background-color: #FDF5F5;
        border-left: 3.5px solid #8B1E24;
        padding: 9px 12px;
        margin: 8px 0 10px 0;
        font-size: 8.8pt;
        line-height: 1.5;
    }
    code {
        font-family: "DejaVuMono", monospace;
        font-size: 8.2pt;
        background-color: #F1F3F5;
        padding: 0.5px 3px;
        color: #2B2D42;
    }
    h1 code, h2 code, th code {
        background-color: transparent;
        color: #FFFFFF;
        padding: 0;
    }
    sub {
        font-size: 72%;
    }
    pre {
        font-family: "DejaVuMono", monospace;
        font-size: 8.0pt;
        line-height: 1.42;
        background-color: #F6F8FA;
        border: 1px solid #D0D7DE;
        border-left: 3px solid #2F3E46;
        padding: 6px 9px;
        margin: 4px 0 7px 0;
        white-space: pre-wrap;
        color: #111827;
    }
    ul {
        margin: 3px 0 6px 0;
        padding-left: 18px;
    }
    li {
        margin: 2px 0;
    }
    ul.checklist {
        list-style-type: none;
        background-color: #FAFAFA;
        border: 1px dashed #BDBDBD;
        padding: 6px 10px;
        margin-top: 4px;
    }
    .chk {
        color: #8B1E24;
        font-weight: bold;
        margin-right: 4px;
    }
    table {
        width: 100%;
        border-collapse: collapse;
        margin: 5px 0 8px 0;
        font-size: 8.0pt;
    }
    tr.hdr-row th {
        background-color: #2F3E46;
        color: #FFFFFF;
        padding: 5px 6px;
        border: 1px solid #B8C2CC;
        text-align: center;
        font-weight: bold;
    }
    td {
        padding: 4px 6px;
        border: 1px solid #CFD8DC;
        vertical-align: middle;
    }
    tr.alt-row td {
        background-color: #F8F9FA;
    }
    tr.total-row td {
        background-color: #F4ECEC;
        font-weight: bold;
    }
    """

    mediabox = pymupdf.paper_rect("a4")
    margin_x = 44
    margin_top = 40
    margin_bot = 44
    content_rect = pymupdf.Rect(margin_x, margin_top, mediabox.width - margin_x, mediabox.height - margin_bot)

    tmp_fd, temp_pdf = tempfile.mkstemp(suffix=".pdf")
    os.close(tmp_fd)

    arch = pymupdf.Archive(FONT_DIR)
    writer = pymupdf.DocumentWriter(temp_pdf)
    for sec_md in raw_sections:
        sec_html = md_to_html_body(sec_md)
        full_html = f"<!DOCTYPE html><html><head><meta charset='utf-8'/></head><body>{sec_html}</body></html>"
        story = pymupdf.Story(html=full_html, user_css=css, archive=arch)
        more = True
        while more:
            dev = writer.begin_page(mediabox)
            more, _ = story.place(content_rect)
            story.draw(dev)
            writer.end_page()
        del story
    writer.close()
    del writer

    doc = pymupdf.open(temp_pdf)
    total_pages = len(doc)
    font_path = os.path.join(FONT_DIR, "DejaVuSans.ttf")
    for idx, page in enumerate(doc, 1):
        page.insert_font(fontname="dv", fontfile=font_path)
        footer_left = "Panduan Tulis Tangan - Tubes Statistika Industri (SI-49-03)"
        footer_right = f"Halaman {idx} dari {total_pages}"
        y_line = mediabox.height - 30
        page.draw_line(
            pymupdf.Point(margin_x, y_line),
            pymupdf.Point(mediabox.width - margin_x, y_line),
            color=(0.82, 0.82, 0.82),
            width=0.6,
        )
        page.insert_text(
            pymupdf.Point(margin_x, mediabox.height - 18),
            footer_left,
            fontname="dv",
            fontsize=7.5,
            color=(0.42, 0.45, 0.49),
        )
        tw = pymupdf.get_text_length(footer_right, fontname="helv", fontsize=7.5)
        page.insert_text(
            pymupdf.Point(mediabox.width - margin_x - tw - 4, mediabox.height - 18),
            footer_right,
            fontname="dv",
            fontsize=7.5,
            color=(0.42, 0.45, 0.49),
        )

    doc.save(PDF_OUT, garbage=4, deflate=True)
    doc.close()
    try:
        os.remove(temp_pdf)
    except OSError:
        pass
    print(f"Berhasil membuat PDF: {PDF_OUT} ({total_pages} halaman, {os.path.getsize(PDF_OUT):,} bytes)")


if __name__ == "__main__":
    build_pdf()
