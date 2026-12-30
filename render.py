"""Windows document adapter. The Blood executable supplies the numbered blocks."""
import json, re, sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent / ".deps"))
import docx
from docx.shared import Mm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT


def field(p, code):
    f = OxmlElement("w:fldSimple")
    f.set(qn("w:instr"), code)
    p._p.append(f)


def write(blocks, cfg, target):
    d = docx.Document()
    d.core_properties.author = ""
    s = d.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Mm(cfg["margin_mm"])
    s.header_distance = s.footer_distance = Mm(12.7)
    for name, size in (("Normal","body"),("Title","title"),("Heading 1","heading"),
                       ("Heading 2","body"),("Header","body"),("Footer","body")):
        st = d.styles[name]
        st.font.name = cfg["font"]
        st.font.size = Pt(cfg[size])
        st.font.bold = name.startswith("Heading") or name == "Title"
        st.font.color.rgb = RGBColor.from_string("000000")
        for a in ["asciiTheme","hAnsiTheme"]:
            st.element.rPr.rFonts.attrib.pop(qn("w:"+a),None)
        for border in st.element.xpath("./w:pPr/w:pBdr"):
            border.getparent().remove(border)
        pf = st.paragraph_format
        pf.line_spacing = float(cfg["spacing"])
        pf.space_before = Pt(0)
        pf.space_after = Pt(0 if name in ("Footer","Header") else cfg.get("paragraph_gap",20))
        pf.widow_control = True
    footer = s.footer.paragraphs[0]
    footer.alignment = 2
    field(footer,"PAGE")
    header = s.header.paragraphs[0]
    header.alignment = 2
    first = True
    for k,t in blocks:
        if k == "title":
            p = d.add_paragraph(t,"Title")
            p.alignment = 1
            p.paragraph_format.space_before = Pt(20)
        elif k == "meta":
            key, value = t.split(": ",1)
            p = d.add_paragraph()
            if key == "Keywords":
                p.add_run("Keywords: ").bold = True
                p.add_run(value)
            else:
                p.alignment = 1
                if key == "Author":
                    header.text = value
                    p.add_run(value).bold = True
                else:
                    p.add_run(value).italic = True
        elif k == "abstract":
            r = d.add_paragraph().add_run(t)
            r.bold, r.font.size = True, Pt(cfg["heading"])
        elif k in ("chapter","refs"):
            if first and cfg["contents"]:
                p = d.add_paragraph()
                p.paragraph_format.page_break_before = True
                r = p.add_run("Table of Contents")
                r.bold, r.font.size = True, Pt(cfg["heading"])
                field(d.add_paragraph(),r'TOC \o "1-1" \h \z')
            p = d.add_heading(t,1)
            p.paragraph_format.page_break_before = k == "refs" or cfg["chapter_breaks"] or (first and cfg["contents"])
            if not p.paragraph_format.page_break_before:
                p.paragraph_format.space_before = Pt(12)
            first = False
        elif k == "sub":
            d.add_heading(t,2)
        else:
            p = d.add_paragraph()
            p.alignment = 0 if k == "ref" else 3
            if k == "ref":
                p.paragraph_format.keep_together = True
                p.paragraph_format.space_after = Pt(12)
            for part in re.split(r"(https://doi\.org/\S+)", t):
                r = p.add_run(part)
                if part.startswith("https://doi.org/"):
                    link = OxmlElement("w:hyperlink")
                    link.set(qn("r:id"),p.part.relate_to(part,RT.HYPERLINK,is_external=True))
                    r.font.color.rgb = RGBColor.from_string("124099")
                    r.underline = True
                    link.append(r._r)
                    p._p.append(link)
    d.save(target)


def publish(raw, out, fmt):
    from win32com.client import DispatchEx
    word = DispatchEx("Word.Application")
    try:
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(raw.resolve()), AddToRecentFiles=False)
        try:
            doc.Fields.Update()
            doc.Repaginate()
            doc.Fields.Update()
            for toc in doc.TablesOfContents:
                toc.UpdatePageNumbers()
            if fmt != "pdf":
                doc.SaveAs2(str(out.with_suffix(".docx").resolve()),16,AddToRecentFiles=False)
            if fmt != "docx":
                doc.ExportAsFixedFormat(str(out.with_suffix(".pdf").resolve()),17)
        finally:
            doc.Close(0)
    finally:
        word.Quit()


def main(path, profile, fmt):
    import tempfile
    if fmt not in ("docx","pdf","both"):
        raise ValueError("choose docx, pdf or both")
    plan = json.loads(path.read_text(encoding="utf8"))
    cfg = json.loads(Path(profile).read_text(encoding="utf-8-sig"))
    out = path.parent/"output"
    out.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        raw = Path(tmp)/"draft.docx"
        write(plan["blocks"],cfg,raw)
        publish(raw,out/"paper",fmt)
    print(json.dumps({"ok":True,"output":str(out),"format":fmt},separators=(",",":")))


if __name__ == "__main__":
    try:
        main(Path(sys.argv[1]),*sys.argv[2:])
    except Exception as exc:
        sys.exit(str(exc))
