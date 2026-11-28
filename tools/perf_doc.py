"""Synthetic big thesis for timing SkripsiKit on whole-document actions (no real text, no real thesis).

    python tools/perf_doc.py OUT.docx [--paras N] [--old]

Writes a plain WordprocessingML file (no Word needed): cover, Daftar Isi / Daftar Tabel / Daftar Gambar
headings, 5 chapters (BAB heading + sub-bab + sub-sub-bab), body paragraphs with footnotes, tables with
captions (SEQ fields), small pictures with captions, one landscape section and a bibliography. Keep the
output in a temp directory only. Seeded: the same arguments give the same document.
"""
from __future__ import annotations

import argparse
import random
import struct
import sys
import zipfile
import zlib
from pathlib import Path
from xml.sax.saxutils import escape

WORDS = ("analisis data penelitian metode hasil sistem mahasiswa pendidikan pembelajaran model variabel "
         "pengaruh kualitas layanan kinerja organisasi pengguna aplikasi teknologi informasi proses "
         "pengembangan evaluasi strategi kebijakan masyarakat ekonomi sosial budaya lingkungan kesehatan "
         "responden instrumen populasi sampel teknik pengumpulan pengujian validitas reliabilitas "
         "hipotesis signifikan korelasi regresi pembahasan kesimpulan saran penelitian terdahulu teori "
         "konsep definisi karakteristik indikator dimensi faktor penentu efektivitas efisiensi dan yang "
         "dengan untuk pada dalam dari adalah merupakan sebagai terhadap oleh dapat akan telah serta "
         "tersebut antara sehingga karena bahwa jika maka ini itu juga lebih sangat").split()

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')


def png(w=240, h=140):
    raw = b"".join(b"\x00" + bytes((40 + (x * 3 + y) % 180) for x in range(w)) for y in range(h))

    def chunk(t, d):
        c = struct.pack(">I", len(d)) + t + d
        return c + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 0, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


class Builder:
    def __init__(self, seed=7, old=False):
        self.old = old                     # old-style thesis: typed numbers, no Heading styles
        self.rnd = random.Random(seed)
        self.body: list[str] = []
        self.foot: list[str] = []
        self.tab = self.fig = 0

    def text(self, n):
        w = [self.rnd.choice(WORDS) for _ in range(n)]
        w[0] = w[0].capitalize()
        return " ".join(w) + "."

    @staticmethod
    def p(runs, style=None, ppr=""):
        st = f'<w:pStyle w:val="{style}"/>' if style else ""
        return f"<w:p><w:pPr>{st}{ppr}</w:pPr>{runs}</w:p>"

    @staticmethod
    def r(t, rpr=""):
        return f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{escape(t)}</w:t></w:r>'

    def para(self, nwords, with_note=False):
        runs = self.r(self.text(nwords))
        if with_note:
            self.foot.append(self.text(14))
            runs += f'<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="{len(self.foot)}"/></w:r>'
        self.body.append(self.p(runs))

    def head(self, level, t):
        if self.old:
            ppr = '<w:keepNext/><w:jc w:val="center"/>' if level == 1 else '<w:keepNext/><w:jc w:val="left"/>'
            self.body.append(self.p(self.r(t, "<w:b/>"), None, ppr))
        else:
            self.body.append(self.p(self.r(t), f"Heading{level}"))

    def caption(self, label):
        n = self.tab if label == "Tabel" else self.fig
        fld = (f'<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SEQ {label} \\* ARABIC </w:instrText></w:r>'
               f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{n}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>')
        self.body.append(self.p(self.r(label + " ") + fld + self.r(". " + self.text(6)), "Caption"))

    def table(self):
        self.tab += 1
        self.caption("Tabel")
        rows = []
        for ri in range(5):
            cells = "".join(f'<w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr>{self.p(self.r(self.text(2)))}</w:tc>' for _ in range(4))
            rows.append(f"<w:tr>{cells}</w:tr>")
        self.body.append('<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/></w:tblPr>'
                         '<w:tblGrid>' + '<w:gridCol w:w="1800"/>' * 4 + "</w:tblGrid>" + "".join(rows) + "</w:tbl>")
        self.body.append(self.p(""))

    def figure(self):
        self.fig += 1
        cx, cy = 2743200, 1600200
        d = (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
             f'<wp:docPr id="{self.fig}" name="Gambar {self.fig}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
             f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{self.fig}" name="g.png"/><pic:cNvPicPr/></pic:nvPicPr>'
             f'<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
             f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
             f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
        self.body.append(self.p(d, None, '<w:jc w:val="center"/><w:keepNext/>'))
        self.caption("Gambar")

    def section_break(self, landscape=False):
        size = '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' if landscape else '<w:pgSz w:w="11906" w:h="16838"/>'
        self.body.append(self.p("", None, f'<w:sectPr><w:type w:val="nextPage"/>{size}'
                                '<w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>'))

    def build(self, total_paras):
        for t in ("UNIVERSITAS CONTOH", "FAKULTAS CONTOH", "ANALISIS SINTETIS UNTUK UJI KECEPATAN", "SKRIPSI"):
            self.body.append(self.p(self.r(t, "<w:b/>"), None, '<w:jc w:val="center"/>'))
        self.section_break()
        for t in ("DAFTAR ISI", "DAFTAR TABEL", "DAFTAR GAMBAR"):
            self.body.append(self.p(self.r(t, "<w:b/>"), None, '<w:jc w:val="center"/><w:pageBreakBefore/>'))
        self.section_break()
        chapters = ["PENDAHULUAN", "TINJAUAN PUSTAKA", "METODE PENELITIAN", "HASIL DAN PEMBAHASAN", "PENUTUP"]
        roman = ["I", "II", "III", "IV", "V"]
        per_chapter = total_paras // len(chapters)
        for ci, name in enumerate(chapters):
            self.head(1, f"BAB {roman[ci]} {name}")
            made, sub = 0, 0
            while made < per_chapter:
                sub += 1
                self.head(2, f"{ci + 1}.{sub} {self.text(3)[:-1]}")
                made += 1
                for ss in range(1, 4):
                    self.head(3, f"{ci + 1}.{sub}.{ss} {self.text(3)[:-1]}")
                    made += 1
                    for k in range(5):
                        self.para(self.rnd.randint(70, 130), with_note=(k == 2))
                        made += 1
                    if ss == 1:
                        self.table()
                    if ss == 2:
                        self.figure()
                if ci == 3 and sub == 2:
                    self.section_break()
                    self.head(3, "Tabel lebar (lanskap)")
                    self.table()
                    self.section_break(landscape=True)
                    self.body.append(self.p(self.r(self.text(30))))
                    self.section_break()
        self.head(1, "DAFTAR PUSTAKA")
        for _ in range(120):
            self.body.append(self.p(self.r(self.text(22))))
        final = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" '
                 'w:left="2268" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>')
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>' + "".join(self.body) + final + "</w:body></w:document>"


def styles_xml():
    def st(i, name, ppr="", rpr="", based="Normal", typ="paragraph", extra=""):
        b = f'<w:basedOn w:val="{based}"/>' if based else ""
        return (f'<w:style w:type="{typ}" w:styleId="{i}"><w:name w:val="{name}"/>{b}{extra}'
                f'<w:pPr>{ppr}</w:pPr><w:rPr>{rpr}</w:rPr></w:style>')
    f = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles {NS}>',
           f'<w:docDefaults><w:rPrDefault><w:rPr>{f}<w:sz w:val="24"/><w:lang w:val="id-ID"/></w:rPr></w:rPrDefault></w:docDefaults>',
           '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>'
           '<w:pPr><w:spacing w:after="0" w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr></w:style>']
    for n in (1, 2, 3):
        out.append(st(f"Heading{n}", f"heading {n}", f'<w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="{n - 1}"/>' +
                      ('<w:jc w:val="center"/>' if n == 1 else '<w:jc w:val="left"/>'), "<w:b/>"))
    out.append(st("Caption", "caption", '<w:jc w:val="center"/>', "<w:b/><w:sz w:val=\"22\"/>"))
    out.append(st("FootnoteText", "footnote text", '<w:spacing w:line="240" w:lineRule="auto"/>', '<w:sz w:val="20"/>'))
    out.append('<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>'
               + "".join(f'<w:{s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>' for s in ("top", "left", "bottom", "right", "insideH", "insideV"))
               + "</w:tblBorders></w:tblPr></w:style>")
    out.append("</w:styles>")
    return "".join(out)


def footnotes_xml(notes):
    body = ['<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>',
            '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>']
    for i, t in enumerate(notes, 1):
        body.append(f'<w:footnote w:id="{i}"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:footnoteRef/></w:r>'
                    f'<w:r><w:t xml:space="preserve"> {escape(t)}</w:t></w:r></w:p></w:footnote>')
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {NS}>' + "".join(body) + "</w:footnotes>"


def write(path: Path, paras: int, old: bool = False) -> None:
    b = Builder(old=old)
    doc = b.build(paras)
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
          '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    drels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rIdSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
             '<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
             '<Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/g.png"/></Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/_rels/document.xml.rels", drels)
        z.writestr("word/document.xml", doc)
        z.writestr("word/styles.xml", styles_xml())
        z.writestr("word/footnotes.xml", footnotes_xml(b.foot))
        z.writestr("word/media/g.png", png())


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("out")
    ap.add_argument("--paras", type=int, default=2600, help="body+heading paragraphs, about 350 pages at 2600")
    ap.add_argument("--old", action="store_true", help="typed numbers, no Heading styles (an old-style thesis)")
    a = ap.parse_args()
    write(Path(a.out), a.paras, a.old)
    print("wrote", a.out)
    sys.exit(0)
