"""
construeix_referencies.py
Genera els documents de referència de Quarto a partir de les plantilles del client.

  python eines/construeix_referencies.py

Entrada : plantilles/originals/Plantilla Informe executiu.docx
          plantilles/originals/Plantilla Presentacio.pptx
Sortida : _extensions/infancia/referencies/informe-referencia.docx
          _extensions/infancia/referencies/presentacio-referencia.pptx

No es canvia cap estil ni cap disseny del client. Només:
  Word       - s'afegeixen els estils que Pandoc necessita (taula «Table», «Body Text»…)
               amb l'aspecte de la plantilla (capçalera vermella, files #F4F4F4)
             - la capçalera i el peu mostren el títol, la versió i la data de l'informe
  PowerPoint - s'eliminen les diapositives d'exemple
             - els dissenys es reanomenen amb els noms que Pandoc reconeix
             - s'hi afegeixen els dissenys «Two Content», «Comparison» i «Content with Caption»,
               copiats de CONTINGUT
"""
import re
import shutil
import sys
import zipfile
from pathlib import Path

ARREL = Path(__file__).resolve().parent.parent
ORIG = ARREL / "plantilles" / "originals"
SORT = ARREL / "_extensions" / "infancia" / "referencies"


def llegeix_zip(ruta):
    with zipfile.ZipFile(ruta) as z:
        return {n: z.read(n) for n in z.namelist()}


def escriu_zip(ruta, fitxers):
    with zipfile.ZipFile(ruta, "w", zipfile.ZIP_DEFLATED) as z:
        # [Content_Types].xml ha d'anar primer
        for n in sorted(fitxers, key=lambda n: n != "[Content_Types].xml"):
            z.writestr(n, fitxers[n])


def camp(instr, rpr):
    """Camp de Word (DOCPROPERTY, etc.) marcat per actualitzar-se en obrir."""
    return (
        f'<w:r>{rpr}<w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
        f'<w:r>{rpr}<w:instrText xml:space="preserve"> {instr} </w:instrText></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r>{rpr}<w:t></w:t></w:r>'
        f'<w:r>{rpr}<w:fldChar w:fldCharType="end"/></w:r>'
    )


# ---------------------------------------------------------------- Word
ESTILS_PANDOC = """
<w:style w:type="paragraph" w:customStyle="1" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="FirstParagraph"><w:name w:val="First Paragraph"/><w:basedOn w:val="BodyText"/><w:next w:val="BodyText"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Compact"><w:name w:val="Compact"/><w:basedOn w:val="BodyText"/><w:qFormat/><w:pPr><w:spacing w:before="0" w:after="60"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="ImageCaption"><w:name w:val="Image Caption"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="60" w:after="200"/></w:pPr><w:rPr><w:i/><w:color w:val="595959"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="TableCaption"><w:name w:val="Table Caption"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/></w:pPr><w:rPr><w:b/><w:color w:val="000000"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="CaptionedFigure"><w:name w:val="Captioned Figure"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:after="0"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="Figure"><w:name w:val="Figure"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0"/></w:pPr></w:style>
<w:style w:type="paragraph" w:customStyle="1" w:styleId="FontNota"><w:name w:val="Font de dades"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="40" w:after="200"/></w:pPr><w:rPr><w:color w:val="595959"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr></w:style>
<w:style w:type="character" w:customStyle="1" w:styleId="VerbatimChar"><w:name w:val="Verbatim Char"/><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/><w:sz w:val="20"/></w:rPr></w:style>
<w:style w:type="table" w:styleId="Table"><w:name w:val="Table"/><w:basedOn w:val="TableNormal"/><w:qFormat/>
  <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
  <w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>
  <w:tblPr><w:tblStyleRowBandSize w:val="1"/>
    <w:tblBorders><w:top w:val="single" w:sz="4" w:color="BDBDBD"/><w:left w:val="single" w:sz="4" w:color="BDBDBD"/><w:bottom w:val="single" w:sz="4" w:color="BDBDBD"/><w:right w:val="single" w:sz="4" w:color="BDBDBD"/><w:insideH w:val="single" w:sz="4" w:color="BDBDBD"/><w:insideV w:val="single" w:sz="4" w:color="BDBDBD"/></w:tblBorders>
    <w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>
  </w:tblPr>
  <w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:bCs/><w:color w:val="FFFFFF"/></w:rPr><w:tblPr/><w:trPr><w:tblHeader/></w:trPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="C00000"/></w:tcPr></w:tblStylePr>
  <w:tblStylePr w:type="band2Horz"><w:tblPr/><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="F4F4F4"/></w:tcPr></w:tblStylePr>
</w:style>
"""
TABLE_NORMAL = """<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>"""


def construeix_docx():
    f = llegeix_zip(ORIG / "Plantilla Informe executiu.docx")

    # Estils: s'afegeixen els que falten, sense tocar els del client
    st = f["word/styles.xml"].decode()
    if 'w:styleId="TableNormal"' not in st:
        st = st.replace("</w:styles>", TABLE_NORMAL + "</w:styles>")
    st = st.replace("</w:styles>", ESTILS_PANDOC + "</w:styles>")
    f["word/styles.xml"] = st.encode()

    # Capçalera: [Títol de l'informe] -> camp amb el títol
    rpr = '<w:rPr><w:color w:val="595959"/><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>'
    h = f["word/header1.xml"].decode()
    vell = re.search(r"<w:r><w:rPr>(?:(?!<w:r>).)*?\[Títol de l&apos;informe\] · DGPPIA</w:t></w:r>", h, re.S)
    if not vell:
        sys.exit("No trobo el text de la capçalera a la plantilla Word.")
    nou = (f'<w:r>{rpr}<w:tab/></w:r>' + camp("DOCPROPERTY titol", rpr)
           + f'<w:r>{rpr}<w:t xml:space="preserve"> · DGPPIA</w:t></w:r>')
    f["word/header1.xml"] = h.replace(vell.group(0), nou).encode()

    # Peu: Informe executiu · [Versió] · [Data] -> camps
    p = f["word/footer1.xml"].decode()
    vell = re.search(r"<w:r><w:rPr>(?:(?!<w:r>).)*?Informe executiu · \[Versió\] · \[Data\]</w:t></w:r>", p, re.S)
    if not vell:
        sys.exit("No trobo el text del peu a la plantilla Word.")
    nou = (f'<w:r>{rpr}<w:t xml:space="preserve">Informe executiu · </w:t></w:r>'
           + camp("DOCPROPERTY versio", rpr)
           + f'<w:r>{rpr}<w:t xml:space="preserve"> · </w:t></w:r>'
           + camp("DOCPROPERTY data", rpr))
    f["word/footer1.xml"] = p.replace(vell.group(0), nou).encode()

    # Cos: Pandoc no el fa servir; es deixa només la secció (marges, capçaleres i peus)
    d = f["word/document.xml"].decode()
    sect = re.search(r"<w:sectPr.*?</w:sectPr>", d, re.S).group(0)
    ini = d[: d.find("<w:body>") + len("<w:body>")]
    f["word/document.xml"] = (ini + "<w:p/>" + sect + "</w:body></w:document>").encode()

    # Actualitzar camps en obrir (índex, títol, versió i data)
    s = f["word/settings.xml"].decode()
    if "w:updateFields" not in s:
        s = re.sub(r"(<w:settings[^>]*>)", r'\1<w:updateFields w:val="true"/>', s, count=1)
    f["word/settings.xml"] = s.encode()

    escriu_zip(SORT / "informe-referencia.docx", f)


# ---------------------------------------------------------------- PowerPoint
NOMS_PANDOC = {
    "PORTADA": "Title Slide",
    "SEPARADOR": "Section Header",
    "CONTINGUT": "Title and Content",
    "DEFAULT": "Blank",
}
PEU_VELL = "[Títol del projecte] · DGPPIA"
PEU_NOU = "DGPPIA · Departament de Drets Socials i Inclusió"

VINYETES = (
    '<a:lvl1pPr marL="342900" indent="-342900"><a:spcAft><a:spcPts val="1000"/></a:spcAft>'
    '<a:buClr><a:srgbClr val="C00000"/></a:buClr><a:buSzPct val="100000"/><a:buFont typeface="Arial"/><a:buChar char="&#x25A0;"/>'
    '<a:defRPr lang="ca-ES" sz="1600" dirty="0"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr>'
    '<a:lvl2pPr marL="685800" indent="-285750"><a:spcAft><a:spcPts val="600"/></a:spcAft>'
    '<a:buClr><a:srgbClr val="595959"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="&#x2013;"/>'
    '<a:defRPr lang="ca-ES" sz="1400" dirty="0"><a:solidFill><a:srgbClr val="595959"/></a:solidFill></a:defRPr></a:lvl2pPr>'
)


def ph_cos(id_, idx, nom, x, y, cx, cy, vinyetes=True, mida=1600, negreta=False, text=False):
    """text=True: marcador de text (capçaleres i peus de lectura); si no, de contingut."""
    tipus = ' type="body"' if text else ""
    lst = VINYETES if vinyetes else (
        f'<a:lvl1pPr marL="0" indent="0"><a:buNone/><a:defRPr lang="ca-ES" sz="{mida}" b="{1 if negreta else 0}" dirty="0">'
        f'<a:solidFill><a:schemeClr val="{"accent1" if negreta else "tx1"}"/></a:solidFill></a:defRPr></a:lvl1pPr>')
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{id_}" name="{nom}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        f'<p:nvPr><p:ph{tipus} idx="{idx}"/></p:nvPr></p:nvSpPr>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        f'<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0"><a:normAutofit/></a:bodyPr><a:lstStyle>{lst}</a:lstStyle>'
        f'<a:p><a:endParaRPr lang="ca-ES"/></a:p></p:txBody></p:sp>'
    )


# Estil de taula de la plantilla: capçalera vermella, files alternes #F4F4F4, línies #BDBDBD.
# Pandoc fa servir sempre l'identificador {5C22544A-…}; aquí se'n redefineix l'aspecte.
VORA = '<a:ln w="6350"><a:solidFill><a:srgbClr val="BDBDBD"/></a:solidFill></a:ln>'
ESTIL_TAULA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}">'
    '<a:tblStyle styleId="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" styleName="Infància DGPPIA">'
    '<a:wholeTbl><a:tcTxStyle><a:font><a:latin typeface="Arial"/></a:font><a:srgbClr val="000000"/></a:tcTxStyle>'
    '<a:tcStyle><a:tcBdr>'
    + "".join(f"<a:{v}>{VORA}</a:{v}>" for v in ("left", "right", "top", "bottom", "insideH", "insideV")) +
    '</a:tcBdr><a:fill><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl>'
    '<a:band2H><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="F4F4F4"/></a:solidFill></a:fill></a:tcStyle></a:band2H>'
    '<a:firstRow><a:tcTxStyle b="on"><a:font><a:latin typeface="Arial"/></a:font><a:srgbClr val="FFFFFF"/></a:tcTxStyle>'
    '<a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:fill></a:tcStyle></a:firstRow>'
    '</a:tblStyle></a:tblStyleLst>'
)


def construeix_pptx():
    f = llegeix_zip(ORIG / "Plantilla Presentacio.pptx")

    # 1. Fora les diapositives d'exemple
    for n in [n for n in f if re.match(r"ppt/slides/(_rels/)?slide\d+\.xml(\.rels)?$", n)]:
        del f[n]
    pres = f["ppt/presentation.xml"].decode()
    pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", "<p:sldIdLst/>", pres, flags=re.S)
    f["ppt/presentation.xml"] = pres.encode()
    rels = f["ppt/_rels/presentation.xml.rels"].decode()
    rels = re.sub(r'<Relationship [^>]*Target="slides/slide\d+\.xml"/>', "", rels)
    f["ppt/_rels/presentation.xml.rels"] = rels.encode()
    ct = f["[Content_Types].xml"].decode()
    ct = re.sub(r'<Override PartName="/ppt/slides/slide\d+\.xml"[^>]*/>', "", ct)

    # 2. Dissenys amb noms de Pandoc i marcadors amb idx estàndard
    disseny = {}
    for n in [n for n in f if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)]:
        x = f[n].decode()
        nom = re.search(r'<p:cSld name="([^"]*)"', x).group(1)
        disseny[nom] = n
        x = x.replace(PEU_VELL, PEU_NOU)
        if nom in NOMS_PANDOC:
            x = x.replace(f'<p:cSld name="{nom}"', f'<p:cSld name="{NOMS_PANDOC[nom]}"')
        if nom == "PORTADA":
            x = re.sub(r'<p:ph\s+idx="101"\s+type="title"', '<p:ph type="ctrTitle"', x)
            x = re.sub(r'<p:ph\s+idx="102"\s+type="body"', '<p:ph type="subTitle" idx="1"', x)
            x = re.sub(r'<p:ph\s+idx="103"\s+type="body"', '<p:ph type="dt" idx="10"', x)
        if nom == "SEPARADOR":
            x = re.sub(r'<p:ph\s+idx="102"\s+type="title"', '<p:ph type="title"', x)
            x = re.sub(r'<p:ph\s+idx="101"\s+type="body"', '<p:ph type="body" idx="1"', x)
        if nom == "CONTINGUT":
            x = re.sub(r'<p:ph\s+idx="102"\s+type="title"', '<p:ph type="title"', x)
            # el cos passa a marcador de contingut (idx 1) amb vinyetes de la plantilla
            x = re.sub(r'<p:ph\s+idx="103"\s+type="body"', '<p:ph idx="1"', x)
            x = re.sub(r'(<p:ph idx="1".*?<a:lstStyle>).*?(</a:lstStyle>)', r"\1" + VINYETES + r"\2", x, count=1, flags=re.S)
        if nom in ("NOMES_TITOL", "TANCAMENT"):
            x = re.sub(r'<p:ph\s+idx="10[12]"\s+type="title"', '<p:ph type="title"', x)
        f[n] = x.encode()

    # 3. Dissenys nous copiats de CONTINGUT
    base_n = disseny["CONTINGUT"]
    base = f[base_n].decode()
    base_rels = f[base_n.replace("slideLayouts/", "slideLayouts/_rels/") + ".rels"]
    # es treu el cos original i se'n posen de nous
    sense_cos = re.sub(r'<p:sp>(?:(?!<p:sp>).)*?<p:ph idx="1".*?</p:sp>', "", base, count=1, flags=re.S)
    y0, alt, x0, ample, sep = 1188720, 3291840, 457200, 8229600, 228600
    mig = (ample - sep) // 2
    nous = {
        "Two Content": ph_cos(20, 1, "Contingut 1", x0, y0, mig, alt)
                       + ph_cos(21, 2, "Contingut 2", x0 + mig + sep, y0, mig, alt),
        "Comparison": ph_cos(20, 1, "Capçalera 1", x0, y0, mig, 365760, vinyetes=False, mida=1600, negreta=True, text=True)
                      + ph_cos(21, 2, "Contingut 1", x0, y0 + 457200, mig, alt - 457200)
                      + ph_cos(22, 3, "Capçalera 2", x0 + mig + sep, y0, mig, 365760, vinyetes=False, mida=1600, negreta=True, text=True)
                      + ph_cos(23, 4, "Contingut 2", x0 + mig + sep, y0 + 457200, mig, alt - 457200),
        "Content with Caption": ph_cos(20, 1, "Contingut", x0, y0, int(ample * 0.62), alt)
                                + ph_cos(21, 2, "Lectura", x0 + int(ample * 0.62) + sep, y0, int(ample * 0.38) - sep, alt, vinyetes=False, mida=1400, text=True),
    }
    master = f["ppt/slideMasters/slideMaster1.xml"].decode()
    mrels = f["ppt/slideMasters/_rels/slideMaster1.xml.rels"].decode()
    num = max(int(m) for m in re.findall(r"slideLayout(\d+)\.xml", " ".join(f))) + 1
    ids = [int(i) for i in re.findall(r'<p:sldLayoutId id="(\d+)"', master)]
    rid = max(int(i) for i in re.findall(r'Id="rId(\d+)"', mrels)) + 1
    for nom, formes in nous.items():
        x = sense_cos.replace('<p:cSld name="Title and Content"', f'<p:cSld name="{nom}"')
        x = x.replace("</p:spTree>", formes + "</p:spTree>")
        f[f"ppt/slideLayouts/slideLayout{num}.xml"] = x.encode()
        f[f"ppt/slideLayouts/_rels/slideLayout{num}.xml.rels"] = base_rels
        ct = ct.replace("</Types>", f'<Override PartName="/ppt/slideLayouts/slideLayout{num}.xml" '
                        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/></Types>')
        mrels = mrels.replace("</Relationships>", f'<Relationship Id="rId{rid}" '
                              'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
                              f'Target="../slideLayouts/slideLayout{num}.xml"/></Relationships>')
        ids.append(max(ids) + 1)
        master = master.replace("</p:sldLayoutIdLst>", f'<p:sldLayoutId id="{ids[-1]}" r:id="rId{rid}"/></p:sldLayoutIdLst>')
        num += 1
        rid += 1
    f["ppt/slideMasters/slideMaster1.xml"] = master.encode()
    f["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = mrels.encode()
    f["[Content_Types].xml"] = ct.encode()

    f["ppt/tableStyles.xml"] = ESTIL_TAULA.encode()
    escriu_zip(SORT / "presentacio-referencia.pptx", f)


if __name__ == "__main__":
    SORT.mkdir(parents=True, exist_ok=True)
    construeix_docx()
    construeix_pptx()
    print("Fet:", *sorted(p.name for p in SORT.iterdir()))
