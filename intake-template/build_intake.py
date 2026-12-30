#!/usr/bin/env python3
"""Bouwt een Word-intakedocument uit intake/INTAKE_<TAAL>.md en een Word-template (.dotx of .docx).

De inhoud staat in Markdown (per connector), de opmaak in de template (centraal of van een partner).

    python build_intake.py intake/INTAKE_NL.md --template Tools4ever-intake.dotx --versie 1.0.0

Markeringen in de template:
    {{VERSIE}}  {{DATUM}}  {{TITEL}}  {{SYSTEEM}}   overal: tekst, tekstvak, kop- en voettekst
    {{INHOUDSOPGAVE}}                               eigen alinea (mag ontbreken)
    {{INHOUD}}                                      eigen alinea (verplicht)

Afspraken in de Markdown:
    ✏️                  gele invulcel; tekst erachter is een vooringevulde waarde
    Bijv. ...           grijze voorbeeldcel
    kolomkop die begint met Voorbeeld, Advies of Toelichting: hele kolom grijs
    <!-- pagina-einde -->   nieuwe pagina
"""
import argparse
import copy
import io
import json
import os
import re
import sys
import zipfile
from datetime import date
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu
from docx.text.paragraph import Paragraph
from docx.text.run import Run
from markdown_it import MarkdownIt

GEEL, GRIJS, RAND = "FFFF99", "D9D9D9", "A9CBF3"
GRIJZE_KOLOM = re.compile(r"^(voorbeeld|advies|toelichting|example|advice|remark)", re.I)
VOORBEELDCEL = re.compile(r"^(bijv\.|e\.g\.)\s*", re.I)
POTLOOD = re.compile(r"^✏\ufe0f?\s*")
PAGINA_EINDE = re.compile(r"<!--\s*pagina-einde\s*-->")


def meld(tekst, soort="warning"):
    """Toont een melding, op GitHub als annotatie bij de run."""
    print(f"::{soort}::{tekst}" if os.getenv("GITHUB_ACTIONS") else f"{soort.upper()}: {tekst}", file=sys.stderr)


def lees_markdown(pad):
    tekst = Path(pad).read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    treffer = re.match(r"---\n(.*?)\n---\n", tekst, re.S)
    if not treffer:
        sys.exit(f"{pad}: het blok met kenmerken bovenaan (tussen ---) ontbreekt.")
    kenmerken = {}
    for regel in treffer[1].splitlines():
        if ":" in regel:
            sleutel, waarde = regel.split(":", 1)
            kenmerken[sleutel.strip()] = waarde.strip().strip("\"'")
    for verplicht in ("titel", "systeem", "type"):
        if not kenmerken.get(verplicht):
            sys.exit(f"{pad}: kenmerk '{verplicht}' ontbreekt.")
    return kenmerken, tekst[treffer.end():]


def open_template(pad):
    """python-docx opent geen .dotx; pas daarom in het geheugen alleen het bestandstype aan."""
    uit = io.BytesIO()
    with zipfile.ZipFile(pad) as bron, zipfile.ZipFile(uit, "w", zipfile.ZIP_DEFLATED) as doel:
        for item in bron.infolist():
            data = bron.read(item)
            if item.filename == "[Content_Types].xml":
                data = data.replace(b"wordprocessingml.template.main+xml", b"wordprocessingml.document.main+xml")
            doel.writestr(item.filename, data)
    uit.seek(0)
    return Document(uit)


def vervang_markeringen(doc, waarden):
    """Vervangt {{NAAM}} in alle onderdelen, ook in tekstvakken en als Word de tekst in stukken heeft geknipt."""
    onderdelen = [doc.element] + [
        rel.target_part.element for rel in doc.part.rels.values()
        if not rel.is_external and rel.reltype in (RT.HEADER, RT.FOOTER)
    ]
    for onderdeel in onderdelen:
        for alinea in onderdeel.iter(qn("w:p")):
            stukken = [t for r in alinea.iterchildren(qn("w:r")) for t in r.iterchildren(qn("w:t"))]
            geheel = "".join(t.text or "" for t in stukken)
            nieuw = geheel
            for naam, waarde in waarden.items():
                nieuw = nieuw.replace("{{" + naam + "}}", waarde)
            if nieuw != geheel:
                stukken[0].text = nieuw
                stukken[0].set(qn("xml:space"), "preserve")
                for t in stukken[1:]:
                    t.text = ""
        # Velden die Word aan de documenteigenschappen koppelt (titel en onderwerp)
        for sdt in onderdeel.iter(qn("w:sdt")):
            binding = sdt.find(qn("w:sdtPr") + "/" + qn("w:dataBinding"))
            xpath = binding.get(qn("w:xpath"), "") if binding is not None else ""
            waarde = waarden["TITEL"] if ":title[" in xpath else waarden["SYSTEEM"] if ":subject[" in xpath else None
            teksten = list(sdt.iter(qn("w:t")))
            if waarde and teksten:
                teksten[0].text = waarde
                for t in teksten[1:]:
                    t.text = ""


def zoek_alinea(doc, markering):
    for p in doc.paragraphs:
        if p.text.strip() == markering:
            return p
    return None


class Bouwer:
    def __init__(self, doc, anker, map_md):
        self.doc, self.anker, self.map_md = doc, anker, map_md
        self.koppen = []
        self.lijst = self._maak_opsomming()
        s = doc.sections[0]
        self.breedte = int((s.page_width - s.left_margin - s.right_margin) / 635)

    def stijl(self, *namen):
        for naam in namen:
            for st in self.doc.styles:
                if st.name.lower() == naam.lower():
                    return st
        return self.doc.styles["Normal"]

    def _maak_opsomming(self):
        """Eigen opsomming met vierkante bullets, zodat elke template hetzelfde resultaat geeft."""
        num = self.doc.part.numbering_part.element
        abs_id = max([int(a.get(qn("w:abstractNumId"))) for a in num.findall(qn("w:abstractNum"))] or [0]) + 1
        num_id = max([int(n.get(qn("w:numId"))) for n in num.findall(qn("w:num"))] or [0]) + 1
        abstract = OxmlElement("w:abstractNum")
        abstract.set(qn("w:abstractNumId"), str(abs_id))
        meer = OxmlElement("w:multiLevelType")
        meer.set(qn("w:val"), "hybridMultilevel")
        abstract.append(meer)
        for niveau in range(3):
            lvl = OxmlElement("w:lvl")
            lvl.set(qn("w:ilvl"), str(niveau))
            for tag, val in (("start", "1"), ("numFmt", "bullet"), ("lvlText", "▪"), ("lvlJc", "left")):
                e = OxmlElement(f"w:{tag}")
                e.set(qn("w:val"), val)
                lvl.append(e)
            ppr, ind = OxmlElement("w:pPr"), OxmlElement("w:ind")
            ind.set(qn("w:left"), str(425 * (niveau + 1)))
            ind.set(qn("w:hanging"), "283")
            ppr.append(ind)
            rpr, kleur = OxmlElement("w:rPr"), OxmlElement("w:color")
            kleur.set(qn("w:val"), "2A7DE1")
            kleur.set(qn("w:themeColor"), "accent1")
            rpr.append(kleur)
            lvl.extend([ppr, rpr])
            abstract.append(lvl)
        eerste = num.find(qn("w:num"))
        eerste.addprevious(abstract) if eerste is not None else num.append(abstract)
        nieuw, ref = OxmlElement("w:num"), OxmlElement("w:abstractNumId")
        nieuw.set(qn("w:numId"), str(num_id))
        ref.set(qn("w:val"), str(abs_id))
        nieuw.append(ref)
        laatste = num.findall(qn("w:num"))
        laatste[-1].addnext(nieuw) if laatste else num.append(nieuw)
        return num_id

    def alinea(self, stijl=None):
        p = self.anker.insert_paragraph_before()
        if stijl is not None:
            p.style = stijl
        return p

    def tekst(self, p, delen, vet=False):
        """Zet opgemaakte tekst (vet, cursief, code, link, afbeelding) in alinea p."""
        cursief, link = False, None
        for d in delen or []:
            if d.type == "strong_open":
                vet = True
            elif d.type == "strong_close":
                vet = False
            elif d.type == "em_open":
                cursief = True
            elif d.type == "em_close":
                cursief = False
            elif d.type == "link_open":
                link = OxmlElement("w:hyperlink")
                doel = d.attrGet("href")
                if doel.startswith("#"):
                    link = None
                else:
                    link.set(qn("r:id"), p.part.relate_to(doel, RT.HYPERLINK, is_external=True))
                    p._p.append(link)
            elif d.type == "link_close":
                link = None
            elif d.type == "image":
                bestand = (self.map_md / d.attrGet("src")).resolve()
                if not bestand.is_relative_to(self.map_md.resolve()) or not bestand.is_file():
                    sys.exit(f"Afbeelding niet gevonden in de intake-map: {d.attrGet('src')}")
                beeld = p.add_run().add_picture(str(bestand))
                maximaal = Emu(self.breedte * 635)
                if beeld.width > maximaal:
                    beeld.height = int(beeld.height * maximaal / beeld.width)
                    beeld.width = maximaal
            elif d.type == "softbreak":
                p.add_run(" ")
            elif d.type == "hardbreak" or (d.type == "html_inline" and re.match(r"<br\s*/?>", d.content)):
                p.add_run().add_break()
            elif d.type in ("text", "code_inline") and d.content:
                r = p.add_run(d.content)
                r.bold, r.italic = vet or None, cursief or None
                if d.type == "code_inline":
                    r.font.name = "Consolas"
                if link is not None:
                    r.style = self.stijl("Hyperlink") if self.stijl("Hyperlink").name == "Hyperlink" else None
                    link.append(r._r)

    def kop(self, niveau, delen):
        p = self.alinea(self.stijl(f"heading {niveau}"))
        self.tekst(p, delen)
        naam = f"_Toc9{len(self.koppen):07d}"
        begin, eind = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
        begin.set(qn("w:id"), str(90000 + len(self.koppen)))
        begin.set(qn("w:name"), naam)
        eind.set(qn("w:id"), str(90000 + len(self.koppen)))
        p._p.insert(1 if p._p.pPr is not None else 0, begin)
        p._p.append(eind)
        self.koppen.append((niveau, p.text, naam))

    def tabel(self, rijen):
        kolommen = max(len(r) for r in rijen)
        t = self.doc.add_table(rows=0, cols=kolommen)
        self.anker._p.addprevious(t._tbl)
        self._tabelopmaak(t)
        kop = [r.content.strip() for r in rijen[0]]
        # Kolombreedte naar rato van de inhoud, met een ondergrens
        gewicht = []
        for k in range(kolommen):
            teksten = [POTLOOD.sub("", r[k].content) for r in rijen]
            langste_woord = max(len(w) for t in teksten for w in (t.split() or [""]))
            gewicht.append(max(10, min(34, max(map(len, teksten))), min(36, langste_woord + 3)))
        breedtes = [int(self.breedte * g / sum(gewicht)) for g in gewicht]
        for grid, b in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), breedtes):
            grid.set(qn("w:w"), str(b))
        # Een tabel met lege kopregel (sleutel/waarde) krijgt geen kopregel in Word
        heeft_kop = any(kop)
        for i, rij in enumerate(rijen):
            if i == 0 and not heeft_kop:
                continue
            cellen = t.add_row()
            trpr = cellen._tr.get_or_add_trPr()
            trpr.append(OxmlElement("w:cantSplit"))
            if i == 0:
                trpr.append(OxmlElement("w:tblHeader"))
            for k, inline in enumerate(rij):
                cel = cellen.cells[k]
                cel.width = Emu(breedtes[k] * 635)
                delen, vulling = copy.deepcopy(inline.children or []), None
                eerste = next((d for d in delen if d.type == "text" and d.content), None)
                if i > 0 and eerste is not None and POTLOOD.match(eerste.content):
                    eerste.content, vulling = POTLOOD.sub("", eerste.content), GEEL
                elif i > 0 and eerste is not None and VOORBEELDCEL.match(eerste.content):
                    vulling = GRIJS
                elif i > 0 and GRIJZE_KOLOM.match(kop[k]):
                    vulling = GRIJS
                cel.paragraphs[0].paragraph_format.space_after = 0
                self.tekst(cel.paragraphs[0], delen, vet=(i == 0))
                if vulling:
                    shd = OxmlElement("w:shd")
                    for a, v in (("val", "clear"), ("color", "auto"), ("fill", vulling)):
                        shd.set(qn(f"w:{a}"), v)
                    cel._tc.get_or_add_tcPr().append(shd)
        self.alinea()

    def _tabelopmaak(self, t):
        pr = t._tbl.tblPr
        for oud in list(pr):
            if oud.tag != qn("w:tblStyle"):
                pr.remove(oud)
        randen = OxmlElement("w:tblBorders")
        for zijde in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{zijde}")
            for a, v in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", RAND)):
                e.set(qn(f"w:{a}"), v)
            randen.append(e)
        breed = OxmlElement("w:tblW")
        breed.set(qn("w:w"), str(self.breedte))
        breed.set(qn("w:type"), "dxa")
        vast = OxmlElement("w:tblLayout")
        vast.set(qn("w:type"), "fixed")
        pr.extend([breed, randen, vast])

    def bouw(self, markdown):
        tokens = MarkdownIt("commonmark").enable("table").parse(markdown)
        i, diepte, genummerd = 0, 0, []
        while i < len(tokens):
            t = tokens[i]
            if t.type == "heading_open":
                self.kop(int(t.tag[1]), tokens[i + 1].children)
                i += 2
            elif t.type == "table_open":
                rijen = []
                while tokens[i].type != "table_close":
                    if tokens[i].type == "tr_open":
                        rijen.append([])
                    elif tokens[i].type == "inline":
                        rijen[-1].append(tokens[i])
                    i += 1
                self.tabel(rijen)
            elif t.type in ("bullet_list_open", "ordered_list_open"):
                diepte += 1
                genummerd.append(0 if t.type == "ordered_list_open" else None)
            elif t.type in ("bullet_list_close", "ordered_list_close"):
                diepte -= 1
                genummerd.pop()
                if not diepte:
                    self.alinea()
            elif t.type == "paragraph_open":
                p = self.alinea()
                if diepte and genummerd[-1] is None:
                    numpr = p._p.get_or_add_pPr().get_or_add_numPr()
                    numpr.get_or_add_ilvl().val = min(diepte - 1, 2)
                    numpr.get_or_add_numId().val = self.lijst
                elif diepte:
                    genummerd[-1] += 1
                    p.add_run(f"{genummerd[-1]}. ")
                self.tekst(p, tokens[i + 1].children)
                i += 2
            elif t.type == "html_block":
                if PAGINA_EINDE.search(t.content):
                    self.alinea().add_run().add_break(WD_BREAK.PAGE)
                elif not t.content.strip().startswith("<!--"):
                    sys.exit(f"HTML wordt niet ondersteund: {t.content.strip()[:60]}")
            elif t.type in ("fence", "code_block"):
                r = self.alinea().add_run(t.content.rstrip())
                r.font.name = "Consolas"
            i += 1

    def inhoudsopgave(self, plek):
        """Klikbare inhoudsopgave zonder paginanummers: die klopt altijd, ook zonder dat Word velden bijwerkt."""
        regels = [k for k in self.koppen if k[0] <= 3]

        def veld(p, soort):
            r = p.add_run()._r
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), soort)
            r.append(e)

        p = plek
        for n, (niveau, tekst, naam) in enumerate(regels):
            p = plek.insert_paragraph_before()
            p.style = self.stijl(f"toc {niveau}")
            if n == 0:
                veld(p, "begin")
                instr = OxmlElement("w:instrText")
                instr.set(qn("xml:space"), "preserve")
                instr.text = ' TOC \\o "1-3" \\n \\h \\z \\u '
                p.add_run()._r.append(instr)
                veld(p, "separate")
            link = OxmlElement("w:hyperlink")
            link.set(qn("w:anchor"), naam)
            link.set(qn("w:history"), "1")
            p._p.append(link)
            link.append(p.add_run(tekst)._r)
        if regels:
            veld(p, "end")
        plek._p.getparent().remove(plek._p)


def controleer(tekst, kenmerken, repo):
    """Vergelijkt de intake met configuration.json en fieldMapping.json. Geeft alleen waarschuwingen."""
    # Alleen de eerste tabelkolom telt: een naam die toevallig in de lopende tekst staat is geen invulregel
    bekend = {m.strip().strip("*`").lower() for m in re.findall(r"^\|([^|]*)\|", tekst, re.M)}
    bewust_weg = {n.strip().lower() for n in kenmerken.get("niet_in_intake", "").split(",") if n.strip()}
    aantal = 0

    def staat_erin(*namen):
        return any(n.lower() in bekend for n in namen if n)

    config, mapping = repo / "configuration.json", repo / "fieldMapping.json"
    if config.is_file():
        for veld in json.loads(config.read_text(encoding="utf-8-sig")):
            label = veld.get("templateOptions", {}).get("label", "")
            if veld["key"].lower() not in bewust_weg and not staat_erin(label, veld["key"]):
                meld(f"Instelling '{label or veld['key']}' staat in configuration.json maar niet in de intake.")
                aantal += 1
    if mapping.is_file():
        for veld in json.loads(mapping.read_text(encoding="utf-8-sig")).get("MappingFields", []):
            if veld["Name"].lower() not in bewust_weg and not staat_erin(veld["Name"]):
                meld(f"Veld '{veld['Name']}' staat in fieldMapping.json maar niet in de intake.")
                aantal += 1
    return aantal


def main():
    a = argparse.ArgumentParser(description="Bouw een Word-intakedocument uit Markdown en een Word-template.")
    a.add_argument("markdown", type=Path)
    a.add_argument("--template", type=Path, required=True)
    a.add_argument("--versie", default="concept")
    a.add_argument("--repo", type=Path, default=Path("."), help="map met configuration.json en fieldMapping.json")
    a.add_argument("--uit", type=Path, default=Path("."), help="map voor het Word-bestand")
    a.add_argument("--achtervoegsel", default="", help="extra tekst achter de bestandsnaam, bijvoorbeeld de partnernaam")
    a.add_argument("--streng", action="store_true", help="stop als de intake niet aansluit op de connector")
    o = a.parse_args()

    kenmerken, inhoud = lees_markdown(o.markdown)
    aantal = controleer(inhoud, kenmerken, o.repo)
    if aantal and o.streng:
        sys.exit(f"{aantal} verschillen tussen intake en connector.")

    doc = open_template(o.template)
    systeem = f"HelloID – {kenmerken['systeem']}"
    versie = o.versie.removeprefix("v")
    vervang_markeringen(doc, {
        "VERSIE": versie, "DATUM": date.today().strftime("%d-%m-%Y"),
        "TITEL": kenmerken["titel"], "SYSTEEM": systeem,
    })
    eigenschappen = doc.core_properties
    eigenschappen.title, eigenschappen.subject = kenmerken["titel"], systeem
    eigenschappen.author = eigenschappen.last_modified_by = ""
    eigenschappen.comments = f"Connectorversie {versie}"

    anker = zoek_alinea(doc, "{{INHOUD}}")
    if anker is None:
        sys.exit(f"{o.template}: de alinea {{{{INHOUD}}}} ontbreekt.")
    bouwer = Bouwer(doc, anker, o.markdown.parent)
    bouwer.bouw(inhoud)
    anker._p.getparent().remove(anker._p)
    toc = zoek_alinea(doc, "{{INHOUDSOPGAVE}}")
    if toc is not None:
        bouwer.inhoudsopgave(toc)

    taal = re.search(r"INTAKE_([A-Z]{2})$", o.markdown.stem)
    naam = f"HelloID connector Prov {kenmerken['type']} intake {kenmerken['systeem']}"
    naam += f" {taal[1]}" if taal else ""
    naam += f" {o.achtervoegsel}" if o.achtervoegsel else ""
    naam = re.sub(r"[^\w.-]+", "-", naam).strip("-") + ".docx"
    o.uit.mkdir(parents=True, exist_ok=True)
    doc.save(o.uit / naam)
    print(o.uit / naam)


if __name__ == "__main__":
    main()
