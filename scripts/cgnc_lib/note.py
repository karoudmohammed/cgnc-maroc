"""Note de synthèse de la revue, au format Word (.docx), écrite sans bibliothèque externe."""
from __future__ import annotations

import zipfile
from datetime import datetime
from xml.sax.saxutils import escape

from .classeur import CYCLES, fr_montant, pluriel

_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>"""
_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>"""
_DOC_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""
_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="21"/><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="36"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:rPr><w:color w:val="595959"/><w:sz w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="280" w:after="100"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="28"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="180" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="23"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Puce"><w:name w:val="Puce"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60"/><w:ind w:left="360" w:hanging="220"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Detail"><w:name w:val="Detail"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="20"/><w:ind w:left="580"/></w:pPr><w:rPr><w:sz w:val="19"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Petit"><w:name w:val="Petit"/><w:basedOn w:val="Normal"/><w:rPr><w:i/><w:color w:val="595959"/><w:sz w:val="18"/></w:rPr></w:style>
</w:styles>"""


class Docx:
    def __init__(self):
        self.corps: list[str] = []

    @staticmethod
    def _run(texte: str, gras=False, couleur=None) -> str:
        rpr = ("<w:b/>" if gras else "") + (f'<w:color w:val="{couleur}"/>' if couleur else "")
        return f'<w:r>{"<w:rPr>" + rpr + "</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{escape(str(texte))}</w:t></w:r>'

    def p(self, texte="", style=None, gras=False, morceaux=None):
        ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
        runs = "".join(self._run(t, g) for t, g in morceaux) if morceaux else self._run(texte, gras)
        self.corps.append(f"<w:p>{ppr}{runs}</w:p>")

    def titre(self, t):
        self.p(t, "Title")

    def h1(self, t):
        self.p(t, "Heading1")

    def h2(self, t):
        self.p(t, "Heading2")

    def puce(self, texte, debut=""):
        self.p(style="Puce", morceaux=[("•  ", False)] + ([(debut, True)] if debut else []) + [(texte, False)])

    def tableau(self, entetes: list[str], lignes: list[list], largeurs: list[int], nombres: set[int] = frozenset()):
        bord = "".join(f'<w:{c} w:val="single" w:sz="4" w:color="BFBFBF"/>' for c in ("top", "left", "bottom", "right", "insideH", "insideV"))
        xml = [f'<w:tbl><w:tblPr><w:tblW w:w="{sum(largeurs)}" w:type="dxa"/><w:tblBorders>{bord}</w:tblBorders>'
               '<w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>'
               + "".join(f'<w:gridCol w:w="{w}"/>' for w in largeurs) + "</w:tblGrid>"]

        def cellule(v, w, entete=False, droite=False):
            fond = '<w:shd w:val="clear" w:color="auto" w:fill="1F3864"/>' if entete else ""
            jc = '<w:jc w:val="right"/>' if droite else ""
            return (f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>{fond}</w:tcPr><w:p><w:pPr><w:spacing w:after="0"/>{jc}</w:pPr>'
                    + self._run(v, entete, "FFFFFF" if entete else None) + "</w:p></w:tc>")
        xml.append('<w:tr><w:trPr><w:tblHeader/></w:trPr>' + "".join(cellule(h, w, True) for h, w in zip(entetes, largeurs)) + "</w:tr>")
        for l in lignes:
            xml.append("<w:tr>" + "".join(cellule(_texte(v), w, False, i in nombres) for i, (v, w) in enumerate(zip(l, largeurs))) + "</w:tr>")
        xml.append("</w:tbl>")
        self.corps.append("".join(xml))
        self.p("")

    def enregistrer(self, chemin: str, titre: str):
        doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
               + "".join(self.corps)
               + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"'
                 ' w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>')
        core = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties '
                'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                f'<dc:title>{escape(titre)}</dc:title><dcterms:created xsi:type="dcterms:W3CDTF">'
                f'{datetime.now():%Y-%m-%dT%H:%M:%SZ}</dcterms:created></cp:coreProperties>')
        with zipfile.ZipFile(chemin, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", _TYPES)
            z.writestr("_rels/.rels", _RELS)
            z.writestr("word/_rels/document.xml.rels", _DOC_RELS)
            z.writestr("word/styles.xml", _STYLES)
            z.writestr("word/document.xml", doc)
            z.writestr("docProps/core.xml", core)


def _texte(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:,.2f}".replace(",", " ").replace(".", ",")
    if isinstance(v, int):
        return f"{v:,}".replace(",", " ")
    return str(v)


def _dh(v) -> str:
    return _texte(round(v, 2) if v is not None else None) + " DH" if v is not None else ""


def ecrire_note(chemin: str, societe: str, exercice: str, periode: str, fichiers: list[dict], pts: list[dict],
                chiffres_cles: list[tuple], propositions: list[dict], total_prop: float, demandes: list[dict],
                notes_secteur: list[str], limites: list[str], suivi_points: dict | None = None) -> None:
    from .classeur import cle_point
    suivi_points = suivi_points or {}
    d = Docx()
    d.titre("Note de synthèse — revue des comptes")
    d.p(f"{societe}".strip() + (f" — exercice {exercice}" if exercice else "") + (f" ({periode})" if periode else ""), "Subtitle")
    d.p(f"Situation au {datetime.now():%d/%m/%Y}", "Petit")

    ouverts = [p for p in pts if suivi_points.get(cle_point(p["ref"], p["point"]), {}).get("Statut") not in ("Réglé", "Sans suite")]
    nb = {g: sum(1 for p in ouverts if p["gravite"] == g) for g in ("anomalie", "attention", "information")}
    d.h1("1. En bref")
    phrase = f"Nous avons relevé {pluriel(nb['anomalie'], 'anomalie')} et {pluriel(nb['attention'], 'point', 'points')} à vérifier"
    phrase += " encore ouverts" if nb["anomalie"] + nb["attention"] > 1 else " encore ouvert"
    if propositions:
        phrase += f", et proposons {pluriel(len(propositions), 'écriture ou retraitement', 'écritures ou retraitements')}"
        if total_prop:
            phrase += f" dont l'effet chiffré sur le résultat est de {fr_montant(total_prop)} DH"
    phrase += "." + (f" {pluriel(len(demandes), 'document reste', 'documents restent')} à obtenir du client." if demandes else "")
    d.p(phrase)
    cycles = [c for c in CYCLES if any(p["cycle"] == c and p["gravite"] == "anomalie" for p in ouverts)]
    if cycles:
        noms = [c if c == "TVA" else c[0].lower() + c[1:] for c in cycles]
        d.p("Les anomalies touchent " + (", ".join(noms[:-1]) + " et " + noms[-1] if len(noms) > 1 else noms[0]) + ".")

    if chiffres_cles:
        d.h1("2. Chiffres clés")
        d.tableau(["", "Exercice", "Exercice précédent", "Variation"],
                  [[l, a, b, f"{(a - b) / abs(b) * 100:+.1f} %".replace(".", ",") if a is not None and b not in (None, 0) else ""] for l, a, b in chiffres_cles],
                  [3400, 2000, 2000, 1400], {1, 2, 3})

    d.h1("3. Points significatifs")
    d.p("Anomalies d'abord, puis points à vérifier, par cycle. Le détail, la réponse du client et le statut de chaque point "
        "sont dans le classeur de revue, feuille « Points à traiter ».", "Petit")
    vus = False
    for cyc in CYCLES:
        ps = [p for p in ouverts if p["cycle"] == cyc and p["gravite"] != "information"]
        if not ps:
            continue
        vus = True
        d.h2(cyc)
        for p in ps[:8]:
            d.puce(p["point"].rstrip(".") + ".", "Anomalie — " if p["gravite"] == "anomalie" else "À vérifier — ")
            for lib, v in (("Montant", f"{fr_montant(p['montant'])} DH" if p["montant"] else ""), ("Comptable", p["comptable"]),
                           ("Fiscal", p["fiscal"]), ("Juridique", p["juridique"]), ("À faire", p["travail"])):
                if v:
                    d.p(style="Detail", morceaux=[(f"{lib} : ", True), (v.rstrip(".") + ".", False)])
        if len(ps) > 8:
            d.p(f"… et {pluriel(len(ps) - 8, 'autre point', 'autres points')} dans le classeur.", "Petit")
    if not vus:
        d.p("Aucun point ouvert.")

    d.h1("4. Écritures et retraitements proposés")
    if propositions:
        d.tableau(["Proposition", "Effet sur le résultat", "Effet fiscal"],
                  [[p["libelle"], _dh(p["effet_resultat"]) if p["effet_resultat"] else ("aucun" if p["effet_resultat"] == 0 else "à calculer"), p["effet_fiscal"]]
                   for p in propositions], [4200, 1700, 3700], {1})
    else:
        d.p("Aucune écriture proposée à ce stade.")

    d.h1("5. Documents demandés au client")
    if demandes:
        par = {c: sum(1 for x in demandes if x["cycle"] == c) for c in CYCLES}
        d.p("; ".join(f"{c} : {n}" for c, n in par.items() if n) + ". La liste détaillée, à transmettre au client, est dans le fichier « Demande de pièces ».")
    else:
        d.p("Aucun document à demander.")

    if notes_secteur:
        d.h1("6. Points propres au secteur")
        for n in notes_secteur:
            d.puce(n)
    d.h1(("7" if notes_secteur else "6") + ". Étendue et limites des travaux")
    if fichiers:
        roles = [x for x in fichiers if x["role"] != "Revue précédente"]
        d.p("Documents examinés : " + "; ".join(f"{x['role'][0].lower() + x['role'][1:]} ({x['nom']})" for x in roles) + ".")
    for n in limites:
        d.puce(n)
    d.puce("Les contrôles statistiques (répartition des montants, montants extrêmes, mois atypiques) signalent où regarder ; "
           "ils ne prouvent pas une erreur.")
    d.puce("Ces travaux ne remplacent ni l'inventaire physique, ni la confirmation des soldes par les tiers, ni l'examen des pièces.")
    d.p("")
    d.p("Établi par : ____________________        Revu par : ____________________", "Normal")
    d.enregistrer(chemin, f"Note de synthèse — {societe} {exercice}".strip())
