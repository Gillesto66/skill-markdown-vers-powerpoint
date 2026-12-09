#!/usr/bin/env python3
"""Construit un PowerPoint (.pptx) propre à partir d'un plan JSON écrit par Claude.

  python construire_pptx.py plan.json -o presentation.pptx            # construit
  python construire_pptx.py plan.json -o presentation.pptx --apercu   # + images PNG et planche de contrôle
  python construire_pptx.py --exemple technicien > plan.json          # plan d'exemple (technicien | patron | apprenants)

Le plan décrit le ton, la charte et chaque diapositive (voir SKILL.md, section « Format du plan »).
Dépendances : pip install python-pptx pillow pymupdf   (aperçu : LibreOffice ou PowerPoint installé)
"""
import argparse
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

try:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.oxml.ns import qn
    from pptx.util import Emu, Inches, Pt
    from lxml import etree
except ImportError:
    sys.exit("python-pptx manquant : pip install python-pptx pillow")

# --------------------------------------------------------------------------- tons
TONS = {
    "technicien": {
        "titre": 28, "texte": 17, "min": 12, "max_puces": 8, "arrondi": False,
        "palette": {"primaire": "#1F3A5F", "accent": "#2A9D8F", "fond": "#FFFFFF", "texte": "#1B1F24", "doux": "#EEF2F6"},
    },
    "patron": {
        "titre": 30, "texte": 20, "min": 14, "max_puces": 5, "arrondi": False,
        "palette": {"primaire": "#14213D", "accent": "#E85D04", "fond": "#FFFFFF", "texte": "#1A1A1A", "doux": "#F2F3F5"},
    },
    "apprenants": {
        "titre": 32, "texte": 22, "min": 16, "max_puces": 6, "arrondi": True,
        "palette": {"primaire": "#3D348B", "accent": "#F18701", "fond": "#FFFDF8", "texte": "#22223B", "doux": "#EFEAFB"},
    },
}

L, H = 13.333, 7.5          # format 16:9 en pouces
MG = 0.6                    # marge latérale
HAUT_CONTENU, BAS_CONTENU = 1.6, 6.75


def rgb(h):
    return RGBColor.from_string(h.lstrip("#").upper())


def hex_clair(h, f=0.85):
    h = h.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) for i in (0, 2, 4))
    return "#%02X%02X%02X" % tuple(int(c + (255 - c) * f) for c in (r, g, b))


def lum(h):
    h = h.lstrip("#")
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


# --------------------------------------------------------------------------- constructeur
class Deck:
    def __init__(self, plan, base_dir):
        self.plan = plan
        self.base = base_dir
        ton = plan.get("ton", "technicien")
        if ton not in TONS:
            sys.exit(f"Ton inconnu : {ton} (technicien | patron | apprenants)")
        self.ton = ton
        self.cfg = TONS[ton]
        charte = plan.get("charte", {}) or {}
        self.pal = {**self.cfg["palette"], **{k: v for k, v in charte.items() if k in ("primaire", "accent", "fond", "texte", "doux")}}
        if "doux" not in charte and "primaire" in charte:
            self.pal["doux"] = hex_clair(self.pal["primaire"], 0.9)
        self.ft = charte.get("police_titres", "Calibri")
        self.fx = charte.get("police_texte", "Calibri")
        self.fmono = charte.get("police_code", "Consolas")
        self.logo = self._chemin(charte.get("logo")) if charte.get("logo") else None
        self.logo_clair = self._chemin(charte.get("logo_clair")) if charte.get("logo_clair") else None
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(L), Inches(H)
        self.alertes = []
        self.n = 0
        self.total = len(plan.get("diapos", []))

    def _chemin(self, p):
        q = Path(p)
        if not q.is_absolute():
            q = (self.base / q).resolve()
        if not q.exists():
            self.alertes.append(f"Fichier introuvable : {p}")
            return None
        return q

    # ------------------------------------------------------------------ primitives
    def nouvelle(self, titre=None, fond=None):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[5])   # « Titre seul » : vrai titre (plan, accessibilité)
        self.n += 1
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(fond or self.pal["fond"])
        t = s.shapes.title
        if titre is None:
            t.element.getparent().remove(t.element)
        else:
            t.left, t.top, t.width, t.height = Inches(MG + 0.25), Inches(0.42), Inches(L - 2 * MG - 0.25), Inches(1.0)
            tf = t.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = Inches(0)
            taille = self.ajuster([titre], L - 2 * MG - 0.25, 1.0, self.cfg["titre"], self.cfg["titre"] - 8, titre=True, ou=f"titre diapo {self.n}")
            self.remplir(tf, [titre], taille, gras=True, police=self.ft, couleur=self.pal["primaire"], align=PP_ALIGN.LEFT, interligne=1.0)
            barre = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MG), Inches(0.55), Inches(0.09), Inches(0.75))
            self.plein(barre, self.pal["accent"])
        return s

    def plein(self, forme, couleur, contour=None):
        forme.fill.solid()
        forme.fill.fore_color.rgb = rgb(couleur)
        if contour:
            forme.line.color.rgb = rgb(contour)
            forme.line.width = Pt(1.25)
        else:
            forme.line.fill.background()
        forme.shadow.inherit = False
        return forme

    def boite(self, s, x, y, w, h, couleur=None, contour=None, arrondi=None):
        arr = self.cfg["arrondi"] if arrondi is None else arrondi
        f = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if arr else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        if arr:
            f.adjustments[0] = 0.08
        if couleur:
            self.plein(f, couleur, contour)
        else:
            f.fill.background()
            if contour:
                f.line.color.rgb = rgb(contour)
                f.line.width = Pt(1.25)
            else:
                f.line.fill.background()
        f.shadow.inherit = False
        return f

    def texte(self, s, x, y, w, h, lignes, taille, couleur=None, gras=False, police=None, align=None,
              ancre=MSO_ANCHOR.TOP, puces=False, interligne=1.1, ou=""):
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = ancre
        tf.margin_left = tf.margin_right = Inches(0.05)
        tf.margin_top = tf.margin_bottom = Inches(0.03)
        t = self.ajuster(lignes, w - 0.1 - (0.35 if puces else 0), h - 0.06, taille, min(self.cfg["min"], taille), ou=ou)
        self.remplir(tf, lignes, t, couleur=couleur or self.pal["texte"], gras=gras, police=police or self.fx,
                     align=align, puces=puces, interligne=interligne)
        return tb, t

    def remplir(self, tf, lignes, taille, couleur=None, gras=False, police=None, align=None, puces=False, interligne=1.1):
        """lignes : liste de chaînes ; une sous-liste = sous-puces du point précédent. **gras** accepté."""
        plat = []
        for el in lignes:
            if isinstance(el, list):
                plat += [(1, x) for x in el]
            else:
                plat.append((0, el))
        tf.clear()
        for i, (niv, txt) in enumerate(plat):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.line_spacing = interligne
            p.space_after = Pt(taille * (0.45 if puces else 0.25))
            if align:
                p.alignment = align
            t = taille - (2 if niv else 0)
            for morceau, est_gras in self.morceaux(str(txt)):
                r = p.add_run()
                r.text = morceau
                f = r.font
                f.size, f.name, f.bold = Pt(t), police or self.fx, gras or est_gras
                f.color.rgb = rgb(couleur or self.pal["texte"])
            if puces:
                self.puce(p, niv)

    @staticmethod
    def morceaux(txt):
        parts = re.split(r"(\*\*[^*]+\*\*)", txt)
        return [(x[2:-2], True) if x.startswith("**") and x.endswith("**") else (x, False) for x in parts if x]

    def puce(self, p, niveau):
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.32 + 0.32 * niveau))))
        pPr.set("indent", str(-int(Inches(0.27))))
        for tag in ("a:buClr", "a:buFont", "a:buChar", "a:buNone", "a:buAutoNum"):
            for e in pPr.findall(qn(tag)):
                pPr.remove(e)
        clr = etree.SubElement(pPr, qn("a:buClr"))
        etree.SubElement(clr, qn("a:srgbClr")).set("val", self.pal["accent"].lstrip("#"))
        etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
        etree.SubElement(pPr, qn("a:buChar")).set("char", "•" if niveau == 0 else "–")

    def ajuster(self, lignes, w, h, taille, mini, titre=False, ou=""):
        """Réduit la taille de police jusqu'à ce que le texte tienne (estimation prudente)."""
        plat = []
        for el in lignes:
            plat += [str(x) for x in el] if isinstance(el, list) else [str(el)]
        t = taille
        while t >= mini:
            haut = 0
            for x in plat:
                largeur = len(x.replace("**", "")) * t * 0.53 / 72
                nl = max(1, math.ceil(largeur / max(w, 0.5)))
                haut += nl * t * 1.22 / 72 + (0 if titre else t * 0.4 / 72)
            if haut <= h:
                if t < taille:
                    self.alertes.append(f"{ou or 'texte'} : police réduite de {taille} à {t} pt pour tenir")
                return t
            t -= 1
        self.alertes.append(f"{ou or 'texte'} : DÉBORDEMENT probable même à {mini} pt — raccourcir ou scinder la diapositive")
        return mini

    def pied(self, s):
        if self.plan.get("pied") is False:
            return
        txt = self.plan.get("pied") or self.plan.get("titre", "")
        self.texte(s, MG, 7.02, 8, 0.32, [txt], 10, couleur=hex_clair(self.pal["texte"], 0.45), ou="pied")
        self.texte(s, L - MG - 1.2, 7.02, 1.2, 0.32, [f"{self.n} / {self.total}"], 10,
                   couleur=hex_clair(self.pal["texte"], 0.45), align=PP_ALIGN.RIGHT, ou="numéro")
        if self.logo:
            self.image_dans(s, self.logo, L - MG - 2.3, 6.98, 0.9, 0.4)

    def image_dans(self, s, chemin, x, y, w, h, centrer=True):
        from PIL import Image
        with Image.open(chemin) as im:
            iw, ih = im.size
        k = min(w / iw, h / ih)
        pw, ph = iw * k, ih * k
        ox = x + (w - pw) / 2 if centrer else x
        oy = y + (h - ph) / 2
        return s.shapes.add_picture(str(chemin), Inches(ox), Inches(oy), Inches(pw), Inches(ph))

    def notes(self, s, d):
        if d.get("notes"):
            s.notes_slide.notes_text_frame.text = d["notes"]
        elif self.ton in ("patron", "apprenants") and d.get("type") not in ("titre", "section"):
            self.alertes.append(f"diapo {self.n} : pas de notes orateur")

    # ------------------------------------------------------------------ types de diapositives
    def d_titre(self, d):
        s = self.nouvelle(None, fond=self.pal["primaire"])
        clair = "#FFFFFF" if lum(self.pal["primaire"]) < 0.5 else self.pal["texte"]
        self.plein(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(H - 0.35), Inches(L), Inches(0.35)), self.pal["accent"])
        if self.cfg["arrondi"]:
            for k, (cx, cy, r) in enumerate([(11.6, 1.2, 1.9), (12.6, 3.0, 1.1)]):
                c = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(2 * r), Inches(2 * r))
                self.plein(c, self.pal["accent"] if k else hex_clair(self.pal["primaire"], 0.15))
        self.texte(s, MG + 0.2, 2.0, 9.6, 2.2, [d.get("titre") or self.plan.get("titre", "")], 44, couleur=clair, gras=True,
                   police=self.ft, ancre=MSO_ANCHOR.BOTTOM, ou="titre de couverture")
        bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MG + 0.25), Inches(4.4), Inches(1.4), Inches(0.08))
        self.plein(bar, self.pal["accent"])
        st = d.get("sous_titre") or self.plan.get("sous_titre")
        if st:
            self.texte(s, MG + 0.2, 4.65, 9.6, 1.0, [st], 22, couleur=hex_clair(clair, 0.0) if clair != "#FFFFFF" else "#E6E9F2", ou="sous-titre")
        info = " · ".join(x for x in (d.get("auteur") or self.plan.get("auteur"), d.get("date") or self.plan.get("date")) if x)
        if info:
            self.texte(s, MG + 0.2, 6.2, 9.6, 0.5, [info], 14, couleur="#C9CEDD" if clair == "#FFFFFF" else self.pal["texte"], ou="auteur")
        logo_couv = self.logo_clair or (self.logo if lum(self.pal["primaire"]) >= 0.5 else None)
        if logo_couv:
            self.image_dans(s, logo_couv, L - MG - 2.6, 5.6, 2.4, 1.0)
        elif self.logo:
            self.alertes.append("couverture : logo foncé sur fond foncé — fournir charte.logo_clair (version blanche)")
        return s

    def d_section(self, d):
        s = self.nouvelle(None, fond=self.pal["primaire"])
        clair = "#FFFFFF" if lum(self.pal["primaire"]) < 0.5 else self.pal["texte"]
        num = d.get("numero")
        if num is not None:
            self.texte(s, MG + 0.2, 1.7, 4, 1.6, [f"{int(num):02d}" if str(num).isdigit() else str(num)], 80,
                       couleur=self.pal["accent"], gras=True, police=self.ft, ou="numéro de section")
        self.texte(s, MG + 0.2, 3.3, 11.5, 1.6, [d["titre"]], 40, couleur=clair, gras=True, police=self.ft, ou="titre de section")
        if d.get("sous_titre"):
            self.texte(s, MG + 0.2, 4.9, 11.5, 1.0, [d["sous_titre"]], 20, couleur="#D9DDEA" if clair == "#FFFFFF" else clair, ou="sous-titre de section")
        return s

    def zone_puces(self, s, d, x, y, w, h):
        puces = d.get("puces", [])
        n0 = sum(1 for p in puces if not isinstance(p, list))
        if n0 > self.cfg["max_puces"]:
            self.alertes.append(f"diapo {self.n} : {n0} puces (max conseillé pour ce ton : {self.cfg['max_puces']})")
        self.texte(s, x, y, w, h, puces, self.cfg["texte"], puces=True, ou=f"puces diapo {self.n}")

    def d_puces(self, d):
        s = self.nouvelle(d["titre"])
        y, h = HAUT_CONTENU, BAS_CONTENU - HAUT_CONTENU
        if d.get("chapeau"):
            self.texte(s, MG + 0.25, y, L - 2 * MG - 0.25, 0.7, [d["chapeau"]], self.cfg["texte"] + 1,
                       couleur=self.pal["primaire"], gras=True, ou=f"chapeau diapo {self.n}")
            y, h = y + 0.85, h - 0.85
        img = self._chemin(d["image"]) if d.get("image") else None
        if img:
            self.zone_puces(s, d, MG + 0.25, y, 6.9, h)
            self.image_dans(s, img, 7.9, y, L - MG - 7.9, h)
        else:
            self.zone_puces(s, d, MG + 0.25, y, L - 2 * MG - 0.25, h)
        return s

    def d_deux_colonnes(self, d):
        s = self.nouvelle(d["titre"])
        w = (L - 2 * MG - 0.45) / 2
        for k, cle in enumerate(("gauche", "droite")):
            col = d.get(cle, {})
            x = MG + k * (w + 0.45)
            fond = self.pal["doux"] if k == 0 else hex_clair(self.pal["accent"], 0.88)
            self.boite(s, x, HAUT_CONTENU, w, BAS_CONTENU - HAUT_CONTENU, couleur=fond)
            y = HAUT_CONTENU + 0.25
            if col.get("titre"):
                self.texte(s, x + 0.3, y, w - 0.6, 0.6, [col["titre"]], self.cfg["texte"] + 2, gras=True,
                           couleur=self.pal["primaire"] if k == 0 else self.pal["texte"], police=self.ft, ou=f"colonne diapo {self.n}")
                y += 0.75
            self.texte(s, x + 0.3, y, w - 0.6, BAS_CONTENU - y - 0.2, col.get("puces", []), self.cfg["texte"] - 1,
                       puces=True, ou=f"colonne {cle} diapo {self.n}")
        return s

    def d_chiffres(self, d):
        s = self.nouvelle(d["titre"])
        ch = d.get("chiffres", [])[:4]
        n = max(1, len(ch))
        gap = 0.35
        w = (L - 2 * MG - gap * (n - 1)) / n
        hc = 3.0
        for k, c in enumerate(ch):
            x = MG + k * (w + gap)
            self.boite(s, x, HAUT_CONTENU + 0.1, w, hc, couleur=self.pal["doux"])
            self.plein(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(HAUT_CONTENU + 0.1), Inches(w), Inches(0.09)), self.pal["accent"])
            self.texte(s, x + 0.2, HAUT_CONTENU + 0.45, w - 0.4, 1.6, [c["valeur"]], 60 if n <= 2 else 48, gras=True,
                       couleur=self.pal["primaire"], police=self.ft, align=PP_ALIGN.CENTER, ancre=MSO_ANCHOR.MIDDLE, ou=f"chiffre diapo {self.n}")
            self.texte(s, x + 0.25, HAUT_CONTENU + 2.1, w - 0.5, hc - 2.15, [c.get("libelle", "")], self.cfg["texte"] - 2,
                       align=PP_ALIGN.CENTER, ou=f"libellé chiffre diapo {self.n}")
        if d.get("commentaire"):
            self.texte(s, MG, HAUT_CONTENU + hc + 0.35, L - 2 * MG, BAS_CONTENU - (HAUT_CONTENU + hc + 0.35), [d["commentaire"]],
                       self.cfg["texte"], couleur=self.pal["texte"], ou=f"commentaire diapo {self.n}")
        return s

    def d_tableau(self, d):
        s = self.nouvelle(d["titre"])
        cols, lignes = d["colonnes"], d["lignes"]
        nr, nc = len(lignes) + 1, len(cols)
        h_dispo = BAS_CONTENU - HAUT_CONTENU - (0.5 if d.get("note") else 0)
        taille = max(self.cfg["min"] - 2, min(self.cfg["texte"] - 2, int(h_dispo * 72 / (nr * 2.1))))
        if nr > 12:
            self.alertes.append(f"diapo {self.n} : tableau de {nr - 1} lignes — scinder ou mettre en annexe")
        hl = min(0.6, h_dispo / nr)
        gf = s.shapes.add_table(nr, nc, Inches(MG), Inches(HAUT_CONTENU), Inches(L - 2 * MG), Inches(hl * nr))
        tb = gf.table
        larg = d.get("largeurs") or [max(len(str(c)), max((len(str(l[i])) for l in lignes), default=0)) for i, c in enumerate(cols)]
        tot = sum(larg)
        for i, lw in enumerate(larg):
            tb.columns[i].width = Inches((L - 2 * MG) * lw / tot)
        for r in range(nr):
            for c in range(nc):
                cell = tb.cell(r, c)
                val = cols[c] if r == 0 else (lignes[r - 1][c] if c < len(lignes[r - 1]) else "")
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(self.pal["primaire"] if r == 0 else (self.pal["doux"] if r % 2 == 0 else "#FFFFFF"))
                cell.margin_left = cell.margin_right = Inches(0.1)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cell.text_frame
                tf.word_wrap = True
                num = bool(re.match(r"^[\s\d.,%+\-–€$FCFA]+$", str(val))) and r > 0
                self.remplir(tf, [str(val)], taille, gras=(r == 0), couleur="#FFFFFF" if r == 0 else self.pal["texte"],
                             align=PP_ALIGN.RIGHT if num else None, interligne=1.0)
        if d.get("note"):
            self.texte(s, MG, BAS_CONTENU - 0.4, L - 2 * MG, 0.4, [d["note"]], 11, couleur=hex_clair(self.pal["texte"], 0.4), ou="note tableau")
        return s

    def d_image(self, d):
        s = self.nouvelle(d.get("titre"))
        img = self._chemin(d["image"])
        y0 = HAUT_CONTENU if d.get("titre") else 0.5
        y1 = BAS_CONTENU - (0.5 if d.get("legende") else 0)
        if img:
            self.image_dans(s, img, MG, y0, L - 2 * MG, y1 - y0)
        if d.get("legende"):
            self.texte(s, MG, y1 + 0.05, L - 2 * MG, 0.45, [d["legende"]], 13, couleur=hex_clair(self.pal["texte"], 0.35),
                       align=PP_ALIGN.CENTER, ou="légende")
        return s

    def d_etapes(self, d):
        s = self.nouvelle(d["titre"])
        et = d.get("etapes", [])[:6]
        n = max(1, len(et))
        gap = 0.25
        w = (L - 2 * MG - gap * (n - 1)) / n
        for k, e in enumerate(et):
            x = MG + k * (w + gap)
            rond = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + w / 2 - 0.42), Inches(HAUT_CONTENU + 0.1), Inches(0.84), Inches(0.84))
            self.plein(rond, self.pal["accent"] if k == n - 1 else self.pal["primaire"])
            tf = rond.text_frame
            tf.margin_left = tf.margin_right = Inches(0)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            self.remplir(tf, [str(k + 1)], 24, gras=True, couleur="#FFFFFF", align=PP_ALIGN.CENTER, police=self.ft)
            if k < n - 1:
                fl = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x + w / 2 + 0.55), Inches(HAUT_CONTENU + 0.42),
                                        Inches(max(w + gap - 1.1, 0.2)), Inches(0.2))
                self.plein(fl, hex_clair(self.pal["primaire"], 0.6))
            hb = min(BAS_CONTENU - HAUT_CONTENU - 1.2, 3.2)
            self.boite(s, x, HAUT_CONTENU + 1.2, w, hb, couleur=self.pal["doux"])
            self.texte(s, x + 0.15, HAUT_CONTENU + 1.35, w - 0.3, 0.9, [e.get("titre", "")], self.cfg["texte"] - 1, gras=True,
                       couleur=self.pal["primaire"], police=self.ft, align=PP_ALIGN.CENTER, ancre=MSO_ANCHOR.MIDDLE, ou=f"étape diapo {self.n}")
            self.texte(s, x + 0.15, HAUT_CONTENU + 2.3, w - 0.3, hb - 1.2, [e.get("texte", "")],
                       max(self.cfg["min"], self.cfg["texte"] - 3), align=PP_ALIGN.CENTER, ou=f"texte étape diapo {self.n}")
        if d.get("commentaire"):
            self.texte(s, MG, HAUT_CONTENU + 1.35 + hb, L - 2 * MG, BAS_CONTENU - (HAUT_CONTENU + 1.35 + hb), [d["commentaire"]],
                       self.cfg["texte"] - 1, couleur=self.pal["primaire"], ou=f"commentaire étapes diapo {self.n}")
        return s

    def d_code(self, d):
        s = self.nouvelle(d["titre"])
        lignes = d["code"].rstrip("\n").split("\n")
        y1 = BAS_CONTENU - (0.5 if d.get("legende") else 0)
        y1 = min(y1, HAUT_CONTENU + 0.6 + len(lignes) * 18 * 1.3 / 72)
        self.boite(s, MG, HAUT_CONTENU, L - 2 * MG, y1 - HAUT_CONTENU, couleur="#1E2430", arrondi=False)
        tb = s.shapes.add_textbox(Inches(MG + 0.3), Inches(HAUT_CONTENU + 0.2), Inches(L - 2 * MG - 0.6), Inches(y1 - HAUT_CONTENU - 0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        larg_max = max(len(x) for x in lignes) if lignes else 1
        t = min(18, int((L - 2 * MG - 0.6) * 72 / (larg_max * 0.6)), int((y1 - HAUT_CONTENU - 0.4) * 72 / (len(lignes) * 1.25)))
        if t < 11:
            self.alertes.append(f"diapo {self.n} : code trop long ({len(lignes)} lignes, {larg_max} car.) — couper l'extrait")
            t = 11
        tf.clear()
        for i, ligne in enumerate(lignes):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.line_spacing = 1.1
            r = p.add_run()
            r.text = ligne if ligne else " "
            r.font.size, r.font.name = Pt(t), self.fmono
            r.font.color.rgb = rgb("#8FA3BF" if ligne.lstrip().startswith(("#", "//", "--", "REM")) else "#E8ECF3")
        if d.get("legende"):
            self.texte(s, MG, y1 + 0.05, L - 2 * MG, 0.45, [d["legende"]], 13, couleur=hex_clair(self.pal["texte"], 0.35), ou="légende code")
        return s

    def d_citation(self, d):
        s = self.nouvelle(None, fond=self.pal["doux"])
        self.texte(s, MG + 0.4, 0.9, 2, 1.6, ["«"], 120, couleur=self.pal["accent"], gras=True, police=self.ft, ou="guillemet")
        self.texte(s, MG + 1.2, 2.1, L - 2 * MG - 2.0, 3.2, [d["texte"]], 32, couleur=self.pal["primaire"], police=self.ft,
                   ancre=MSO_ANCHOR.MIDDLE, ou=f"citation diapo {self.n}")
        if d.get("auteur"):
            self.texte(s, MG + 1.2, 5.5, L - 2 * MG - 2.0, 0.6, ["— " + d["auteur"]], 18, couleur=self.pal["texte"], ou="auteur citation")
        return s

    def d_decision(self, d):
        s = self.nouvelle(d["titre"])
        y = HAUT_CONTENU
        self.boite(s, MG, y, L - 2 * MG, 1.25, couleur=hex_clair(self.pal["accent"], 0.88))
        self.plein(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MG), Inches(y), Inches(0.12), Inches(1.25)), self.pal["accent"])
        self.texte(s, MG + 0.35, y + 0.08, 3.5, 0.4, ["RECOMMANDATION"], 12, gras=True, couleur=self.pal["accent"], ou="étiquette")
        self.texte(s, MG + 0.35, y + 0.42, L - 2 * MG - 0.6, 0.78, [d["recommandation"]], 22, gras=True, couleur=self.pal["texte"],
                   police=self.ft, ou=f"recommandation diapo {self.n}")
        y += 1.5
        opts = d.get("options", [])
        if opts:
            cles = [k for k in opts[0].keys() if k != "nom"]
            cols = ["Option"] + [k.capitalize() for k in cles]
            lignes = [[o.get("nom", "")] + [str(o.get(k, "")) for k in cles] for o in opts]
            nr = len(lignes) + 1
            hdisp = BAS_CONTENU - y - (0.85 if d.get("demande") else 0)
            gf = s.shapes.add_table(nr, len(cols), Inches(MG), Inches(y), Inches(L - 2 * MG), Inches(min(0.5 * nr, hdisp)))
            tb = gf.table
            choisie = d.get("option_retenue")
            for r in range(nr):
                for c in range(len(cols)):
                    cell = tb.cell(r, c)
                    val = cols[c] if r == 0 else lignes[r - 1][c]
                    retenue = r > 0 and choisie is not None and lignes[r - 1][0] == choisie
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = rgb(self.pal["primaire"] if r == 0 else (hex_clair(self.pal["accent"], 0.8) if retenue else "#FFFFFF"))
                    cell.margin_left = Inches(0.1)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    self.remplir(cell.text_frame, [val], 15, gras=(r == 0 or retenue), couleur="#FFFFFF" if r == 0 else self.pal["texte"], interligne=1.0)
            y += min(0.5 * nr, hdisp) + 0.25
        if d.get("demande"):
            self.texte(s, MG, max(y, BAS_CONTENU - 0.75), L - 2 * MG, 0.7, ["**Ce que nous vous demandons :** " + d["demande"]], 18,
                       couleur=self.pal["primaire"], ou=f"demande diapo {self.n}")
        return s

    def d_quiz(self, d, reveler=False):
        s = self.nouvelle(d.get("titre", "Testez-vous"))
        self.texte(s, MG + 0.25, HAUT_CONTENU, L - 2 * MG - 0.25, 1.1, [d["question"]], self.cfg["texte"] + 4, gras=True,
                   couleur=self.pal["texte"], police=self.ft, ou=f"question diapo {self.n}")
        ch = d.get("choix", [])[:4]
        bon = d.get("reponse")
        cols = 2 if len(ch) > 2 else len(ch)
        w = (L - 2 * MG - 0.4) / max(cols, 1)
        hh = 1.35
        for k, c in enumerate(ch):
            x = MG + (k % 2) * (w + 0.4)
            y = HAUT_CONTENU + 1.35 + (k // 2) * (hh + 0.3)
            juste = reveler and k == bon
            b = self.boite(s, x, y, w, hh, couleur=(hex_clair("#2A9D8F", 0.75) if juste else self.pal["doux"]),
                           contour=("#2A9D8F" if juste else None), arrondi=True)
            lettre = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.25), Inches(y + hh / 2 - 0.35), Inches(0.7), Inches(0.7))
            self.plein(lettre, "#2A9D8F" if juste else self.pal["primaire"])
            tf = lettre.text_frame
            tf.margin_left = tf.margin_right = Inches(0)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            self.remplir(tf, ["ABCD"[k]], 20, gras=True, couleur="#FFFFFF", align=PP_ALIGN.CENTER)
            self.texte(s, x + 1.15, y + 0.1, w - 1.35, hh - 0.2, [c], self.cfg["texte"], ancre=MSO_ANCHOR.MIDDLE, gras=juste, ou=f"choix diapo {self.n}")
        if reveler and d.get("explication"):
            self.texte(s, MG, BAS_CONTENU - 0.75, L - 2 * MG, 0.75, ["**Pourquoi :** " + d["explication"]], self.cfg["texte"] - 2,
                       couleur=self.pal["primaire"], ou=f"explication diapo {self.n}")
        return s

    def d_objectifs(self, d):
        s = self.nouvelle(d.get("titre", "À la fin de cette séance, vous saurez…"))
        obj = d.get("objectifs", [])[:6]
        hh = min(0.95, (BAS_CONTENU - HAUT_CONTENU) / max(len(obj), 1) - 0.12)
        for k, o in enumerate(obj):
            y = HAUT_CONTENU + k * (hh + 0.12)
            self.boite(s, MG, y, L - 2 * MG, hh, couleur=self.pal["doux"], arrondi=True)
            rond = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(MG + 0.2), Inches(y + hh / 2 - 0.27), Inches(0.54), Inches(0.54))
            self.plein(rond, self.pal["accent"])
            tf = rond.text_frame
            tf.margin_left = tf.margin_right = Inches(0)
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            self.remplir(tf, ["✓"], 18, gras=True, couleur="#FFFFFF", align=PP_ALIGN.CENTER, police="Segoe UI Symbol")
            self.texte(s, MG + 1.0, y + 0.05, L - 2 * MG - 1.2, hh - 0.1, [o], self.cfg["texte"], ancre=MSO_ANCHOR.MIDDLE, ou=f"objectif diapo {self.n}")
        return s

    def d_graphique(self, d):
        s = self.nouvelle(d["titre"])
        g = d["graphique"]
        types = {"colonnes": XL_CHART_TYPE.COLUMN_CLUSTERED, "barres": XL_CHART_TYPE.BAR_CLUSTERED,
                 "lignes": XL_CHART_TYPE.LINE_MARKERS, "camembert": XL_CHART_TYPE.PIE, "anneau": XL_CHART_TYPE.DOUGHNUT,
                 "colonnes_empilees": XL_CHART_TYPE.COLUMN_STACKED}
        typ = g.get("type", "colonnes")
        cd = CategoryChartData()
        cd.categories = g["categories"]
        for se in g["series"]:
            cd.add_series(se["nom"], se["valeurs"])
        y1 = BAS_CONTENU - (0.5 if d.get("commentaire") else 0)
        w = L - 2 * MG if not d.get("message") else 8.3
        ch = s.shapes.add_chart(types[typ], Inches(MG), Inches(HAUT_CONTENU), Inches(w), Inches(y1 - HAUT_CONTENU), cd).chart
        ch.font.size, ch.font.name = Pt(13), self.fx
        ch.has_title = bool(g.get("titre"))
        if g.get("titre"):
            ch.chart_title.text_frame.text = g["titre"]
        ch.font.color.rgb = rgb(self.pal["texte"])
        couleurs = [self.pal["primaire"], self.pal["accent"], hex_clair(self.pal["primaire"], 0.45), hex_clair(self.pal["accent"], 0.45), "#8D99AE", "#2A9D8F"]
        plot = ch.plots[0]
        if typ in ("camembert", "anneau"):
            for i, pt in enumerate(plot.series[0].points):
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = rgb(couleurs[i % len(couleurs)])
            ch.has_legend = True
            ch.legend.position = XL_LEGEND_POSITION.RIGHT
            ch.legend.include_in_layout = False
            plot.has_data_labels = True
            plot.data_labels.number_format = g.get("format", '0"%"') if g.get("pourcentages", True) else "General"
            plot.data_labels.number_format_is_linked = False
            plot.data_labels.font.size = Pt(14)
            plot.data_labels.font.color.rgb = rgb("#FFFFFF")
        else:
            for i, se in enumerate(plot.series):
                if typ == "lignes":
                    se.format.line.color.rgb = rgb(couleurs[i % len(couleurs)])
                    se.format.line.width = Pt(3)
                    se.smooth = False
                else:
                    se.format.fill.solid()
                    se.format.fill.fore_color.rgb = rgb(couleurs[i % len(couleurs)])
            if typ != "lignes":
                plot.gap_width = 60
            ch.has_legend = len(g["series"]) > 1
            if ch.has_legend:
                ch.legend.position = XL_LEGEND_POSITION.TOP
                ch.legend.include_in_layout = False
            if g.get("etiquettes", True):
                plot.has_data_labels = True
                plot.data_labels.font.size = Pt(12)
                if g.get("format"):
                    plot.data_labels.number_format = g["format"]
                    plot.data_labels.number_format_is_linked = False
                if typ != "lignes" and "empilees" not in typ:
                    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
            va = ch.value_axis
            va.has_major_gridlines = True
            va.major_gridlines.format.line.color.rgb = rgb("#E3E6EC")
            va.format.line.fill.background()
            va.tick_labels.font.size = Pt(12)
            ch.category_axis.tick_labels.font.size = Pt(13)
            ch.category_axis.format.line.color.rgb = rgb("#B8BFCC")
        if d.get("message"):
            self.boite(s, 9.2, HAUT_CONTENU + 0.3, L - MG - 9.2, 3.0, couleur=self.pal["doux"])
            self.texte(s, 9.45, HAUT_CONTENU + 0.45, L - MG - 9.7, 2.7, [d["message"]], self.cfg["texte"], gras=True,
                       couleur=self.pal["primaire"], ancre=MSO_ANCHOR.MIDDLE, ou=f"message graphique diapo {self.n}")
        if d.get("commentaire"):
            self.texte(s, MG, y1 + 0.05, L - 2 * MG, 0.45, [d["commentaire"]], 13, couleur=hex_clair(self.pal["texte"], 0.35), ou="source graphique")
        return s

    def d_sommaire(self, d):
        s = self.nouvelle(d.get("titre", "Sommaire"))
        items = d.get("elements", [])
        hh = min(0.85, (BAS_CONTENU - HAUT_CONTENU) / max(len(items), 1) - 0.08)
        for k, it in enumerate(items):
            y = HAUT_CONTENU + k * (hh + 0.08)
            self.texte(s, MG + 0.25, y, 1.0, hh, [f"{k + 1:02d}"], min(30, int(hh * 40)), gras=True, couleur=self.pal["accent"],
                       police=self.ft, ancre=MSO_ANCHOR.MIDDLE, ou="numéro sommaire")
            self.texte(s, MG + 1.3, y, L - 2 * MG - 1.5, hh, [it], self.cfg["texte"] + 2, ancre=MSO_ANCHOR.MIDDLE, ou="élément sommaire")
            if k < len(items) - 1:
                ln = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MG + 1.3), Inches(y + hh + 0.035), Inches(L - 2 * MG - 1.5), Inches(0.012))
                self.plein(ln, hex_clair(self.pal["texte"], 0.85))
        return s

    def d_conclusion(self, d):
        s = self.nouvelle(d.get("titre", "À retenir"))
        y1 = BAS_CONTENU - (1.3 if d.get("appel") else 0)
        self.texte(s, MG + 0.25, HAUT_CONTENU, L - 2 * MG - 0.25, y1 - HAUT_CONTENU, d.get("points", []), self.cfg["texte"] + 1,
                   puces=True, ou=f"points conclusion diapo {self.n}")
        if d.get("appel"):
            self.boite(s, MG, y1 + 0.15, L - 2 * MG, 1.1, couleur=self.pal["primaire"])
            self.texte(s, MG + 0.4, y1 + 0.2, L - 2 * MG - 0.8, 1.0, [d["appel"]], self.cfg["texte"] + 2, gras=True, couleur="#FFFFFF",
                       ancre=MSO_ANCHOR.MIDDLE, ou=f"appel diapo {self.n}")
        return s

    # ------------------------------------------------------------------ assemblage
    def construire(self):
        diapos = self.plan.get("diapos", [])
        # les quiz « reveler » ajoutent une diapositive réponse
        self.total = len(diapos) + sum(1 for d in diapos if d.get("type") == "quiz" and d.get("reveler", True) and d.get("reponse") is not None)
        for d in diapos:
            typ = d.get("type", "puces")
            f = getattr(self, "d_" + typ, None)
            if f is None:
                self.alertes.append(f"type de diapositive inconnu : {typ} (remplacé par « puces »)")
                f = self.d_puces
            s = f(d)
            if typ not in ("titre", "section"):
                self.pied(s)
            self.notes(s, d)
            if typ == "quiz" and d.get("reveler", True) and d.get("reponse") is not None:
                s2 = self.d_quiz({**d, "titre": (d.get("titre") or "Testez-vous") + " — réponse"}, reveler=True)
                self.pied(s2)
                if d.get("notes_reponse") or d.get("explication"):
                    s2.notes_slide.notes_text_frame.text = d.get("notes_reponse") or d["explication"]
        props = self.prs.core_properties
        props.title = self.plan.get("titre", "")
        props.author = self.plan.get("auteur", "")
        props.subject = f"Présentation — ton {self.ton}"
        return self.prs


# --------------------------------------------------------------------------- aperçu
def trouver_soffice():
    for nom in ("soffice", "libreoffice"):
        if shutil.which(nom):
            return shutil.which(nom)
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None


def en_pdf(pptx, dossier):
    soffice = trouver_soffice()
    pdf = Path(dossier) / (Path(pptx).stem + ".pdf")
    if soffice:
        subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(dossier), str(pptx)],
                       capture_output=True, timeout=240)
        if pdf.exists():
            return pdf
    if sys.platform == "win32":   # PowerPoint installé : export PDF par automatisation
        ps = (f"$p=New-Object -ComObject PowerPoint.Application;"
              f"$d=$p.Presentations.Open('{Path(pptx).resolve()}',$true,$false,$false);"
              f"$d.SaveAs('{pdf.resolve()}',32);$d.Close();$p.Quit()")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, timeout=240)
        if pdf.exists():
            return pdf
    return None


def apercu(pptx):
    try:
        import pymupdf
    except ImportError:
        try:
            import fitz as pymupdf
        except ImportError:
            return "aperçu impossible : pip install pymupdf"
    from PIL import Image
    sortie = Path(pptx).with_suffix("")
    dossier = Path(str(sortie) + "_apercu")
    dossier.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        pdf = en_pdf(pptx, tmp)
        if not pdf:
            return "aperçu impossible : installer LibreOffice (gratuit) ou ouvrir le fichier dans PowerPoint"
        doc = pymupdf.open(pdf)
        images = []
        for i, page in enumerate(doc):
            f = dossier / f"diapo-{i + 1:02d}.png"
            page.get_pixmap(dpi=72).save(f)
            images.append(f)
    vignettes = [Image.open(f) for f in images]
    w, h = 480, 270
    cols = 3
    rangs = math.ceil(len(vignettes) / cols)
    planche = Image.new("RGB", (cols * (w + 16) + 16, rangs * (h + 16) + 16), "#9AA0A6")
    for i, im in enumerate(vignettes):
        im = im.convert("RGB").resize((w, h))
        planche.paste(im, (16 + (i % cols) * (w + 16), 16 + (i // cols) * (h + 16)))
    p = Path(str(sortie) + "_planche.png")
    planche.save(p)
    return str(p)


# --------------------------------------------------------------------------- exemples
EXEMPLES = {
    "technicien": {
        "titre": "Migration de la messagerie vers le nouveau serveur", "sous_titre": "Procédure et points de contrôle",
        "auteur": "Équipe infrastructure", "date": "Octobre 2026", "ton": "technicien",
        "diapos": [
            {"type": "titre"},
            {"type": "sommaire", "elements": ["Architecture cible", "Prérequis", "Procédure de bascule", "Contrôles et retour arrière"]},
            {"type": "puces", "titre": "Prérequis avant la bascule", "puces": ["Sauvegarde complète vérifiée (restauration testée)", "DNS : TTL abaissé à 300 s **48 h avant**", ["Enregistrements MX, SPF, DKIM, DMARC"], "Fenêtre de maintenance validée : samedi 22 h – 2 h"], "notes": "Insister sur le test de restauration."},
            {"type": "code", "titre": "Synchronisation des boîtes", "code": "imapsync --host1 ancien.local --user1 $U \\\n         --host2 nouveau.local --user2 $U \\\n         --ssl1 --ssl2 --syncinternaldates", "legende": "À lancer une première fois J-2, puis en delta au moment de la bascule."},
            {"type": "etapes", "titre": "Procédure de bascule", "etapes": [{"titre": "Geler", "texte": "Arrêt des envois sur l'ancien serveur"}, {"titre": "Synchroniser", "texte": "Delta imapsync"}, {"titre": "Basculer", "texte": "MX vers le nouveau serveur"}, {"titre": "Contrôler", "texte": "Tests d'envoi et de réception"}]},
            {"type": "tableau", "titre": "Contrôles après bascule", "colonnes": ["Contrôle", "Commande", "Attendu"], "lignes": [["MX", "dig MX domaine.bj", "nouveau.local"], ["SPF", "dig TXT domaine.bj", "v=spf1 …"], ["Réception", "envoi depuis Gmail", "< 1 min"]]},
            {"type": "conclusion", "titre": "Retour arrière", "points": ["Remettre l'ancien MX (TTL 300 s : effet en 5 min)", "Les messages reçus entre-temps restent sur le nouveau serveur"], "appel": "Décision de retour arrière : au plus tard à 1 h 30"},
        ],
    },
    "patron": {
        "titre": "Migration de la messagerie", "sous_titre": "Décision attendue : feu vert pour le 18 octobre",
        "auteur": "Direction technique", "date": "Octobre 2026", "ton": "patron",
        "diapos": [
            {"type": "titre"},
            {"type": "decision", "titre": "Migrer le 18 octobre réduit nos coûts de 40 % dès novembre", "recommandation": "Valider la migration le samedi 18 octobre, de nuit, sans interruption pour les équipes.",
             "options": [{"nom": "Migrer le 18/10", "coût": "350 000 FCFA", "délai": "1 nuit", "risque": "Faible"}, {"nom": "Attendre janvier", "coût": "0 maintenant", "délai": "—", "risque": "Saturation du serveur actuel"}],
             "option_retenue": "Migrer le 18/10", "demande": "votre accord avant le 10 octobre.", "notes": "Commencer par la décision, détailler ensuite si question."},
            {"type": "chiffres", "titre": "Ce que la migration change", "chiffres": [{"valeur": "−40 %", "libelle": "de coût mensuel"}, {"valeur": "0 h", "libelle": "d'interruption pour les équipes"}, {"valeur": "5 min", "libelle": "pour revenir en arrière si besoin"}], "notes": "Chiffres issus du devis et du test de bascule."},
            {"type": "graphique", "titre": "Le serveur actuel sera saturé avant la fin de l'année", "graphique": {"type": "colonnes", "categories": ["Juin", "Juil.", "Août", "Sept.", "Oct."], "series": [{"nom": "Occupation disque (%)", "valeurs": [71, 76, 82, 88, 93]}], "format": '0"%"'}, "message": "93 % en octobre : au rythme actuel, plein en décembre.", "notes": "Source : supervision."},
            {"type": "conclusion", "titre": "Prochaines étapes", "points": ["10/10 : votre accord", "18/10 : bascule de nuit", "20/10 : bilan d'une page"], "appel": "Votre accord avant le 10 octobre", "notes": "Fin."},
        ],
    },
    "apprenants": {
        "titre": "Comprendre la messagerie d'entreprise", "sous_titre": "Module 2 — Comment voyage un e-mail ?",
        "auteur": "Formation des stagiaires", "date": "Octobre 2026", "ton": "apprenants",
        "diapos": [
            {"type": "titre"},
            {"type": "objectifs", "objectifs": ["Expliquer le trajet d'un e-mail en 4 étapes", "Reconnaître le rôle d'un enregistrement MX", "Savoir pourquoi un message part en spam"], "notes": "Lire les objectifs à voix haute."},
            {"type": "etapes", "titre": "Le voyage d'un e-mail", "etapes": [{"titre": "J'écris", "texte": "Mon logiciel envoie le message à mon serveur"}, {"titre": "Mon serveur cherche", "texte": "Il demande au DNS : « où habite le destinataire ? »"}, {"titre": "Il livre", "texte": "Il dépose le message chez le serveur du destinataire"}, {"titre": "Il lit", "texte": "Le destinataire récupère son message"}], "notes": "Analogie : la poste et l'adresse du destinataire."},
            {"type": "puces", "titre": "Le MX, c'est l'adresse de la boîte aux lettres", "puces": ["Le **DNS** est l'annuaire d'Internet", "L'enregistrement **MX** indique quel serveur reçoit le courrier d'un domaine", "Sans MX correct, les messages se perdent"], "notes": "Faire chercher le MX de leur école."},
            {"type": "quiz", "question": "Que se passe-t-il si l'enregistrement MX d'un domaine est faux ?", "choix": ["Les messages arrivent plus lentement", "Les messages n'arrivent pas au bon serveur", "Les pièces jointes sont supprimées", "Rien du tout"], "reponse": 1, "explication": "Le MX dit où livrer le courrier : s'il est faux, le message part ailleurs ou revient en erreur.", "notes": "Laisser 30 secondes de réflexion."},
            {"type": "conclusion", "titre": "À retenir", "points": ["Un e-mail passe par **2 serveurs** au moins", "Le **MX** indique où livrer le courrier", "SPF, DKIM et DMARC prouvent que l'expéditeur est légitime"], "appel": "Exercice : trouvez le MX de 3 domaines connus", "notes": "Distribuer la fiche d'exercice."},
        ],
    },
}


def main():
    ap = argparse.ArgumentParser(description="Plan JSON -> PowerPoint")
    ap.add_argument("plan", nargs="?")
    ap.add_argument("-o", "--sortie")
    ap.add_argument("--apercu", action="store_true", help="rendu PNG de chaque diapositive + planche de contrôle")
    ap.add_argument("--exemple", choices=list(EXEMPLES), help="affiche un plan d'exemple")
    a = ap.parse_args()
    if a.exemple:
        print(json.dumps(EXEMPLES[a.exemple], ensure_ascii=False, indent=2))
        return
    if not a.plan:
        ap.error("plan JSON requis")
    plan_path = Path(a.plan)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    deck = Deck(plan, plan_path.parent.resolve())
    prs = deck.construire()
    sortie = Path(a.sortie or plan_path.with_suffix(".pptx"))
    prs.save(sortie)
    rapport = {"fichier": str(sortie), "ton": deck.ton, "diapositives": len(prs.slides), "alertes": deck.alertes}
    if a.apercu:
        rapport["apercu"] = apercu(sortie)
    print(json.dumps(rapport, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
