#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Présentation sur les Principes Stratigraphiques
Sciences de la Vie et de la Terre
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from PIL import Image, ImageDraw, ImageFont
import os

class PresentationStratigraphie:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Inches(10)
        self.prs.slide_height = Inches(7.5)
        
        # Couleurs du thème
        self.color_primary = RGBColor(41, 128, 185)  # Bleu
        self.color_secondary = RGBColor(52, 73, 94)  # Gris foncé
        self.color_accent = RGBColor(231, 76, 60)    # Rouge
        self.color_earth = RGBColor(155, 89, 182)    # Violet
        
    def create_title_slide(self):
        """Diapositive de titre"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])  # Blank layout
        
        # Fond dégradé (simulé avec rectangle)
        shapes = slide.shapes
        background = shapes.add_shape(1, 0, 0, self.prs.slide_width, self.prs.slide_height)
        background.fill.solid()
        background.fill.fore_color.rgb = RGBColor(236, 240, 241)
        background.line.fill.background()
        
        # Titre principal
        title_box = shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
        title_frame = title_box.text_frame
        title_frame.text = "LES PRINCIPES STRATIGRAPHIQUES"
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(44)
        title_para.font.bold = True
        title_para.font.color.rgb = self.color_primary
        title_para.alignment = PP_ALIGN.CENTER
        
        # Sous-titre
        subtitle_box = shapes.add_textbox(Inches(1), Inches(3.8), Inches(8), Inches(1))
        subtitle_frame = subtitle_box.text_frame
        subtitle_frame.text = "Sciences de la Vie et de la Terre"
        subtitle_para = subtitle_frame.paragraphs[0]
        subtitle_para.font.size = Pt(28)
        subtitle_para.font.color.rgb = self.color_secondary
        subtitle_para.alignment = PP_ALIGN.CENTER
        
        # Ligne décorative
        line = shapes.add_shape(1, Inches(3), Inches(5), Inches(4), Inches(0.05))
        line.fill.solid()
        line.fill.fore_color.rgb = self.color_accent
        line.line.fill.background()
        
    def create_content_slide(self, title, content_list, subtitle=None):
        """Diapositive de contenu avec liste à puces"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        shapes = slide.shapes
        
        # Fond
        background = shapes.add_shape(1, 0, 0, self.prs.slide_width, self.prs.slide_height)
        background.fill.solid()
        background.fill.fore_color.rgb = RGBColor(255, 255, 255)
        background.line.fill.background()
        
        # Barre de titre
        title_bar = shapes.add_shape(1, 0, 0, self.prs.slide_width, Inches(1))
        title_bar.fill.solid()
        title_bar.fill.fore_color.rgb = self.color_primary
        title_bar.line.fill.background()
        
        # Titre
        title_box = shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(0.6))
        title_frame = title_box.text_frame
        title_frame.text = title
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(32)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(255, 255, 255)
        
        # Sous-titre si présent
        y_start = Inches(1.5)
        if subtitle:
            subtitle_box = shapes.add_textbox(Inches(0.8), Inches(1.2), Inches(8.4), Inches(0.5))
            subtitle_frame = subtitle_box.text_frame
            subtitle_frame.text = subtitle
            subtitle_para = subtitle_frame.paragraphs[0]
            subtitle_para.font.size = Pt(20)
            subtitle_para.font.italic = True
            subtitle_para.font.color.rgb = self.color_secondary
            y_start = Inches(2)
        
        # Contenu
        content_box = shapes.add_textbox(Inches(0.8), y_start, Inches(8.4), Inches(5))
        text_frame = content_box.text_frame
        text_frame.word_wrap = True
        
        for i, item in enumerate(content_list):
            if i > 0:
                text_frame.add_paragraph()
            p = text_frame.paragraphs[i]
            p.text = item
            p.font.size = Pt(18)
            p.font.color.rgb = self.color_secondary
            p.level = 0
            p.space_before = Pt(12)
            
    def create_principle_slide(self, number, title, definition, details, example=None):
        """Diapositive détaillée pour un principe"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        shapes = slide.shapes
        
        # Fond
        background = shapes.add_shape(1, 0, 0, self.prs.slide_width, self.prs.slide_height)
        background.fill.solid()
        background.fill.fore_color.rgb = RGBColor(255, 255, 255)
        background.line.fill.background()
        
        # Barre de titre avec numéro
        title_bar = shapes.add_shape(1, 0, 0, self.prs.slide_width, Inches(1.2))
        title_bar.fill.solid()
        title_bar.fill.fore_color.rgb = self.color_earth
        title_bar.line.fill.background()
        
        # Numéro du principe
        number_box = shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(1.5), Inches(0.9))
        number_frame = number_box.text_frame
        number_frame.text = f"#{number}"
        number_para = number_frame.paragraphs[0]
        number_para.font.size = Pt(48)
        number_para.font.bold = True
        number_para.font.color.rgb = RGBColor(255, 255, 255)
        
        # Titre du principe
        title_box = shapes.add_textbox(Inches(2.2), Inches(0.25), Inches(7.3), Inches(0.7))
        title_frame = title_box.text_frame
        title_frame.text = title
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(28)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(255, 255, 255)
        
        # Définition
        def_box = shapes.add_shape(1, Inches(0.8), Inches(1.5), Inches(8.4), Inches(1.2))
        def_box.fill.solid()
        def_box.fill.fore_color.rgb = RGBColor(236, 240, 241)
        def_box.line.color.rgb = self.color_primary
        def_box.line.width = Pt(2)
        
        def_text = shapes.add_textbox(Inches(1), Inches(1.6), Inches(8), Inches(1))
        def_frame = def_text.text_frame
        def_frame.text = definition
        def_frame.word_wrap = True
        def_para = def_frame.paragraphs[0]
        def_para.font.size = Pt(16)
        def_para.font.italic = True
        def_para.font.color.rgb = self.color_secondary
        
        # Détails
        details_box = shapes.add_textbox(Inches(0.8), Inches(3), Inches(8.4), Inches(3))
        details_frame = details_box.text_frame
        details_frame.word_wrap = True
        
        for i, detail in enumerate(details):
            if i > 0:
                details_frame.add_paragraph()
            p = details_frame.paragraphs[i]
            p.text = f"• {detail}"
            p.font.size = Pt(16)
            p.font.color.rgb = self.color_secondary
            p.space_before = Pt(8)
        
        # Exemple si présent
        if example:
            example_box = shapes.add_textbox(Inches(0.8), Inches(6.2), Inches(8.4), Inches(1))
            example_frame = example_box.text_frame
            example_frame.text = f"💡 Exemple : {example}"
            example_para = example_frame.paragraphs[0]
            example_para.font.size = Pt(14)
            example_para.font.color.rgb = self.color_accent
            
    def create_summary_slide(self):
        """Diapositive de synthèse"""
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        shapes = slide.shapes
        
        # Fond
        background = shapes.add_shape(1, 0, 0, self.prs.slide_width, self.prs.slide_height)
        background.fill.solid()
        background.fill.fore_color.rgb = RGBColor(236, 240, 241)
        background.line.fill.background()
        
        # Titre
        title_box = shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(1))
        title_frame = title_box.text_frame
        title_frame.text = "SYNTHÈSE DES PRINCIPES"
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(36)
        title_para.font.bold = True
        title_para.font.color.rgb = self.color_primary
        title_para.alignment = PP_ALIGN.CENTER
        
        # Résumé
        summary_items = [
            "Superposition : Les couches les plus anciennes sont en bas",
            "Continuité : Les couches s'étendent latéralement",
            "Horizontalité : Les couches se déposent horizontalement",
            "Recoupement : Une structure qui en recoupe une autre est plus récente",
            "Inclusion : Les fragments inclus sont plus anciens",
            "Succession faunique : Les fossiles permettent de dater les couches",
            "Actualisme : Le présent est la clé du passé"
        ]
        
        y_position = 2
        for i, item in enumerate(summary_items):
            # Puce colorée
            bullet = shapes.add_shape(1, Inches(1.2), Inches(y_position), Inches(0.15), Inches(0.15))
            bullet.fill.solid()
            bullet.fill.fore_color.rgb = self.color_accent
            bullet.line.fill.background()
            
            # Texte
            text_box = shapes.add_textbox(Inches(1.5), Inches(y_position - 0.05), Inches(7), Inches(0.4))
            text_frame = text_box.text_frame
            text_frame.text = item
            text_para = text_frame.paragraphs[0]
            text_para.font.size = Pt(16)
            text_para.font.color.rgb = self.color_secondary
            
            y_position += 0.6
            
    def generate_presentation(self):
        """Génère la présentation complète"""
        
        # Diapositive 1 : Titre
        self.create_title_slide()
        
        # Diapositive 2 : Introduction
        self.create_content_slide(
            "INTRODUCTION À LA STRATIGRAPHIE",
            [
                "📚 La stratigraphie est la science qui étudie les couches géologiques (strates)",
                "🕰️ Elle permet de reconstituer l'histoire de la Terre",
                "🔍 Elle repose sur des principes fondamentaux établis depuis le XVIIe siècle",
                "🌍 Ces principes sont essentiels pour comprendre la chronologie des événements géologiques",
                "⚡ Ils sont utilisés en géologie, paléontologie et archéologie"
            ]
        )
        
        # Diapositive 3 : Principe de Superposition
        self.create_principle_slide(
            1,
            "PRINCIPE DE SUPERPOSITION",
            "Dans une série de couches sédimentaires non déformées, les couches les plus anciennes sont à la base et les plus récentes au sommet.",
            [
                "Énoncé par Nicolas Sténon en 1669",
                "Valable uniquement pour les roches sédimentaires non perturbées",
                "Permet d'établir une chronologie relative des dépôts",
                "Ne s'applique pas si les couches ont été renversées par des mouvements tectoniques"
            ],
            "Dans une falaise, la couche de calcaire en bas est plus ancienne que le grès au-dessus"
        )
        
        # Diapositive 4 : Principe de Continuité
        self.create_principle_slide(
            2,
            "PRINCIPE DE CONTINUITÉ LATÉRALE",
            "Une couche sédimentaire a le même âge sur toute son étendue horizontale.",
            [
                "Les sédiments se déposent en couches continues",
                "Une même couche peut s'étendre sur de grandes distances",
                "Les interruptions sont dues à l'érosion ou à des obstacles",
                "Permet de corréler des couches entre différents sites"
            ],
            "Une couche de calcaire visible sur deux falaises séparées par une vallée a le même âge"
        )
        
        # Diapositive 5 : Principe d'Horizontalité
        self.create_principle_slide(
            3,
            "PRINCIPE D'HORIZONTALITÉ ORIGINELLE",
            "Les couches sédimentaires se déposent initialement de manière horizontale ou sub-horizontale.",
            [
                "Les sédiments se déposent sous l'effet de la gravité",
                "Toute inclinaison observée est postérieure au dépôt",
                "Indique des déformations tectoniques ultérieures",
                "Permet d'identifier les mouvements de l'écorce terrestre"
            ],
            "Des couches inclinées à 45° ont été basculées après leur formation"
        )
        
        # Diapositive 6 : Principe de Recoupement
        self.create_principle_slide(
            4,
            "PRINCIPE DE RECOUPEMENT",
            "Une structure géologique qui en recoupe une autre est plus récente que celle qu'elle recoupe.",
            [
                "S'applique aux failles, aux intrusions magmatiques, aux filons",
                "La structure recoupante est forcément postérieure",
                "Permet de dater relativement les événements tectoniques",
                "Essentiel pour reconstituer l'histoire géologique complexe"
            ],
            "Une faille qui traverse plusieurs couches est plus récente que ces couches"
        )
        
        # Diapositive 7 : Principe d'Inclusion
        self.create_principle_slide(
            5,
            "PRINCIPE D'INCLUSION (OU DES FRAGMENTS)",
            "Les fragments de roche inclus dans une autre roche sont plus anciens que la roche qui les contient.",
            [
                "Les fragments doivent exister avant d'être incorporés",
                "S'applique aux galets dans un conglomérat",
                "Valable pour les xénolithes dans les roches magmatiques",
                "Permet d'établir des relations chronologiques"
            ],
            "Des galets de granite dans un grès sont plus anciens que le grès"
        )
        
        # Diapositive 8 : Principe de Succession Faunique
        self.create_principle_slide(
            6,
            "PRINCIPE DE SUCCESSION FAUNIQUE",
            "Les couches géologiques contiennent des assemblages de fossiles qui se succèdent dans un ordre déterminé et caractéristique.",
            [
                "Établi par William Smith au début du XIXe siècle",
                "Chaque période géologique a ses fossiles caractéristiques",
                "Permet la datation relative des couches (biostratigraphie)",
                "Les fossiles stratigraphiques sont des marqueurs temporels",
                "Fondamental pour établir l'échelle des temps géologiques"
            ],
            "Les trilobites caractérisent le Paléozoïque, les ammonites le Mésozoïque"
        )
        
        # Diapositive 9 : Principe d'Actualisme
        self.create_principle_slide(
            7,
            "PRINCIPE D'ACTUALISME (OU D'UNIFORMITARISME)",
            "Les processus géologiques actuels sont les mêmes que ceux qui ont agi dans le passé : le présent est la clé du passé.",
            [
                "Formulé par James Hutton et Charles Lyell",
                "Les lois physiques et chimiques sont constantes dans le temps",
                "Permet d'interpréter les roches anciennes par analogie avec l'actuel",
                "Les processus peuvent avoir des intensités variables",
                "Base de la géologie moderne"
            ],
            "Les rides de sable fossiles se sont formées comme les rides actuelles sur les plages"
        )
        
        # Diapositive 10 : Applications
        self.create_content_slide(
            "APPLICATIONS DES PRINCIPES STRATIGRAPHIQUES",
            [
                "🔬 Reconstitution de l'histoire géologique d'une région",
                "🛢️ Exploration pétrolière et minière",
                "🏛️ Datation des sites archéologiques",
                "🌋 Étude des risques géologiques (séismes, volcans)",
                "💧 Gestion des ressources en eau souterraine",
                "🏗️ Génie civil et construction",
                "🦴 Paléontologie et évolution des espèces"
            ]
        )
        
        # Diapositive 11 : Synthèse
        self.create_summary_slide()
        
        # Diapositive 12 : Conclusion
        slide = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        shapes = slide.shapes
        
        background = shapes.add_shape(1, 0, 0, self.prs.slide_width, self.prs.slide_height)
        background.fill.solid()
        background.fill.fore_color.rgb = self.color_primary
        background.line.fill.background()
        
        title_box = shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1))
        title_frame = title_box.text_frame
        title_frame.text = "MERCI DE VOTRE ATTENTION"
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(44)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(255, 255, 255)
        title_para.alignment = PP_ALIGN.CENTER
        
        subtitle_box = shapes.add_textbox(Inches(1), Inches(4), Inches(8), Inches(1))
        subtitle_frame = subtitle_box.text_frame
        subtitle_frame.text = "Questions ?"
        subtitle_para = subtitle_frame.paragraphs[0]
        subtitle_para.font.size = Pt(32)
        subtitle_para.font.color.rgb = RGBColor(255, 255, 255)
        subtitle_para.alignment = PP_ALIGN.CENTER
        
    def save(self, filename="Principes_Stratigraphiques.pptx"):
        """Sauvegarde la présentation"""
        self.prs.save(filename)
        print(f"✅ Présentation sauvegardée : {filename}")
        return filename


def main():
    """Fonction principale"""
    print("🎓 Génération de la présentation sur les principes stratigraphiques...")
    print()
    
    presentation = PresentationStratigraphie()
    presentation.generate_presentation()
    filename = presentation.save()
    
    print()
    print("📊 Contenu de la présentation :")
    print("   • Diapositive 1 : Page de titre")
    print("   • Diapositive 2 : Introduction à la stratigraphie")
    print("   • Diapositive 3 : Principe de Superposition")
    print("   • Diapositive 4 : Principe de Continuité latérale")
    print("   • Diapositive 5 : Principe d'Horizontalité originelle")
    print("   • Diapositive 6 : Principe de Recoupement")
    print("   • Diapositive 7 : Principe d'Inclusion")
    print("   • Diapositive 8 : Principe de Succession faunique")
    print("   • Diapositive 9 : Principe d'Actualisme")
    print("   • Diapositive 10 : Applications pratiques")
    print("   • Diapositive 11 : Synthèse")
    print("   • Diapositive 12 : Conclusion")
    print()
    print(f"✨ Présentation prête à être utilisée : {filename}")


if __name__ == "__main__":
    main()
