#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script pour créer une présentation PowerPoint professionnelle
sur la plateforme intelligente de création et d'optimisation de CV
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def create_presentation():
    """Crée la présentation PowerPoint complète"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Couleurs du thème (moderne et professionnel)
    PRIMARY_COLOR = RGBColor(41, 128, 185)  # Bleu professionnel
    SECONDARY_COLOR = RGBColor(52, 73, 94)  # Gris foncé
    ACCENT_COLOR = RGBColor(46, 204, 113)   # Vert
    LIGHT_BG = RGBColor(236, 240, 241)      # Fond clair

    # ===== DIAPOSITIVE 1: TITRE ET INTRODUCTION =====
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout

    # Fond dégradé simulé avec rectangles
    background = slide1.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    background.fill.solid()
    background.fill.fore_color.rgb = RGBColor(245, 247, 250)
    background.line.fill.background()

    # Bande de couleur en haut
    header_band = slide1.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.5)
    )
    header_band.fill.solid()
    header_band.fill.fore_color.rgb = PRIMARY_COLOR
    header_band.line.fill.background()

    # Titre principal
    title_box = slide1.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "Plateforme Intelligente de\nCréation et Optimisation de CV"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(38)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER

    # Sous-titre
    subtitle_box = slide1.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "Votre CV parfait, automatiquement adapté à chaque opportunité"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(24)
    subtitle_para.font.color.rgb = SECONDARY_COLOR
    subtitle_para.alignment = PP_ALIGN.CENTER

    # Icône symbolique (cercle avec check)
    icon_circle = slide1.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(4.25), Inches(3.8), Inches(1.5), Inches(1.5)
    )
    icon_circle.fill.solid()
    icon_circle.fill.fore_color.rgb = ACCENT_COLOR
    icon_circle.line.color.rgb = ACCENT_COLOR

    # Check mark dans le cercle
    check_text = slide1.shapes.add_textbox(Inches(4.5), Inches(4), Inches(1), Inches(1))
    check_frame = check_text.text_frame
    check_frame.text = "✓"
    check_para = check_frame.paragraphs[0]
    check_para.font.size = Pt(60)
    check_para.font.color.rgb = RGBColor(255, 255, 255)
    check_para.alignment = PP_ALIGN.CENTER

    # Date/info bas de page
    footer_box = slide1.shapes.add_textbox(Inches(0.5), Inches(6.8), Inches(9), Inches(0.5))
    footer_frame = footer_box.text_frame
    footer_frame.text = "Projet innovant • Intelligence Artificielle • 2025"
    footer_para = footer_frame.paragraphs[0]
    footer_para.font.size = Pt(12)
    footer_para.font.color.rgb = SECONDARY_COLOR
    footer_para.alignment = PP_ALIGN.CENTER

    # ===== DIAPOSITIVE 2: PRÉSENTATION GÉNÉRALE - PROBLÈME =====
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg2 = slide2.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg2.fill.solid()
    bg2.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg2.line.fill.background()

    # En-tête
    header2 = slide2.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header2.fill.solid()
    header2.fill.fore_color.rgb = PRIMARY_COLOR
    header2.line.fill.background()

    title2_box = slide2.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title2_frame = title2_box.text_frame
    title2_frame.text = "Le Problème"
    title2_para = title2_frame.paragraphs[0]
    title2_para.font.size = Pt(32)
    title2_para.font.bold = True
    title2_para.font.color.rgb = RGBColor(255, 255, 255)

    # Contenu - 3 points problèmes
    problems = [
        ("🎯", "Inadéquation", "Les CV ne sont pas adaptés aux exigences spécifiques de chaque poste"),
        ("⏱️", "Temps perdu", "Les candidats passent des heures à reformater leur CV pour chaque candidature"),
        ("❌", "Taux de rejet élevé", "80% des CV sont éliminés par les systèmes ATS sans être lus par un humain")
    ]

    y_pos = 1.5
    for emoji, title, desc in problems:
        # Emoji
        emoji_box = slide2.shapes.add_textbox(Inches(1), y_pos, Inches(0.8), Inches(0.5))
        emoji_frame = emoji_box.text_frame
        emoji_frame.text = emoji
        emoji_para = emoji_frame.paragraphs[0]
        emoji_para.font.size = Pt(40)

        # Titre du problème
        prob_title_box = slide2.shapes.add_textbox(Inches(2), y_pos, Inches(7.5), Inches(0.4))
        prob_title_frame = prob_title_box.text_frame
        prob_title_frame.text = title
        prob_title_para = prob_title_frame.paragraphs[0]
        prob_title_para.font.size = Pt(22)
        prob_title_para.font.bold = True
        prob_title_para.font.color.rgb = SECONDARY_COLOR

        # Description
        prob_desc_box = slide2.shapes.add_textbox(Inches(2), y_pos + Inches(0.4), Inches(7.5), Inches(0.6))
        prob_desc_frame = prob_desc_box.text_frame
        prob_desc_frame.text = desc
        prob_desc_frame.word_wrap = True
        prob_desc_para = prob_desc_frame.paragraphs[0]
        prob_desc_para.font.size = Pt(16)
        prob_desc_para.font.color.rgb = RGBColor(100, 100, 100)

        y_pos += Inches(1.5)

    # ===== DIAPOSITIVE 3: LA SOLUTION =====
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg3 = slide3.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg3.fill.solid()
    bg3.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg3.line.fill.background()

    # En-tête
    header3 = slide3.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header3.fill.solid()
    header3.fill.fore_color.rgb = ACCENT_COLOR
    header3.line.fill.background()

    title3_box = slide3.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title3_frame = title3_box.text_frame
    title3_frame.text = "Notre Solution"
    title3_para = title3_frame.paragraphs[0]
    title3_para.font.size = Pt(32)
    title3_para.font.bold = True
    title3_para.font.color.rgb = RGBColor(255, 255, 255)

    # Description de la solution
    solution_box = slide3.shapes.add_textbox(Inches(1), Inches(1.2), Inches(8), Inches(1.2))
    solution_frame = solution_box.text_frame
    solution_frame.text = "Une plateforme intelligente qui génère automatiquement des CV optimisés et personnalisés pour chaque opportunité professionnelle"
    solution_frame.word_wrap = True
    solution_para = solution_frame.paragraphs[0]
    solution_para.font.size = Pt(20)
    solution_para.font.color.rgb = SECONDARY_COLOR
    solution_para.alignment = PP_ALIGN.CENTER

    # Fonctionnalités clés
    features = [
        ("📝", "Saisie unique", "Entrez vos informations une seule fois"),
        ("🤖", "IA adaptative", "Adaptation automatique selon l'entreprise et le poste"),
        ("🎨", "Design professionnel", "Modèles modernes et conformes aux standards ATS"),
        ("⚡", "Gain de temps", "Création en quelques secondes au lieu d'heures")
    ]

    x_start = 0.8
    y_start = 2.8
    box_width = 2

    for i, (emoji, title, desc) in enumerate(features):
        x_pos = x_start + (i % 2) * (box_width + 0.5) * Inches(1)
        y_pos = y_start + (i // 2) * 2 * Inches(1)

        # Boîte de fonctionnalité
        feature_box = slide3.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x_pos), Inches(y_pos),
            Inches(box_width), Inches(1.5)
        )
        feature_box.fill.solid()
        feature_box.fill.fore_color.rgb = LIGHT_BG
        feature_box.line.color.rgb = PRIMARY_COLOR
        feature_box.line.width = Pt(2)

        # Emoji
        emoji_box = slide3.shapes.add_textbox(
            Inches(x_pos + 0.1), Inches(y_pos + 0.1),
            Inches(box_width - 0.2), Inches(0.4)
        )
        emoji_frame = emoji_box.text_frame
        emoji_frame.text = emoji
        emoji_para = emoji_frame.paragraphs[0]
        emoji_para.font.size = Pt(32)
        emoji_para.alignment = PP_ALIGN.CENTER

        # Titre
        title_box = slide3.shapes.add_textbox(
            Inches(x_pos + 0.1), Inches(y_pos + 0.5),
            Inches(box_width - 0.2), Inches(0.3)
        )
        title_frame = title_box.text_frame
        title_frame.text = title
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(16)
        title_para.font.bold = True
        title_para.font.color.rgb = SECONDARY_COLOR
        title_para.alignment = PP_ALIGN.CENTER

        # Description
        desc_box = slide3.shapes.add_textbox(
            Inches(x_pos + 0.1), Inches(y_pos + 0.85),
            Inches(box_width - 0.2), Inches(0.5)
        )
        desc_frame = desc_box.text_frame
        desc_frame.text = desc
        desc_frame.word_wrap = True
        desc_para = desc_frame.paragraphs[0]
        desc_para.font.size = Pt(12)
        desc_para.font.color.rgb = RGBColor(100, 100, 100)
        desc_para.alignment = PP_ALIGN.CENTER

    # ===== DIAPOSITIVE 4: CIBLE ET OBJECTIF =====
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg4 = slide4.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg4.fill.solid()
    bg4.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg4.line.fill.background()

    # En-tête
    header4 = slide4.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header4.fill.solid()
    header4.fill.fore_color.rgb = PRIMARY_COLOR
    header4.line.fill.background()

    title4_box = slide4.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title4_frame = title4_box.text_frame
    title4_frame.text = "Cible & Objectifs"
    title4_para = title4_frame.paragraphs[0]
    title4_para.font.size = Pt(32)
    title4_para.font.bold = True
    title4_para.font.color.rgb = RGBColor(255, 255, 255)

    # Section cible
    target_title = slide4.shapes.add_textbox(Inches(1), Inches(1.3), Inches(3.5), Inches(0.4))
    target_title_frame = target_title.text_frame
    target_title_frame.text = "🎯 Cible principale"
    target_title_para = target_title_frame.paragraphs[0]
    target_title_para.font.size = Pt(22)
    target_title_para.font.bold = True
    target_title_para.font.color.rgb = PRIMARY_COLOR

    targets = [
        "• Jeunes diplômés en recherche d'emploi",
        "• Professionnels en reconversion",
        "• Cadres en recherche d'opportunités",
        "• Freelances et consultants"
    ]

    y_pos = 1.8
    for target in targets:
        target_box = slide4.shapes.add_textbox(Inches(1.2), Inches(y_pos), Inches(3.3), Inches(0.3))
        target_frame = target_box.text_frame
        target_frame.text = target
        target_para = target_frame.paragraphs[0]
        target_para.font.size = Pt(14)
        target_para.font.color.rgb = SECONDARY_COLOR
        y_pos += 0.35

    # Section objectifs
    obj_title = slide4.shapes.add_textbox(Inches(5.5), Inches(1.3), Inches(3.5), Inches(0.4))
    obj_title_frame = obj_title.text_frame
    obj_title_frame.text = "🚀 Objectifs"
    obj_title_para = obj_title_frame.paragraphs[0]
    obj_title_para.font.size = Pt(22)
    obj_title_para.font.bold = True
    obj_title_para.font.color.rgb = ACCENT_COLOR

    objectives = [
        "• Augmenter le taux de sélection de 50%",
        "• Réduire le temps de création de 90%",
        "• 10,000 utilisateurs la première année",
        "• Devenir leader du marché francophone"
    ]

    y_pos = 1.8
    for obj in objectives:
        obj_box = slide4.shapes.add_textbox(Inches(5.7), Inches(y_pos), Inches(3.3), Inches(0.3))
        obj_frame = obj_box.text_frame
        obj_frame.text = obj
        obj_para = obj_frame.paragraphs[0]
        obj_para.font.size = Pt(14)
        obj_para.font.color.rgb = SECONDARY_COLOR
        y_pos += 0.35

    # Chiffres clés en bas
    metrics_bg = slide4.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(1), Inches(4.5), Inches(8), Inches(2.3)
    )
    metrics_bg.fill.solid()
    metrics_bg.fill.fore_color.rgb = LIGHT_BG
    metrics_bg.line.fill.background()

    metrics_title = slide4.shapes.add_textbox(Inches(1), Inches(4.6), Inches(8), Inches(0.4))
    metrics_title_frame = metrics_title.text_frame
    metrics_title_frame.text = "Marché & Opportunité"
    metrics_title_para = metrics_title_frame.paragraphs[0]
    metrics_title_para.font.size = Pt(20)
    metrics_title_para.font.bold = True
    metrics_title_para.font.color.rgb = SECONDARY_COLOR
    metrics_title_para.alignment = PP_ALIGN.CENTER

    metrics = [
        ("2.5M", "Demandeurs d'emploi\nen France"),
        ("65%", "Utilisent des CV\ngénériques"),
        ("€15/mois", "Prix d'abonnement\nmoyen")
    ]

    x_start = 1.5
    for i, (number, label) in enumerate(metrics):
        x_pos = x_start + i * 2.5

        num_box = slide4.shapes.add_textbox(Inches(x_pos), Inches(5.2), Inches(2), Inches(0.5))
        num_frame = num_box.text_frame
        num_frame.text = number
        num_para = num_frame.paragraphs[0]
        num_para.font.size = Pt(32)
        num_para.font.bold = True
        num_para.font.color.rgb = PRIMARY_COLOR
        num_para.alignment = PP_ALIGN.CENTER

        label_box = slide4.shapes.add_textbox(Inches(x_pos), Inches(5.7), Inches(2), Inches(0.8))
        label_frame = label_box.text_frame
        label_frame.text = label
        label_frame.word_wrap = True
        label_para = label_frame.paragraphs[0]
        label_para.font.size = Pt(12)
        label_para.font.color.rgb = SECONDARY_COLOR
        label_para.alignment = PP_ALIGN.CENTER

    # ===== DIAPOSITIVE 5: BUSINESS MODEL CANVAS =====
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg5 = slide5.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg5.fill.solid()
    bg5.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg5.line.fill.background()

    # En-tête
    header5 = slide5.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header5.fill.solid()
    header5.fill.fore_color.rgb = PRIMARY_COLOR
    header5.line.fill.background()

    title5_box = slide5.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title5_frame = title5_box.text_frame
    title5_frame.text = "Business Model Canvas"
    title5_para = title5_frame.paragraphs[0]
    title5_para.font.size = Pt(32)
    title5_para.font.bold = True
    title5_para.font.color.rgb = RGBColor(255, 255, 255)

    # Définition des blocs du BMC avec leurs couleurs
    bmc_blocks = [
        # Row 1 (top)
        {
            "title": "Partenaires Clés",
            "content": "• Plateformes emploi\n• Entreprises RH\n• Organismes formation\n• API LinkedIn",
            "x": 0.3, "y": 1.0, "w": 1.8, "h": 2.5,
            "color": RGBColor(231, 76, 60)
        },
        {
            "title": "Activités Clés",
            "content": "• Développement IA\n• Analyse offres\n• Design templates\n• Support client",
            "x": 2.2, "y": 1.0, "w": 1.8, "h": 1.2,
            "color": RGBColor(230, 126, 34)
        },
        {
            "title": "Proposition de Valeur",
            "content": "CV personnalisés\nautomatiquement\nOptimisation ATS\nGain de temps 90%",
            "x": 4.1, "y": 1.0, "w": 2.0, "h": 2.5,
            "color": RGBColor(46, 204, 113)
        },
        {
            "title": "Relations Clients",
            "content": "• Support 24/7\n• Communauté\n• Coaching inclus\n• Feedback IA",
            "x": 6.2, "y": 1.0, "w": 1.8, "h": 1.2,
            "color": RGBColor(52, 152, 219)
        },
        {
            "title": "Segments Clients",
            "content": "• Jeunes diplômés\n• Professionnels actifs\n• Freelances\n• Reconversions",
            "x": 8.1, "y": 1.0, "w": 1.6, "h": 2.5,
            "color": RGBColor(155, 89, 182)
        },
        # Row 2 (middle)
        {
            "title": "Ressources Clés",
            "content": "• Équipe tech\n• Base données\n• Algorithmes IA\n• Templates CV",
            "x": 2.2, "y": 2.3, "w": 1.8, "h": 1.2,
            "color": RGBColor(230, 126, 34)
        },
        {
            "title": "Canaux",
            "content": "• Site web\n• App mobile\n• Réseaux sociaux\n• Partenaires\n• SEO/SEM",
            "x": 6.2, "y": 2.3, "w": 1.8, "h": 1.2,
            "color": RGBColor(52, 152, 219)
        },
        # Row 3 (bottom)
        {
            "title": "Structure des Coûts",
            "content": "• Développement & hébergement cloud\n• Marketing & acquisition clients\n• Équipe & salaires\n• IA & APIs externes",
            "x": 0.3, "y": 3.6, "w": 4.8, "h": 1.3,
            "color": RGBColor(149, 165, 166)
        },
        {
            "title": "Sources de Revenus",
            "content": "• Freemium : gratuit + premium 15€/mois\n• Abonnements entreprises B2B\n• Services coaching personnalisé\n• API pour partenaires",
            "x": 5.2, "y": 3.6, "w": 4.5, "h": 1.3,
            "color": RGBColor(39, 174, 96)
        }
    ]

    # Créer chaque bloc du BMC
    for block in bmc_blocks:
        # Rectangle du bloc
        box = slide5.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(block["x"]), Inches(block["y"]),
            Inches(block["w"]), Inches(block["h"])
        )
        box.fill.solid()
        box.fill.fore_color.rgb = block["color"]
        box.line.color.rgb = RGBColor(0, 0, 0)
        box.line.width = Pt(1)

        # Titre du bloc
        title_height = 0.25
        title_box = slide5.shapes.add_textbox(
            Inches(block["x"] + 0.05), Inches(block["y"] + 0.05),
            Inches(block["w"] - 0.1), Inches(title_height)
        )
        title_frame = title_box.text_frame
        title_frame.text = block["title"]
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(11)
        title_para.font.bold = True
        title_para.font.color.rgb = RGBColor(255, 255, 255)
        title_para.alignment = PP_ALIGN.CENTER

        # Contenu du bloc
        content_box = slide5.shapes.add_textbox(
            Inches(block["x"] + 0.08), Inches(block["y"] + 0.32),
            Inches(block["w"] - 0.16), Inches(block["h"] - 0.37)
        )
        content_frame = content_box.text_frame
        content_frame.text = block["content"]
        content_frame.word_wrap = True
        content_para = content_frame.paragraphs[0]
        content_para.font.size = Pt(9)
        content_para.font.color.rgb = RGBColor(255, 255, 255)
        content_para.line_spacing = 1.1

    # Légende en bas
    legend_box = slide5.shapes.add_textbox(Inches(0.3), Inches(5.0), Inches(9.4), Inches(0.3))
    legend_frame = legend_box.text_frame
    legend_frame.text = "Business Model Canvas - Vue d'ensemble du modèle économique"
    legend_para = legend_frame.paragraphs[0]
    legend_para.font.size = Pt(10)
    legend_para.font.italic = True
    legend_para.font.color.rgb = RGBColor(100, 100, 100)
    legend_para.alignment = PP_ALIGN.CENTER

    # ===== DIAPOSITIVE 6: EXPLICATION BMC - PARTIE 1 =====
    slide6 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg6 = slide6.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg6.fill.solid()
    bg6.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg6.line.fill.background()

    # En-tête
    header6 = slide6.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header6.fill.solid()
    header6.fill.fore_color.rgb = SECONDARY_COLOR
    header6.line.fill.background()

    title6_box = slide6.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title6_frame = title6_box.text_frame
    title6_frame.text = "Explication du Business Model (1/2)"
    title6_para = title6_frame.paragraphs[0]
    title6_para.font.size = Pt(28)
    title6_para.font.bold = True
    title6_para.font.color.rgb = RGBColor(255, 255, 255)

    # Sections explicatives
    explanations_1 = [
        {
            "title": "💼 Proposition de Valeur",
            "text": "Notre plateforme génère des CV personnalisés en quelques secondes, optimisés pour passer les systèmes ATS. Chaque CV est adapté automatiquement selon l'entreprise et le poste ciblé, augmentant vos chances d'être retenu.",
            "color": RGBColor(46, 204, 113)
        },
        {
            "title": "👥 Segments de Clients",
            "text": "Nous ciblons les jeunes diplômés (20-30 ans), les professionnels en reconversion, les freelances et les cadres. Ces profils postulent régulièrement et ont besoin d'adapter leur CV fréquemment.",
            "color": RGBColor(155, 89, 182)
        },
        {
            "title": "📢 Canaux de Distribution",
            "text": "Distribution multicanale : site web responsive, application mobile iOS/Android, présence sur réseaux sociaux (LinkedIn, Twitter), partenariats avec organismes de formation, et stratégie SEO/SEM agressive.",
            "color": RGBColor(52, 152, 219)
        }
    ]

    y_pos = 1.2
    for exp in explanations_1:
        # Barre de couleur à gauche
        bar = slide6.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(y_pos), Inches(0.15), Inches(1.3)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = exp["color"]
        bar.line.fill.background()

        # Titre
        exp_title_box = slide6.shapes.add_textbox(Inches(0.8), Inches(y_pos), Inches(8.7), Inches(0.35))
        exp_title_frame = exp_title_box.text_frame
        exp_title_frame.text = exp["title"]
        exp_title_para = exp_title_frame.paragraphs[0]
        exp_title_para.font.size = Pt(18)
        exp_title_para.font.bold = True
        exp_title_para.font.color.rgb = exp["color"]

        # Texte explicatif
        exp_text_box = slide6.shapes.add_textbox(Inches(0.8), Inches(y_pos + 0.4), Inches(8.7), Inches(0.85))
        exp_text_frame = exp_text_box.text_frame
        exp_text_frame.text = exp["text"]
        exp_text_frame.word_wrap = True
        exp_text_para = exp_text_frame.paragraphs[0]
        exp_text_para.font.size = Pt(13)
        exp_text_para.font.color.rgb = SECONDARY_COLOR
        exp_text_para.line_spacing = 1.2

        y_pos += 1.6

    # ===== DIAPOSITIVE 7: EXPLICATION BMC - PARTIE 2 =====
    slide7 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg7 = slide7.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg7.fill.solid()
    bg7.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg7.line.fill.background()

    # En-tête
    header7 = slide7.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header7.fill.solid()
    header7.fill.fore_color.rgb = SECONDARY_COLOR
    header7.line.fill.background()

    title7_box = slide7.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title7_frame = title7_box.text_frame
    title7_frame.text = "Explication du Business Model (2/2)"
    title7_para = title7_frame.paragraphs[0]
    title7_para.font.size = Pt(28)
    title7_para.font.bold = True
    title7_para.font.color.rgb = RGBColor(255, 255, 255)

    # Sections explicatives
    explanations_2 = [
        {
            "title": "💰 Sources de Revenus",
            "text": "Modèle Freemium : version gratuite limitée + Premium à 15€/mois (CV illimités, templates exclusifs). Offres entreprises B2B (50-500€/mois). Services de coaching personnalisé (100€/session). API payante pour intégration partenaires.",
            "color": RGBColor(39, 174, 96)
        },
        {
            "title": "💸 Structure des Coûts",
            "text": "Principaux coûts : développement logiciel et hébergement cloud (40%), acquisition clients via marketing digital (30%), salaires équipe technique et support (25%), coûts API externes et IA (5%).",
            "color": RGBColor(149, 165, 166)
        },
        {
            "title": "🤝 Partenaires Clés & Ressources",
            "text": "Partenariats stratégiques avec Indeed, LinkedIn, Welcome to the Jungle, organismes de formation (Pôle Emploi, AFPA). Ressources essentielles : équipe dev/data science, infrastructure cloud scalable, base de données d'offres d'emploi, algorithmes d'IA propriétaires.",
            "color": RGBColor(230, 126, 34)
        }
    ]

    y_pos = 1.2
    for exp in explanations_2:
        # Barre de couleur à gauche
        bar = slide7.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(y_pos), Inches(0.15), Inches(1.3)
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = exp["color"]
        bar.line.fill.background()

        # Titre
        exp_title_box = slide7.shapes.add_textbox(Inches(0.8), Inches(y_pos), Inches(8.7), Inches(0.35))
        exp_title_frame = exp_title_box.text_frame
        exp_title_frame.text = exp["title"]
        exp_title_para = exp_title_frame.paragraphs[0]
        exp_title_para.font.size = Pt(18)
        exp_title_para.font.bold = True
        exp_title_para.font.color.rgb = exp["color"]

        # Texte explicatif
        exp_text_box = slide7.shapes.add_textbox(Inches(0.8), Inches(y_pos + 0.4), Inches(8.7), Inches(0.85))
        exp_text_frame = exp_text_box.text_frame
        exp_text_frame.text = exp["text"]
        exp_text_frame.word_wrap = True
        exp_text_para = exp_text_frame.paragraphs[0]
        exp_text_para.font.size = Pt(13)
        exp_text_para.font.color.rgb = SECONDARY_COLOR
        exp_text_para.line_spacing = 1.2

        y_pos += 1.6

    # ===== DIAPOSITIVE 8: COMMENT ÇA MARCHE =====
    slide8 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg8 = slide8.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg8.fill.solid()
    bg8.fill.fore_color.rgb = RGBColor(255, 255, 255)
    bg8.line.fill.background()

    # En-tête
    header8 = slide8.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.8))
    header8.fill.solid()
    header8.fill.fore_color.rgb = ACCENT_COLOR
    header8.line.fill.background()

    title8_box = slide8.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.5))
    title8_frame = title8_box.text_frame
    title8_frame.text = "Comment ça marche ?"
    title8_para = title8_frame.paragraphs[0]
    title8_para.font.size = Pt(32)
    title8_para.font.bold = True
    title8_para.font.color.rgb = RGBColor(255, 255, 255)

    # Processus en 4 étapes
    steps = [
        ("1", "Création de profil", "L'utilisateur saisit une seule fois toutes ses informations : formation, expériences, compétences, langues, certifications."),
        ("2", "Ciblage", "L'utilisateur entre le nom de l'entreprise et/ou le lien de l'offre d'emploi qu'il vise."),
        ("3", "Analyse IA", "Notre intelligence artificielle analyse l'offre, identifie les mots-clés, les compétences requises et le profil recherché."),
        ("4", "Génération", "Le CV est automatiquement généré, optimisé et personnalisé. Téléchargement en PDF, DOCX ou intégration directe.")
    ]

    step_colors = [
        RGBColor(52, 152, 219),
        RGBColor(155, 89, 182),
        RGBColor(230, 126, 34),
        ACCENT_COLOR
    ]

    x_positions = [0.5, 2.8, 5.1, 7.4]

    for i, (num, title, desc) in enumerate(steps):
        x = x_positions[i]

        # Cercle avec numéro
        circle = slide8.shapes.add_shape(
            MSO_SHAPE.OVAL, Inches(x + 0.6), Inches(1.5), Inches(0.8), Inches(0.8)
        )
        circle.fill.solid()
        circle.fill.fore_color.rgb = step_colors[i]
        circle.line.color.rgb = step_colors[i]

        num_box = slide8.shapes.add_textbox(Inches(x + 0.6), Inches(1.65), Inches(0.8), Inches(0.5))
        num_frame = num_box.text_frame
        num_frame.text = num
        num_para = num_frame.paragraphs[0]
        num_para.font.size = Pt(32)
        num_para.font.bold = True
        num_para.font.color.rgb = RGBColor(255, 255, 255)
        num_para.alignment = PP_ALIGN.CENTER

        # Flèche entre les étapes (sauf dernière)
        if i < len(steps) - 1:
            arrow = slide8.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, Inches(x + 1.8), Inches(1.8), Inches(0.7), Inches(0.3)
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = RGBColor(200, 200, 200)
            arrow.line.fill.background()

        # Titre de l'étape
        title_box = slide8.shapes.add_textbox(Inches(x), Inches(2.5), Inches(2), Inches(0.3))
        title_frame = title_box.text_frame
        title_frame.text = title
        title_frame.word_wrap = True
        title_para = title_frame.paragraphs[0]
        title_para.font.size = Pt(14)
        title_para.font.bold = True
        title_para.font.color.rgb = step_colors[i]
        title_para.alignment = PP_ALIGN.CENTER

        # Description
        desc_box = slide8.shapes.add_textbox(Inches(x), Inches(2.9), Inches(2), Inches(1.5))
        desc_frame = desc_box.text_frame
        desc_frame.text = desc
        desc_frame.word_wrap = True
        desc_para = desc_frame.paragraphs[0]
        desc_para.font.size = Pt(10)
        desc_para.font.color.rgb = SECONDARY_COLOR
        desc_para.alignment = PP_ALIGN.CENTER
        desc_para.line_spacing = 1.2

    # Résultat final
    result_box = slide8.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2), Inches(5.2), Inches(6), Inches(1.5)
    )
    result_box.fill.solid()
    result_box.fill.fore_color.rgb = LIGHT_BG
    result_box.line.color.rgb = PRIMARY_COLOR
    result_box.line.width = Pt(3)

    result_icon = slide8.shapes.add_textbox(Inches(2.2), Inches(5.4), Inches(5.6), Inches(0.4))
    result_icon_frame = result_icon.text_frame
    result_icon_frame.text = "✨ Résultat"
    result_icon_para = result_icon_frame.paragraphs[0]
    result_icon_para.font.size = Pt(24)
    result_icon_para.font.bold = True
    result_icon_para.font.color.rgb = PRIMARY_COLOR
    result_icon_para.alignment = PP_ALIGN.CENTER

    result_text = slide8.shapes.add_textbox(Inches(2.2), Inches(5.9), Inches(5.6), Inches(0.6))
    result_text_frame = result_text.text_frame
    result_text_frame.text = "Un CV professionnel, optimisé ATS, parfaitement adapté à l'offre\nPrêt en moins de 30 secondes !"
    result_text_frame.word_wrap = True
    result_text_para = result_text_frame.paragraphs[0]
    result_text_para.font.size = Pt(14)
    result_text_para.font.color.rgb = SECONDARY_COLOR
    result_text_para.alignment = PP_ALIGN.CENTER

    # ===== DIAPOSITIVE 9: CONCLUSION & VISION =====
    slide9 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond avec dégradé
    bg9 = slide9.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg9.fill.solid()
    bg9.fill.fore_color.rgb = RGBColor(245, 247, 250)
    bg9.line.fill.background()

    # Bande supérieure
    top_band = slide9.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.2)
    )
    top_band.fill.solid()
    top_band.fill.fore_color.rgb = PRIMARY_COLOR
    top_band.line.fill.background()

    title9_box = slide9.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(9), Inches(0.7))
    title9_frame = title9_box.text_frame
    title9_frame.text = "Conclusion & Vision"
    title9_para = title9_frame.paragraphs[0]
    title9_para.font.size = Pt(36)
    title9_para.font.bold = True
    title9_para.font.color.rgb = RGBColor(255, 255, 255)
    title9_para.alignment = PP_ALIGN.CENTER

    # Impact attendu
    impact_title = slide9.shapes.add_textbox(Inches(1), Inches(1.6), Inches(8), Inches(0.4))
    impact_title_frame = impact_title.text_frame
    impact_title_frame.text = "🎯 Impact Attendu"
    impact_title_para = impact_title_frame.paragraphs[0]
    impact_title_para.font.size = Pt(24)
    impact_title_para.font.bold = True
    impact_title_para.font.color.rgb = PRIMARY_COLOR
    impact_title_para.alignment = PP_ALIGN.CENTER

    impacts = [
        "Augmenter le taux de réponse des candidats de 50%",
        "Réduire de 90% le temps consacré à la création de CV",
        "Démocratiser l'accès à des CV professionnels de qualité",
        "Faciliter l'insertion professionnelle des jeunes et des reconversions"
    ]

    y_pos = 2.2
    for impact in impacts:
        bullet_box = slide9.shapes.add_textbox(Inches(1.5), Inches(y_pos), Inches(7), Inches(0.35))
        bullet_frame = bullet_box.text_frame
        bullet_frame.text = f"✓  {impact}"
        bullet_para = bullet_frame.paragraphs[0]
        bullet_para.font.size = Pt(15)
        bullet_para.font.color.rgb = SECONDARY_COLOR
        y_pos += 0.4

    # Prochaines étapes
    steps_title = slide9.shapes.add_textbox(Inches(1), Inches(4.0), Inches(8), Inches(0.4))
    steps_title_frame = steps_title.text_frame
    steps_title_frame.text = "🚀 Prochaines Étapes"
    steps_title_para = steps_title_frame.paragraphs[0]
    steps_title_para.font.size = Pt(24)
    steps_title_para.font.bold = True
    steps_title_para.font.color.rgb = ACCENT_COLOR
    steps_title_para.alignment = PP_ALIGN.CENTER

    next_steps = [
        ("Phase 1", "Développement MVP • 3 mois", PRIMARY_COLOR),
        ("Phase 2", "Lancement beta test • 500 utilisateurs", ACCENT_COLOR),
        ("Phase 3", "Lancement public • Marketing", RGBColor(230, 126, 34))
    ]

    x_start = 1.2
    for i, (phase, desc, color) in enumerate(next_steps):
        x = x_start + i * 2.6

        # Boîte de phase
        phase_box = slide9.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(4.6), Inches(2.3), Inches(1)
        )
        phase_box.fill.solid()
        phase_box.fill.fore_color.rgb = color
        phase_box.line.fill.background()

        # Titre phase
        phase_title_box = slide9.shapes.add_textbox(Inches(x + 0.1), Inches(4.7), Inches(2.1), Inches(0.3))
        phase_title_frame = phase_title_box.text_frame
        phase_title_frame.text = phase
        phase_title_para = phase_title_frame.paragraphs[0]
        phase_title_para.font.size = Pt(16)
        phase_title_para.font.bold = True
        phase_title_para.font.color.rgb = RGBColor(255, 255, 255)
        phase_title_para.alignment = PP_ALIGN.CENTER

        # Description phase
        phase_desc_box = slide9.shapes.add_textbox(Inches(x + 0.1), Inches(5.1), Inches(2.1), Inches(0.4))
        phase_desc_frame = phase_desc_box.text_frame
        phase_desc_frame.text = desc
        phase_desc_frame.word_wrap = True
        phase_desc_para = phase_desc_frame.paragraphs[0]
        phase_desc_para.font.size = Pt(11)
        phase_desc_para.font.color.rgb = RGBColor(255, 255, 255)
        phase_desc_para.alignment = PP_ALIGN.CENTER

    # Message final
    final_box = slide9.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(6), Inches(7), Inches(0.9)
    )
    final_box.fill.solid()
    final_box.fill.fore_color.rgb = SECONDARY_COLOR
    final_box.line.fill.background()

    final_text = slide9.shapes.add_textbox(Inches(1.7), Inches(6.15), Inches(6.6), Inches(0.6))
    final_text_frame = final_text.text_frame
    final_text_frame.text = "Révolutionnons ensemble la recherche d'emploi\nen mettant l'intelligence artificielle au service des candidats"
    final_text_frame.word_wrap = True
    final_text_para = final_text_frame.paragraphs[0]
    final_text_para.font.size = Pt(16)
    final_text_para.font.bold = True
    final_text_para.font.color.rgb = RGBColor(255, 255, 255)
    final_text_para.alignment = PP_ALIGN.CENTER
    final_text_para.line_spacing = 1.3

    # ===== DIAPOSITIVE 10: MERCI / CONTACT =====
    slide10 = prs.slides.add_slide(prs.slide_layouts[6])

    # Fond
    bg10 = slide10.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg10.fill.solid()
    bg10.fill.fore_color.rgb = PRIMARY_COLOR
    bg10.line.fill.background()

    # Message de remerciement
    thanks_box = slide10.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
    thanks_frame = thanks_box.text_frame
    thanks_frame.text = "Merci de votre attention !"
    thanks_para = thanks_frame.paragraphs[0]
    thanks_para.font.size = Pt(52)
    thanks_para.font.bold = True
    thanks_para.font.color.rgb = RGBColor(255, 255, 255)
    thanks_para.alignment = PP_ALIGN.CENTER

    # Sous-titre
    subtitle_thanks = slide10.shapes.add_textbox(Inches(1), Inches(3.5), Inches(8), Inches(0.8))
    subtitle_thanks_frame = subtitle_thanks.text_frame
    subtitle_thanks_frame.text = "Des questions ?\nN'hésitez pas à nous contacter"
    subtitle_thanks_para = subtitle_thanks_frame.paragraphs[0]
    subtitle_thanks_para.font.size = Pt(22)
    subtitle_thanks_para.font.color.rgb = RGBColor(255, 255, 255)
    subtitle_thanks_para.alignment = PP_ALIGN.CENTER
    subtitle_thanks_para.line_spacing = 1.4

    # Informations de contact
    contact_box = slide10.shapes.add_textbox(Inches(2), Inches(5), Inches(6), Inches(1.2))
    contact_frame = contact_box.text_frame
    contact_frame.text = "📧 contact@cvplatform.ai\n🌐 www.cvplatform.ai\n💼 LinkedIn : CV Platform"
    contact_para = contact_frame.paragraphs[0]
    contact_para.font.size = Pt(18)
    contact_para.font.color.rgb = RGBColor(255, 255, 255)
    contact_para.alignment = PP_ALIGN.CENTER
    contact_para.line_spacing = 1.6

    # Icône finale
    final_icon = slide10.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(4.25), Inches(0.8), Inches(1.5), Inches(1.5)
    )
    final_icon.fill.solid()
    final_icon.fill.fore_color.rgb = ACCENT_COLOR
    final_icon.line.fill.background()

    icon_text = slide10.shapes.add_textbox(Inches(4.5), Inches(1), Inches(1), Inches(1))
    icon_text_frame = icon_text.text_frame
    icon_text_frame.text = "🚀"
    icon_text_para = icon_text_frame.paragraphs[0]
    icon_text_para.font.size = Pt(60)
    icon_text_para.alignment = PP_ALIGN.CENTER

    # Sauvegarder la présentation
    output_filename = "/vercel/sandbox/Plateforme_CV_Intelligente_Presentation.pptx"
    prs.save(output_filename)
    print(f"✅ Présentation créée avec succès : {output_filename}")
    print(f"📊 Nombre de diapositives : {len(prs.slides)}")
    print("\n📋 Structure de la présentation :")
    print("   1. Titre et Introduction")
    print("   2. Le Problème")
    print("   3. Notre Solution")
    print("   4. Cible & Objectifs")
    print("   5. Business Model Canvas")
    print("   6. Explication du BMC (1/2)")
    print("   7. Explication du BMC (2/2)")
    print("   8. Comment ça marche ?")
    print("   9. Conclusion & Vision")
    print("   10. Merci / Contact")

if __name__ == "__main__":
    create_presentation()
