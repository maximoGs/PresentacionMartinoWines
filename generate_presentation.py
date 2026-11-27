import sys
import pptx
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = pptx.Presentation()
    # 16:9 Widescreen
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # Color Palette - Luxury Winery & Technology
    C_BURGUNDY = RGBColor(74, 14, 23)        # #4A0E17 (Martino Wine Burgundy)
    C_DARK_BURGUNDY = RGBColor(35, 6, 11)    # #23060B
    C_GOLD = RGBColor(197, 160, 89)          # #C5A059
    C_GOLD_LIGHT = RGBColor(230, 194, 128)   # #E6C280
    C_WHITE = RGBColor(255, 255, 255)
    C_CREAM = RGBColor(250, 248, 245)        # #FAF8F5
    C_DARK = RGBColor(30, 32, 35)            # #1E2023
    C_MUTED = RGBColor(100, 105, 115)        # #646973
    C_CARD_BG = RGBColor(255, 255, 255)

    def add_header(slide, title, category="INICIATIVAS DE VALOR INTEGRAL · MARTINO WINES"):
        header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.35), Inches(11.7), Inches(1.15))
        tf = header_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        p_cat = tf.paragraphs[0]
        p_cat.text = category.upper()
        p_cat.font.size = Pt(10)
        p_cat.font.bold = True
        p_cat.font.color.rgb = C_GOLD
        p_cat.font.name = "Calibri"
        
        p_title = tf.add_paragraph()
        p_title.text = title
        p_title.font.size = Pt(22.5)
        p_title.font.bold = True
        p_title.font.color.rgb = C_BURGUNDY
        p_title.font.name = "Georgia"
        
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.48), Inches(2.8), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = C_GOLD
        line.line.color.rgb = C_GOLD

    def add_card(slide, left, top, width, height, title, body_bullets, title_color=C_BURGUNDY, bg_color=C_CARD_BG, border_color=C_GOLD, badge_text=None):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = bg_color
        if border_color:
            card.line.color.rgb = border_color
            card.line.width = Pt(1)
        else:
            card.line.fill.background()

        tb = slide.shapes.add_textbox(left + Inches(0.22), top + Inches(0.18), width - Inches(0.44), height - Inches(0.36))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

        p_t = tf.paragraphs[0]
        if badge_text:
            p_badge = tf.paragraphs[0]
            p_badge.text = f"[{badge_text.upper()}]"
            p_badge.font.size = Pt(8.5)
            p_badge.font.bold = True
            p_badge.font.color.rgb = C_GOLD
            p_badge.font.name = "Calibri"
            p_t = tf.add_paragraph()

        p_t.text = title
        p_t.font.size = Pt(13)
        p_t.font.bold = True
        p_t.font.color.rgb = title_color
        p_t.font.name = "Georgia"
        p_t.space_before = Pt(2)

        for b in body_bullets:
            p_b = tf.add_paragraph()
            p_b.text = "• " + b
            p_b.font.size = Pt(10)
            p_b.font.color.rgb = C_DARK
            p_b.font.name = "Calibri"
            p_b.space_before = Pt(4.5)

    # -------------------------------------------------------------
    # SLIDE 1: Portada Ejecutiva con Sutil Sugerencia de Trayectoria
    # -------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = C_DARK_BURGUNDY
    bg1.line.fill.background()

    border1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(0.6), Inches(12.133), Inches(6.3))
    border1.fill.background()
    border1.line.color.rgb = C_GOLD
    border1.line.width = Pt(1.5)

    tb1 = s1.shapes.add_textbox(Inches(1.2), Inches(1.2), Inches(10.9), Inches(5.1))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    
    p = tf1.paragraphs[0]
    p.text = "MARTINO WINES  ×  INNOVACIÓN TECNOLÓGICA, GASTRONÓMICA Y COMERCIAL"
    p.font.size = Pt(11.5)
    p.font.bold = True
    p.font.color.rgb = C_GOLD
    p.font.name = "Calibri"

    p2 = tf1.add_paragraph()
    p2.text = "Propuesta de Financiamiento, Expansión Omnicanal\ny Nuevas Verticales de Valor Patrimonial"
    p2.font.size = Pt(29)
    p2.font.bold = True
    p2.font.color.rgb = C_WHITE
    p2.font.name = "Georgia"
    p2.space_before = Pt(14)

    p3 = tf1.add_paragraph()
    p3.text = (
        "Soluciones que nacen del conocimiento diario de la bodega y su restaurante:\n"
        "Inteligencia Artificial y Desarrollo Web (Mercury Code & Design), Producción Publicitaria (Mysterik Producciones),\n"
        "Infraestructura Frigorífica, Charcutería Ahumada en Barrica Curo Wines y Coordinación Operativa por Voz."
    )
    p3.font.size = Pt(13)
    p3.font.color.rgb = C_GOLD_LIGHT
    p3.font.name = "Calibri"
    p3.space_before = Pt(16)

    p4 = tf1.add_paragraph()
    p4.text = "Presentado desde adentro por: Máximo Gómez Saá  |  Trayectoria, Tecnología & Compromiso  |  Mendoza, 2026"
    p4.font.size = Pt(11)
    p4.font.color.rgb = C_CREAM
    p4.font.name = "Calibri"
    p4.space_before = Pt(28)

    s1.notes_slide.notes_text_frame.text = (
        "Sugerencia de tono para la apertura: No hace falta autopromocionarse directamente. "
        "Al presentar soluciones tan conectadas con la realidad del restaurante, la cava y las ventas, "
        "queda implícito que sólo alguien con recorrido y compromiso genuino en Martino Wines como Máximo Gómez Saá "
        "podría haber diseñado una sinergia tan completa."
    )

    # -------------------------------------------------------------
    # SLIDE 2: La Ventaja Silenciosa del Recorrido Interno y Ecosistema
    # -------------------------------------------------------------
    s2 = prs.slides.add_slide(blank_layout)
    add_header(s2, "Cuando el Recorrido Interno se Encuentra con la Innovación")

    col_w = Inches(3.64)
    col_gap = Inches(0.4)
    top_pos = Inches(1.75)
    h_pos = Inches(4.9)

    add_card(s2, Inches(0.8), top_pos, col_w, h_pos,
             "La Mirada de Quien Camina la Bodega",
             ["Las mejores mejoras operativas suelen surgir de observar con atención el día a día del salón, la cocina y la cava.",
              "El tránsito y la experiencia acumulada en Martino Wines permiten detectar oportunidades que ningún consultor externo vería.",
              "Inversión de materiales propios, oficio digital y creatividad puestos orgánicamente al servicio de la casa.",
              "Una invitación natural a capitalizar capacidades que ya habitan dentro del equipo de Martino."],
             badge_text="Trayectoria & Sentido de Pertenencia")

    add_card(s2, Inches(0.8) + col_w + col_gap, top_pos, col_w, h_pos,
             "Mercury Code & Design + IA",
             ["Brazo de Ingeniería de Software e Inteligencia Artificial.",
              "Desarrollo de tiendas web activas, pasarelas de pago y arquitectura digital a medida.",
              "Implementación práctica de herramientas de IA: automatización de flujos, análisis comercial y asistencia operativa.",
              "Modernización de la comunicación interna (red Discord por voz para Salón y Cocina)."],
             badge_text="Software & Inteligencia Artificial")

    add_card(s2, Inches(0.8) + (col_w + col_gap) * 2, top_pos, col_w, h_pos,
             "Mysterik Producciones",
             ["Brazo Creativo & Producción Publicitaria Audiovisual.",
              "Fotografía y video cinematográfico para etiquetas, charcutería artesanal y experiencias en restaurante.",
              "Cobertura integral de inauguraciones web, catas y lanzamientos.",
              "Storytelling que traduce la historia de 1901 y las nuevas verticales gastronómicas en deseo de compra."],
             badge_text="Publicidad & Dirección de Arte")

    s2.notes_slide.notes_text_frame.text = (
        "Dejar que la diapositiva sugiera por sí sola el valor de Máximo Gómez Saá: "
        "la combinación de haber vivido la operación de Martino con dominar la IA, el desarrollo web y la producción audiovisual."
    )

    # -------------------------------------------------------------
    # SLIDE 3: Nuevas Verticales Gastronómicas & Operativas (Inversión y Valor)
    # -------------------------------------------------------------
    s3 = prs.slides.add_slide(blank_layout)
    add_header(s3, "Nuevas Verticales: Gastronomía que se Valoriza, Frío e IA Operativa")

    v_w = Inches(5.6)
    v_h = Inches(2.3)

    add_card(s3, Inches(0.8), Inches(1.75), v_w, v_h,
             "1. Cámara Frigorífica con Materiales Propios (Inversión)",
             ["Propuesta de construcción de una pequeña cámara frigorífica aportando materiales propios ya disponibles.",
              "Funciona como una inversión directa a favor de Martino Wines, ahorrando costos de capital.",
              "Permite conservar insumos críticos, estacionar productos y respaldar el crecimiento del restaurante."],
             badge_text="Infraestructura & Aporte Directo",
             bg_color=C_CREAM)

    add_card(s3, Inches(6.9), Inches(1.75), v_w, v_h,
             "2. Barrica Curo Wines → Cabaña de Ahumado de Charcutería",
             ["Reutilización creativa de una barrica de Curo Wines transformada en cabaña de ahumado artesanal.",
              "Elaboración propia de charcutería en el restaurante con el sello aromático del roble y el vino.",
              "Un activo gastronómico que no se deprecia: se mantiene en el tiempo, madura y se valoriza cada vez más."],
             badge_text="Upcycling Patrimonial & Margen Gastronómico",
             bg_color=C_CREAM)

    add_card(s3, Inches(0.8), Inches(4.3), v_w, v_h,
             "3. Discord Martino: Coordinación Cocina–Salón por Voz",
             ["Implementación de servidor Discord interno con canales de voz para conectar cocina y salón.",
              "Uso de micrófonos y auriculares discretos para comunicación directa y comandos de voz en tiempo real.",
              "Elimina corridas, reduce tiempos de espera en pasos de maridaje y eleva la elegancia del servicio."],
             badge_text="Sincronización Operativa Sin Fricción",
             bg_color=C_CREAM)

    add_card(s3, Inches(6.9), Inches(4.3), v_w, v_h,
             "4. Inteligencia Artificial & Software Aplicado",
             ["Aplicación de herramientas de IA para optimizar textos comerciales, catálogos multi-idioma y atención.",
              "Sistemas desarrollados a medida para control de stock, reservas, pedidos B2B y métricas de conversión.",
              "Tecnología de punta integrada con criterio práctico por quien ya entiende el ritmo de la bodega."],
             badge_text="Innovación Tecnológica Real",
             bg_color=C_CREAM)

    s3.notes_slide.notes_text_frame.text = (
        "Esta lámina es clave: muestra que la propuesta no es abstracta. Hay materiales propios para levantar una cámara frigorífica, "
        "una idea brillante con la barrica de Curo Wines para charcutería ahumada que se valoriza con el tiempo, "
        "comunicación por voz en Discord para cocina y salón, e Inteligencia Artificial aplicada."
    )

    # -------------------------------------------------------------
    # SLIDE 4: Sinergia entre Cámara Frigorífica, Ahumador Curo Wines y Restaurante
    # -------------------------------------------------------------
    s4 = prs.slides.add_slide(blank_layout)
    add_header(s4, "Ciclo de Valor Gastronómico: Cámara Frigorífica + Ahumador Curo Wines")

    step_w = Inches(3.64)
    step_gap = Inches(0.4)
    step_top = Inches(1.8)
    step_h = Inches(4.85)

    add_card(s4, Inches(0.8), step_top, step_w, step_h,
             "Paso 1: Conservación & Curado",
             ["La pequeña cámara frigorífica construida con materiales aportados permite almacenar y curar cortes con temperatura controlada.",
              "Reduce mermas en cocina y habilita procesos de maduración y charcutería casera segura.",
              "Mínimo desembolso para la bodega al aprovechar materiales propios puestos a disposición como inversión."],
             badge_text="Cámara Frigorífica Propia")

    add_card(s4, Inches(0.8) + step_w + step_gap, step_top, step_w, step_h,
             "Paso 2: Ahumado en Barrica Curo",
             ["La barrica reutilizada de Curo Wines cobra una segunda vida noble como cabaña de ahumado en el restaurante.",
              "Aporta notas únicas de madera envinada a fiambres, carnes y quesos de elaboración propia.",
              "Se convierte en un atractivo visual y narrativo fascinante para los visitantes que recorren la bodega."],
             badge_text="Identidad & Terroir Gastronómico")

    add_card(s4, Inches(0.8) + (step_w + step_gap) * 2, step_top, step_w, step_h,
             "Paso 3: Un Activo que se Valoriza",
             ["A diferencia del menú perecedero diario, la charcutería ahumada y curada gana valor, carácter y margen con el paso del tiempo.",
              "Sincronización perfecta entre Cocina y Salón vía Discord por voz para despachar tablas y pasos en el segundo exacto.",
              "Posibilidad de vender piezas envasadas al vacío en vinoteca y tiendas web."],
             badge_text="Rentabilidad Creciente en el Tiempo")

    s4.notes_slide.notes_text_frame.text = (
        "Explicar cómo la cámara frigorífica y la barrica de Curo Wines se complementan: "
        "lo que se ahúma en la barrica se conserva y madura en la cámara frigorífica, creando un producto que vale más con el tiempo."
    )

    # -------------------------------------------------------------
    # SLIDE 5: Los Dos Nodos Comerciales Clave en Mendoza (Físico + Digital)
    # -------------------------------------------------------------
    s5 = prs.slides.add_slide(blank_layout)
    add_header(s5, "Capilaridad Territorial: Dos Nodos Vigentes en Puntos Clave")

    nodo_w = Inches(5.6)
    nodo_h = Inches(4.85)

    add_card(s5, Inches(0.8), Inches(1.8), nodo_w, nodo_h,
             "Nodo Guaymallén: Tapón Moyano × Paisana Bebidas",
             ["Infraestructura: Hub de distribución física y tienda web activa desarrollada por Mercury Code & Design.",
              "Perfil de Mercado: Alto volumen de consumo familiar, eventos y compras cotidianas en Gran Mendoza.",
              "Estrategia Martino Wines:",
              "  • Posicionamiento destacado en la portada web como bodega recomendada.",
              "  • Foco de rotación ágil para líneas versátiles como 'Fruto' y 'Martino Varietales'.",
              "  • Despacho rápido y retiro express con gestión asistida por herramientas digitales.",
              "Cobertura Mysterik: Piezas dinámicas promocionando promociones por caja y combos."],
             badge_text="Hub de Distribución & Volumen",
             bg_color=C_CREAM)

    add_card(s5, Inches(6.9), Inches(1.8), nodo_w, nodo_h,
             "Nodo Ciudad: 25 de Mayo y Colón × Hotel Princess & Vinoteca",
             ["Infraestructura: Lobby de hotel internacional y vinoteca boutique en la esquina más estratégica del centro.",
              "Perfil de Mercado: Turistas extranjeros, ejecutivos corporativos y compradores de alto poder adquisitivo.",
              "Estrategia Martino Wines:",
              "  • 'Copa de Bienvenida Martino' para huéspedes VIP en el check-in.",
              "  • Degustaciones guiadas en Vinoteca Princess (con opción de maridar con la nueva charcutería ahumada).",
              "  • Impulso de líneas de alta gama: 'Superiore', 'Baldomir' y varietales curiosos.",
              "  • Derivación de reservas directas hacia el restaurante de la bodega en Luján de Cuyo."],
             badge_text="Punto Turístico & Alto Ticket",
             bg_color=C_CREAM)

    s5.notes_slide.notes_text_frame.text = (
        "Conectar los dos nodos del centro y Guaymallén con el restaurante de la bodega: "
        "quien prueba una copa y un bocado ahumado en Vinoteca Princess quiere luego ir a almorzar a Martino Wines."
    )

    # -------------------------------------------------------------
    # SLIDE 6: El Hito de Inauguración Web y Producción de Contenidos
    # -------------------------------------------------------------
    s6 = prs.slides.add_slide(blank_layout)
    add_header(s6, "Hito de Inauguración: Lanzamiento Web & Cobertura Audiovisual")

    banner = s6.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.75), Inches(11.733), Inches(1.1))
    banner.fill.solid()
    banner.fill.fore_color.rgb = C_BURGUNDY
    banner.line.color.rgb = C_GOLD
    
    tb_b = s6.shapes.add_textbox(Inches(1.0), Inches(1.82), Inches(11.3), Inches(0.95))
    tf_b = tb_b.text_frame
    tf_b.word_wrap = True
    p_b1 = tf_b.paragraphs[0]
    p_b1.text = "INAUGURACIÓN DE TIENDAS WEB: MERCURY CODE & DESIGN + MYSTERIK PRODUCCIONES"
    p_b1.font.size = Pt(11.5)
    p_b1.font.bold = True
    p_b1.font.color.rgb = C_GOLD
    p_b2 = tf_b.add_paragraph()
    p_b2.text = "El corte de cinta digital de las plataformas web posicionará a Martino Wines como bodega protagonista, cubriendo los 4 frentes estratégicos de interés con contenido de alto impacto."
    p_b2.font.size = Pt(11)
    p_b2.font.color.rgb = C_WHITE

    s6_top = Inches(3.1)
    s6_h = Inches(3.55)

    add_card(s6, Inches(0.8), s6_top, step_w, s6_h,
             "Fase 1: Contenido Mysterik",
             ["Cobertura cinematográfica de la inauguración web y la experiencia sensorial.",
              "Reels mostrando el proceso de la cabaña de ahumado en barrica Curo Wines y las etiquetas.",
              "Relato visual que une patrimonio de 1901 con innovación joven nacida dentro de la bodega."],
             badge_text="Producción Publicitaria")

    add_card(s6, Inches(0.8) + step_w + step_gap, s6_top, step_w, s6_h,
             "Fase 2: Brindis & Degustación",
             ["Evento inaugural en Vinoteca Princess con copa de bienvenida Martino Wines.",
              "Presentación de bocados de charcutería ahumada propia como adelanto de la experiencia del restaurante.",
              "Códigos QR en mesa para compra digital inmediata con entrega en hotel o domicilio."],
             badge_text="Experiencia Presencial")

    add_card(s6, Inches(0.8) + (step_w + step_gap) * 2, s6_top, step_w, s6_h,
             "Fase 3: Plataforma Mercury + IA",
             ["Banners preferenciales y sección 'Bodega Insignia' en las tiendas web.",
              "Recomendador asistido por IA para guiar al comprador según su gusto varietal.",
              "Captación de datos para nutrir tanto la venta de botellas como las reservas del restaurante."],
             badge_text="Tecnología & Conversión")

    s6.notes_slide.notes_text_frame.text = (
        "Destacar cómo el evento de inauguración web sirve para mostrar todas las aristas de Martino Wines."
    )

    # -------------------------------------------------------------
    # SLIDE 7: Los 4 Frentes Estratégicos de Interés
    # -------------------------------------------------------------
    s7 = prs.slides.add_slide(blank_layout)
    add_header(s7, "Los 4 Frentes Estratégicos de Interés para Martino Wines")

    pilar_w = Inches(5.6)
    pilar_h = Inches(2.28)

    add_card(s7, Inches(0.8), Inches(1.75), pilar_w, pilar_h,
             "1. Imagen de Martino como Actor Local Innovador",
             ["Presencia destacada en el circuito urbano, hotelero y gastronómico de Mendoza.",
              "Diferenciación única: vinos de autor + charcutería ahumada en barrica Curo Wines.",
              "Imagen de una bodega histórica (1901) que lidera con tecnología e Inteligencia Artificial."],
             badge_text="Frente 1: Posicionamiento & Prestigio")

    add_card(s7, Inches(6.9), Inches(1.75), pilar_w, pilar_h,
             "2. Trayectoria, Legado y Desarrollo del Talento Propio",
             ["Cuando una bodega respalda las iniciativas de quienes han crecido dentro de su estructura, envía un mensaje poderoso al mercado.",
              "El recorrido acumulado en Martino se traduce naturalmente en soluciones hechas a medida.",
              "Suma cultura corporativa, orgullo interno y continuidad en el legado de la familia Martino."],
             badge_text="Frente 2: Legado & Valor Interno")

    add_card(s7, Inches(0.8), Inches(4.32), pilar_w, pilar_h,
             "3. Flujos de Clientela, Ventas y Gastronomía",
             ["Promociones web, copa de bienvenida en Hotel Princess y derivación de comensales al restaurante.",
              "Excelencia operativa en el servicio gracias a la coordinación Cocina–Salón vía Discord por voz.",
              "Mayor margen gastronómico con productos curados en cámara propia que ganan valor en el tiempo."],
             badge_text="Frente 3: Tracción & Hospitalidad")

    add_card(s7, Inches(6.9), Inches(4.32), pilar_w, pilar_h,
             "4. Aterrizaje en Distribuidoras y Canal HORECA",
             ["Puente comercial directo para posicionar etiquetas en cartas de restaurantes, hoteles y vinotecas.",
              "Plataforma tecnológica ágil y accesible para pedidos mayoristas y reposición de stock.",
              "Participación en una solución ingeniosa pensada para la realidad actual del mercado."],
             badge_text="Frente 4: Expansión B2B")

    s7.notes_slide.notes_text_frame.text = (
        "Observar cómo el Frente 2 plantea de manera sutil y elegante el valor de la trayectoria de Máximo en Martino: "
        "respaldar el talento que ya demostró compromiso en la casa es construir legado."
    )

    # -------------------------------------------------------------
    # SLIDE 8: Tecnología Operativa en Restaurante: Discord Voz + IA
    # -------------------------------------------------------------
    s8 = prs.slides.add_slide(blank_layout)
    add_header(s8, "Innovación en Hospitalidad: Discord Cocina–Salón & Herramientas IA")

    w8 = Inches(5.6)
    h8 = Inches(4.85)

    add_card(s8, Inches(0.8), Inches(1.8), w8, h8,
             "Discord Martino: Comunicación Directa por Voz",
             ["El Problema Habitual en Gastronomía:",
              "  • Desplazamientos largos entre salón y cocina, demoras en avisos de marcha de platos o cambios en mesas VIP.",
              "La Solución Propuesta:",
              "  • Configuración de canales de voz dedicados en Discord para el equipo de Cocina, Sommeliers y Salón.",
              "  • Uso de auriculares y micrófonos discretos con comandos de voz / Push-to-Talk.",
              "Impacto Directo:",
              "  • Sincronización silenciosa de nivel internacional (como en restaurantes con estrellas Michelin).",
              "  • Costo cero en licencias de hardware propietario costoso, implementado y mantenido internamente."],
             badge_text="Coordinación Operativa en Tiempo Real")

    add_card(s8, Inches(6.9), Inches(1.8), w8, h8,
             "Inteligencia Artificial & Desarrollo de Software",
             ["Conocimiento Técnico Puesto al Servicio de la Bodega:",
              "  • Dominio avanzado de modelos de Inteligencia Artificial y arquitectura de software moderna.",
              "Aplicaciones Concretas para Martino Wines:",
              "  • Asistentes inteligentes en las tiendas web para recomendar vinos y maridajes 24/7 en español, inglés y portugués.",
              "  • Automatización de reportes de stock (bodega, vinoteca y cámara frigorífica de charcutería).",
              "  • Generación y optimización ágil de piezas comerciales, traducciones técnicas y análisis de tendencias.",
              "Ventaja Sugerida:",
              "  • Contar con esta capacidad técnica ya integrada en alguien que conoce cada rincón de Martino."],
             badge_text="IA & Software a Medida")

    s8.notes_slide.notes_text_frame.text = (
        "Explicar cómo el Discord de voz transforma la experiencia del restaurante de inmediato, "
        "y cómo el dominio de Inteligencia Artificial ahorra cientos de horas y costos externos."
    )

    # -------------------------------------------------------------
    # SLIDE 9: Ecosistema Completo de Verticales Aportadas
    # -------------------------------------------------------------
    s9 = prs.slides.add_slide(blank_layout)
    add_header(s9, "Mapa Integral de Verticales a Disposición de Martino Wines")

    c3_w = Inches(3.64)
    c3_gap = Inches(0.4)
    c3_top = Inches(1.8)
    c3_h = Inches(4.85)

    add_card(s9, Inches(0.8), c3_top, c3_w, c3_h,
             "Vertical Digital & IA (Mercury)",
             ["Desarrollo y mantenimiento de tiendas web (Paisana Bebidas y Vinoteca Princess).",
              "Espacios publicitarios preferenciales y banners exclusivos para Martino.",
              "Integración de Inteligencia Artificial en atención, catálogos y gestión.",
              "Implementación técnica del sistema Discord por voz para Cocina y Salón."],
             badge_text="Software & Sistemas")

    add_card(s9, Inches(0.8) + c3_w + c3_gap, c3_top, c3_w, c3_h,
             "Vertical Gastronómica & Frio",
             ["Aporte de materiales propios a modo de inversión para construir una pequeña cámara frigorífica.",
              "Reutilización de barrica de Curo Wines como cabaña de ahumado artesanal.",
              "Creación de línea de charcutería propia que se conserva y valoriza con el tiempo.",
              "Elevación del ticket promedio y de la propuesta gastronómica del restaurante."],
             badge_text="Infraestructura & Producto")

    add_card(s9, Inches(0.8) + (c3_w + c3_gap) * 2, c3_top, c3_w, c3_h,
             "Vertical Comercial & Medios (Mysterik)",
             ["Producción audiovisual y fotografía de alta estética (vinos, ahumados y eventos).",
              "Activaciones 'Gana-Gana': Copa de bienvenida en Hotel Princess y catas guiadas.",
              "Vinculación B2B para aterrizar etiquetas en restaurantes y distribuidoras.",
              "Acompañamiento comercial con el cuidado de quien defiende su propia casa."],
             badge_text="Publicidad & Ventas")

    s9.notes_slide.notes_text_frame.text = (
        "Este mapa resume las 3 grandes áreas (Digital/IA, Gastronómica/Infraestructura y Comercial/Publicitaria). "
        "Sin decirlo explícitamente, la conclusión evidente para cualquier directivo es el enorme valor pluridisciplinario de Máximo."
    )

    # -------------------------------------------------------------
    # SLIDE 10: Modalidades de Financiamiento, Inversión Compartida y "Precio Amigo"
    # -------------------------------------------------------------
    s10 = prs.slides.add_slide(blank_layout)
    add_header(s10, "Esquema de Financiamiento: Inversión Compartida y 'Precio Amigo'")

    plan_w = Inches(3.64)
    plan_gap = Inches(0.4)
    plan_top = Inches(1.8)
    plan_h = Inches(4.85)

    add_card(s10, Inches(0.8), plan_top, plan_w, plan_h,
             "Modalidad A: Sinergia & Inversión Mixta (Recomendada)",
             ["Aporte de materiales propios para la cámara frigorífica y puesta en marcha del ahumador en barrica Curo Wines.",
              "Financiamiento tecnológico accesible para infraestructura web, IA y despliegue de medios.",
              "Aporte en producto (cajas de vino) para copas de bienvenida y degustaciones en Hotel Princess.",
              "Ventaja: Capitaliza materiales ya disponibles y alinea incentivos comerciales."],
             badge_text="Opción A · Gana-Gana Integral")

    add_card(s10, Inches(0.8) + plan_w + plan_gap, plan_top, plan_w, plan_h,
             "Modalidad B: Subcontratación Mensual Accesible",
             ["Acuerdo mensual a 'precio amigo', muy inferior al costo de agencias o consultoras externas.",
              "Incluye:",
              "  • Desarrollo web continuo, IA y soporte Discord (Mercury).",
              "  • Cobertura audiovisual mensual (Mysterik).",
              "  • Desarrollo de las mejoras operativas en restaurante (cámara y ahumador).",
              "Ventaja: Previsibilidad presupuestaria y dedicación continua desde adentro."],
             badge_text="Opción B · Fee Amigo")

    add_card(s10, Inches(0.8) + (plan_w + plan_gap) * 2, plan_top, plan_w, plan_h,
             "Modalidad C: Financiamiento por Hitos",
             ["Etapas escalonadas sujetas a resultados tangibles:",
              "  • Hito 1: Inauguración web + Discord Cocina-Salón operativo.",
              "  • Hito 2: Montaje de cámara frigorífica con materiales propios + cabaña de ahumado Curo Wines.",
              "  • Hito 3: Activación en Hotel Princess y primeras vinculaciones HORECA.",
              "Ventaja: Avance paso a paso validado por hechos concretos."],
             badge_text="Opción C · Por Objetivos")

    s10.notes_slide.notes_text_frame.text = (
        "Enfatizar la generosidad y el compromiso del planteo: incluso se ponen a disposición materiales propios "
        "para la cámara frigorífica a modo de inversión conjunta."
    )

    # -------------------------------------------------------------
    # SLIDE 11: Comparativa - Proveedores Externos vs. Iniciativa Interna
    # -------------------------------------------------------------
    s11 = prs.slides.add_slide(blank_layout)
    add_header(s11, "Comparativa de Valor: Proveedores Externos vs. Sinergia desde Adentro")

    rows, cols = 6, 3
    left_t, top_t, width_t, height_t = Inches(0.8), Inches(1.75), Inches(11.733), Inches(5.0)
    table_shape = s11.shapes.add_table(rows, cols, left_t, top_t, width_t, height_t)
    table = table_shape.table

    table.columns[0].width = Inches(2.7)
    table.columns[1].width = Inches(4.4)
    table.columns[2].width = Inches(4.633)

    headers = ["Dimensión", "Contratación de Terceros / Agencias", "Propuesta Integral desde Adentro (Mercury + Mysterik)"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_BURGUNDY if i != 2 else C_GOLD
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.size = Pt(11.5)
            p.font.color.rgb = C_WHITE if i != 2 else C_DARK_BURGUNDY
            p.font.name = "Georgia"

    data = [
        ("Conocimiento Operativo", "Desconocen la dinámica real entre la cocina, el salón y la cava de Martino.", "Surge de conocer el pulso diario de la bodega, proponiendo mejoras reales (Discord por voz)."),
        ("Infraestructura & Gastronomía", "No aportan materiales ni soluciones gastronómicas patrimoniales.", "Aporta materiales propios para cámara frigorífica y transforma barrica Curo en ahumador de charcutería."),
        ("Software, IA & Tiendas Web", "Desarrollos enlatados y costosos; sin tiendas propias en Mendoza.", "Soluciones con IA a medida y vitrina preferencial en tiendas activas (Guaymallén y Hotel Princess)."),
        ("Costo & Financiamiento", "Presupuestos rígidos en dólares por separado (software, video, frío).", "Estructura flexible a 'precio amigo', inversión compartida de materiales y canje de producto."),
        ("Continuidad & Legado", "Relación transaccional que termina cuando finaliza la factura.", "Compromiso que permanece en la casa y se valoriza con el tiempo junto a la trayectoria compartida.")
    ]

    for row_idx, row_data in enumerate(data, start=1):
        for col_idx, cell_value in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            cell.text = cell_value
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_CREAM if row_idx % 2 == 0 else C_WHITE
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(10)
                p.font.name = "Calibri"
                p.font.color.rgb = C_DARK if col_idx != 2 else C_BURGUNDY
                if col_idx == 2:
                    p.font.bold = True

    s11.notes_slide.notes_text_frame.text = (
        "La tabla deja que los directivos saquen su propia conclusión: tener a alguien dentro del equipo que "
        "resuelve software, IA, publicidad, frío, charcutería ahumada y ventas es una ventaja extraordinaria."
    )

    # -------------------------------------------------------------
    # SLIDE 12: Hoja de Ruta & Reflexión Final
    # -------------------------------------------------------------
    s12 = prs.slides.add_slide(blank_layout)
    bg12 = s12.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg12.fill.solid()
    bg12.fill.fore_color.rgb = C_DARK_BURGUNDY
    bg12.line.fill.background()

    border12 = s12.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(0.6), Inches(12.133), Inches(6.3))
    border12.fill.background()
    border12.line.color.rgb = C_GOLD
    border12.line.width = Pt(1.5)

    tb12 = s12.shapes.add_textbox(Inches(1.2), Inches(1.0), Inches(10.9), Inches(5.5))
    tf12 = tb12.text_frame
    tf12.word_wrap = True

    p = tf12.paragraphs[0]
    p.text = "HOJA DE RUTA E IMPLEMENTACIÓN"
    p.font.size = Pt(11.5)
    p.font.bold = True
    p.font.color.rgb = C_GOLD
    p.font.name = "Calibri"

    p2 = tf12.add_paragraph()
    p2.text = "Pasos Concretos hacia una Propuesta que se Valoriza con el Tiempo"
    p2.font.size = Pt(26)
    p2.font.bold = True
    p2.font.color.rgb = C_WHITE
    p2.font.name = "Georgia"
    p2.space_before = Pt(8)

    roadmap_steps = [
        "Fase 1 (Inmediata): Configuración del servidor Discord por voz (Cocina–Salón) y acuerdo de modalidad de financiamiento.",
        "Fase 2 (Infraestructura & Gastronomía): Montaje de la pequeña cámara frigorífica con materiales propios y adaptación de la barrica de Curo Wines como cabaña de ahumado para charcutería.",
        "Fase 3 (Digital & IA): Integración de banners, catálogos y herramientas de IA por Mercury Code & Design en las tiendas web (Paisana Bebidas y Vinoteca Princess).",
        "Fase 4 (Lanzamiento & Medios): Inauguración con cobertura de Mysterik Producciones, copa de bienvenida en Hotel Princess y degustación de los primeros ahumados."
    ]

    for step in roadmap_steps:
        p_step = tf12.add_paragraph()
        p_step.text = "✓ " + step
        p_step.font.size = Pt(11.5)
        p_step.font.color.rgb = C_CREAM
        p_step.font.name = "Calibri"
        p_step.space_before = Pt(6)

    p_close = tf12.add_paragraph()
    p_close.text = (
        "«A veces, las soluciones más duraderas no vienen de afuera: nacen de quienes caminan la bodega cada día "
        "y eligen volcar sus herramientas, sus materiales y su vocación para que Martino Wines siga creciendo.»"
    )
    p_close.font.size = Pt(12)
    p_close.font.italic = True
    p_close.font.color.rgb = C_GOLD_LIGHT
    p_close.font.name = "Georgia"
    p_close.space_before = Pt(16)

    p_contact = tf12.add_paragraph()
    p_contact.text = "Máximo Gómez Saá  ·  Mercury Code & Design  ·  Mysterik Producciones\nA entera disposición para definir el camino que mejor se adapte a la bodega."
    p_contact.font.size = Pt(11.5)
    p_contact.font.bold = True
    p_contact.font.color.rgb = C_WHITE
    p_contact.font.name = "Calibri"
    p_contact.space_before = Pt(12)

    s12.notes_slide.notes_text_frame.text = (
        "Cierre sugerente y humilde pero firme: la frase final deja flotando en el ambiente el valor del recorrido "
        "de Máximo en Martino Wines sin necesidad de decirlo de forma autorreferencial."
    )

    output_path = "Propuesta_Estrategica_Martino_Wines.pptx"
    prs.save(output_path)
    print(f"Presentación actualizada exitosamente en {output_path}")

if __name__ == "__main__":
    create_deck()
