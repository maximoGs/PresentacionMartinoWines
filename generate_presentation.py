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
    C_MERCURY_BLUE = RGBColor(25, 45, 75)    # Brand accent for Mercury Code & Design
    C_MYSTERIK_PURPLE = RGBColor(65, 20, 50) # Brand accent for Mysterik Producciones

    def add_header(slide, title, category="PROPUESTA ESTRATÉGICA · MÁXIMO GÓMEZ SAA × MARTINO WINES"):
        # Header background banner
        header_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.35), Inches(11.7), Inches(1.15))
        tf = header_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        # Category / Kicker
        p_cat = tf.paragraphs[0]
        p_cat.text = category.upper()
        p_cat.font.size = Pt(10)
        p_cat.font.bold = True
        p_cat.font.color.rgb = C_GOLD
        p_cat.font.name = "Calibri"
        
        # Title
        p_title = tf.add_paragraph()
        p_title.text = title
        p_title.font.size = Pt(23)
        p_title.font.bold = True
        p_title.font.color.rgb = C_BURGUNDY
        p_title.font.name = "Georgia"
        
        # Decorative line
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.5), Inches(2.8), Inches(0.04))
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

        tb = slide.shapes.add_textbox(left + Inches(0.25), top + Inches(0.2), width - Inches(0.5), height - Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

        p_t = tf.paragraphs[0]
        if badge_text:
            p_badge = tf.paragraphs[0]
            p_badge.text = f"[{badge_text.upper()}]"
            p_badge.font.size = Pt(9)
            p_badge.font.bold = True
            p_badge.font.color.rgb = C_GOLD
            p_badge.font.name = "Calibri"
            p_t = tf.add_paragraph()

        p_t.text = title
        p_t.font.size = Pt(13.5)
        p_t.font.bold = True
        p_t.font.color.rgb = title_color
        p_t.font.name = "Georgia"
        p_t.space_before = Pt(2)

        for b in body_bullets:
            p_b = tf.add_paragraph()
            p_b.text = "• " + b
            p_b.font.size = Pt(10.5)
            p_b.font.color.rgb = C_DARK
            p_b.font.name = "Calibri"
            p_b.space_before = Pt(5)

    # -------------------------------------------------------------
    # SLIDE 1: Portada Ejecutiva con Identidad Personal y Ecosistema
    # -------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = C_DARK_BURGUNDY
    bg1.line.fill.background()

    # Inner decorative border
    border1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(0.6), Inches(12.133), Inches(6.3))
    border1.fill.background()
    border1.line.color.rgb = C_GOLD
    border1.line.width = Pt(1.5)

    tb1 = s1.shapes.add_textbox(Inches(1.2), Inches(1.3), Inches(10.9), Inches(5.0))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    
    p = tf1.paragraphs[0]
    p.text = "MARTINO WINES  ×  ECOSISTEMA TECNOLÓGICO Y CREATIVO"
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C_GOLD
    p.font.name = "Calibri"

    p2 = tf1.add_paragraph()
    p2.text = "Alianza Estratégica de Financiamiento, Desarrollo Web\ny Producción Publicitaria Omnicanal"
    p2.font.size = Pt(30)
    p2.font.bold = True
    p2.font.color.rgb = C_WHITE
    p2.font.name = "Georgia"
    p2.space_before = Pt(14)

    p3 = tf1.add_paragraph()
    p3.text = "Proyectando a Máximo Gómez Saa como un recurso de alto valor para Martino Wines,\narticulando Mercury Code & Design (Tecnología) y Mysterik Producciones (Publicidad y Medios)\ncon presencia activa en Guaymallén y Lobby del Hotel Princess."
    p3.font.size = Pt(13.5)
    p3.font.color.rgb = C_GOLD_LIGHT
    p3.font.name = "Calibri"
    p3.space_before = Pt(16)

    p4 = tf1.add_paragraph()
    p4.text = "Liderado por: Máximo Gómez Saa  |  Desarrollo & Producción Publicitaria  |  Mendoza, 2026"
    p4.font.size = Pt(11)
    p4.font.color.rgb = C_CREAM
    p4.font.name = "Calibri"
    p4.space_before = Pt(30)

    s1.notes_slide.notes_text_frame.text = (
        "Palabras de inicio de Máximo Gómez Saa: Agradecer a los directivos de Martino Wines. "
        "Presentarse no solo como un miembro del equipo, sino como un profesional proactivo que pone su ecosistema "
        "(Mercury Code & Design en software y Mysterik Producciones en publicidad) al servicio del crecimiento de la bodega."
    )

    # -------------------------------------------------------------
    # SLIDE 2: Máximo Gómez Saa como Recurso Valioso y su Ecosistema
    # -------------------------------------------------------------
    s2 = prs.slides.add_slide(blank_layout)
    add_header(s2, "Máximo Gómez Saa: Un Recurso Estratégico Integral para Martino")

    col_w = Inches(3.64)
    col_gap = Inches(0.4)
    top_pos = Inches(1.8)
    h_pos = Inches(4.8)

    add_card(s2, Inches(0.8), top_pos, col_w, h_pos,
             "El Valor de un Recurso In-House",
             ["Pertenencia y Lealtad: Compromiso genuino con la historia de 1901 y los estándares enológicos de Martino.",
              "Visión 360°: Capacidad probada para articular tecnología, ventas, logística y comunicación visual.",
              "Agilidad y Cercanía: Respuestas inmediatas sin la burocracia ni los sobrecostos de proveedores externos.",
              "Crecimiento Compartido: El éxito de la bodega impulsa directamente el desarrollo de su colaborador."],
             badge_text="Perfil & Compromiso")

    add_card(s2, Inches(0.8) + col_w + col_gap, top_pos, col_w, h_pos,
             "Mercury Code & Design",
             ["Brazo Tecnológico & Desarrollo Web.",
              "Desarrollo de tiendas online modernas, ágiles y con pasarelas de pago seguras.",
              "Arquitectura digital a medida: control total del diseño, experiencia de usuario (UX) y catálogo.",
              "Espacios publicitarios propios: banners principales y pop-ups gestionados directamente para Martino Wines."],
             badge_text="Solución Tecnológica")

    add_card(s2, Inches(0.8) + (col_w + col_gap) * 2, top_pos, col_w, h_pos,
             "Mysterik Producciones",
             ["Brazo Creativo & Producción Publicitaria.",
              "Fotografía de producto de alta estética y cinematografía para redes sociales (Reels/TikTok).",
              "Cobertura audiovisual integral de lanzamientos, catas y eventos de inauguración.",
              "Campañas de impacto que transmiten la sofisticación y elegancia del terroir de Martino Wines."],
             badge_text="Solución Publicitaria")

    s2.notes_slide.notes_text_frame.text = (
        "Destacar la sinergia: Máximo combina en un solo punto de contacto lo que normalmente requeriría dos agencias "
        "(una de software y otra de publicidad), pero con el amor y conocimiento de quien pertenece a la bodega."
    )

    # -------------------------------------------------------------
    # SLIDE 3: Los Dos Nodos Clave en Mendoza (Físico + Digital)
    # -------------------------------------------------------------
    s3 = prs.slides.add_slide(blank_layout)
    add_header(s3, "Territorio Vigente: Dos Puntos Estratégicos en Mendoza")

    nodo_w = Inches(5.6)
    nodo_h = Inches(4.8)

    add_card(s3, Inches(0.8), Inches(1.8), nodo_w, nodo_h,
             "Nodo Guaymallén: Tapón Moyano × Paisana Bebidas",
             ["Infraestructura: Hub de distribución física y venta con tienda web activa desarrollada por Mercury Code & Design.",
              "Perfil de Mercado: Alto volumen de consumo familiar, reuniones sociales y compras en el Gran Mendoza.",
              "Estrategia Martino Wines:",
              "  • Ubicación privilegiada en el e-commerce de Paisana como bodega destacada.",
              "  • Foco de rotación en líneas ágiles y frescas como 'Fruto' y 'Martino Varietales'.",
              "  • Despacho rápido y retiro en punto con logística simplificada.",
              "Cobertura Mysterik: Contenido en video promocionando el retiro express y promociones por caja."],
             badge_text="Hub de Distribución & Rotación",
             bg_color=C_CREAM)

    add_card(s3, Inches(6.9), Inches(1.8), nodo_w, nodo_h,
             "Nodo Ciudad: 25 de Mayo y Colón × Hotel Princess & Vinoteca",
             ["Infraestructura: Lobby de hotel de referencia internacional y vinoteca boutique especializada en el microcentro.",
              "Perfil de Mercado: Turistas receptivos de alto poder adquisitivo, visitantes corporativos y amantes del vino de autor.",
              "Estrategia Martino Wines:",
              "  • 'Copa de Bienvenida Martino' para huéspedes VIP al hacer el check-in.",
              "  • Vitrina física y degustaciones exclusivas en Vinoteca Princess.",
              "  • Posicionamiento de líneas premium: 'Superiore', 'Baldomir' y varietales curiosos.",
              "Cobertura Mysterik: Registro fotográfico y audiovisual de la experiencia sensorial de los turistas."],
             badge_text="Punto Turístico & Alto Ticket",
             bg_color=C_CREAM)

    s3.notes_slide.notes_text_frame.text = (
        "Explicar que estos dos nodos ya están vigentes y coordinados por Máximo. "
        "No hay que salir a buscarlos de cero; el puente comercial y tecnológico ya está tendido."
    )

    # -------------------------------------------------------------
    # SLIDE 4: El Hito de Inauguración Web y Producción de Contenidos
    # -------------------------------------------------------------
    s4 = prs.slides.add_slide(blank_layout)
    add_header(s4, "Hito de Inauguración: Lanzamiento Web & Despliegue Publicitario")

    banner = s4.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.75), Inches(11.733), Inches(1.15))
    banner.fill.solid()
    banner.fill.fore_color.rgb = C_BURGUNDY
    banner.line.color.rgb = C_GOLD
    
    tb_b = s4.shapes.add_textbox(Inches(1.0), Inches(1.85), Inches(11.3), Inches(0.95))
    tf_b = tb_b.text_frame
    tf_b.word_wrap = True
    p_b1 = tf_b.paragraphs[0]
    p_b1.text = "LANZAMIENTO OFICIAL: MERCURY CODE & DESIGN + MYSTERIK PRODUCCIONES"
    p_b1.font.size = Pt(12)
    p_b1.font.bold = True
    p_b1.font.color.rgb = C_GOLD
    p_b2 = tf_b.add_paragraph()
    p_b2.text = "Aprovecharemos el corte de cinta digital de las tiendas web para coronar a Martino Wines como la bodega insignia aliada, uniendo tecnología web y cobertura publicitaria de alto impacto."
    p_b2.font.size = Pt(11.5)
    p_b2.font.color.rgb = C_WHITE

    step_w = Inches(3.64)
    step_gap = Inches(0.4)
    step_top = Inches(3.15)
    step_h = Inches(3.45)

    add_card(s4, Inches(0.8), step_top, step_w, step_h,
             "Fase 1: Producción Mysterik",
             ["Producción audiovisual profesional del evento y las etiquetas.",
              "Cápsulas para Instagram Reels y TikTok mostrando la estética de la bodega.",
              "Storytelling: la pasión vitivinícola de 1901 combinada con la tecnología joven mendocina."],
             badge_text="Contenido Audiovisual")

    add_card(s4, Inches(0.8) + step_w + step_gap, step_top, step_w, step_h,
             "Fase 2: Brindis & Activación",
             ["Brindis inaugural con copas de Martino en Vinoteca Princess.",
              "Degustación guiada para invitados especiales del sector hotelero y gastronómico.",
              "Material físico con códigos QR para compra directa con entrega rápida."],
             badge_text="Experiencia Presencial")

    add_card(s4, Inches(0.8) + (step_w + step_gap) * 2, step_top, step_w, step_h,
             "Fase 3: Despliegue Mercury",
             ["Banners principales y sección 'Bodega del Mes' en la portada de las tiendas web.",
              "Cupón de descuento exclusivo de lanzamiento para incentivar la compra online.",
              "Captación de base de datos de compradores para recompras futuras."],
             badge_text="Tracción Digital")

    s4.notes_slide.notes_text_frame.text = (
        "Resaltar que la inauguración es una oportunidad de relaciones públicas inmejorable: "
        "Mysterik produce el contenido y Mercury lo distribuye en las tiendas digitales."
    )

    # -------------------------------------------------------------
    # SLIDE 5: Los 4 Frentes Estratégicos de Interés
    # -------------------------------------------------------------
    s5 = prs.slides.add_slide(blank_layout)
    add_header(s5, "Los 4 Frentes Estratégicos de Interés para Martino Wines")

    pilar_w = Inches(5.6)
    pilar_h = Inches(2.25)

    add_card(s5, Inches(0.8), Inches(1.8), pilar_w, pilar_h,
             "1. Imagen de Martino como Actor Local Clave",
             ["Consolidación del liderazgo de Martino en el circuito mendocino urbano y turístico.",
              "Presencia donde el público local y los turistas viven la gastronomía y el descanso.",
              "Marca asociada a modernidad, accesibilidad y curiosidad enológica."],
             badge_text="Posicionamiento Territorial")

    add_card(s5, Inches(6.9), Inches(1.8), pilar_w, pilar_h,
             "2. Trayectoria, Legado y Respaldo a Máximo",
             ["Apoyar a su propio colaborador proyecta a Martino como una empresa con propósito.",
              "Marca empleadora que fomenta la innovación y el emprendimiento interno.",
              "Construcción de un caso de éxito real entre bodega y talento tecnológico/creativo."],
             badge_text="Cultura & Talento Humano")

    add_card(s5, Inches(0.8), Inches(4.35), pilar_w, pilar_h,
             "3. Flujos de Clientes y Conversión Comercial",
             ["Generación directa de compras a través de cupones web y promociones cruzadas.",
              "La 'Copa de Bienvenida' en el Hotel Princess convierte huéspedes en compradores fieles.",
              "Monetización medible: botellas vendidas tanto en punto físico como online."],
             badge_text="Ventas & Fidelización")

    add_card(s5, Inches(6.9), Inches(4.35), pilar_w, pilar_h,
             "4. Aterrizaje en Restaurantes y Distribución",
             ["Puente B2B para ingresar en cartas de vino de restaurantes y cadenas hoteleras.",
              "Vinculación comercial con distribuidores asociados a la red de Paisana Bebidas.",
              "Solución ágil e ingeniosa de abastecimiento para el mercado gastronómico actual."],
             badge_text="Expansión de Canales B2B")

    s5.notes_slide.notes_text_frame.text = (
        "Presentar los 4 frentes demostrando que la propuesta cubre todas las necesidades directivas: "
        "imagen, recursos humanos, facturación inmediata y penetración en el canal HORECA."
    )

    # -------------------------------------------------------------
    # SLIDE 6: Detalle Frentes 1 y 2 - Imagen y Máximo como Talento
    # -------------------------------------------------------------
    s6 = prs.slides.add_slide(blank_layout)
    add_header(s6, "Frente 1 & 2: Posicionamiento Local y Empoderamiento de Talento")

    w6 = Inches(5.6)
    h6 = Inches(4.8)

    add_card(s6, Inches(0.8), Inches(1.8), w6, h6,
             "Frente 1: Martino como Protagonista Urbano",
             ["Desafío Actual: La bodega está radicada en Mayor Drummond (Luján de Cuyo), pero gran parte de la decisión de compra turística y ejecutiva se toma en el centro de Mendoza.",
              "Respuesta Estratégica:",
              "  • Posicionamiento permanente en el Hotel Princess (punto cero del turismo receptivo).",
              "  • Exposición didáctica de cepas no tradicionales (Sangiovese, Pedro Ximénez, Petit Verdot) en la web.",
              "  • Banners fijos y rotativos gestionados por Mercury Code & Design.",
              "Beneficio para Martino:",
              "  • Recordación absoluta de marca sin competir con costos desmedidos de cartelería tradicional."],
             badge_text="Frente 1: Territorio & Prestigio")

    add_card(s6, Inches(6.9), Inches(1.8), w6, h6,
             "Frente 2: Máximo Gómez Saa como Activo Estratégico",
             ["La Fuerza del Compromiso Interno:",
              "  • Ninguna agencia externa conoce los vinos de Martino con la pasión de quien trabaja dentro de la bodega.",
              "Valor Humano & Legado para la Bodega:",
              "  • Respaldar mis capacidades tecnológicas y publicitarias posiciona a Martino Wines como una bodega pionera en desarrollo de talento.",
              "  • Es una historia de Responsabilidad Social Empresaria e innovación real: la bodega invierte en su equipo y el equipo multiplica el valor de la bodega.",
              "Resultado Tangible:",
              "  • Martino obtiene un departamento externo de desarrollo y medios a una fracción del costo real."],
             badge_text="Frente 2: Legado & Capital Humano")

    s6.notes_slide.notes_text_frame.text = (
        "Palabras de Máximo: 'Para mí, este proyecto es mi vocación puesta al servicio de la bodega donde me desarrollo. "
        "Apoyarme en esto no es un gasto, es multiplicar el valor de un recurso que ya está 100% comprometido con ustedes'."
    )

    # -------------------------------------------------------------
    # SLIDE 7: Detalle Frentes 3 y 4 - Ventas y Nuevos Canales
    # -------------------------------------------------------------
    s7 = prs.slides.add_slide(blank_layout)
    add_header(s7, "Frente 3 & 4: Flujo Comercial y Aterrizaje en Canales HORECA")

    add_card(s7, Inches(0.8), Inches(1.8), w6, h6,
             "Frente 3: Generación de Flujos de Clientela",
             ["Del Contacto Sensorial a la Venta Inmediata:",
              "  • El 80% de los turistas que visitan Mendoza quieren llevar vino pero no saben cuál elegir.",
              "  • La 'Copa de Bienvenida' en el Hotel Princess resuelve esa duda al instante con un vino de Martino.",
              "Mecánicas Comerciales:",
              "  • Tarjeta de cata con QR: el huésped degusta y compra inmediatamente su caja en la web con entrega en el hotel o despacho a su ciudad.",
              "  • Promociones escalonadas en Paisana Bebidas para consumidores de Gran Mendoza.",
              "Métricas en Tiempo Real:",
              "  • Panel de control provisto por Mercury Code & Design para auditar ventas, visitas y cupones."],
             badge_text="Frente 3: Tracción Comercial")

    add_card(s7, Inches(6.9), Inches(1.8), w6, h6,
             "Frente 4: Aterrizaje en Restaurantes y Distribución",
             ["Conexión B2B Directa:",
              "  • Aprovechamos los contactos comerciales de la red hotelera y de distribución de Paisana Bebidas.",
              "  • Acercamiento directo con directores de A&B (Alimentos y Bebidas) y propietarios de restaurantes locales.",
              "Solución Tecnológica Accesible:",
              "  • Módulo web B2B para que restaurantes y vinotecas aliadas hagan pedidos directos de reposición con facilidad.",
              "  • Reducción de fricciones comerciales y comisiones intermedias.",
              "Impacto Martino:",
              "  • Inserción de etiquetas en nuevas cartas de vino de Mendoza a lo largo de todo el año."],
             badge_text="Frente 4: Expansión HORECA & B2B")

    s7.notes_slide.notes_text_frame.text = (
        "Subrayar que el Frente 4 abre puertas a negocios mayoristas continuos con hoteles y restaurantes, "
        "convirtiendo la solución de Mercury en un canal de pedidos recurrente para la bodega."
    )

    # -------------------------------------------------------------
    # SLIDE 8: Acciones Concretas "Gana-Gana"
    # -------------------------------------------------------------
    s8 = prs.slides.add_slide(blank_layout)
    add_header(s8, "Activaciones Concretas 'Gana-Gana': Beneficio Mutuo Inmediato")

    c4_w = Inches(2.7)
    c4_gap = Inches(0.3)
    c4_top = Inches(1.8)
    c4_h = Inches(4.8)

    add_card(s8, Inches(0.8), c4_top, c4_w, c4_h,
             "A. Copa de Cortesía",
             ["Ubicación: Lobby Hotel Princess.",
              "Acción: Voucher de bienvenida al huésped para catar una copa de Martino Wines.",
              "Retorno: Conversión del 35-40% a compra de botellas en Vinoteca Princess o en la web."],
             badge_text="Experiencia Sensorial")

    add_card(s8, Inches(0.8) + (c4_w + c4_gap), c4_top, c4_w, c4_h,
             "B. Vitrina Web VIP",
             ["Ubicación: Tiendas digitales.",
              "Acción: Banner principal de 'Bodega Insignia' y fichas interactivas desarrolladas por Mercury.",
              "Retorno: Exposición preferencial sin pagar comisiones adicionales de plataforma."],
             badge_text="Presencia Digital")

    add_card(s8, Inches(0.8) + (c4_w + c4_gap) * 2, c4_top, c4_w, c4_h,
             "C. Degustaciones Guiadas",
             ["Ubicación: Vinoteca Princess.",
              "Acción: Catas mensuales con maridaje para clientes selectos y público VIP.",
              "Retorno: Venta de líneas de alta gama (Superiore, Baldomir) y contenidos para redes."],
             badge_text="Eventos & Fidelización")

    add_card(s8, Inches(0.8) + (c4_w + c4_gap) * 3, c4_top, c4_w, c4_h,
             "D. Producción de Medios",
             ["Ubicación: Redes y canales.",
              "Acción: Mysterik produce piezas de video y fotografía de cada activación.",
              "Retorno: Banco de imágenes y contenido de alta calidad disponible para Martino Wines."],
             badge_text="Material Audiovisual")

    s8.notes_slide.notes_text_frame.text = (
        "Reiterar que cada una de estas 4 acciones es una victoria mutua: Martino gana visibilidad y ventas; "
        "el proyecto tecnológico y publicitario de Máximo gana tracción y respaldo de una gran marca."
    )

    # -------------------------------------------------------------
    # SLIDE 9: Los Servicios Integrados del Ecosistema de Máximo
    # -------------------------------------------------------------
    s9 = prs.slides.add_slide(blank_layout)
    add_header(s9, "Servicios del Ecosistema: Mercury Code & Design + Mysterik")

    serv_w = Inches(5.6)
    serv_h = Inches(2.25)

    add_card(s9, Inches(0.8), Inches(1.8), serv_w, serv_h,
             "Mercury: Desarrollo Web & E-Commerce",
             ["Arquitectura de software ágil, segura y optimizada para dispositivos móviles.",
              "Integración de pasarelas de pago (Mercado Pago, tarjetas, transferencias).",
              "Mantenimiento técnico continuo, velocidad de carga y soporte dedicado."],
             badge_text="Mercury Code & Design")

    add_card(s9, Inches(6.9), Inches(1.8), serv_w, serv_h,
             "Mysterik: Producción Audiovisual & Publicidad",
             ["Filmación y fotografía profesional con estética cinematográfica para vinos.",
              "Creación de piezas para Instagram, TikTok y campañas publicitarias pagas.",
              "Dirección de arte alineada con la sofisticación histórica de Martino Wines."],
             badge_text="Mysterik Producciones")

    add_card(s9, Inches(0.8), Inches(4.35), serv_w, serv_h,
             "Mercury: Gestión de Espacios Web & Banners",
             ["Diseño y colocación de sliders, pop-ups y espacios publicitarios estratégicos.",
              "Páginas de aterrizaje (landing pages) dedicadas para lanzamientos de etiquetas.",
              "Analítica web de clics, conversiones y comportamiento de compra."],
             badge_text="Mercury Code & Design")

    add_card(s9, Inches(6.9), Inches(4.35), serv_w, serv_h,
             "Máximo Gómez Saa: Gestión Comercial & Enlaces",
             ["Articulación directa entre los puntos físicos (Princess / Paisana) y la bodega.",
              "Supervisión del stock, material promocional físico y atención de acuerdos B2B.",
              "Seguimiento personalizado de cada acción para garantizar el retorno de inversión."],
             badge_text="Gestión de Nexo & Ventas")

    s9.notes_slide.notes_text_frame.text = (
        "Explicar que la combinación de Mercury + Mysterik + la gestión personal de Máximo "
        "resuelve toda la cadena: software, publicidad, presencia y gestión comercial."
    )

    # -------------------------------------------------------------
    # SLIDE 10: Modalidades de Financiamiento y Esquema "Precio Amigo"
    # -------------------------------------------------------------
    s10 = prs.slides.add_slide(blank_layout)
    add_header(s10, "Esquema Financiero: Subcontratación Accesible a 'Precio Amigo'")

    plan_w = Inches(3.64)
    plan_gap = Inches(0.4)
    plan_top = Inches(1.8)
    plan_h = Inches(4.8)

    add_card(s10, Inches(0.8), plan_top, plan_w, plan_h,
             "Modalidad A: Alianza Híbrida (Recomendada)",
             ["Aporte Tecnológico Inicial accesible para infraestructura de servidores y desarrollo.",
              "Aporte en Producto: Asignación de cajas de vino destinadas exclusivamente a copas de bienvenida y degustaciones en Vinoteca Princess.",
              "Comisión Reducida por Venta: Pequeño porcentaje únicamente sobre botellas vendidas por la web.",
              "Ventaja: Mínimo desembolso de caja para la bodega e incentivos 100% alineados."],
             badge_text="Opción A · Recomendada")

    add_card(s10, Inches(0.8) + plan_w + plan_gap, plan_top, plan_w, plan_h,
             "Modalidad B: Fee Mensual 'Precio Amigo'",
             ["Fee mensual fijo pactado a una tarifa de colaborador, muy por debajo de los valores de mercado.",
              "Incluye:",
              "  • Desarrollo web continuo y soporte con Mercury Code & Design.",
              "  • Banners y espacios destacados permanentes.",
              "  • Cobertura publicitaria y audiovisual mensual con Mysterik Producciones.",
              "Ventaja: Previsibilidad presupuestaria total y servicio in-house dedicado."],
             badge_text="Opción B · Mensual Fijo")

    add_card(s10, Inches(0.8) + (plan_w + plan_gap) * 2, plan_top, plan_w, plan_h,
             "Modalidad C: Financiamiento por Hitos",
             ["Pagos escalonados sujetos al cumplimiento estricto de metas verificables:",
              "  • Hito 1: Lanzamiento de tienda web con cobertura Mysterik y banners activos.",
              "  • Hito 2: Puesta en marcha de copa de bienvenida y degustación en Hotel Princess.",
              "  • Hito 3: Primeras incorporaciones en cartas de restaurantes o distribuidores.",
              "Ventaja: Riesgo cero y avance financiero respaldado por resultados reales."],
             badge_text="Opción C · Por Resultados")

    s10.notes_slide.notes_text_frame.text = (
        "Máximo enfatiza su total flexibilidad: 'El objetivo de presentar estas tres modalidades es demostrar que "
        "podemos adaptar el financiamiento a lo que resulte más cómodo para el flujo de la bodega. Mi prioridad es empezar a construir juntos'."
    )

    # -------------------------------------------------------------
    # SLIDE 11: Comparativa - Agencia Externa vs. Ecosistema de Máximo
    # -------------------------------------------------------------
    s11 = prs.slides.add_slide(blank_layout)
    add_header(s11, "Comparativa de Valor: ¿Por Qué Aliarse con Máximo Gómez Saa?")

    rows, cols = 5, 3
    left_t, top_t, width_t, height_t = Inches(0.8), Inches(1.8), Inches(11.733), Inches(4.8)
    table_shape = s11.shapes.add_table(rows, cols, left_t, top_t, width_t, height_t)
    table = table_shape.table

    table.columns[0].width = Inches(2.9)
    table.columns[1].width = Inches(4.3)
    table.columns[2].width = Inches(4.533)

    headers = ["Aspecto Evaluado", "Agencias Tradicionales Externas", "Máximo Gómez Saa (Mercury + Mysterik)"]
    for i, h in enumerate(headers):
        cell = table.cell(0, i)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_BURGUNDY if i != 2 else C_GOLD
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.size = Pt(12)
            p.font.color.rgb = C_WHITE if i != 2 else C_DARK_BURGUNDY
            p.font.name = "Georgia"

    data = [
        ("Costo Financiero", "Tarifas en dólares, fees elevados y cobro adicional por cada cambio o edición audiovisual.", "Tarifa a 'precio amigo' sumamente accesible, combinable con producto/vino para degustaciones."),
        ("Espacios en Tiendas Web", "Solo programan la web; no poseen tiendas propias ni garantizan compradores locales.", "Tiendas web propias y activas con vitrina preferencial para las etiquetas de Martino."),
        ("Presencia Física en Mendoza", "Desconectados del terreno; sin acuerdos con hoteles ni vinotecas.", "Presencia directa en Tapón Moyano (Paisana) y 25 de Mayo/Colón (Hotel Princess y Vinoteca)."),
        ("Compromiso y Pertenencia", "Relación transaccional; Martino es un número de cliente más en su lista.", "Compromiso de equipo: pasión, lealtad y orgullo genuino por el legado de Martino Wines.")
    ]

    for row_idx, row_data in enumerate(data, start=1):
        for col_idx, cell_value in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            cell.text = cell_value
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_CREAM if row_idx % 2 == 0 else C_WHITE
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(10.5)
                p.font.name = "Calibri"
                p.font.color.rgb = C_DARK if col_idx != 2 else C_BURGUNDY
                if col_idx == 2:
                    p.font.bold = True

    s11.notes_slide.notes_text_frame.text = (
        "Esta tabla demuestra la contundencia de la propuesta: ninguna agencia ofrece tecnología, publicidad, "
        "tiendas propias y acuerdos con hoteles a un precio tan transparente y leal."
    )

    # -------------------------------------------------------------
    # SLIDE 12: Hoja de Ruta & Cierre (Llamado a la Acción)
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

    tb12 = s12.shapes.add_textbox(Inches(1.2), Inches(1.05), Inches(10.9), Inches(5.4))
    tf12 = tb12.text_frame
    tf12.word_wrap = True

    p = tf12.paragraphs[0]
    p.text = "HOJA DE RUTA Y LLAMADO A LA ACCIÓN"
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = C_GOLD
    p.font.name = "Calibri"

    p2 = tf12.add_paragraph()
    p2.text = "El Futuro Digital de Martino Wines Empieza Hoy"
    p2.font.size = Pt(28)
    p2.font.bold = True
    p2.font.color.rgb = C_WHITE
    p2.font.name = "Georgia"
    p2.space_before = Pt(8)

    roadmap_steps = [
        "Semana 1: Definición de la modalidad de colaboración y selección de etiquetas protagonistas con la dirección de Martino.",
        "Semana 2: Mercury Code & Design integra los banners y fichas de producto en las tiendas web.",
        "Semana 3: Mysterik Producciones produce el contenido audiovisual y se coordina la copa de cortesía en Hotel Princess.",
        "Semana 4: Inauguración oficial de las tiendas web, brindis en Vinoteca Princess y lanzamiento de promociones."
    ]

    for step in roadmap_steps:
        p_step = tf12.add_paragraph()
        p_step.text = "✓ " + step
        p_step.font.size = Pt(12.5)
        p_step.font.color.rgb = C_CREAM
        p_step.font.name = "Calibri"
        p_step.space_before = Pt(7)

    p_close = tf12.add_paragraph()
    p_close.text = "«Mi objetivo como parte de Martino Wines es potenciar el prestigio de nuestros vinos mediante la tecnología y la creatividad, construyendo una relación donde todos crecemos.»"
    p_close.font.size = Pt(12.5)
    p_close.font.italic = True
    p_close.font.color.rgb = C_GOLD_LIGHT
    p_close.font.name = "Georgia"
    p_close.space_before = Pt(18)

    p_contact = tf12.add_paragraph()
    p_contact.text = "Máximo Gómez Saa  |  Mercury Code & Design  |  Mysterik Producciones\n¡Muchas gracias por su confianza y tiempo!"
    p_contact.font.size = Pt(12)
    p_contact.font.bold = True
    p_contact.font.color.rgb = C_WHITE
    p_contact.font.name = "Calibri"
    p_contact.space_before = Pt(14)

    s12.notes_slide.notes_text_frame.text = (
        "Palabras finales de Máximo: Agradecer el espacio, reiterar total disposición para iniciar en la modalidad "
        "que consideren conveniente y abrir la ronda de comentarios y preguntas."
    )

    output_path = "Propuesta_Estrategica_Martino_Wines.pptx"
    prs.save(output_path)
    print(f"Presentación actualizada exitosamente en {output_path}")

if __name__ == "__main__":
    create_deck()
