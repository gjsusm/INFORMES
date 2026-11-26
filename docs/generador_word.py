"""
docs/generador_word.py
Generador Word Híbrido y Definitivo:
- Redacción clásica (1 mes) y Multimes (en cascada).
- BLOQUEO LEGAL AUTOMÁTICO para clases no residenciales (Art. 92 TUO SUNASS).
"""
import os
import re
import logging
from core.logica_atipicidad import formato_numero, obtener_fecha_espanol, obtener_anio_actual

logger = logging.getLogger(__name__)

try:
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

def verificar_docx():
    if not DOCX_OK: raise ImportError("Falta instalar python-docx.")

def limpiar_nombre_archivo(texto: str) -> str:
    return re.sub(r'[\\/*?:"<>|]', '-', str(texto))

def lista_ortografica(items: list) -> str:
    if not items: return ""
    if len(items) == 1: return items[0]
    return ", ".join(items[:-1]) + " y " + items[-1]

def _textos_asignacion(total_unidades, asig_total, limite_asig, detalles):
    a_str = formato_numero(asig_total)
    la_str = formato_numero(limite_asig)
    texto_desglose = lista_ortografica(detalles)
    if total_unidades > 1:
        return {
            "legal":   f"dos asignaciones de consumo total (que por sus {total_unidades} unidades de uso corresponde a un límite de {la_str} m³)",
            "detalle": f"su asignación total (la cual es {a_str} m³, conformada por {texto_desglose}, siendo su límite atípico {la_str} m³)",
            "limite":  f"dos asignaciones de consumo total (cuyo límite combinado para sus {total_unidades} unidades es {la_str} m³)",
        }
    return {
        "legal":   f"dos asignaciones de consumo ({la_str} m³)",
        "detalle": f"su asignación de consumo (la cual es {a_str} m³ y su límite es {la_str} m³)",
        "limite":  f"dos asignaciones de consumo (cuyo límite es {la_str} m³)",
    }

def _parrafo_justificado(doc, texto=""):
    p = doc.add_paragraph(texto)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p

def _quitar_bordes_tabla(tabla):
    """Quita cualquier borde visible de la tabla, sin importar el estilo por
    defecto que traiga la plantilla."""
    tblPr = tabla._tbl.tblPr
    bordes = OxmlElement('w:tblBorders')
    for borde in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement(f'w:{borde}')
        el.set(qn('w:val'), 'none')
        el.set(qn('w:sz'), '0')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        bordes.append(el)
    tblPr.append(bordes)

def _agregar_tabla_datos(doc, filas):
    """Tabla de 2 columnas sin bordes para el bloque Para/Asunto/Ref/Fecha.

    Antes esto se armaba con tabulaciones ('Para\\t\\t:\\t'), lo que desalineaba
    los dos puntos apenas una etiqueta era más larga que otra (ej. 'Asunto' vs
    'Para'/'Ref.'), como se veía en el Word generado. Una tabla de ancho fijo
    garantiza que los ':' y los valores siempre arranquen en la misma columna."""
    tabla = doc.add_table(rows=0, cols=2)
    tabla.autofit = False
    ancho_etiqueta = Cm(2.3)
    ancho_valor = Cm(14.5)
    for etiqueta, lineas in filas:
        fila = tabla.add_row()
        celda_e, celda_v = fila.cells
        celda_e.width = ancho_etiqueta
        celda_v.width = ancho_valor
        celda_e.paragraphs[0].add_run(f"{etiqueta}:").bold = True
        for i, linea in enumerate(lineas):
            p_v = celda_v.paragraphs[0] if i == 0 else celda_v.add_paragraph()
            p_v.add_run(linea)
    _quitar_bordes_tabla(tabla)
    return tabla

def _sincronizar_lema_anio(doc, cfg):
    """Sincroniza el lema oficial del año (ej. '"Año de la Esperanza y el
    Fortalecimiento de la Democracia"') que trae el encabezado de la
    plantilla, con el valor definido en config.json. Así, para actualizarlo
    cada enero basta con editar config.json en vez de reabrir y editar el
    .docx de la plantilla (que de otro modo quedaría con el lema del año
    anterior de forma silenciosa)."""
    lema = cfg.get("lema_anio")
    if not lema:
        return
    texto_lema = f'"{lema}"'
    for section in doc.sections:
        for parrafo in section.header.paragraphs:
            texto_actual = parrafo.text.strip().lower()
            if texto_actual.startswith('"año') or texto_actual.startswith('“año') or texto_actual.startswith("año de") or texto_actual.startswith("año del"):
                if parrafo.runs:
                    parrafo.runs[0].text = texto_lema
                    for run_extra in parrafo.runs[1:]:
                        run_extra.text = ""
                else:
                    parrafo.add_run(texto_lema)
                return

def _agregar_cabecera(doc, params: dict):
    cfg = params["config"]
    ue = cfg["unidad_ejecutora"]
    dest = cfg["destinatario"]
    anio = obtener_anio_actual()

    p_titulo = doc.add_paragraph()
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_titulo.add_run(f"INFORME N° {params['n_informe']}-{anio}-{ue['codigo']}-{ue['area']}").bold = True

    filas = [
        ("Para", [dest['nombre'], dest['cargo'], dest['entidad']]),
        ("Asunto", [f"Se remite información de suministro: {params['suministro']}"]),
        ("Ref.", [f"Memorándum N° {params['memo']}"]),
        ("Fecha", [f"Tumbes, {obtener_fecha_espanol()}"]),
    ]
    _agregar_tabla_datos(doc, filas)
    doc.add_paragraph()

def _agregar_intro(doc, params: dict, nombres_periodos: list, normativa: dict, tiene_residencial: bool):
    suministro = params["suministro"]
    num_meses = params["num_meses"]
    txt_periodos = lista_ortografica(nombres_periodos)
    
    periodo_texto = "el periodo de facturación de " if num_meses == 1 else "los periodos de facturación de "

    p = _parrafo_justificado(doc, f"Mediante la presente, en atención al documento de la referencia, cumplo con informar lo siguiente respecto al Suministro N° {suministro}, evaluado en {periodo_texto}")
    p.add_run(txt_periodos).bold = True
    p.add_run(":")

    # EL MARCO NORMATIVO UNIFICADO SOLO SE AGREGA SI SON VARIOS MESES Y SI ES RESIDENCIAL
    if num_meses > 1 and tiene_residencial:
        p_marco = doc.add_paragraph()
        p_marco.add_run("MARCO NORMATIVO APLICABLE").bold = True
        resolucion = normativa.get('resolucion', 'N° 058-2023-SUNASS-CD')
        art = normativa.get('articulo', '92')
        _parrafo_justificado(doc, f"De conformidad con el artículo {art} del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento (aprobado mediante Resolución de Consejo Directivo {resolucion}), la facturación en base al promedio histórico se otorga por una sola vez cada doce (12) meses y como máximo por dos (2) meses consecutivos. Agotado este beneficio, es responsabilidad exclusiva del titular el buen uso del servicio y el mantenimiento de sus redes internas.")

def _redactar_inspeccion(doc, estado_inspeccion: str):
    """Nota: el caso 'Predio Cerrado' ya no pasa por aquí — tiene su propio
    bloque legal dedicado en generar_informe() (Art. 92.4), porque implica
    perder el beneficio de promedio, no mantenerlo como hacía esta función
    antes de la corrección."""
    p = _parrafo_justificado(doc)
    if "Se adjunta Acta" in estado_inspeccion:
        p.add_run("Se deja constancia que para este periodo se realizó la inspección de campo, ").bold = False
        p.add_run("adjuntándose al presente el acta respectiva.").bold = True

def generar_informe(params: dict) -> tuple:
    verificar_docx()
    from core.logica_atipicidad import evaluar_atipicidad, clasificar_escenario, filtrar_historial_valido

    cfg = params["config"]
    normativa = cfg["normativa"]
    firmante = cfg["firmante"]
    n_informe = params["n_informe"]
    suministro = params["suministro"]
    periodos = params["periodos"]
    
    # ---------------------------------------------------------
    # RADAR LEGAL: ¿ES CLASE RESIDENCIAL?
    # Analizamos las unidades de uso para detectar si hay Doméstico
    detalles_asig = params.get("detalles_asig", [])
    tiene_residencial = False
    for d in detalles_asig:
        if "dom" in d.lower() or "resid" in d.lower():
            tiene_residencial = True
            break
    if not detalles_asig: 
        tiene_residencial = True # Fallback por seguridad
    # ---------------------------------------------------------

    ta = _textos_asignacion(params["total_unidades"], params["asig_total"], params["limite_asig"], detalles_asig)
    
    ruta_plantilla = os.path.join(params["ruta_base"], "plantilla.docx")
    doc = Document(ruta_plantilla) if os.path.exists(ruta_plantilla) else Document()
    _sincronizar_lema_anio(doc, cfg)
    style = doc.styles['Normal']
    style.font.name = 'Arial'
    style.font.size = Pt(11)
    style.paragraph_format.line_spacing = 1.5
    # Espaciado moderado entre párrafos: el valor por defecto de Word (~8-10pt)
    # se acumula en informes de varios meses y empuja el cierre/firma a una
    # segunda página casi en blanco. 6pt mantiene la lectura cómoda sin
    # desperdiciar una hoja completa.
    style.paragraph_format.space_after = Pt(6)
    style.paragraph_format.space_before = Pt(0)

    _agregar_cabecera(doc, params)
    _agregar_intro(doc, params, [p["txt"] for p in periodos], normativa, tiene_residencial)

    historial_memoria = params["historial_bd"].copy()
    al_menos_un_atipico = False
    log_bd = []
    resumen_lineas = []
    
    ya_explico_perdida = False
    ya_explico_rechazo = False
    ya_explico_rechazo_no_res = False

    for idx, per in enumerate(periodos):
        m_act, y_act, txt_act, c_val, p_val, insp = per["m"], per["y"], per["txt"], per["c"], per["p"], per["insp"]
        c_str = formato_numero(c_val)
        p_str = formato_numero(p_val)
        lp_str = formato_numero(p_val * 2)
        la_str = formato_numero(params["limite_asig"])

        es_atipico, supera_prom, supera_asig, limite_prom = evaluar_atipicidad(c_val, p_val, params["limite_asig"])
        historial_valido = filtrar_historial_valido(historial_memoria, m_act, y_act, normativa.get("ventana_historial_meses", 12))

        if params["num_meses"] > 1:
            doc.add_paragraph().add_run(f"\n{idx+1}. Sobre el periodo de facturación {txt_act.upper()}:").bold = True

        # =========================================================
        # 1. ESCENARIO RECHAZO FULMINANTE: NO RESIDENCIAL
        # =========================================================
        if not tiene_residencial:
            if not ya_explico_rechazo_no_res:
                p = _parrafo_justificado(doc)
                p.add_run(f"Tras la revisión de la clasificación tarifaria del suministro, se verifica que este ")
                p.add_run("no pertenece a la clase residencial. ").bold = True
                resolucion = normativa.get('resolucion', 'N° 058-2023-SUNASS-CD')
                p.add_run(f"De conformidad con el artículo {normativa.get('articulo', '92')} del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento (aprobado mediante Resolución de Consejo Directivo {resolucion}), el régimen de evaluación por consumos atípicos se aplica ")
                p.add_run("exclusiva y estrictamente a las unidades de uso clasificadas en la clase residencial.\n").bold = True
                
                p = _parrafo_justificado(doc)
                p.add_run(f"Por consiguiente, al carecer del amparo legal para acceder a este beneficio excepcional, no procede la evaluación de atipicidad para el consumo registrado ({c_str} m³), siendo obligación del usuario el pago por el servicio efectivamente prestado. ")
                p.add_run("Corresponde aplicar la facturación regular conforme al consumo real medido (diferencia de lecturas).").bold = True
                ya_explico_rechazo_no_res = True
            else:
                p = _parrafo_justificado(doc)
                p.add_run(f"De igual manera para este periodo (consumo de {c_str} m³), al mantenerse la clasificación tarifaria no residencial, no procede la evaluación de atipicidad por restricción normativa. Corresponde continuar aplicando la facturación regular conforme a la diferencia de lecturas.")
                
            resumen_lineas.append(f"❌ [{txt_act}] RECHAZO LEGAL (NO RESIDENCIAL)")
            log_bd.append([n_informe, suministro, txt_act, c_val, p_val, "NO", "NO RESIDENCIAL", obtener_fecha_espanol(), params.get("usuario_actual", "Sis")])

        # =========================================================
        # 2. ESCENARIO CLÁSICO: ES ATÍPICO
        # =========================================================
        elif es_atipico:
            al_menos_un_atipico = True
            escenario = clasificar_escenario(historial_valido, normativa, insp)
            
            if "Omisión" in escenario:
                p = _parrafo_justificado(doc)
                if params["num_meses"] == 1:
                    p.add_run(f"Se informa que el consumo de {c_str} m³ supera los umbrales reglamentarios; sin embargo, al ")
                else:
                    p.add_run(f"El volumen registrado ({c_str} m³) supera los umbrales reglamentarios; sin embargo, al ")
                    p.add_run("no haberse ejecutado la inspección de campo ").bold = True
                    p.add_run("obligatoria por parte de la EPS, se ha incurrido en un quiebre del debido procedimiento. En salvaguarda de los derechos del usuario y como sanción normativa a la omisión, la EPS pierde la facultad de cobrar la diferencia de lectura, correspondiendo facturar en base al ")
                    p.add_run("promedio histórico.").bold = True

            elif "Predio Cerrado" in escenario:
                p = _parrafo_justificado(doc)
                p.add_run(f"El volumen registrado ({c_str} m³) supera los umbrales matemáticos de un consumo atípico. Sin embargo, el personal técnico de la EPS acudió a realizar la inspección de campo y ")
                p.add_run("el predio se encontraba cerrado o inaccesible").bold = True
                p.add_run(", no siendo posible ejecutar la verificación correspondiente por causa atribuible al titular de la conexión o al usuario. Al respecto, el artículo 92.4 del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento (aprobado por Resolución de Consejo Directivo N° 058-2023-SUNASS-CD), dispone textualmente que: ")
                p.add_run("“En caso que la inspección interna no pueda realizarse por causa atribuible al Titular de la Conexión o al usuario, la empresa prestadora facturará lo indicado por la diferencia de lecturas”.").italic = True
                p = _parrafo_justificado(doc)
                p.add_run("Al ser la imposibilidad de inspección atribuible al propio usuario, este no puede beneficiarse de la protección tarifaria excepcional. Por consiguiente, corresponde aplicar la facturación regular conforme al consumo real medido (diferencia de lecturas).")
                ya_explico_perdida = True

            elif "Fuga Visible" in escenario:
                p = _parrafo_justificado(doc)
                p.add_run(f"El volumen registrado ({c_str} m³) supera los umbrales matemáticos de un consumo atípico. Sin embargo, la inspección técnica de campo ejecutada por la EPS reveló la existencia de ")
                p.add_run("fugas visibles").bold = True
                p.add_run(" en las instalaciones internas del predio. Al respecto, el artículo 92 del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento (aprobado por Resolución de Consejo Directivo N° 058-2023-SUNASS-CD), dispone textualmente que: ")
                p.add_run("“En caso que la inspección revele la existencia de fugas visibles a través de los puntos de salida de agua del predio, la EPS facturará según la diferencia de lecturas”.").italic = True
                p = _parrafo_justificado(doc)
                p.add_run("Al comprobarse normativamente que el exceso obedece a deficiencias evidentes cuya reparación es de absoluta y exclusiva responsabilidad del titular de la conexión, el usuario pierde el amparo de protección tarifaria excepcional. Por consiguiente, procede aplicar la facturación regular conforme al consumo real medido (diferencia de lecturas).")
                ya_explico_perdida = True

            elif "Fuga No Visible - Persiste" in escenario:
                p = _parrafo_justificado(doc)
                p.add_run(f"El volumen registrado ({c_str} m³) supera los umbrales matemáticos de un consumo atípico. La inspección técnica reveló la existencia de ")
                p.add_run("fugas no visibles").bold = True
                p.add_run(", por lo que, conforme al artículo 92.3 del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento, se otorgó al usuario un plazo de quince (15) días calendario para su reparación. Realizada la reverificación correspondiente, ")
                p.add_run("se constató que la fuga persiste").bold = True
                p.add_run(". Al respecto, la norma dispone textualmente que: ")
                p.add_run("“De persistir la existencia de fugas, la empresa prestadora facturará según la diferencia de lecturas”.").italic = True
                p = _parrafo_justificado(doc)
                p.add_run("Por consiguiente, al no haberse subsanado la anomalía dentro del plazo otorgado, el usuario pierde el amparo de protección tarifaria excepcional. Corresponde aplicar la facturación regular conforme al consumo real medido (diferencia de lecturas).")
                ya_explico_perdida = True

            elif "Diferencia" in escenario:
                nombres_previos = []
                for x in historial_valido:
                    if x[1] not in nombres_previos: nombres_previos.append(x[1])
                txt_hist = lista_ortografica(nombres_previos)
                
                if params["num_meses"] == 1:
                    p = _parrafo_justificado(doc)
                    p.add_run(f"Que el suministro {suministro}, en el periodo cuestionado se le ha facturado según ")
                    p.add_run("diferencia de lectura").bold = True
                    p.add_run(f" ({c_str} m³) por motivo que, si bien califica como consumo atípico, el usuario ya no cuenta con el beneficio de protección tarifaria.")
                    
                    p2 = _parrafo_justificado(doc)
                    resolucion = normativa.get('resolucion', 'N° 058-2023-SUNASS-CD')
                    p2.add_run(f"De conformidad con el artículo {normativa.get('articulo', '92')} del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento (aprobado mediante Resolución de Consejo Directivo {resolucion}), la facturación en base al promedio histórico se otorga por una sola vez cada doce (12) meses y como máximo por dos (2) meses consecutivos. ")
                    
                    if "3ra vez" in escenario:
                        p2.add_run("Al registrar el usuario 3 o más periodos atípicos en los últimos 12 meses (registrando eventos previos en los meses de ")
                    else:
                        p2.add_run("Al tratarse de un segundo evento no consecutivo dentro de los últimos 12 meses (registrando un evento atípico previo en el mes de ")
                    
                    p2.add_run(txt_hist).bold = True
                    p2.add_run("), se advierte que dicho volumen obedece a un incremento real en los hábitos de consumo del predio o, en su defecto, a la omisión reiterada de reparación de anomalías en sus instalaciones internas, ")
                    p2.add_run("siendo responsabilidad exclusiva del titular el buen uso del servicio y el mantenimiento de sus redes").bold = True
                    p2.add_run(", lo cual faculta a la EPS a aplicar la facturación por el consumo real medido.")
                
                else:
                    if not ya_explico_perdida:
                        p = _parrafo_justificado(doc)
                        p.add_run(f"El volumen registrado ({c_str} m³) califica como consumo atípico. Sin embargo, ")
                        if "3ra vez" in escenario:
                            p.add_run(f"al registrar el usuario 3 o más periodos atípicos recientes (meses de {txt_hist}), el usuario ya no cuenta con el beneficio de protección tarifaria.")
                        else:
                            p.add_run(f"al tratarse de un segundo evento no consecutivo dentro de los últimos 12 meses (evento previo en {txt_hist}), el usuario ya no cuenta con el beneficio de protección tarifaria.")
                        
                        p.add_run(" Se advierte que dicho volumen obedece a la omisión reiterada de reparación de anomalías internas o incremento de consumo, lo cual faculta a la EPS a aplicar la facturación por el consumo real medido (diferencia de lecturas).")
                        ya_explico_perdida = True
                    else:
                        p = _parrafo_justificado(doc)
                        p.add_run(f"El volumen facturado ({c_str} m³) califica nuevamente como consumo atípico. No obstante, conforme al artículo {normativa.get('articulo', '92')} citado y al registrar el usuario reiterados periodos atípicos en los últimos 12 meses ({txt_hist}), mantiene la pérdida del beneficio protector. En consecuencia, corresponde continuar con la facturación por el consumo real medido.")
                
                _redactar_inspeccion(doc, insp)

            elif "Fuga No Visible - Reparada" in escenario:
                p = _parrafo_justificado(doc)
                p.add_run(f"El volumen registrado ({c_str} m³) CALIFICA como Consumo Atípico. La inspección técnica reveló inicialmente la existencia de ")
                p.add_run("fugas no visibles").bold = True
                p.add_run(", por lo que, conforme al artículo 92.3 del Texto Único Ordenado del Reglamento de Calidad de la Prestación de los Servicios de Saneamiento, se otorgó al usuario un plazo de quince (15) días calendario para su reparación. Realizada la reverificación correspondiente, ")
                p.add_run("se constató que la fuga fue reparada dentro del plazo otorgado").bold = True
                p.add_run(". Al respecto, la norma dispone textualmente que: ")
                p.add_run("“De haberse reparado las fugas, los consumos afectados por dichas fugas deberán facturarse según el promedio histórico de consumos”.").italic = True
                p = _parrafo_justificado(doc)
                p.add_run("Por consiguiente, al haberse subsanado oportunamente la anomalía, corresponde facturar el consumo afectado en base al ")
                p.add_run("promedio histórico.").bold = True

            else:
                p = _parrafo_justificado(doc)
                if params["num_meses"] == 1:
                    p.add_run("Se informa que el consumo de ")
                    p.add_run(f"{c_str} m³").bold = True
                    p.add_run(" CALIFICA como Consumo Atípico").bold = True
                    p.add_run(f", al superar el 100% del promedio ({lp_str} m³) y exceder el umbral de {ta['legal']}. Al no haber superado el límite de 2 meses consecutivos estipulados por el Reglamento de Calidad, el usuario mantiene la protección excepcional. Por tanto, corresponde facturar en base al ")
                    p.add_run("promedio histórico.").bold = True
                else:
                    p.add_run(f"El volumen registrado ({c_str} m³) CALIFICA como Consumo Atípico, al superar el 100% del promedio ({lp_str} m³) y exceder el límite de dos asignaciones ({la_str} m³). Al no haber superado el límite de 2 meses consecutivos, el usuario mantiene la protección excepcional. Por tanto, corresponde facturar en base al promedio histórico.")
                _redactar_inspeccion(doc, insp)

            historial_memoria.append((m_act, y_act, txt_act))
            resumen_lineas.append(f"✅ [{txt_act}] {escenario}")
            log_bd.append([n_informe, suministro, txt_act, c_val, p_val, "SI", escenario, obtener_fecha_espanol(), params.get("usuario_actual", "Sis")])
            
        # =========================================================
        # 3. ESCENARIO RECHAZO: MATEMÁTICAMENTE NO ES ATÍPICO
        # =========================================================
        else:
            if params["num_meses"] == 1 or not ya_explico_rechazo:
                p = _parrafo_justificado(doc)
                if params["num_meses"] == 1:
                    p.add_run("Se informa que tras la evaluación del consumo de ")
                else:
                    p.add_run(f"Tras la evaluación del consumo de ")
                p.add_run(f"{c_str} m³").bold = True
                p.add_run(", se determina que este ")
                p.add_run("NO califica como Consumo Atípico").bold = True
                p.add_run(f", en virtud del artículo {normativa.get('articulo', '92')} del TUO del Reglamento de Calidad de SUNASS, al no cumplirse los requisitos concurrentes de manera conjunta:")
                
                if supera_asig and not supera_prom:
                    _parrafo_justificado(doc, f"Si bien el volumen supera el doble de {ta['detalle']}, NO supera en más del 100% a su promedio histórico. Dado que su promedio es {p_str} m³, el consumo tendría que haber sido superior a {lp_str} m³ para calificar.")
                elif supera_prom and not supera_asig:
                    _parrafo_justificado(doc, f"Si bien el consumo supera su promedio histórico, no supera el umbral de {ta['limite']}. Al ser su consumo ({c_str} m³) menor a dicho límite ({la_str} m³), no procede la atipicidad.")
                else:
                    _parrafo_justificado(doc, f"El consumo no cumple ninguno de los requisitos. No supera en más del 100% a su promedio histórico (cuyo límite es {lp_str} m³) ni alcanza el umbral de {ta['limite']}.")
                
                _parrafo_justificado(doc, "Por tanto, corresponde aplicar la facturación regular conforme a la diferencia de lecturas.")
                ya_explico_rechazo = True
            else:
                p = _parrafo_justificado(doc)
                p.add_run(f"De igual manera, el consumo evaluado en este periodo ({c_str} m³) tampoco cumple con los requisitos concurrentes para ser atípico. Por ende, corresponde continuar aplicando la facturación regular conforme a la diferencia de lecturas.")

            resumen_lineas.append(f"❌ [{txt_act}] NO ATÍPICO")
            log_bd.append([n_informe, suministro, txt_act, c_val, p_val, "NO", "NO ATÍPICO", obtener_fecha_espanol(), params.get("usuario_actual", "Sis")])

    # Nota de diseño: se conserva un espacio en blanco antes de la línea de
    # firma (para la firma física/sello), pero consolidado en un solo lugar
    # en vez de repartido en varios "\n" sueltos entre párrafos, que antes
    # acumulaban espacio de más (con interlineado 1.5) y empujaban el cierre
    # a una segunda página casi vacía.
    _parrafo_justificado(doc, "Es cuanto informo a usted para su conocimiento y fines pertinentes.")
    doc.add_paragraph("Atentamente,")
    p_firma = doc.add_paragraph(f"\n\n_________________________________\n{firmante['nombre']}\n{firmante['cargo']}")
    p_firma.alignment = WD_ALIGN_PARAGRAPH.CENTER

    n_limpio = limpiar_nombre_archivo(n_informe)
    s_limpio = limpiar_nombre_archivo(suministro)
    
    # Nombre de archivo dinámico
    if not tiene_residencial:
        palabra = "Rechazo_NoResidencial"
    else:
        palabra = "Multimes" if params["num_meses"] > 1 else ("Atipico" if al_menos_un_atipico else "NO_Atipico")
        
    ruta_completa = os.path.join(params["ruta_base"], f"informe Nº {n_limpio} {palabra} {s_limpio}.docx")
    doc.save(ruta_completa)

    return ruta_completa, log_bd, "\n".join(resumen_lineas), al_menos_un_atipico