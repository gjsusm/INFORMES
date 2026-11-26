"""
core/logica_atipicidad.py
Lógica de negocio pura para evaluación de consumos atípicos.
"""
import re
import datetime

MESES_ES = {
    'ene': 1, 'feb': 2, 'mar': 3, 'abr': 4, 'may': 5, 'jun': 6,
    'jul': 7, 'ago': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dic': 12
}
NOMBRES_MESES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre"
}

def formato_numero(n: float):
    return int(n) if float(n).is_integer() else n

def obtener_fecha_espanol() -> str:
    hoy = datetime.datetime.now()
    return f"{hoy.day} de {NOMBRES_MESES[hoy.month].lower()} de {hoy.year}"

def obtener_anio_actual() -> int:
    return datetime.datetime.now().year

def parse_periodo(val_str: str):
    val_clean = str(val_str).strip().lower().replace('-', ' ').replace('/', ' ')
    match = re.match(r'^(\d{4})(\d{2})$', val_clean)
    if match:
        y, m = int(match.group(1)), int(match.group(2))
        if 1 <= m <= 12: return m, y, f"{NOMBRES_MESES[m]} {y}"

    match = re.search(r'([a-záéíóú]{3,})\s*(\d{2,4})', val_clean)
    if match:
        m = MESES_ES.get(match.group(1)[:3], 0)
        y = int(match.group(2))
        if y < 100: y += 2000
        if m > 0: return m, y, f"{NOMBRES_MESES[m]} {y}"

    match = re.search(r'\b(\d{1,2})\s+(\d{2,4})\b', val_clean)
    if match:
        m, y = int(match.group(1)), int(match.group(2))
        if y < 100: y += 2000
        if 1 <= m <= 12: return m, y, f"{NOMBRES_MESES[m]} {y}"
    return 0, 0, ""

def calcular_asignacion(cantidades: dict, asignaciones_cfg: dict) -> tuple:
    total_unidades = 0
    asig_total = 0.0
    detalles = []
    for categoria, cfg in asignaciones_cfg.items():
        cantidad = cantidades.get(categoria, 0)
        if cantidad > 0:
            m3_unit = cfg["m3"]
            asig_total += cantidad * m3_unit
            total_unidades += cantidad
            nombre_plural = "unidad" if cantidad == 1 else "unidades"
            detalles.append(f"{cantidad} {nombre_plural} {categoria}(s) de {m3_unit} m³")
    limite_asig = asig_total * 2
    return total_unidades, asig_total, limite_asig, detalles

def evaluar_atipicidad(consumo: float, promedio: float, limite_asig: float) -> tuple:
    limite_promedio = promedio * 2
    supera_prom = consumo > limite_promedio
    supera_asig = consumo >= limite_asig
    es_atipico = supera_prom and supera_asig
    return es_atipico, supera_prom, supera_asig, limite_promedio

def clasificar_escenario(historial_valido: list, normativa_cfg: dict, estado_inspeccion: str) -> str:
    """Evalúa normativamente qué beneficio o castigo le corresponde al usuario,
    conforme al artículo 92 (numerales 92.3 y 92.4) del TUO del Reglamento de Calidad."""

    # 92.4, primer párrafo: la EPS no inspecciona por su propia responsabilidad -> pierde el
    # derecho a cobrar diferencia y factura obligatoriamente por promedio.
    if "Omisión" in estado_inspeccion:
        return "Omisión de Inspección (Aplica Promedio Obligatorio)"

    # 92.4, segundo párrafo: la inspección no pudo hacerse por causa atribuible al usuario
    # (predio cerrado/inaccesible) -> se factura por diferencia de lecturas, SIN importar si
    # era la primera vez. Antes de esta corrección, este caso caía en el flujo genérico y
    # podía terminar otorgando el beneficio de promedio, lo cual contradice la norma.
    if "Predio Cerrado" in estado_inspeccion:
        return "Predio Cerrado (Pierde Beneficio - Aplica Diferencia)"

    # 92.3, primer párrafo: fuga visible -> pierde el beneficio, aplica diferencia.
    if "Fuga Visible" in estado_inspeccion:
        return "Fuga Visible (Pierde Beneficio - Aplica Diferencia)"

    # 92.3, segundo párrafo: fuga NO visible. Se otorgan 15 días calendario para reparar y
    # luego se reverifica. Si persiste, aplica diferencia; si se reparó, el consumo afectado
    # se factura por promedio histórico.
    if "Fuga NO Visible" in estado_inspeccion:
        if "Persiste" in estado_inspeccion:
            return "Fuga No Visible - Persiste (Pierde Beneficio - Aplica Diferencia)"
        return "Fuga No Visible - Reparada (Aplica Promedio)"

    dif_list = [x[0] for x in historial_valido]

    if len(dif_list) == 0:
        return "1ra vez (Aplica Promedio)"

    if len(dif_list) == 1 and 1 in dif_list:
        return "2da vez CONSECUTIVA (Aplica Promedio)"

    if len(dif_list) == 1:
        return "2da vez NO CONSECUTIVA (Aplica Diferencia)"

    return "3ra vez a más (Aplica Diferencia)"

def filtrar_historial_valido(historial: list, m_actual: int, y_actual: int, ventana_meses: int = 12) -> list:
    """El artículo 92.3 establece que el cómputo de los 12 meses se inicia incluyendo el
    primer mes en que se configuró el atípico; es decir, la ventana cubre 12 meses en total
    (el mes del evento + los 11 siguientes). Por eso el límite superior es estrictamente
    menor a `ventana_meses`: al mes 12 exacto el ciclo anterior ya terminó y corresponde un
    beneficio nuevo. (Antes se usaba `<= ventana_meses`, lo que extendía el castigo un mes de más.)"""
    resultado = []
    for hm, hy, htxt in historial:
        meses_dif = (y_actual - hy) * 12 + (m_actual - hm)
        if 0 < meses_dif < ventana_meses:
            resultado.append((meses_dif, htxt))
    return resultado

def validar_periodos_sin_duplicados(periodos: list) -> tuple:
    vistos = set()
    for m, y, txt in periodos:
        clave = (m, y)
        if clave in vistos: return False, f"El periodo {txt} aparece duplicado."
        vistos.add(clave)
    return True, ""