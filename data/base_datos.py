"""
data/base_datos.py
Módulo de conexión y gestión de Excel para la EPS.
Incluye filtro "anti-ceros" para suministros.
"""
import os
import re
import shutil
import tempfile
import datetime
from openpyxl import load_workbook, Workbook

def buscar_historial_maestra(suministro, ruta_base, nombre_bd="BASE_MAESTRA_ATIPICOS.xlsx"):
    ruta_bd = os.path.join(ruta_base, nombre_bd)
    historial_previo = []
    
    if not os.path.exists(ruta_bd):
        return [], "No se encontró la Base Maestra en la ruta."
        
    try:
        wb = load_workbook(ruta_bd, data_only=True, read_only=True)
        ws = wb.active
        
        # 1. Limpiamos el suministro ingresado por el usuario
        sum_str = str(suministro).strip()
        if sum_str.endswith(".0"):
            sum_str = sum_str[:-2]
            
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None:
                continue
            
            # 2. Leemos el Excel y matamos el "Cero Fantasma" (.0)
            celda_sum = str(row[0]).strip()
            if celda_sum.endswith(".0"):
                celda_sum = celda_sum[:-2]
                
            # 3. Si es el mismo suministro, analizamos su observación
            if celda_sum == sum_str:
                try:
                    mes_num = int(row[2])
                    anio_num = int(row[3])
                    obs = str(row[4]).lower()
                    
                    # Filtro legal: Si dice atípico o promedio, agotó beneficio
                    if "atipic" in obs or "atípic" in obs or "atip." in obs or "promedio" in obs:
                        historial_previo.append((mes_num, anio_num, str(row[1])))
                except Exception:
                    continue
                    
        wb.close()
        
        if len(historial_previo) > 0:
            msg = f"Conectada ({len(historial_previo)} antecedentes legales hallados)"
        else:
            msg = "Conectada (Historial limpio en los últimos 12 meses)"
            
        return historial_previo, msg
        
    except Exception as e:
        return [], f"Error leyendo Excel: {e}"


def _formatear_columna_informe_como_texto(ws):
    """Fuerza la columna A ('N° Informe') a formato texto para que Excel no recorte
    los ceros a la izquierda (ej. '091' -> 91) la próxima vez que alguien abra y
    guarde el archivo manualmente. Esto evitaba que el correlativo quedara con
    tipos de dato mezclados (texto y número) en la misma columna."""
    for fila in ws.iter_rows(min_row=2, max_col=1):
        for celda in fila:
            celda.number_format = '@'
            if celda.value is not None:
                celda.value = str(celda.value)


def guardar_registro_informe(log_bd, ruta_base, nombre_registro="Registro_Informes_Generados.xlsx"):
    """Guarda un registro de todo lo emitido para auditoría OCI/SUNASS.

    Antes de sobrescribir el archivo se crea una copia de respaldo
    (<nombre>_backup.xlsx) y la escritura final se hace de forma atómica
    (se guarda en un archivo temporal y luego se reemplaza con os.replace),
    para que un cierre inesperado a mitad del guardado no deje el registro
    de auditoría corrupto o a medio escribir."""
    ruta_reg = os.path.join(ruta_base, nombre_registro)
    nombre_sin_ext, ext = os.path.splitext(nombre_registro)
    ruta_backup = os.path.join(ruta_base, f"{nombre_sin_ext}_backup{ext}")

    try:
        if not os.path.exists(ruta_reg):
            wb = Workbook()
            ws = wb.active
            ws.append(["N° Informe", "Suministro", "Periodo", "Consumo (m3)", "Promedio (m3)", "Es Atípico", "Escenario / Dictamen", "Fecha", "Usuario"])
        else:
            # Backup automático del estado previo, antes de tocar nada.
            try:
                shutil.copy2(ruta_reg, ruta_backup)
            except Exception as e:
                return f"Error: no se pudo crear el backup previo, se cancela el guardado por seguridad ({e})."
            wb = load_workbook(ruta_reg)
            ws = wb.active

        for fila in log_bd:
            ws.append(fila)

        _formatear_columna_informe_como_texto(ws)

        # Escritura atómica: se guarda a un temporal en la misma carpeta y luego
        # se reemplaza el archivo final en una sola operación de sistema de archivos.
        fd, ruta_tmp = tempfile.mkstemp(suffix=ext, dir=ruta_base)
        os.close(fd)
        wb.save(ruta_tmp)
        os.replace(ruta_tmp, ruta_reg)

        return "Registro guardado correctamente en la BD de Auditoría (con backup previo)."
    except Exception as e:
        return f"Error al guardar registro: {e}"


def _extraer_anio_de_fecha(fecha_valor):
    """Extrae el año (4 dígitos) del texto de fecha en español guardado en el
    registro, ej: '23 de septiembre de 2026' -> 2026. Si no puede determinarlo
    (formato antiguo o celda vacía), retorna None."""
    if not fecha_valor:
        return None
    match = re.search(r'(\d{4})', str(fecha_valor))
    return int(match.group(1)) if match else None


def obtener_siguiente_numero_informe(ruta_base, nombre_registro="Registro_Informes_Generados.xlsx"):
    """Calcula automáticamente el correlativo del oficio.

    El correlativo se reinicia cada año (práctica administrativa habitual en
    los documentos oficiales del Estado peruano: 001-2026, 001-2027, ...), por
    lo que solo se consideran las filas del registro cuya fecha de emisión
    corresponde al año en curso. Si una fila antigua no trae un año
    reconocible, se cuenta igual por seguridad, para nunca repetir un número
    ya usado."""
    ruta_reg = os.path.join(ruta_base, nombre_registro)
    anio_actual = datetime.datetime.now().year
    try:
        if not os.path.exists(ruta_reg):
            return "001"

        wb = load_workbook(ruta_reg, read_only=True, data_only=True)
        ws = wb.active
        max_num = 0

        for row in ws.iter_rows(min_row=2, max_col=8, values_only=True):
            if not row[0]:
                continue
            anio_fila = _extraer_anio_de_fecha(row[7]) if len(row) > 7 else None
            if anio_fila is not None and anio_fila != anio_actual:
                continue
            try:
                num = int(str(row[0]).split('-')[0])
                if num > max_num:
                    max_num = num
            except Exception:
                pass

        wb.close()
        return f"{max_num + 1:03d}"
    except Exception:
        return "001"


def numero_informe_ya_existe(ruta_base, n_informe, nombre_registro="Registro_Informes_Generados.xlsx"):
    """Verifica si el N° de informe ingresado ya fue usado antes en el registro
    (compara sin ceros a la izquierda, para que '91' y '091' se detecten como
    el mismo número). Esto evita que un número tipeado o editado a mano
    pise/duplique un informe ya emitido."""
    ruta_reg = os.path.join(ruta_base, nombre_registro)
    if not os.path.exists(ruta_reg):
        return False
    objetivo = str(n_informe).strip().split('-')[0].lstrip("0") or "0"
    try:
        wb = load_workbook(ruta_reg, read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
            if row[0] is None:
                continue
            actual = str(row[0]).strip().split('-')[0].lstrip("0") or "0"
            if actual == objetivo:
                wb.close()
                return True
        wb.close()
    except Exception:
        return False
    return False


def buscar_periodos_duplicados(ruta_base, suministro, periodos_txt, nombre_registro="Registro_Informes_Generados.xlsx"):
    """Verifica si el suministro ya tiene un informe generado para alguno de los
    periodos que se están por procesar. Retorna la lista de periodos que ya
    estaban registrados previamente (posible reproceso accidental del mismo caso)."""
    ruta_reg = os.path.join(ruta_base, nombre_registro)
    if not os.path.exists(ruta_reg):
        return []
    sum_str = str(suministro).strip()
    encontrados = []
    try:
        wb = load_workbook(ruta_reg, read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, max_col=3, values_only=True):
            if not row[0]:
                continue
            if str(row[1]).strip() == sum_str and row[2] in periodos_txt and row[2] not in encontrados:
                encontrados.append(row[2])
        wb.close()
    except Exception:
        return []
    return encontrados


def validar_suministro(suministro_raw):
    """Evita que el digitador ponga símbolos raros en el suministro."""
    val = str(suministro_raw).strip()
    if not val:
        return False, "", "El suministro no puede estar vacío."
    if not re.match(r'^[A-Za-z0-9\-]+$', val):
        return False, "", "El suministro contiene caracteres inválidos."
    return True, val, "OK"