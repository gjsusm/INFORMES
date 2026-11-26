"""
core/autenticacion.py
Autenticación con registro de usuario activo.
Almacena credenciales hasheadas (con sal) en un archivo local, con bloqueo
temporal tras varios intentos fallidos.
"""
import os
import json
import hashlib
import hmac
import secrets
import logging
import datetime

logger = logging.getLogger(__name__)

ARCHIVO_USUARIOS = "usuarios.json"

MAX_INTENTOS_FALLIDOS = 5
MINUTOS_BLOQUEO = 5
PBKDF2_ITERACIONES = 200_000


def _hash_password_legacy(password: str) -> str:
    """Formato antiguo (SHA-256 sin sal). Se conserva únicamente para poder
    seguir verificando credenciales creadas por versiones anteriores del
    sistema; no se usa para generar hashes nuevos."""
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def _generar_salt() -> str:
    return secrets.token_hex(16)


def _hash_password(password: str, salt: str) -> str:
    """Formato vigente: PBKDF2-HMAC-SHA256 con sal individual por usuario."""
    return hashlib.pbkdf2_hmac(
        "sha256", password.encode("utf-8"), salt.encode("utf-8"), PBKDF2_ITERACIONES
    ).hex()


def cargar_usuarios(ruta_base: str) -> dict:
    ruta = os.path.join(ruta_base, ARCHIVO_USUARIOS)
    if not os.path.exists(ruta):
        salt = _generar_salt()
        usuarios_default = {
            "admin": {
                "salt": salt,
                "hash": _hash_password("admin123", salt),
                "nombre_completo": "Administrador",
                "rol": "admin",
                "intentos_fallidos": 0,
                "bloqueado_hasta": None,
            }
        }
        guardar_usuarios(ruta_base, usuarios_default)
        return usuarios_default
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        logger.error(f"Error cargando usuarios: {e}")
        return {}


def guardar_usuarios(ruta_base: str, usuarios: dict):
    """Escritura atómica: se guarda en un temporal y se reemplaza al final,
    para no dejar usuarios.json corrupto si la app se cierra a mitad del
    guardado (por ejemplo, justo al registrar un intento fallido)."""
    ruta = os.path.join(ruta_base, ARCHIVO_USUARIOS)
    ruta_tmp = ruta + ".tmp"
    with open(ruta_tmp, "w", encoding="utf-8") as f:
        json.dump(usuarios, f, ensure_ascii=False, indent=2)
    os.replace(ruta_tmp, ruta)


def _verificar_hash(password: str, registro: dict) -> bool:
    """Soporta el formato vigente (con sal) y, para no romper cuentas creadas
    antes de esta actualización, el formato heredado (SHA-256 sin sal)."""
    if registro.get("salt"):
        return hmac.compare_digest(_hash_password(password, registro["salt"]), registro.get("hash", ""))
    return hmac.compare_digest(_hash_password_legacy(password), registro.get("hash", ""))


def verificar_credenciales(usuario: str, password: str, ruta_base: str) -> tuple:
    """
    Verifica credenciales, respetando el bloqueo temporal tras intentos
    fallidos consecutivos.
    Retorna (ok: bool, nombre_completo: str, mensaje: str)
    """
    usuarios = cargar_usuarios(ruta_base)
    usuario = usuario.strip().lower()

    if usuario not in usuarios:
        return False, "", "Usuario no encontrado."

    registro = usuarios[usuario]

    bloqueado_hasta = registro.get("bloqueado_hasta")
    if bloqueado_hasta:
        try:
            hasta = datetime.datetime.fromisoformat(bloqueado_hasta)
            if datetime.datetime.now() < hasta:
                minutos = int((hasta - datetime.datetime.now()).total_seconds() // 60) + 1
                return False, "", f"Cuenta bloqueada temporalmente por intentos fallidos. Intenta de nuevo en {minutos} min."
        except Exception:
            pass

    if not _verificar_hash(password, registro):
        registro["intentos_fallidos"] = registro.get("intentos_fallidos", 0) + 1
        if registro["intentos_fallidos"] >= MAX_INTENTOS_FALLIDOS:
            registro["bloqueado_hasta"] = (
                datetime.datetime.now() + datetime.timedelta(minutes=MINUTOS_BLOQUEO)
            ).isoformat()
            registro["intentos_fallidos"] = 0
            guardar_usuarios(ruta_base, usuarios)
            return False, "", f"Demasiados intentos fallidos. Cuenta bloqueada por {MINUTOS_BLOQUEO} minutos."
        guardar_usuarios(ruta_base, usuarios)
        return False, "", "Contraseña incorrecta."

    # Login correcto: se reinicia el contador y, si la cuenta todavía usaba el
    # hash antiguo sin sal, se migra de forma transparente al formato vigente.
    registro["intentos_fallidos"] = 0
    registro["bloqueado_hasta"] = None
    if not registro.get("salt"):
        salt = _generar_salt()
        registro["salt"] = salt
        registro["hash"] = _hash_password(password, salt)
        logger.info(f"Hash de '{usuario}' migrado a formato con sal (PBKDF2).")
    guardar_usuarios(ruta_base, usuarios)

    nombre = registro.get("nombre_completo", usuario)
    return True, nombre, f"Bienvenido, {nombre}."


def cambiar_password(usuario: str, password_actual: str,
                      password_nueva: str, ruta_base: str) -> tuple:
    """Cambia la contraseña de un usuario (siempre queda guardada con sal)."""
    usuarios = cargar_usuarios(ruta_base)
    usuario = usuario.strip().lower()

    if usuario not in usuarios:
        return False, "Usuario no encontrado."
    if not _verificar_hash(password_actual, usuarios[usuario]):
        return False, "Contraseña actual incorrecta."
    if len(password_nueva) < 6:
        return False, "La contraseña nueva debe tener al menos 6 caracteres."

    salt = _generar_salt()
    usuarios[usuario]["salt"] = salt
    usuarios[usuario]["hash"] = _hash_password(password_nueva, salt)
    guardar_usuarios(ruta_base, usuarios)
    return True, "Contraseña cambiada correctamente."
