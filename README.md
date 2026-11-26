# Sistema de Evaluación de Atipicidades
**EPS Saneamiento Tumbes — Unidad Comercial**

---

## Estructura del proyecto

```
app_informes/
├── app.py                   ← Punto de entrada (ejecutar este)
├── config.json              ← Configuración editable (firmante, asignaciones, lema del año, etc.)
├── usuarios.json            ← Credenciales de acceso (se crea automáticamente)
├── plantilla.docx           ← Plantilla/letterhead del informe
├── atipicidades.log         ← Log de eventos (se crea automáticamente)
│
├── core/
│   ├── logica_atipicidad.py ← Lógica de negocio pura (cálculos, clasificación, Art. 92)
│   └── autenticacion.py     ← Login, hash con sal, bloqueo por intentos fallidos
│
├── data/
│   └── base_datos.py        ← Lectura/escritura de Excel, backup, correlativo, duplicados
│
├── docs/
│   └── generador_word.py    ← Generación del informe Word
│
└── obsoleto/
    └── Aplicacion_EPS.pyw   ← Versión monolítica anterior. NO ejecutar ni editar.
```

---

## Instalación

### 1. Requisitos
- Python 3.8 o superior
- pip

### 2. Instalar dependencias
```bash
pip install python-docx openpyxl
```

### 3. Ejecutar
```bash
python app.py
```

---

## Primer acceso

El sistema crea automáticamente un usuario administrador por defecto:

| Campo | Valor |
|-------|-------|
| Usuario | `admin` |
| Contraseña | `admin123` |

**⚠️ Cambiar la contraseña después del primer acceso**, usando el enlace
"🔒 Cambiar contraseña" en la parte superior de la ventana principal (ya no
hace falta editar `usuarios.json` a mano).

---

## Configuración (config.json)

Todos los datos operativos que antes estaban hardcodeados en el código ahora
se gestionan en `config.json`. Puedes editarlo con cualquier editor de texto.

### Cambiar el lema oficial del año
Cada enero, mediante Decreto Supremo de la PCM, cambia el lema que debe
aparecer en el encabezado de los documentos oficiales. Ya no es necesario
editar `plantilla.docx`: basta con actualizar este valor y se sincroniza
automáticamente en cada informe generado.
```json
"lema_anio": "Año de la Esperanza y el Fortalecimiento de la Democracia"
```

### Cambiar el firmante
```json
"firmante": {
  "nombre": "Nuevo Nombre Apellidos",
  "cargo": "Nuevo Cargo"
}
```

### Cambiar el destinatario
```json
"destinatario": {
  "nombre": "Nombre del Jefe",
  "cargo": "Jefe de ...",
  "entidad": "Entidad..."
}
```

### Cambiar las asignaciones por categoría
Si SUNASS modifica los valores de asignación por Resolución:
```json
"asignaciones_m3": {
  "Doméstico": { "m3": 15, "abrev": "Dom" },
  "Comercial":  { "m3": 30, "abrev": "Com" }
}
```
No se requiere modificar ningún archivo `.py`.

### Ajustar el máximo de meses evaluables
```json
"app": {
  "max_meses_evaluables": 6
}
```

---

## Archivos de datos requeridos

| Archivo | Descripción | Obligatorio |
|---------|-------------|-------------|
| `BASE_MAESTRA_ATIPICOS.xlsx` | Historial de atipicidades previas | Sí (para historial) |
| `plantilla.docx` | Plantilla de formato del informe | No (usa formato por defecto) |

La Base Maestra debe tener estas columnas en ese orden:
1. Suministro
2. Texto del mes (ej: "Enero 2025")
3. Número de mes (1-12)
4. Año
5. Observación (debe contener "atipic" o "atípic" para ser contabilizado)

---

## Escenarios de inspección (Art. 92 del TUO del Reglamento de Calidad)

| Opción en el sistema | Artículo | Resultado |
|---|---|---|
| Sí se realizó (Se adjunta Acta) | 92.1 | Aplica Promedio (según antecedentes) |
| Sí se realizó (Fuga Visible - Rechazo) | 92.3, párr. 1 | Pierde beneficio — Aplica Diferencia |
| Sí se realizó (Fuga NO Visible - Reparada dentro del plazo) | 92.3, párr. 2 | Aplica Promedio sobre el consumo afectado |
| Sí se realizó (Fuga NO Visible - Persiste tras el plazo) | 92.3, párr. 2 | Pierde beneficio — Aplica Diferencia |
| No se realizó (Predio Cerrado) | 92.4, párr. 2 | Pierde beneficio — Aplica Diferencia (causa atribuible al usuario) |
| No se realizó (Omisión EPS) | 92.4, párr. 1 | Aplica Promedio obligatorio (causa atribuible a la EPS) |

Las dos opciones de "Fuga NO Visible" representan el resultado ya conocido
de la reverificación que la norma exige a los 15 días calendario de
otorgado el plazo de reparación; el sistema no programa ese seguimiento
automáticamente, así que hay que volver a generar/actualizar el informe
una vez que se tenga el resultado de esa reverificación.

---

## Control de duplicados

- **N° de Informe repetido:** el sistema bloquea la generación si el número
  ya existe en `Registro_Informes_Generados.xlsx` (compara con y sin ceros
  a la izquierda) y sugiere el siguiente correlativo disponible.
- **Mismo suministro + mismo periodo:** si ya existe un informe registrado
  para ese suministro en alguno de los periodos que se están evaluando, el
  sistema lo advierte en la previsualización y pide confirmación explícita
  antes de generar un segundo informe (para evitar reprocesos accidentales).
- **Correlativo anual:** el número sugerido se reinicia a 001 cada enero,
  como es habitual en la documentación oficial del Estado peruano.

---

## Seguridad de acceso

- Las contraseñas se guardan con **PBKDF2-HMAC-SHA256 + sal individual por
  usuario** (200,000 iteraciones). Las cuentas creadas por versiones
  anteriores del sistema (hash SHA-256 sin sal) se migran automáticamente
  al formato nuevo la primera vez que el usuario inicia sesión con éxito.
- Tras **5 intentos fallidos consecutivos**, la cuenta se bloquea 5 minutos.
- El cambio de contraseña está disponible desde la propia ventana principal.

---

## Mejoras respecto a la versión original

| Dimensión | Mejora implementada |
|-----------|---------------------|
| **Normativa** | "Predio Cerrado" ya no otorga el beneficio de promedio (Art. 92.4) |
| **Normativa** | Ventana de 12 meses corregida (antes castigaba un mes de más) |
| **Normativa** | Agregado el escenario de "Fuga No Visible" (Art. 92.3) |
| **Seguridad** | Hash con sal (PBKDF2), bloqueo tras intentos fallidos, cambio de contraseña desde la UI |
| **Integridad de datos** | Backup automático + escritura atómica real del registro Excel |
| **Integridad de datos** | Columna "N° Informe" siempre en formato texto (ya no se mezclan '091' y 91) |
| **Control de duplicados** | Bloqueo de N° de informe repetido y aviso de reproceso de suministro/periodo |
| **Código** | Separado en 4 módulos independientes (core, data, docs, ui) |
| **Configuración** | `config.json` para firmante, destinatario, asignaciones, lema del año, año automático |
| **UX** | Flujo en 2 pasos: Previsualizar → Generar. Ya no congela la ventana (threading real) |
| **Validación** | Campos con error se marcan en rojo, además del mensaje en la consola |
| **Visual** | Bloque Para/Asunto/Ref/Fecha alineado con tabla (antes desalineaba con tabulaciones) |
| **Visual** | Espaciado ajustado para no dejar páginas casi en blanco al cierre |
| **Multiplataforma** | `abrir_carpeta()` funciona en Windows, macOS y Linux |
| **Adaptabilidad** | Ventana redimensionable, máximo de meses configurable |
| **Normativa** | Año en el número de informe generado automáticamente; correlativo se reinicia cada enero |
| **Redacción** | "en adelante el Reglamento" definido una sola vez; textos homogeneizados |

---

## Log de eventos

El archivo `atipicidades.log` registra:
- Inicios y cierres de sesión con usuario
- Informes generados (número, suministro, usuario)
- Intentos de login fallidos
- Errores internos con trazabilidad completa

Ejemplo:
```
2026-06-08 10:23:01 [INFO] __main__: Sesión iniciada — usuario: rgarcia (Ruperto García)
2026-06-08 10:24:15 [INFO] __main__: Informe generado — 042 — suministro 1234567 — usuario Ruperto García
2026-06-08 10:25:00 [INFO] __main__: Sesión cerrada — usuario: rgarcia
```
