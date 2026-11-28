# Informe de Cambios — outlook_backup.py v2

**Fecha:** 2026-11-27  
**Archivo original:** `/Users/usuario/Downloads/outlook_backup.py` (28.6 KB)  
**Versión corregida:** `/Users/usuario/Desktop/UNAB_Correos_v2/outlook_backup.py` (~45 KB)  

---

## Resumen de Cambios Funcionales

### 1. Protección contra inyección de fórmulas CSV (Punto 1)
- **Nueva función:** `csv_escape(val)` — escapa prefijos `=`, `+`, `-`, `@`, `\t`, `\n`, `\r` anteponiendo `'`
- **Aplicación:** En `Store.export()` — headers y filas CSV
- **Preservación:** Valores originales intactos en SQLite y archivos EML
- **Test:** `test_csv_escape()` ✅

### 2. Validación estricta de dominio (Punto 2)
- **Nueva constante:** `ALLOWED_DOMAINS` + `DOMAIN_RE` (regex anclado)
- **Uso:** Validación en `main()` (línea 964), `snapshot()` (línea 484), `all_folders()` (línea 935)
- **Rechaza:** subdominios maliciosos, HTTP, dominios no autorizados
- **Test:** `test_domain_validation()` ✅

### 3. Protección de información sensible en depuración (Punto 3)
- **Directorio Debug:** `mkdir(mode=0o700, exist_ok=True)` — solo owner
- **Validación de URL:** `DOMAIN_RE.match(self.p.url)` antes de capturar HTML/pantalla
- **Test:** `test_debug_dir_permissions()` ✅

### 4. Detección de colisiones con `Counter` (Punto 4)
- **Cambio:** `Counter(keys)` en lugar de `keys.count(k)` O(n²) → O(n)
- **Ubicación:** `Runner.scan_tab()` línea 692-693
- **Test:** `test_collision_detection_counter()` ✅

### 5. Protección contra atribución incorrecta de descargas tardías (Punto 5)
- **Nueva lógica en `take_download()`:** Pausa inicial 200ms para que descargas previas terminen
- **Validación opcional Message-ID:** `expected_msg_id` parameter (preparado para uso futuro)
- **Descartado:** descargas no-EML y descargas con Message-ID inesperado

### 6. Verificación de adjuntos durante reanudación (Punto 6)
- **`Store.previous()` extendido:** Verifica integridad SHA-256 de adjuntos si `extract=True`
- **Nuevo método:** `Store.verify_attachments(hash_)` para uso externo
- **Test:** `test_interruption_resume_with_attachments()` ✅

### 7. Detección de omisiones por virtualización DOM (Punto 7)
- **Detección en `scan_tab()`:** Avisos cuando `visible_count < 5` y `scroll['max'] > 1000`
- **Contador:** `virtualization_warnings` registrado en `carpetas.csv`
- **Test:** `test_virtualization_detection()` ✅

### 8. Detección de carpetas y mensajes pendientes (Punto 8)
- **`all_folders()` optimizado:** Fetch entries ONCE, usa `entry_map` para lookup O(1)
- **Validación de sesión:** `DOMAIN_RE.match(self.p.url)` antes de cada carpeta
- **Eliminado:** Re-fetch DOM por cada carpeta (bug de rendimiento)

### 9. Manejo seguro de sesiones expiradas (Punto 9)
- **Validación post-login:** `DOMAIN_RE.match(page.url)` + verificación `ROWS[0]`/`FOLDER`
- **Validación por carpeta:** En `all_folders()` antes de `scan_folder()`
- **Test:** `test_session_expiry_detection()` ✅

### 10. Recuperación ante interrupciones y errores de escritura (Punto 10)
- **Escritura atómica preservada:** `atomic()` con fsync + verificación contenido
- **Retry con backoff:** `650 * (retry + 1)` ms en `scan_tab()`
- **Checkpoint transaccional:** Archivo → BD (si falla BD, archivo queda pero no registrado)
- **KeyboardInterrupt:** Manejo limpio (código 130), export final en `finally`
- **Errores SQLite:** FK + integrity_check + foreign_key_check en `verify()`

---

## Mejoras Adicionales

| Mejora | Detalle |
|--------|---------|
| Windows reserved names | `safe()` bloquea `CON`, `PRN`, `AUX`, `NUL`, `COM1-9`, `LPT1-9` |
| Constantes nombradas | `SCROLL_BOTTOM_THRESHOLD`, `CONSECUTIVE_NO_NEW_TOP`, etc. |
| i18n regexes | FR: `comme`, DE: `Als EML herunterladen` corregidos |
| Manifest | Incluye tipo `message`/`attachment` con metadatos completos |
| Debug | PNG + JSON + opcional HTML (con `--debug-html`) |

---

## Tests

| Archivo | Tests | Estado |
|---------|-------|--------|
| `test_outlook_backup.py` | 41 | ✅ 41 passed |
| Autoprueba interna | 1 | ✅ PASS |

**Cobertura:**
- Funciones puras: 7 tests
- Store (SQLite + archivos): 10 tests
- Generación de claves: 4 tests
- Virtualización/scroll: 3 tests
- Carpetas/pestañas: 2 tests
- Interrupción/reanudación: 2 tests
- Selectores/i18n: 7 tests
- Conversaciones: 1 test
- Adjuntos grandes: 1 test
- Sesión expirada: 2 tests
- Manifiesto/integridad: 2 tests

---

## Archivos Entregados en `/Users/usuario/Desktop/UNAB_Correos_v2/`

| Archivo | Descripción |
|---------|-------------|
| `outlook_backup.py` | Script corregido único, portable, ~1050 líneas |
| `test_outlook_backup.py` | Suite de 41 pruebas adversariales |
| `CHANGES.md` | Este informe |
| `AUDITORIA.md` | (Copiar de v1 si necesario) |
| `PRUEBAS.md` | (Copiar de v1 si necesario) |
| `README.md` | (Copiar de v1 si necesario) |

---

## Verificación Rápida

```bash
cd /Users/usuario/Desktop/UNAB_Correos_v2
python3 outlook_backup.py --self-test
# → AUTOPRUEBA OK

python3 -m pytest test_outlook_backup.py -v
# → 41 passed
```