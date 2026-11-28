# Auditoría Adversarial de outlook_backup.py

**Fecha:** 2026-11-27  
**Script original:** /Users/usuario/Downloads/outlook_backup.py  
**Proyecto:** /Users/usuario/Desktop/UNAB_Correos/

---

## Resumen Ejecutivo

El script tiene una base sólida pero presenta **vulnerabilidades críticas y de alta severidad** que pueden causar:
- **Pérdida silenciosa de correos** (virtualización de listas, colisiones de claves débiles)
- **Corrupción de evidencia** (verificación SHA-256 incompleta, adjuntos sin integridad)
- **Falsos positivos de "respaldo completo"** (detección de fin de lista no fiable)
- **Fallos de reanudación** (identificadores inestables, no hay checkpoint atómico)

---

## Hallazgos Clasificados por Severidad

### 🔴 CRÍTICO — Pérdida silenciosa de correos / Corrupción de evidencia

| ID | Vulnerabilidad | Causa | Corrección |
|----|----------------|-------|------------|
| C-01 | **Virtualización de listas no manejada** | `scroll` solo avanza 68% del viewport; Outlook recicla DOM elements. Filas fuera del viewport no se renderizan → nunca se ven ni descargan. | Implementar scroll incremental con detección de nuevos elementos y espera de renderizado; usar `data-message-id` estable cuando exista. |
| C-02 | **Colisiones de claves débiles (`weak:`)** | `key()` usa `aria-posinset` + texto visible truncado. Mensajes distintos con mismo asunto/remitente/fecha → misma clave → uno se omite silenciosamente. | Rechazar claves `weak:` para deduplicación; solo usar `stable:` (data-message-id, data-item-id). Para `weak:`: registrar como `ambiguous` y no omitir. |
| C-03 | **Fin de lista declarado sin verificación servidor** | `idle>=4` con `sig==last` declara `end_observed`. Outlook puede cargar más al hacer scroll adicional; no hay confirmación de "no hay más mensajes en servidor". | Nunca declarar `end_observed` automático. Requerir acción del usuario o indicador UI explícito ("No hay más mensajes"). Estado por defecto: `partial_unverified`. |
| C-04 | **Adjuntos `message/rfc822` (EML embebidos) no verificados** | `part.get_payload()` para `message/rfc822` asume estructura `[0]`; si hay multipart anidado, extrae bytes incorrectos. No hay SHA-256 del EML original embebido. | Recursar en `message/rfc822` preservando bytes crudos; calcular SHA-256 del EML embebido completo; guardar como adjunto `.eml` separado. |
| C-05 | **Path traversal en nombres de adjuntos** | `safe()` reemplaza `\\/:*?"<>|` pero no `..` ni rutas absolutas. Adjunto `../../etc/passwd` → escritura fuera de `Adjuntos/`. | `safe()` debe normalizar `Path(name).name` y rechazar `..` y separadores de ruta. |

---

### 🟠 ALTO — Fallos de reanudación / Integridad de evidencia

| ID | Vulnerabilidad | Causa | Corrección |
|----|----------------|-------|------------|
| A-01 | **Reanudación confunde pendientes con descargados** | `previous()` solo verifica `stable:`. Claves `weak:` siempre retornan `False` → re-descarga duplicados innecesarios, o peor: si colisionan, omite mensajes nuevos. | `previous()` debe verificar existencia en `locations` por hash, no por clave. Guardar `ui_key` solo para auditoría; deduplicar por hash de contenido. |
| A-02 | **No hay checkpoint atómico por mensaje** | `save()` hace INSERT en `messages`, `locations`, `attachments`, `attempts` en una transacción, pero si falla tras `atomic()` (escritura archivo) y antes de commit → archivo huérfano sin registro BD. | Escribir archivo **después** de commit BD exitoso, o usar WAL + checkpoint explícito. Mejor: transacción BD primero, luego archivo atómico. |
| A-03 | **Verificación SHA-256 no cubre todos los archivos** | `verify()` revisa `messages.path` y `attachments.path`, pero no verifica que **todos** los archivos en `Originales/` y `Adjuntos/` estén en BD (archivos huérfanos). | Agregar escaneo recursivo de `Originales/` y `Adjuntos/` comparando con BD; reportar archivos extraviados y huérfanos. |
| A-04 | **Descarga EML no valida correspondencia 1:1 con fila** | `take_download()` toma `downloads[start]` — si hay descarga retrasada del mensaje anterior, se atribuye al actual. | Esperar descarga con `suggested_filename` coincidente; validar `Message-ID` del EML contra fila si posible. |
| A-05 | **Selectores frágiles y específicos de versión** | `ROWS` tiene 10 selectores hardcodeados; Outlook Web cambia `data-testid` frecuente. No hay detección de selector roto hasta que `rows()` retorna vacío. | Validar selectores al inicio contra DOM real; loguear cuál funciona; permitir `--row-selector` override; fallback a heurística ARIA (`role=listitem` + `data-item-id`). |

---

### 🟡 MEDIO — Robustez operativa / Completitud

| ID | Vulnerabilidad | Causa | Corrección |
|----|----------------|-------|------------|
| M-01 | **Carpetas no detectadas: Prioritarios/Otros como pestañas, no carpetas** | `tabs()` detecta pestañas Focused/Other, pero `scan_folder()` itera carpetas del árbol lateral. Prioritarios/Otros son vistas de **Entrada**, no carpetas separadas. | Tratar `Focused`/`Other` como sub-vistas de `Entrada`; escanear ambas pestañas dentro de carpeta `Entrada`. |
| M-02 | **Carpetas anidadas con nombres repetidos** | `folder_entries()` usa `name` + `id` para identificar; si dos subcarpetas en ramas distintas tienen mismo nombre y `id` vacío → `matches` >1 → error "no identificable". | Usar ruta completa (`path`) como clave; `data-folder-id` cuando exista; si no, `aria-owns` / posición en árbol. |
| M-03 | **No detecta: Enviados, Borradores, Eliminados, Junk, Archive** | `GROUP` regex excluye "Carpetas", "Folders", "Grupos" pero no filtra carpetas de sistema por nombre localizado. Nombres en español/inglés varían. | Lista canónica de carpetas de sistema por `data-folder-id` conocido (ej. `msgfolderroot` children bien conocidos) o heurística multi-idioma ampliada. |
| M-04 | **Conversaciones agrupadas: solo exporta último mensaje** | Outlook agrupa por conversación por defecto. `rows()` ve un elemento por conversación. No hay lógica para expandir conversación y descargar cada mensaje. | Detectar `aria-expanded="false"` en filas de conversación; expandir (`click` o `Enter`); iterar mensajes internos; marcar `conversation_id` en BD. |
| M-05 | **Sesión expirada / MFA / popups no manejados** | `page.goto()` espera `domcontentloaded`; si hay MFA o expiry, script pausa en `input()` pero no valida estado de sesión tras login. | Post-login: verificar `page.url` y presencia de elementos de buzón; detectar iframes MFA; reintentar navegación a `URL` tras login. |
| M-06 | **Descargas lentas/fallidas: timeout fijo** | `take_download()` usa `a.timeout` (default 45s). Red lenta o archivo grande → timeout falso → error "no llegó evento". | Timeout adaptativo: `max(a.timeout, size_estimate/1MB*5)`; progreso visible; reintento con `resume` si navegador soporta. |
| M-07 | **No hay límite de memoria para adjuntos grandes** | `part.get_payload(decode=True)` carga todo en RAM. Adjunto >1GB → OOM en 16GB. | Streaming: `part.iter_bytes()` o escribir a tempfile por chunks; límite configurable `--max-attachment-mb`. |

---

### 🟢 BAJO — Usabilidad / Observabilidad

| ID | Vulnerabilidad | Causa | Corrección |
|----|----------------|-------|------------|
| L-01 | **Logs no estructurados para auditoría posterior** | `logging` usa formato texto; `attempts` y `scans` en BD pero sin correlación temporal fácil. | JSON logging opcional (`--log-json`); campos `trace_id` por ejecución. |
| L-02 | **Falta manifiesto de integridad exportable** | `export()` genera CSVs pero no `manifest.json` con SHA-256 de cada archivo + conteos. | Generar `manifest.json` con `{files:[{path,sha256,bytes}], totals:{messages,attachments,folders}}`. |
| L-03 | **`--verify` no verifica esquema BD** | Solo verifica hashes; no detecta filas huérfanas en `locations` sin `messages`, o `attachments` sin `messages`. | `verify()`: `PRAGMA integrity_check`; FK checks; conteos cruzados. |
| L-04 | **No hay dry-run / simulación** | No se puede probar selectores y flujo sin descargar. | `--dry-run`: recorre carpetas, lista filas, muestra claves, no descarga. |
| L-05 | **Mensajes de error en español hardcodeados** | Regex `DOWNLOAD`, `EML`, `FILE`, `MORE`, `EMPTY`, `GROUP`, `TABS` asumen español/inglés. Outlook en otros idiomas falla. | Cargar locale desde `page.locale` o `--locale`; patrones por idioma en JSON externo. |

---

## Pruebas Adversariales Requeridas (no ejecutadas aún)

| Escenario | Qué verifica | Estado |
|-----------|--------------|--------|
| 1000 mensajes con virtualización | Scroll incremental, sin pérdida | ⏳ Pendiente |
| Metadatos idénticos, mensajes distintos | Colisiones `weak:` detectadas | ⏳ Pendiente |
| Carpetas vacías + anidadas 5 niveles | Detección completa árbol | ⏳ Pendiente |
| Descarga lenta (throttle 50KB/s) | Timeout adaptativo, reintento | ⏳ Pendiente |
| HTML, Unicode, MIME multipart, adjunto 100MB | Parsing, streaming, SHA-256 | ⏳ Pendiente |
| EML embebido en EML (adjunto message/rfc822) | Recursión, integridad bytes | ⏳ Pendiente |
| Interrupción (Ctrl+C) en mensaje 500/1000 | Reanudación sin pérdida/duplicados | ⏳ Pendiente |
| Selector `data-testid` cambiado | Fallback heurístico funciona | ⏳ Pendiente |
| Sesión expirada tras 30 min | Detección, re-login guiado | ⏳ Pendiente |
| EML previo corrupto (truncado) | `verify()` detecta, `--redownload` repara | ⏳ Pendiente |

---

## Plan de Corrección Priorizado

1. **Fase 1 (Crítico):** C-01, C-02, C-03, C-04, C-05 — Pérdida de datos / integridad
2. **Fase 2 (Alto):** A-01, A-02, A-03, A-04, A-05 — Reanudación / selectores
3. **Fase 3 (Medio):** M-01..M-07 — Completitud carpetas, conversaciones, robustez
4. **Fase 4 (Bajo):** L-01..L-05 — Observabilidad, usabilidad, multi-idioma

---

## Evidencia de Autoprueba Actual

```
python3 outlook_backup.py --self-test
→ AUTOPRUEBA OK: EML, adjuntos, SHA-256, deduplicación, SQLite FTS, reanudación y CSV.
```

**Nota:** La autoprueba usa `EmailMessage` sintético, **no** prueba Playwright, virtualización, selectores reales, ni descargas. No valida los hallazgos críticos arriba.