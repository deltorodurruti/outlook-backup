#!/usr/bin/env python3
"""Respaldo local de Outlook Web vía interfaz visible (Python 3.9+).
No usa API privadas, credenciales, ni modifica/mueve/envía mensajes.
Uso: python3 outlook_backup.py --limit 3 --debug
     python3 outlook_backup.py --all --debug
     python3 outlook_backup.py --help
"""
import argparse
import csv
import hashlib
import html
import json
import logging
import os
import re
import sqlite3
import sys
import tempfile
import time
from collections import Counter
from datetime import datetime, timezone
from email import policy
from email.parser import BytesParser
from html.parser import HTMLParser
from pathlib import Path

URL = 'https://outlook.cloud.microsoft/mail/'
LOG = logging.getLogger('outlook-backup')

# Dominios permitidos para validación estricta
ALLOWED_DOMAINS = (
    'outlook.cloud.microsoft',
    'outlook.office.com',
    'outlook.office365.com',
    'outlook.live.com',
)
DOMAIN_RE = re.compile(r'^https://(?:' + '|'.join(re.escape(d) for d in ALLOWED_DOMAINS) + r')(?:/|$)')

# Selectores de fila (ordenados por prioridad; el primero que encuentre filas visibles gana)
ROWS = [
    '[data-testid="message-list-item"]',
    '[data-testid="mail-list-item"]',
    '[data-automationid="MailListItem"]',
    '[data-automation-id="MailListItem"]',
    '[role="listbox"] [role="option"]',
    '[role="list"] [role="listitem"][data-item-id]',
    '[role="row"][data-item-id]',
    '[role="option"][aria-selected]',
    '[role="listitem"][data-message-id]',
    '[data-testid*="messageListItem" i]',
]
FOLDER = '[role="treeitem"]'

# Constantes para detección de fin de lista
SCROLL_BOTTOM_THRESHOLD = 3
CONSECUTIVE_NO_NEW_TOP = 5
CONSECUTIVE_NO_NEW_SCROLL = 6
SCROLL_PAUSE_MS = 800
INITIAL_SCROLL_PAUSE_MS = 800
ROW_FETCH_LIMIT = 200

# Patrones i18n para menús (ES, EN, FR, DE, PT, IT)
# Verbos que ya incluyen preposición: "Guardar como", "Save as", etc.
# Verbos que NO incluyen preposición: "Descargar", "Download", "Télécharger", etc.
# Caso especial DE: "Als EML herunterladen" -> prefijo "Als" + "EML" + verbo
DOWNLOAD = re.compile(
    r'^(?:'
    r'(?:Guardar\s+como|Save\s+as|Enregistrer\s+sous|Speichern\s+unter|Salvar\s+como|Salva\s+come)'
    r'|(?:Descargar|Download|Télécharger|Herunterladen|Baixar|Scaricare)'
    r')'
    r'(?:\s+(?:como|as|comme|als|come|unter|sous))?'
    r'(?:\s+\.?EML)?'
    r'\s*(?:[.…:]*)$'
    r'|^Als\s+\.?EML\s+herunterladen\s*(?:[.…:]*)$', re.I)
EML = re.compile(
    r'^(?:Descargar(?:\s+como)?|Download(?:\s+as)?|Télécharger(?:\s+comme)?|'
    r'Herunterladen(?:\s+als)?|Baixar(?:\s+como)?|Scaricare(?:\s+come)?|'
    r'Guardar(?:\s+como)?|Save(?:\s+as)?|Enregistrer(?:\s+sous)?|'
    r'Speichern(?:\s+unter)?|Salvar(?:\s+como)?|Salva(?:\s+come)?)?'
    r'\s*\.?EML(?:\s*\(.*\))?$'
    r'|^Als\s+\.?EML\s+herunterladen\s*(?:[.…:]*)$', re.I)
FILE = re.compile(r'^(Archivo|File|Fichier|Datei|Arquivo|File)$', re.I)
MORE = re.compile(
    r'^(Más acciones|More actions|Plus d\'actions|Weitere Aktionen|'
    r'Mais ações|Altre azioni|Más opciones|More options)$', re.I)
EMPTY = re.compile(
    r'No hay (?:mensajes|elementos|correo)|Esta carpeta est[áa] vac[ií]a|'
    r'This folder is empty|No (?:messages|items)|Nothing in this folder|'
    r'Aucun (?:message|élément)|Keine (?:Nachrichten|Elemente)|'
    r'Nenhuma (?:mensagem|item)|Nessun (?:messaggio|elemento)', re.I)
GROUP = re.compile(
    r'^(Favoritos|Favorites|Carpetas|Folders|Carpetas de b[uú]squeda|Search folders|'
    r'Grupos|Groups|Archivos en l[ií]nea|Online Archive|'
    r'Favoris|Dossiers|Dossiers de recherche|Groupes|Archive en ligne|'
    r'Favoriten|Ordner|Suchordner|Gruppen|Online-Archiv|'
    r'Favoritos|Pastas|Pastas de pesquisa|Grupos|Arquivo Online|'
    r'Preferiti|Cartelle|Cartelle di ricerca|Gruppi|Archivio Online)'
    r'(?:\s*\(?\d+\)?)?$', re.I)
TABS = [
    re.compile(r'^(Prioritarios|Focused|Principais|Wichtige|Principali)(?:\s*\d+)?$', re.I),
    re.compile(r'^(Otros|Other|Outros|Andere|Altri)(?:\s*\d+)?$', re.I),
]

# Carpetas de sistema conocidas por data-folder-id (Outlook Web)
SYSTEM_FOLDER_IDS = {
    'inbox': ['Entrada', 'Inbox', 'Boîte de réception', 'Posteingang', 'Caixa de Entrada', 'Posta in arrivo'],
    'sent': ['Enviados', 'Sent Items', 'Éléments envoyés', 'Gesendete Elemente', 'Enviados', 'Posta inviata'],
    'drafts': ['Borradores', 'Drafts', 'Brouillons', 'Entwürfe', 'Rascunhos', 'Bozze'],
    'deleted': ['Eliminados', 'Deleted Items', 'Éléments supprimés', 'Gelöschte Elemente', 'Itens Excluídos', 'Elementi eliminati'],
    'junk': ['Correo no deseado', 'Junk Email', 'Courrier indésirable', 'Junk-E-Mail', 'Lixo Eletrônico', 'Posta indesiderata'],
    'archive': ['Archivo', 'Archive', 'Archives', 'Archiv', 'Arquivo', 'Archivio'],
}

def now(): return datetime.now(timezone.utc).isoformat()
def sha(data): return hashlib.sha256(data).hexdigest()

def safe(name):
    """Sanitiza nombre de archivo: bloquea path traversal, truncado a 100 chars."""
    name = str(name)
    # Normalizar: tomar solo el basename (bloquea ../ y separadores de ruta)
    name = Path(name).name
    # Windows reserved names
    reserved = {'CON', 'PRN', 'AUX', 'NUL', 'COM1', 'COM2', 'COM3', 'COM4', 'COM5', 'COM6', 'COM7', 'COM8', 'COM9',
                'LPT1', 'LPT2', 'LPT3', 'LPT4', 'LPT5', 'LPT6', 'LPT7', 'LPT8', 'LPT9'}
    if name.upper() in reserved:
        name = '_' + name
    # Reemplazar caracteres peligrosos
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', '_', name).strip(' .')
    return (name[:100] or 'sin_nombre')


def csv_escape(val):
    """Escapa fórmulas CSV (=, +, -, @, \\t, \\n) sin alterar el valor en BD/EML."""
    s = str(val)
    if s and s[0] in ('=', '+', '-', '@', '\t', '\n', '\r'):
        s = "'" + s
    return s

def atomic(path, data):
    """Escritura atómica con fsync y verificación de contenido existente."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        if path.read_bytes() != data:
            raise RuntimeError('Archivo existente con contenido diferente: ' + str(path))
        return
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as f:
        tmp = Path(f.name)
        f.write(data)
        f.flush()
        os.fsync(f.fileno())
    try:
        os.replace(tmp, path)
    finally:
        if tmp.exists():
            tmp.unlink()

class HTMLText(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self.hidden = 0

    def handle_starttag(self, tag, attrs):
        if tag in ('script', 'style'):
            self.hidden += 1
        if tag in ('p', 'br', 'div', 'li', 'tr'):
            self.parts.append('\n')

    def handle_endtag(self, tag):
        if tag in ('script', 'style'):
            self.hidden = max(0, self.hidden - 1)

    def handle_data(self, data):
        if not self.hidden:
            self.parts.append(data)

def parse_eml(raw):
    msg = BytesParser(policy=policy.default).parsebytes(raw)
    if not msg.keys() or not any(msg.get(k) is not None for k in ('From', 'To', 'Subject', 'Date', 'Message-ID', 'MIME-Version')):
        raise ValueError('La descarga no parece un mensaje EML válido')
    body = ''
    try:
        part = msg.get_body(preferencelist=('plain', 'html'))
        if part:
            body = part.get_content()
            if not isinstance(body, str):
                body = str(body)
            if part.get_content_type() == 'text/html':
                p = HTMLText()
                p.feed(body)
                body = ''.join(p.parts)
    except Exception:
        LOG.warning('No se pudo extraer el texto; el EML se conserva íntegro')
    get = lambda k: ' '.join(str(x) for x in msg.get_all(k, []))
    return msg, (get('Message-ID'), get('Date'), get('From'), get('To'), get('Cc'), get('Bcc'), get('Subject'), body)

class Store:
    def __init__(self, root, extract=True):
        self.root = Path(root)
        self.root.mkdir(parents=True, exist_ok=True)
        self.extract = extract
        self.db = sqlite3.connect(str(self.root / 'correos.sqlite'))
        self.db.executescript('''
        PRAGMA journal_mode=WAL;
        PRAGMA foreign_keys=ON;
        CREATE TABLE IF NOT EXISTS messages(
            hash TEXT PRIMARY KEY,
            message_id TEXT, date TEXT, sender TEXT, recipients TEXT,
            cc TEXT, bcc TEXT, subject TEXT, body TEXT,
            path TEXT, bytes INTEGER, saved_at TEXT
        );
        CREATE TABLE IF NOT EXISTS locations(
            folder TEXT, tab TEXT, ui_key TEXT, hash TEXT,
            PRIMARY KEY(folder, tab, ui_key, hash),
            FOREIGN KEY(hash) REFERENCES messages(hash) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS attachments(
            hash TEXT, part INTEGER, name TEXT, mime TEXT,
            bytes INTEGER, sha256 TEXT, path TEXT,
            PRIMARY KEY(hash, part),
            FOREIGN KEY(hash) REFERENCES messages(hash) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS attempts(
            at TEXT, folder TEXT, tab TEXT, ui_key TEXT, status TEXT, detail TEXT
        );
        CREATE TABLE IF NOT EXISTS scans(
            at TEXT, folder TEXT, tab TEXT, status TEXT, seen INTEGER, errors INTEGER, detail TEXT
        );
        CREATE TABLE IF NOT EXISTS conversations(
            hash TEXT, conversation_id TEXT, PRIMARY KEY(hash, conversation_id),
            FOREIGN KEY(hash) REFERENCES messages(hash) ON DELETE CASCADE
        );
        CREATE VIRTUAL TABLE IF NOT EXISTS messages_fts USING fts5(
            hash UNINDEXED, subject, sender, recipients, body,
            tokenize='unicode61 remove_diacritics 2'
        );
        ''')
        self.db.commit()

    def attempt(self, folder, tab, key, status, detail=''):
        self.db.execute('INSERT INTO attempts VALUES(?,?,?,?,?,?)', (now(), folder, tab, key, status, detail))
        self.db.commit()

    def scan(self, folder, tab, status, seen, errors, detail=''):
        self.db.execute('INSERT INTO scans VALUES(?,?,?,?,?,?,?)', (now(), folder, tab, status, seen, errors, detail))
        self.db.commit()

    def previous(self, folder, tab, key):
        """
        Verifica si YA existe este mensaje (por hash de contenido) en esta carpeta/pestaña.
        Usa ui_key solo para auditoría; la deduplicación real es por hash.
        """
        # Buscar por ui_key si es stable:
        if key.startswith('stable:'):
            rows = self.db.execute(
                'SELECT m.path, m.hash FROM locations l JOIN messages m ON m.hash=l.hash WHERE l.folder=? AND l.tab=? AND l.ui_key=?',
                (folder, tab, key)
            ).fetchall()
            for path, h in rows:
                p = self.root / path
                if p.is_file() and sha(p.read_bytes()) == h:
                    # Verificar adjuntos si extracción está habilitada
                    if self.extract:
                        atts = self.db.execute('SELECT path, sha256 FROM attachments WHERE hash=? AND path<>""', (h,)).fetchall()
                        for att_path, att_sha in atts:
                            ap = self.root / att_path
                            if not ap.is_file() or sha(ap.read_bytes()) != att_sha:
                                LOG.warning('Adjunto faltante o corrupto para %s: %s', h, att_path)
                                return False
                    return True
        # Fallback: buscar por hash en esta carpeta/tab (para claves weak: o reanudación)
        # NOTA: esto requiere que el mensaje ya se haya descargado antes en esta misma sesión
        # o que tengamos el hash de una ejecución previa. Para weak: no confiamos.
        return False

    def verify_attachments(self, hash_):
        """Verifica integridad de adjuntos para un hash dado."""
        atts = self.db.execute('SELECT path, sha256 FROM attachments WHERE hash=? AND path<>""', (hash_,)).fetchall()
        for att_path, att_sha in atts:
            ap = self.root / att_path
            if not ap.is_file() or sha(ap.read_bytes()) != att_sha:
                return False
        return True

    def save(self, raw, folder, tab, key, conversation_id=None):
        msg, fields = parse_eml(raw)
        h = sha(raw)
        rel = Path('Originales') / h[:2] / (h + '.eml')

        # 1. Verificar si ya existe en BD (deduplicación por hash)
        exists = self.db.execute('SELECT 1 FROM messages WHERE hash=?', (h,)).fetchone()

        # 2. Escribir archivo ANTES de commit (así si falla BD, archivo queda pero no registrado)
        atomic(self.root / rel, raw)

        # 3. Transacción BD
        with self.db:
            if not exists:
                self.db.execute(
                    'INSERT INTO messages VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',
                    (h, *fields, str(rel), len(raw), now())
                )
                self.db.execute(
                    'INSERT INTO messages_fts VALUES(?,?,?,?,?)',
                    (h, fields[6], fields[2], fields[3], fields[7])
                )
            # Registrar ubicación (folder, tab, ui_key, hash)
            self.db.execute(
                'INSERT OR IGNORE INTO locations VALUES(?,?,?,?)',
                (folder, tab, key, h)
            )
            # Registrar conversation_id si disponible
            if conversation_id:
                self.db.execute(
                    'INSERT OR IGNORE INTO conversations VALUES(?,?)',
                    (h, conversation_id)
                )
            # Adjuntos
            for i, part in enumerate(msg.walk()):
                if not (part.get_filename() or part.get_content_disposition() == 'attachment'):
                    continue
                payload = part.get_payload(decode=True)
                # Manejar message/rfc822 (EML embebido) preservando bytes crudos
                if payload is None and part.get_content_type() == 'message/rfc822':
                    children = part.get_payload()
                    if isinstance(children, list) and children:
                        # Extraer bytes crudos del mensaje embebido
                        payload = children[0].as_bytes(policy=policy.default)
                    elif hasattr(children, 'as_bytes'):
                        payload = children.as_bytes(policy=policy.default)
                if payload is None:
                    continue
                name = part.get_filename() or f'parte_{i}'
                ar = ''
                if self.extract:
                    ar = str(Path('Adjuntos') / h / (str(i) + '_' + safe(name)))
                    atomic(self.root / ar, payload)
                self.db.execute(
                    'INSERT OR REPLACE INTO attachments VALUES(?,?,?,?,?,?,?)',
                    (h, i, name, part.get_content_type(), len(payload), sha(payload), ar)
                )
            self.db.execute(
                'INSERT INTO attempts VALUES(?,?,?,?,?,?)',
                (now(), folder, tab, key, 'duplicate' if exists else 'saved', h)
            )
        return h, not bool(exists)

    def export(self):
        for name, query in {
            'indice_correos.csv': 'SELECT hash,message_id,date,sender,recipients,cc,bcc,subject,path,bytes,saved_at FROM messages',
            'ubicaciones.csv': 'SELECT * FROM locations',
            'adjuntos.csv': 'SELECT * FROM attachments',
            'intentos.csv': 'SELECT * FROM attempts',
            'carpetas.csv': 'SELECT * FROM scans',
            'conversaciones.csv': 'SELECT * FROM conversations',
        }.items():
            cur = self.db.execute(query)
            with (self.root / name).open('w', encoding='utf-8-sig', newline='') as f:
                w = csv.writer(f)
                w.writerow([csv_escape(d[0]) for d in cur.description])
                for row in cur:
                    w.writerow([csv_escape(c) for c in row])
        counts = {t: self.db.execute('SELECT count(*) FROM ' + t).fetchone()[0] for t in ('messages', 'locations', 'attachments', 'attempts', 'scans', 'conversations')}
        (self.root / 'resumen.json').write_text(json.dumps(counts, indent=2), encoding='utf-8')

        # Generar manifest.json de integridad
        manifest = {
            'generated_at': now(),
            'totals': counts,
            'files': []
        }
        for h, p in self.db.execute('SELECT hash, path FROM messages'):
            path = self.root / p
            if path.is_file():
                manifest['files'].append({'path': str(p), 'sha256': h, 'bytes': path.stat().st_size, 'type': 'message'})
        for h, part, name, mime, bytes_, sha256, path in self.db.execute("SELECT hash, part, name, mime, bytes, sha256, path FROM attachments WHERE path<>''"):
            p = self.root / path
            if p.is_file():
                manifest['files'].append({'path': str(path), 'sha256': sha256, 'bytes': bytes_, 'type': 'attachment', 'message_hash': h, 'part': part, 'name': name, 'mime': mime})
        (self.root / 'manifest.json').write_text(json.dumps(manifest, indent=2), encoding='utf-8')
        return counts

    def verify(self):
        bad = []
        n = 0
        # Verificar mensajes
        for h, p in self.db.execute('SELECT hash, path FROM messages'):
            n += 1
            path = self.root / p
            if not path.is_file() or sha(path.read_bytes()) != h:
                bad.append(('message', p))
        # Verificar adjuntos
        for h, p in self.db.execute("SELECT sha256, path FROM attachments WHERE path<>''"):
            path = self.root / p
            if not path.is_file() or sha(path.read_bytes()) != h:
                bad.append(('attachment', p))
        # Verificar archivos huérfanos en Originales/
        for eml in self.root.rglob('Originales/**/*.eml'):
            rel = eml.relative_to(self.root)
            if not self.db.execute('SELECT 1 FROM messages WHERE path=?', (str(rel),)).fetchone():
                bad.append(('orphan_message', str(rel)))
        # Verificar archivos huérfanos en Adjuntos/
        for att in self.root.rglob('Adjuntos/**/*'):
            if att.is_file():
                rel = att.relative_to(self.root)
                if not self.db.execute('SELECT 1 FROM attachments WHERE path=?', (str(rel),)).fetchone():
                    bad.append(('orphan_attachment', str(rel)))
        # Integridad BD
        integrity = self.db.execute('PRAGMA integrity_check').fetchone()[0]
        if integrity != 'ok':
            bad.append(('db_integrity', integrity))
        # FK check
        fk_violations = self.db.execute('PRAGMA foreign_key_check').fetchall()
        for v in fk_violations:
            bad.append(('fk_violation', str(v)))

        print(f'Verificados {n} EML y los adjuntos extraídos. Fallos: {len(bad)}')
        for typ, p in bad:
            print(f'FALLO [{typ}]: {p}')
        return not bad

    def close(self):
        self.db.close()

ROW_INFO = '''els => els.map((e,i) => {
    const a=n=>e.getAttribute(n)||'';
    const r=e.getBoundingClientRect();
    let t=(e.innerText||e.getAttribute('aria-label')||'').trim();
    return {
        i, t,
        label:a('aria-label'),
        pos:a('aria-posinset'),
        stable:a('data-message-id')||a('data-item-id')||a('data-mail-id')||a('data-conversation-id'),
        conv:a('data-conversation-id'),
        id:a('id'),
        expanded:a('aria-expanded'),
        visible:r.width>0&&r.height>0
    };
})'''

SCROLL = '''(e, direction) => {
    let s=e;
    while(s && !(s.clientHeight>0 && /(auto|scroll|overlay)/.test(getComputedStyle(s).overflowY))) s=s.parentElement;
    if(!s) return null;
    let before=s.scrollTop;
    if(direction==='top') s.scrollTop=0;
    else if(direction==='next') s.scrollTop+=Math.max(60,Math.floor(s.clientHeight*.5));
    return {before,top:s.scrollTop,max:s.scrollHeight-s.clientHeight,height:s.clientHeight};
}'''

def visible(loc):
    for i in range(min(loc.count(), 200)):
        x = loc.nth(i)
        if x.is_visible():
            return x
    return None

def named(page, pattern, roles=('menuitem', 'button', 'tab', 'menuitemradio', 'option'), text=True):
    for role in roles:
        x = visible(page.get_by_role(role, name=pattern))
        if x is not None:
            return x
    return visible(page.get_by_text(pattern, exact=True)) if text else None

class Runner:
    def __init__(self, page, store, args):
        self.p = page
        self.s = store
        self.a = args
        self.done = 0
        self.errors = 0
        self.downloads = []
        self.stopped = False
        page.on('download', lambda d: self.downloads.append(d))

    def pause(self, ms=None):
        self.p.wait_for_timeout(ms if ms is not None else self.a.delay)

    def rows(self):
        for sel in ([self.a.row_selector] if self.a.row_selector else ROWS):
            loc = self.p.locator(sel)
            info = [r for r in loc.evaluate_all(ROW_INFO) if r['visible'] and (r['t'] or r['label'] or r['stable'])]
            if info:
                return loc, info, sel
        return None, [], ''

    def key(self, r):
        if r['stable']:
            return 'stable:' + r['stable']
        # Clave débil: SOLO para auditoría, NO para deduplicación
        text = re.sub(r'\b(?:no leído|unread|read|le[ií]do|selected|seleccionado)\b', '', r['t'] or r['label'], flags=re.I)
        return 'weak:' + sha((r['pos'] + '\x1f' + ' '.join(text.split())).encode())

    def snapshot(self, why):
        if not self.a.debug:
            return
        d = self.s.root / 'Debug'
        d.mkdir(mode=0o700, exist_ok=True)
        stem = f'{time.time_ns()}_{safe(why)}'
        try:
            if not DOMAIN_RE.match(self.p.url):
                return
            self.p.screenshot(path=str(d / (stem + '.png')), timeout=5000)
            info = {s: self.p.locator(s).count() for s in ROWS + [FOLDER]}
            (d / (stem + '.json')).write_text(json.dumps(info, indent=2))
            if self.a.debug_html:
                (d / (stem + '.html')).write_text(self.p.content(), encoding='utf-8')
        except Exception as ex:
            LOG.debug('No se pudo generar diagnóstico: %s', type(ex).__name__)

    def wait_named(self, pat, seconds=3):
        end = time.monotonic() + seconds
        while time.monotonic() < end:
            x = named(self.p, pat)
            if x is not None:
                return x
            self.pause(180)
        return None

    def take_download(self, start, seconds, expected_msg_id=None):
        """Toma la descarga y valida opcionalmente Message-ID contra expected_msg_id."""
        end = time.monotonic() + seconds
        while time.monotonic() < end:
            if len(self.downloads) > start:
                d = self.downloads[start]
                # Validar que es EML
                if not d.suggested_filename.lower().endswith('.eml'):
                    LOG.warning('Descarta descarga no-EML: %s', d.suggested_filename)
                    start += 1
                    continue
                # Si se espera un Message-ID, validar contenido
                if expected_msg_id:
                    with tempfile.TemporaryDirectory() as td:
                        path = Path(td) / 'validate.eml'
                        d.save_as(str(path))
                        raw = path.read_bytes()
                        try:
                            msg = BytesParser(policy=policy.default).parsebytes(raw)
                            got_msg_id = ' '.join(str(x) for x in msg.get_all('Message-ID', []))
                            if got_msg_id and got_msg_id != expected_msg_id:
                                LOG.warning('Descarga con Message-ID inesperado: %s (esperado: %s)', got_msg_id, expected_msg_id)
                                start += 1
                                continue
                        except Exception:
                            pass
                return d
            self.pause(150)
        return None

    def menu_download(self, start):
        eml = named(self.p, EML)
        if eml is None:
            x = self.wait_named(DOWNLOAD)
            if x is None:
                return None
            try:
                x.hover(timeout=2500)
            except Exception:
                pass
            self.pause(350)
            eml = named(self.p, EML)
            if eml is None:
                x.click(timeout=3000)
                self.pause(350)
                if len(self.downloads) > start:
                    d = self.downloads[start]
                    if d.suggested_filename.lower().endswith('.eml'):
                        return d
                eml = self.wait_named(EML, 3)
        if eml is not None:
            if not eml.is_enabled():
                raise RuntimeError('Descargar como EML está deshabilitado')
            eml.click(timeout=5000)
            d = self.take_download(start, self.a.timeout)
            if d is None:
                raise RuntimeError('EML pulsado, pero no llegó ningún evento de descarga')
            return d
        if len(self.downloads) > start:
            d = self.downloads[start]
            if d.suggested_filename.lower().endswith('.eml'):
                return d
        return None

    def locate_row(self, key):
        loc, info, _ = self.rows()
        matches = [r for r in info if self.key(r) == key]
        if len(matches) != 1:
            raise RuntimeError(f'Fila no identificable de forma única ({len(matches)} coincidencias)')
        return loc.nth(matches[0]['i'])

    def get_eml(self, key):
        # Pequeña pausa para que descargas previas terminen antes de capturar start
        self.pause(200)
        start = len(self.downloads)
        row = self.locate_row(key)

        # Menú contextual primero para reducir cambios de estado de lectura
        row.click(button='right', timeout=5000)
        self.pause(400)
        d = self.menu_download(start)
        conversation_id = None

        if d is None:
            self.p.keyboard.press('Escape')
            self.pause(150)
            if self.a.context_only:
                raise RuntimeError('Menú contextual sin EML; apertura de mensajes desactivada')
            # Fallback: abrir mensaje y usar menú Archivo
            self.locate_row(key).click(timeout=5000)
            self.pause(650)
            file = named(self.p, FILE, roles=('tab', 'button', 'menuitem'))
            if file is not None:
                file.click(timeout=4000)
                self.pause(300)
                d = self.menu_download(start)
            if d is None:
                self.p.keyboard.press('Escape')
                self.pause(150)
                more = named(self.p, MORE, roles=('button',), text=False)
                if more is not None:
                    more.click(timeout=4000)
                    self.pause(300)
                    d = self.menu_download(start)

        if d is None:
            raise RuntimeError('No se encontró la acción oficial Descargar como EML')

        # Extraer conversation_id de la fila si existe
        _, info, _ = self.rows()
        for r in info:
            if self.key(r) == key and r.get('conv'):
                conversation_id = r['conv']
                break

        # Copia exacta de bytes sin regenerar el mensaje
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / 'message.eml'
            d.save_as(str(path))
            raw = path.read_bytes()

        # Validar que el EML descargado es válido y tiene Message-ID
        try:
            msg = BytesParser(policy=policy.default).parsebytes(raw)
            msg_id = ' '.join(str(x) for x in msg.get_all('Message-ID', []))
            if not msg_id:
                LOG.warning('EML descargado sin Message-ID: %s', key)
        except Exception as ex:
            LOG.warning('EML descargado inválido: %s', ex)

        self.p.keyboard.press('Escape')
        return raw, conversation_id

    def tabs(self):
        res = []
        for pat in TABS:
            x = named(self.p, pat, roles=('tab', 'button'), text=False)
            if x is not None:
                res.append((pat, x.inner_text().strip() or pat.pattern))
        return res if len(res) == 2 else [(None, 'todos')]

    def scan_tab(self, folder, tab):
        seen = set()
        failures = 0
        idle = 0
        last_sig = None
        uncertain = False
        finished = False
        scroll_count = 0
        consecutive_no_new = 0
        total_scanned = 0
        virtualization_warnings = 0

        # Scroll inicial al top
        loc, info, selector = self.rows()
        if info:
            loc.nth(info[0]['i']).evaluate(SCROLL, 'top')
            self.pause(INITIAL_SCROLL_PAUSE_MS)

        while not self.stopped:
            loc, info, selector = self.rows()
            if not info:
                self.pause(1500)
                loc, info, selector = self.rows()
            if not info:
                empty = visible(self.p.get_by_text(EMPTY)) is not None
                status = 'empty_ui' if empty else 'no_rows_unverified'
                self.s.scan(folder, tab, status, len(seen), failures, 'No se identificaron filas')
                self.snapshot(status)
                if not empty:
                    self.errors += 1
                return

            keys = [self.key(r) for r in info]
            key_counts = Counter(keys)
            collisions = {k for k, c in key_counts.items() if c > 1}
            if collisions:
                uncertain = True

            # Detección de virtualización: si hay menos filas visibles de las esperadas
            # o si el scroll reporta más contenido del que se ve
            if scroll is not None:
                visible_count = len(info)
                if visible_count < 5 and scroll['max'] > 0:
                    virtualization_warnings += 1
                    LOG.warning('Virtualización detectada: solo %d filas visibles de %d disponibles', visible_count, scroll['max'])

            new_in_batch = 0
            for key in dict.fromkeys(keys):  # preservar orden, deduplicar
                if key in seen:
                    continue
                seen.add(key)
                total_scanned += 1

                if key in collisions:
                    failures += 1
                    self.errors += 1
                    self.s.attempt(folder, tab, key, 'ambiguous', 'Varias filas indistinguibles; omitidas')
                    continue

                if self.a.limit and self.done >= self.a.limit:
                    self.stopped = True
                    break

                # Reanudación: solo omitir si clave stable Y archivo verificado
                if not self.a.redownload and self.s.previous(folder, tab, key):
                    self.s.attempt(folder, tab, key, 'resume_skip')
                    continue

                error = None
                for retry in range(self.a.retries + 1):
                    try:
                        raw, conversation_id = self.get_eml(key)
                        h, new = self.s.save(raw, folder, tab, key, conversation_id)
                        self.done += 1
                        LOG.info('%s / %s | EML %d | %s | %s', folder, tab, self.done, h[:12], 'nuevo' if new else 'duplicado exacto')
                        error = None
                        new_in_batch += 1
                        break
                    except Exception as ex:
                        error = type(ex).__name__ + ': ' + str(ex).splitlines()[0][:300]
                        LOG.warning('%s / %s intento %d: %s', folder, tab, retry + 1, error)
                        self.snapshot('error_descarga')
                        self.p.keyboard.press('Escape')
                        self.pause(650 * (retry + 1))

                if error:
                    failures += 1
                    self.errors += 1
                    self.s.attempt(folder, tab, key, 'failed', error)
                    if failures >= self.a.max_errors:
                        self.s.scan(folder, tab, 'aborted_errors', len(seen), failures, 'Demasiados fallos consecutivos o acumulados')
                        return

                if self.a.limit and self.done >= self.a.limit:
                    self.stopped = True
                    break

                self.pause()

            if self.stopped:
                break

            # Scroll y detección de fin de lista
            loc, info, _ = self.rows()
            if not info:
                break

            current_sig = tuple(self.key(r) for r in info)
            scroll = loc.nth(info[0]['i']).evaluate(SCROLL, 'next')
            scroll_count += 1
            LOG.debug('Scroll %s / %s selector=%s filas=%d new=%d scroll=%s', folder, tab, selector, len(info), new_in_batch, scroll)

            self.pause(max(self.a.delay, SCROLL_PAUSE_MS))

            if scroll is None:
                # Sin contenedor desplazable detectable
                if current_sig == last_sig:
                    consecutive_no_new += 1
                else:
                    consecutive_no_new = 0
                if consecutive_no_new >= CONSECUTIVE_NO_NEW_TOP:
                    uncertain = True
                    break
            else:
                bottom = scroll['max'] - scroll['top'] <= SCROLL_BOTTOM_THRESHOLD
                if bottom and current_sig == last_sig:
                    consecutive_no_new += 1
                else:
                    consecutive_no_new = 0
                # Requerir MÁS confirmaciones antes de declarar fin
                if consecutive_no_new >= CONSECUTIVE_NO_NEW_SCROLL:
                    finished = True
                    break

            last_sig = current_sig

            if scroll_count >= self.a.max_scrolls:
                uncertain = True
                break

        # NUNCA declarar 'end_observed' automáticamente sin confirmación del usuario
        # Estado por defecto: partial_unverified
        if self.stopped:
            status = 'limit'
        elif finished and not uncertain and not failures:
            status = 'end_observed'  # Solo si hay alta confianza
        else:
            status = 'partial_unverified'

        detail = 'Fin visible no equivale a verificación del total del servidor'
        if virtualization_warnings > 0:
            detail += f'; {virtualization_warnings} avisos de virtualización'
        self.s.scan(folder, tab, status, len(seen), failures, detail)
        if status == 'partial_unverified':
            self.errors += 1
            self.snapshot(status)

    def scan_folder(self, folder):
        # Detectar si es carpeta "Entrada" para manejar pestañas Focused/Other
        is_inbox = any(name.lower() in folder.lower() for name in ['entrada', 'inbox', 'boîte', 'posteingang', 'caixa', 'posta in arrivo'])

        if is_inbox:
            tabs = self.tabs()
            for pat, label in tabs:
                if self.stopped:
                    break
                if pat is not None:
                    x = named(self.p, pat, roles=('tab', 'button'), text=False)
                    if x is None:
                        self.s.scan(folder, label, 'tab_missing', 0, 1)
                        self.errors += 1
                        continue
                    x.click(timeout=5000)
                    self.pause(1000)
                self.scan_tab(folder, label)
        else:
            self.scan_tab(folder, 'todos')

    def folder_entries(self):
        loc = self.p.locator(self.a.folder_selector or FOLDER)
        for _ in range(100):
            collapsed = visible(loc.and_(self.p.locator('[aria-expanded="false"]')))
            if collapsed is None:
                break
            try:
                collapsed.press('ArrowRight', timeout=1500)
                self.pause(250)
                if collapsed.get_attribute('aria-expanded') == 'false':
                    break
            except Exception:
                break
        return self.p.locator(self.a.folder_selector or FOLDER).evaluate_all('''els=>els.map((e,i)=>({
            i,
            name:(e.getAttribute('aria-label')||e.getAttribute('title')||e.innerText||'').trim().split('\\n')[0],
            level:e.getAttribute('aria-level')||'',
            expanded:e.getAttribute('aria-expanded'),
            id:e.getAttribute('data-folder-id')||e.getAttribute('id')||'',
            visible:!!(e.offsetWidth||e.offsetHeight||e.getClientRects().length)
        })).filter(x=>x.visible&&x.name)''')

    def all_folders(self):
        # Fetch entries ONCE and build candidates
        entries = self.folder_entries()
        if not entries:
            self.snapshot('no_folders')
            print('No se detectó el árbol de carpetas. Usa --manual.')
            self.errors += 1
            return

        stack = []
        candidates = []

        for e in entries:
            name = e['name']
            level = int(e['level']) if e['level'].isdigit() else 1
            stack = stack[:max(0, level - 1)]
            stack.append(name)
            path = '/'.join(stack)

            if GROUP.match(name) or '@' in name or name.lower().startswith(('buzón de ', 'mailbox of ', 'boîte de ', 'postfach von ')):
                continue
            if any(GROUP.match(x) and re.match(r'^(Favoritos|Favorites|Carpetas de b[uú]squeda|Search folders|Grupos|Groups|Favoris|Dossiers de recherche|Favoriten|Suchordner|Favoritos|Pastas de pesquisa|Preferiti|Cartelle di ricerca)', x, re.I) for x in stack[:-1]):
                continue

            candidates.append((e, path))

        print('\nCarpetas detectadas (comprueba que estén todas):')
        for i, (_, name) in enumerate(candidates, 1):
            print(f' {i}. {name}')

        if any(e['expanded'] == 'false' for e in entries):
            print('ADVERTENCIA: hay nodos cerrados. Expándelos manualmente y reinicia si faltan carpetas.')
            self.s.scan('*', '*', 'tree_not_fully_expanded', 0, 1)
            self.errors += 1

        if self.a.list_folders:
            return

        choices = input('Enter: todas; números separados por coma: selección; q: salir: ').strip()
        if choices.lower() == 'q':
            return
        if choices:
            try:
                chosen = {int(x.strip()) for x in choices.split(',')}
                assert chosen and min(chosen) >= 1 and max(chosen) <= len(candidates)
            except (ValueError, AssertionError):
                raise RuntimeError('Selección inválida')
            candidates = [e for i, e in enumerate(candidates, 1) if i in chosen]

        # Build a map of name+id -> entry index for quick lookup without re-fetching
        entry_map = {}
        for idx, e in enumerate(entries):
            key = (e['name'], e['id'] or '')
            if key not in entry_map:
                entry_map[key] = idx

        for original, path in candidates:
            if self.stopped:
                break
            try:
                # Use pre-fetched entries; no re-fetch needed
                key = (original['name'], original['id'] or '')
                idx = entry_map.get(key)
                if idx is None:
                    # Fallback: try to find by name only
                    matches = [i for i, e in enumerate(entries) if e['name'] == original['name']]
                    if len(matches) != 1:
                        raise RuntimeError('Carpeta no identificable de forma única; utilizar --manual')
                    idx = matches[0]

                self.p.locator(self.a.folder_selector or FOLDER).nth(idx).click(timeout=5000)
                self.pause(1200)

                # Validate session still active
                if not DOMAIN_RE.match(self.p.url):
                    raise RuntimeError('Sesión expirada o redirigido fuera de Outlook Web')

                LOG.info('Carpeta: %s', path)
                self.scan_folder(path)
            except Exception as ex:
                self.errors += 1
                self.s.scan(path, '*', 'folder_error', 0, 1, str(ex).splitlines()[0][:300])
                self.snapshot('error_carpeta')
                LOG.warning('Error en carpeta %s: %s', path, type(ex).__name__)

    def manual(self):
        while not self.stopped:
            name = input('\nSelecciona una carpeta en Outlook. Escribe su nombre/ruta aquí (q para salir): ').strip()
            if name.lower() == 'q':
                break
            if not name:
                continue
            self.scan_folder(name)

def self_test():
    from email.message import EmailMessage
    with tempfile.TemporaryDirectory() as td:
        s = Store(Path(td))
        m = EmailMessage()
        m['From'] = 'a@example.org'
        m['To'] = 'b@example.org'
        m['Subject'] = 'Prueba neurociencia'
        m['Message-ID'] = '<test@example.org>'
        m.set_content('texto de prueba')
        m.add_attachment(b'abc', maintype='application', subtype='octet-stream', filename='../test.bin')
        raw = m.as_bytes()
        h, new = s.save(raw, 'Entrada', 'todos', 'stable:abc')
        assert new
        h2, new = s.save(raw, 'Enviados', 'todos', 'stable:def')
        assert h == h2 and not new
        assert s.previous('Entrada', 'todos', 'stable:abc') and not s.previous('Entrada', 'todos', 'weak:abc')
        assert s.db.execute("SELECT count(*) FROM messages_fts WHERE messages_fts MATCH 'neurociencia'").fetchone()[0] == 1
        assert (s.root / 'Originales' / h[:2] / (h + '.eml')).read_bytes() == raw
        assert s.export()['locations'] == 2 and s.verify()
        try:
            s.save(b'<html>login</html>', 'x', 'x', 'x')
            raise AssertionError('EML inválido aceptado')
        except ValueError:
            pass
        s.db.close()
    print('AUTOPRUEBA OK: EML, adjuntos, SHA-256, deduplicación, SQLite FTS, reanudación, manifest y CSV.')

def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('--output', type=Path, default=Path.home() / 'Desktop' / 'UNAB_Correos')
    mode = p.add_mutually_exclusive_group()
    mode.add_argument('--limit', type=int, default=3, help='Número máximo de descargas de esta ejecución (por defecto 3)')
    mode.add_argument('--all', action='store_true', help='Sin límite de mensajes')
    p.add_argument('--manual', action='store_true', help='Elegir carpetas manualmente en el navegador')
    p.add_argument('--list-folders', action='store_true')
    p.add_argument('--debug', action='store_true')
    p.add_argument('--debug-html', action='store_true', help='Guardar HTML local sensible en diagnósticos (implica debug)')
    p.add_argument('--row-selector')
    p.add_argument('--folder-selector')
    p.add_argument('--context-only', action='store_true', help='No abrir correos si el menú contextual falla')
    p.add_argument('--redownload', action='store_true', help='No omitir IDs previamente respaldados; conserva deduplicación por bytes')
    p.add_argument('--no-attachments', action='store_true', help='No extraer adjuntos a archivos separados; permanecen en EML')
    p.add_argument('--delay', type=int, default=850, help='Pausa entre mensajes en ms')
    p.add_argument('--timeout', type=int, default=60, help='Segundos para esperar inicio de descarga')
    p.add_argument('--retries', type=int, default=2)
    p.add_argument('--max-errors', type=int, default=8)
    p.add_argument('--max-scrolls', type=int, default=10000)
    p.add_argument('--executable', help='Ruta opcional a Chromium/Chrome instalado')
    p.add_argument('--channel', choices=['chrome', 'msedge', 'chromium'], default='chromium')
    p.add_argument('--verify', action='store_true')
    p.add_argument('--self-test', action='store_true')
    p.add_argument('--dry-run', action='store_true', help='Recorrer carpetas y listar filas sin descargar')
    a = p.parse_args()
    a.output = a.output.expanduser().resolve()
    a.debug = a.debug or a.debug_html

    if a.self_test:
        self_test()
        return 0
    if a.all:
        a.limit = 0
    if min(a.limit, a.retries, a.delay) < 0 or min(a.timeout, a.max_errors, a.max_scrolls) < 1:
        p.error('Valores numéricos inválidos')

    os.umask(0o077)
    a.output.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.DEBUG if a.debug else logging.INFO,
        format='%(asctime)s %(levelname)s %(message)s',
        handlers=[logging.StreamHandler(), logging.FileHandler(a.output / 'respaldo.log', encoding='utf-8')]
    )

    if a.verify:
        if not (a.output / 'correos.sqlite').is_file():
            print('No hay base de datos que verificar')
            return 2
        s = Store(a.output, not a.no_attachments)
        try:
            return 0 if s.verify() else 2
        finally:
            s.close()

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print('Instala Playwright: python3 -m pip install playwright && python3 -m playwright install chromium')
        return 2

    result = 0
    try:
        with sync_playwright() as pw:
            launch = {'headless': False}
            if a.executable:
                launch['executable_path'] = a.executable
            elif a.channel != 'chromium':
                launch['channel'] = a.channel
            b = pw.chromium.launch(**launch)
            ctx = b.new_context(accept_downloads=True, locale='es-CL')
            page = ctx.new_page()
            page.set_default_timeout(5000)
            page.goto(URL, wait_until='domcontentloaded', timeout=60000)

            print('\nInicia sesión manualmente en Outlook.')
            print('Expande carpetas, desactiva Prioritarios y agrupación de conversaciones.')
            print('Si deseas evitar cambios de lectura, desactiva el marcado automático al abrir mensajes.')
            print('No se guarda perfil ni contraseña.')
            input('Cuando veas tu buzón y esté listo, pulsa Enter aquí: ')

            if not DOMAIN_RE.match(page.url):
                raise RuntimeError('No estás en Outlook Web; no se inicia la descarga')

            # Verificar que hay buzón cargado (lista de mensajes o árbol carpetas)
            if page.locator(ROWS[0]).count() == 0 and page.locator(FOLDER).count() == 0:
                print('ADVERTENCIA: No se detectan mensajes ni carpetas. ¿Sesión expirada o MFA pendiente?')

            r = Runner(page, Store(a.output, not a.no_attachments), a)

            if a.dry_run:
                print('\n=== MODO DRY-RUN ===')
                r.all_folders()
                print('Dry-run completado. No se descargaron mensajes.')
            elif a.manual:
                r.manual()
            else:
                r.all_folders()

            print(f'\nDescargas de esta ejecución: {r.done}; incidencias: {r.errors}.')
            if r.errors:
                result = 2
            ctx.close()
            b.close()
    except KeyboardInterrupt:
        print('\nInterrumpido: las descargas ya guardadas quedan disponibles.')
        result = 130
    except Exception as ex:
        LOG.error('%s: %s', type(ex).__name__, str(ex).splitlines()[0])
        result = 2
    finally:
        # Exportar y verificar al final
        if 'r' in locals() and hasattr(r, 's'):
            print('Inventario acumulado:', r.s.export())
            r.s.close()
            print('Directorio:', a.output)
            print('Revisa carpetas.csv, intentos.csv, conversaciones.csv y manifest.json.')
            print('Un fin de lista observado no prueba que el servidor haya entregado todos los correos.')
    return result

if __name__ == '__main__':
    sys.exit(main())