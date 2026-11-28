#!/usr/bin/env python3
"""Local backup of Outlook Web via visible browser automation (Python 3.9+).

No private APIs, no credentials stored, no messages modified/moved/sent.
Designed for locked-down enterprise/university tenants where IMAP/Graph API is disabled.

Usage:
    python3 outlook_backup.py --limit 3 --debug
    python3 outlook_backup.py --all --debug
    python3 outlook_backup.py --help
"""
import argparse
import csv
import hashlib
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

VERSION = "2026.11.27-definitive"
URL = "https://outlook.cloud.microsoft/mail/"
LOG = logging.getLogger("outlook-backup")

# Allowed domains for strict validation
ALLOWED_DOMAINS = (
    "outlook.cloud.microsoft",
    "outlook.office.com",
    "outlook.office365.com",
    "outlook.live.com",
)
DOMAIN_RE = re.compile(r"^https://(?:" + "|".join(re.escape(d) for d in ALLOWED_DOMAINS) + r")(?:/|$)")

# Row selectors (priority order; first to find visible rows wins)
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

# i18n menu patterns (ES, EN, FR, DE, PT, IT)
DOWNLOAD = re.compile(
    r"^(?:"
    r"(?:Guardar\s+como|Save\s+as|Enregistrer\s+sous|Speichern\s+unter|Salvar\s+como|Salva\s+come)"
    r"|(?:Descargar|Download|Télécharger|Herunterladen|Baixar|Scaricare)"
    r")"
    r"(?:\s+(?:como|as|comme|als|come|unter|sous))?"
    r"(?:\s+\.?EML)?"
    r"\s*(?:[.…:]*)$"
    r"|^Als\s+\.?EML\s+herunterladen\s*(?:[.…:]*)$", re.I)
EML = re.compile(
    r"^(?:Descargar(?:\s+como)?|Download(?:\s+as)?|Télécharger(?:\s+comme)?|"
    r"Herunterladen(?:\s+als)?|Baixar(?:\s+como)?|Scaricare(?:\s+come)?|"
    r"Guardar(?:\s+como)?|Save(?:\s+as)?|Enregistrer(?:\s+sous)?|"
    r"Speichern(?:\s+unter)?|Salvar(?:\s+como)?|Salva(?:\s+come)?)?"
    r"\s*\.?EML(?:\s*\(.*\))?$"
    r"|^Als\s+\.?EML\s+herunterladen\s*(?:[.…:]*)$", re.I)
FILE = re.compile(r"^(Archivo|File|Fichier|Datei|Arquivo|File)$", re.I)
MORE = re.compile(
    r"^(Más acciones|More actions|Plus d'actions|Weitere Aktionen|"
    r"Mais ações|Altre azioni|Más opciones|More options)$", re.I)
EMPTY = re.compile(
    r"No hay (?:mensajes|elementos|correo)|Esta carpeta est[áa] vac[ií]a|"
    r"This folder is empty|No (?:messages|items)|Nothing in this folder|"
    r"Aucun (?:message|élément)|Keine (?:Nachrichten|Elemente)|"
    r"Nenhuma (?:mensagem|item)|Nessun (?:messaggio|elemento)", re.I)
GROUP = re.compile(
    r"^(Favoritos|Favorites|Carpetas|Folders|Carpetas de b[uú]squeda|Search folders|"
    r"Grupos|Groups|Archivos en l[ií]nea|Online Archive|"
    r"Favoris|Dossiers|Dossiers de recherche|Groupes|Archive en ligne|"
    r"Favoriten|Ordner|Suchordner|Gruppen|Online-Archiv|"
    r"Favoritos|Pastas|Pastas de pesquisa|Grupos|Arquivo Online|"
    r"Preferiti|Cartelle|Cartelle di ricerca|Gruppi|Archivio Online)"
    r"(?:\s*\(?\d+\)?)?$", re.I)
TABS = [
    re.compile(r"^(Prioritarios|Focused|Principais|Wichtige|Principali)(?:\s*\d+)?$", re.I),
    re.compile(r"^(Otros|Other|Outros|Andere|Altri)(?:\s*\d+)?$", re.I),
]

# Known system folders by data-folder-id (Outlook Web)
SYSTEM_FOLDER_IDS = {
    "inbox": ["Entrada", "Inbox", "Boîte de réception", "Posteingang", "Caixa de Entrada", "Posta in arrivo"],
    "sent": ["Enviados", "Sent Items", "Éléments envoyés", "Gesendete Elemente", "Enviados", "Posta inviata"],
    "drafts": ["Borradores", "Drafts", "Brouillons", "Entwürfe", "Rascunhos", "Bozze"],
    "deleted": ["Eliminados", "Deleted Items", "Éléments supprimés", "Gelöschte Elemente", "Itens Excluídos", "Elementi eliminati"],
    "junk": ["Correo no deseado", "Junk Email", "Courrier indésirable", "Junk-E-Mail", "Lixo Eletrônico", "Posta indesiderata"],
    "archive": ["Archivo", "Archive", "Archives", "Archiv", "Arquivo", "Archivio"],
}

# Scroll / end-of-list constants
SCROLL_BOTTOM_THRESHOLD = 3
CONSECUTIVE_NO_NEW_TOP = 5
CONSECUTIVE_NO_NEW_SCROLL = 6
SCROLL_PAUSE_MS = 800
INITIAL_SCROLL_PAUSE_MS = 800
ROW_FETCH_LIMIT = 200


def now():
    return datetime.now(timezone.utc).isoformat()


def sha(data):
    return hashlib.sha256(data).hexdigest()


def safe(name):
    """Sanitize filename: block path traversal, truncate to 100 chars."""
    name = str(name)
    # Normalize: take basename only (blocks ../ and path separators)
    name = Path(name).name
    # Windows reserved names
    reserved = {"CON", "PRN", "AUX", "NUL",
                "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
                "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"}
    if name.upper() in reserved:
        name = "_" + name
    # Replace dangerous chars
    name = re.sub(r"[\\/:*?\"<>|\x00-\x1f]", "_", name).strip(" .")
    return name[:100] or "sin_nombre"


def csv_escape(val):
    """Escape CSV formula injection (=, +, -, @, \t, \n, \r) without altering DB/EML values."""
    s = str(val)
    if s and s[0] in ("=", "+", "-", "@", "\t", "\n", "\r"):
        s = "'" + s
    return s


def atomic(path, data):
    """Atomic write with fsync and existing-content verification."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        if path.read_bytes() != data:
            raise RuntimeError("Existing file with different content: " + str(path))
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
    """Extract text from HTML, skipping scripts/styles."""
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self.hidden = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self.hidden += 1
        if tag in ("p", "br", "div", "li", "tr"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style"):
            self.hidden = max(0, self.hidden - 1)

    def handle_data(self, data):
        if not self.hidden:
            self.parts.append(data)


def parse_eml(raw):
    """Parse EML, return (message, fields_tuple)."""
    msg = BytesParser(policy=policy.default).parsebytes(raw)
    if not msg.keys() or not any(msg.get(k) is not None for k in ("From", "To", "Subject", "Date", "Message-ID", "MIME-Version")):
        raise ValueError("Download does not look like a valid EML message")
    body = ""
    try:
        part = msg.get_body(preferencelist=("plain", "html"))
        if part:
            body = part.get_content()
            if not isinstance(body, str):
                body = str(body)
            if part.get_content_type() == "text/html":
                p = HTMLText()
                p.feed(body)
                body = "".join(p.parts)
    except Exception:
        LOG.warning("Could not extract text; EML preserved intact")
    get = lambda k: " ".join(str(x) for x in msg.get_all(k, []))
    return msg, (get("Message-ID"), get("Date"), get("From"), get("To"), get("Cc"), get("Bcc"), get("Subject"), body)


class Store:
    """SQLite storage with integrity verification and manifest generation."""
    def __init__(self, root, extract=True):
        self.root = Path(root)
        self.root.mkdir(parents=True, exist_ok=True)
        self.extract = extract
        self.db = sqlite3.connect(str(self.root / "correos.sqlite"))
        self.db.executescript("""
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
        """)
        self.db.commit()

    def attempt(self, folder, tab, key, status, detail=""):
        self.db.execute("INSERT INTO attempts VALUES(?,?,?,?,?,?)", (now(), folder, tab, key, status, detail))
        self.db.commit()

    def scan(self, folder, tab, status, seen, errors, detail=""):
        self.db.execute("INSERT INTO scans VALUES(?,?,?,?,?,?,?)", (now(), folder, tab, status, seen, errors, detail))
        self.db.commit()

    def previous(self, folder, tab, key):
        """Verify message already exists in this folder/tab by content hash.
        Only stable: keys are trusted for resume; weak: keys never skip."""
        if key.startswith("stable:"):
            rows = self.db.execute(
                "SELECT m.path, m.hash FROM locations l JOIN messages m ON m.hash=l.hash WHERE l.folder=? AND l.tab=? AND l.ui_key=?",
                (folder, tab, key)
            ).fetchall()
            for path, h in rows:
                p = self.root / path
                if p.is_file() and sha(p.read_bytes()) == h:
                    # Verify attachments if extraction enabled
                    if self.extract:
                        atts = self.db.execute("SELECT path, sha256 FROM attachments WHERE hash=? AND path<>''", (h,)).fetchall()
                        for att_path, att_sha in atts:
                            ap = self.root / att_path
                            if not ap.is_file() or sha(ap.read_bytes()) != att_sha:
                                LOG.warning("Attachment missing or corrupt for %s: %s", h, att_path)
                                return False
                    return True
        return False

    def verify_attachments(self, hash_):
        """Verify attachment integrity for a given message hash."""
        atts = self.db.execute("SELECT path, sha256 FROM attachments WHERE hash=? AND path<>''", (hash_,)).fetchall()
        for att_path, att_sha in atts:
            ap = self.root / att_path
            if not ap.is_file() or sha(ap.read_bytes()) != att_sha:
                return False
        return True

    def save(self, raw, folder, tab, key, conversation_id=None):
        msg, fields = parse_eml(raw)
        h = sha(raw)
        rel = Path("Originales") / h[:2] / (h + ".eml")

        # 1. Check if already exists in DB (deduplication by hash)
        exists = self.db.execute("SELECT 1 FROM messages WHERE hash=?", (h,)).fetchone()

        # 2. Write file BEFORE commit (if DB fails, file remains but unregistered)
        atomic(self.root / rel, raw)

        # 3. DB transaction
        with self.db:
            if not exists:
                self.db.execute(
                    "INSERT INTO messages VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                    (h, *fields, str(rel), len(raw), now())
                )
                self.db.execute(
                    "INSERT INTO messages_fts VALUES(?,?,?,?,?)",
                    (h, fields[6], fields[2], fields[3], fields[7])
                )
            # Register location (folder, tab, ui_key, hash)
            self.db.execute(
                "INSERT OR IGNORE INTO locations VALUES(?,?,?,?)",
                (folder, tab, key, h)
            )
            # Register conversation_id if available
            if conversation_id:
                self.db.execute(
                    "INSERT OR IGNORE INTO conversations VALUES(?,?)",
                    (h, conversation_id)
                )
            # Attachments
            for i, part in enumerate(msg.walk()):
                if not (part.get_filename() or part.get_content_disposition() == "attachment"):
                    continue
                payload = part.get_payload(decode=True)
                # Handle message/rfc822 (embedded EML) preserving raw bytes
                if payload is None and part.get_content_type() == "message/rfc822":
                    children = part.get_payload()
                    if isinstance(children, list) and children:
                        payload = children[0].as_bytes(policy=policy.default)
                    elif hasattr(children, "as_bytes"):
                        payload = children.as_bytes(policy=policy.default)
                if payload is None:
                    continue
                name = part.get_filename() or f"parte_{i}"
                ar = ""
                if self.extract:
                    ar = str(Path("Adjuntos") / h / (str(i) + "_" + safe(name)))
                    atomic(self.root / ar, payload)
                self.db.execute(
                    "INSERT OR REPLACE INTO attachments VALUES(?,?,?,?,?,?,?)",
                    (h, i, name, part.get_content_type(), len(payload), sha(payload), ar)
                )
            self.db.execute(
                "INSERT INTO attempts VALUES(?,?,?,?,?,?)",
                (now(), folder, tab, key, "duplicate" if exists else "saved", h)
            )
        return h, not bool(exists)

    def export(self):
        for name, query in {
            "indice_correos.csv": "SELECT hash,message_id,date,sender,recipients,cc,bcc,subject,path,bytes,saved_at FROM messages",
            "ubicaciones.csv": "SELECT * FROM locations",
            "adjuntos.csv": "SELECT * FROM attachments",
            "intentos.csv": "SELECT * FROM attempts",
            "carpetas.csv": "SELECT * FROM scans",
            "conversaciones.csv": "SELECT * FROM conversations",
        }.items():
            cur = self.db.execute(query)
            with (self.root / name).open("w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow([csv_escape(d[0]) for d in cur.description])
                for row in cur:
                    w.writerow([csv_escape(c) for c in row])
        counts = {t: self.db.execute("SELECT count(*) FROM " + t).fetchone()[0] for t in ("messages", "locations", "attachments", "attempts", "scans", "conversations")}
        (self.root / "resumen.json").write_text(json.dumps(counts, indent=2), encoding="utf-8")

        # Generate integrity manifest
        manifest = {
            "generated_at": now(),
            "totals": counts,
            "files": []
        }
        for h, p in self.db.execute("SELECT hash, path FROM messages"):
            path = self.root / p
            if path.is_file():
                manifest["files"].append({"path": str(p), "sha256": h, "bytes": path.stat().st_size, "type": "message"})
        for h, part, name, mime, bytes_, sha256, path in self.db.execute("SELECT hash, part, name, mime, bytes, sha256, path FROM attachments WHERE path<>''"):
            p = self.root / path
            if p.is_file():
                manifest["files"].append({"path": str(path), "sha256": sha256, "bytes": bytes_, "type": "attachment", "message_hash": h, "part": part, "name": name, "mime": mime})
        (self.root / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
        return counts

    def verify(self):
        bad = []
        n = 0
        # Verify messages
        for h, p in self.db.execute("SELECT hash, path FROM messages"):
            n += 1
            path = self.root / p
            if not path.is_file() or sha(path.read_bytes()) != h:
                bad.append(("message", p))
        # Verify attachments
        for h, p in self.db.execute("SELECT sha256, path FROM attachments WHERE path<>''"):
            path = self.root / p
            if not path.is_file() or sha(path.read_bytes()) != h:
                bad.append(("attachment", p))
        # Verify orphan files in Originales/
        for eml in self.root.rglob("Originales/**/*.eml"):
            rel = eml.relative_to(self.root)
            if not self.db.execute("SELECT 1 FROM messages WHERE path=?", (str(rel),)).fetchone():
                bad.append(("orphan_message", str(rel)))
        # Verify orphan files in Adjuntos/
        for att in self.root.rglob("Adjuntos/**/*"):
            if att.is_file():
                rel = att.relative_to(self.root)
                if not self.db.execute("SELECT 1 FROM attachments WHERE path=?", (str(rel),)).fetchone():
                    bad.append(("orphan_attachment", str(rel)))
        # DB integrity
        integrity = self.db.execute("PRAGMA integrity_check").fetchone()[0]
        if integrity != "ok":
            bad.append(("db_integrity", integrity))
        # FK check
        fk_violations = self.db.execute("PRAGMA foreign_key_check").fetchall()
        for v in fk_violations:
            bad.append(("fk_violation", str(v)))

        print(f"Verified {n} EML and extracted attachments. Failures: {len(bad)}")
        for typ, p in bad:
            print(f"FAIL [{typ}]: {p}")
        return not bad

    def close(self):
        self.db.close()


# JavaScript: extract row info + viewport visibility
ROW_INFO = """els => els.map((e,i) => {
    const a=n=>e.getAttribute(n)||'';
    const r=e.getBoundingClientRect();
    let t=(e.innerText||e.getAttribute('aria-label')||'').trim();
    let sc=e.parentElement;
    while(sc && !(sc.clientHeight>0 && /(auto|scroll|overlay)/.test(getComputedStyle(sc).overflowY))) sc=sc.parentElement;
    const sr=sc?sc.getBoundingClientRect():{top:0,bottom:innerHeight,left:0,right:innerWidth};
    const top=Math.max(r.top,sr.top,0), bottom=Math.min(r.bottom,sr.bottom,innerHeight);
    const left=Math.max(r.left,sr.left,0), right=Math.min(r.right,sr.right,innerWidth);
    return {
        i, t,
        label:a('aria-label'),
        pos:a('aria-posinset'),
        stable:a('data-message-id')||a('data-item-id')||a('data-mail-id'),
        conv:a('data-conversation-id'),
        id:a('id'),
        expanded:a('aria-expanded'),
        visible:r.width>0&&r.height>0&&bottom-top>Math.min(8,r.height)&&right-left>8,
        full:top<=r.top+2&&bottom>=r.bottom-2,
        x:(left+right)/2-r.left,
        y:(top+bottom)/2-r.top,
        scrollTop:sc?sc.scrollTop:null,
        height:sc?sc.clientHeight:innerHeight,
        rowHeight:r.height
    };
})"""

SCROLL = """(e, direction) => {
    let s=e;
    while(s && !(s.clientHeight>0 && /(auto|scroll|overlay)/.test(getComputedStyle(s).overflowY))) s=s.parentElement;
    if(!s) return null;
    let before=s.scrollTop;
    if(direction==='top') s.scrollTop=0;
    else if(direction==='next') s.scrollTop+=Math.max(35,Math.floor(s.clientHeight*.4));
    else if(typeof direction==='number') s.scrollTop=direction;
    return {before,top:s.scrollTop,max:s.scrollHeight-s.clientHeight,height:s.clientHeight};
}"""


def visible(loc):
    for i in range(min(loc.count(), ROW_FETCH_LIMIT)):
        x = loc.nth(i)
        if x.is_visible():
            return x
    return None


def named(page, pattern, roles=("menuitem", "button", "tab", "menuitemradio", "option"), text=True):
    for role in roles:
        x = visible(page.get_by_role(role, name=pattern))
        if x is not None:
            return x
    return visible(page.get_by_text(pattern, exact=True)) if text else None


def folder_name(name):
    # Outlook ES adds variable counts to folder aria-label
    return re.sub(r"\s*:\s*Elementos\s+[\d.,]+(?:\s*\([^)]*\))?\s*$", "", name, flags=re.I).strip()


def folder_candidates(entries):
    stack = []
    candidates = []
    excluded = re.compile(r"^(Favoritos|Favorites|Carpetas de b[uú]squeda|Search folders|Grupos|Groups|Favoris|Dossiers de recherche|Groupes|Favoriten|Suchordner|Gruppen|Pastas de pesquisa|Preferiti|Cartelle di ricerca|Gruppi)(?:\s*\(?\d+\)?)?$", re.I)
    for e in entries:
        name = folder_name(e["name"])
        level = int(e["level"]) if e["level"].isdigit() else 1
        stack = stack[:max(0, level - 1)]
        stack.append(name)
        if (GROUP.match(name) or "@" in name or
            name.lower().startswith(("buzón de ", "mailbox of ", "boîte de ", "postfach von ", "ir a grupos", "go to groups")) or
            any(excluded.match(x) for x in stack[:-1])):
            continue
        candidates.append((e, "/".join(stack)))
    return candidates


def resolve_folder(entries, original, path):
    matches = [e for e, p in folder_candidates(entries) if p == path]
    if len(matches) == 1:
        return matches[0]
    # For homonymous paths, accept ID only when unique
    if original.get("id"):
        by_id = [e for e in matches if e.get("id") == original["id"]]
        if len(by_id) == 1:
            return by_id[0]
    return None


class DownloadUncertain(RuntimeError):
    """Abort session if a late download could be misattributed."""


class Runner:
    def __init__(self, page, store, args):
        self.p = page
        self.s = store
        self.a = args
        self.done = 0
        self.errors = 0
        self.downloads = []
        self.consumed_downloads = 0
        self.stopped = False
        self.deferred = set()
        self.register_download_handler(page)

    def register_download_handler(self, page):
        # Playwright needs a Python callable; list.append doesn't support wrapper attr
        downloads = self.downloads
        def on_download(download):
            downloads.append(download)
        page.on("download", on_download)

    def pause(self, ms=None):
        self.p.wait_for_timeout(ms if ms is not None else self.a.delay)

    def rows(self):
        for sel in ([self.a.row_selector] if self.a.row_selector else ROWS):
            loc = self.p.locator(sel)
            info = [r for r in loc.evaluate_all(ROW_INFO) if r["visible"] and (r["t"] or r["label"] or r["stable"])]
            if info:
                return loc, info, sel
        return None, [], ""

    def key(self, r):
        if r["stable"]:
            return "stable:" + r["stable"]
        # Weak key: ONLY for audit, NEVER for deduplication
        # aria-label often preserves sender/subject when hover changes text
        # If label is empty/generic, use visible text. Never skip a download between sessions by this key.
        def norm(value):
            value = re.sub(r"\b(?:no le[ií]d[oa]|unread|read|le[ií]d[oa]|selected|seleccionad[oa])\b", "", value or "", flags=re.I)
            return " ".join(value.split()).strip(" ,;:")
        label = norm(r.get("label"))
        text = label if len(label) >= 12 else norm(r.get("t"))
        return "weak:" + sha((r.get("pos", "") + "\x1f" + text).encode())

    def snapshot(self, why):
        if not self.a.debug:
            return
        d = self.s.root / "Debug"
        d.mkdir(mode=0o700, exist_ok=True)
        stem = f"{time.time_ns()}_{safe(why)}"
        try:
            if not DOMAIN_RE.match(self.p.url):
                return
            self.p.screenshot(path=str(d / (stem + ".png")), timeout=5000)
            info = {s: self.p.locator(s).count() for s in ROWS + [FOLDER]}
            (d / (stem + ".json")).write_text(json.dumps(info, indent=2))
            if self.a.debug_html:
                (d / (stem + ".html")).write_text(self.p.content(), encoding="utf-8")
        except Exception as ex:
            LOG.debug("Could not generate diagnostic: %s", type(ex).__name__)

    def wait_named(self, pat, seconds=3):
        end = time.monotonic() + seconds
        while time.monotonic() < end:
            x = named(self.p, pat)
            if x is not None:
                return x
            self.pause(180)
        return None

    def take_download(self, start, seconds):
        end = time.monotonic() + seconds
        while time.monotonic() < end:
            if len(self.downloads) > start:
                d = self.downloads[start]
                if d.suggested_filename.lower().endswith(".eml"):
                    return d
                else:
                    raise DownloadUncertain("Unexpected non-EML download: " + d.suggested_filename)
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
                    if d.suggested_filename.lower().endswith(".eml"):
                        return d
                eml = self.wait_named(EML, 3)
                if eml is None:
                    d = self.take_download(start, self.a.timeout)
                    if d is None:
                        raise DownloadUncertain("Download action without confirmed result; restart session")
                    return d
        if eml is not None:
            if not eml.is_enabled():
                raise RuntimeError("Download as EML is disabled")
            eml.click(timeout=5000)
            d = self.take_download(start, self.a.timeout)
            if d is None:
                raise DownloadUncertain("EML clicked but no download confirmed; restart session to avoid late download misattribution")
            return d
        if len(self.downloads) > start:
            d = self.downloads[start]
            if d.suggested_filename.lower().endswith(".eml"):
                return d
        return None

    def viewport(self, target=None):
        """Read or restore the scrolling container, never a cached nth row."""
        loc, info, _ = self.rows()
        if not info:
            return None
        return loc.nth(info[0]["i"]).evaluate(SCROLL, "read" if target is None else target)

    def restore_viewport(self, target):
        if target is None:
            return
        state = self.viewport()
        if state and abs(state["top"] - target) > 2:
            self.viewport(target)
            self.pause(350)

    def locate_row(self, key):
        # Re-read DOM for each operation. Prefer fully visible row; never click cached index after list changed.
        loc, info, _ = self.rows()
        matches = [r for r in info if self.key(r) == key]
        if len(matches) != 1:
            raise RuntimeError(f"Row not uniquely identifiable ({len(matches)} matches)")
        row = loc.nth(matches[0]["i"])
        handle = row.element_handle(timeout=2000)
        if handle is None:
            raise RuntimeError("Row unmounted before operation")
        live = handle.evaluate("((e)=>(" + ROW_INFO + ")([e])[0])")
        if not live["visible"] or self.key(live) != key:
            raise RuntimeError("Row recycled before operation")
        return handle

    def click_row(self, key, button="left"):
        row = self.locate_row(key)
        # Real browser mouse event within visible portion; prevents Playwright scrolling off-screen element
        live = row.evaluate("((e)=>(" + ROW_INFO + ")([e])[0])")
        if not live["visible"] or self.key(live) != key:
            raise RuntimeError("Row changed before click")
        point = row.evaluate("""(e,p)=>{const r=e.getBoundingClientRect(); const x=r.left+p.x,y=r.top+p.y;const hit=document.elementFromPoint(x,y);return hit && e.contains(hit)?{x,y}:null;}""", {"x": live["x"], "y": live["y"]})
        if point is None:
            raise RuntimeError("Row covered or scrolled before click")
        self.p.mouse.click(point["x"], point["y"], button=button)

    def get_eml(self, key):
        start = len(self.downloads)
        if start != self.consumed_downloads:
            raise DownloadUncertain("Download arrived outside expected operation; restart session")
        # Context menu first to minimize read-state changes
        self.click_row(key, "right")
        self.pause(400)
        d = self.menu_download(start)
        conversation_id = None

        if d is None:
            self.p.keyboard.press("Escape")
            self.pause(150)
            if self.a.context_only:
                raise RuntimeError("Context menu has no EML; message opening disabled")
            # Fallback: open message and use File menu
            self.click_row(key)
            self.pause(650)
            file = named(self.p, FILE, roles=("tab", "button", "menuitem"))
            if file is not None:
                file.click(timeout=4000)
                self.pause(300)
                d = self.menu_download(start)
            if d is None:
                self.p.keyboard.press("Escape")
                self.pause(150)
                more = named(self.p, MORE, roles=("button",), text=False)
                if more is not None:
                    more.click(timeout=4000)
                    self.pause(300)
                    d = self.menu_download(start)

        if d is None:
            raise RuntimeError("Official 'Download as EML' action not found")

        # Extract conversation_id from row if present
        _, info, _ = self.rows()
        for r in info:
            if self.key(r) == key and r.get("conv"):
                conversation_id = r["conv"]
                break

        if len(self.downloads) != start + 1 or d is not self.downloads[start]:
            raise DownloadUncertain("More than one download or event not attributable to the row")
        self.consumed_downloads = start + 1
        # Exact byte copy without regenerating message
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "message.eml"
            d.save_as(str(path))
            raw = path.read_bytes()

        try:
            self.p.keyboard.press("Escape")
        except Exception:
            LOG.debug("Could not close menu after EML retrieval", exc_info=True)
        return raw, conversation_id

    def tabs(self):
        res = []
        for pat in TABS:
            x = named(self.p, pat, roles=("tab", "button"), text=False)
            if x is not None:
                res.append((pat, x.inner_text().strip() or pat.pattern))
        if len(res) == 1:
            self.errors += 1
            LOG.warning("Only one Inbox tab detected; coverage not confirmed")
        return res if res else [(None, "todos")]

    def scan_tab(self, folder, tab):
        seen = set()
        failed_keys = {}
        failures = 0
        idle = 0
        last_sig = None
        uncertain = False
        finished = False
        scroll_count = 0
        consecutive_no_new = 0

        # Initial scroll to top
        loc, info, selector = self.rows()
        if info:
            loc.nth(info[0]["i"]).evaluate(SCROLL, "top")
            self.pause(INITIAL_SCROLL_PAUSE_MS)

        while not self.stopped:
            loc, info, selector = self.rows()
            if not info:
                self.pause(1500)
                loc, info, selector = self.rows()
            if not info:
                empty = visible(self.p.get_by_text(EMPTY)) is not None
                status = "empty_ui" if empty and not seen else "no_rows_unverified"
                self.s.scan(folder, tab, status, len(seen), failures, "No rows identified")
                self.snapshot(status)
                if status != "empty_ui":
                    self.errors += 1
                return

            state = self.viewport()
            anchor = state["top"] if state else None
            # Ignore clipped rows on outer edges for this batch. Overlap
            # between scroll steps brings them fully into view next time.
            # At top/bottom include clipped rows; also include oversized rows.
            usable = [r for r in info if r.get("full", True) or
                      r.get("rowHeight", 0) >= r.get("height", 1) or
                      not state or state["top"] <= 2 or state["max"] - state["top"] <= 2]
            if not usable:
                usable = info
            keys = [self.key(r) for r in usable]
            if any(k.startswith("weak:") for k in keys):
                uncertain = True
            key_counts = Counter(keys)
            collisions = {k for k, c in key_counts.items() if c > 1}
            if collisions:
                uncertain = True

            new_in_batch = 0
            for key in dict.fromkeys(keys):  # preserve order, deduplicate
                if key in seen:
                    continue
                seen.add(key)

                if key in collisions:
                    failures += 1
                    self.errors += 1
                    self.s.attempt(folder, tab, key, "ambiguous", "Multiple indistinguishable rows; skipped")
                    continue

                if (folder, tab, key) in self.deferred:
                    failures += 1
                    self.errors += 1
                    self.s.attempt(folder, tab, key, "deferred_retry", "Pending after uncertain download; review in another run")
                    continue

                if self.a.dry_run:
                    self.s.attempt(folder, tab, key, "dry_run_seen")
                    continue

                if self.a.limit and self.done >= self.a.limit:
                    self.stopped = True
                    break

                # Resume: only skip if stable key AND file verified
                if not self.a.redownload and self.s.previous(folder, tab, key):
                    self.s.attempt(folder, tab, key, "resume_skip")
                    continue

                error = None
                for retry in range(self.a.retries + 1):
                    try:
                        self.restore_viewport(anchor)
                        raw, conversation_id = self.get_eml(key)
                        h, new = self.s.save(raw, folder, tab, key, conversation_id)
                        self.done += 1
                        LOG.info("%s / %s | EML %d | %s | %s", folder, tab, self.done, h[:12], "new" if new else "exact duplicate")
                        error = None
                        new_in_batch += 1
                        break
                    except DownloadUncertain as ex:
                        self.deferred.add((folder, tab, key))
                        self.s.attempt(folder, tab, key, "download_uncertain", str(ex))
                        self.s.scan(folder, tab, "aborted_download_uncertain", len(seen), failures + 1, str(ex))
                        raise
                    except Exception as ex:
                        error = type(ex).__name__ + ": " + (str(ex).splitlines() or [repr(ex)])[0][:300]
                        LOG.warning("%s / %s attempt %d: %s", folder, tab, retry + 1, error)
                        LOG.debug("Download error detail", exc_info=True)
                        self.p.keyboard.press("Escape")
                        self.pause(650 * (retry + 1))

                if error:
                    self.snapshot("error_download_final")
                    failed_keys[key] = failed_keys.get(key, 0) + 1
                    if failed_keys[key] < 2:
                        seen.discard(key)
                    failures += 1
                    self.errors += 1
                    self.s.attempt(folder, tab, key, "failed", error)
                    if failures >= self.a.max_errors:
                        self.s.scan(folder, tab, "aborted_errors", len(seen), failures, "Too many consecutive or accumulated failures")
                        return

                if self.a.limit and self.done >= self.a.limit:
                    self.stopped = True
                    break

                self.pause()
                self.restore_viewport(anchor)

            if self.stopped:
                break

            # Scroll from original batch point, not from clicked row
            self.restore_viewport(anchor)
            loc, info, _ = self.rows()
            if not info:
                break

            current_sig = tuple(self.key(r) for r in info)
            scroll = loc.nth(info[0]["i"]).evaluate(SCROLL, "next")
            scroll_count += 1
            LOG.debug("Scroll %s / %s selector=%s rows=%d new=%d scroll=%s", folder, tab, selector, len(info), new_in_batch, scroll)

            self.pause(max(self.a.delay, SCROLL_PAUSE_MS))

            if scroll is None:
                # No detectable scroll container
                if current_sig == last_sig:
                    consecutive_no_new += 1
                else:
                    consecutive_no_new = 0
                if consecutive_no_new >= CONSECUTIVE_NO_NEW_TOP:
                    uncertain = True
                    break
            else:
                bottom = scroll["max"] - scroll["top"] <= SCROLL_BOTTOM_THRESHOLD
                if bottom and current_sig == last_sig:
                    consecutive_no_new += 1
                else:
                    consecutive_no_new = 0
                # Require MORE confirmations before declaring end
                if consecutive_no_new >= CONSECUTIVE_NO_NEW_SCROLL:
                    finished = True
                    break

            last_sig = current_sig

            if scroll_count >= self.a.max_scrolls:
                uncertain = True
                break

        # 'end_observed' indicates only visible end; never confirms server total.
        # Weak keys or collisions force partial state.
        if self.stopped:
            status = "limit"
        elif finished and not uncertain and not failures:
            status = "end_observed"  # Only with high confidence
        else:
            status = "partial_unverified"

        self.s.scan(folder, tab, status, len(seen), failures, "Visible end does not equal verification of server total")
        if status == "partial_unverified":
            self.errors += 1
            self.snapshot(status)

    def scan_folder(self, folder):
        # Detect "Inbox" to handle Focused/Other tabs
        is_inbox = any(name.lower() in folder.lower() for name in ["entrada", "inbox", "boîte", "posteingang", "caixa", "posta in arrivo"])

        if is_inbox:
            tabs = self.tabs()
            for pat, label in tabs:
                if self.stopped:
                    break
                if pat is not None:
                    x = named(self.p, pat, roles=("tab", "button"), text=False)
                    if x is None:
                        self.s.scan(folder, label, "tab_missing", 0, 1)
                        self.errors += 1
                        continue
                    x.click(timeout=5000)
                    self.pause(1000)
                self.scan_tab(folder, label)
        else:
            self.scan_tab(folder, "todos")

    def folder_entries(self):
        loc = self.p.locator(self.a.folder_selector or FOLDER)
        for _ in range(100):
            collapsed = visible(loc.and_(self.p.locator('[aria-expanded="false"]')))
            if collapsed is None:
                break
            try:
                collapsed.press("ArrowRight", timeout=1500)
                self.pause(250)
                if collapsed.get_attribute("aria-expanded") == "false":
                    break
            except Exception:
                break
        return self.p.locator(self.a.folder_selector or FOLDER).evaluate_all("""els=>els.map((e,i)=>({
            i,
            name:(e.getAttribute('aria-label')||e.getAttribute('title')||e.innerText||'').trim().split('\\n')[0],
            level:e.getAttribute('aria-level')||'',
            expanded:e.getAttribute('aria-expanded'),
            id:e.getAttribute('data-folder-id')||e.getAttribute('id')||'',
            visible:!!(e.offsetWidth||e.offsetHeight||e.getClientRects().length)
        })).filter(x=>x.visible&&x.name)""")

    def all_folders(self):
        entries = self.folder_entries()
        candidates = folder_candidates(entries)
        for _ in range(15):
            if candidates:
                break
            self.pause(1000)
            entries = self.folder_entries()
            candidates = folder_candidates(entries)

        print("\nDetected folders (verify all are present):")
        for i, (entry, name) in enumerate(candidates, 1):
            print(f" {i}. {name} [{entry['name']}]")

        if not candidates:
            self.snapshot("no_folders")
            print("No folder tree detected. Starting manual selection without closing Chrome.")
            self.errors += 1
            if not self.a.list_folders:
                self.manual()
            return

        if any(e["expanded"] == "false" for e in entries):
            print("WARNING: collapsed nodes present. Expand manually and restart if folders missing.")
            self.s.scan("*", "*", "tree_not_fully_expanded", 0, 1)
            self.errors += 1

        if self.a.list_folders:
            return

        choices = input("Enter: all; comma-separated numbers: selection; q: quit: ").strip()
        if choices.lower() == "q":
            return
        if choices:
            try:
                chosen = list(dict.fromkeys(int(x.strip()) for x in choices.split(",")))
                assert chosen and min(chosen) >= 1 and max(chosen) <= len(candidates)
            except (ValueError, AssertionError):
                raise RuntimeError("Invalid selection")
            candidates = [candidates[i - 1] for i in chosen]

        for original, path in candidates:
            if self.stopped:
                break
            # A download failure shouldn't prevent scanning other folders
            for recovery in range(2):
                try:
                    entries = self.folder_entries()
                    match = resolve_folder(entries, original, path)
                    if match is None:
                        raise RuntimeError("Folder not uniquely identifiable; use --manual")
                    self.p.locator(self.a.folder_selector or FOLDER).nth(match["i"]).click(timeout=5000)
                    self.pause(1500)
                    LOG.info("Folder: %s", path)
                    self.scan_folder(path)
                    break
                except DownloadUncertain as ex:
                    self.errors += 1
                    LOG.warning("Uncertain download in %s: %s", path, ex)
                    self.snapshot("download_uncertain")
                    # Switch page before next download operation
                    self.reopen_page()
                    if recovery == 1:
                        self.s.scan(path, "*", "partial_unverified", 0, 1, "Uncertain download; review again in manual mode")
                        print("Folder pending review; continuing with next.")
                except Exception as ex:
                    self.errors += 1
                    detail = (str(ex).splitlines() or [repr(ex)])[0][:300]
                    self.s.scan(path, "*", "folder_error", 0, 1, detail)
                    self.snapshot("folder_error")
                    LOG.warning("Error in folder %s: %s: %s", path, type(ex).__name__, detail)
                    LOG.debug("Folder error detail", exc_info=True)
                    break
        if self.errors and not self.stopped and not self.a.dry_run:
            print("Automatic walk completed with issues. You can review pending folders without closing Chrome.")
            if input("Enter: select folders manually; q: finish: ").strip().lower() != "q":
                self.manual()

    def manual(self):
        while not self.stopped:
            name = input("\nSelect a folder in Outlook. Type its name/path here (q to quit): ").strip()
            if name.lower() == "q":
                break
            if not name:
                continue
            try:
                self.scan_folder(name)
            except DownloadUncertain as ex:
                self.errors += 1
                LOG.warning("Uncertain download in %s: %s", name, ex)
                self.snapshot("download_uncertain")
                print("\nBackup preserved. Uncertain row remains pending in this run.")
                print("To prevent a late download from being confused with another, we'll open a new tab and close the previous one.")
                choice = input("Enter: continue in Chrome; q: finish and save: ").strip().lower()
                if choice == "q":
                    break
                self.reopen_page()
                print("Select the folder you were backing up and type exactly the same name.")
            except Exception as ex:
                self.errors += 1
                detail = (str(ex).splitlines() or [repr(ex)])[0][:300]
                self.s.scan(name, "*", "folder_error", 0, 1, detail)
                LOG.warning("Error in folder %s: %s", name, detail)
                LOG.debug("Folder error detail", exc_info=True)
                self.snapshot("folder_error_manual")
                print("Select the folder again or continue with another. Previous emails remain saved.")

    def reopen_page(self):
        old = self.p
        new = old.context.new_page()
        new.set_default_timeout(5000)
        # Download events are tied to their page; don't reuse uncertain page
        old.close()
        self.p = new
        self.downloads = []
        self.consumed_downloads = 0
        self.register_download_handler(new)
        try:
            new.goto(URL, wait_until="domcontentloaded", timeout=60000)
        except Exception as ex:
            LOG.warning("Could not load Outlook automatically: %s", ex)
        input("When mailbox is visible in the new tab, press Enter here: ")


def self_test():
    from email.message import EmailMessage
    with tempfile.TemporaryDirectory() as td:
        s = Store(Path(td))
        m = EmailMessage()
        m["From"] = "a@example.org"
        m["To"] = "b@example.org"
        m["Subject"] = "Test neurociencia"
        m["Message-ID"] = "<test@example.org>"
        m.set_content("test text")
        m.add_attachment(b"abc", maintype="application", subtype="octet-stream", filename="../test.bin")
        raw = m.as_bytes()
        h, new = s.save(raw, "Entrada", "todos", "stable:abc")
        assert new
        h2, new = s.save(raw, "Enviados", "todos", "stable:def")
        assert h == h2 and not new
        assert s.previous("Entrada", "todos", "stable:abc") and not s.previous("Entrada", "todos", "weak:abc")
        assert s.db.execute("SELECT count(*) FROM messages_fts WHERE messages_fts MATCH 'neurociencia'").fetchone()[0] == 1
        assert (s.root / "Originales" / h[:2] / (h + ".eml")).read_bytes() == raw
        assert s.export()["locations"] == 2 and s.verify()
        try:
            s.save(b"<html>login</html>", "x", "x", "x")
            raise AssertionError("Invalid EML accepted")
        except ValueError:
            pass
        s.db.close()
    print("SELF-TEST OK: EML, attachments, SHA-256, dedup, SQLite FTS, resume, manifest, CSV.")


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--version", action="version", version=VERSION)
    p.add_argument("--output", type=Path, default=Path.home() / "Desktop" / "outlook-backup")
    mode = p.add_mutually_exclusive_group()
    mode.add_argument("--limit", type=int, default=3, help="Max downloads this run (default 3)")
    mode.add_argument("--all", action="store_true", help="No limit")
    p.add_argument("--manual", action="store_true", help="Choose folders manually in browser")
    p.add_argument("--list-folders", action="store_true")
    p.add_argument("--debug", action="store_true")
    p.add_argument("--debug-html", action="store_true", help="Save HTML in diagnostics (implies debug)")
    p.add_argument("--row-selector")
    p.add_argument("--folder-selector")
    p.add_argument("--context-only", action="store_true", help="Don't open messages if context menu fails")
    p.add_argument("--redownload", action="store_true", help="Don't skip previously backed up IDs; keeps byte dedup")
    p.add_argument("--no-attachments", action="store_true", help="Don't extract attachments to separate files; stay in EML")
    p.add_argument("--delay", type=int, default=850, help="Pause between messages in ms")
    p.add_argument("--timeout", type=int, default=60, help="Seconds to wait for download start")
    p.add_argument("--retries", type=int, default=2)
    p.add_argument("--max-errors", type=int, default=8)
    p.add_argument("--max-scrolls", type=int, default=10000)
    p.add_argument("--executable", help="Optional path to Chromium/Chrome/Brave")
    p.add_argument("--channel", choices=["chrome", "msedge", "chromium"], default="chromium")
    p.add_argument("--viewport-height", type=int, default=900, help="Browser viewport height (600-2000)")
    p.add_argument("--verify", action="store_true")
    p.add_argument("--self-test", action="store_true")
    p.add_argument("--dry-run", action="store_true", help="Walk folders and list rows without downloading")
    a = p.parse_args()
    a.output = a.output.expanduser().resolve()
    a.debug = a.debug or a.debug_html

    if a.self_test:
        self_test()
        return 0
    if a.all:
        a.limit = 0
    if min(a.limit, a.retries, a.delay) < 0 or min(a.timeout, a.max_errors, a.max_scrolls) < 1:
        p.error("Invalid numeric values")
    if not 600 <= a.viewport_height <= 2000:
        p.error("viewport-height must be between 600 and 2000")

    os.umask(0o077)
    a.output.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        level=logging.DEBUG if a.debug else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.StreamHandler(), logging.FileHandler(a.output / "backup.log", encoding="utf-8")]
    )

    if a.verify:
        if not (a.output / "correos.sqlite").is_file():
            print("No database to verify")
            return 2
        s = Store(a.output, not a.no_attachments)
        try:
            return 0 if s.verify() else 2
        finally:
            s.close()

    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("Install Playwright: python3 -m pip install playwright && python3 -m playwright install chromium")
        return 2

    result = 0
    try:
        with sync_playwright() as pw:
            launch = {"headless": False}
            if a.executable:
                launch["executable_path"] = a.executable
            elif a.channel != "chromium":
                launch["channel"] = a.channel
            b = pw.chromium.launch(**launch)
            ctx = b.new_context(accept_downloads=True, locale="es-CL", viewport={"width": 1280, "height": a.viewport_height})
            page = ctx.new_page()
            page.set_default_timeout(5000)
            page.goto(URL, wait_until="domcontentloaded", timeout=60000)

            print("\nLog in to Outlook Web manually.")
            print("IMPORTANT: Settings > Mail > Layout: show as individual messages, not conversations. Disable Focused if possible.")
            print("Expand all folders. Don't switch folders during a download.")
            print("To avoid read-state changes, disable auto-mark-as-read on open.")
            print("No profile or password is saved.")
            input("When you see your mailbox and it's ready, press Enter here: ")

            if not DOMAIN_RE.match(page.url):
                raise RuntimeError("Not on Outlook Web; aborting")

            # Verify mailbox loaded
            if not any(page.locator(sel).count() for sel in ROWS) and page.locator(FOLDER).count() == 0:
                print("WARNING: No messages or folders detected. Expired session or pending MFA?")

            r = Runner(page, Store(a.output, not a.no_attachments), a)

            if a.dry_run:
                print("\n=== DRY-RUN MODE ===")
                r.all_folders()
                print("Dry-run complete. No messages downloaded.")
            elif a.manual:
                r.manual()
            else:
                r.all_folders()

            print(f"\nDownloads this run: {r.done}; issues: {r.errors}.")
            if r.errors:
                result = 2
            ctx.close()
            b.close()
    except KeyboardInterrupt:
        print("\nInterrupted: saved downloads remain available.")
        result = 130
    except Exception as ex:
        LOG.error("%s: %s", type(ex).__name__, (str(ex).splitlines() or [repr(ex)])[0])
        LOG.debug("Main error detail", exc_info=True)
        result = 2
    finally:
        # Export and verify on exit
        if "r" in locals() and hasattr(r, "s"):
            print("Accumulated inventory:", r.s.export())
            r.s.close()
            print("Directory:", a.output)
            print("Check carpetas.csv, intentos.csv, conversaciones.csv, manifest.json.")
            print("Observed visible end does not prove server delivered all messages.")
    return result


if __name__ == "__main__":
    sys.exit(main())