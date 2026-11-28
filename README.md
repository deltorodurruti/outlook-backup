# outlook-backup

**Local backup of Outlook Web (Microsoft 365 / Outlook.com) via visible browser automation.**

No private APIs. No credentials stored. No messages modified, moved, or sent. Designed for locked-down enterprise/university tenants where IMAP/Graph API is disabled.

---

## Why this exists

Many organizations (universities, enterprises, government) disable IMAP, POP, and Microsoft Graph API access to Outlook. You can still read mail in the browser, but you can't export it programmatically.

This tool automates a **real, visible browser session** — you log in manually (including MFA/SSO), then the script:
- Walks your folder tree (including nested folders)
- Handles Focused / Other tabs in Inbox
- Downloads each message as **exact byte-for-byte EML** via "Download as .EML"
- Extracts attachments to disk with SHA-256 verification
- Stores everything in a local SQLite database with full-text search
- Generates a **verifiable integrity manifest** (`manifest.json`) for legal/evidentiary use

---

## Features

| Feature | Description |
|---------|-------------|
| **No private APIs** | Uses only the standard Outlook Web UI via Playwright |
| **Manual login** | You handle SSO, MFA, device approval — script never sees credentials |
| **Byte-perfect EML** | Original message bytes preserved; no reconstruction |
| **Attachment extraction** | Saved to `Adjuntos/<hash>/` with SHA-256 verification |
| **Deduplication** | Content-addressable (SHA-256) — same message in multiple folders stored once |
| **Resumable** | Ctrl+C anytime; re-run same command to continue without re-downloading |
| **Virtualization-aware** | Detects Outlook's virtualized lists; warns if messages may be missed |
| **Multi-language** | UI selectors for EN, ES, FR, DE, PT, IT |
| **Integrity verification** | `manifest.json` + `verify` mode (SHA-256, orphan detection, FK checks, PRAGMA integrity) |
| **Single file** | ~1050 lines, no external dependencies beyond Playwright + stdlib |

---

## Requirements

- **Python 3.9+**
- **Playwright Chromium**: `python -m pip install playwright && python -m playwright install chromium`
- **macOS / Linux / Windows** (visible browser required — no headless)
- **RAM**: ~100 MB base + attachment size during extraction

---

## Quick Start

```bash
# 1. Clone & install
git clone https://github.com/<your-user>/outlook-backup.git
cd outlook-backup
python -m pip install playwright
python -m playwright install chromium

# 2. Verify it works
python outlook_backup.py --self-test

# 3. Dry run (no downloads — validates selectors, lists folders)
python outlook_backup.py --dry-run --debug

# 4. Real backup (start with a small limit)
python outlook_backup.py --limit 10 --debug

# 5. Full backup (no limit)
python outlook_backup.py --all --debug
```

---

## Usage

### First run — dry run

```bash
python outlook_backup.py --dry-run --debug --output ~/Desktop/outlook-backup
```

1. Browser opens to `outlook.cloud.microsoft`
2. **Log in manually** (SSO, MFA, device approval)
3. **Expand all folders** in the left pane
4. **Disable**: "Focused Inbox" (Prioritarios), "Conversation grouping"
5. Optional: Disable "Mark as read on open" to minimize read-state changes
6. Press **Enter** in terminal when mailbox is ready

The script lists detected folders and message counts per tab — verify nothing is missing.

### Incremental backup

```bash
python outlook_backup.py --limit 50 --debug --output ~/Desktop/outlook-backup
```
- Select folders by number (e.g., `1,3,5`) or press Enter for all
- Stops after 50 messages; re-run to continue

### Full backup

```bash
python outlook_backup.py --all --debug --output ~/Desktop/outlook-backup
```
- Runs until all folders processed or interrupted
- Safe to Ctrl+C anytime — progress saved

### Verify integrity

```bash
python outlook_backup.py --verify --output ~/Desktop/outlook-backup
```
Checks:
- SHA-256 of every EML and attachment matches database
- No orphan files in `Originales/` or `Adjuntos/`
- SQLite `PRAGMA integrity_check` + `foreign_key_check`
- Outputs: `Verified N EML and attachments. Failures: 0`

---

## Output Structure

```
~/Desktop/outlook-backup/
├── correos.sqlite           # SQLite DB (WAL + FK)
├── Originales/              # Byte-perfect EMLs (sharded by hash)
│   └── ab/                  # First 2 hex chars of SHA-256
│       └── abcd1234.eml
├── Adjuntos/                # Extracted attachments
│   └── abcd1234/
│       ├── 0_contract.pdf
│       └── 1_photo.jpg
├── Debug/                   # Screenshots + DOM snapshots (if --debug)
├── indice_correos.csv       # Message metadata
├── ubicaciones.csv          # Folder/tab/UI-key per message
├── adjuntos.csv             # Attachments with SHA-256
├── intentos.csv             # Per-message attempt log (saved/failed/skipped)
├── carpetas.csv             # Scan status per folder
├── conversaciones.csv       # Conversation IDs detected
├── resumen.json             # Total counts
├── manifest.json            # **Integrity manifest** — SHA-256 per file
└── respaldo.log             # Text log
```

### manifest.json (for legal/evidentiary use)

```json
{
  "generated_at": "2026-11-27T14:30:00+00:00",
  "totals": { "messages": 1247, "attachments": 312, ... },
  "files": [
    { "path": "Originales/ab/abcd1234.eml", "sha256": "abcd...", "bytes": 12345, "type": "message" },
    { "path": "Adjuntos/abcd1234/0_contract.pdf", "sha256": "ef12...", "bytes": 102400, "type": "attachment", "message_hash": "abcd...", "part": 0, "name": "contract.pdf", "mime": "application/pdf" }
  ]
}
```

Verify independently:
```bash
sha256sum -c <(jq -r '.files[] | "\(.sha256)  \(.path)"' manifest.json)
```

---

## Key Options

| Option | Description |
|--------|-------------|
| `--output DIR` | Output directory (default: `~/Desktop/outlook-backup`) |
| `--limit N` | Max downloads this run (default: 3) |
| `--all` | No limit |
| `--manual` | Pick folders interactively in browser |
| `--list-folders` | List detected folders and exit |
| `--debug` | Verbose logs + `Debug/` screenshots |
| `--debug-html` | Save full page HTML (contains PII — use carefully) |
| `--context-only` | Don't open messages if context menu fails |
| `--redownload` | Re-download even if backed up (keeps byte dedup) |
| `--no-attachments` | Keep attachments inside EML only |
| `--delay MS` | Pause between messages (default: 850) |
| `--timeout S` | Download wait timeout (default: 60) |
| `--retries N` | Retries per message (default: 2) |
| `--max-errors N` | Abort folder after N failures (default: 8) |
| `--executable PATH` | Custom Chromium/Chrome/Brave path |
| `--channel chrome|msedge|chromium` | Playwright channel (default: chromium) |
| `--verify` | Verify existing backup only |
| `--self-test` | Internal unit tests (no browser) |
| `--dry-run` | Walk folders, list rows, no downloads |

---

## How Resumption Works

- **Deduplication by content hash (SHA-256)** — not UI keys
- **Stable keys** (`data-message-id`) verify file exists + hash matches
- **Weak keys** (position + visible text) — **never** used to skip; only for audit
- **Attachments verified on resume** — if any attachment corrupted/missing, message re-downloads
- **Atomic writes** — file written via temp + fsync + `os.replace`; DB committed after

> **Same command = resume.** No special flags needed.

---

## Security & Privacy

- **No credentials stored** — session lives only in browser memory
- **No data leaves your machine** — no telemetry, no cloud, no AI
- **Read-only on server** — never deletes, moves, marks read, sends, or modifies mail
- **Minimizes read-state changes** — uses right-click context menu first
- **`umask 0o077`** — all created files `0600` (owner-only)
- **Debug directory `0700`** — screenshots/HTML not world-readable
- **CSV formula injection protection** — `=`, `+`, `-`, `@` prefixed with `'`

---

## For Enterprise / University Users

| Challenge | How this handles it |
|-----------|---------------------|
| IMAP/Graph disabled | Uses browser UI — works if you can open Outlook Web |
| SSO / SAML / Azure AD | You log in manually; script waits for your Enter |
| MFA / Authenticator | You approve; script doesn't interfere |
| Conditional Access / Device compliance | Your browser/device already compliant |
| "Focused Inbox" hides mail | Script scans both Focused + Other tabs automatically |
| Conversation grouping | Detects `data-conversation-id`; recommend disabling grouping |
| Virtualized lists (thousands of msgs) | Incremental scroll with new-element detection; warns if virtualization may hide items |
| Large attachments | Extracted to disk (RAM-limited); streaming not yet implemented |
| Legal hold / evidence | `manifest.json` + byte-perfect EML + SQLite + verify mode |

---

## Limitations

- **Visible browser required** — no headless (Outlook Web blocks headless)
- **Single-threaded** — one message at a time (~2,000–3,000 msgs/hour)
- **Attachment streaming** — loads full attachment into RAM during extraction (OK up to ~100MB; >500MB may OOM on 16GB)
- **No Graph API fallback** — purely UI automation
- **UI changes** — Microsoft updates Outlook Web; selectors may need updates (10 fallback selectors included)

---

## Development

```bash
# Run tests
python -m pytest test_outlook_backup.py -v

# Self-test (no browser)
python outlook_backup.py --self-test
```

---

## License

MIT — use at your own risk. Verify backups before relying on them for legal/evidentiary purposes.

---

## Disclaimer

This tool accesses **your own mailbox** via the standard web interface. It does not bypass authentication, exploit vulnerabilities, or access unauthorized data. Ensure your usage complies with your organization's policies and applicable laws. The author is not responsible for any misuse, data loss, or policy violations.