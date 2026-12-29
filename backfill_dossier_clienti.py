"""
backfill_dossier_clienti.py

Popola DOSSIER CLIENTI a partire dalle fatture in FATTURE_{YEAR}, poi copia
tutti i documenti cliente trovati nelle altre cartelle di Desktop/{YEAR}/.
I file in vecchio formato (3-123 CLIENTE.pdf) vengono rinominati aggiungendo
il prefisso tipo (BC_, FT_, PC_, OC_) dedotto dalla cartella sorgente.
Copia inoltre BC e FT nelle cartelle esistenti di DIRETTE_{YEAR} e
GRENKE_{YEAR}/PRATICHE IN CORSO (Desktop root, solo se la cartella cliente esiste).

Uso:
    python backfill_dossier_clienti.py            # esegue la copia
    python backfill_dossier_clienti.py --dry-run  # mostra cosa farebbe senza copiare
"""

import os
import re
import shutil
import sys
from pathlib import Path

# ── Configurazione ────────────────────────────────────────────────────────────

YEAR    = "2026"
DESKTOP = Path("C:/Users") / os.getenv("USERNAME", "Fabio") / "Desktop"
BASE    = DESKTOP / YEAR

DOSSIER_CLIENTI = BASE / "DOSSIER CLIENTI"
DIRETTE_ROOT    = DESKTOP / f"DIRETTE_{YEAR}"                       # Desktop/DIRETTE_2026/
GRENKE_ROOT     = DESKTOP / f"GRENKE_{YEAR}" / "PRATICHE IN CORSO"  # Desktop/GRENKE_2026/PRATICHE IN CORSO/

# Cartelle da NON scansionare come sorgente (sono destinazioni)
EXCLUDE_DIRS = {"DOSSIER CLIENTI", "DOSSIER FORNITORI"}

# Mappa cartella sorgente → prefisso tipo (per file in vecchio formato)
FOLDER_TIPO: dict[str, str] = {
    f"BOLLE_{YEAR}":             "BC",
    f"FATTURE_{YEAR}":           "FT",
    f"PREVENTIVI_{YEAR}":        "PC",
    f"ORDINI _CLIENTI_{YEAR}":   "OC",   # nota: spazio nel nome cartella
    f"ORDINI_CLIENTI_{YEAR}":    "OC",
    f"ORDINI_A_FORNITORI_{YEAR}": "OF",
}

DRY_RUN = "--dry-run" in sys.argv

# ── Parsing nomi file ─────────────────────────────────────────────────────────

# Nuovo formato:       FT_1234_ROSSI SRL.pdf  /  BC_45_FIORI DI CAMPO.pdf
_NEW_RE = re.compile(r"^([A-Z]{2,3})_([\d/\-]+)_(.+)\.pdf$", re.IGNORECASE)

# Vecchio formato con tipo:  OF 3-56 CICERI SRL.pdf  /  OF 3-65 ECO POINT SRL 08-06-2026.pdf
_OLD_TYPED_RE = re.compile(
    r"^(BC|FT|PC|OC|OF)\s+([\d/\-]+)\s+(.+?)(?:\s+\d{2}[-/]\d{2}[-/]\d{4})?\.pdf$",
    re.IGNORECASE,
)

# Vecchio formato senza tipo:  3-123 ROSSI SRL.pdf
_OLD_RE = re.compile(r"^([\d/\-]+)\s+(.+)\.pdf$", re.IGNORECASE)


def estrai_tipo_e_cliente(nome_file: str) -> tuple[str | None, str | None]:
    """Ritorna (tipo, cliente) dal nome file, oppure (None, None) se non riconoscibile."""
    m = _NEW_RE.match(nome_file)
    if m:
        return m.group(1).upper(), m.group(3).strip()
    m = _OLD_TYPED_RE.match(nome_file)
    if m:
        return m.group(1).upper(), m.group(3).strip()
    m = _OLD_RE.match(nome_file)
    if m:
        return "OLD", m.group(2).strip()
    return None, None


def dest_filename(f: Path, tipo: str, folder_name: str) -> str:
    """
    Ritorna il nome file di destinazione.
    - File nuovi (tipo != OLD): gia' prefissati, usa nome originale.
    - File vecchi (tipo == OLD): aggiunge prefisso dedotto dalla cartella sorgente.
    """
    if tipo != "OLD":
        return f.name
    prefix = FOLDER_TIPO.get(folder_name, "DOC")
    return f"{prefix}_{f.name}"


# ── Copia ─────────────────────────────────────────────────────────────────────

def copia_se_mancante(src: Path, dst_dir: Path, name: str) -> str:
    """Copia src in dst_dir con nome `name` se non esiste gia'."""
    dst = dst_dir / name
    if dst.exists():
        return "presente"
    if DRY_RUN:
        return "simulato"
    dst_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)
    return "copiato"


def _log(esito: str, src_label: str, dst_label: str, cnt: dict) -> None:
    if esito == "copiato":
        cnt["copiati"] += 1
        print(f"   [OK]       {src_label}  ->  {dst_label}")
    elif esito == "simulato":
        cnt["simulati"] += 1
        print(f"   [DRY-RUN]  {src_label}  ->  {dst_label}")
    else:
        cnt["presenti"] += 1


# ── Main ──────────────────────────────────────────────────────────────────────

def main() -> None:
    if DRY_RUN:
        print("=" * 60)
        print("  MODALITA DRY-RUN -- nessun file verra copiato")
        print("=" * 60)

    if not BASE.exists():
        print(f"[ERRORE] Cartella anno non trovata: {BASE}")
        return

    fatture_dir = BASE / f"FATTURE_{YEAR}"
    if not fatture_dir.exists():
        print(f"[ERRORE] FATTURE_{YEAR} non trovata: {fatture_dir}")
        return

    # ── Step 1: costruisci set clienti dalle fatture ─────────────────────────
    print(f"\n1. Leggo clienti da FATTURE_{YEAR}/")
    clienti: set[str] = set()
    for f in sorted(fatture_dir.glob("*.pdf")):
        _, client = estrai_tipo_e_cliente(f.name)
        if client:
            clienti.add(client)
        else:
            print(f"   [SKIP] nome non riconoscibile: {f.name}")

    if not clienti:
        print("   Nessun cliente trovato in FATTURE -- uscita.")
        return

    print(f"   {len(clienti)} clienti trovati")

    # ── Step 2: crea cartelle DOSSIER CLIENTI ────────────────────────────────
    print(f"\n2. {'Creo' if not DRY_RUN else 'Creerei'} cartelle in DOSSIER CLIENTI/")
    for c in sorted(clienti):
        dest = DOSSIER_CLIENTI / c
        if not dest.exists():
            if not DRY_RUN:
                dest.mkdir(parents=True, exist_ok=True)
            print(f"   [nuova] {c}/")
        else:
            print(f"   [esiste] {c}/")

    # ── Step 3: scansiona tutte le cartelle di BASE → DOSSIER CLIENTI ────────
    source_dirs = sorted(
        d for d in BASE.iterdir()
        if d.is_dir() and d.name not in EXCLUDE_DIRS
    )

    print(f"\n3. Scansione {len(source_dirs)} cartelle -> DOSSIER CLIENTI/")

    cnt = {"copiati": 0, "simulati": 0, "presenti": 0}

    for source_dir in source_dirs:
        n_cartella = 0
        for f in sorted(source_dir.rglob("*.pdf")):
            tipo, client = estrai_tipo_e_cliente(f.name)
            if not client or client not in clienti:
                continue
            name = dest_filename(f, tipo, source_dir.name)
            esito = copia_se_mancante(f, DOSSIER_CLIENTI / client, name)
            _log(esito, f"{source_dir.name}/{f.name}", f"DOSSIER CLIENTI/{client}/{name}", cnt)
            if esito != "presente":
                n_cartella += 1
        if n_cartella == 0:
            print(f"   {source_dir.name}/: nessun documento cliente da copiare")

    # ── Step 4: DIRETTE (BC → /DDT/, FT → /, solo cartelle esistenti) ────────
    print(f"\n4. Copia BC/FT in DIRETTE_{YEAR}/ (solo cartelle gia' esistenti)")

    if not DIRETTE_ROOT.exists():
        print(f"   Cartella non trovata: {DIRETTE_ROOT} -- skip.")
    else:
        clienti_dirette = {d.name for d in DIRETTE_ROOT.iterdir() if d.is_dir()}
        da_copiare = clienti & clienti_dirette
        if not da_copiare:
            print("   Nessun cliente con cartella in DIRETTE -- skip.")
        else:
            print(f"   {len(da_copiare)} clienti con cartella DIRETTE")
            for source_dir in sorted(d for d in BASE.iterdir()
                                     if d.is_dir() and d.name not in EXCLUDE_DIRS):
                for f in sorted(source_dir.rglob("*.pdf")):
                    tipo, client = estrai_tipo_e_cliente(f.name)
                    if not client or client not in da_copiare:
                        continue
                    effective = tipo if tipo != "OLD" else FOLDER_TIPO.get(source_dir.name, "")
                    if effective not in {"BC", "FT"}:
                        continue
                    name = dest_filename(f, tipo, source_dir.name)
                    sub = "DDT" if effective == "BC" else ""
                    dst_dir = DIRETTE_ROOT / client / sub if sub else DIRETTE_ROOT / client
                    esito = copia_se_mancante(f, dst_dir, name)
                    dst_label = f"DIRETTE_{YEAR}/{client}/" + (f"{sub}/" if sub else "") + name
                    _log(esito, f"{source_dir.name}/{f.name}", dst_label, cnt)

    # ── Step 5: GRENKE PRATICHE IN CORSO (BC e FT, solo cartelle esistenti) ──
    print(f"\n5. Copia BC/FT in GRENKE_{YEAR}/PRATICHE IN CORSO/ (solo cartelle gia' esistenti)")

    if not GRENKE_ROOT.exists():
        print(f"   Cartella non trovata: {GRENKE_ROOT} -- skip.")
    else:
        clienti_grenke = {d.name for d in GRENKE_ROOT.iterdir() if d.is_dir()}
        da_copiare_g = clienti & clienti_grenke
        if not da_copiare_g:
            print("   Nessun cliente con cartella GRENKE -- skip.")
        else:
            print(f"   {len(da_copiare_g)} clienti con cartella GRENKE")
            for source_dir in sorted(d for d in BASE.iterdir()
                                     if d.is_dir() and d.name not in EXCLUDE_DIRS):
                for f in sorted(source_dir.rglob("*.pdf")):
                    tipo, client = estrai_tipo_e_cliente(f.name)
                    if not client or client not in da_copiare_g:
                        continue
                    effective = tipo if tipo != "OLD" else FOLDER_TIPO.get(source_dir.name, "")
                    if effective not in {"BC", "FT"}:
                        continue
                    name = dest_filename(f, tipo, source_dir.name)
                    esito = copia_se_mancante(f, GRENKE_ROOT / client, name)
                    _log(esito, f"{source_dir.name}/{f.name}",
                         f"GRENKE_{YEAR}/PRATICHE IN CORSO/{client}/{name}", cnt)

    # ── Step 6: DOSSIER FORNITORI da ORDINI_A/DA_FORNITORI ───────────────────
    of_dir: Path | None = None
    for candidate in (f"ORDINI_DA_FORNITORI_{YEAR}", f"ORDINI_A_FORNITORI_{YEAR}"):
        p = BASE / candidate
        if p.exists():
            of_dir = p
            break

    print(f"\n6. Dossier fornitori da {of_dir.name if of_dir else 'ORDINI_FORNITORI (non trovata)'}/")

    if of_dir is None:
        print("   Cartella ordini fornitori non trovata -- skip.")
    else:
        dossier_fornitori = BASE / "DOSSIER FORNITORI"
        fornitori: set[str] = set()
        for f in sorted(of_dir.glob("*.pdf")):
            tipo, forn = estrai_tipo_e_cliente(f.name)
            if forn:
                fornitori.add(forn)
            else:
                print(f"   [SKIP] nome non riconoscibile: {f.name}")

        if not fornitori:
            print("   Nessun fornitore trovato -- skip.")
        else:
            print(f"   {len(fornitori)} fornitori trovati")
            for forn in sorted(fornitori):
                dest = dossier_fornitori / forn
                if not dest.exists():
                    if not DRY_RUN:
                        dest.mkdir(parents=True, exist_ok=True)
                    print(f"   [nuova] {forn}/")
                else:
                    print(f"   [esiste] {forn}/")

            for f in sorted(of_dir.rglob("*.pdf")):
                tipo, forn = estrai_tipo_e_cliente(f.name)
                if not forn or forn not in fornitori:
                    continue
                name = dest_filename(f, tipo, of_dir.name)
                esito = copia_se_mancante(f, dossier_fornitori / forn, name)
                _log(esito, f"{of_dir.name}/{f.name}", f"DOSSIER FORNITORI/{forn}/{name}", cnt)

    # ── Riepilogo ─────────────────────────────────────────────────────────────
    print(f"\n{'=' * 60}")
    if DRY_RUN:
        print(f"  DRY-RUN: {cnt['simulati']} da copiare, {cnt['presenti']} gia presenti")
        print("  Rimuovi --dry-run per eseguire la copia.")
    else:
        print(f"  Completato: {cnt['copiati']} copiati, {cnt['presenti']} gia presenti")
    print("=" * 60)


if __name__ == "__main__":
    main()
