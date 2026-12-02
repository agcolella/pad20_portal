# File: export_repo.py | v1.0 | 2026-12-02 | Estrae struttura e file sorgente principali di un repo locale in un unico file di testo
import os
from pathlib import Path

EXCLUDE_DIRS = {'.git', '.venv', 'venv', '__pycache__', 'node_modules', '.idea', '.vscode', 'dist', 'build'}
INCLUDE_EXTS = {'.py', '.json', '.yaml', '.yml', '.toml', '.md', '.txt', '.sh', '.html', '.css', '.js'}
OUTPUT_FILE = 'repo_snapshot.txt'

def export_repository(root_dir='.'):
    root = Path(root_dir).resolve()
    lines = [f"=== REPOSITORY SNAPSHOT: {root.name} ===\n"]

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted([d for d in dirnames if d not in EXCLUDE_DIRS])
        for filename in sorted(filenames):
            if filename == OUTPUT_FILE or filename == 'export_repo.py':
                continue
            filepath = Path(dirpath) / filename
            if filepath.suffix.lower() in INCLUDE_EXTS:
                rel_path = filepath.relative_to(root)
                lines.append(f"\n{'='*60}\nFILE: {rel_path}\n{'='*60}\n")
                try:
                    lines.append(filepath.read_text(encoding='utf-8'))
                except Exception as e:
                    lines.append(f"[Errore lettura file: {e}]\n")

    Path(OUTPUT_FILE).write_text("".join(lines), encoding='utf-8')
    print(f"Esportazione completata in: {OUTPUT_FILE} ({len(lines)} blocchi elaborati)")

if __name__ == '__main__':
    export_repository()
