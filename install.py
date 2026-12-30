"""Install the public skill in a new directory without replacing existing skills."""
import argparse
import hashlib
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from urllib.request import urlopen
import venv

ROOT = Path(__file__).resolve().parent
STANDARD = Path("references/СТП.pdf")
URL = "https://www.bsuir.by/m/12_100229_1_185678.pdf"
SHA256 = "f14521ce932c3ffc2cd2c17cf7d3c2aa65e566cbbe746ee90251541bdb910332"
ENV = Path.home() / ".local/share/gost-docs/venv"
FILES = (
    "SKILL.md", "README.md", "requirements.txt", "install.py", "agents/openai.yaml",
    "references/diploma.md", "references/graphics.md", "references/lab.md",
    "references/layout.md", "references/rules-2026.md",
    "scripts/stp_docx.py", "scripts/check_word_toc.ps1",
    "tests/test_lab_checks.py", "tests/test_portable.py",
)


def standard(path):
    if path:
        data = path.read_bytes()
    else:
        with urlopen(URL, timeout=30) as response:
            data = response.read(8 * 1024 * 1024)
    if hashlib.sha256(data).hexdigest() != SHA256:
        raise ValueError("СТП не совпадает с проверенной редакцией 01–2024.")
    return data


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--dest", type=Path, default=Path.home()/".agents/skills/gost-docs",
                        help="Новая папка с именем gost-docs")
    source = parser.add_mutually_exclusive_group()
    source.add_argument("--pdf", type=Path, help="Локальный проверенный СТП 01–2024")
    source.add_argument("--no-pdf", action="store_true", help="Установить без оригинала СТП")
    args = parser.parse_args()
    if sys.version_info < (3, 10):
        parser.error("Нужен Python 3.10+")
    dest = args.dest.expanduser().absolute()
    if dest.name != "gost-docs" or os.path.lexists(dest):
        parser.error(f"Укажи новую папку gost-docs. Уже существующие файлы сохраняются: {dest}")
    for home in {Path.home()/".codex", Path(os.environ.get("CODEX_HOME") or Path.home()/".codex")}:
        legacy = home/"skills/gost-docs"
        if dest == Path.home()/".agents/skills/gost-docs" and (legacy/"SKILL.md").exists():
            parser.error(f"Уже есть скилл в {legacy}. Перенеси его в резервную папку вне skills.")
    data = None
    if not args.no_pdf:
        local = ROOT/STANDARD
        try:
            data = standard(args.pdf or (local if local.is_file() else None))
        except (OSError, ValueError) as exc:
            parser.error(f"{exc} Используй --pdf ПУТЬ или --no-pdf.")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent, prefix=".gost-build-") as tmp:
        stage = Path(tmp)/"gost-docs"
        for name in FILES:
            target = stage/name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(ROOT/name, target)
        if data:
            (stage/STANDARD).write_bytes(data)
        python = ENV/("Scripts/python.exe" if os.name == "nt" else "bin/python")
        if not (ENV/"pyvenv.cfg").is_file():
            if ENV.exists() and any(ENV.iterdir()):
                parser.error(f"Папка занята: {ENV}")
            venv.EnvBuilder(with_pip=True).create(ENV)
        def run(*cmd):
            subprocess.run([str(python), "-B", *cmd], check=True, cwd=stage)
        run("-m", "pip", "install", "--disable-pip-version-check", "-r", "requirements.txt")
        run("-m", "pip", "check")
        run("-m", "unittest", "discover", "-s", "tests", "-v")
        if os.path.lexists(dest):
            parser.error(f"Папка уже существует: {dest}")
        stage.rename(dest)
    print(f"Установлено в {dest}\nPython: {python}")
    if not data:
        print("СТП.pdf отсутствует. Для сверки оригинала передай PDF вместе с заданием.")
    print("Открой Codex и введи $gost-docs")


if __name__ == "__main__":
    main()
