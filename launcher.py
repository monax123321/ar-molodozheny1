import os
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parent
VENV_PYTHON = ROOT / ".venv" / "Scripts" / "python.exe"


def run(command: list[str], check: bool = True) -> int:
    print(">", " ".join(command))
    completed = subprocess.run(command, cwd=ROOT)
    if check and completed.returncode != 0:
        raise SystemExit(completed.returncode)
    return completed.returncode


def ensure_venv() -> None:
    if VENV_PYTHON.exists():
        return
    creator = [sys.executable, "-m", "venv", ".venv"]
    run(creator)


def main() -> None:
    os.chdir(ROOT)
    ensure_venv()
    run([str(VENV_PYTHON), "-m", "pip", "install", "--upgrade", "pip"])
    run([str(VENV_PYTHON), "-m", "pip", "install", "-r", "requirements.txt"])
    run([str(VENV_PYTHON), "-m", "streamlit", "run", "app.py"], check=False)


if __name__ == "__main__":
    main()
