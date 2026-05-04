import os
import socket
import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parent
VENV_PYTHON = ROOT / ".venv" / "Scripts" / "python.exe"
MOBILE_PORT = "8502"


def run(command: list[str], check: bool = True) -> int:
    print(">", " ".join(command))
    completed = subprocess.run(command, cwd=ROOT)
    if check and completed.returncode != 0:
        raise SystemExit(completed.returncode)
    return completed.returncode


def ensure_venv() -> None:
    if VENV_PYTHON.exists():
        return
    run([sys.executable, "-m", "venv", ".venv"])


def get_lan_ip() -> str:
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        sock.connect(("8.8.8.8", 80))
        return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"
    finally:
        sock.close()


def find_free_port(start_port: int = 8502, max_tries: int = 30) -> int:
    for port in range(start_port, start_port + max_tries):
        probe = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            probe.bind(("0.0.0.0", port))
            return port
        except OSError:
            continue
        finally:
            probe.close()
    raise RuntimeError("Не удалось найти свободный порт для мобильного запуска.")


def main() -> None:
    os.chdir(ROOT)
    ensure_venv()
    run([str(VENV_PYTHON), "-m", "pip", "install", "--upgrade", "pip"])
    run([str(VENV_PYTHON), "-m", "pip", "install", "-r", "requirements.txt"])

    lan_ip = get_lan_ip()
    selected_port = find_free_port(start_port=int(MOBILE_PORT))
    print()
    print("Мобильный режим запущен.")
    print(f"Откройте на смартфоне: http://{lan_ip}:{selected_port}")
    print("Для iPhone: Safari -> Поделиться -> На экран Домой.")
    print()

    run(
        [
            str(VENV_PYTHON),
            "-m",
            "streamlit",
            "run",
            "app.py",
            "--server.address",
            "0.0.0.0",
            "--server.port",
            str(selected_port),
            "--server.headless",
            "true",
        ],
        check=False,
    )


if __name__ == "__main__":
    main()
