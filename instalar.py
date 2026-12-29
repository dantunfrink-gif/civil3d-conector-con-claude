"""Prepara el conector en esta PC. Se abre con INSTALAR.bat."""
import json
import subprocess
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
PY = AQUI / ".venv" / "Scripts" / "python.exe"

# Un .venv copiado de otra PC no sirve: se comprueba que arranque
if not (PY.exists() and subprocess.run([str(PY), "-V"], capture_output=True).returncode == 0):
    print("Creando el entorno de Python...")
    subprocess.run([sys.executable, "-m", "venv", "--clear", str(AQUI / ".venv")], check=True)
print("Instalando lo necesario (requiere internet)...")
subprocess.run([str(PY), "-m", "pip", "install", "-q", "--disable-pip-version-check",
                "-r", str(AQUI / "requirements.txt")], check=True)
conf = {"mcpServers": {"civil3d": {"command": str(PY), "args": [str(AQUI / "civil3d_mcp.py")]}}}
(AQUI / ".mcp.json").write_text(json.dumps(conf, indent=2, ensure_ascii=False), encoding="utf-8")
print("LISTO. Abra esta carpeta en Claude Code y acepte el conector 'civil3d'.")
