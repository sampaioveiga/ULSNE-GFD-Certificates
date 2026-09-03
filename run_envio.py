"""Entry point para PyInstaller (GFD-Envio-Certificados) — mantém src/ como pacote Python."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from src.main_envio import main  # noqa: E402

if __name__ == "__main__":
    main()
