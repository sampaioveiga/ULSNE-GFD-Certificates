"""Entry point do GFD-Envio-Certificados: configura DPI awareness, carrega config e arranca a GUI."""
from __future__ import annotations

import sys
from pathlib import Path


def _set_dpi_awareness() -> None:
    """Tell Windows to render the window at full DPI, avoiding blurry text."""
    try:
        import ctypes
        # SetProcessDpiAwarenessContext with DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2
        ctypes.windll.shcore.SetProcessDpiAwarenessContext(-4)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _find_config() -> Path:
    """Return config.ini path: next to exe (frozen) or next to src/ (dev)."""
    if getattr(sys, "frozen", False):
        base = Path(sys.executable).parent
    else:
        base = Path(__file__).resolve().parent.parent
    return base / "config.ini"


def main() -> None:
    _set_dpi_awareness()

    from .config import load_config
    from .gui_envio import EnvioApp

    config_path = _find_config()
    cfg = load_config(config_path)

    app = EnvioApp(cfg)
    app.mainloop()


if __name__ == "__main__":
    main()
