import os
from pathlib import Path

HOST = os.environ.get("HOST", "127.0.0.1")
PORT = int(os.environ.get("PORT", "8443"))
if not 1 <= PORT <= 65535:
    raise ValueError("PORT должен быть между 1 и 65535")
ROOT = Path(__file__).resolve().parent.parent


def data_root() -> Path:
    return Path(os.environ.get("PROCUREMENT_DATA_ROOT") or ROOT / "data").expanduser().resolve()


DATA_ROOT = data_root()
