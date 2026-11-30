import os
from pathlib import Path

HOST = "127.0.0.1"
PORT = 8443
ROOT = Path(__file__).resolve().parent.parent


def data_root() -> Path:
    return Path(os.environ.get("PROCUREMENT_DATA_ROOT") or ROOT / "data").expanduser().resolve()


DATA_ROOT = data_root()
