import logging
import os

from app.env_loader import load_dotenv

if os.environ.get("PROCUREMENT_LOAD_DOTENV", "1") != "0":
    load_dotenv()

from app.config import HOST, PORT  # noqa: E402
from app.web import create_app  # noqa: E402

app = create_app()


if __name__ == "__main__":
    if os.environ.get("AUTH_PROVIDER", "").strip().lower() == "sso":
        logging.getLogger("werkzeug").setLevel(logging.WARNING)
    app.run(host=HOST, port=PORT, debug=False, threaded=True, load_dotenv=False)
