from app.env_loader import load_dotenv

load_dotenv()

from app.config import HOST, PORT  # noqa: E402
from app.web import create_app  # noqa: E402

app = create_app()


if __name__ == "__main__":
    print(f"Procurement Agent v4: http://{HOST}:{PORT}")
    app.run(host=HOST, port=PORT, debug=False, threaded=True)
