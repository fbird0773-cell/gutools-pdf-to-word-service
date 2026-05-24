"""Smoke check for the isolated PDF-to-Word service."""

from src.app import create_app
from src.config import HEALTH_PATH


def main() -> int:
    app = create_app()
    assert app is not None, "Flask app was not created"

    client = app.test_client()
    resp = client.get(HEALTH_PATH)
    assert resp.status_code == 200, f"unexpected status: {resp.status_code}"

    data = resp.get_json()
    assert data["ok"] is True
    assert data["service"] == "pdf-to-word"
    print("SUCCESS: P0_1E_20D_B_SMOKE_CHECK_PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())