# Uploads report folder to RED platform and sends MS Teams alert
# Fill in _upload() and _alert() once mentor provides RED API docs

import logging
from pathlib import Path
import requests
from config.settings import settings

logger = logging.getLogger(__name__)

class RedClient:

    def deliver(self, path: Path, title: str = "GenAI Analytics Report") -> bool:
        if not settings.RED_API_URL or not settings.RED_API_KEY:
            self._local_fallback(path)
            return False
        try:
            url = self._upload(path)
            self._alert(title, url, path)
            logger.info(f"Delivered via RED → {settings.RED_TEAMS_CHANNEL}")
            return True
        except Exception as e:
            logger.error(f"RED delivery failed: {e}")
            self._local_fallback(path)
            return False

    def _upload(self, path: Path) -> str:
        # TODO: fill in once RED API docs are available
        headers = {"Authorization": f"Bearer {settings.RED_API_KEY}"}
        with open(path, "rb") as f:
            resp = requests.post(
                f"{settings.RED_API_URL}/files/upload",
                headers=headers,
                files={"file": (path.name, f)},
                timeout=60,
            )
        resp.raise_for_status()
        return resp.json().get("url", "")

    def _alert(self, title: str, url: str, path: Path):
        # TODO: fill in once RED API docs are available
        requests.post(
            f"{settings.RED_API_URL}/alerts/teams",
            headers={"Authorization": f"Bearer {settings.RED_API_KEY}", "Content-Type": "application/json"},
            json={"channel": settings.RED_TEAMS_CHANNEL, "title": title,
                  "message": f"Report ready: {path.name}", "file_url": url},
            timeout=30,
        ).raise_for_status()

    def _local_fallback(self, path: Path):
        print(f"\n── Report saved locally ──────────────────────────────")
        print(f"  Path : {path.resolve()}")
        print(f"  RED not configured — set RED_API_URL + RED_API_KEY in .env")
        print(f"──────────────────────────────────────────────────────\n")
