"""Deploy Crossfoot Studio directly to Vercel via REST API (zero token logging, ssoProtection=None)."""

from __future__ import annotations

import base64
import json
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PUBLIC_DIR = ROOT / "apps" / "web" / "public"
ENV_FILE = ROOT.parent / ".env"
PROJECT_NAME = "crossfoot"


def load_vercel_token() -> str:
    if not ENV_FILE.exists():
        raise FileNotFoundError(f"Missing .env file at {ENV_FILE}")
    for line in ENV_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        k, v = line.split("=", 1)
        if k.strip() == "VERCEL_TOKEN":
            token = v.strip().strip('"').strip("'")
            if token:
                return token
    raise RuntimeError("VERCEL_TOKEN not found in .env")


def api_json(method: str, url: str, token: str, payload: dict[str, object] | None = None) -> dict[str, object]:
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(
        url,
        data=data,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        },
        method=method,
    )
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace")
        print(f"Vercel API HTTP {exc.code}: {err_body}", file=sys.stderr)
        raise


def deploy() -> dict[str, object]:
    token = load_vercel_token()
    files_payload = []
    for p in sorted(PUBLIC_DIR.rglob("*")):
        if not p.is_file():
            continue
        rel = p.relative_to(PUBLIC_DIR).as_posix()
        raw = p.read_bytes()
        files_payload.append(
            {
                "file": rel,
                "data": base64.b64encode(raw).decode("ascii"),
                "encoding": "base64",
            }
        )

    body: dict[str, object] = {
        "name": PROJECT_NAME,
        "files": files_payload,
        "projectSettings": {"framework": None},
        "target": "production",
    }
    res = api_json("POST", "https://api.vercel.com/v13/deployments", token, body)
    dep_id = res.get("id")

    # Wait up to 90s for READY state
    state = res.get("readyState")
    for _ in range(30):
        if state in ("READY", "ERROR", "CANCELED"):
            break
        time.sleep(3)
        status = api_json("GET", f"https://api.vercel.com/v13/deployments/{dep_id}", token)
        state = status.get("readyState")
        res = status

    # Disable Vercel SSO protection so public reviewers can open zero-seat links
    api_json("PATCH", f"https://api.vercel.com/v9/projects/{PROJECT_NAME}", token, {"ssoProtection": None})
    return res


if __name__ == "__main__":
    res = deploy()
    url = res.get("url")
    alias = res.get("alias") or []
    ready_state = res.get("readyState")
    print(f"DEPLOYED: https://{url} (state={ready_state})")
    if alias:
        print("ALIASES:", [f"https://{a}" for a in alias])
