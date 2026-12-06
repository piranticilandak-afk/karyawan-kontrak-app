import base64
import json
import os
import urllib.request


def upload_file_to_drive(file_storage, filename):
    webhook_url = os.environ.get("APPS_SCRIPT_UPLOAD_URL", "").strip()
    if not webhook_url:
        raise ValueError("Environment variable APPS_SCRIPT_UPLOAD_URL belum diatur.")

    file_bytes = file_storage.read()
    encoded_b64 = base64.b64encode(file_bytes).decode("utf-8")
    mimetype = file_storage.mimetype or "application/octet-stream"

    payload = json.dumps(
        {
            "filename": filename,
            "mimeType": mimetype,
            "base64": encoded_b64,
        }
    ).encode("utf-8")

    req = urllib.request.Request(
        webhook_url,
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )

    with urllib.request.urlopen(req, timeout=60) as resp:
        raw_body = resp.read().decode("utf-8")

    result = json.loads(raw_body)
    if not result.get("ok") or not result.get("url"):
        raise RuntimeError(result.get("error") or "Respon Apps Script tidak valid.")

    return result["url"]