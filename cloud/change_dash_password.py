"""Re-encrypt the phone dashboards after the owner changes the password."""
import base64
import json
import os
import sys
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

def decrypt(password, packed):
    blob = base64.b64decode(packed.strip())
    salt, iv, data = blob[:16], blob[16:28], blob[28:]
    if len(iv) < 8:
        raise SystemExit("The password change request is not valid.")
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=200000)
    key = kdf.derive(password.encode("utf-8"))
    try:
        plain = AESGCM(key).decrypt(iv, data, None)
    except Exception:
        raise SystemExit("That password did not open the dashboard.")
    return json.loads(plain)

def encrypt(password, obj, dest):
    plain = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    salt = os.urandom(16)
    iv = os.urandom(12)
    kdf = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=200000)
    key = kdf.derive(password.encode("utf-8"))
    blob = salt + iv + AESGCM(key).encrypt(iv, plain, None)
    open(dest, "w", encoding="utf-8").write(base64.b64encode(blob).decode("ascii"))

os.makedirs(sys.argv[4], exist_ok=True)
current = open(sys.argv[1], encoding="utf-8").read().replace("\r", "").replace("\n", "")
sealed = open(sys.argv[2], encoding="utf-8").read()
payload_path = sys.argv[3]
out_dir = sys.argv[4]
if not current:
    raise SystemExit("The current password is missing.")
request = decrypt(current, sealed)
new_password = str(request.get("next") or "")
if len(new_password) < 4:
    raise SystemExit("The new password is too short.")
payload = decrypt(current, open(payload_path, encoding="utf-8").read())
track = dict(payload)
track.pop("sites", None)
track.pop("pending", None)
board = payload.get("accessBoard")
if not isinstance(board, dict):
    raise SystemExit("The access report is missing.")
encrypt(new_password, payload, os.path.join(out_dir, "payload.enc"))
encrypt(new_password, track, os.path.join(out_dir, "track.enc"))
encrypt(new_password, board, os.path.join(out_dir, "access.enc"))
open(os.path.join(out_dir, "dash-pass.txt"), "w", encoding="utf-8").write(new_password)
print("Password updated for all dashboards.")
