"""
Offline & CI Ed25519 Release Signing Tool for Scattered Revision Tool (`SHA256SUMS.txt.sig`).

Commands:
  1) Generate an offline Ed25519 signing keypair (private key saved with owner-only ACLs):
       python .github/scripts/release_signer.py keygen --out C:/Users/<you>/.scattered_revision_signing/release_signing_ed25519.key

  2) Sign a release's SHA256SUMS.txt (binding the exact release version to block downgrade/replay):
       python .github/scripts/release_signer.py sign --version v2.1.9 --sums SHA256SUMS.txt --key-file <private_key_path>
     (Or in CI via environment variable `RELEASE_SIGNING_PRIVATE_KEY` without `--key-file`.)

  3) Verify a `SHA256SUMS.txt.sig` offline against `updater.RELEASE_SIGNING_PUBLIC_KEY_HEX` (or `--pubkey`):
       python .github/scripts/release_signer.py verify --version v2.1.9 --sums SHA256SUMS.txt --sig SHA256SUMS.txt.sig
"""

from __future__ import annotations

import argparse
import os
from pathlib import Path
import subprocess
import sys

REPO_ROOT = Path(__file__).resolve().parents[2]
TOOL_DIR = REPO_ROOT / "\u96f6\u6563\u6539\u70b9\u5de5\u5177"  # 零散改点工具
if str(TOOL_DIR) not in sys.path:
    sys.path.insert(0, str(TOOL_DIR))

from security_utils import ed25519_public_key_from_seed, ed25519_sign, ed25519_verify  # noqa: E402
import updater  # noqa: E402

PRIV_PREFIX = "ed25519-priv:v1:"
SIG_PREFIX = "ed25519:v1:"


def _parse_private_seed(raw_secret: str) -> bytes:
    clean = ""
    for line in (raw_secret or "").splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        clean = s
        break
    if clean.startswith(PRIV_PREFIX):
        clean = clean[len(PRIV_PREFIX) :].strip()
    if len(clean) != 64:
        raise ValueError("Invalid Ed25519 private key format (expected 64 hex chars or 'ed25519-priv:v1:<64-hex>').")
    return bytes.fromhex(clean)


def _lock_down_file_permissions(target: Path) -> None:
    if sys.platform == "win32":
        username = os.environ.get("USERNAME", "").strip()
        userdomain = os.environ.get("USERDOMAIN", "").strip()
        principal = f"{userdomain}\\{username}" if (userdomain and username) else username
        if principal:
            subprocess.run(
                ["icacls", str(target), "/inheritance:r", "/grant:r", f"{principal}:F"],
                check=False,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
    else:
        os.chmod(target, 0o600)


def cmd_keygen(args: argparse.Namespace) -> int:
    out_path = Path(args.out).expanduser().resolve()
    if out_path.exists() and not args.force:
        raise FileExistsError(f"Private key file already exists (pass --force to overwrite): {out_path}")
    try:
        out_path.relative_to(REPO_ROOT)
        raise ValueError(
            f"Refusing to write private signing key inside Git repository ({REPO_ROOT}). "
            "Store it in an offline/home directory outside the repo!"
        )
    except ValueError as ve:
        if "Refusing to write" in str(ve):
            raise

    out_path.parent.mkdir(parents=True, exist_ok=True)
    if sys.platform != "win32":
        try:
            os.chmod(out_path.parent, 0o700)
        except OSError:
            pass

    seed = os.urandom(32)
    pub = ed25519_public_key_from_seed(seed)
    pub_hex = pub.hex()
    content = (
        "# Scattered Revision Tool - Offline Release Signing Private Key (Ed25519 / RFC 8032)\n"
        "# KEEP SECRET & OFFLINE! NEVER commit this file to Git.\n"
        f"# Corresponding Public Key (embed in updater.py): {pub_hex}\n"
        f"{PRIV_PREFIX}{seed.hex()}\n"
    )
    if sys.platform != "win32":
        fd = os.open(str(out_path), os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8") as fp:
            fp.write(content)
    else:
        out_path.write_text(content, encoding="utf-8")
    _lock_down_file_permissions(out_path)

    print(f"PRIVATE_KEY_SAVED={out_path}")
    print(f"PUBLIC_KEY_HEX={pub_hex}")
    return 0


def cmd_sign(args: argparse.Namespace) -> int:
    sums_path = Path(args.sums).resolve()
    if not sums_path.is_file():
        raise FileNotFoundError(f"SHA256SUMS.txt not found: {sums_path}")
    out_sig = Path(args.out).resolve() if args.out else sums_path.with_name(sums_path.name + ".sig")

    raw_priv = ""
    if args.key_file:
        kp = Path(args.key_file).expanduser().resolve()
        if not kp.is_file():
            raise FileNotFoundError(f"Private key file not found: {kp}")
        raw_priv = kp.read_text(encoding="utf-8")
    else:
        raw_priv = os.environ.get(args.env_var, "").strip()
    if not raw_priv:
        raise ValueError(f"No private key provided (use --key-file or set ${args.env_var}).")

    seed = _parse_private_seed(raw_priv)
    pub = ed25519_public_key_from_seed(seed)
    sums_text = sums_path.read_text(encoding="utf-8")
    payload = updater.build_release_signing_payload(args.version, sums_text)
    sig = ed25519_sign(seed, payload)
    if not ed25519_verify(pub, payload, sig):
        raise RuntimeError("Self-verification of generated Ed25519 signature failed!")

    configured_pub = (getattr(updater, "RELEASE_SIGNING_PUBLIC_KEY_HEX", "") or "").strip().lower()
    if configured_pub and configured_pub != pub.hex().lower():
        raise ValueError(
            f"Private key does not match updater.RELEASE_SIGNING_PUBLIC_KEY_HEX "
            f"(expected {configured_pub[:16]}..., got {pub.hex()[:16]}...)."
        )

    out_sig.write_text(f"{SIG_PREFIX}{sig.hex()}\n", encoding="utf-8")
    print(f"SIGNED_OK={out_sig} (version={updater.normalize_version_str(args.version)}, pub={pub.hex()[:16]}...)")
    return 0


def cmd_verify(args: argparse.Namespace) -> int:
    sums_text = Path(args.sums).resolve().read_text(encoding="utf-8")
    sig_text = Path(args.sig).resolve().read_text(encoding="utf-8")
    pub_hex = (args.pubkey or getattr(updater, "RELEASE_SIGNING_PUBLIC_KEY_HEX", "")).strip()
    updater.verify_release_sha256sums_signature(
        sums_text=sums_text,
        sig_text=sig_text,
        version_str=args.version,
        public_key_hex=pub_hex,
    )
    print(f"VERIFIED_OK (version={updater.normalize_version_str(args.version)}, pub={pub_hex[:16]}...)")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Ed25519 detached release signing tool for SHA256SUMS.txt")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_kg = sub.add_parser("keygen", help="Generate a new offline Ed25519 signing keypair outside the repo")
    p_kg.add_argument("--out", required=True, help="Output path for private key (must be outside Git repo)")
    p_kg.add_argument("--force", action="store_true", help="Overwrite existing private key file")

    p_sg = sub.add_parser("sign", help="Sign SHA256SUMS.txt for a specific release tag/version")
    p_sg.add_argument("--version", required=True, help="Release version or tag (e.g. v2.1.9)")
    p_sg.add_argument("--sums", required=True, help="Path to SHA256SUMS.txt")
    p_sg.add_argument("--out", default="", help="Output .sig path (defaults to <sums>.sig)")
    p_sg.add_argument("--key-file", default="", help="Path to offline Ed25519 private key file")
    p_sg.add_argument("--env-var", default="RELEASE_SIGNING_PRIVATE_KEY", help="Env var holding private key in CI")

    p_vf = sub.add_parser("verify", help="Verify SHA256SUMS.txt.sig against embedded or explicit public key")
    p_vf.add_argument("--version", required=True, help="Release version or tag (e.g. v2.1.9)")
    p_vf.add_argument("--sums", required=True, help="Path to SHA256SUMS.txt")
    p_vf.add_argument("--sig", required=True, help="Path to SHA256SUMS.txt.sig")
    p_vf.add_argument("--pubkey", default="", help="Optional 64-hex Ed25519 public key override")

    ns = parser.parse_args()
    if ns.cmd == "keygen":
        return cmd_keygen(ns)
    if ns.cmd == "sign":
        return cmd_sign(ns)
    return cmd_verify(ns)


if __name__ == "__main__":
    sys.exit(main())
