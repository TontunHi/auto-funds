"""Minimal KTB Health Platform session manager and encrypted API client."""

import base64
import json
import secrets
import string
import time
import uuid
from pathlib import Path

from app_paths import DATA_DIR

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from playwright.sync_api import BrowserContext, Page, sync_playwright

BASE_URL = "https://www.healthplatform.krungthai.com"
APP_URL = f"{BASE_URL}/healthPlatform"
API_BASE = f"{BASE_URL}/api/v1"
DEFAULT_STATE_PATH = DATA_DIR.joinpath("session_state.json")

# Extracted from KTB Health Platform main bundle (v2.4.49)
KTB_RSA_PUBLIC_KEY_PEM = (
    "-----BEGIN PUBLIC KEY-----\n"
    "MIIBIjANBgkqhkiG9w0BAQEFAAOCAQ8AMIIBCgKCAQEApVCipsm+jmozjUKCh9KD\n"
    "5EDxooh0cl5Vlc35NEOILhshBvJKbzmMbR1iJboLQhCv+6M7Qku9XrE/K9fpyV/\n"
    "0GV4fcnWMg91IIqS1E2RuP+C0C+Fc6D4ub67/FRO6uIwWy0fQFfC1fecxSuCj4ql\n"
    "lbEbMhZS0qrFE8hsxt49irouN0iJIC15pJgQqd4Oisi+6ewq6NdSWAInyFJtodA\n"
    "T+hPg81bYU/53Yjw/VhpPgcNrAuKaqJyXowga6YPMxhMcnPH1mjQeSZ/cuUKsvoc\n"
    "HyKvdwQdHI3vR0jC2oJUFRe0QhSU1JE7rFmjvq+Hk96h4m3UeR7qyaZI7cqp9mEr\n"
    "85PwIDAQAB\n"
    "-----END PUBLIC KEY-----"
)
_RSA_PUB = serialization.load_pem_public_key(KTB_RSA_PUBLIC_KEY_PEM.encode("ascii"))
_ALNUM = string.ascii_letters + string.digits


def random_aes_key(length: int = 32) -> str:
    return "".join(secrets.choice(_ALNUM) for _ in range(length))


def encrypt_gcm(plaintext: str, key_str: str) -> str:
    iv = secrets.token_bytes(12)
    ct = AESGCM(key_str.encode("utf-8")).encrypt(iv, plaintext.encode("utf-8"), None)
    return base64.b64encode(iv + ct).decode("ascii")


def decrypt_gcm(b64_payload: str, key_str: str) -> str:
    raw = base64.b64decode(b64_payload)
    return AESGCM(key_str.encode("utf-8")).decrypt(raw[:12], raw[12:], None).decode("utf-8")


def encrypt_body(payload: object, key_str: str) -> dict[str, str]:
    raw_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    rsa_key = base64.b64encode(_RSA_PUB.encrypt(key_str.encode("utf-8"), padding.PKCS1v15())).decode("ascii")
    return {"param1": encrypt_gcm(raw_json, key_str), "param2": rsa_key}


def decode_response(raw_text: str, key_str: str) -> object:
    text = raw_text.strip()
    if not text:
        return None
    if text.startswith("{") or text.startswith("["):
        return json.loads(text)
    if text.startswith('"') and text.endswith('"'):
        text = json.loads(text)
    return json.loads(decrypt_gcm(text, key_str))


class KtbSession:
    """Keeps a reusable Playwright session with ThaiD QR login and encrypted API calls."""

    def __init__(self, state_path: Path = DEFAULT_STATE_PATH, headless: bool = False):
        self.state_path = Path(state_path)
        self.headless = headless
        self._pw = None
        self._browser = None
        self.context: BrowserContext | None = None
        self.page: Page | None = None
        self._last_heartbeat = 0.0

    def __enter__(self) -> "KtbSession":
        self._pw = sync_playwright().start()
        self._launch(headless=self.headless)
        return self

    def __exit__(self, *_exc) -> None:
        self._close_browser()
        if self._pw:
            self._pw.stop()

    def _launch(self, headless: bool) -> None:
        self._close_browser()
        self._browser = self._pw.chromium.launch(channel="chrome", headless=headless)
        kwargs = {"storage_state": str(self.state_path)} if self.state_path.exists() else {}
        self.context = self._browser.new_context(**kwargs)
        self.page = self.context.new_page()

    def _close_browser(self) -> None:
        if self.context:
            self.context.close()
            self.context = None
        if self._browser:
            self._browser.close()
            self._browser = None
        self.page = None

    def save_state(self) -> None:
        self.context.storage_state(path=str(self.state_path))

    def _raw_post(self, api_path: str, payload: object) -> tuple[int, object]:
        url = api_path if api_path.startswith("http") else f"{API_BASE}/{api_path.lstrip('/')}"
        aes_key = random_aes_key(32)
        body = encrypt_body(payload, aes_key)
        resp = self.context.request.post(
            url,
            data=json.dumps(body),
            headers={"Content-Type": "application/json; charset=UTF-8", "requestId": str(uuid.uuid4())},
            timeout=30_000,
        )
        text = resp.text()
        try:
            data = decode_response(text, aes_key)
        except Exception:
            data = text
        return resp.status, data

    def get_profile(self) -> dict | None:
        status, data = self._raw_post("nhso-auth/userprofile", {})
        if status == 200 and isinstance(data, dict) and str(data.get("code")) == "200":
            self._last_heartbeat = time.monotonic()
            return data.get("data")
        return None

    def heartbeat(self, interval_sec: float = 120.0) -> None:
        if time.monotonic() - self._last_heartbeat >= interval_sec:
            if not self.get_profile():
                self.ensure_login(force=True)

    def ensure_login(self, force: bool = False, timeout_sec: int = 180) -> dict:
        if not force and self.state_path.exists():
            # Visit app root once so Imperva cookies stay fresh in context
            self.page.goto(f"{APP_URL}/", wait_until="domcontentloaded")
            self.page.wait_for_timeout(1500)
            profile = self.get_profile()
            if profile:
                self.save_state()
                return profile

        # ThaiD QR requires visible UI even if caller started headless
        if self.headless:
            self._launch(headless=False)

        print("\n[LOGIN] เปิดหน้าล็อกอิน KTB -> One Stop Service -> ThaiD ...")
        self.page.goto(f"{APP_URL}/login", wait_until="domcontentloaded")
        self.page.locator("#loginSsoButton").click(timeout=15_000)

        # Wait for NHSO IAM Keycloak page and click ThaiD provider link
        thaid_link = self.page.locator("a[href*='/broker/thaid/login']")
        thaid_link.wait_for(state="visible", timeout=20_000)
        thaid_link.click()

        print("[LOGIN] กรุณาสแกน QR Code ด้วยแอป ThaiD บนหน้าต่าง Chrome (มีเวลาสแกนรอบละ 1 นาที)...")
        deadline = time.monotonic() + timeout_sec
        while time.monotonic() < deadline:
            if self.page.url.startswith(APP_URL) and "/login" not in self.page.url:
                break
            profile = self.get_profile() if self.page.url.startswith(BASE_URL) else None
            if profile:
                break
            self.page.wait_for_timeout(1000)
        else:
            raise TimeoutError("หมดเวลารอสแกน ThaiD QR Code")

        # Give SPA a moment to persist userProfile in localStorage
        self.page.wait_for_timeout(1500)
        profile = self.get_profile()
        if not profile:
            raise RuntimeError("ล็อกอิน redirect กลับมาแล้ว แต่ดึง userprofile ไม่สำเร็จ")

        self.save_state()
        print(f"[LOGIN] สำเร็จ! บันทึก session ลง {self.state_path.name} แล้ว")
        if self.headless:
            self._launch(headless=True)
        return profile

    def api_post(self, api_path: str, payload: object, retry_on_401: bool = True) -> dict:
        status, data = self._raw_post(api_path, payload)
        if status == 401 and retry_on_401:
            print("[SESSION] ได้รับ 401 — เปิดหน้า ThaiD เพื่อต่ออายุ session ใหม่...")
            self.ensure_login(force=True)
            status, data = self._raw_post(api_path, payload)
        if status != 200:
            raise RuntimeError(f"API {api_path} failed ({status}): {data}")
        return data
