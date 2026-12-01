# -*- coding: utf-8 -*-
"""
İnternet bağlantısı yardımcısı.
Windows'ta Python'un sertifika doğrulaması bazen "CERTIFICATE_VERIFY_FAILED" hatası verir
(Windows kök sertifikayı henüz indirmemişse, antivirüs/güvenlik duvarı HTTPS taraması yapıyorsa).
Bu yüzden sırayla şunlar denenir:
  1) truststore : doğrulamayı Windows'un kendi sertifika sistemine yaptırır
  2) certifi    : programla birlikte gelen güncel sertifika listesi
  3) Python'un varsayılanı
  4) Windows'un kendi curl.exe aracı (tarayıcı ile aynı sertifika sistemi)
  5) PowerShell (Invoke-WebRequest)
"""
import io
import os
import re
import shutil
import ssl
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request

_contexts = None
USE_WINDOWS_TOOLS = sys.platform.startswith("win")
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _build_contexts():
    ctxs = []
    try:
        import truststore
        ctxs.append(("truststore", truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)))
    except Exception:
        pass
    try:
        import certifi
        ctxs.append(("certifi", ssl.create_default_context(cafile=certifi.where())))
    except Exception:
        pass
    ctxs.append(("python", ssl.create_default_context()))
    return ctxs


def _is_cert_error(e):
    if isinstance(e, ssl.SSLError):
        return True
    if isinstance(e, urllib.error.URLError) and isinstance(getattr(e, "reason", None), ssl.SSLError):
        return True
    s = str(e)
    return "CERTIFICATE_VERIFY_FAILED" in s or "SSL" in s


class _Response(io.BytesIO):
    """urlopen yanıtı gibi davranan bellek içi yanıt."""

    def __init__(self, data):
        super().__init__(data)
        self.headers = {"Content-Length": str(len(data))}
        self.status = 200


def _raise_http(url, text):
    m = re.search(r"error:? (\d{3})", text or "")
    if m:
        raise urllib.error.HTTPError(url, int(m.group(1)), text.strip(), None, None)
    raise urllib.error.URLError(text.strip() or "bilinmeyen hata")


def _curl(req, timeout):
    exe = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "curl.exe")
    if not os.path.exists(exe):
        exe = shutil.which("curl")
    if not exe:
        raise urllib.error.URLError("curl bulunamadı")
    base = [exe, "-sS", "-L", "--fail", "--connect-timeout", str(int(timeout)), "--max-time", "900"]
    for k, v in req.header_items():
        base += ["-H", "%s: %s" % (k, v)]
    last = ""
    # Windows curl'ünde iptal listesi denetimi kurumsal ağlarda takılabilir; önce 'best effort' dene
    for extra in (["--ssl-revoke-best-effort"], []):
        r = subprocess.run(base + extra + [req.full_url], capture_output=True, timeout=960,
                           creationflags=_NO_WINDOW)
        if r.returncode == 0:
            return _Response(r.stdout)
        last = r.stderr.decode("utf-8", "replace")
        if r.returncode == 22:                       # HTTP hatası (404 vb.)
            _raise_http(req.full_url, last)
        if r.returncode != 2 and "revoke" not in last.lower():
            break                                    # seçenek sorunu değil; tekrar denemeye gerek yok
    raise urllib.error.URLError("curl: " + last.strip()[:300])


_PS = r'''$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$h = @{}
foreach ($line in ($env:TH_HEADERS -split "`n")) { if ($line -match "^(.+?): (.*)$") { $h[$matches[1]] = $matches[2] } }
Invoke-WebRequest -UseBasicParsing -Uri $env:TH_URL -OutFile $env:TH_OUT -Headers $h -TimeoutSec 900
'''


def _powershell(req, timeout):
    fd, out = tempfile.mkstemp(suffix=".indir")
    os.close(fd)
    env = dict(os.environ)
    env["TH_URL"] = req.full_url
    env["TH_OUT"] = out
    env["TH_HEADERS"] = "\n".join("%s: %s" % (k, v) for k, v in req.header_items()
                                  if k.lower() != "user-agent")
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                            "-Command", _PS], capture_output=True, timeout=960, env=env,
                           creationflags=_NO_WINDOW)
        if r.returncode != 0:
            msg = r.stderr.decode("utf-8", "replace") or r.stdout.decode("utf-8", "replace")
            if re.search(r"\(404\)|404", msg):
                _raise_http(req.full_url, "error 404")
            raise urllib.error.URLError("PowerShell: " + msg.strip()[:300])
        with open(out, "rb") as f:
            return _Response(f.read())
    finally:
        try:
            os.remove(out)
        except OSError:
            pass


def urlopen(req, timeout=15):
    """urllib.request.urlopen gibi; sertifika hatasında diğer yöntemleri sırayla dener."""
    global _contexts
    if isinstance(req, str):
        req = urllib.request.Request(req)
    if not req.full_url.lower().startswith("https://"):
        return urllib.request.urlopen(req, timeout=timeout)
    if _contexts is None:
        _contexts = _build_contexts()
    tried = []
    for i, (name, ctx) in enumerate(list(_contexts)):
        try:
            resp = urllib.request.urlopen(req, timeout=timeout, context=ctx)
            if i:  # işe yarayanı öne al
                _contexts.insert(0, _contexts.pop(i))
            return resp
        except Exception as e:
            if not _is_cert_error(e):
                raise
            tried.append(name)
    if USE_WINDOWS_TOOLS:
        for name, fn in (("curl", _curl), ("powershell", _powershell)):
            try:
                return fn(req, timeout)
            except urllib.error.HTTPError:
                raise
            except Exception as e:
                tried.append("%s (%s)" % (name, str(e)[:120]))
    raise urllib.error.URLError(
        "Güvenli bağlantı kurulamadı (sertifika hatası). Denenen yöntemler: %s. "
        "Tarayıcıda github.com açılıyorsa lütfen bu mesajın ekran görüntüsünü gönderin."
        % ", ".join(tried))


def error_text(e):
    """Kullanıcıya gösterilecek kısa hata açıklaması."""
    if isinstance(e, urllib.error.HTTPError):
        return "Sunucu hatası (%s)." % e.code
    if isinstance(e, urllib.error.URLError):
        reason = getattr(e, "reason", e)
        s = str(reason)
        if "Güvenli bağlantı" in s or "curl" in s or "PowerShell" in s:
            return s
        return "İnternet bağlantısı kurulamadı (%s)." % s
    return str(e)
