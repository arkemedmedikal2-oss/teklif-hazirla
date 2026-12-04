# -*- coding: utf-8 -*-
"""
Otomatik güncelleme
-------------------
Program açılırken (veya 'Güncellemeleri denetle' ile) yeni sürüm var mı diye bakar.
Kaynak:
  "github:kullanici/depo"            -> GitHub'daki son yayın (Release) ve içindeki .exe
  "https://.../surum.json"           -> {"version": "1.2.0", "url": "TeklifHazirla.exe", "notes": "..."}
Sadece EXE olarak çalışırken kendini değiştirir; .pyw ile çalışırken sadece haber verir.
"""
import json
import os
import re
import subprocess
import sys
import tempfile
import urllib.error
import urllib.parse
import urllib.request

import ag

USER_AGENT = "TeklifHazirla-Guncelleme"


def vtuple(v):
    nums = re.findall(r"\d+", str(v or ""))
    return tuple(int(x) for x in nums[:4]) or (0,)


def is_newer(remote, local):
    return vtuple(remote) > vtuple(local)


def is_frozen():
    return bool(getattr(sys, "frozen", False))


def _get(url, timeout):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT,
                                               "Accept": "application/vnd.github+json"})
    with ag.urlopen(req, timeout=timeout) as r:
        return r.read()


def latest(source, timeout=10):
    """Son sürüm bilgisi: {'version', 'url', 'notes', 'page'} ya da kaynak yoksa None."""
    source = (source or "").strip()
    if not source:
        return None
    if source.startswith("github:"):
        repo = source[len("github:"):].strip().strip("/")
        data = json.loads(_get("https://api.github.com/repos/%s/releases/latest" % repo, timeout))
        assets = data.get("assets") or []
        exe = next((a for a in assets if str(a.get("name", "")).lower().endswith(".exe")), None)
        return {
            "version": str(data.get("tag_name", "")).lstrip("vV"),
            "url": exe.get("browser_download_url") if exe else None,
            "notes": (data.get("body") or "").strip(),
            "page": data.get("html_url") or "https://github.com/%s/releases/latest" % repo,
        }
    data = json.loads(_get(source, timeout))
    url = data.get("url")
    return {
        "version": str(data.get("version", "")),
        "url": urllib.parse.urljoin(source, url) if url else None,
        "notes": str(data.get("notes", "")).strip(),
        "page": data.get("page") or (urllib.parse.urljoin(source, url) if url else source),
    }


def download(url, dest, progress=None, timeout=60):
    """Dosyayı indirir; geçerli bir Windows programı (MZ) değilse hata verir."""
    part = dest + ".part"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with ag.urlopen(req, timeout=timeout) as r, open(part, "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        done = 0
        while True:
            chunk = r.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
            done += len(chunk)
            if progress:
                progress(done, total)
    with open(part, "rb") as f:
        head = f.read(2)
    if head != b"MZ" or os.path.getsize(part) < 100 * 1024:
        os.remove(part)
        raise ValueError("İndirilen dosya geçerli bir program değil.")
    if total and os.path.getsize(part) != total:
        os.remove(part)
        raise ValueError("İndirme yarım kaldı.")
    os.replace(part, dest)
    return dest


def template_info(source, name="sablon_teklif.docx", timeout=10):
    """GitHub deposundaki antetli şablonun kimliği (sha) ve indirme adresi; yoksa None."""
    source = (source or "").strip()
    if source.startswith("github:"):
        repo = source[len("github:"):].strip().strip("/")
        url = "https://api.github.com/repos/%s/contents/%s" % (repo, urllib.parse.quote(name))
        try:
            data = json.loads(_get(url, timeout))
        except urllib.error.HTTPError as e:
            if e.code == 404:          # depoda şablon yok
                return None
            raise
        if not isinstance(data, dict) or not data.get("download_url"):
            return None
        return {"id": data.get("sha"), "url": data["download_url"]}
    if source:
        data = json.loads(_get(source, timeout))
        u = data.get("sablon_url")
        if not u:
            return None
        u = urllib.parse.urljoin(source, u)
        return {"id": str(data.get("sablon_surum") or u), "url": u}
    return None


def download_file(url, dest, magic=None, timeout=60):
    """Dosyayı indirip dest'e koyar. magic verilirse dosyanın başı onunla başlamalı (docx: b'PK')."""
    os.makedirs(os.path.dirname(os.path.abspath(dest)), exist_ok=True)
    part = dest + ".part"
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with ag.urlopen(req, timeout=timeout) as r, open(part, "wb") as f:
        while True:
            chunk = r.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
    with open(part, "rb") as f:
        head = f.read(len(magic) if magic else 0)
    if magic and head != magic:
        os.remove(part)
        raise ValueError("İndirilen dosya bozuk.")
    os.replace(part, dest)
    return dest


# Program kapandıktan sonra eski EXE'nin yerine yenisini koyan küçük betik.
# Yollar ortam değişkenleriyle verilir (Türkçe karakterli klasörlerde sorun çıkmasın).
_SWAP_BAT = r"""@echo off
set n=0
:tekrar
move /y "%FL_NEW%" "%FL_CUR%" >nul 2>nul
if not errorlevel 1 goto tamam
set /a n+=1
if %n% geq 90 goto bitir
ping -n 2 127.0.0.1 >nul
goto tekrar
:tamam
start "" "%FL_CUR%"
:bitir
del "%~f0"
"""


def clean_env():
    """Yeni açılacak EXE için ortam değişkenleri.
    Tek dosyalık (PyInstaller) EXE çalışırken _MEIPASS2 / _PYI_* gibi değişkenler tanımlar; bunlar yeni
    EXE'ye geçerse o EXE eski sürümün silinmiş geçici klasörünü arar ve 'Python DLL' hatası verir."""
    env = {k: v for k, v in os.environ.items()
           if not (k.upper().startswith("_MEI") or k.upper().startswith("_PYI"))}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    for k in ("TCL_LIBRARY", "TK_LIBRARY"):      # eski sürümün geçici klasörünü gösterebilir
        v = env.get(k, "")
        if "_MEI" in v.upper():
            env.pop(k, None)
    return env


def install_and_restart(new_exe, current_exe=None):
    """Yeni EXE'yi, bu program kapandıktan sonra mevcut EXE'nin yerine koyar ve yeniden açar.
    Çağıran taraf hemen ardından programı kapatmalıdır."""
    current = os.path.abspath(current_exe or sys.executable)
    fd, bat = tempfile.mkstemp(suffix=".bat", prefix="fiyat_guncelle_")
    with os.fdopen(fd, "w", encoding="ascii", newline="\r\n") as f:
        f.write(_SWAP_BAT)
    env = clean_env()
    env["FL_NEW"] = os.path.abspath(new_exe)
    env["FL_CUR"] = current
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    try:
        subprocess.Popen(["cmd", "/c", bat], env=env, close_fds=True,
                         creationflags=flags | getattr(subprocess, "CREATE_BREAKAWAY_FROM_JOB", 0))
    except OSError:
        subprocess.Popen(["cmd", "/c", bat], env=env, close_fds=True, creationflags=flags)
    return bat


def new_exe_path(current_exe=None):
    current = os.path.abspath(current_exe or sys.executable)
    return current + ".yeni"


def cleanup(current_exe=None):
    """Yarım kalmış indirmeleri temizler."""
    base = os.path.abspath(current_exe or sys.executable)
    for p in (base + ".yeni.part", base + ".yeni"):
        try:
            if os.path.exists(p):
                os.remove(p)
        except OSError:
            pass
