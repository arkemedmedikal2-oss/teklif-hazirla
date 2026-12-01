# -*- coding: utf-8 -*-
"""
İnternet bağlantısı yardımcısı.
Windows'ta Python'un sertifika doğrulaması bazen "CERTIFICATE_VERIFY_FAILED" hatası verir
(Windows kök sertifikayı henüz indirmemişse veya antivirüs HTTPS taraması yapıyorsa).
Bu yüzden sırayla şunlar denenir:
  1) truststore : doğrulamayı Windows'un kendi sertifika sistemine yaptırır (tarayıcı gibi)
  2) certifi    : programla birlikte gelen güncel sertifika listesi
  3) Python'un varsayılanı
"""
import ssl
import urllib.error
import urllib.request

_contexts = None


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
    ctxs.append(("varsayilan", ssl.create_default_context()))
    return ctxs


def _is_cert_error(e):
    if isinstance(e, ssl.SSLCertVerificationError):
        return True
    if isinstance(e, urllib.error.URLError) and isinstance(getattr(e, "reason", None), ssl.SSLError):
        return True
    return "CERTIFICATE_VERIFY_FAILED" in str(e)


def urlopen(req, timeout=15):
    """urllib.request.urlopen gibi; sertifika hatasında diğer doğrulama yöntemlerini dener."""
    global _contexts
    if isinstance(req, str):
        req = urllib.request.Request(req)
    if not req.full_url.lower().startswith("https://"):
        return urllib.request.urlopen(req, timeout=timeout)
    if _contexts is None:
        _contexts = _build_contexts()
    last = None
    for i, (_name, ctx) in enumerate(list(_contexts)):
        try:
            resp = urllib.request.urlopen(req, timeout=timeout, context=ctx)
            if i:  # işe yarayanı öne al
                _contexts.insert(0, _contexts.pop(i))
            return resp
        except Exception as e:
            if not _is_cert_error(e):
                raise
            last = e
    raise urllib.error.URLError(
        "Güvenli bağlantı doğrulanamadı (sertifika hatası). Windows Update'i çalıştırmak veya "
        "antivirüsün HTTPS taramasını kapatmak sorunu çözebilir. Ayrıntı: %s" % last)


def error_text(e):
    """Kullanıcıya gösterilecek kısa hata açıklaması."""
    s = str(e)
    if "CERTIFICATE_VERIFY_FAILED" in s or "sertifika" in s:
        return s
    if isinstance(e, urllib.error.HTTPError):
        return "Sunucu hatası (%s)." % e.code
    if isinstance(e, urllib.error.URLError):
        return "İnternet bağlantısı kurulamadı (%s)." % getattr(e, "reason", e)
    return s
