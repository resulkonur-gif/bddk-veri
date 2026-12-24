"""
www.bddk.org.tr sertifika zinciri tamamlayıcı.

Aralık 2026'dan beri BDDK sunucusu yalnız kendi sertifikasını gönderiyor, ara sertifikayı göndermiyor. Tarayıcılar
eksik ara sertifikayı kendileri indirdiği için site açılıyor; Python (requests) ise bağlantıyı
"CERTIFICATE_VERIFY_FAILED: unable to get local issuer certificate" hatasıyla reddediyor.

Bu modül tarayıcının yaptığını yapar: sunucu sertifikasındaki "CA Issuers" (AIA) adresinden ara sertifikayı indirir,
certifi'nin kök sertifika paketine ekler ve requests'e bu paketi verir. Doğrulama KAPATILMAZ: indirilen ara
sertifika ancak certifi'deki bir köke zincirleniyorsa bağlantı kurulur. Sunucu zinciri düzeltince düz certifi
yeniden kullanılır (önce o denenir).

    import sertifika
    oturum.verify = sertifika.paket()          # requests.Session
"""
from __future__ import annotations

import os
import socket
import ssl
import tempfile
import urllib.request

import certifi
from cryptography import x509
from cryptography.hazmat.primitives.serialization import Encoding, pkcs7
from cryptography.x509.oid import AuthorityInformationAccessOID, ExtensionOID

HOST = "www.bddk.org.tr"
_ONBELLEK: dict = {}


def _baglan(host: str, port: int, cafile: str) -> None:
    """cafile ile doğrulamalı TLS el sıkışması; olmazsa ssl.SSLCertVerificationError fırlatır."""
    ctx = ssl.create_default_context(cafile=cafile)
    # Python 3.13+ paketteki ara sertifikayı tek başına güvenilir sayabiliyor (PARTIAL_CHAIN): kapatılır, zincir köke varmalı
    ctx.verify_flags &= ~getattr(ssl, "VERIFY_X509_PARTIAL_CHAIN", 0)
    with socket.create_connection((host, port), timeout=60) as s:
        with ctx.wrap_socket(s, server_hostname=host):
            pass


def _sertifikalar(veri: bytes) -> list:
    """AIA'dan inen dosya DER, PEM ya da PKCS#7 (.p7c) olabilir."""
    for yukle in (lambda b: [x509.load_der_x509_certificate(b)],
                  lambda b: x509.load_pem_x509_certificates(b),
                  pkcs7.load_der_pkcs7_certificates,
                  pkcs7.load_pem_pkcs7_certificates):
        try:
            c = yukle(veri)
            if c:
                return list(c)
        except Exception:                                   # noqa: BLE001
            continue
    raise ValueError("AIA'dan inen dosya sertifika olarak okunamadı")


def _kok_listesi(taban: str) -> list:
    """Paketteki sertifikalar tek tek okunur: kurala uymayan eski bir kök (ör. negatif seri no) bütün paketi düşürmesin."""
    import re
    import warnings
    out = []
    for blok in re.findall(rb"-----BEGIN CERTIFICATE-----.+?-----END CERTIFICATE-----", open(taban, "rb").read(), re.S):
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                out.append(x509.load_pem_x509_certificate(blok))
        except Exception:                                   # noqa: BLE001
            continue
    return out


def _ara_sertifikalar(host: str, port: int, taban: str, derinlik: int = 3) -> list:
    """Sunucu sertifikasından başlayarak AIA adreslerini izler; ara sertifikaları döner (kök hariç).
    AIA adresi çoğu zaman düz http'dir: indirilen her sertifikanın imzası bir üsttekiyle, en üstteki de taban
    paketteki (certifi) bir kökle doğrulanır. Doğrulanamayan zincir kullanılmaz."""
    pem = ssl.get_server_certificate((host, port), timeout=60)   # doğrulamasız: yalnız AIA adresini okumak için
    sert = x509.load_pem_x509_certificate(pem.encode())
    out = []
    for _ in range(derinlik):
        try:
            aia = sert.extensions.get_extension_for_oid(ExtensionOID.AUTHORITY_INFORMATION_ACCESS).value
        except x509.ExtensionNotFound:
            break
        adresler = [d.access_location.value for d in aia if d.access_method == AuthorityInformationAccessOID.CA_ISSUERS]
        if not adresler:
            break
        req = urllib.request.Request(adresler[0], headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=60) as r:
            ust = _sertifikalar(r.read())[0]
        if ust.subject == ust.issuer:                       # kök: certifi'de olmalı, eklenmez
            break
        out.append(ust)
        sert = ust
    if not out:
        return out
    alt = x509.load_pem_x509_certificate(pem.encode())
    for c in out:                                           # sunucu → ara → … : her biri bir üsttekince imzalanmış
        alt.verify_directly_issued_by(c)
        alt = c
    kokler = [r for r in _kok_listesi(taban) if r.subject == alt.issuer]
    for kok in kokler:
        try:
            alt.verify_directly_issued_by(kok)
            return out
        except Exception:                                   # noqa: BLE001
            continue
    raise ssl.SSLError(f"{host}: AIA'dan inen ara sertifika güvenilir bir köke bağlanmıyor ({alt.issuer.rfc4514_string()})")


def paket(host: str = HOST, port: int = 443, taban: str | None = None) -> str:
    """requests'in verify= değeri: zincir tamsa certifi yolu, eksikse ara sertifikalarla tamamlanmış paket yolu."""
    taban = taban or certifi.where()
    anahtar = (host, port, taban)
    if anahtar in _ONBELLEK:
        return _ONBELLEK[anahtar]
    try:
        _baglan(host, port, taban)
        _ONBELLEK[anahtar] = taban
        return taban
    except ssl.SSLCertVerificationError:
        pass
    except OSError as e:                                    # bağlantı yoksa düz certifi; asıl hata isteği yapanda görünür
        print(f"  ! {host} sertifika denetimi yapılamadı ({e})", flush=True)
        return taban
    aralar = _ara_sertifikalar(host, port, taban)
    if not aralar:
        raise ssl.SSLError(f"{host}: sertifika zinciri eksik ve AIA'dan ara sertifika bulunamadı")
    fd, yol = tempfile.mkstemp(prefix="ca_bddk_", suffix=".pem")
    with os.fdopen(fd, "wb") as f:
        f.write(open(taban, "rb").read().rstrip() + b"\n")
        for c in aralar:
            f.write(c.public_bytes(Encoding.PEM))
    _baglan(host, port, yol)                                 # tamamlanmış zincir certifi köküne bağlanmıyorsa burada hata
    ad = ", ".join(c.subject.rfc4514_string() for c in aralar)
    print(f"  {host}: sunucu ara sertifikayı göndermiyor; AIA'dan tamamlandı ({ad})", flush=True)
    _ONBELLEK[anahtar] = yol
    return yol
