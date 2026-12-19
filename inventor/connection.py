"""Autodesk Inventor.Application baglanti yonetimi.

NEDEN IKI INVENTOR ACILIYORDU
-----------------------------
* Inventor COM sunucusu "single-use"dir: ProgID uzerinden yapilan HER
  CoCreateInstance (Dispatch / EnsureDispatch / CreateObject) calisan bir
  Inventor olsa bile YENI bir Inventor.exe (/Automation -Embedding) baslatir.
* Otomasyonla baslatilan Inventor kendini Running Object Table'a (ROT)
  kaydetmez, yani GetActiveObject onu bulamaz.
* Eski kod modul import edilirken get_app() -> EnsureDispatch yapiyordu.
  Claude Desktop MCP sunucusunu iki surec olarak baslattiginda her biri
  acilista kendi Inventor'unu aciyordu.

YENI DAVRANIS
-------------
1. Import sirasinda Inventor BASLATILMAZ; sadece tip kutuphanesi (gen_py)
   yuklenir ki win32com.client.constants dolsun.
2. Ilk tool cagrisinda once ROT'taki calisan Inventor'a baglanilir
   (kullanicinin kendi actigi Inventor dahil).
3. Hic yoksa ve baslatmaya izin veriliyorsa, oturum mutex'i altinda Inventor baslatilir
   ve ROT'a biz kaydederiz. Boylece ayni surecin diger thread'leri ve diger
   MCP surecleri ayni Inventor'a baglanir.
"""

import os
import threading
import winreg

import pythoncom
import pywintypes
import winerror
import win32api
import win32com.client
import win32com.client.gencache
import win32event

PROG_ID = "Inventor.Application"
# Inventor Object Library tip kutuphanesi (gen_py: D98A091D-...x0x1x0)
TYPELIB_GUID = "{D98A091D-3A0F-4C3E-B36E-61F62068D488}"
TYPELIB_LCID, TYPELIB_MAJOR, TYPELIB_MINOR = 0, 1, 0

MUTEX_NAME = "Local\\inventor_mcp_launch"
MUTEX_TIMEOUT_MS = 180_000  # baska surec Inventor'u acarken en fazla bu kadar bekle

_thread_lock = threading.Lock()
_thread_state = threading.local()
_rot_cookie = None  # biz kaydettiysek ROT kaydinin cookie'si
_launched_app = None  # baslattigimiz instance (ROT kaydini canli tutmak icin)


class _Apartment:
    """Keep COM initialized for the lifetime of this thread's proxies."""

    def __init__(self):
        self.owned = False
        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        except pythoncom.com_error as exc:
            if exc.hresult != winerror.RPC_E_CHANGED_MODE:
                raise
        else:
            self.owned = True

    def __del__(self):
        if self.owned:
            pythoncom.CoUninitialize()


def _connection_error(stage, exc):
    code = f" 0x{exc.hresult & 0xFFFFFFFF:08X}" if isinstance(exc, pywintypes.com_error) else ""
    return RuntimeError(f"Inventor {stage} failed ({type(exc).__name__}{code}): {exc}")


def _wrap_dispatch(disp):
    try:
        return win32com.client.gencache.EnsureDispatch(disp)
    except KeyError as exc:
        if exc.args != ("_dispobj_",):
            raise
        return win32com.client.dynamic.Dispatch(disp)


def _typelib_version() -> tuple[int, int]:
    """Kayitli en yuksek tip kutuphanesi surumunu HKCR\\TypeLib\\{GUID} altindan okur.

    (Andrzej Kalinowski'nin PR #2'deki yaklasimi.) Okunamazsa varsayilan 1.0 kullanilir.
    """
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "TypeLib\\" + TYPELIB_GUID) as key:
            versions = [winreg.EnumKey(key, i) for i in range(winreg.QueryInfoKey(key)[0])]
        return max(tuple(int(p, 16) for p in v.split(".")) for v in versions)
    except (OSError, ValueError):
        return TYPELIB_MAJOR, TYPELIB_MINOR


def _ensure_typelib() -> None:
    """Inventor'u BASLATMADAN gen_py modulunu yukler -> constants dolar."""
    major, minor = _typelib_version()
    try:
        win32com.client.gencache.EnsureModule(TYPELIB_GUID, TYPELIB_LCID, major, minor)
    except Exception:
        # Tip kutuphanesi bulunamazsa constants ilk baglantida (EnsureDispatch) dolar.
        pass


def _get_running(*, attach_only=False):
    try:
        obj = pythoncom.GetActiveObject(PROG_ID)
    except pywintypes.com_error as exc:
        if exc.hresult != winerror.MK_E_UNAVAILABLE:
            raise _connection_error("ROT lookup", exc) from exc
        if not attach_only:
            return None
        raise RuntimeError(
            "Inventor ROT lookup failed (0x800401E3). INVENTOR_MCP_ATTACH_ONLY "
            "prevents startup. Open Inventor in the same user session and integrity level."
        ) from exc
    try:
        disp = obj.QueryInterface(pythoncom.IID_IDispatch)
        app = _wrap_dispatch(disp)
        _ = app.SoftwareVersion  # olu (kapatilmis) kayitlari ele
        return app
    except (pywintypes.com_error, KeyError, TypeError, AttributeError) as exc:
        raise _connection_error("attachment", exc) from exc


def _launch_and_register():
    """Yeni bir Inventor baslatir, gorunur yapar ve ROT'a kaydeder."""
    global _rot_cookie, _launched_app

    # DispatchEx her zaman yeni surec acar - burada istenen tam olarak bu.
    raw = win32com.client.DispatchEx(PROG_ID)
    app = _wrap_dispatch(raw._oleobj_)
    app.Visible = True

    _launched_app = app

    # Inventor genelde acilisi bitince kendini ROT'a kaydeder. Kaydetmediyse
    # (otomasyon modu) biz kaydederiz; basarisiz olursa da baglanti calisir,
    # sadece diger sureclerin ayni instance'i bulmasi o kayda baglidir.
    try:
        pythoncom.GetActiveObject(PROG_ID)
    except pywintypes.com_error as exc:
        if exc.hresult != winerror.MK_E_UNAVAILABLE:
            return app
        if _rot_cookie is not None:
            try:
                pythoncom.RevokeActiveObject(_rot_cookie)
            except pywintypes.com_error:
                pass
            _rot_cookie = None
        try:
            unk = app._oleobj_.QueryInterface(pythoncom.IID_IUnknown)
            _rot_cookie = pythoncom.RegisterActiveObject(
                unk, pywintypes.IID(PROG_ID), pythoncom.ACTIVEOBJECT_WEAK
            )
        except pywintypes.com_error:
            pass
    return app


def get_app():
    """Calisan Inventor.Application nesnesini dondurur; hic yoksa BIR KEZ baslatir.

    FastMCP her tool cagrisini farkli bir thread'de calistirabilir. COM
    pointer'larini thread'ler arasi paylasmiyoruz: her cagrida bu thread icin
    ROT'tan taze bir proxy aliyoruz.
    """
    if not hasattr(_thread_state, "apartment"):
        _thread_state.apartment = _Apartment()

    mode = os.environ.get("INVENTOR_MCP_ATTACH_ONLY", "").strip().lower()
    attach_only = mode in ("1", "true", "yes")
    app = _get_running(attach_only=attach_only)
    if app is not None:
        return app

    with _thread_lock:
        mutex = win32event.CreateMutex(None, False, MUTEX_NAME)
        try:
            result = win32event.WaitForSingleObject(mutex, MUTEX_TIMEOUT_MS)
            if result not in (win32event.WAIT_OBJECT_0, win32event.WAIT_ABANDONED):
                raise RuntimeError(f"Inventor launch mutex wait failed ({result}). Startup skipped.")
            try:
                # Beklerken baska thread/surec baslatip kaydetmis olabilir.
                app = _get_running()
                if app is None:
                    try:
                        app = _launch_and_register()
                    except (pywintypes.com_error, KeyError, TypeError, AttributeError) as exc:
                        raise _connection_error("automatic startup", exc) from exc
                return app
            finally:
                win32event.ReleaseMutex(mutex)
        finally:
            win32api.CloseHandle(mutex)


# Import'ta Inventor BASLATILMAZ. Sadece tip kutuphanesi yuklenir ki diger
# modullerdeki ust-seviye 'from win32com.client import constants' kullanimlari
# (OPERATION_MAP vb.) calissin.
_ensure_typelib()
