"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import json
import ctypes
import typing
import hashlib
import subprocess

# Variables
SYSTEM_BINARIES = {"netsh", "sc", "ipconfig", "reg", "taskkill", "ping", "shutdown", "cmd"}
ALLOWED_ELEVATED_FLAGS = {"-uninstall-nord-wire-connect", "-start-nord-wire-connect-service", "-reset-nord-wire-connect-networking"}
OPENVPN_DOWNLOADS_URL = "https://openvpn.net/community-downloads/"

class _CRYPTOAPI_BLOB(ctypes.Structure):
    _fields_ = [("cbData", ctypes.c_uint32), ("pbData", ctypes.c_void_p)]
class _CRYPT_ALGORITHM_IDENTIFIER(ctypes.Structure):
    _fields_ = [("pszObjId", ctypes.c_void_p), ("Parameters", _CRYPTOAPI_BLOB)]
class _CMSG_SIGNER_INFO(ctypes.Structure):
    _fields_ = [
        ("dwVersion", ctypes.c_uint32), ("Issuer", _CRYPTOAPI_BLOB), ("SerialNumber", _CRYPTOAPI_BLOB),
        ("HashAlgorithm", _CRYPT_ALGORITHM_IDENTIFIER), ("HashEncryptionAlgorithm", _CRYPT_ALGORITHM_IDENTIFIER),
        ("EncryptedHash", _CRYPTOAPI_BLOB), ("cAuthAttrs", ctypes.c_uint32), ("rgAuthAttrs", ctypes.c_void_p),
        ("cUnauthAttrs", ctypes.c_uint32), ("rgUnauthAttrs", ctypes.c_void_p),
    ]
class _FILETIME(ctypes.Structure):
    _fields_ = [("dwLowDateTime", ctypes.c_uint32), ("dwHighDateTime", ctypes.c_uint32)]
class _CRYPT_BIT_BLOB(ctypes.Structure):
    _fields_ = [("cbData", ctypes.c_uint32), ("pbData", ctypes.c_void_p), ("cUnusedBits", ctypes.c_uint32)]
class _CERT_PUBLIC_KEY_INFO(ctypes.Structure):
    _fields_ = [("Algorithm", _CRYPT_ALGORITHM_IDENTIFIER), ("PublicKey", _CRYPT_BIT_BLOB)]
class _CERT_INFO(ctypes.Structure):
    _fields_ = [
        ("dwVersion", ctypes.c_uint32), ("SerialNumber", _CRYPTOAPI_BLOB), ("SignatureAlgorithm", _CRYPT_ALGORITHM_IDENTIFIER),
        ("Issuer", _CRYPTOAPI_BLOB), ("NotBefore", _FILETIME), ("NotAfter", _FILETIME), ("Subject", _CRYPTOAPI_BLOB),
        ("SubjectPublicKeyInfo", _CERT_PUBLIC_KEY_INFO), ("IssuerUniqueId", _CRYPT_BIT_BLOB),
        ("SubjectUniqueId", _CRYPT_BIT_BLOB), ("cExtension", ctypes.c_uint32), ("rgExtension", ctypes.c_void_p),
    ]
class _CERT_CONTEXT(ctypes.Structure):
    _fields_ = [
        ("dwCertEncodingType", ctypes.c_uint32), ("pbCertEncoded", ctypes.c_void_p),
        ("cbCertEncoded", ctypes.c_uint32), ("pCertInfo", ctypes.c_void_p), ("hCertStore", ctypes.c_void_p),
    ]
class _GUID(ctypes.Structure):
    _fields_ = [("Data1", ctypes.c_uint32), ("Data2", ctypes.c_uint16), ("Data3", ctypes.c_uint16), ("Data4", ctypes.c_uint8 * 8)]
class _WINTRUST_FILE_INFO(ctypes.Structure):
    _fields_ = [("cbStruct", ctypes.c_uint32), ("pcwszFilePath", ctypes.c_wchar_p), ("hFile", ctypes.c_void_p), ("pgKnownSubject", ctypes.c_void_p)]
class _WINTRUST_DATA(ctypes.Structure):
    _fields_ = [
        ("cbStruct", ctypes.c_uint32),
        ("pPolicyCallbackData", ctypes.c_void_p),
        ("pSIPClientData", ctypes.c_void_p),
        ("dwUIChoice", ctypes.c_uint32),
        ("fdwRevocationChecks", ctypes.c_uint32),
        ("dwUnionChoice", ctypes.c_uint32),
        ("pFile", ctypes.POINTER(_WINTRUST_FILE_INFO)),
        ("dwStateAction", ctypes.c_uint32),
        ("hWVTStateData", ctypes.c_void_p),
        ("pwszURLReference", ctypes.c_wchar_p),
        ("dwProvFlags", ctypes.c_uint32),
        ("dwUIContext", ctypes.c_uint32),
        ("pSignatureSettings", ctypes.c_void_p),
    ]

# Runtime
def get_system32_dir() -> str:
    if os.name == "nt":
        try:
            path_buffer = ctypes.create_unicode_buffer(512)
            if ctypes.windll.kernel32.GetSystemDirectoryW(path_buffer, 512) > 0 and path_buffer.value: return path_buffer.value
        except Exception: pass
        return r"C:\Windows\System32"
    return "/usr/bin"
def sys_exe(name: str) -> str:
    exe = name if name.lower().endswith(".exe") else f"{name}.exe"
    return os.path.join(get_system32_dir(), exe)
def get_program_files_dir() -> str:
    if os.name == "nt":
        try:
            path_buffer = ctypes.create_unicode_buffer(512)
            if ctypes.windll.shell32.SHGetFolderPathW(0, 0x0026, None, 0, path_buffer) == 0 and path_buffer.value: return path_buffer.value
        except Exception: pass
        return r"C:\Program Files"
    return "/opt"
def get_program_data_dir() -> str:
    if os.name == "nt":
        try:
            path_buffer = ctypes.create_unicode_buffer(512)
            if ctypes.windll.shell32.SHGetFolderPathW(0, 0x0023, None, 0, path_buffer) == 0 and path_buffer.value: return path_buffer.value
        except Exception: pass
        return r"C:\ProgramData"
    return "/var/lib"
def shell_run(cmd: list, timeout: int=30) -> subprocess.CompletedProcess[str]:
    if not isinstance(cmd, list) or not cmd: raise ValueError("shell_run requires a command list")
    run_cmd = list(cmd)
    if os.name == "nt" and isinstance(run_cmd[0], str):
        head = run_cmd[0].strip()
        if ("\\" not in head and "/" not in head) and head.lower().removesuffix(".exe") in SYSTEM_BINARIES: run_cmd[0] = sys_exe(head)
    no_win = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    return subprocess.run(
        run_cmd,
        shell=False,
        stdin=subprocess.DEVNULL,
        capture_output=True,
        text=True,
        timeout=timeout,
        creationflags=no_win
    )
def lock_file_read_only(path: str):
    if os.name != "nt": return None
    try:
        kernel32 = ctypes.windll.kernel32
        kernel32.CreateFileW.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p]
        kernel32.CreateFileW.restype = ctypes.c_void_p
        handle = kernel32.CreateFileW(path, 0x80000000, 0x00000001, None, 3, 0x80, None)
        inv = ctypes.c_void_p(-1).value
        if handle and handle != inv: return handle
    except Exception: pass
    return None
def unlock_file_handle(handle):
    if handle and os.name == "nt":
        try:
            kernel32 = ctypes.windll.kernel32
            kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
            kernel32.CloseHandle.restype = ctypes.c_int
            kernel32.CloseHandle(handle)
        except Exception: pass
def is_reparse_point(path: str) -> bool:
    if not path: return False
    if os.name == "nt":
        try:
            kernel32 = ctypes.windll.kernel32
            kernel32.GetFileAttributesW.argtypes = [ctypes.c_wchar_p]
            kernel32.GetFileAttributesW.restype = ctypes.c_uint32
            attrs = kernel32.GetFileAttributesW(path)
            return attrs != 0xFFFFFFFF and (attrs & 0x0400) != 0
        except Exception: return False
    return os.path.islink(path)
def get_authenticode_leaf_info(path: str) -> tuple[typing.Optional[str], typing.Optional[str]]:
    if os.name != "nt" or not path or not os.path.isfile(path): return None, None
    h_store = ctypes.c_void_p()
    h_msg = ctypes.c_void_p()
    p_cert = None
    try:
        crypt32 = ctypes.windll.crypt32
        crypt32.CryptQueryObject.argtypes = [
            ctypes.c_uint32, ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_uint32,
            ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p), ctypes.POINTER(ctypes.c_void_p), ctypes.c_void_p,
        ]
        crypt32.CryptQueryObject.restype = ctypes.c_int
        crypt32.CryptMsgGetParam.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p, ctypes.POINTER(ctypes.c_uint32)]
        crypt32.CryptMsgGetParam.restype = ctypes.c_int
        crypt32.CertFindCertificateInStore.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p, ctypes.c_void_p]
        crypt32.CertFindCertificateInStore.restype = ctypes.c_void_p
        crypt32.CertGetNameStringW.argtypes = [ctypes.c_void_p, ctypes.c_uint32, ctypes.c_uint32, ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_uint32]
        crypt32.CertGetNameStringW.restype = ctypes.c_uint32
        crypt32.CertFreeCertificateContext.argtypes = [ctypes.c_void_p]
        crypt32.CertFreeCertificateContext.restype = ctypes.c_int
        crypt32.CertCloseStore.argtypes = [ctypes.c_void_p, ctypes.c_uint32]
        crypt32.CertCloseStore.restype = ctypes.c_int
        crypt32.CryptMsgClose.argtypes = [ctypes.c_void_p]
        crypt32.CryptMsgClose.restype = ctypes.c_int
        ok = crypt32.CryptQueryObject(1, ctypes.c_wchar_p(path), 1 << 10, 1 << 1, 0, None, None, None, ctypes.byref(h_store), ctypes.byref(h_msg), None)
        if not ok or not h_store.value or not h_msg.value: return None, None
        cb_size = ctypes.c_uint32(0)
        if not crypt32.CryptMsgGetParam(h_msg, 6, 0, None, ctypes.byref(cb_size)) or cb_size.value < ctypes.sizeof(_CMSG_SIGNER_INFO): return None, None
        signer_buffer = (ctypes.c_ubyte * cb_size.value)()
        if not crypt32.CryptMsgGetParam(h_msg, 6, 0, signer_buffer, ctypes.byref(cb_size)): return None, None
        signer_info = _CMSG_SIGNER_INFO.from_buffer(signer_buffer)
        cert_info = _CERT_INFO()
        cert_info.Issuer = signer_info.Issuer
        cert_info.SerialNumber = signer_info.SerialNumber
        p_cert = crypt32.CertFindCertificateInStore(h_store, 0x00010001, 0, 0x000B0000, ctypes.byref(cert_info), None)
        if not p_cert: return None, None
        cert_ctx = _CERT_CONTEXT.from_address(p_cert)
        name_buffer = ctypes.create_unicode_buffer(256)
        leaf_cn = name_buffer.value if (crypt32.CertGetNameStringW(p_cert, 4, 0, None, name_buffer, 256) > 1 and name_buffer.value) else None
        der_bytes = ctypes.string_at(cert_ctx.pbCertEncoded, cert_ctx.cbCertEncoded) if cert_ctx.pbCertEncoded and cert_ctx.cbCertEncoded else b""
        leaf_sha256 = hashlib.sha256(der_bytes).hexdigest() if der_bytes else None
        return leaf_cn, leaf_sha256
    except Exception: return None, None
    finally:
        try:
            crypt32 = ctypes.windll.crypt32
            if p_cert: crypt32.CertFreeCertificateContext(p_cert)
            if h_store.value: crypt32.CertCloseStore(h_store, 0)
            if h_msg.value: crypt32.CryptMsgClose(h_msg)
        except Exception: pass
def get_authenticode_signer(path: str) -> typing.Optional[str]:
    leaf_cn, _ = get_authenticode_leaf_info(path)
    return leaf_cn
def verify_authenticode_signature(path: str, expected_signers: tuple[str, ...]=None, expected_thumbprints: tuple[str, ...]=None, file_handle=None) -> tuple[bool, str]:
    if os.name != "nt": return True, "non-windows"
    if not path or not os.path.isfile(path): return False, "File missing"
    if not expected_signers and not expected_thumbprints: return False, "No expected Authenticode signer or thumbprint configured"
    guid = _GUID(0x00AAC56B, 0xCD44, 0x11D0, (ctypes.c_uint8 * 8)(0x8C, 0xC2, 0x00, 0xC0, 0x4F, 0xC2, 0x95, 0xEE))
    file_info = _WINTRUST_FILE_INFO(ctypes.sizeof(_WINTRUST_FILE_INFO), path, file_handle, None)
    wt_data = _WINTRUST_DATA()
    wt_data.cbStruct = ctypes.sizeof(_WINTRUST_DATA)
    wt_data.dwUIChoice = 2
    wt_data.fdwRevocationChecks = 1
    wt_data.dwUnionChoice = 1
    wt_data.pFile = ctypes.pointer(file_info)
    wt_data.dwStateAction = 1
    wintrust = ctypes.windll.wintrust
    wintrust.WinVerifyTrust.argtypes = [ctypes.c_void_p, ctypes.POINTER(_GUID), ctypes.POINTER(_WINTRUST_DATA)]
    wintrust.WinVerifyTrust.restype = ctypes.c_long
    status = wintrust.WinVerifyTrust(None, ctypes.byref(guid), ctypes.byref(wt_data))
    wt_data.dwStateAction = 2
    try: wintrust.WinVerifyTrust(None, ctypes.byref(guid), ctypes.byref(wt_data))
    except Exception: pass
    if status != 0: return False, f"WinVerifyTrust=0x{status & 0xFFFFFFFF:08X}"
    leaf_cn, leaf_sha256 = get_authenticode_leaf_info(path)
    thumbprint_ok = bool(expected_thumbprints and leaf_sha256 and leaf_sha256.lower() in {fp.lower() for fp in expected_thumbprints if fp})
    signer_ok = bool(expected_signers and leaf_cn and leaf_cn.lower() in {s.lower() for s in expected_signers if s})
    if not (thumbprint_ok or signer_ok): return False, f"Unexpected leaf signer/thumbprint: {leaf_cn} ({leaf_sha256})"
    return True, leaf_cn or "Verified"
