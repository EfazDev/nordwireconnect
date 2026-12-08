"""
NordWireConnect

Made by @EfazDev
https://www.efaz.dev
"""

# Modules
import os
import hmac
import time
import socket
import struct
import base64
import random
import typing
import hashlib
import secrets
import ipaddress

# Variables
PQ_UPGRADER_IP = "10.5.0.1"
LOCAL_TUNNEL_IP = "10.5.0.2"
PQ_SERVICE_PORT = 6480
LOCAL_PORT_MIN = 49152
LOCAL_PORT_MAX = 65535
KYBER_N = 256
KYBER_Q = 3329
KYBER_K = 3
KYBER_ETA = 2
KYBER_DU = 10
KYBER_DV = 4
KYBER_PUBLICKEYBYTES = 1184
KYBER_SECRETKEYBYTES = 2400
KYBER_CIPHERTEXTBYTES = 1088
GET_METHOD_ID = 0
REKEY_METHOD_ID = 1
ERROR_METHOD_ID = 2
PQ_V1_ERRORS = {
    1: "ServerError",
    2: "DeviceError",
    3: "PeerOrDeviceNotFound",
    4: "CouldNotReadTimestamp",
    5: "CouldNotReadVersion",
    6: "CouldNotReadMessageType",
    7: "Failure"
}
PQ_V2_ERRORS = {
    1: "ServerError",
    2: "DeviceError",
    3: "PeerOrDeviceNotFound",
    4: "CouldNotReadTimestamp",
    5: "CouldNotReadVersion",
    6: "CouldNotReadMessageType",
    7: "Failure",
    8: "AuthenticationFailed"
}
X25519_P = (1 << 255) - 19
X25519_A24 = 121665
BLAKE3_IV = (
    0x6A09E667, 0xBB67AE85, 0x3C6EF372, 0xA54FF53A,
    0x510E527F, 0x9B05688C, 0x1F83D9AB, 0x5BE0CD19
)
BLAKE3_MSG_PERM = (2, 6, 3, 10, 7, 0, 4, 13, 1, 11, 12, 5, 9, 14, 15, 8)
BLAKE3_CHUNK_START = 1
BLAKE3_CHUNK_END = 2
BLAKE3_PARENT = 4
BLAKE3_ROOT = 8
BLAKE3_KEYED_HASH = 16
BLAKE3_DERIVE_KEY_CONTEXT = 32
BLAKE3_DERIVE_KEY_MATERIAL = 64
WG_CONSTRUCTION = b"Noise_IKpsk2_25519_ChaChaPoly_BLAKE2s"
WG_IDENTIFIER = b"WireGuard v1 zx2c4 Jason@zx2c4.com"
WG_LABEL_MAC1 = b"mac1----"
def _init_kyber_zetas() -> tuple[int, ...]:
    z = [0] * 128
    for i in range(128):
        rev = int(f"{i:07b}"[::-1], 2)
        z[i] = pow(17, rev, KYBER_Q)
    return tuple(z)
KYBER_ZETAS = _init_kyber_zetas()

# Exceptions
class PqProtocolError(Exception):
    def __init__(self, message: str, version: int=0, status_code: int=0):
        super().__init__(message)
        self.version = version
        self.status_code = status_code

# X25519
def clamp_x25519(raw: bytes) -> bytes:
    if len(raw) != 32: raise ValueError("X25519 key must be 32 bytes")
    b = bytearray(raw)
    b[0] &= 248
    b[31] &= 127
    b[31] |= 64
    return bytes(b)
def _cswap(swap: int, x_2: int, x_3: int) -> tuple[int, int]:
    if swap: return x_3, x_2
    return x_2, x_3
def x25519(scalar_bytes: bytes, u_bytes: bytes) -> bytes:
    k_b = bytearray(clamp_x25519(scalar_bytes))
    u_b = bytearray(u_bytes)
    if len(u_b) != 32: raise ValueError("X25519 coordinate must be 32 bytes")
    u_b[31] &= 127
    k = int.from_bytes(k_b, "little")
    u = int.from_bytes(u_b, "little") % X25519_P
    x_1 = u
    x_2, z_2 = 1, 0
    x_3, z_3 = u, 1
    swap = 0
    for t in range(254, -1, -1):
        k_t = (k >> t) & 1
        swap ^= k_t
        x_2, x_3 = _cswap(swap, x_2, x_3)
        z_2, z_3 = _cswap(swap, z_2, z_3)
        swap = k_t
        a = (x_2 + z_2) % X25519_P
        aa = (a * a) % X25519_P
        b = (x_2 - z_2) % X25519_P
        bb = (b * b) % X25519_P
        e = (aa - bb) % X25519_P
        c = (x_3 + z_3) % X25519_P
        d = (x_3 - z_3) % X25519_P
        da = (d * a) % X25519_P
        cb = (c * b) % X25519_P
        x_3 = pow((da + cb) % X25519_P, 2, X25519_P)
        z_3 = (x_1 * pow((da - cb) % X25519_P, 2, X25519_P)) % X25519_P
        x_2 = (aa * bb) % X25519_P
        z_2 = (e * (aa + X25519_A24 * e)) % X25519_P
    x_2, x_3 = _cswap(swap, x_2, x_3)
    z_2, z_3 = _cswap(swap, z_2, z_3)
    out = (x_2 * pow(z_2, X25519_P - 2, X25519_P)) % X25519_P
    return out.to_bytes(32, "little")
def x25519_public(secret: bytes) -> bytes: return x25519(secret, b"\x09" + b"\x00" * 31)
def x25519_keygen() -> tuple[bytes, bytes]:
    sec = clamp_x25519(secrets.token_bytes(32))
    return sec, x25519_public(sec)

# ChaCha20-Poly1305
def _rotl32(v: int, n: int) -> int: return ((v << n) | (v >> (32 - n))) & 0xFFFFFFFF
def _rotr32(v: int, n: int) -> int: return ((v >> n) | (v << (32 - n))) & 0xFFFFFFFF
def _quarter_round(st: list[int], a: int, b: int, c: int, d: int):
    st[a] = (st[a] + st[b]) & 0xFFFFFFFF; st[d] = _rotl32(st[d] ^ st[a], 16)
    st[c] = (st[c] + st[d]) & 0xFFFFFFFF; st[b] = _rotl32(st[b] ^ st[c], 12)
    st[a] = (st[a] + st[b]) & 0xFFFFFFFF; st[d] = _rotl32(st[d] ^ st[a], 8)
    st[c] = (st[c] + st[d]) & 0xFFFFFFFF; st[b] = _rotl32(st[b] ^ st[c], 7)
def _chacha20_block(key: bytes, counter: int, nonce: bytes) -> bytes:
    st = list(struct.unpack("<4I8I1I3I", b"expand 32-byte k" + key + struct.pack("<I", counter) + nonce))
    w = list(st)
    for _ in range(10):
        _quarter_round(w, 0, 4, 8, 12); _quarter_round(w, 1, 5, 9, 13)
        _quarter_round(w, 2, 6, 10, 14); _quarter_round(w, 3, 7, 11, 15)
        _quarter_round(w, 0, 5, 10, 15); _quarter_round(w, 1, 6, 11, 12)
        _quarter_round(w, 2, 7, 8, 13); _quarter_round(w, 3, 4, 9, 14)
    return struct.pack("<16I", *((w[i] + st[i]) & 0xFFFFFFFF for i in range(16)))
def _chacha20_xor(key: bytes, counter: int, nonce: bytes, data: bytes) -> bytes:
    if not data: return b""
    out = bytearray(len(data))
    off = 0
    ctr = counter
    while off < len(data):
        blk = _chacha20_block(key, ctr, nonce)
        chunk_len = min(64, len(data) - off)
        for i in range(chunk_len): out[off + i] = data[off + i] ^ blk[i]
        off += 64
        ctr += 1
    return bytes(out)
def _poly1305_mac(key: bytes, msg: bytes) -> bytes:
    r = int.from_bytes(key[:16], "little") & 0x0FFFFFFC0FFFFFFC0FFFFFFC0FFFFFFF
    s = int.from_bytes(key[16:32], "little")
    p = (1 << 130) - 5
    acc = 0
    for off in range(0, len(msg), 16):
        blk = msg[off:off + 16]
        n = int.from_bytes(blk + b"\x01", "little")
        acc = ((acc + n) * r) % p
    return ((acc + s) & ((1 << 128) - 1)).to_bytes(16, "little")
def chacha20_poly1305_encrypt(key: bytes, nonce: bytes, plaintext: bytes, aad: bytes) -> bytes:
    otk = _chacha20_block(key, 0, nonce)[:32]
    ct = _chacha20_xor(key, 1, nonce, plaintext)
    pad_aad = (-len(aad)) % 16
    pad_ct = (-len(ct)) % 16
    mac_data = aad + (b"\x00" * pad_aad) + ct + (b"\x00" * pad_ct) + struct.pack("<QQ", len(aad), len(ct))
    return ct + _poly1305_mac(otk, mac_data)
def chacha20_poly1305_decrypt(key: bytes, nonce: bytes, ciphertext_and_tag: bytes, aad: bytes) -> bytes:
    if len(ciphertext_and_tag) < 16: raise ValueError("Ciphertext shorter than tag")
    ct = ciphertext_and_tag[:-16]
    tag = ciphertext_and_tag[-16:]
    otk = _chacha20_block(key, 0, nonce)[:32]
    pad_aad = (-len(aad)) % 16
    pad_ct = (-len(ct)) % 16
    mac_data = aad + (b"\x00" * pad_aad) + ct + (b"\x00" * pad_ct) + struct.pack("<QQ", len(aad), len(ct))
    if not hmac.compare_digest(_poly1305_mac(otk, mac_data), tag): raise ValueError("AEAD authentication failed")
    return _chacha20_xor(key, 1, nonce, ct)

# BLAKE3
def _blake3_g(st: list[int], a: int, b: int, c: int, d: int, mx: int, my: int):
    st[a] = (st[a] + st[b] + mx) & 0xFFFFFFFF; st[d] = _rotr32(st[d] ^ st[a], 16)
    st[c] = (st[c] + st[d]) & 0xFFFFFFFF; st[b] = _rotr32(st[b] ^ st[c], 12)
    st[a] = (st[a] + st[b] + my) & 0xFFFFFFFF; st[d] = _rotr32(st[d] ^ st[a], 8)
    st[c] = (st[c] + st[d]) & 0xFFFFFFFF; st[b] = _rotr32(st[b] ^ st[c], 7)
def _blake3_compress(cv: list[int], block: bytes, block_len: int, counter: int, flags: int) -> list[int]:
    if len(block) < 64: block = block + b"\x00" * (64 - len(block))
    m = list(struct.unpack("<16I", block))
    st = [
        cv[0], cv[1], cv[2], cv[3],
        cv[4], cv[5], cv[6], cv[7],
        BLAKE3_IV[0], BLAKE3_IV[1], BLAKE3_IV[2], BLAKE3_IV[3],
        counter & 0xFFFFFFFF, (counter >> 32) & 0xFFFFFFFF, block_len, flags
    ]
    for r in range(7):
        _blake3_g(st, 0, 4, 8, 12, m[0], m[1]); _blake3_g(st, 1, 5, 9, 13, m[2], m[3])
        _blake3_g(st, 2, 6, 10, 14, m[4], m[5]); _blake3_g(st, 3, 7, 11, 15, m[6], m[7])
        _blake3_g(st, 0, 5, 10, 15, m[8], m[9]); _blake3_g(st, 1, 6, 11, 12, m[10], m[11])
        _blake3_g(st, 2, 7, 8, 13, m[12], m[13]); _blake3_g(st, 3, 4, 9, 14, m[14], m[15])
        if r < 6: m = [m[p] for p in BLAKE3_MSG_PERM]
    for i in range(8):
        st[i] ^= st[i + 8]
        st[i + 8] ^= cv[i]
    return st
def _blake3_chunk_output(key_words: list[int], chunk_idx: int, chunk: bytes, flags: int) -> tuple[list[int], bytes, int, int, int]:
    cv = list(key_words)
    n_blocks = max(1, (len(chunk) + 63) // 64)
    for b_idx in range(n_blocks - 1):
        blk = chunk[b_idx * 64:(b_idx + 1) * 64]
        b_flags = flags | (BLAKE3_CHUNK_START if b_idx == 0 else 0)
        cv = _blake3_compress(cv, blk, 64, chunk_idx, b_flags)[:8]
    last_start = (n_blocks - 1) * 64
    last_blk = chunk[last_start:]
    last_flags = flags | (BLAKE3_CHUNK_START if n_blocks == 1 else 0) | BLAKE3_CHUNK_END
    return cv, last_blk, len(last_blk), chunk_idx, last_flags
def _blake3_cv_bytes(words: list[int]) -> bytes: return struct.pack("<8I", *words[:8])
def _blake3_run(key_words: list[int], data: bytes, flags: int, out_len: int=32) -> bytes:
    n_chunks = max(1, (len(data) + 1023) // 1024)
    stack = []
    for c_idx in range(n_chunks - 1):
        node = _blake3_chunk_output(key_words, c_idx, data[c_idx * 1024:(c_idx + 1) * 1024], flags)
        cv = _blake3_compress(*node)[:8]
        total = c_idx + 1
        while (total & 1) == 0:
            left = stack.pop()
            parent_blk = _blake3_cv_bytes(left) + _blake3_cv_bytes(cv)
            cv = _blake3_compress(key_words, parent_blk, 64, 0, flags | BLAKE3_PARENT)[:8]
            total >>= 1
        stack.append(cv)
    last_idx = n_chunks - 1
    root_node = _blake3_chunk_output(key_words, last_idx, data[last_idx * 1024:], flags)
    while stack:
        left = stack.pop()
        right_cv = _blake3_compress(*root_node)[:8]
        root_node = (key_words, _blake3_cv_bytes(left) + _blake3_cv_bytes(right_cv), 64, 0, flags | BLAKE3_PARENT)
    out = bytearray()
    root_ctr = 0
    r_cv, r_blk, r_blen, _, r_flags = root_node
    while len(out) < out_len:
        words = _blake3_compress(r_cv, r_blk, r_blen, root_ctr, r_flags | BLAKE3_ROOT)
        out.extend(struct.pack("<16I", *words))
        root_ctr += 1
    return bytes(out[:out_len])
def blake3_hash(data: bytes, out_len: int=32) -> bytes: return _blake3_run(list(BLAKE3_IV), data, 0, out_len)
def blake3_keyed_hash(key: bytes, data: bytes, out_len: int=32) -> bytes:
    if len(key) != 32: raise ValueError("BLAKE3 key must be 32 bytes")
    return _blake3_run(list(struct.unpack("<8I", key)), data, BLAKE3_KEYED_HASH, out_len)
def blake3_derive_key(context: bytes, key_material: bytes, out_len: int=32) -> bytes:
    ctx_key = _blake3_run(list(BLAKE3_IV), context, BLAKE3_DERIVE_KEY_CONTEXT, 32)
    return _blake3_run(list(struct.unpack("<8I", ctx_key)), key_material, BLAKE3_DERIVE_KEY_MATERIAL, out_len)

# Round-3 Kyber768
def _kyber_ntt(r: list[int]) -> list[int]:
    p = list(r)
    k = 1
    step = 128
    while step >= 2:
        start = 0
        while start < KYBER_N:
            zeta = KYBER_ZETAS[k]
            k += 1
            for j in range(start, start + step):
                t = (zeta * p[j + step]) % KYBER_Q
                p[j + step] = (p[j] - t) % KYBER_Q
                p[j] = (p[j] + t) % KYBER_Q
            start += 2 * step
        step >>= 1
    return p
def _kyber_invntt(r: list[int]) -> list[int]:
    p = list(r)
    k = 127
    step = 2
    while step <= 128:
        start = 0
        while start < KYBER_N:
            zeta = KYBER_ZETAS[k]
            k -= 1
            for j in range(start, start + step):
                t = p[j]
                p[j] = (t + p[j + step]) % KYBER_Q
                p[j + step] = (zeta * (p[j + step] - t)) % KYBER_Q
            start += 2 * step
        step <<= 1
    return [(x * 3303) % KYBER_Q for x in p]
def _kyber_basemul_poly(a: list[int], b: list[int]) -> list[int]:
    c = [0] * KYBER_N
    for i in range(64):
        zeta = KYBER_ZETAS[64 + i]
        j0 = 4 * i
        c[j0] = (a[j0] * b[j0] + a[j0 + 1] * b[j0 + 1] * zeta) % KYBER_Q
        c[j0 + 1] = (a[j0] * b[j0 + 1] + a[j0 + 1] * b[j0]) % KYBER_Q
        j1 = j0 + 2
        c[j1] = (a[j1] * b[j1] - a[j1 + 1] * b[j1 + 1] * zeta) % KYBER_Q
        c[j1 + 1] = (a[j1] * b[j1 + 1] + a[j1 + 1] * b[j1]) % KYBER_Q
    return c
def _kyber_poly_add(a: list[int], b: list[int]) -> list[int]: return [(a[i] + b[i]) % KYBER_Q for i in range(KYBER_N)]
def _kyber_poly_sub(a: list[int], b: list[int]) -> list[int]: return [(a[i] - b[i]) % KYBER_Q for i in range(KYBER_N)]
def _kyber_parse_ntt(stream: bytes) -> list[int]:
    coeffs = []
    i = 0
    n = len(stream)
    while len(coeffs) < KYBER_N and i + 2 < n:
        b0, b1, b2 = stream[i], stream[i + 1], stream[i + 2]
        d1 = b0 | ((b1 & 0x0F) << 8)
        d2 = (b1 >> 4) | (b2 << 4)
        if d1 < KYBER_Q: coeffs.append(d1)
        if len(coeffs) < KYBER_N and d2 < KYBER_Q: coeffs.append(d2)
        i += 3
    return coeffs
def _kyber_gen_matrix(rho: bytes, transposed: bool=False) -> list[list[list[int]]]:
    mat = []
    for i in range(KYBER_K):
        row = []
        for j in range(KYBER_K):
            seed = rho + bytes([i, j] if transposed else [j, i])
            xof = hashlib.shake_128(seed).digest(840)
            row.append(_kyber_parse_ntt(xof))
        mat.append(row)
    return mat
def _kyber_cbd2(buf: bytes) -> list[int]:
    coeffs = [0] * KYBER_N
    for i in range(64):
        t = int.from_bytes(buf[2 * i:2 * i + 2], "little")
        d = (t & 0x5555) + ((t >> 1) & 0x5555)
        for j in range(4):
            a = (d >> (4 * j)) & 0x3
            b = (d >> (4 * j + 2)) & 0x3
            coeffs[4 * i + j] = (a - b) % KYBER_Q
    return coeffs
def _kyber_prf(seed: bytes, nonce: int, length: int) -> bytes: return hashlib.shake_256(seed + bytes([nonce])).digest(length)
def _kyber_encode_poly(p: list[int]) -> bytes:
    out = bytearray(384)
    for i in range(128):
        t0 = p[2 * i] % KYBER_Q
        t1 = p[2 * i + 1] % KYBER_Q
        out[3 * i] = t0 & 0xFF
        out[3 * i + 1] = ((t0 >> 8) | ((t1 & 0x0F) << 4)) & 0xFF
        out[3 * i + 2] = (t1 >> 4) & 0xFF
    return bytes(out)
def _kyber_decode_poly(data: bytes, offset: int=0) -> list[int]:
    p = [0] * KYBER_N
    for i in range(128):
        b0, b1, b2 = data[offset + 3 * i], data[offset + 3 * i + 1], data[offset + 3 * i + 2]
        p[2 * i] = b0 | ((b1 & 0x0F) << 8)
        p[2 * i + 1] = (b1 >> 4) | (b2 << 4)
    return p
def _kyber_compress_vec(vec: list[list[int]]) -> bytes:
    out = bytearray()
    for p in vec:
        for i in range(64):
            t = [((((p[4 * i + j] % KYBER_Q) << 10) + 1664) // KYBER_Q) & 0x3FF for j in range(4)]
            out.append(t[0] & 0xFF)
            out.append(((t[0] >> 8) | ((t[1] & 0x3F) << 2)) & 0xFF)
            out.append(((t[1] >> 6) | ((t[2] & 0x0F) << 4)) & 0xFF)
            out.append(((t[2] >> 4) | ((t[3] & 0x03) << 6)) & 0xFF)
            out.append((t[3] >> 2) & 0xFF)
    return bytes(out)
def _kyber_decompress_vec(data: bytes) -> list[list[int]]:
    vec = []
    pos = 0
    for _ in range(KYBER_K):
        p = [0] * KYBER_N
        for i in range(64):
            b0, b1, b2, b3, b4 = data[pos:pos + 5]
            pos += 5
            t0 = b0 | ((b1 & 0x03) << 8)
            t1 = (b1 >> 2) | ((b2 & 0x0F) << 6)
            t2 = (b2 >> 4) | ((b3 & 0x3F) << 4)
            t3 = (b3 >> 6) | (b4 << 2)
            p[4 * i] = (t0 * KYBER_Q + 512) >> 10
            p[4 * i + 1] = (t1 * KYBER_Q + 512) >> 10
            p[4 * i + 2] = (t2 * KYBER_Q + 512) >> 10
            p[4 * i + 3] = (t3 * KYBER_Q + 512) >> 10
        vec.append(p)
    return vec
def _kyber_compress_poly(p: list[int]) -> bytes:
    out = bytearray(128)
    for i in range(128):
        c0 = ((((p[2 * i] % KYBER_Q) << 4) + 1664) // KYBER_Q) & 0x0F
        c1 = ((((p[2 * i + 1] % KYBER_Q) << 4) + 1664) // KYBER_Q) & 0x0F
        out[i] = c0 | (c1 << 4)
    return bytes(out)
def _kyber_decompress_poly(data: bytes) -> list[int]:
    p = [0] * KYBER_N
    for i in range(128):
        b = data[i]
        p[2 * i] = ((b & 0x0F) * KYBER_Q + 8) >> 4
        p[2 * i + 1] = (((b >> 4) & 0x0F) * KYBER_Q + 8) >> 4
    return p
def _kyber_poly_frommsg(msg: bytes) -> list[int]:
    p = [0] * KYBER_N
    for i in range(32):
        byte = msg[i]
        for j in range(8):
            if (byte >> j) & 1: p[8 * i + j] = 1665
    return p
def _kyber_poly_tomsg(p: list[int]) -> bytes:
    msg = bytearray(32)
    for i in range(32):
        b = 0
        for j in range(8):
            t = ((((p[8 * i + j] % KYBER_Q) << 1) + 1664) // KYBER_Q) & 1
            b |= t << j
        msg[i] = b
    return bytes(msg)
def _kyber_vec_mac(mat_row: list[list[int]], vec: list[list[int]]) -> list[int]:
    acc = [0] * KYBER_N
    for j in range(KYBER_K): acc = _kyber_poly_add(acc, _kyber_basemul_poly(mat_row[j], vec[j]))
    return acc
def _kyber_indcpa_keypair(seed_d: bytes=None) -> tuple[bytes, bytes]:
    d = seed_d if seed_d is not None else secrets.token_bytes(32)
    h = hashlib.sha3_512(d).digest()
    rho, sigma = h[:32], h[32:]
    a_hat = _kyber_gen_matrix(rho, transposed=False)
    skpv = [_kyber_ntt(_kyber_cbd2(_kyber_prf(sigma, i, 128))) for i in range(KYBER_K)]
    epv = [_kyber_ntt(_kyber_cbd2(_kyber_prf(sigma, KYBER_K + i, 128))) for i in range(KYBER_K)]
    pkpv = [_kyber_poly_add(_kyber_vec_mac(a_hat[i], skpv), epv[i]) for i in range(KYBER_K)]
    pk = b"".join(_kyber_encode_poly(p) for p in pkpv) + rho
    sk = b"".join(_kyber_encode_poly(p) for p in skpv)
    return pk, sk
def _kyber_indcpa_enc(pk: bytes, msg: bytes, coins: bytes) -> bytes:
    pkpv = [_kyber_decode_poly(pk, i * 384) for i in range(KYBER_K)]
    rho = pk[1152:1184]
    at = _kyber_gen_matrix(rho, transposed=True)
    sp = [_kyber_ntt(_kyber_cbd2(_kyber_prf(coins, i, 128))) for i in range(KYBER_K)]
    ep = [_kyber_cbd2(_kyber_prf(coins, KYBER_K + i, 128)) for i in range(KYBER_K)]
    epp = _kyber_cbd2(_kyber_prf(coins, 2 * KYBER_K, 128))
    k_poly = _kyber_poly_frommsg(msg)
    u = [_kyber_poly_add(_kyber_invntt(_kyber_vec_mac(at[i], sp)), ep[i]) for i in range(KYBER_K)]
    v = _kyber_poly_add(_kyber_poly_add(_kyber_invntt(_kyber_vec_mac(pkpv, sp)), epp), k_poly)
    return _kyber_compress_vec(u) + _kyber_compress_poly(v)
def _kyber_indcpa_dec(ct: bytes, sk: bytes) -> bytes:
    u = [_kyber_ntt(p) for p in _kyber_decompress_vec(ct[:960])]
    v = _kyber_decompress_poly(ct[960:1088])
    skpv = [_kyber_decode_poly(sk, i * 384) for i in range(KYBER_K)]
    mp = _kyber_invntt(_kyber_vec_mac(skpv, u))
    return _kyber_poly_tomsg(_kyber_poly_sub(v, mp))
def kyber768_keygen() -> tuple[bytes, bytes]:
    pk, indcpa_sk = _kyber_indcpa_keypair()
    h_pk = hashlib.sha3_256(pk).digest()
    z = secrets.token_bytes(32)
    return pk, indcpa_sk + pk + h_pk + z
def kyber768_encapsulate(public_key: bytes, seed_m: bytes=None) -> tuple[bytes, bytes]:
    if len(public_key) != KYBER_PUBLICKEYBYTES: raise ValueError("Invalid Kyber768 public key length")
    m = hashlib.sha3_256(seed_m if seed_m is not None else secrets.token_bytes(32)).digest()
    kr = hashlib.sha3_512(m + hashlib.sha3_256(public_key).digest()).digest()
    ct = _kyber_indcpa_enc(public_key, m, kr[32:])
    ss = hashlib.shake_256(kr[:32] + hashlib.sha3_256(ct).digest()).digest(32)
    return ss, ct
def kyber768_decapsulate(ciphertext: bytes, secret_key: bytes) -> bytes:
    if len(ciphertext) != KYBER_CIPHERTEXTBYTES: raise ValueError("Invalid Kyber768 ciphertext length")
    if len(secret_key) != KYBER_SECRETKEYBYTES: raise ValueError("Invalid Kyber768 secret key length")
    indcpa_sk = secret_key[:1152]
    pk = secret_key[1152:2336]
    h_pk = secret_key[2336:2368]
    z = secret_key[2368:2400]
    m_prime = _kyber_indcpa_dec(ciphertext, indcpa_sk)
    kr = hashlib.sha3_512(m_prime + h_pk).digest()
    ct_prime = _kyber_indcpa_enc(pk, m_prime, kr[32:])
    ct_hash = hashlib.sha3_256(ciphertext).digest()
    if hmac.compare_digest(ciphertext, ct_prime): return hashlib.shake_256(kr[:32] + ct_hash).digest(32)
    return hashlib.shake_256(z + ct_hash).digest(32)

# WireGuard Noise_IKpsk2
def _wg_hash(data: bytes) -> bytes: return hashlib.blake2s(data, digest_size=32).digest()
def _wg_mac1(key: bytes, data: bytes) -> bytes: return hashlib.blake2s(data, key=key, digest_size=16).digest()
def _wg_hmac(key: bytes, data: bytes) -> bytes: return hmac.new(key, data, hashlib.blake2s).digest()
def _wg_kdf1(key: bytes, inp: bytes) -> bytes:
    t0 = _wg_hmac(key, inp)
    return _wg_hmac(t0, b"\x01")
def _wg_kdf2(key: bytes, inp: bytes) -> tuple[bytes, bytes]:
    t0 = _wg_hmac(key, inp)
    t1 = _wg_hmac(t0, b"\x01")
    t2 = _wg_hmac(t0, t1 + b"\x02")
    return t1, t2
def _wg_kdf3(key: bytes, inp: bytes) -> tuple[bytes, bytes, bytes]:
    t0 = _wg_hmac(key, inp)
    t1 = _wg_hmac(t0, b"\x01")
    t2 = _wg_hmac(t0, t1 + b"\x02")
    t3 = _wg_hmac(t0, t2 + b"\x03")
    return t1, t2, t3
def _wg_tai64n() -> bytes:
    ns = time.time_ns()
    secs = (1 << 62) + (ns // 1_000_000_000)
    rem_ns = ns % 1_000_000_000
    return struct.pack(">QI", secs, rem_ns)
class WGEphemeralTunnel:
    def __init__(self, device_secret: bytes, server_pubkey: bytes):
        if len(device_secret) != 32 or len(server_pubkey) != 32: raise ValueError("Invalid WireGuard key length")
        self.s_priv = clamp_x25519(device_secret)
        self.s_pub = x25519_public(self.s_priv)
        self.rs_pub = server_pubkey
        self.send_key = b""
        self.recv_key = b""
        self.send_counter = 0
        self.local_index = 0
        self.peer_index = 0
        self.seen_counters = set()
    def create_initiation(self) -> tuple[bytes, bytes, bytes, bytes]:
        c = _wg_hash(WG_CONSTRUCTION)
        h = _wg_hash(c + WG_IDENTIFIER)
        h = _wg_hash(h + self.rs_pub)
        e_priv, e_pub = x25519_keygen()
        self.local_index = struct.unpack("<I", secrets.token_bytes(4))[0]
        c = _wg_kdf1(c, e_pub)
        h = _wg_hash(h + e_pub)
        c, k = _wg_kdf2(c, x25519(e_priv, self.rs_pub))
        enc_static = chacha20_poly1305_encrypt(k, b"\x00" * 12, self.s_pub, h)
        h = _wg_hash(h + enc_static)
        c, k = _wg_kdf2(c, x25519(self.s_priv, self.rs_pub))
        enc_ts = chacha20_poly1305_encrypt(k, b"\x00" * 12, _wg_tai64n(), h)
        h = _wg_hash(h + enc_ts)
        body = struct.pack("<I", 1) + struct.pack("<I", self.local_index) + e_pub + enc_static + enc_ts
        mac1_key = _wg_hash(WG_LABEL_MAC1 + self.rs_pub)
        mac1 = _wg_mac1(mac1_key, body)
        return body + mac1 + (b"\x00" * 16), c, h, e_priv
    def process_response(self, pkt: bytes, c: bytes, h: bytes, e_priv: bytes) -> bool:
        if len(pkt) != 92 or pkt[0] != 2: return False
        exp_mac1 = _wg_mac1(_wg_hash(WG_LABEL_MAC1 + self.s_pub), pkt[:60])
        if not hmac.compare_digest(pkt[60:76], exp_mac1): return False
        sender_idx, receiver_idx = struct.unpack("<II", pkt[4:12])
        if receiver_idx != self.local_index: return False
        re_pub = pkt[12:44]
        enc_empty = pkt[44:60]
        c = _wg_kdf1(c, re_pub)
        h = _wg_hash(h + re_pub)
        c = _wg_kdf1(c, x25519(e_priv, re_pub))
        c = _wg_kdf1(c, x25519(self.s_priv, re_pub))
        c, tau, k = _wg_kdf3(c, b"\x00" * 32)
        h = _wg_hash(h + tau)
        chacha20_poly1305_decrypt(k, b"\x00" * 12, enc_empty, h)
        self.send_key, self.recv_key = _wg_kdf2(c, b"")
        self.peer_index = sender_idx
        self.send_counter = 0
        self.seen_counters = set()
        return True
    def handshake(self, sock: socket.socket, timeout: float=4.0):
        init_pkt, c, h, e_priv = self.create_initiation()
        deadline = time.monotonic() + timeout
        next_send = 0.0
        sends = 0
        while True:
            now = time.monotonic()
            rem = deadline - now
            if rem <= 0: raise TimeoutError("WireGuard Noise handshake timed out")
            if sends < 3 and now >= next_send:
                sock.sendall(init_pkt)
                sends += 1
                next_send = now + 1.0
            wait = min(rem, max(0.05, next_send - time.monotonic())) if sends < 3 else rem
            sock.settimeout(wait)
            try: pkt = sock.recv(2048)
            except socket.timeout: continue
            if self.process_response(pkt, c, h, e_priv): return
    def encapsulate(self, payload: bytes) -> bytes:
        pad_len = (-len(payload)) % 16
        padded = payload + (b"\x00" * pad_len)
        nonce = b"\x00\x00\x00\x00" + struct.pack("<Q", self.send_counter)
        self.send_counter += 1
        enc = chacha20_poly1305_encrypt(self.send_key, nonce, padded, b"")
        return struct.pack("<IIQ", 4, self.peer_index, self.send_counter - 1) + enc
    def decapsulate(self, pkt: bytes) -> typing.Optional[bytes]:
        if len(pkt) < 32 or pkt[0] != 4: return None
        receiver_idx, counter = struct.unpack("<IQ", pkt[4:16])
        if receiver_idx != self.local_index: return None
        if counter in self.seen_counters: return None
        nonce = b"\x00\x00\x00\x00" + struct.pack("<Q", counter)
        pt = chacha20_poly1305_decrypt(self.recv_key, nonce, pkt[16:], b"")
        self.seen_counters.add(counter)
        return pt if pt else None

# Telio PQ Protocol
def checksum16(data: bytes) -> int:
    if len(data) & 1: data = data + b"\x00"
    s = 0
    for i in range(0, len(data), 2): s += (data[i] << 8) | data[i + 1]
    while s >> 16: s = (s & 0xFFFF) + (s >> 16)
    return (~s) & 0xFFFF
def ipv4_header(total_len: int, src_ip: bytes, dst_ip: bytes) -> bytes:
    header_bytes = struct.pack(">BBHHHBBH4s4s", 0x45, 0, total_len, 0, 0x4000, 0xFF, 17, 0, src_ip, dst_ip)
    csum = checksum16(header_bytes)
    return header_bytes[:10] + struct.pack(">H", csum) + header_bytes[12:]
def udp_header(src_port: int, dst_port: int, payload: bytes, src_ip: bytes, dst_ip: bytes) -> bytes:
    udp_len = 8 + len(payload)
    pseudo = struct.pack(">4s4sBBH", src_ip, dst_ip, 0, 17, udp_len)
    header_empty = struct.pack(">HHHH", src_port, dst_port, udp_len, 0)
    csum = checksum16(pseudo + header_empty + payload)
    if csum == 0: csum = 0xFFFF
    return struct.pack(">HHHH", src_port, dst_port, udp_len, csum)
def build_get_payload_no_tag(wg_public: bytes, pq_public: bytes, pq_version: int, ts: int=None) -> bytes:
    now_ts = int(time.time()) if ts is None else int(ts)
    return struct.pack("<IIQI", pq_version, GET_METHOD_ID, now_ts, len(wg_public)) + wg_public + struct.pack("<I", len(pq_public)) + pq_public
def compute_get_auth_tag(to_hash: bytes, pq_version: int, wg_server_public: bytes, wg_client_secret: bytes, wg_client_public: bytes, device_private_key: bytes) -> bytes:
    if pq_version == 2:
        dev_pub = x25519_public(device_private_key)
        short_km = x25519(wg_client_secret, wg_server_public)
        long_km = x25519(device_private_key, wg_server_public)
        key_material = short_km + long_km + wg_client_public + dev_pub + wg_server_public
        derived = blake3_derive_key(b"pq-initial-auth-v2", key_material)
        return blake3_keyed_hash(derived, to_hash)
    elif pq_version == 1:
        shared_secret = x25519(wg_client_secret, wg_server_public)
        digest = hashlib.blake2s(to_hash, digest_size=32).digest()
        return hmac.new(shared_secret, digest, hashlib.sha256).digest()
    raise PqProtocolError(f"Unsupported PQ version: {pq_version}", version=pq_version)
def build_get_packet(wg_server_public: bytes, wg_client_secret: bytes, wg_client_public: bytes, pq_public: bytes, device_private_key: bytes, local_port: int, pq_version: int, pq_upgrader_ip: str=PQ_UPGRADER_IP, ts: int=None) -> bytes:
    to_hash = build_get_payload_no_tag(wg_client_public, pq_public, pq_version, ts=ts)
    tag = compute_get_auth_tag(to_hash, pq_version, wg_server_public, wg_client_secret, wg_client_public, device_private_key)
    udp_payload = to_hash + tag
    src_ip = ipaddress.IPv4Address(LOCAL_TUNNEL_IP).packed
    dst_ip = ipaddress.IPv4Address(pq_upgrader_ip).packed
    udp_pkt = udp_header(local_port, PQ_SERVICE_PORT, udp_payload, src_ip, dst_ip) + udp_payload
    return ipv4_header(20 + len(udp_pkt), src_ip, dst_ip) + udp_pkt
def build_rekey_payload_v1() -> bytes: return struct.pack("<II", 1, REKEY_METHOD_ID)
def build_rekey_payload_v2(pre_shared_key: bytes, wg_client_public: bytes, wg_server_public: bytes, ts: int=None) -> bytes:
    if not pre_shared_key or len(pre_shared_key) != 32: raise ValueError("PQ v2 rekey requires 32-byte preshared key")
    now_ts = int(time.time()) if ts is None else int(ts)
    body = struct.pack("<IIQ", 2, REKEY_METHOD_ID, now_ts)
    auth_key = blake3_derive_key(b"pq-auth", pre_shared_key + wg_client_public + wg_server_public)
    return body + blake3_keyed_hash(auth_key, body)
def parse_response_payload(payload: bytes, expected_version: int) -> bytes:
    if len(payload) < 4: raise PqProtocolError("PQ response too short", version=expected_version)
    resp_ver = struct.unpack_from("<I", payload, 0)[0]
    if resp_ver != expected_version: raise PqProtocolError(f"Invalid PQ handshake version: {resp_ver}", version=resp_ver)
    pos = 4
    if expected_version == 1:
        if len(payload) < 5: raise PqProtocolError("PQ v1 error: NoData", version=1)
        if len(payload) == 5:
            code = payload[4]
            raise PqProtocolError(f"PQ v1 error: {PQ_V1_ERRORS.get(code, 'UnhandledError')} ({code})", version=1, status_code=code)
    elif expected_version == 2:
        if len(payload) < 12: raise PqProtocolError("PQ v2 error: NoData", version=2)
        method = struct.unpack_from("<I", payload, 4)[0]
        if method == ERROR_METHOD_ID:
            code = struct.unpack_from("<I", payload, 8)[0]
            raise PqProtocolError(f"PQ v2 error: {PQ_V2_ERRORS.get(code & 0xFF, 'UnhandledError')} ({code})", version=2, status_code=code)
        pos = 8
    else: raise PqProtocolError(f"Unsupported PQ version: {expected_version}", version=expected_version)
    if len(payload) < pos + 4: raise PqProtocolError("Missing ciphertext length", version=expected_version)
    ct_len = struct.unpack_from("<I", payload, pos)[0]
    pos += 4
    if ct_len != KYBER_CIPHERTEXTBYTES or len(payload) < pos + ct_len: raise PqProtocolError("Invalid PQ ciphertext length", version=expected_version)
    return payload[pos:pos + ct_len]
def parse_get_response(ip_pkt: bytes, local_port: int, expected_version: int, pq_upgrader_ip: str=PQ_UPGRADER_IP) -> bytes:
    if len(ip_pkt) < 28 or (ip_pkt[0] >> 4) != 4: raise PqProtocolError("Invalid IPv4 packet")
    ihl = (ip_pkt[0] & 0x0F) * 4
    total_len = struct.unpack_from(">H", ip_pkt, 2)[0]
    if ihl < 20 or total_len < ihl + 8 or total_len > len(ip_pkt): raise PqProtocolError("Truncated IPv4 packet")
    if checksum16(ip_pkt[:ihl]) != 0: raise PqProtocolError("IPv4 checksum mismatch")
    if ip_pkt[9] != 17: raise PqProtocolError(f"Unexpected IPv4 protocol: {ip_pkt[9]}")
    src_ip = ip_pkt[12:16]
    dst_ip = ip_pkt[16:20]
    if src_ip != ipaddress.IPv4Address(pq_upgrader_ip).packed: raise PqProtocolError("Invalid PQ source IP")
    if dst_ip != ipaddress.IPv4Address(LOCAL_TUNNEL_IP).packed: raise PqProtocolError("Invalid PQ destination IP")
    udp_slice = ip_pkt[ihl:total_len]
    src_port, dst_port, udp_len, udp_csum = struct.unpack_from(">HHHH", udp_slice, 0)
    if udp_len < 8 or udp_len > len(udp_slice): raise PqProtocolError("Invalid UDP length")
    if src_port != PQ_SERVICE_PORT or dst_port != local_port: raise PqProtocolError("Invalid PQ UDP ports")
    if udp_csum != 0:
        pseudo = struct.pack(">4s4sBBH", src_ip, dst_ip, 0, 17, udp_len)
        if checksum16(pseudo + udp_slice[:udp_len]) != 0: raise PqProtocolError("UDP checksum mismatch")
    return parse_response_payload(udp_slice[8:udp_len], expected_version)
def fetch_keys(server_ip: str, server_port: int, device_private_key_b64: str, server_public_key_b64: str, timeout: float=6.0, pq_upgrader_ip: str=PQ_UPGRADER_IP, versions: tuple[int, ...]=(2, 1)) -> dict:
    device_secret = base64.b64decode(device_private_key_b64.strip(), validate=True)
    server_public = base64.b64decode(server_public_key_b64.strip(), validate=True)
    wg_secret, wg_public = x25519_keygen()
    pq_public, pq_secret = kyber768_keygen()
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        sock.connect((server_ip, int(server_port)))
        tunn = WGEphemeralTunnel(device_secret, server_public)
        tunn.handshake(sock, timeout=min(3.5, timeout))
        last_err = None
        for ver in versions:
            local_port = random.randint(LOCAL_PORT_MIN, LOCAL_PORT_MAX)
            pkt = build_get_packet(server_public, wg_secret, wg_public, pq_public, device_secret, local_port, ver, pq_upgrader_ip=pq_upgrader_ip)
            per_ver_timeout = min(3.0, timeout) if ver != versions[-1] else min(4.0, timeout)
            deadline = time.monotonic() + per_ver_timeout
            next_send = 0.0
            sends = 0
            while True:
                now = time.monotonic()
                rem = deadline - now
                if rem <= 0:
                    last_err = TimeoutError(f"PQ v{ver} key exchange timed out")
                    break
                if sends < 2 and now >= next_send:
                    sock.sendall(tunn.encapsulate(pkt))
                    sends += 1
                    next_send = now + 1.2
                wait = min(rem, max(0.05, next_send - time.monotonic())) if sends < 2 else rem
                sock.settimeout(wait)
                try: raw_resp = sock.recv(4096)
                except socket.timeout: continue
                inner = tunn.decapsulate(raw_resp)
                if inner is None: continue
                try:
                    ct = parse_get_response(inner, local_port, ver, pq_upgrader_ip=pq_upgrader_ip)
                    pq_shared = kyber768_decapsulate(ct, pq_secret)
                    return {
                        "wg_secret": wg_secret,
                        "wg_public": wg_public,
                        "wg_secret_b64": base64.b64encode(wg_secret).decode("ascii"),
                        "pq_shared": pq_shared,
                        "pq_shared_b64": base64.b64encode(pq_shared).decode("ascii"),
                        "pq_secret": pq_secret,
                        "version": ver
                    }
                except PqProtocolError as e:
                    last_err = e
                    break
        if last_err is not None: raise last_err
        raise RuntimeError("PQ key exchange failed")
    finally:
        try: sock.close()
        except Exception: pass
def rekey(pq_secret: bytes, pq_version: int, pre_shared_key: bytes=None, wg_client_public: bytes=None, wg_server_public: bytes=None, timeout: float=5.0, pq_upgrader_ip: str=PQ_UPGRADER_IP) -> bytes:
    if pq_version == 1: payload = build_rekey_payload_v1()
    elif pq_version == 2: payload = build_rekey_payload_v2(pre_shared_key, wg_client_public, wg_server_public)
    else: raise PqProtocolError(f"Unsupported PQ version: {pq_version}", version=pq_version)
    sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        sock.settimeout(timeout)
        try: sock.bind((LOCAL_TUNNEL_IP, 0))
        except Exception: pass
        sock.connect((pq_upgrader_ip, PQ_SERVICE_PORT))
        sock.sendall(payload)
        resp = sock.recv(4096)
        ct = parse_response_payload(resp, pq_version)
        return kyber768_decapsulate(ct, pq_secret)
    finally:
        try: sock.close()
        except Exception: pass
