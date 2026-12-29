/*
 * loffice_os.c - Zero-dependency Pure C99 Lube Plugin for Lube Office Suite (loffice):
 *   1. Pure C99 PKZIP / ECMA-376 Open Packaging Conventions (OPC) Reader & Writer (zlib DEFLATE + CRC32)
 *      for 100% Microsoft Office compatible .docx, .xlsx, and .pptx archives (including binary media)
 *   2. Fast C99 XML DOM Parser (namespace-aware, xml:space="preserve", CDATA, numeric/named entities) & Escaper
 *   3. Fast JSON/JSONC Parser & Serializer, Base64, SHA1/SHA256, RFC-6455 Local WebSocket Server Framing
 *   4. Native Office Scripts / Macro Sandbox via macOS JavaScriptCore.framework (Zero Node.js!)
 *   5. Native macOS Unified Window + WKWebView + NSMenu + Open/Save Dialogs + Clipboard +
 *      1920x1080 Retina PNG Timelapse Snapshot + Vector WKPDFConfiguration PDF Export
 */
#if defined(__APPLE__)
#define _DARWIN_C_SOURCE 1
#elif !defined(_WIN32)
#define _GNU_SOURCE 1
#define _DEFAULT_SOURCE 1
#define _POSIX_C_SOURCE 200809L
#endif

#include "lube_plugin.h"

#include <ctype.h>
#include <dirent.h>
#include <errno.h>
#include <fcntl.h>
#include <limits.h>
#include <math.h>
#include <pthread.h>
#include <signal.h>
#include <stdarg.h>
#include <stdbool.h>
#include <stdint.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>
#include <sys/stat.h>
#include <sys/time.h>
#include <sys/types.h>
#include <time.h>
#include <unistd.h>
#include <zlib.h>

#if defined(_WIN32)
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#ifndef PATH_MAX
#define PATH_MAX 4096
#endif
#ifndef strcasecmp
#define strcasecmp _stricmp
#endif
#ifndef strncasecmp
#define strncasecmp _strnicmp
#endif
#define popen _popen
#define pclose _pclose
static int win32_setenv(const char *k, const char *v, int ov) {
    if (!ov && getenv(k)) return 0;
    return _putenv_s(k, v ? v : "");
}
#define setenv(k, v, o) win32_setenv((k), (v), (o))
#else
#include <strings.h>
#endif

#if defined(__APPLE__)
#include <CommonCrypto/CommonDigest.h>
#include <JavaScriptCore/JavaScriptCore.h>
#include <dlfcn.h>
#include <mach-o/dyld.h>
#include <objc/message.h>
#include <objc/runtime.h>
#endif

static const LubeAPI *lube;
static LubeType *jnull_type;
static LubeLock *ev_lock;

/* =========================================================================
 * 1. Dynamic Byte / String Buffer
 * ========================================================================= */
typedef struct {
    char *data;
    size_t len;
    size_t cap;
} SBuf;

static void sbuf_init(SBuf *b) {
    b->cap = 256;
    b->len = 0;
    b->data = (char *)malloc(b->cap);
    if (b->data) b->data[0] = '\0';
}

static void sbuf_init_cap(SBuf *b, size_t cap) {
    if (cap < 64) cap = 64;
    b->cap = cap;
    b->len = 0;
    b->data = (char *)malloc(b->cap);
    if (b->data) b->data[0] = '\0';
}

static void sbuf_free(SBuf *b) {
    free(b->data);
    b->data = NULL;
    b->len = b->cap = 0;
}

static void sbuf_reserve(SBuf *b, size_t add) {
    if (b->len + add + 1 <= b->cap) return;
    size_t ncap = b->cap ? b->cap * 2 : 256;
    while (ncap < b->len + add + 1) ncap *= 2;
    char *nd = (char *)realloc(b->data, ncap);
    if (!nd) return;
    b->data = nd;
    b->cap = ncap;
}

static void sbuf_append(SBuf *b, const void *s, size_t n) {
    if (!n || !s) return;
    sbuf_reserve(b, n);
    if (!b->data) return;
    memcpy(b->data + b->len, s, n);
    b->len += n;
    b->data[b->len] = '\0';
}

static void sbuf_putc(SBuf *b, char c) {
    sbuf_reserve(b, 1);
    if (!b->data) return;
    b->data[b->len++] = c;
    b->data[b->len] = '\0';
}

static void sbuf_puts(SBuf *b, const char *s) {
    if (s) sbuf_append(b, s, strlen(s));
}

static void sbuf_put_u16le(SBuf *b, uint16_t v) {
    uint8_t tmp[2] = { (uint8_t)(v & 0xFFu), (uint8_t)((v >> 8) & 0xFFu) };
    sbuf_append(b, tmp, 2);
}

static void sbuf_put_u32le(SBuf *b, uint32_t v) {
    uint8_t tmp[4] = {
        (uint8_t)(v & 0xFFu),
        (uint8_t)((v >> 8) & 0xFFu),
        (uint8_t)((v >> 16) & 0xFFu),
        (uint8_t)((v >> 24) & 0xFFu)
    };
    sbuf_append(b, tmp, 4);
}

static uint16_t rd_u16le(const uint8_t *p) {
    return (uint16_t)p[0] | ((uint16_t)p[1] << 8);
}

static uint32_t rd_u32le(const uint8_t *p) {
    return (uint32_t)p[0] | ((uint32_t)p[1] << 8) | ((uint32_t)p[2] << 16) | ((uint32_t)p[3] << 24);
}

static int is_valid_utf8(const uint8_t *s, size_t len) {
    size_t i = 0;
    while (i < len) {
        uint8_t c = s[i];
        if (c == 0) return 0;
        if (c < 0x80) {
            i++;
        } else if ((c & 0xE0) == 0xC0) {
            if (i + 1 >= len || (s[i + 1] & 0xC0) != 0x80 || c < 0xC2) return 0;
            i += 2;
        } else if ((c & 0xF0) == 0xE0) {
            if (i + 2 >= len || (s[i + 1] & 0xC0) != 0x80 || (s[i + 2] & 0xC0) != 0x80) return 0;
            i += 3;
        } else if ((c & 0xF8) == 0xF0) {
            if (i + 3 >= len || (s[i + 1] & 0xC0) != 0x80 || (s[i + 2] & 0xC0) != 0x80 || (s[i + 3] & 0xC0) != 0x80) return 0;
            i += 4;
        } else {
            return 0;
        }
    }
    return 1;
}

static void sbuf_put_utf8(SBuf *b, uint32_t cp) {
    if (cp <= 0x7F) {
        sbuf_putc(b, (char)cp);
    } else if (cp <= 0x7FF) {
        sbuf_putc(b, (char)(0xC0 | (cp >> 6)));
        sbuf_putc(b, (char)(0x80 | (cp & 0x3F)));
    } else if (cp <= 0xFFFF) {
        sbuf_putc(b, (char)(0xE0 | (cp >> 12)));
        sbuf_putc(b, (char)(0x80 | ((cp >> 6) & 0x3F)));
        sbuf_putc(b, (char)(0x80 | (cp & 0x3F)));
    } else if (cp <= 0x10FFFF) {
        sbuf_putc(b, (char)(0xF0 | (cp >> 18)));
        sbuf_putc(b, (char)(0x80 | ((cp >> 12) & 0x3F)));
        sbuf_putc(b, (char)(0x80 | ((cp >> 6) & 0x3F)));
        sbuf_putc(b, (char)(0x80 | (cp & 0x3F)));
    }
}

/* =========================================================================
 * 2. Base64, SHA1/SHA256, RFC-6455 WebSocket Framing, & Mtime
 * ========================================================================= */
static size_t base64_enc(const uint8_t *in, size_t len, char *out) {
    static const char tbl[] = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    size_t j = 0;
    for (size_t i = 0; i < len; i += 3) {
        uint32_t a = in[i];
        uint32_t b = (i + 1 < len) ? in[i + 1] : 0;
        uint32_t c = (i + 2 < len) ? in[i + 2] : 0;
        uint32_t triple = (a << 16) | (b << 8) | c;
        out[j++] = tbl[(triple >> 18) & 0x3F];
        out[j++] = tbl[(triple >> 12) & 0x3F];
        out[j++] = (i + 1 < len) ? tbl[(triple >> 6) & 0x3F] : '=';
        out[j++] = (i + 2 < len) ? tbl[triple & 0x3F] : '=';
    }
    out[j] = '\0';
    return j;
}

static int b64_char_val(unsigned char c) {
    if (c >= 'A' && c <= 'Z') return c - 'A';
    if (c >= 'a' && c <= 'z') return c - 'a' + 26;
    if (c >= '0' && c <= '9') return c - '0' + 52;
    if (c == '+' || c == '-') return 62;
    if (c == '/' || c == '_') return 63;
    return -1;
}

static uint8_t *base64_dec(const char *in, size_t len, size_t *out_len) {
    uint8_t *out = (uint8_t *)malloc(len + 4);
    if (!out) { *out_len = 0; return NULL; }
    size_t j = 0;
    uint32_t acc = 0;
    int bits = 0;
    for (size_t i = 0; i < len; i++) {
        unsigned char c = (unsigned char)in[i];
        if (c == '=') break;
        int v = b64_char_val(c);
        if (v < 0) continue;
        acc = (acc << 6) | (uint32_t)v;
        bits += 6;
        if (bits >= 8) {
            bits -= 8;
            out[j++] = (uint8_t)((acc >> bits) & 0xFFu);
        }
    }
    out[j] = 0;
    *out_len = j;
    return out;
}

static void bytes_to_hex(const uint8_t *in, size_t len, char *out) {
    static const char hx[] = "0123456789abcdef";
    for (size_t i = 0; i < len; i++) {
        out[i * 2] = hx[(in[i] >> 4) & 0x0F];
        out[i * 2 + 1] = hx[in[i] & 0x0F];
    }
    out[len * 2] = '\0';
}

static const uint8_t *val_bytes_or_str(LubeValue v, size_t *len) {
    const uint8_t *p = lube->bytes(v, len);
    if (!p) p = (const uint8_t *)lube->str(v, len);
    return p;
}

static LubeValue fn_base64_encode(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t len = 0;
    const uint8_t *ptr = val_bytes_or_str(argv[0], &len);
    if (!ptr) return lube->error(vm, "base64_encode() expects str or Bytes");
    char *out = (char *)malloc(((len + 2) / 3) * 4 + 4);
    if (!out) return lube->error(vm, "out of memory");
    size_t olen = base64_enc(ptr, len, out);
    LubeValue res = lube->new_str(vm, out, olen);
    free(out);
    return res;
}

static LubeValue fn_base64_decode(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t len = 0;
    const char *s = lube->str(argv[0], &len);
    if (!s) return lube->error(vm, "base64_decode() expects str");
    size_t olen = 0;
    uint8_t *dec = base64_dec(s, len, &olen);
    if (!dec) return lube->new_bytes(vm, NULL, 0);
    LubeValue res = lube->new_bytes(vm, dec, olen);
    free(dec);
    return res;
}

#if defined(__APPLE__)
static void compute_sha1(const uint8_t *d, size_t n, uint8_t out[20]) { CC_SHA1(d, (CC_LONG)n, out); }
static void compute_sha256(const uint8_t *d, size_t n, uint8_t out[32]) { CC_SHA256(d, (CC_LONG)n, out); }
#else
/* Portable fallback SHA-1 for non-macOS WebSocket handshake */
static void compute_sha1(const uint8_t *data, size_t len, uint8_t out[20]) {
    uint32_t h0 = 0x67452301u, h1 = 0xEFCDAB89u, h2 = 0x98BADCFEu, h3 = 0x10325476u, h4 = 0xC3D2E1F0u;
    size_t bit_len = len * 8;
    size_t new_len = len + 1;
    while ((new_len % 64) != 56) new_len++;
    uint8_t *msg = (uint8_t *)calloc(new_len + 8, 1);
    if (!msg) { memset(out, 0, 20); return; }
    if (len) memcpy(msg, data, len);
    msg[len] = 0x80;
    for (int i = 0; i < 8; i++) msg[new_len + i] = (uint8_t)((bit_len >> (56 - i * 8)) & 0xFFu);
    for (size_t off = 0; off < new_len + 8; off += 64) {
        uint32_t w[80];
        for (int i = 0; i < 16; i++) {
            w[i] = ((uint32_t)msg[off + i*4] << 24) | ((uint32_t)msg[off + i*4 + 1] << 16) |
                   ((uint32_t)msg[off + i*4 + 2] << 8) | (uint32_t)msg[off + i*4 + 3];
        }
        for (int i = 16; i < 80; i++) {
            uint32_t v = w[i-3] ^ w[i-8] ^ w[i-14] ^ w[i-16];
            w[i] = (v << 1) | (v >> 31);
        }
        uint32_t a = h0, b = h1, c = h2, d = h3, e = h4;
        for (int i = 0; i < 80; i++) {
            uint32_t f, k;
            if (i < 20) { f = (b & c) | ((~b) & d); k = 0x5A827999u; }
            else if (i < 40) { f = b ^ c ^ d; k = 0x6ED9EBA1u; }
            else if (i < 60) { f = (b & c) | (b & d) | (c & d); k = 0x8F1BBCDCu; }
            else { f = b ^ c ^ d; k = 0xCA62C1D6u; }
            uint32_t tmp = ((a << 5) | (a >> 27)) + f + e + k + w[i];
            e = d; d = c; c = (b << 30) | (b >> 2); b = a; a = tmp;
        }
        h0 += a; h1 += b; h2 += c; h3 += d; h4 += e;
    }
    free(msg);
    uint32_t hs[5] = {h0, h1, h2, h3, h4};
    for (int i = 0; i < 5; i++) {
        out[i*4] = (uint8_t)(hs[i] >> 24);
        out[i*4+1] = (uint8_t)(hs[i] >> 16);
        out[i*4+2] = (uint8_t)(hs[i] >> 8);
        out[i*4+3] = (uint8_t)(hs[i]);
    }
}
static void compute_sha256(const uint8_t *data, size_t len, uint8_t out[32]) {
    static const uint32_t K[64] = {
        0x428a2f98u,0x71374491u,0xb5c0fbcfu,0xe9b5dba5u,0x3956c25bu,0x59f111f1u,0x923f82a4u,0xab1c5ed5u,
        0xd807aa98u,0x12835b01u,0x243185beu,0x550c7dc3u,0x72be5d74u,0x80deb1feu,0x9bdc06a7u,0xc19bf174u,
        0xe49b69c1u,0xefbe4786u,0x0fc19dc6u,0x240ca1ccu,0x2de92c6fu,0x4a7484aau,0x5cb0a9dcu,0x76f988dau,
        0x983e5152u,0xa831c66du,0xb00327c8u,0xbf597fc7u,0xc6e00bf3u,0xd5a79147u,0x06ca6351u,0x14292967u,
        0x27b70a85u,0x2e1b2138u,0x4d2c6dfcu,0x53380d13u,0x650a7354u,0x766a0abbu,0x81c2c92eu,0x92722c85u,
        0xa2bfe8a1u,0xa81a664bu,0xc24b8b70u,0xc76c51a3u,0xd192e819u,0xd6990624u,0xf40e3585u,0x106aa070u,
        0x19a4c116u,0x1e376c08u,0x2748774cu,0x34b0bcb5u,0x391c0cb3u,0x4ed8aa4au,0x5b9cca4fu,0x682e6ff3u,
        0x748f82eeu,0x78a5636fu,0x84c87814u,0x8cc70208u,0x90befffau,0xa4506cebu,0xbef9a3f7u,0xc67178f2u
    };
    uint32_t h[8] = {0x6a09e667u,0xbb67ae85u,0x3c6ef372u,0xa54ff53au,0x510e527fu,0x9b05688cu,0x1f83d9abu,0x5be0cd19u};
    size_t nlen = ((len + 8) / 64 + 1) * 64;
    uint8_t *msg = (uint8_t *)calloc(nlen, 1);
    if (!msg) { memset(out, 0, 32); return; }
    if (len) memcpy(msg, data, len);
    msg[len] = 0x80;
    uint64_t bits = (uint64_t)len * 8u;
    for (int i = 0; i < 8; i++) msg[nlen - 8 + i] = (uint8_t)((bits >> (56 - i * 8)) & 0xFFu);
    #define ROR32(x,n) (((x)>>(n))|((x)<<(32-(n))))
    for (size_t off = 0; off < nlen; off += 64) {
        uint32_t w[64];
        for (int i = 0; i < 16; i++)
            w[i] = ((uint32_t)msg[off+i*4]<<24)|((uint32_t)msg[off+i*4+1]<<16)|((uint32_t)msg[off+i*4+2]<<8)|(uint32_t)msg[off+i*4+3];
        for (int i = 16; i < 64; i++) {
            uint32_t s0 = ROR32(w[i-15],7)^ROR32(w[i-15],18)^(w[i-15]>>3);
            uint32_t s1 = ROR32(w[i-2],17)^ROR32(w[i-2],19)^(w[i-2]>>10);
            w[i] = w[i-16] + s0 + w[i-7] + s1;
        }
        uint32_t a=h[0],b=h[1],c=h[2],d=h[3],e=h[4],f=h[5],g=h[6],hh=h[7];
        for (int i = 0; i < 64; i++) {
            uint32_t S1 = ROR32(e,6)^ROR32(e,11)^ROR32(e,25);
            uint32_t ch = (e & f) ^ ((~e) & g);
            uint32_t t1 = hh + S1 + ch + K[i] + w[i];
            uint32_t S0 = ROR32(a,2)^ROR32(a,13)^ROR32(a,22);
            uint32_t maj = (a & b) ^ (a & c) ^ (b & c);
            uint32_t t2 = S0 + maj;
            hh=g; g=f; f=e; e=d+t1; d=c; c=b; b=a; a=t1+t2;
        }
        h[0]+=a; h[1]+=b; h[2]+=c; h[3]+=d; h[4]+=e; h[5]+=f; h[6]+=g; h[7]+=hh;
    }
    #undef ROR32
    free(msg);
    for (int i = 0; i < 8; i++) {
        out[i*4]=(uint8_t)(h[i]>>24); out[i*4+1]=(uint8_t)(h[i]>>16); out[i*4+2]=(uint8_t)(h[i]>>8); out[i*4+3]=(uint8_t)h[i];
    }
}
#endif

static LubeValue fn_sha256_hex(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t n = 0;
    const uint8_t *p = val_bytes_or_str(argv[0], &n);
    if (!p) return lube->new_str(vm, "", 0);
    uint8_t d[32] = {0};
    compute_sha256(p, n, d);
    char hex[65];
    bytes_to_hex(d, 32, hex);
    return lube->new_str(vm, hex, 64);
}

static LubeValue fn_ws_accept_key(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t klen = 0;
    const char *key = lube->str(argv[0], &klen);
    if (!key) return lube->error(vm, "ws_accept_key() expects a str");
    static const char guid[] = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11";
    size_t glen = sizeof(guid) - 1;
    uint8_t *cat = (uint8_t *)malloc(klen + glen);
    if (!cat) return lube->error(vm, "out of memory");
    memcpy(cat, key, klen);
    memcpy(cat + klen, guid, glen);
    uint8_t digest[20] = {0};
    compute_sha1(cat, klen + glen, digest);
    free(cat);
    char b64[64];
    size_t blen = base64_enc(digest, 20, b64);
    return lube->new_str(vm, b64, blen);
}

static LubeValue fn_ws_encode(LubeVM *vm, int argc, const LubeValue *argv) {
    size_t len = 0;
    int opcode = 1;
    const uint8_t *payload = (const uint8_t *)lube->str(argv[0], &len);
    if (!payload) {
        payload = lube->bytes(argv[0], &len);
        opcode = 2;
    }
    if (!payload) return lube->error(vm, "ws_encode() expects str or Bytes");
    if (argc >= 2 && lube->kind(argv[1]) == LUBE_NUMBER) opcode = (int)lube->number(argv[1]);

    size_t hlen = 2;
    if (len >= 126 && len <= 65535) hlen = 4;
    else if (len > 65535) hlen = 10;

    LubeValue out = lube->new_bytes(vm, NULL, hlen + len);
    uint8_t *buf = lube->bytes_buffer(out);
    buf[0] = (uint8_t)(0x80 | (opcode & 0x0F));
    if (len < 126) {
        buf[1] = (uint8_t)len;
    } else if (len <= 65535) {
        buf[1] = 126;
        buf[2] = (uint8_t)((len >> 8) & 0xFF);
        buf[3] = (uint8_t)(len & 0xFF);
    } else {
        buf[1] = 127;
        uint64_t l64 = (uint64_t)len;
        for (int i = 0; i < 8; i++) buf[2 + i] = (uint8_t)((l64 >> (56 - i * 8)) & 0xFF);
    }
    if (len > 0) memcpy(buf + hlen, payload, len);
    return out;
}

static LubeValue fn_ws_decode(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t len = 0;
    const uint8_t *buf = lube->bytes(argv[0], &len);
    if (!buf) return lube->error(vm, "ws_decode() expects Bytes");

    LubeValue frames = lube->new_list(vm);
    size_t pos = 0;
    while (pos + 2 <= len) {
        uint8_t b0 = buf[pos];
        uint8_t b1 = buf[pos + 1];
        int opcode = b0 & 0x0F;
        int masked = (b1 & 0x80) != 0;
        uint64_t plen = (uint64_t)(b1 & 0x7F);
        size_t hlen = 2;
        if (plen == 126) {
            if (pos + 4 > len) break;
            plen = ((uint64_t)buf[pos + 2] << 8) | (uint64_t)buf[pos + 3];
            hlen = 4;
        } else if (plen == 127) {
            if (pos + 10 > len) break;
            plen = 0;
            for (int i = 0; i < 8; i++) plen = (plen << 8) | (uint64_t)buf[pos + 2 + i];
            hlen = 10;
        }
        if (masked) hlen += 4;
        if (plen > 128 * 1024 * 1024) break;
        if (pos + hlen + (size_t)plen > len) break;

        const uint8_t *mask = masked ? (buf + pos + hlen - 4) : NULL;
        const uint8_t *src = buf + pos + hlen;
        LubeValue raw = lube->new_bytes(vm, NULL, (size_t)plen);
        uint8_t *dst = lube->bytes_buffer(raw);
        if (masked) {
            for (size_t i = 0; i < (size_t)plen; i++) dst[i] = src[i] ^ mask[i & 3];
        } else if (plen > 0) {
            memcpy(dst, src, (size_t)plen);
        }

        LubeValue frame = lube->new_object(vm);
        lube->object_set(vm, frame, "opcode", lube->number_value((double)opcode));
        if (opcode == 1) {
            lube->object_set(vm, frame, "text", lube->new_str(vm, (const char *)dst, (size_t)plen));
        } else {
            lube->object_set(vm, frame, "text", lube->new_str(vm, "", 0));
        }
        lube->object_set(vm, frame, "data", raw);
        lube->list_push(frames, frame);

        pos += hlen + (size_t)plen;
    }

    LubeValue res = lube->new_object(vm);
    lube->object_set(vm, res, "frames", frames);
    lube->object_set(vm, res, "consumed", lube->number_value((double)pos));
    return res;
}

static LubeValue fn_mtime_ms(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)vm;
    (void)argc;
    const char *path = lube->str(argv[0], NULL);
    if (!path) return lube->number_value(0);
    struct stat st;
    if (stat(path, &st) != 0) return lube->number_value(0);
#if defined(__APPLE__)
    double ms = (double)st.st_mtimespec.tv_sec * 1000.0 + (double)st.st_mtimespec.tv_nsec / 1e6;
#elif defined(_WIN32)
    double ms = (double)st.st_mtime * 1000.0;
#else
    double ms = (double)st.st_mtim.tv_sec * 1000.0 + (double)st.st_mtim.tv_nsec / 1e6;
#endif
    return lube->number_value(ms);
}

/* =========================================================================
 * 3. Pure C99 PKZIP / OPC (ECMA-376 .docx, .xlsx, .pptx) Reader & Writer
 * ========================================================================= */
static uint8_t *inflate_raw_deflate(const uint8_t *src, size_t src_len, size_t expected_out, size_t *actual_out, int *ok) {
    *ok = 0;
    *actual_out = 0;
    size_t cap = expected_out > 0 ? (expected_out + 64) : (src_len * 4 + 256);
    if (cap < 256) cap = 256;
    uint8_t *dst = (uint8_t *)malloc(cap);
    if (!dst) return NULL;

    z_stream zs;
    memset(&zs, 0, sizeof(zs));
    zs.next_in = (Bytef *)src;
    zs.avail_in = (uInt)src_len;
    if (inflateInit2(&zs, -MAX_WBITS) != Z_OK) {
        free(dst);
        return NULL;
    }

    size_t total = 0;
    int ret = Z_OK;
    while (ret == Z_OK) {
        if (total + 4096 > cap) {
            size_t ncap = cap * 2 + 4096;
            uint8_t *nd = (uint8_t *)realloc(dst, ncap);
            if (!nd) { inflateEnd(&zs); free(dst); return NULL; }
            dst = nd;
            cap = ncap;
        }
        zs.next_out = dst + total;
        zs.avail_out = (uInt)(cap - total - 1);
        ret = inflate(&zs, Z_NO_FLUSH);
        total = zs.total_out;
        if (ret == Z_BUF_ERROR && zs.avail_in == 0) {
            ret = Z_STREAM_END;
            break;
        }
    }
    inflateEnd(&zs);
    if (ret != Z_STREAM_END && ret != Z_OK) {
        free(dst);
        return NULL;
    }
    dst[total] = 0;
    *actual_out = total;
    *ok = 1;
    return dst;
}

static uint8_t *deflate_raw_buf(const uint8_t *src, size_t src_len, size_t *out_len) {
    *out_len = 0;
    z_stream zs;
    memset(&zs, 0, sizeof(zs));
    if (deflateInit2(&zs, Z_DEFAULT_COMPRESSION, Z_DEFLATED, -MAX_WBITS, 8, Z_DEFAULT_STRATEGY) != Z_OK) {
        return NULL;
    }
    uLong bound = deflateBound(&zs, (uLong)src_len);
    uint8_t *dst = (uint8_t *)malloc((size_t)bound + 32);
    if (!dst) {
        deflateEnd(&zs);
        return NULL;
    }
    zs.next_in = (Bytef *)src;
    zs.avail_in = (uInt)src_len;
    zs.next_out = dst;
    zs.avail_out = (uInt)(bound + 32);
    int r = deflate(&zs, Z_FINISH);
    size_t produced = zs.total_out;
    deflateEnd(&zs);
    if (r != Z_STREAM_END) {
        free(dst);
        return NULL;
    }
    *out_len = produced;
    return dst;
}

static int is_ooxml_text_name(const char *name) {
    size_t n = strlen(name);
    if (n >= 4 && strcasecmp(name + n - 4, ".xml") == 0) return 1;
    if (n >= 5 && strcasecmp(name + n - 5, ".rels") == 0) return 1;
    if (n >= 4 && (strcasecmp(name + n - 4, ".txt") == 0 ||
                   strcasecmp(name + n - 4, ".csv") == 0 ||
                   strcasecmp(name + n - 4, ".vml") == 0 ||
                   strcasecmp(name + n - 4, ".svg") == 0)) return 1;
    if (n >= 5 && strcasecmp(name + n - 5, ".json") == 0) return 1;
    return 0;
}

static LubeValue zip_unpack_buffer(LubeVM *vm, const uint8_t *buf, size_t len) {
    if (!buf || len < 22) {
        LubeValue err = lube->new_object(vm);
        lube->object_set(vm, err, "ok", lube->boolean(0));
        lube->object_set(vm, err, "error", lube->new_str(vm, "Buffer too small for ZIP archive", 32));
        return err;
    }

    /* Locate End of Central Directory Record (PK\x05\x06) scanning backwards */
    size_t min_off = (len > 65557) ? (len - 65557) : 0;
    size_t eocd = (size_t)-1;
    for (size_t pos = len - 22;; pos--) {
        if (buf[pos] == 0x50 && buf[pos + 1] == 0x4B && buf[pos + 2] == 0x05 && buf[pos + 3] == 0x06) {
            uint16_t cmt_len = rd_u16le(buf + pos + 20);
            if (pos + 22 + cmt_len <= len) {
                eocd = pos;
                break;
            }
        }
        if (pos == min_off) break;
    }

    if (eocd == (size_t)-1) {
        LubeValue err = lube->new_object(vm);
        lube->object_set(vm, err, "ok", lube->boolean(0));
        lube->object_set(vm, err, "error", lube->new_str(vm, "Invalid ZIP archive (missing EOCD)", 34));
        return err;
    }

    uint16_t cd_count = rd_u16le(buf + eocd + 10);
    uint32_t cd_size = rd_u32le(buf + eocd + 12);
    uint32_t cd_off = rd_u32le(buf + eocd + 16);

    if ((size_t)cd_off + (size_t)cd_size > len) {
        LubeValue err = lube->new_object(vm);
        lube->object_set(vm, err, "ok", lube->boolean(0));
        lube->object_set(vm, err, "error", lube->new_str(vm, "Corrupt ZIP central directory bounds", 36));
        return err;
    }

    LubeValue entries = lube->new_list(vm);
    LubeValue text_map = lube->new_object(vm);
    LubeValue byte_map = lube->new_object(vm);
    LubeValue order = lube->new_list(vm);

    size_t cpos = (size_t)cd_off;
    for (uint16_t idx = 0; idx < cd_count && cpos + 46 <= len; idx++) {
        if (!(buf[cpos] == 0x50 && buf[cpos + 1] == 0x4B && buf[cpos + 2] == 0x01 && buf[cpos + 3] == 0x02)) {
            break;
        }
        uint16_t method = rd_u16le(buf + cpos + 10);
        uint32_t crc = rd_u32le(buf + cpos + 16);
        uint32_t comp_sz = rd_u32le(buf + cpos + 20);
        uint32_t uncomp_sz = rd_u32le(buf + cpos + 24);
        uint16_t fn_len = rd_u16le(buf + cpos + 28);
        uint16_t ex_len = rd_u16le(buf + cpos + 30);
        uint16_t cm_len = rd_u16le(buf + cpos + 32);
        uint32_t lhoff = rd_u32le(buf + cpos + 42);

        if (cpos + 46 + fn_len > len) break;
        char *fname = (char *)malloc((size_t)fn_len + 1);
        if (!fname) break;
        memcpy(fname, buf + cpos + 46, fn_len);
        fname[fn_len] = '\0';
        /* Normalize leading slash if any */
        const char *clean_name = (fname[0] == '/') ? (fname + 1) : fname;

        cpos += 46 + (size_t)fn_len + (size_t)ex_len + (size_t)cm_len;

        /* Skip directory entries */
        if (fn_len == 0 || fname[fn_len - 1] == '/') {
            free(fname);
            continue;
        }

        if ((size_t)lhoff + 30 > len) { free(fname); continue; }
        if (!(buf[lhoff] == 0x50 && buf[lhoff + 1] == 0x4B && buf[lhoff + 2] == 0x03 && buf[lhoff + 3] == 0x04)) {
            free(fname);
            continue;
        }
        uint16_t l_fn = rd_u16le(buf + lhoff + 26);
        uint16_t l_ex = rd_u16le(buf + lhoff + 28);
        size_t data_off = (size_t)lhoff + 30 + (size_t)l_fn + (size_t)l_ex;
        if (data_off + (size_t)comp_sz > len) { free(fname); continue; }

        const uint8_t *comp_ptr = buf + data_off;
        uint8_t *alloc_data = NULL;
        const uint8_t *raw_ptr = NULL;
        size_t raw_len = 0;
        int ok = 0;

        if (method == 0) {
            raw_ptr = comp_ptr;
            raw_len = (size_t)comp_sz;
            ok = 1;
        } else if (method == 8) {
            alloc_data = inflate_raw_deflate(comp_ptr, (size_t)comp_sz, (size_t)uncomp_sz, &raw_len, &ok);
            raw_ptr = alloc_data;
        }

        if (ok && (raw_ptr || raw_len == 0)) {
            static const uint8_t empty_b = 0;
            const uint8_t *safe_p = raw_ptr ? raw_ptr : &empty_b;
            int is_txt = is_ooxml_text_name(clean_name) && is_valid_utf8(safe_p, raw_len);

            /* Strip UTF-8 BOM from XML/text entries so XML parsers see clean '<?xml' or '<' */
            const uint8_t *txt_p = safe_p;
            size_t txt_len = raw_len;
            if (is_txt && txt_len >= 3 && txt_p[0] == 0xEF && txt_p[1] == 0xBB && txt_p[2] == 0xBF) {
                txt_p += 3;
                txt_len -= 3;
            }

            lube->list_push(order, lube->new_str(vm, clean_name, strlen(clean_name)));

            LubeValue bval = lube->new_bytes(vm, safe_p, raw_len);
            lube->object_set(vm, byte_map, clean_name, lube->retain(bval));

            LubeValue ent = lube->new_object(vm);
            lube->object_set(vm, ent, "name", lube->new_str(vm, clean_name, strlen(clean_name)));
            lube->object_set(vm, ent, "size", lube->number_value((double)raw_len));
            lube->object_set(vm, ent, "crc32", lube->number_value((double)crc));
            lube->object_set(vm, ent, "isText", lube->boolean(is_txt));
            lube->object_set(vm, ent, "data", bval);

            if (is_txt) {
                LubeValue sval = lube->new_str(vm, (const char *)txt_p, txt_len);
                lube->object_set(vm, text_map, clean_name, lube->retain(sval));
                lube->object_set(vm, ent, "text", sval);
            } else {
                lube->object_set(vm, ent, "text", lube->new_str(vm, "", 0));
            }
            lube->list_push(entries, ent);
        }

        if (alloc_data) free(alloc_data);
        free(fname);
    }

    LubeValue out = lube->new_object(vm);
    lube->object_set(vm, out, "ok", lube->boolean(1));
    lube->object_set(vm, out, "order", order);
    lube->object_set(vm, out, "entries", entries);
    lube->object_set(vm, out, "textMap", text_map);
    lube->object_set(vm, out, "byteMap", byte_map);
    return out;
}

static LubeValue fn_zip_read(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t blen = 0;
    const uint8_t *bptr = lube->bytes(argv[0], &blen);
    if (bptr) {
        return zip_unpack_buffer(vm, bptr, blen);
    }
    const char *path = lube->str(argv[0], NULL);
    if (!path) return lube->error(vm, "zip_read() expects Bytes or file path str");
    FILE *fp = fopen(path, "rb");
    if (!fp) {
        LubeValue err = lube->new_object(vm);
        lube->object_set(vm, err, "ok", lube->boolean(0));
        lube->object_set(vm, err, "error", lube->new_str(vm, "Cannot open ZIP file", 20));
        return err;
    }
    fseek(fp, 0, SEEK_END);
    long fsz = ftell(fp);
    fseek(fp, 0, SEEK_SET);
    if (fsz < 22) {
        fclose(fp);
        LubeValue err = lube->new_object(vm);
        lube->object_set(vm, err, "ok", lube->boolean(0));
        lube->object_set(vm, err, "error", lube->new_str(vm, "File is smaller than 22-byte ZIP minimum", 40));
        return err;
    }
    uint8_t *data = (uint8_t *)malloc((size_t)fsz);
    if (!data) { fclose(fp); return lube->error(vm, "out of memory"); }
    size_t nread = fread(data, 1, (size_t)fsz, fp);
    fclose(fp);
    LubeValue res = zip_unpack_buffer(vm, data, nread);
    free(data);
    return res;
}

typedef struct {
    char *name;
    uint32_t crc;
    uint32_t comp_sz;
    uint32_t uncomp_sz;
    uint32_t lhoff;
    uint16_t method;
    uint16_t flags;
} ZipCDRec;

static int zip_append_entry(SBuf *archive, ZipCDRec **cds, size_t *cd_cnt, size_t *cd_cap,
                            const char *name, const uint8_t *raw, size_t raw_len) {
    if (!name || !name[0]) return 1;
    while (*name == '/') name++;
    size_t nlen = strlen(name);
    if (nlen == 0 || nlen > 65530) return 0;

    int has_utf8 = 0;
    for (size_t i = 0; i < nlen; i++) {
        if ((unsigned char)name[i] >= 0x80) { has_utf8 = 1; break; }
    }
    uint16_t flags = has_utf8 ? 0x0800u : 0x0000u;

    static const uint8_t empty_b = 0;
    const uint8_t *src = raw ? raw : &empty_b;
    uint32_t crc = (uint32_t)crc32(0L, Z_NULL, 0);
    if (raw_len > 0) crc = (uint32_t)crc32(crc, src, (uInt)raw_len);

    uint16_t method = 0;
    uint8_t *comp_buf = NULL;
    const uint8_t *payload = src;
    size_t comp_len = raw_len;

    if (raw_len > 32) {
        size_t dlen = 0;
        comp_buf = deflate_raw_buf(src, raw_len, &dlen);
        if (comp_buf && dlen < raw_len) {
            method = 8;
            payload = comp_buf;
            comp_len = dlen;
        }
    }

    /* DOS Date/Time: 2026-12-29 12:00:00 -> Date: ((2026-1980)<<9)|(12<<5)|29 = 0x5D9D, Time: (12<<11) = 0x6000 */
    uint16_t dos_time = 0x6000u;
    uint16_t dos_date = 0x5D9Du;
    uint32_t lhoff = (uint32_t)archive->len;

    /* Local File Header (30 bytes + filename) */
    sbuf_put_u32le(archive, 0x04034B50u);
    sbuf_put_u16le(archive, 20u);
    sbuf_put_u16le(archive, flags);
    sbuf_put_u16le(archive, method);
    sbuf_put_u16le(archive, dos_time);
    sbuf_put_u16le(archive, dos_date);
    sbuf_put_u32le(archive, crc);
    sbuf_put_u32le(archive, (uint32_t)comp_len);
    sbuf_put_u32le(archive, (uint32_t)raw_len);
    sbuf_put_u16le(archive, (uint16_t)nlen);
    sbuf_put_u16le(archive, 0u);
    sbuf_append(archive, name, nlen);
    if (comp_len > 0) sbuf_append(archive, payload, comp_len);

    if (comp_buf) free(comp_buf);

    if (*cd_cnt >= *cd_cap) {
        size_t ncap = (*cd_cap == 0) ? 32 : (*cd_cap * 2);
        ZipCDRec *nc = (ZipCDRec *)realloc(*cds, ncap * sizeof(ZipCDRec));
        if (!nc) return 0;
        *cds = nc;
        *cd_cap = ncap;
    }
    ZipCDRec *rec = &(*cds)[(*cd_cnt)++];
    rec->name = strdup(name);
    rec->crc = crc;
    rec->comp_sz = (uint32_t)comp_len;
    rec->uncomp_sz = (uint32_t)raw_len;
    rec->lhoff = lhoff;
    rec->method = method;
    rec->flags = flags;
    return 1;
}

static int zip_build_archive(LubeVM *vm, LubeValue input, SBuf *archive) {
    sbuf_init_cap(archive, 16384);
    ZipCDRec *cds = NULL;
    size_t cd_cnt = 0, cd_cap = 0;

    int k = lube->kind(input);
    if (k == LUBE_LIST) {
        size_t n = lube->list_len(input);
        for (size_t i = 0; i < n; i++) {
            LubeValue it = lube->list_get(input, i);
            if (lube->kind(it) != LUBE_OBJECT) continue;
            LubeValue nv, dv;
            if (!lube->object_get(vm, it, "name", &nv)) continue;
            const char *name = lube->str(nv, NULL);
            if (!name || !name[0]) continue;
            size_t dlen = 0;
            const uint8_t *dptr = NULL;
            if (lube->object_get(vm, it, "data", &dv)) {
                dptr = val_bytes_or_str(dv, &dlen);
            } else if (lube->object_get(vm, it, "text", &dv)) {
                dptr = val_bytes_or_str(dv, &dlen);
            }
            zip_append_entry(archive, &cds, &cd_cnt, &cd_cap, name, dptr, dlen);
        }
    } else if (k == LUBE_OBJECT) {
        LubeValue keys = lube->object_keys(vm, input);
        size_t n = lube->list_len(keys);
        for (size_t i = 0; i < n; i++) {
            const char *name = lube->str(lube->list_get(keys, i), NULL);
            if (!name || !name[0]) continue;
            LubeValue dv;
            if (!lube->object_get(vm, input, name, &dv)) continue;
            size_t dlen = 0;
            const uint8_t *dptr = val_bytes_or_str(dv, &dlen);
            zip_append_entry(archive, &cds, &cd_cnt, &cd_cap, name, dptr, dlen);
        }
        lube->release(keys);
    } else {
        sbuf_free(archive);
        return 0;
    }

    uint32_t cd_off = (uint32_t)archive->len;
    uint16_t dos_time = 0x6000u;
    uint16_t dos_date = 0x5D9Du;

    for (size_t i = 0; i < cd_cnt; i++) {
        ZipCDRec *r = &cds[i];
        size_t nlen = strlen(r->name);
        sbuf_put_u32le(archive, 0x02014B50u);
        sbuf_put_u16le(archive, 20u); /* version made by: 2.0 FAT/NTFS OPC standard */
        sbuf_put_u16le(archive, 20u); /* version needed: 2.0 */
        sbuf_put_u16le(archive, r->flags);
        sbuf_put_u16le(archive, r->method);
        sbuf_put_u16le(archive, dos_time);
        sbuf_put_u16le(archive, dos_date);
        sbuf_put_u32le(archive, r->crc);
        sbuf_put_u32le(archive, r->comp_sz);
        sbuf_put_u32le(archive, r->uncomp_sz);
        sbuf_put_u16le(archive, (uint16_t)nlen);
        sbuf_put_u16le(archive, 0u); /* extra len */
        sbuf_put_u16le(archive, 0u); /* comment len */
        sbuf_put_u16le(archive, 0u); /* disk number */
        sbuf_put_u16le(archive, 0u); /* internal file attrs */
        sbuf_put_u32le(archive, 0u); /* external file attrs */
        sbuf_put_u32le(archive, r->lhoff);
        sbuf_append(archive, r->name, nlen);
        free(r->name);
    }
    free(cds);

    uint32_t cd_size = (uint32_t)archive->len - cd_off;

    /* End of Central Directory Record (22 bytes) */
    sbuf_put_u32le(archive, 0x06054B50u);
    sbuf_put_u16le(archive, 0u);
    sbuf_put_u16le(archive, 0u);
    sbuf_put_u16le(archive, (uint16_t)cd_cnt);
    sbuf_put_u16le(archive, (uint16_t)cd_cnt);
    sbuf_put_u32le(archive, cd_size);
    sbuf_put_u32le(archive, cd_off);
    sbuf_put_u16le(archive, 0u);
    return 1;
}

static LubeValue fn_zip_write(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    SBuf archive;
    if (!zip_build_archive(vm, argv[0], &archive)) {
        return lube->error(vm, "zip_write() expects a List of {name, data} or Object {path: data}");
    }
    LubeValue out = lube->new_bytes(vm, archive.data, archive.len);
    sbuf_free(&archive);
    return out;
}

static LubeValue fn_zip_write_file(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    const char *path = lube->str(argv[0], NULL);
    if (!path || !path[0]) return lube->error(vm, "zip_write_file() expects output path str");
    SBuf archive;
    if (!zip_build_archive(vm, argv[1], &archive)) {
        return lube->error(vm, "zip_write_file() expects entries List or Object as 2nd arg");
    }
    FILE *fp = fopen(path, "wb");
    if (!fp) {
        sbuf_free(&archive);
        return lube->boolean(0);
    }
    size_t nw = fwrite(archive.data, 1, archive.len, fp);
    fclose(fp);
    int ok = (nw == archive.len);
    sbuf_free(&archive);
    return lube->boolean(ok);
}

/* =========================================================================
 * 4. Fast C99 XML DOM Parser & Escaper (100% OOXML Namespace + Entity Ready)
 * ========================================================================= */
static void xml_append_unescaped(SBuf *out, const char *s, size_t len) {
    size_t i = 0;
    while (i < len) {
        if (s[i] != '&') {
            if (s[i] == '\r') {
                sbuf_putc(out, '\n');
                if (i + 1 < len && s[i + 1] == '\n') i += 2;
                else i++;
            } else {
                sbuf_putc(out, s[i++]);
            }
            continue;
        }
        size_t semi = i + 1;
        while (semi < len && semi - i < 16 && s[semi] != ';') semi++;
        if (semi >= len || s[semi] != ';') {
            sbuf_putc(out, s[i++]);
            continue;
        }
        size_t elen = semi - (i + 1);
        const char *ent = s + i + 1;
        if (elen == 3 && memcmp(ent, "amp", 3) == 0) sbuf_putc(out, '&');
        else if (elen == 2 && memcmp(ent, "lt", 2) == 0) sbuf_putc(out, '<');
        else if (elen == 2 && memcmp(ent, "gt", 2) == 0) sbuf_putc(out, '>');
        else if (elen == 4 && memcmp(ent, "quot", 4) == 0) sbuf_putc(out, '"');
        else if (elen == 4 && memcmp(ent, "apos", 4) == 0) sbuf_putc(out, '\'');
        else if (elen == 4 && memcmp(ent, "nbsp", 4) == 0) sbuf_put_utf8(out, 0x00A0u);
        else if (elen >= 2 && ent[0] == '#') {
            uint32_t cp = 0;
            if (ent[1] == 'x' || ent[1] == 'X') {
                for (size_t k = 2; k < elen; k++) {
                    char c = ent[k];
                    uint32_t d = (c >= '0' && c <= '9') ? (uint32_t)(c - '0') :
                                 (c >= 'a' && c <= 'f') ? (uint32_t)(10 + c - 'a') :
                                 (c >= 'A' && c <= 'F') ? (uint32_t)(10 + c - 'A') : 0;
                    cp = (cp << 4) | d;
                }
            } else {
                for (size_t k = 1; k < elen; k++) {
                    if (ent[k] >= '0' && ent[k] <= '9') cp = cp * 10u + (uint32_t)(ent[k] - '0');
                }
            }
            if (cp > 0) sbuf_put_utf8(out, cp);
        } else {
            sbuf_append(out, s + i, semi - i + 1);
        }
        i = semi + 1;
    }
}

typedef struct {
    LubeVM *vm;
    const char *s;
    size_t len;
    size_t pos;
    int depth;
} XParser;

static int xp_is_name_ch(char c) {
    return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') ||
           (c >= '0' && c <= '9') || c == '_' || c == '-' || c == ':' || c == '.' || (unsigned char)c >= 0x80;
}

static void xp_skip_ws(XParser *p) {
    while (p->pos < p->len) {
        char c = p->s[p->pos];
        if (c == ' ' || c == '\t' || c == '\r' || c == '\n') p->pos++;
        else break;
    }
}

static const char *local_part_of(const char *qname, size_t qlen, size_t *out_len) {
    for (size_t i = 0; i < qlen; i++) {
        if (qname[i] == ':') {
            *out_len = qlen - i - 1;
            return qname + i + 1;
        }
    }
    *out_len = qlen;
    return qname;
}

static LubeValue xp_parse_element(XParser *p);

static void xp_skip_special(XParser *p) {
    while (p->pos + 1 < p->len && p->s[p->pos] == '<') {
        char n1 = p->s[p->pos + 1];
        if (n1 == '?') {
            p->pos += 2;
            while (p->pos + 1 < p->len && !(p->s[p->pos] == '?' && p->s[p->pos + 1] == '>')) p->pos++;
            if (p->pos + 1 < p->len) p->pos += 2; else p->pos = p->len;
            xp_skip_ws(p);
        } else if (n1 == '!' && p->pos + 3 < p->len && p->s[p->pos + 2] == '-' && p->s[p->pos + 3] == '-') {
            p->pos += 4;
            while (p->pos + 2 < p->len && !(p->s[p->pos] == '-' && p->s[p->pos + 1] == '-' && p->s[p->pos + 2] == '>')) p->pos++;
            if (p->pos + 2 < p->len) p->pos += 3; else p->pos = p->len;
            xp_skip_ws(p);
        } else if (n1 == '!' && p->pos + 9 <= p->len && memcmp(p->s + p->pos, "<!DOCTYPE", 9) == 0) {
            p->pos += 9;
            int brk = 0;
            while (p->pos < p->len) {
                if (p->s[p->pos] == '[') brk++;
                else if (p->s[p->pos] == ']') brk--;
                else if (p->s[p->pos] == '>' && brk <= 0) { p->pos++; break; }
                p->pos++;
            }
            xp_skip_ws(p);
        } else {
            break;
        }
    }
}

static LubeValue xp_parse_element(XParser *p) {
    if (p->depth > 256 || p->pos >= p->len || p->s[p->pos] != '<') return lube->new_object(p->vm);
    p->depth++;
    p->pos++; /* '<' */

    size_t t0 = p->pos;
    while (p->pos < p->len && xp_is_name_ch(p->s[p->pos])) p->pos++;
    size_t tlen = p->pos - t0;
    const char *tptr = p->s + t0;
    size_t loc_len = 0;
    const char *loc_ptr = local_part_of(tptr, tlen, &loc_len);

    LubeValue node = lube->new_object(p->vm);
    LubeValue attrs = lube->new_object(p->vm);
    LubeValue children = lube->new_list(p->vm);
    int preserve_space = 0;

    /* Parse attributes */
    for (;;) {
        xp_skip_ws(p);
        if (p->pos >= p->len) break;
        if (p->s[p->pos] == '/' || p->s[p->pos] == '>') break;

        size_t a0 = p->pos;
        while (p->pos < p->len && xp_is_name_ch(p->s[p->pos])) p->pos++;
        size_t alen = p->pos - a0;
        if (alen == 0) { p->pos++; continue; }

        xp_skip_ws(p);
        SBuf aval;
        sbuf_init(&aval);
        if (p->pos < p->len && p->s[p->pos] == '=') {
            p->pos++;
            xp_skip_ws(p);
            if (p->pos < p->len && (p->s[p->pos] == '"' || p->s[p->pos] == '\'')) {
                char q = p->s[p->pos++];
                size_t v0 = p->pos;
                while (p->pos < p->len && p->s[p->pos] != q) p->pos++;
                xml_append_unescaped(&aval, p->s + v0, p->pos - v0);
                if (p->pos < p->len && p->s[p->pos] == q) p->pos++;
            } else {
                size_t v0 = p->pos;
                while (p->pos < p->len && !isspace((unsigned char)p->s[p->pos]) && p->s[p->pos] != '>' && p->s[p->pos] != '/') p->pos++;
                xml_append_unescaped(&aval, p->s + v0, p->pos - v0);
            }
        }

        char *ak = (char *)malloc(alen + 1);
        if (ak) {
            memcpy(ak, p->s + a0, alen);
            ak[alen] = '\0';
            if (strcmp(ak, "xml:space") == 0 && aval.data && strcmp(aval.data, "preserve") == 0) {
                preserve_space = 1;
            }
            LubeValue sv = lube->new_str(p->vm, aval.data ? aval.data : "", aval.len);
            lube->object_set(p->vm, attrs, ak, lube->retain(sv));
            /* Also set stripped local attribute key (e.g. w:val -> val, r:id -> id) if not colliding with xmlns */
            if (strncmp(ak, "xmlns:", 6) != 0) {
                size_t lak_len = 0;
                const char *lak = local_part_of(ak, alen, &lak_len);
                if (lak != ak && lak_len > 0) {
                    LubeValue existing;
                    if (!lube->object_get(p->vm, attrs, lak, &existing)) {
                        lube->object_set(p->vm, attrs, lak, lube->retain(sv));
                    }
                }
            }
            lube->release(sv);
            free(ak);
        }
        sbuf_free(&aval);
    }

    int self_closing = 0;
    if (p->pos < p->len && p->s[p->pos] == '/') {
        self_closing = 1;
        p->pos++;
    }
    if (p->pos < p->len && p->s[p->pos] == '>') p->pos++;

    SBuf full_text;
    sbuf_init(&full_text);

    if (!self_closing) {
        while (p->pos < p->len) {
            if (p->s[p->pos] == '<') {
                if (p->pos + 1 < p->len && p->s[p->pos + 1] == '/') {
                    /* Closing tag */
                    p->pos += 2;
                    while (p->pos < p->len && p->s[p->pos] != '>') p->pos++;
                    if (p->pos < p->len) p->pos++;
                    break;
                } else if (p->pos + 9 <= p->len && memcmp(p->s + p->pos, "<![CDATA[", 9) == 0) {
                    p->pos += 9;
                    size_t c0 = p->pos;
                    while (p->pos + 2 < p->len && !(p->s[p->pos] == ']' && p->s[p->pos + 1] == ']' && p->s[p->pos + 2] == '>')) p->pos++;
                    size_t clen = p->pos - c0;
                    sbuf_append(&full_text, p->s + c0, clen);
                    LubeValue tn = lube->new_object(p->vm);
                    lube->object_set(p->vm, tn, "tag", lube->new_str(p->vm, "#text", 5));
                    lube->object_set(p->vm, tn, "local", lube->new_str(p->vm, "#text", 5));
                    lube->object_set(p->vm, tn, "text", lube->new_str(p->vm, p->s + c0, clen));
                    lube->list_push(children, tn);
                    if (p->pos + 2 < p->len) p->pos += 3; else p->pos = p->len;
                } else if (p->pos + 3 < p->len && p->s[p->pos + 1] == '!' && p->s[p->pos + 2] == '-' && p->s[p->pos + 3] == '-') {
                    p->pos += 4;
                    while (p->pos + 2 < p->len && !(p->s[p->pos] == '-' && p->s[p->pos + 1] == '-' && p->s[p->pos + 2] == '>')) p->pos++;
                    if (p->pos + 2 < p->len) p->pos += 3; else p->pos = p->len;
                } else if (p->pos + 1 < p->len && p->s[p->pos + 1] == '?') {
                    p->pos += 2;
                    while (p->pos + 1 < p->len && !(p->s[p->pos] == '?' && p->s[p->pos + 1] == '>')) p->pos++;
                    if (p->pos + 1 < p->len) p->pos += 2; else p->pos = p->len;
                } else {
                    LubeValue child = xp_parse_element(p);
                    LubeValue ctxt;
                    if (lube->object_get(p->vm, child, "text", &ctxt)) {
                        size_t ctl = 0;
                        const char *cts = lube->str(ctxt, &ctl);
                        if (cts && ctl > 0) sbuf_append(&full_text, cts, ctl);
                    }
                    lube->list_push(children, child);
                }
            } else {
                size_t tx0 = p->pos;
                while (p->pos < p->len && p->s[p->pos] != '<') p->pos++;
                size_t txlen = p->pos - tx0;
                int all_ws = 1;
                for (size_t k = 0; k < txlen; k++) {
                    char ch = p->s[tx0 + k];
                    if (!(ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n')) { all_ws = 0; break; }
                }
                /* Keep whitespace if xml:space="preserve" or if this leaf element has only whitespace (e.g. <w:t> </w:t>) */
                int is_leaf_ws = all_ws && (p->pos + 1 < p->len && p->s[p->pos] == '<' && p->s[p->pos + 1] == '/') &&
                                 lube->list_len(children) == 0 &&
                                 (loc_len == 1 && (loc_ptr[0] == 't' || loc_ptr[0] == 'v'));
                if (!all_ws || preserve_space || is_leaf_ws) {
                    SBuf unesc;
                    sbuf_init(&unesc);
                    xml_append_unescaped(&unesc, p->s + tx0, txlen);
                    sbuf_append(&full_text, unesc.data, unesc.len);
                    LubeValue tn = lube->new_object(p->vm);
                    lube->object_set(p->vm, tn, "tag", lube->new_str(p->vm, "#text", 5));
                    lube->object_set(p->vm, tn, "local", lube->new_str(p->vm, "#text", 5));
                    lube->object_set(p->vm, tn, "text", lube->new_str(p->vm, unesc.data ? unesc.data : "", unesc.len));
                    lube->list_push(children, tn);
                    sbuf_free(&unesc);
                }
            }
        }
    }

    lube->object_set(p->vm, node, "tag", lube->new_str(p->vm, tptr, tlen));
    lube->object_set(p->vm, node, "local", lube->new_str(p->vm, loc_ptr, loc_len));
    lube->object_set(p->vm, node, "attrs", attrs);
    lube->object_set(p->vm, node, "children", children);
    lube->object_set(p->vm, node, "text", lube->new_str(p->vm, full_text.data ? full_text.data : "", full_text.len));
    sbuf_free(&full_text);
    p->depth--;
    return node;
}

static LubeValue fn_xml_parse(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t len = 0;
    const char *s = lube->str(argv[0], &len);
    if (!s) {
        const uint8_t *b = lube->bytes(argv[0], &len);
        s = (const char *)b;
    }
    if (!s || len == 0) return lube->new_object(vm);
    if (len >= 3 && (unsigned char)s[0] == 0xEF && (unsigned char)s[1] == 0xBB && (unsigned char)s[2] == 0xBF) {
        s += 3;
        len -= 3;
    }
    XParser p = { vm, s, len, 0, 0 };
    xp_skip_ws(&p);
    xp_skip_special(&p);
    while (p.pos < p.len && p.s[p.pos] != '<') p.pos++;
    xp_skip_special(&p);
    if (p.pos >= p.len || p.s[p.pos] != '<') return lube->new_object(vm);
    return xp_parse_element(&p);
}

static LubeValue fn_xml_escape(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    size_t len = 0;
    const char *s = lube->str(argv[0], &len);
    if (!s) return lube->new_str(vm, "", 0);
    SBuf b;
    sbuf_init_cap(&b, len + 32);
    for (size_t i = 0; i < len; i++) {
        unsigned char c = (unsigned char)s[i];
        switch (c) {
        case '&': sbuf_puts(&b, "&amp;"); break;
        case '<': sbuf_puts(&b, "&lt;"); break;
        case '>': sbuf_puts(&b, "&gt;"); break;
        case '"': sbuf_puts(&b, "&quot;"); break;
        case '\'': sbuf_puts(&b, "&apos;"); break;
        default:
            if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') {
                /* Omit illegal XML 1.0 control characters */
            } else {
                sbuf_putc(&b, (char)c);
            }
            break;
        }
    }
    LubeValue out = lube->new_str(vm, b.data ? b.data : "", b.len);
    sbuf_free(&b);
    return out;
}

/* =========================================================================
 * 5. Fast JSON & JSONC Parser and Serializer
 * ========================================================================= */
typedef struct {
    LubeVM *vm;
    const char *s;
    size_t len;
    size_t pos;
    int depth;
    const char *err;
} JParser;

static int jnull_describe(const void *data, char *buf, size_t size) {
    (void)data;
    return snprintf(buf, size, "JsonNull");
}

static LubeValue fn_json_null(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc; (void)argv;
    void *d = NULL;
    return lube->new_foreign(vm, jnull_type, &d);
}

static void jp_skip_ws(JParser *p) {
    while (p->pos < p->len) {
        char c = p->s[p->pos];
        if (c == ' ' || c == '\t' || c == '\r' || c == '\n') {
            p->pos++;
        } else if (c == '/' && p->pos + 1 < p->len && p->s[p->pos + 1] == '/') {
            p->pos += 2;
            while (p->pos < p->len && p->s[p->pos] != '\n') p->pos++;
        } else if (c == '/' && p->pos + 1 < p->len && p->s[p->pos + 1] == '*') {
            p->pos += 2;
            while (p->pos + 1 < p->len && !(p->s[p->pos] == '*' && p->s[p->pos + 1] == '/')) p->pos++;
            if (p->pos + 1 < p->len) p->pos += 2; else p->pos = p->len;
        } else if ((unsigned char)c == 0xEF && p->pos + 2 < p->len &&
                   (unsigned char)p->s[p->pos + 1] == 0xBB && (unsigned char)p->s[p->pos + 2] == 0xBF) {
            p->pos += 3;
        } else {
            break;
        }
    }
}

static int hex_val(char c) {
    if (c >= '0' && c <= '9') return c - '0';
    if (c >= 'a' && c <= 'f') return 10 + (c - 'a');
    if (c >= 'A' && c <= 'F') return 10 + (c - 'A');
    return -1;
}

static char *jp_parse_raw_str(JParser *p, size_t *out_len) {
    if (p->pos >= p->len || p->s[p->pos] != '"') {
        p->err = "expected '\"'";
        return NULL;
    }
    p->pos++;
    SBuf b;
    sbuf_init(&b);
    while (p->pos < p->len) {
        char c = p->s[p->pos++];
        if (c == '"') {
            *out_len = b.len;
            return b.data;
        }
        if (c == '\\') {
            if (p->pos >= p->len) { sbuf_free(&b); p->err = "unterminated escape"; return NULL; }
            char e = p->s[p->pos++];
            switch (e) {
            case '"': sbuf_putc(&b, '"'); break;
            case '\\': sbuf_putc(&b, '\\'); break;
            case '/': sbuf_putc(&b, '/'); break;
            case 'b': sbuf_putc(&b, '\b'); break;
            case 'f': sbuf_putc(&b, '\f'); break;
            case 'n': sbuf_putc(&b, '\n'); break;
            case 'r': sbuf_putc(&b, '\r'); break;
            case 't': sbuf_putc(&b, '\t'); break;
            case 'u': {
                if (p->pos + 4 > p->len) { sbuf_free(&b); p->err = "invalid \\u escape"; return NULL; }
                int h0 = hex_val(p->s[p->pos]), h1 = hex_val(p->s[p->pos + 1]),
                    h2 = hex_val(p->s[p->pos + 2]), h3 = hex_val(p->s[p->pos + 3]);
                if (h0 < 0 || h1 < 0 || h2 < 0 || h3 < 0) { sbuf_free(&b); p->err = "invalid hex"; return NULL; }
                p->pos += 4;
                uint32_t cp = (uint32_t)((h0 << 12) | (h1 << 8) | (h2 << 4) | h3);
                if (cp >= 0xD800 && cp <= 0xDBFF && p->pos + 6 <= p->len &&
                    p->s[p->pos] == '\\' && p->s[p->pos + 1] == 'u') {
                    int l0 = hex_val(p->s[p->pos + 2]), l1 = hex_val(p->s[p->pos + 3]),
                        l2 = hex_val(p->s[p->pos + 4]), l3 = hex_val(p->s[p->pos + 5]);
                    if (l0 >= 0 && l1 >= 0 && l2 >= 0 && l3 >= 0) {
                        uint32_t low = (uint32_t)((l0 << 12) | (l1 << 8) | (l2 << 4) | l3);
                        if (low >= 0xDC00 && low <= 0xDFFF) {
                            cp = 0x10000u + (((cp - 0xD800u) << 10) | (low - 0xDC00u));
                            p->pos += 6;
                        }
                    }
                }
                sbuf_put_utf8(&b, cp);
                break;
            }
            default: sbuf_putc(&b, e); break;
            }
        } else {
            sbuf_putc(&b, c);
        }
    }
    sbuf_free(&b);
    p->err = "unterminated string";
    return NULL;
}

static LubeValue jp_parse_val(JParser *p) {
    if (++p->depth > 512) { p->err = "JSON nested too deeply"; return lube->boolean(0); }
    jp_skip_ws(p);
    if (p->pos >= p->len) { p->err = "unexpected end of JSON"; p->depth--; return lube->boolean(0); }
    char c = p->s[p->pos];
    LubeValue out = lube->boolean(0);

    if (c == '"') {
        size_t slen = 0;
        char *raw = jp_parse_raw_str(p, &slen);
        if (raw) { out = lube->new_str(p->vm, raw, slen); free(raw); }
    } else if (c == '{') {
        p->pos++;
        out = lube->new_object(p->vm);
        for (;;) {
            jp_skip_ws(p);
            if (p->pos < p->len && p->s[p->pos] == '}') { p->pos++; break; }
            size_t klen = 0;
            char *key = jp_parse_raw_str(p, &klen);
            if (!key) { lube->release(out); p->depth--; return lube->boolean(0); }
            jp_skip_ws(p);
            if (p->pos >= p->len || p->s[p->pos] != ':') {
                free(key); lube->release(out); p->err = "expected ':'"; p->depth--; return lube->boolean(0);
            }
            p->pos++;
            LubeValue val = jp_parse_val(p);
            if (p->err) { free(key); lube->release(out); p->depth--; return lube->boolean(0); }
            lube->object_set(p->vm, out, key, val);
            free(key);
            jp_skip_ws(p);
            if (p->pos < p->len && p->s[p->pos] == ',') { p->pos++; continue; }
            if (p->pos < p->len && p->s[p->pos] == '}') { p->pos++; break; }
            lube->release(out); p->err = "expected ',' or '}'"; p->depth--; return lube->boolean(0);
        }
    } else if (c == '[') {
        p->pos++;
        out = lube->new_list(p->vm);
        for (;;) {
            jp_skip_ws(p);
            if (p->pos < p->len && p->s[p->pos] == ']') { p->pos++; break; }
            LubeValue item = jp_parse_val(p);
            if (p->err) { lube->release(out); p->depth--; return lube->boolean(0); }
            lube->list_push(out, item);
            jp_skip_ws(p);
            if (p->pos < p->len && p->s[p->pos] == ',') { p->pos++; continue; }
            if (p->pos < p->len && p->s[p->pos] == ']') { p->pos++; break; }
            lube->release(out); p->err = "expected ',' or ']'"; p->depth--; return lube->boolean(0);
        }
    } else if (c == 't' && p->pos + 4 <= p->len && memcmp(p->s + p->pos, "true", 4) == 0) {
        p->pos += 4; out = lube->boolean(1);
    } else if (c == 'f' && p->pos + 5 <= p->len && memcmp(p->s + p->pos, "false", 5) == 0) {
        p->pos += 5; out = lube->boolean(0);
    } else if (c == 'n' && p->pos + 4 <= p->len && memcmp(p->s + p->pos, "null", 4) == 0) {
        p->pos += 4; out = lube->boolean(0);
    } else if (c == '-' || (c >= '0' && c <= '9')) {
        char *endp = NULL;
        double d = strtod(p->s + p->pos, &endp);
        if (!endp || endp == p->s + p->pos) p->err = "invalid number";
        else { p->pos = (size_t)(endp - p->s); out = lube->number_value(d); }
    } else {
        p->err = "unexpected character in JSON";
    }
    p->depth--;
    return out;
}

static LubeValue parse_json_cstr(LubeVM *vm, const char *s, size_t len, int has_fb, LubeValue fb) {
    JParser p = { vm, s, len, 0, 0, NULL };
    jp_skip_ws(&p);
    if (p.pos >= p.len) {
        if (has_fb) return lube->retain(fb);
        return lube->new_object(vm);
    }
    LubeValue v = jp_parse_val(&p);
    if (p.err) {
        if (has_fb) return lube->retain(fb);
        return lube->error(vm, "json_parse(): %s at offset %zu", p.err, p.pos);
    }
    return v;
}

static LubeValue fn_json_parse(LubeVM *vm, int argc, const LubeValue *argv) {
    size_t len = 0;
    const char *s = lube->str(argv[0], &len);
    if (!s) return lube->error(vm, "json_parse() expects a str");
    return parse_json_cstr(vm, s, len, argc >= 2, argc >= 2 ? argv[1] : lube->boolean(0));
}

static void json_escape_str(SBuf *b, const char *s, size_t len) {
    sbuf_putc(b, '"');
    for (size_t i = 0; i < len; i++) {
        unsigned char c = (unsigned char)s[i];
        switch (c) {
        case '"': sbuf_puts(b, "\\\""); break;
        case '\\': sbuf_puts(b, "\\\\"); break;
        case '\b': sbuf_puts(b, "\\b"); break;
        case '\f': sbuf_puts(b, "\\f"); break;
        case '\n': sbuf_puts(b, "\\n"); break;
        case '\r': sbuf_puts(b, "\\r"); break;
        case '\t': sbuf_puts(b, "\\t"); break;
        default:
            if (c < 0x20) {
                char tmp[8];
                snprintf(tmp, sizeof(tmp), "\\u%04x", (unsigned)c);
                sbuf_puts(b, tmp);
            } else {
                sbuf_putc(b, (char)c);
            }
            break;
        }
    }
    sbuf_putc(b, '"');
}

static void json_write_val(LubeVM *vm, SBuf *b, LubeValue v, int pretty, int indent) {
    int k = lube->kind(v);
    if (k == LUBE_FOREIGN && lube->foreign(v, jnull_type) != NULL) {
        sbuf_puts(b, "null");
        return;
    }
    switch (k) {
    case LUBE_NOTHING:
        sbuf_puts(b, "null");
        break;
    case LUBE_BOOL:
        sbuf_puts(b, lube->truthy(v) ? "true" : "false");
        break;
    case LUBE_NUMBER: {
        double d = lube->number(v);
        if (!isfinite(d)) {
            sbuf_puts(b, "null");
        } else {
            char nbuf[64];
            lube->format_number(d, nbuf, sizeof(nbuf));
            sbuf_puts(b, nbuf);
        }
        break;
    }
    case LUBE_STR: {
        size_t slen = 0;
        const char *s = lube->str(v, &slen);
        json_escape_str(b, s ? s : "", slen);
        break;
    }
    case LUBE_BYTES: {
        size_t blen = 0;
        const uint8_t *bp = lube->bytes(v, &blen);
        char *b64 = (char *)malloc(((blen + 2) / 3) * 4 + 4);
        if (b64) {
            size_t el = base64_enc(bp ? bp : (const uint8_t *)"", blen, b64);
            json_escape_str(b, b64, el);
            free(b64);
        } else {
            sbuf_puts(b, "\"\"");
        }
        break;
    }
    case LUBE_LIST: {
        size_t n = lube->list_len(v);
        if (n == 0) { sbuf_puts(b, "[]"); break; }
        sbuf_putc(b, '[');
        for (size_t i = 0; i < n; i++) {
            if (i > 0) sbuf_putc(b, ',');
            if (pretty) {
                sbuf_putc(b, '\n');
                for (int sp = 0; sp < (indent + 1) * 2; sp++) sbuf_putc(b, ' ');
            }
            json_write_val(vm, b, lube->list_get(v, i), pretty, indent + 1);
        }
        if (pretty) {
            sbuf_putc(b, '\n');
            for (int sp = 0; sp < indent * 2; sp++) sbuf_putc(b, ' ');
        }
        sbuf_putc(b, ']');
        break;
    }
    case LUBE_OBJECT: {
        LubeValue keys = lube->object_keys(vm, v);
        size_t n = lube->list_len(keys);
        if (n == 0) { lube->release(keys); sbuf_puts(b, "{}"); break; }
        sbuf_putc(b, '{');
        size_t emitted = 0;
        for (size_t i = 0; i < n; i++) {
            LubeValue kv = lube->list_get(keys, i);
            size_t klen = 0;
            const char *ks = lube->str(kv, &klen);
            if (!ks) continue;
            LubeValue child;
            if (!lube->object_get(vm, v, ks, &child)) continue;
            if (emitted > 0) sbuf_putc(b, ',');
            if (pretty) {
                sbuf_putc(b, '\n');
                for (int sp = 0; sp < (indent + 1) * 2; sp++) sbuf_putc(b, ' ');
            }
            json_escape_str(b, ks, klen);
            sbuf_putc(b, ':');
            if (pretty) sbuf_putc(b, ' ');
            json_write_val(vm, b, child, pretty, indent + 1);
            emitted++;
        }
        lube->release(keys);
        if (pretty && emitted > 0) {
            sbuf_putc(b, '\n');
            for (int sp = 0; sp < indent * 2; sp++) sbuf_putc(b, ' ');
        }
        sbuf_putc(b, '}');
        break;
    }
    default:
        sbuf_puts(b, "null");
        break;
    }
}

static LubeValue fn_json_stringify(LubeVM *vm, int argc, const LubeValue *argv) {
    int pretty = (argc >= 2 && lube->truthy(argv[1])) ? 1 : 0;
    SBuf b;
    sbuf_init(&b);
    json_write_val(vm, &b, argv[0], pretty, 0);
    LubeValue res = lube->new_str(vm, b.data ? b.data : "null", b.len);
    sbuf_free(&b);
    return res;
}

/* =========================================================================
 * 6. Native Office Scripts / VBA Macro Sandbox (JavaScriptCore.framework)
 * ========================================================================= */
static LubeValue fn_script_run(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    const char *script = lube->str(argv[0], NULL);
    if (!script) return lube->error(vm, "script_run() expects script str");

    SBuf ctx_json;
    sbuf_init(&ctx_json);
    if (argc >= 2) json_write_val(vm, &ctx_json, argv[1], 0, 0);
    else sbuf_puts(&ctx_json, "{}");

    static const char *prelude =
        "var __logs = [];\n"
        "var console = {\n"
        "  log: function(){ var a=[]; for(var i=0;i<arguments.length;i++) a.push(typeof arguments[i]==='object'?JSON.stringify(arguments[i]):String(arguments[i])); __logs.push(a.join(' ')); },\n"
        "  warn: function(){ console.log.apply(console, arguments); },\n"
        "  error: function(){ console.log.apply(console, arguments); }\n"
        "};\n"
        "function __makeWorkbook(state) {\n"
        "  state.sheets = state.sheets || [{name:'Sheet1', cells:{}}];\n"
        "  function wrapSheet(sh) {\n"
        "    sh.cells = sh.cells || {};\n"
        "    return {\n"
        "      getName: function(){ return sh.name; },\n"
        "      setName: function(n){ sh.name = String(n); },\n"
        "      getCell: function(r,c){\n"
        "        var col = ''; var cc = c + 1; while(cc > 0){ var m = (cc-1)%26; col = String.fromCharCode(65+m)+col; cc = Math.floor((cc-1)/26); }\n"
        "        var ref = col + (r + 1);\n"
        "        return this.getRange(ref);\n"
        "      },\n"
        "      getRange: function(addr){\n"
        "        var key = String(addr).toUpperCase().trim();\n"
        "        return {\n"
        "          getValue: function(){ return sh.cells[key] ? sh.cells[key].v : ''; },\n"
        "          setValue: function(val){\n"
        "            sh.cells[key] = sh.cells[key] || {};\n"
        "            if (typeof val === 'string' && val.charAt(0) === '=') { sh.cells[key].f = val; sh.cells[key].v = val; }\n"
        "            else { delete sh.cells[key].f; sh.cells[key].v = val; }\n"
        "          },\n"
        "          setFormula: function(f){ sh.cells[key] = sh.cells[key] || {}; sh.cells[key].f = String(f); sh.cells[key].v = String(f); },\n"
        "          setFill: function(hex){ sh.cells[key] = sh.cells[key] || {}; sh.cells[key].bg = String(hex); },\n"
        "          setBold: function(b){ sh.cells[key] = sh.cells[key] || {}; sh.cells[key].b = !!b; }\n"
        "        };\n"
        "      }\n"
        "    };\n"
        "  }\n"
        "  return {\n"
        "    getActiveWorksheet: function(){ return wrapSheet(state.sheets[state.activeSheet || 0] || state.sheets[0]); },\n"
        "    getWorksheet: function(name){ for(var i=0;i<state.sheets.length;i++) if(state.sheets[i].name===name) return wrapSheet(state.sheets[i]); return null; },\n"
        "    addWorksheet: function(name){ var ns={name:name||('Sheet'+(state.sheets.length+1)), cells:{}}; state.sheets.push(ns); return wrapSheet(ns); },\n"
        "    Range: function(addr){ return this.getActiveWorksheet().getRange(addr); }\n"
        "  };\n"
        "}\n";

    SBuf full_js;
    sbuf_init_cap(&full_js, strlen(prelude) + ctx_json.len + strlen(script) + 512);
    sbuf_puts(&full_js, "(function(){\n");
    sbuf_puts(&full_js, prelude);
    sbuf_puts(&full_js, "var __state = ");
    sbuf_append(&full_js, ctx_json.data, ctx_json.len);
    sbuf_puts(&full_js, ";\nvar workbook = __makeWorkbook(__state);\nvar Range = function(a){ return workbook.Range(a); };\n");
    sbuf_puts(&full_js, "try {\n");
    sbuf_puts(&full_js, script);
    sbuf_puts(&full_js, "\nif (typeof main === 'function') { main(workbook, __state); }\n");
    sbuf_puts(&full_js, "return JSON.stringify({ok:true, logs:__logs, state:__state});\n");
    sbuf_puts(&full_js, "} catch(e) { return JSON.stringify({ok:false, error:String(e && e.message ? e.message : e), logs:__logs, state:__state}); }\n})()");
    sbuf_free(&ctx_json);

#if defined(__APPLE__)
    JSGlobalContextRef jctx = JSGlobalContextCreate(NULL);
    JSStringRef jsrc = JSStringCreateWithUTF8CString(full_js.data);
    sbuf_free(&full_js);

    JSValueRef jexc = NULL;
    JSValueRef jres = JSEvaluateScript(jctx, jsrc, NULL, NULL, 1, &jexc);
    JSStringRelease(jsrc);

    LubeValue out;
    if (jexc || !jres) {
        out = lube->new_object(vm);
        lube->object_set(vm, out, "ok", lube->boolean(0));
        lube->object_set(vm, out, "error", lube->new_str(vm, "Script syntax or runtime exception", 34));
    } else {
        JSStringRef rstr = JSValueToStringCopy(jctx, jres, NULL);
        size_t max_sz = JSStringGetMaximumUTF8CStringSize(rstr);
        char *rbuf = (char *)malloc(max_sz + 1);
        size_t actual = rbuf ? JSStringGetUTF8CString(rstr, rbuf, max_sz + 1) : 0;
        JSStringRelease(rstr);
        if (rbuf && actual > 0) {
            out = parse_json_cstr(vm, rbuf, actual - 1, 1, lube->new_object(vm));
        } else {
            out = lube->new_object(vm);
            lube->object_set(vm, out, "ok", lube->boolean(0));
        }
        free(rbuf);
    }
    JSGlobalContextRelease(jctx);
    return out;
#else
    char tmp_js[512];
#ifdef _WIN32
    const char *td = getenv("TEMP");
    snprintf(tmp_js, sizeof(tmp_js), "%s\\loffice_js_%d.js", td ? td : ".", (int)GetCurrentProcessId());
#else
    snprintf(tmp_js, sizeof(tmp_js), "/tmp/loffice_js_%d.js", (int)getpid());
#endif
    FILE *fp = fopen(tmp_js, "wb");
    if (!fp) {
        sbuf_free(&full_js);
        LubeValue err = lube->new_object(vm);
        lube->object_set(vm, err, "ok", lube->boolean(0));
        return err;
    }
    fputs("process.stdout.write(", fp);
    fwrite(full_js.data, 1, full_js.len, fp);
    fputs(");\n", fp);
    fclose(fp);
    sbuf_free(&full_js);

    char cmd[768];
#ifdef _WIN32
    if (_access("C:\\Program Files\\nodejs\\node.exe", 0) == 0) {
        snprintf(cmd, sizeof(cmd), "\"\"C:\\Program Files\\nodejs\\node.exe\" \"%s\" 2>NUL\"", tmp_js);
    } else {
        snprintf(cmd, sizeof(cmd), "node \"%s\" 2>NUL", tmp_js);
    }
#else
    snprintf(cmd, sizeof(cmd), "node \"%s\" 2>/dev/null", tmp_js);
#endif
    FILE *pp = popen(cmd, "r");
    SBuf rbuf;
    sbuf_init_cap(&rbuf, 1024);
    if (pp) {
        char ch[1024];
        while (fgets(ch, sizeof(ch), pp) != NULL) sbuf_puts(&rbuf, ch);
        pclose(pp);
    }
    remove(tmp_js);
    LubeValue out;
    if (rbuf.len > 0) {
        out = parse_json_cstr(vm, rbuf.data, rbuf.len, 1, lube->new_object(vm));
    } else {
        out = lube->new_object(vm);
        lube->object_set(vm, out, "ok", lube->boolean(0));
        lube->object_set(vm, out, "error", lube->new_str(vm, "Node.js runtime not found for Office Script", 43));
    }
    sbuf_free(&rbuf);
    return out;
#endif
}

/* =========================================================================
 * 7. Native macOS AppKit / WebKit Window, Menus, Dialogs, Snapshot & PDF
 * ========================================================================= */
typedef struct {
    char *kind;
    char *data;
    int win_id;
} NativeEv;

#define MAX_NATIVE_EVS 512
static NativeEv ev_queue[MAX_NATIVE_EVS];
static int ev_count = 0;

static void push_native_ev(const char *kind, const char *data, int win_id) {
    lube->lock_acquire(ev_lock);
    if (ev_count < MAX_NATIVE_EVS) {
        ev_queue[ev_count].kind = strdup(kind ? kind : "");
        ev_queue[ev_count].data = strdup(data ? data : "");
        ev_queue[ev_count].win_id = win_id;
        ev_count++;
    }
    lube->lock_release(ev_lock);
}

#if defined(__APPLE__)
typedef struct { double x, y; } CPoint;
typedef struct { double w, h; } CSize;
typedef struct { CPoint origin; CSize size; } CRect;

#define SEND(fn_type) ((fn_type)objc_msgSend)
static SEL sel(const char *s) { return sel_registerName(s); }
static id cls(const char *c) { return (id)objc_getClass(c); }
static id send_id(id o, const char *s) { return SEND(id(*)(id, SEL))(o, sel(s)); }
static void send_void(id o, const char *s) { SEND(void (*)(id, SEL))(o, sel(s)); }
static void send_obj(id o, const char *s, id a) { SEND(void (*)(id, SEL, id))(o, sel(s), a); }
static void send_bool(id o, const char *s, int b) { SEND(void (*)(id, SEL, signed char))(o, sel(s), (signed char)b); }
static unsigned long get_ulong(id o, const char *s) { return SEND(unsigned long (*)(id, SEL))(o, sel(s)); }

static void *(*ar_push)(void);
static void (*ar_pop)(void *);
static id *ns_default_loop_mode;

static id ns_str(const char *utf8) {
    if (!utf8) utf8 = "";
    id s = SEND(id(*)(id, SEL, const char *))(cls("NSString"), sel("stringWithUTF8String:"), utf8);
    return s ? s : SEND(id(*)(id, SEL, const char *))(cls("NSString"), sel("stringWithUTF8String:"), "");
}

static const char *utf8_of(id ns) {
    if (!ns) return "";
    const char *s = SEND(const char *(*)(id, SEL))(ns, sel("UTF8String"));
    return s ? s : "";
}

#define MAX_WINS 16
typedef struct {
    int used;
    int open;
    int id;
    id win;
    id webview;
    int tb_active;
    int tb_blocked;
    double tb_height;
    int tb_nrects;
    double tb_x1[24];
    double tb_x2[24];
} MacWin;

static MacWin g_wins[MAX_WINS];
static int g_next_win_id = 1;
static id g_app = NULL;
static id g_bridge = NULL;
static id g_last_mouse_down_ev = NULL;
static int g_cocoa_ready = 0;

static void adjust_traffic_lights(id win) {
    if (!win) return;
    unsigned long smask = get_ulong(win, "styleMask");
    if (smask & (1UL << 14)) return;
    for (long bi = 0; bi <= 2; bi++) {
        id btn = SEND(id(*)(id, SEL, unsigned long))(win, sel("standardWindowButton:"), (unsigned long)bi);
        if (!btn) continue;
        id sv = send_id(btn, "superview");
        if (!sv) continue;
        CRect sv_b = SEND(CRect(*)(id, SEL))(sv, sel("bounds"));
        CRect bf = SEND(CRect(*)(id, SEL))(btn, sel("frame"));
        signed char flipped = SEND(signed char(*)(id, SEL))(sv, sel("isFlipped"));
        double target_top = (36.0 - bf.size.h) * 0.5;
        double new_x = 14.0 + (double)bi * 20.0;
        double new_y = flipped ? target_top : (sv_b.size.h - target_top - bf.size.h);
        CPoint pt = { new_x, new_y };
        SEND(void (*)(id, SEL, CPoint))(btn, sel("setFrameOrigin:"), pt);
    }
}

static signed char loffice_webview_accepts_first_mouse(id self, SEL _cmd, id event) {
    (void)self; (void)_cmd; (void)event;
    return 1;
}

static signed char loffice_webview_mouse_down_can_move_window(id self, SEL _cmd) {
    (void)self; (void)_cmd;
    return 0;
}

static void loffice_webview_mouse_down(id self, SEL _cmd, id event) {
    if (event) {
        send_id(event, "retain");
        if (g_last_mouse_down_ev) send_void(g_last_mouse_down_ev, "release");
        g_last_mouse_down_ev = event;

        MacWin *mw = NULL;
        for (int i = 0; i < MAX_WINS; i++) {
            if (g_wins[i].used && g_wins[i].open && g_wins[i].webview == self) {
                mw = &g_wins[i];
                break;
            }
        }
        if (mw && mw->win && mw->tb_active && !mw->tb_blocked && mw->tb_height > 10.0) {
            unsigned long smask = get_ulong(mw->win, "styleMask");
            if (!(smask & (1UL << 14))) {
                CPoint loc = SEND(CPoint(*)(id, SEL))(event, sel("locationInWindow"));
                CPoint vpt = SEND(CPoint(*)(id, SEL, CPoint, id))(self, sel("convertPoint:fromView:"), loc, NULL);
                CRect wb = SEND(CRect(*)(id, SEL))(self, sel("bounds"));
                signed char flipped = SEND(signed char(*)(id, SEL))(self, sel("isFlipped"));
                double top_y = flipped ? vpt.y : (wb.size.h - vpt.y);
                double x = vpt.x;
                if (top_y >= 4.0 && top_y <= mw->tb_height && x >= 72.0 && x <= (wb.size.w - 4.0)) {
                    int hit_ctrl = 0;
                    for (int k = 0; k < mw->tb_nrects; k++) {
                        if (x >= (mw->tb_x1[k] - 3.0) && x <= (mw->tb_x2[k] + 3.0)) {
                            hit_ctrl = 1;
                            break;
                        }
                    }
                    if (!hit_ctrl) {
                        long clicks = SEND(long (*)(id, SEL))(event, sel("clickCount"));
                        if (clicks == 2) {
                            send_obj(mw->win, "performZoom:", NULL);
                            adjust_traffic_lights(mw->win);
                            return;
                        }
                        if (clicks == 1) {
                            send_obj(mw->win, "performWindowDragWithEvent:", event);
                            return;
                        }
                    }
                }
            }
        }
    }
    struct objc_super sup = { self, objc_getClass("WKWebView") };
    ((void (*)(struct objc_super *, SEL, id))objc_msgSendSuper)(&sup, _cmd, event);
}

static void bridge_on_menu(id self, SEL _cmd, id sender) {
    (void)self; (void)_cmd;
    if (!sender) return;
    id rep = send_id(sender, "representedObject");
    const char *cmd = utf8_of(rep);
    if (cmd && cmd[0]) push_native_ev("menu", cmd, 0);
}

static void bridge_on_script_msg(id self, SEL _cmd, id controller, id message) {
    (void)self; (void)_cmd; (void)controller;
    if (!message) return;
    id body = send_id(message, "body");
    id wv = send_id(message, "webView");
    int wid = 0;
    id win_obj = NULL;
    for (int i = 0; i < MAX_WINS; i++) {
        if (g_wins[i].used && g_wins[i].webview == wv) {
            wid = g_wins[i].id;
            win_obj = g_wins[i].win;
            break;
        }
    }
    const char *s = utf8_of(body);
    if (!s) return;
    if (strncmp(s, "__loffice_tb:", 13) == 0) {
        for (int i = 0; i < MAX_WINS; i++) {
            if (g_wins[i].used && g_wins[i].webview == wv) {
                const char *p = s + 13;
                int act = 0, blk = 0;
                double tbh = 36.0;
                int nread = 0;
                if (sscanf(p, "%d|%d|%lf|%n", &act, &blk, &tbh, &nread) >= 3) {
                    g_wins[i].tb_active = act;
                    g_wins[i].tb_blocked = blk;
                    g_wins[i].tb_height = tbh;
                    int nr = 0;
                    const char *cur = p + nread;
                    while (*cur && nr < 24) {
                        char *e1 = NULL, *e2 = NULL;
                        double x1 = strtod(cur, &e1);
                        if (!e1 || e1 == cur || *e1 != ',') break;
                        double x2 = strtod(e1 + 1, &e2);
                        if (!e2 || e2 == e1 + 1) break;
                        g_wins[i].tb_x1[nr] = x1;
                        g_wins[i].tb_x2[nr] = x2;
                        nr++;
                        if (*e2 == ';') cur = e2 + 1;
                        else break;
                    }
                    g_wins[i].tb_nrects = nr;
                }
                break;
            }
        }
        return;
    }
    if (strcmp(s, "__loffice_drag") == 0) {
        if (win_obj && g_last_mouse_down_ev) {
            unsigned long smask = get_ulong(win_obj, "styleMask");
            unsigned long btns = get_ulong(cls("NSEvent"), "pressedMouseButtons");
            if (!(smask & (1UL << 14)) && (btns & 1UL)) {
                send_obj(win_obj, "performWindowDragWithEvent:", g_last_mouse_down_ev);
            }
        }
        return;
    }
    if (strcmp(s, "__loffice_zoom") == 0) {
        if (win_obj) {
            send_obj(win_obj, "performZoom:", NULL);
            adjust_traffic_lights(win_obj);
        }
        return;
    }
    push_native_ev("ipc", s, wid);
}

static void bridge_window_layout_sync(id self, SEL _cmd, id notif) {
    (void)self; (void)_cmd;
    if (!notif) return;
    id w = send_id(notif, "object");
    if (w) adjust_traffic_lights(w);
}

static void bridge_window_will_close(id self, SEL _cmd, id notif) {
    (void)self; (void)_cmd;
    if (!notif) return;
    id w = send_id(notif, "object");
    for (int i = 0; i < MAX_WINS; i++) {
        if (g_wins[i].used && g_wins[i].win == w) {
            g_wins[i].open = 0;
            push_native_ev("window_close", "", g_wins[i].id);
            break;
        }
    }
}

static void bridge_app_open_files(id self, SEL _cmd, id app, id filenames) {
    (void)self; (void)_cmd;
    if (filenames) {
        unsigned long n = get_ulong(filenames, "count");
        for (unsigned long i = 0; i < n; i++) {
            id fn = SEND(id(*)(id, SEL, unsigned long))(filenames, sel("objectAtIndex:"), i);
            const char *s = utf8_of(fn);
            if (s && s[0]) push_native_ev("open_path", s, 0);
        }
    }
    if (app) SEND(void (*)(id, SEL, long))(app, sel("replyToOpenOrPrint:"), 0);
}

static signed char bridge_app_open_file(id self, SEL _cmd, id app, id filename) {
    (void)self; (void)_cmd; (void)app;
    const char *s = utf8_of(filename);
    if (s && s[0]) {
        push_native_ev("open_path", s, 0);
        return 1;
    }
    return 0;
}

static int ensure_cocoa(void) {
    if (g_cocoa_ready) return g_cocoa_ready > 0;
    if (!pthread_main_np()) return 0;

    void *objc = dlopen("/usr/lib/libobjc.A.dylib", RTLD_LAZY | RTLD_GLOBAL);
    void *appkit = dlopen("/System/Library/Frameworks/AppKit.framework/AppKit", RTLD_LAZY | RTLD_GLOBAL);
    void *webkit = dlopen("/System/Library/Frameworks/WebKit.framework/WebKit", RTLD_LAZY | RTLD_GLOBAL);
    void *found = dlopen("/System/Library/Frameworks/Foundation.framework/Foundation", RTLD_LAZY | RTLD_GLOBAL);
    if (!objc || !appkit || !webkit || !found) { g_cocoa_ready = -1; return 0; }

    void *p_push = dlsym(objc, "objc_autoreleasePoolPush");
    void *p_pop = dlsym(objc, "objc_autoreleasePoolPop");
    memcpy(&ar_push, &p_push, sizeof(ar_push));
    memcpy(&ar_pop, &p_pop, sizeof(ar_pop));
    ns_default_loop_mode = (id *)dlsym(found, "NSDefaultRunLoopMode");
    if (!ar_push || !ar_pop || !ns_default_loop_mode) { g_cocoa_ready = -1; return 0; }

    void *pool = ar_push();
    g_app = send_id(cls("NSApplication"), "sharedApplication");
    SEND(void (*)(id, SEL, long))(g_app, sel("setActivationPolicy:"), 0);
    send_bool(cls("NSWindow"), "setAllowsAutomaticWindowTabbing:", 0);

    Class wvcls = objc_getClass("LOfficeWebView");
    if (!wvcls && objc_getClass("WKWebView")) {
        wvcls = objc_allocateClassPair(objc_getClass("WKWebView"), "LOfficeWebView", 0);
        if (wvcls) {
            class_addMethod(wvcls, sel("acceptsFirstMouse:"), (IMP)loffice_webview_accepts_first_mouse, "B@:@");
            class_addMethod(wvcls, sel("mouseDownCanMoveWindow"), (IMP)loffice_webview_mouse_down_can_move_window, "B@:");
            class_addMethod(wvcls, sel("mouseDown:"), (IMP)loffice_webview_mouse_down, "v@:@");
            objc_registerClassPair(wvcls);
        }
    }

    Class bcls = objc_getClass("LOfficeNativeBridge");
    if (!bcls) {
        bcls = objc_allocateClassPair(objc_getClass("NSObject"), "LOfficeNativeBridge", 0);
        class_addMethod(bcls, sel("onMenuItem:"), (IMP)bridge_on_menu, "v@:@");
        class_addMethod(bcls, sel("userContentController:didReceiveScriptMessage:"), (IMP)bridge_on_script_msg, "v@:@@");
        class_addMethod(bcls, sel("windowWillClose:"), (IMP)bridge_window_will_close, "v@:@");
        class_addMethod(bcls, sel("windowDidResize:"), (IMP)bridge_window_layout_sync, "v@:@");
        class_addMethod(bcls, sel("windowDidBecomeKey:"), (IMP)bridge_window_layout_sync, "v@:@");
        class_addMethod(bcls, sel("windowDidExitFullScreen:"), (IMP)bridge_window_layout_sync, "v@:@");
        class_addMethod(bcls, sel("application:openFiles:"), (IMP)bridge_app_open_files, "v@:@@");
        class_addMethod(bcls, sel("application:openFile:"), (IMP)bridge_app_open_file, "B@:@@");
        objc_registerClassPair(bcls);
    }
    g_bridge = send_id(send_id((id)bcls, "alloc"), "init");
    send_obj(g_app, "setDelegate:", g_bridge);
    send_void(g_app, "finishLaunching");

    {
        const char *env_app = getenv("LOFFICE_HOME_APP");
        char env_icns[1024];
        env_icns[0] = '\0';
        if (env_app && env_app[0]) snprintf(env_icns, sizeof(env_icns), "%s/resources/LubeOffice.icns", env_app);
        id bundle = send_id(cls("NSBundle"), "mainBundle");
        id b_icns = bundle ? SEND(id(*)(id, SEL, id, id))(bundle, sel("pathForResource:ofType:"), ns_str("LubeOffice"), ns_str("icns")) : NULL;
        const char *b_path = b_icns ? utf8_of(b_icns) : "";

        const char *candidates[6];
        int nc = 0;
        if (b_path && b_path[0]) candidates[nc++] = b_path;
        if (env_icns[0]) candidates[nc++] = env_icns;
        candidates[nc++] = "resources/LubeOffice.icns";
        candidates[nc++] = "/Volumes/1tb_External/dev/lube-office-suite/resources/LubeOffice.icns";
        candidates[nc++] = "/Applications/Lube Office.app/Contents/Resources/LubeOffice.icns";

        for (int ci = 0; ci < nc; ci++) {
            if (access(candidates[ci], R_OK) == 0) {
                id img = SEND(id(*)(id, SEL, id))(send_id(cls("NSImage"), "alloc"), sel("initWithContentsOfFile:"), ns_str(candidates[ci]));
                if (img) {
                    SEND(void (*)(id, SEL, id))(g_app, sel("setApplicationIconImage:"), img);
                    break;
                }
            }
        }
    }
    ar_pop(pool);
    g_cocoa_ready = 1;
    return 1;
}

static MacWin *find_win(int wid) {
    if (wid == 0 && g_app) {
        id key_w = send_id(g_app, "keyWindow");
        if (key_w) {
            for (int i = 0; i < MAX_WINS; i++) {
                if (g_wins[i].used && g_wins[i].open && g_wins[i].win == key_w) return &g_wins[i];
            }
        }
    }
    for (int i = 0; i < MAX_WINS; i++) {
        if (g_wins[i].used && g_wins[i].open && (wid == 0 || g_wins[i].id == wid)) return &g_wins[i];
    }
    return NULL;
}

static void key_equiv_to_utf8(const char *k, char out[8]) {
    out[0] = '\0';
    if (!k || !k[0]) return;
    if (strlen(k) == 1) {
        out[0] = (char)tolower((unsigned char)k[0]);
        out[1] = '\0';
        return;
    }
    if (strcasecmp(k, "enter") == 0 || strcasecmp(k, "return") == 0) { strcpy(out, "\r"); return; }
    if (strcasecmp(k, "backspace") == 0) { strcpy(out, "\x08"); return; }
    if (strcasecmp(k, "tab") == 0) { strcpy(out, "\t"); return; }
    if (strcasecmp(k, "escape") == 0) { strcpy(out, "\x1b"); return; }
}

static id build_nsmenu(LubeVM *vm, const char *title, LubeValue items_list) {
    id menu = SEND(id(*)(id, SEL, id))(send_id(cls("NSMenu"), "alloc"), sel("initWithTitle:"), ns_str(title));
    send_bool(menu, "setAutoenablesItems:", 0);
    size_t n = lube->kind(items_list) == LUBE_LIST ? lube->list_len(items_list) : 0;
    for (size_t i = 0; i < n; i++) {
        LubeValue it = lube->list_get(items_list, i);
        if (lube->kind(it) != LUBE_OBJECT) continue;
        LubeValue sep_v;
        if (lube->object_get(vm, it, "separator", &sep_v) && lube->truthy(sep_v)) {
            send_obj(menu, "addItem:", send_id(cls("NSMenuItem"), "separatorItem"));
            continue;
        }
        LubeValue lbl_v;
        const char *label = "";
        if (lube->object_get(vm, it, "label", &lbl_v)) label = lube->str(lbl_v, NULL);
        if (!label) label = "";

        LubeValue sub_v;
        if (lube->object_get(vm, it, "submenu", &sub_v) && lube->kind(sub_v) == LUBE_LIST) {
            id mitem = SEND(id(*)(id, SEL, id, SEL, id))(
                send_id(cls("NSMenuItem"), "alloc"),
                sel("initWithTitle:action:keyEquivalent:"), ns_str(label), NULL, ns_str(""));
            id child = build_nsmenu(vm, label, sub_v);
            send_obj(mitem, "setSubmenu:", child);
            send_obj(menu, "addItem:", mitem);
            continue;
        }

        const char *selector_str = NULL;
        LubeValue sel_v;
        if (lube->object_get(vm, it, "selector", &sel_v)) selector_str = lube->str(sel_v, NULL);

        const char *command_str = NULL;
        LubeValue cmd_v;
        if (lube->object_get(vm, it, "command", &cmd_v)) command_str = lube->str(cmd_v, NULL);

        char keq[8] = {0};
        LubeValue key_v;
        if (lube->object_get(vm, it, "key", &key_v)) {
            const char *ks = lube->str(key_v, NULL);
            if (ks) key_equiv_to_utf8(ks, keq);
        }

        unsigned long mask = 0;
        LubeValue mods_v;
        if (lube->object_get(vm, it, "mods", &mods_v) && lube->kind(mods_v) == LUBE_LIST) {
            size_t mn = lube->list_len(mods_v);
            for (size_t k = 0; k < mn; k++) {
                const char *ms = lube->str(lube->list_get(mods_v, k), NULL);
                if (!ms) continue;
                if (strcasecmp(ms, "shift") == 0) mask |= (1UL << 17);
                else if (strcasecmp(ms, "ctrl") == 0 || strcasecmp(ms, "control") == 0) mask |= (1UL << 18);
                else if (strcasecmp(ms, "alt") == 0 || strcasecmp(ms, "opt") == 0 || strcasecmp(ms, "option") == 0) mask |= (1UL << 19);
                else if (strcasecmp(ms, "cmd") == 0 || strcasecmp(ms, "meta") == 0) mask |= (1UL << 20);
            }
        }

        SEL act = NULL;
        id target = NULL;
        if (selector_str && selector_str[0]) act = sel(selector_str);
        else if (command_str && command_str[0]) { act = sel("onMenuItem:"); target = g_bridge; }

        id mitem = SEND(id(*)(id, SEL, id, SEL, id))(
            send_id(cls("NSMenuItem"), "alloc"),
            sel("initWithTitle:action:keyEquivalent:"), ns_str(label), act, ns_str(keq));
        SEND(void (*)(id, SEL, unsigned long))(mitem, sel("setKeyEquivalentModifierMask:"), mask);
        if (target) send_obj(mitem, "setTarget:", target);
        if (command_str && command_str[0]) send_obj(mitem, "setRepresentedObject:", ns_str(command_str));

        LubeValue en_v;
        if (lube->object_get(vm, it, "enabled", &en_v)) send_bool(mitem, "setEnabled:", lube->truthy(en_v));
        else send_bool(mitem, "setEnabled:", 1);

        LubeValue chk_v;
        if (lube->object_get(vm, it, "checked", &chk_v) && lube->truthy(chk_v)) {
            SEND(void (*)(id, SEL, long))(mitem, sel("setState:"), 1);
        }
        send_obj(menu, "addItem:", mitem);
    }
    return menu;
}
#endif /* __APPLE__ */

static LubeValue fn_window_open(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    const char *url = lube->str(argv[0], NULL);
    const char *title = (argc >= 2 && lube->kind(argv[1]) == LUBE_STR) ? lube->str(argv[1], NULL) : "Lube Office";
    double w = (argc >= 3 && lube->kind(argv[2]) == LUBE_NUMBER) ? lube->number(argv[2]) : 1440.0;
    double h = (argc >= 4 && lube->kind(argv[3]) == LUBE_NUMBER) ? lube->number(argv[3]) : 810.0;
    if (!url) return lube->error(vm, "window_open() needs a URL str");
    if (!ensure_cocoa()) return lube->error(vm, "window_open() cannot initialize macOS AppKit/WebKit");

    int slot = -1;
    for (int i = 0; i < MAX_WINS; i++) {
        if (!g_wins[i].used || !g_wins[i].open) { slot = i; break; }
    }
    if (slot < 0) return lube->error(vm, "too many windows open");

    void *pool = ar_push();
    CRect rect = {{0, 0}, {w, h}};
    unsigned long style = 1UL | 2UL | 4UL | 8UL | (1UL << 15);
    id win = SEND(id(*)(id, SEL, CRect, unsigned long, unsigned long, signed char))(
        send_id(cls("NSWindow"), "alloc"),
        sel("initWithContentRect:styleMask:backing:defer:"), rect, style, 2UL, 0);
    send_bool(win, "setReleasedWhenClosed:", 0);
    send_bool(win, "setTitlebarAppearsTransparent:", 1);
    SEND(void (*)(id, SEL, long))(win, sel("setTitleVisibility:"), 1);
    SEND(void (*)(id, SEL, unsigned long))(win, sel("setCollectionBehavior:"), 1UL << 7);
    send_obj(win, "setTitle:", ns_str(title));
    send_obj(win, "setDelegate:", g_bridge);

    id dark_app = SEND(id(*)(id, SEL, id))(cls("NSAppearance"), sel("appearanceNamed:"), ns_str("NSAppearanceNameDarkAqua"));
    if (dark_app) send_obj(win, "setAppearance:", dark_app);
    id bg = SEND(id(*)(id, SEL, double, double, double, double))(
        cls("NSColor"), sel("colorWithSRGBRed:green:blue:alpha:"), 0.090, 0.102, 0.125, 1.0);
    send_obj(win, "setBackgroundColor:", bg);

    id cfg = send_id(send_id(cls("WKWebViewConfiguration"), "alloc"), "init");
    id prefs = send_id(cfg, "preferences");
    id yes_num = SEND(id(*)(id, SEL, signed char))(cls("NSNumber"), sel("numberWithBool:"), 1);
    id no_num = SEND(id(*)(id, SEL, signed char))(cls("NSNumber"), sel("numberWithBool:"), 0);
    if (prefs) SEND(void (*)(id, SEL, id, id))(prefs, sel("setValue:forKey:"), yes_num, ns_str("developerExtrasEnabled"));

    id ucc = send_id(cfg, "userContentController");
    SEND(void (*)(id, SEL, id, id))(ucc, sel("addScriptMessageHandler:name:"), g_bridge, ns_str("loffice"));

    id wv_class = cls("LOfficeWebView");
    if (!wv_class) wv_class = cls("WKWebView");
    id wv = SEND(id(*)(id, SEL, CRect, id))(
        send_id(wv_class, "alloc"), sel("initWithFrame:configuration:"), rect, cfg);
    SEND(void (*)(id, SEL, unsigned long))(wv, sel("setAutoresizingMask:"), 2UL | 16UL);
    SEND(void (*)(id, SEL, id, id))(wv, sel("setValue:forKey:"), no_num, ns_str("drawsBackground"));

    send_obj(win, "setContentView:", wv);
    send_void(win, "center");

    id nsurl = SEND(id(*)(id, SEL, id))(cls("NSURL"), sel("URLWithString:"), ns_str(url));
    id req = SEND(id(*)(id, SEL, id))(cls("NSURLRequest"), sel("requestWithURL:"), nsurl);
    SEND(id(*)(id, SEL, id))(wv, sel("loadRequest:"), req);

    send_obj(win, "makeKeyAndOrderFront:", NULL);
    adjust_traffic_lights(win);
    send_bool(g_app, "activateIgnoringOtherApps:", 1);
    send_obj(win, "makeFirstResponder:", wv);

    int wid = g_next_win_id++;
    g_wins[slot].used = 1;
    g_wins[slot].open = 1;
    g_wins[slot].id = wid;
    g_wins[slot].win = win;
    g_wins[slot].webview = wv;
    g_wins[slot].tb_active = 1;
    g_wins[slot].tb_blocked = 0;
    g_wins[slot].tb_height = 36.0;
    g_wins[slot].tb_nrects = 0;
    ar_pop(pool);
    return lube->number_value((double)wid);
#else
    (void)vm;
    const char *url = (argc >= 1) ? lube->str(argv[0], NULL) : NULL;
    if (url && url[0] && !getenv("LUBE_HEADLESS")) {
        char cmd[1024];
#ifdef _WIN32
        snprintf(cmd, sizeof(cmd), "start \"\" msedge --app=\"%s\" 2>NUL || start \"\" \"%s\"", url, url);
#else
        if (getenv("DISPLAY") || getenv("WAYLAND_DISPLAY")) {
            snprintf(cmd, sizeof(cmd), "(chromium --app=\"%s\" || google-chrome --app=\"%s\" || xdg-open \"%s\") >/dev/null 2>&1 &", url, url, url);
            (void)system(cmd);
        }
        cmd[0] = '\0';
#endif
        if (cmd[0]) (void)system(cmd);
    }
    return lube->number_value(1.0);
#endif
}

static LubeValue fn_window_pump(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    double timeout_ms = (argc >= 1 && lube->kind(argv[0]) == LUBE_NUMBER) ? lube->number(argv[0]) : 0.0;
    if (g_cocoa_ready > 0) {
        void *pool = ar_push();
        id until = timeout_ms > 0
                       ? SEND(id(*)(id, SEL, double))(cls("NSDate"), sel("dateWithTimeIntervalSinceNow:"), timeout_ms / 1000.0)
                       : send_id(cls("NSDate"), "distantPast");
        id past = send_id(cls("NSDate"), "distantPast");
        for (int first = 1;; first = 0) {
            id ev = SEND(id(*)(id, SEL, unsigned long long, id, id, signed char))(
                g_app, sel("nextEventMatchingMask:untilDate:inMode:dequeue:"), ~0ULL, first ? until : past,
                *ns_default_loop_mode, 1);
            if (!ev) break;
            send_obj(g_app, "sendEvent:", ev);
        }
        send_void(g_app, "updateWindows");
        ar_pop(pool);
    }
#else
    (void)argc; (void)argv;
#endif
    LubeValue list = lube->new_list(vm);
    lube->lock_acquire(ev_lock);
    for (int i = 0; i < ev_count; i++) {
        LubeValue o = lube->new_object(vm);
        lube->object_set(vm, o, "kind", lube->new_str(vm, ev_queue[i].kind, strlen(ev_queue[i].kind)));
        lube->object_set(vm, o, "data", lube->new_str(vm, ev_queue[i].data, strlen(ev_queue[i].data)));
        lube->object_set(vm, o, "winId", lube->number_value((double)ev_queue[i].win_id));
        lube->list_push(list, o);
        free(ev_queue[i].kind);
        free(ev_queue[i].data);
    }
    ev_count = 0;
    lube->lock_release(ev_lock);
    return list;
}

static LubeValue fn_window_eval(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    (void)argc;
    int wid = (int)lube->number(argv[0]);
    const char *js = lube->str(argv[1], NULL);
    if (!js) return lube->error(vm, "window_eval() expects JS str");
    MacWin *mw = find_win(wid);
    if (!mw || !mw->open) return lube->boolean(0);
    void *pool = ar_push();
    SEND(void (*)(id, SEL, id, id))(mw->webview, sel("evaluateJavaScript:completionHandler:"), ns_str(js), NULL);
    ar_pop(pool);
    return lube->boolean(1);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_window_set_title(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    (void)vm; (void)argc;
    int wid = (int)lube->number(argv[0]);
    const char *title = lube->str(argv[1], NULL);
    MacWin *mw = find_win(wid);
    if (!mw || !mw->open || !title) return lube->boolean(0);
    void *pool = ar_push();
    send_obj(mw->win, "setTitle:", ns_str(title));
    adjust_traffic_lights(mw->win);
    ar_pop(pool);
    return lube->boolean(1);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_window_set_appearance(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    (void)vm;
    int wid = (int)lube->number(argv[0]);
    int is_dark = lube->truthy(argv[1]);
    double r = argc >= 3 ? lube->number(argv[2]) : (is_dark ? 0.090 : 0.965);
    double g = argc >= 4 ? lube->number(argv[3]) : (is_dark ? 0.102 : 0.969);
    double b = argc >= 5 ? lube->number(argv[4]) : (is_dark ? 0.125 : 0.976);
    MacWin *mw = find_win(wid);
    if (!mw || !mw->open) return lube->boolean(0);
    void *pool = ar_push();
    const char *aname = is_dark ? "NSAppearanceNameDarkAqua" : "NSAppearanceNameAqua";
    id app = SEND(id(*)(id, SEL, id))(cls("NSAppearance"), sel("appearanceNamed:"), ns_str(aname));
    if (app) send_obj(mw->win, "setAppearance:", app);
    id bg = SEND(id(*)(id, SEL, double, double, double, double))(
        cls("NSColor"), sel("colorWithSRGBRed:green:blue:alpha:"), r, g, b, 1.0);
    send_obj(mw->win, "setBackgroundColor:", bg);
    ar_pop(pool);
    return lube->boolean(1);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_window_action(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    (void)vm; (void)argc;
    int wid = (int)lube->number(argv[0]);
    const char *act = lube->str(argv[1], NULL);
    if (!act) return lube->boolean(0);
    if (strcmp(act, "front") == 0) {
        if (!g_app) return lube->boolean(0);
        void *pool = ar_push();
        send_obj(g_app, "arrangeInFront:", NULL);
        send_bool(g_app, "activateIgnoringOtherApps:", 1);
        ar_pop(pool);
        return lube->boolean(1);
    }
    MacWin *mw = find_win(wid);
    if (!mw || !mw->open) return lube->boolean(0);
    void *pool = ar_push();
    if (strcmp(act, "minimize") == 0) send_obj(mw->win, "performMiniaturize:", NULL);
    else if (strcmp(act, "zoom") == 0) send_obj(mw->win, "performZoom:", NULL);
    else if (strcmp(act, "fullscreen") == 0) send_obj(mw->win, "toggleFullScreen:", NULL);
    else if (strcmp(act, "center") == 0) send_void(mw->win, "center");
    else if (strcmp(act, "focus") == 0) {
        send_obj(mw->win, "makeKeyAndOrderFront:", NULL);
        send_bool(g_app, "activateIgnoringOtherApps:", 1);
    } else if (strcmp(act, "close") == 0) {
        mw->open = 0;
        send_void(mw->win, "close");
    } else if (strcmp(act, "reload") == 0) {
        SEND(id(*)(id, SEL))(mw->webview, sel("reload"));
    }
    ar_pop(pool);
    return lube->boolean(1);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_window_count(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)vm; (void)argc; (void)argv;
    int cnt = 0;
#if defined(__APPLE__)
    for (int i = 0; i < MAX_WINS; i++) if (g_wins[i].used && g_wins[i].open) cnt++;
#endif
    return lube->number_value((double)cnt);
}

static LubeValue fn_window_snapshot(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    int wid = (int)lube->number(argv[0]);
    const char *out_path = lube->str(argv[1], NULL);
    double win_w = 1440.0;
    double win_h = 810.0;
    long out_px_w = (argc >= 3 && lube->kind(argv[2]) == LUBE_NUMBER) ? (long)lube->number(argv[2]) : 1920L;
    long out_px_h = (out_px_w * 9L) / 16L;
    if (!out_path || !out_path[0]) return lube->error(vm, "window_snapshot() expects an output PNG path");
    MacWin *mw = find_win(wid);
    if (!mw || !mw->open) return lube->boolean(0);

    void *pool = ar_push();
    unsigned long smask = get_ulong(mw->win, "styleMask");
    CRect bounds = SEND(CRect(*)(id, SEL))(mw->webview, sel("bounds"));
    CSize orig_sz = bounds.size;
    int did_resize_for_snap = 0;
    if (!(smask & (1UL << 14)) && (fabs(bounds.size.w - win_w) > 0.5 || fabs(bounds.size.h - win_h) > 0.5)) {
        did_resize_for_snap = 1;
        CSize target_sz = {win_w, win_h};
        SEND(void (*)(id, SEL, CSize))(mw->win, sel("setContentSize:"), target_sz);
        id until0 = SEND(id(*)(id, SEL, double))(cls("NSDate"), sel("dateWithTimeIntervalSinceNow:"), 0.06);
        for (;;) {
            id ev = SEND(id(*)(id, SEL, unsigned long long, id, id, signed char))(
                g_app, sel("nextEventMatchingMask:untilDate:inMode:dequeue:"), ~0ULL,
                until0, *ns_default_loop_mode, 1);
            until0 = send_id(cls("NSDate"), "distantPast");
            if (!ev) break;
            send_obj(g_app, "sendEvent:", ev);
        }
        send_void(g_app, "updateWindows");
        bounds = SEND(CRect(*)(id, SEL))(mw->webview, sel("bounds"));
    }

    id scfg = send_id(send_id(cls("WKSnapshotConfiguration"), "alloc"), "init");
    CRect snap_rect = {{0, 0}, {win_w, win_h}};
    if (bounds.size.w > 10 && bounds.size.h > 10) snap_rect = bounds;
    SEND(void (*)(id, SEL, CRect))(scfg, sel("setRect:"), snap_rect);
    id num_w = SEND(id(*)(id, SEL, double))(cls("NSNumber"), sel("numberWithDouble:"), (double)out_px_w);
    if (num_w) send_obj(scfg, "setSnapshotWidth:", num_w);

    __block int done = 0;
    __block int saved = 0;
    id ns_out = ns_str(out_path);
    void (^handler)(id, id) = ^(id image, id err) {
        if (image && !err) {
            id target_rep = SEND(id(*)(id, SEL, unsigned char **, long, long, long, long, signed char, signed char, id, long, long))(
                send_id(cls("NSBitmapImageRep"), "alloc"),
                sel("initWithBitmapDataPlanes:pixelsWide:pixelsHigh:bitsPerSample:samplesPerPixel:hasAlpha:isPlanar:colorSpaceName:bytesPerRow:bitsPerPixel:"),
                NULL, out_px_w, out_px_h, 8L, 4L, 1, 0, ns_str("NSCalibratedRGBColorSpace"), 0L, 0L);
            if (target_rep) {
                CSize pt_sz = {(double)out_px_w, (double)out_px_h};
                SEND(void (*)(id, SEL, CSize))(target_rep, sel("setSize:"), pt_sz);
                send_void(cls("NSGraphicsContext"), "saveGraphicsState");
                id gctx = SEND(id(*)(id, SEL, id))(cls("NSGraphicsContext"), sel("graphicsContextWithBitmapImageRep:"), target_rep);
                if (gctx) {
                    send_obj(cls("NSGraphicsContext"), "setCurrentContext:", gctx);
                    SEND(void (*)(id, SEL, unsigned long))(gctx, sel("setImageInterpolation:"), 3UL);
                    CRect dst_r = {{0, 0}, {(double)out_px_w, (double)out_px_h}};
                    CRect zero_r = {{0, 0}, {0, 0}};
                    SEND(void (*)(id, SEL, CRect, CRect, unsigned long, double))(
                        image, sel("drawInRect:fromRect:operation:fraction:"), dst_r, zero_r, 1UL, 1.0);
                    send_void(gctx, "flushGraphics");
                }
                send_void(cls("NSGraphicsContext"), "restoreGraphicsState");

                id empty_dict = send_id(cls("NSDictionary"), "dictionary");
                id png = SEND(id(*)(id, SEL, unsigned long, id))(
                    target_rep, sel("representationUsingType:properties:"), 4UL, empty_dict);
                if (png) {
                    saved = SEND(signed char (*)(id, SEL, id, signed char))(
                                png, sel("writeToFile:atomically:"), ns_out, 1) != 0;
                }
            }
        }
        done = 1;
    };

    SEND(void (*)(id, SEL, id, void (^)(id, id)))(
        mw->webview, sel("takeSnapshotWithConfiguration:completionHandler:"), scfg, handler);

    double deadline = lube->now() + 2.5;
    while (!done && lube->now() < deadline) {
        id until = SEND(id(*)(id, SEL, double))(cls("NSDate"), sel("dateWithTimeIntervalSinceNow:"), 0.015);
        for (;;) {
            id ev = SEND(id(*)(id, SEL, unsigned long long, id, id, signed char))(
                g_app, sel("nextEventMatchingMask:untilDate:inMode:dequeue:"), ~0ULL,
                until, *ns_default_loop_mode, 1);
            until = send_id(cls("NSDate"), "distantPast");
            if (!ev) break;
            send_obj(g_app, "sendEvent:", ev);
        }
        send_void(g_app, "updateWindows");
    }
    if (did_resize_for_snap && orig_sz.w > 100 && orig_sz.h > 100) {
        SEND(void (*)(id, SEL, CSize))(mw->win, sel("setContentSize:"), orig_sz);
        adjust_traffic_lights(mw->win);
    }
    ar_pop(pool);
    return lube->boolean(saved);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_window_export_pdf(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    (void)argc;
    int wid = (int)lube->number(argv[0]);
    const char *out_path = lube->str(argv[1], NULL);
    if (!out_path || !out_path[0]) return lube->error(vm, "window_export_pdf() expects output PDF path");
    MacWin *mw = find_win(wid);
    if (!mw || !mw->open) return lube->boolean(0);

    Class pdf_cls = objc_getClass("WKPDFConfiguration");
    if (!pdf_cls) return lube->boolean(0);

    void *pool = ar_push();
    id pcfg = send_id(send_id((id)pdf_cls, "alloc"), "init");
    __block int done = 0;
    __block int saved = 0;
    id ns_out = ns_str(out_path);
    void (^handler)(id, id) = ^(id pdf_data, id err) {
        if (pdf_data && !err) {
            saved = SEND(signed char (*)(id, SEL, id, signed char))(
                        pdf_data, sel("writeToFile:atomically:"), ns_out, 1) != 0;
        }
        done = 1;
    };
    SEND(void (*)(id, SEL, id, void (^)(id, id)))(
        mw->webview, sel("createPDFWithConfiguration:completionHandler:"), pcfg, handler);

    double deadline = lube->now() + 3.0;
    while (!done && lube->now() < deadline) {
        id until = SEND(id(*)(id, SEL, double))(cls("NSDate"), sel("dateWithTimeIntervalSinceNow:"), 0.015);
        for (;;) {
            id ev = SEND(id(*)(id, SEL, unsigned long long, id, id, signed char))(
                g_app, sel("nextEventMatchingMask:untilDate:inMode:dequeue:"), ~0ULL,
                until, *ns_default_loop_mode, 1);
            until = send_id(cls("NSDate"), "distantPast");
            if (!ev) break;
            send_obj(g_app, "sendEvent:", ev);
        }
        send_void(g_app, "updateWindows");
    }
    ar_pop(pool);
    return lube->boolean(saved);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_menu_set(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    (void)argc;
    if (lube->kind(argv[0]) != LUBE_LIST) return lube->error(vm, "menu_set() expects a List");
    if (!ensure_cocoa()) return lube->boolean(0);
    void *pool = ar_push();
    id menubar = send_id(send_id(cls("NSMenu"), "alloc"), "init");
    size_t n = lube->list_len(argv[0]);
    for (size_t i = 0; i < n; i++) {
        LubeValue m = lube->list_get(argv[0], i);
        if (lube->kind(m) != LUBE_OBJECT) continue;
        LubeValue tv, iv;
        const char *title = "";
        if (lube->object_get(vm, m, "title", &tv)) title = lube->str(tv, NULL);
        if (!title) title = "";
        if (!lube->object_get(vm, m, "items", &iv)) continue;

        id top_item = SEND(id(*)(id, SEL, id, SEL, id))(
            send_id(cls("NSMenuItem"), "alloc"),
            sel("initWithTitle:action:keyEquivalent:"), ns_str(title), NULL, ns_str(""));
        id sub = build_nsmenu(vm, title, iv);
        send_obj(top_item, "setSubmenu:", sub);
        send_obj(menubar, "addItem:", top_item);
        if (strcmp(title, "Window") == 0) send_obj(g_app, "setWindowsMenu:", sub);
        else if (strcmp(title, "Help") == 0) send_obj(g_app, "setHelpMenu:", sub);
    }
    send_obj(g_app, "setMainMenu:", menubar);
    ar_pop(pool);
    return lube->boolean(1);
#else
    (void)vm; (void)argc; (void)argv;
    return lube->boolean(0);
#endif
}

static LubeValue fn_clipboard_get(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc; (void)argv;
#if defined(__APPLE__)
    if (!ensure_cocoa()) return lube->new_str(vm, "", 0);
    void *pool = ar_push();
    id pb = send_id(cls("NSPasteboard"), "generalPasteboard");
    id s = SEND(id(*)(id, SEL, id))(pb, sel("stringForType:"), ns_str("public.utf8-plain-text"));
    const char *u = utf8_of(s);
    LubeValue res = lube->new_str(vm, u, strlen(u));
    ar_pop(pool);
    return res;
#else
    return lube->new_str(vm, "", 0);
#endif
}

static LubeValue fn_clipboard_set(LubeVM *vm, int argc, const LubeValue *argv) {
    (void)argc;
    const char *s = lube->str(argv[0], NULL);
    if (!s) return lube->error(vm, "clipboard_set() expects a str");
#if defined(__APPLE__)
    if (!ensure_cocoa()) return lube->boolean(0);
    void *pool = ar_push();
    id pb = send_id(cls("NSPasteboard"), "generalPasteboard");
    send_void(pb, "clearContents");
    int ok = SEND(signed char (*)(id, SEL, id, id))(pb, sel("setString:forType:"), ns_str(s), ns_str("public.utf8-plain-text")) != 0;
    ar_pop(pool);
    return lube->boolean(ok);
#else
    return lube->boolean(0);
#endif
}

static LubeValue fn_dialog_open(LubeVM *vm, int argc, const LubeValue *argv) {
    LubeValue out = lube->new_list(vm);
#if defined(__APPLE__)
    if (!ensure_cocoa()) return out;
    int choose_files = 1, choose_dirs = 0, multiple = 0;
    const char *title = "Open Office Document";
    const char *def_path = NULL;
    if (argc >= 1 && lube->kind(argv[0]) == LUBE_OBJECT) {
        LubeValue v;
        if (lube->object_get(vm, argv[0], "files", &v)) choose_files = lube->truthy(v);
        if (lube->object_get(vm, argv[0], "folders", &v)) choose_dirs = lube->truthy(v);
        if (lube->object_get(vm, argv[0], "multiple", &v)) multiple = lube->truthy(v);
        if (lube->object_get(vm, argv[0], "title", &v)) title = lube->str(v, NULL);
        if (lube->object_get(vm, argv[0], "defaultPath", &v)) def_path = lube->str(v, NULL);
    }
    void *pool = ar_push();
    SEND(void (*)(id, SEL, signed char))(g_app, sel("activateIgnoringOtherApps:"), 1);
    id panel = send_id(cls("NSOpenPanel"), "openPanel");
    if (title) send_obj(panel, "setTitle:", ns_str(title));
    send_bool(panel, "setCanChooseFiles:", choose_files);
    send_bool(panel, "setCanChooseDirectories:", choose_dirs);
    send_bool(panel, "setAllowsMultipleSelection:", multiple);
    send_bool(panel, "setResolvesAliases:", 1);
    send_bool(panel, "setCanCreateDirectories:", 1);
    if (def_path && def_path[0]) {
        id u = SEND(id(*)(id, SEL, id))(cls("NSURL"), sel("fileURLWithPath:"), ns_str(def_path));
        if (u) send_obj(panel, "setDirectoryURL:", u);
    }
    long resp = SEND(long (*)(id, SEL))(panel, sel("runModal"));
    if (resp == 1) {
        id urls = send_id(panel, "URLs");
        unsigned long n = urls ? get_ulong(urls, "count") : 0;
        for (unsigned long i = 0; i < n; i++) {
            id u = SEND(id(*)(id, SEL, unsigned long))(urls, sel("objectAtIndex:"), i);
            const char *ps = utf8_of(send_id(u, "path"));
            if (ps && ps[0]) lube->list_push(out, lube->new_str(vm, ps, strlen(ps)));
        }
    }
    ar_pop(pool);
#else
    (void)argc; (void)argv;
#endif
    return out;
}

static LubeValue fn_dialog_save(LubeVM *vm, int argc, const LubeValue *argv) {
#if defined(__APPLE__)
    if (!ensure_cocoa()) return lube->new_str(vm, "", 0);
    const char *title = "Save As";
    const char *def_name = "Document1.docx";
    const char *def_path = NULL;
    if (argc >= 1 && lube->kind(argv[0]) == LUBE_OBJECT) {
        LubeValue v;
        if (lube->object_get(vm, argv[0], "title", &v)) title = lube->str(v, NULL);
        if (lube->object_get(vm, argv[0], "defaultName", &v)) def_name = lube->str(v, NULL);
        if (lube->object_get(vm, argv[0], "defaultPath", &v)) def_path = lube->str(v, NULL);
    }
    void *pool = ar_push();
    id panel = send_id(cls("NSSavePanel"), "savePanel");
    if (title) send_obj(panel, "setTitle:", ns_str(title));
    if (def_name) send_obj(panel, "setNameFieldStringValue:", ns_str(def_name));
    send_bool(panel, "setCanCreateDirectories:", 1);
    if (def_path && def_path[0]) {
        id u = SEND(id(*)(id, SEL, id))(cls("NSURL"), sel("fileURLWithPath:"), ns_str(def_path));
        if (u) send_obj(panel, "setDirectoryURL:", u);
    }
    LubeValue res = lube->new_str(vm, "", 0);
    long resp = SEND(long (*)(id, SEL))(panel, sel("runModal"));
    if (resp == 1) {
        id u = send_id(panel, "URL");
        const char *ps = u ? utf8_of(send_id(u, "path")) : "";
        if (ps && ps[0]) {
            lube->release(res);
            res = lube->new_str(vm, ps, strlen(ps));
        }
    }
    ar_pop(pool);
    return res;
#else
    (void)argc; (void)argv;
    return lube->new_str(vm, "", 0);
#endif
}

static void enrich_macos_gui_path(void) {
    const char *cur = getenv("PATH");
    if (!cur) cur = "/usr/bin:/bin:/usr/sbin:/sbin";
    const char *home = getenv("HOME");
    char extra[2048];
    if (home && home[0]) {
        snprintf(extra, sizeof(extra),
                 "/opt/homebrew/bin:/opt/homebrew/sbin:/usr/local/bin:/usr/local/sbin:"
                 "%s/.local/bin:%s/.lube/bin:/Applications/Lube Office.app/Contents/Resources/app/bin:%s",
                 home, home, cur);
    } else {
        snprintf(extra, sizeof(extra),
                 "/opt/homebrew/bin:/opt/homebrew/sbin:/usr/local/bin:/usr/local/sbin:"
                 "/Applications/Lube Office.app/Contents/Resources/app/bin:%s",
                 cur);
    }
    setenv("PATH", extra, 1);

#if defined(__APPLE__)
    char exe_raw[2048];
    uint32_t exe_sz = (uint32_t)sizeof(exe_raw);
    if (_NSGetExecutablePath(exe_raw, &exe_sz) == 0) {
        char exe_real[PATH_MAX];
        if (realpath(exe_raw, exe_real)) {
            char *slash = strrchr(exe_real, '/');
            if (slash) {
                *slash = '\0';
                char cand[PATH_MAX], cand_real[PATH_MAX], check[PATH_MAX];
                snprintf(cand, sizeof(cand), "%s/../Resources/app", exe_real);
                if (realpath(cand, cand_real)) {
                    snprintf(check, sizeof(check), "%s/ui/app.js", cand_real);
                    if (access(check, R_OK) == 0) setenv("LOFFICE_BUNDLE_APP", cand_real, 0);
                }
                snprintf(check, sizeof(check), "%s/ui/app.js", exe_real);
                if (access(check, R_OK) == 0) setenv("LOFFICE_BUNDLE_APP", exe_real, 0);
            }
        }
    }
#endif
}

LUBE_PLUGIN(loffice_os) {
    lube = api;
    if (api->version < 2) return -1;
    enrich_macos_gui_path();
    ev_lock = lube->lock_new();

    jnull_type = lube->type(plugin, "JsonNull", 1, NULL, jnull_describe);
    lube->function(plugin, "json_null", fn_json_null, 0, 0);
    lube->function(plugin, "json_parse", fn_json_parse, 1, 2);
    lube->function(plugin, "json_stringify", fn_json_stringify, 1, 2);

    lube->function(plugin, "base64_encode", fn_base64_encode, 1, 1);
    lube->function(plugin, "base64_decode", fn_base64_decode, 1, 1);
    lube->function(plugin, "sha256_hex", fn_sha256_hex, 1, 1);

    lube->function(plugin, "ws_accept_key", fn_ws_accept_key, 1, 1);
    lube->function(plugin, "ws_encode", fn_ws_encode, 1, 2);
    lube->function(plugin, "ws_decode", fn_ws_decode, 1, 1);
    lube->function(plugin, "mtime_ms", fn_mtime_ms, 1, 1);

    lube->function(plugin, "zip_read", fn_zip_read, 1, 1);
    lube->function(plugin, "zip_write", fn_zip_write, 1, 1);
    lube->function(plugin, "zip_write_file", fn_zip_write_file, 2, 2);
    lube->function(plugin, "xml_parse", fn_xml_parse, 1, 1);
    lube->function(plugin, "xml_escape", fn_xml_escape, 1, 1);
    lube->function(plugin, "script_run", fn_script_run, 1, 2);

    lube->function(plugin, "window_open", fn_window_open, 1, 4);
    lube->function(plugin, "window_pump", fn_window_pump, 0, 1);
    lube->function(plugin, "window_eval", fn_window_eval, 2, 2);
    lube->function(plugin, "window_set_title", fn_window_set_title, 2, 2);
    lube->function(plugin, "window_set_appearance", fn_window_set_appearance, 2, 5);
    lube->function(plugin, "window_action", fn_window_action, 2, 2);
    lube->function(plugin, "window_count", fn_window_count, 0, 0);
    lube->function(plugin, "window_snapshot", fn_window_snapshot, 2, 3);
    lube->function(plugin, "window_export_pdf", fn_window_export_pdf, 2, 2);
    lube->function(plugin, "menu_set", fn_menu_set, 1, 1);
    lube->function(plugin, "clipboard_get", fn_clipboard_get, 0, 0);
    lube->function(plugin, "clipboard_set", fn_clipboard_set, 1, 1);
    lube->function(plugin, "dialog_open", fn_dialog_open, 0, 1);
    lube->function(plugin, "dialog_save", fn_dialog_save, 0, 1);

    return LUBE_PLUGIN_API;
}
