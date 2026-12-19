"""
Server MCP lokal untuk AutoCAD Map 3D 2021 melalui COM Automation.

Fokus: mencari dan memvalidasi poligon bidang tanah pada file DWG yang sedang
terbuka, termasuk mencocokkannya dengan data surat ukur atau sertifikat (PDF).

Semua tool mengembalikan JSON ringkas (tanpa spasi dan tanpa field kosong)
agar hemat token di sisi AI client.
"""

from __future__ import annotations

import base64
import ctypes
import io
import json
import logging
import math
import re
import ssl
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Callable, Iterator, Literal, TypeVar

import pythoncom
import pywintypes
import win32com.client
from mcp.server.mcpserver import MCPServer
from mcp.types import ImageContent, TextContent, ToolAnnotations

# Server stdio memakai stdout untuk protokol, jadi log wajib ke stderr.
logging.basicConfig(
    stream=sys.stderr,
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
)
log = logging.getLogger("autocad-map3d")

mcp = MCPServer("autocad-map3d-bidang-tanah")

T = TypeVar("T")

# ---------------------------------------------------------------------------
# Konstanta
# ---------------------------------------------------------------------------

# HRESULT saat AutoCAD sedang sibuk (ada dialog terbuka atau perintah berjalan).
HR_SIBUK = {
    -2147418111,  # RPC_E_CALL_REJECTED (0x80010001)
    -2147417846,  # RPC_E_SERVERCALL_RETRYLATER (0x8001010A)
}
# HRESULT saat instance AutoCAD tidak ditemukan atau ProgID tidak terdaftar.
HR_TIDAK_ADA = {-2147221021, -2147221005}

PROGID_AUTOCAD = (
    "AutoCAD.Application.24",
    "AutoCAD.Application",
    "AutoCAD.Application.24.0",
)

POLA_HANDLE = re.compile(r"^[0-9A-Fa-f]+$")

# Tipe DXF dan ObjectName yang diperlakukan sebagai poligon bidang.
DXF_POLIGON = "LWPOLYLINE,POLYLINE"
OBJEK_POLIGON = {"AcDbPolyline", "AcDb2dPolyline", "AcDb3dPolyline"}

BATAS_UKURAN_PDF = 50 * 1024 * 1024  # 50 MB
BATAS_HTTP_DETIK = 10

# Katalog portal dan endpoint geospasial publik Indonesia.
KATALOG_GEOSPASIAL: dict[str, dict[str, Any]] = {
    "bhumi_atrbpn": {
        "nama": "BHUMI ATR/BPN",
        "url": "https://bhumi.atrbpn.go.id/peta",
        "jenis": "portal_web",
        "kegunaan": "Peta bidang tanah (NIB, nomor hak, luas, ZNT)",
    },
    "gistaru_atrbpn": {
        "nama": "GISTARU RTR & RDTR Interaktif",
        "url": "https://gistaru.atrbpn.go.id/rdtrinteraktif",
        "url_rtr": "https://gistaru.atrbpn.go.id/rtronline",
        "jenis": "portal_web",
        "kegunaan": "Pola ruang, struktur ruang, dan peraturan zonasi RDTR",
    },
    "big_inageoportal": {
        "nama": "Ina-Geoportal & Geoportal BIG",
        "url": "https://tanahair.indonesia.go.id",
        "url_geoportal": "https://geoportal.big.go.id",
        "jenis": "portal_web",
        "kegunaan": "Peta dasar RBI dan batas wilayah administrasi",
    },
    "esdm_air_tanah": {
        "nama": "ESDM - Zona Konservasi Air Tanah",
        "url": "https://geoportal.esdm.go.id/gis4/rest/services/Zona_Konservasi_Air_Tanah/MapServer/0",
        "jenis": "arcgis_rest",
        "kegunaan": "Cek zona konservasi air tanah dan cekungan air tanah (CAT)",
    },
    "esdm_karst": {
        "nama": "ESDM - Kawasan Bentang Alam Karst",
        "url": "https://geoportal.esdm.go.id/gis4/rest/services/BGE_GL/Kawasan_Bentang_Alam_Karst/MapServer/0",
        "jenis": "arcgis_rest",
        "kegunaan": "Cek tumpang tindih dengan kawasan lindung geologi karst",
    },
    "esdm_krb_gunung": {
        "nama": "ESDM - KRB Gunung Api",
        "url": "https://geoportal.esdm.go.id/gis4/rest/services/BGV_GA/KRB_Gunung_Api_Area/MapServer/0",
        "jenis": "arcgis_rest",
        "kegunaan": "Cek kawasan rawan bencana gunung api",
    },
    "esdm_momi": {
        "nama": "ESDM - Minerba One Map Indonesia (MOMI)",
        "url": "https://momi.minerba.esdm.go.id/gisserver/rest/services",
        "jenis": "arcgis_rest_direktori",
        "kegunaan": "Direktori layanan pertambangan dan WIUP",
    },
    "klhk_ruangkita": {
        "nama": "Ruang Kita / Geoportal KLHK",
        "url": "https://ruangkita.net",
        "jenis": "portal_web",
        "kegunaan": "Batas kawasan hutan, lahan gambut, dan tutupan lahan",
    },
    "bnpb_inarisk": {
        "nama": "InaRISK BNPB",
        "url": "https://inarisk.bnpb.go.id",
        "jenis": "portal_web",
        "kegunaan": "Indeks bahaya dan risiko bencana",
    },
    "ksp_inasdi": {
        "nama": "Portal Kebijakan Satu Peta (KSP)",
        "url": "https://portalksp.ina-sdi.or.id",
        "jenis": "portal_web",
        "kegunaan": "Integrasi peta lintas kementerian/lembaga",
    },
    "nominatim_osm": {
        "nama": "OpenStreetMap Nominatim",
        "url": "https://nominatim.openstreetmap.org",
        "jenis": "geocoder",
        "kegunaan": "Cari alamat/desa/kecamatan dan reverse-geocode koordinat",
    },
}

# Anotasi MCP agar client tahu tool mana yang aman dan mana yang mengubah DWG.
BACA = ToolAnnotations(readOnlyHint=True, destructiveHint=False, idempotentHint=True, openWorldHint=False)
UBAH = ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=False, openWorldHint=False)
HAPUS = ToolAnnotations(readOnlyHint=False, destructiveHint=True, idempotentHint=False, openWorldHint=False)


class GalatAutoCAD(RuntimeError):
    """Galat yang pesannya aman ditampilkan langsung ke pengguna."""


# ---------------------------------------------------------------------------
# Utilitas umum
# ---------------------------------------------------------------------------


def _buang_kosong(data: Any) -> Any:
    """Hapus nilai None, string kosong, list kosong, dan dict kosong secara rekursif."""
    if isinstance(data, dict):
        bersih = {k: _buang_kosong(v) for k, v in data.items()}
        return {k: v for k, v in bersih.items() if v not in (None, "", [], {})}
    if isinstance(data, list):
        return [_buang_kosong(v) for v in data]
    return data


def _json(data: dict[str, Any]) -> str:
    """Serialisasi JSON ringkas tanpa spasi untuk menghemat token."""
    return json.dumps(_buang_kosong(data), ensure_ascii=False, separators=(",", ":"))


def _r(nilai: float, digit: int = 3) -> float:
    return round(float(nilai), digit)


def _pesan_com(exc: pywintypes.com_error) -> str:
    """Terjemahkan galat COM menjadi pesan yang bisa ditindaklanjuti pengguna."""
    if exc.hresult in HR_SIBUK:
        return (
            "AutoCAD sedang sibuk: ada dialog terbuka, perintah yang masih berjalan, "
            "atau teks yang sedang diedit. Tekan ESC di AutoCAD, lalu coba lagi."
        )
    if exc.hresult in HR_TIDAK_ADA:
        return (
            "AutoCAD Map 3D 2021 tidak ditemukan. Pastikan aplikasinya sudah berjalan "
            "dan ada file DWG yang terbuka."
        )
    detail = exc.excepinfo[2] if exc.excepinfo and len(exc.excepinfo) > 2 else str(exc)
    return f"Galat COM ({hex(exc.hresult & 0xFFFFFFFF)}): {detail}"


def _coba_ulang(fungsi: Callable[[], T], ulang: int = 3, jeda: float = 0.25) -> T:
    """Jalankan operasi COM dan ulangi sebentar bila AutoCAD sedang sibuk."""
    for percobaan in range(ulang + 1):
        try:
            return fungsi()
        except pywintypes.com_error as exc:
            if exc.hresult in HR_SIBUK and percobaan < ulang:
                time.sleep(jeda * (percobaan + 1))
                continue
            raise
    raise GalatAutoCAD("Operasi COM gagal setelah beberapa kali dicoba.")


def _jalankan(fungsi: Callable[[], dict[str, Any]]) -> str:
    """Bungkus eksekusi tool dengan penanganan galat yang seragam."""
    try:
        return _json(fungsi())
    except GalatAutoCAD as exc:
        return _json({"ok": False, "pesan": str(exc)})
    except pywintypes.com_error as exc:
        log.warning("Galat COM: %s", exc)
        return _json({"ok": False, "pesan": _pesan_com(exc)})
    except Exception as exc:  # noqa: BLE001
        log.exception("Galat tak terduga")
        return _json({"ok": False, "pesan": f"Galat tak terduga: {exc}"})


def _cek_handle(handle: str) -> str:
    """Pastikan handle berupa heksadesimal sebelum dipakai di COM maupun AutoLISP."""
    bersih = handle.strip()
    if not bersih:
        raise GalatAutoCAD("Handle tidak boleh kosong.")
    if not POLA_HANDLE.fullmatch(bersih):
        raise GalatAutoCAD(f"Handle '{bersih}' tidak valid. Gunakan karakter heksadesimal (0-9, A-F).")
    return bersih.upper()


def _cek_warna(warna: int | None) -> None:
    if warna is not None and not 0 <= int(warna) <= 256:
        raise GalatAutoCAD("Warna harus kode ACI 0 sampai 256 (1 merah, 2 kuning, 3 hijau, 5 biru, 7 putih).")


# ---------------------------------------------------------------------------
# Geometri murni (tanpa COM, mudah diuji)
# ---------------------------------------------------------------------------


def _luas_shoelace(titik: list[tuple[float, float]]) -> float:
    """Luas poligon (nilai mutlak) dengan rumus shoelace, mengabaikan lengkung."""
    n = len(titik)
    if n < 3:
        return 0.0
    jumlah = 0.0
    for i in range(n):
        x0, y0 = titik[i]
        x1, y1 = titik[(i + 1) % n]
        jumlah += x0 * y1 - x1 * y0
    return abs(jumlah) / 2.0


def _pusat_poligon(titik: list[tuple[float, float]]) -> tuple[float, float]:
    """Centroid poligon. Bila luas mendekati nol, pakai rata-rata titik."""
    n = len(titik)
    if n == 0:
        return (0.0, 0.0)
    rata = (sum(p[0] for p in titik) / n, sum(p[1] for p in titik) / n)
    if n < 3:
        return rata

    luas2 = cx = cy = 0.0
    for i in range(n):
        x0, y0 = titik[i]
        x1, y1 = titik[(i + 1) % n]
        silang = x0 * y1 - x1 * y0
        luas2 += silang
        cx += (x0 + x1) * silang
        cy += (y0 + y1) * silang
    if abs(luas2) < 1e-9:
        return rata
    faktor = 1.0 / (3.0 * luas2)
    return (cx * faktor, cy * faktor)


def _titik_dalam_poligon(
    x: float, y: float, titik: list[tuple[float, float]], eps: float = 1e-9
) -> bool:
    """Ray casting. Titik yang tepat berada di garis batas dianggap di dalam."""
    n = len(titik)
    if n < 3:
        return False
    di_dalam = False
    for i in range(n):
        x1, y1 = titik[i]
        x2, y2 = titik[(i + 1) % n]
        dx, dy = x2 - x1, y2 - y1
        if abs((x - x1) * dy - (y - y1) * dx) <= eps and (
            min(x1, x2) - eps <= x <= max(x1, x2) + eps
            and min(y1, y2) - eps <= y <= max(y1, y2) + eps
        ):
            return True
        if (y1 > y) != (y2 > y) and x < x1 + (y - y1) * dx / dy:
            di_dalam = not di_dalam
    return di_dalam


def _panjang_sisi(titik: list[tuple[float, float]], digit: int = 2) -> list[float]:
    """Panjang sisi lurus antar titik berurutan pada poligon tertutup."""
    n = len(titik)
    return [
        round(math.hypot(titik[(i + 1) % n][0] - titik[i][0], titik[(i + 1) % n][1] - titik[i][1]), digit)
        for i in range(n)
    ]


def _cocokkan_sisi(harapan: list[float], aktual: list[float], toleransi: float) -> dict[str, Any]:
    """
    Pasangkan setiap panjang sisi dari dokumen dengan sisi DWG terdekat yang belum
    terpakai. Urutan sisi di surat ukur sering berbeda arah, jadi tidak dicocokkan berurutan.
    """
    sisa = list(aktual)
    rincian: list[list[float | None]] = []
    for s in harapan:
        if not sisa:
            rincian.append([s, None, None])
            continue
        j = min(range(len(sisa)), key=lambda k: abs(sisa[k] - s))
        a = sisa.pop(j)
        rincian.append([s, a, round(a - s, 3)])

    selisih = [abs(d[2]) for d in rincian if d[2] is not None]
    lolos = len(harapan) == len(aktual) and all(
        d[2] is not None and abs(d[2]) <= toleransi for d in rincian
    )
    hasil: dict[str, Any] = {
        "lolos": lolos,
        "jumlah_dokumen": len(harapan),
        "jumlah_dwg": len(aktual),
        "maks_selisih": round(max(selisih), 3) if selisih else None,
    }
    if not lolos:
        hasil["rincian"] = rincian  # [dokumen, dwg, selisih], hanya saat tidak lolos
    return hasil


def _hapus_titik_segaris(titik: list[tuple[float, float]], toleransi_derajat: float = 2.0) -> list[tuple[float, float]]:
    """
    Hapus titik tengah yang hampir segaris lurus dengan dua titik tetangganya,
    supaya poligon DWG yang punya vertex ekstra di sisi lurus tetap cocok dengan surat ukur.
    """
    hasil = list(titik)
    berubah = True
    while berubah and len(hasil) > 3:
        berubah = False
        baru: list[tuple[float, float]] = []
        n = len(hasil)
        for i in range(n):
            p_prev = hasil[(i - 1) % n]
            p_cur = hasil[i]
            p_next = hasil[(i + 1) % n]
            v1x, v1y = p_prev[0] - p_cur[0], p_prev[1] - p_cur[1]
            v2x, v2y = p_next[0] - p_cur[0], p_next[1] - p_cur[1]
            l1, l2 = math.hypot(v1x, v1y), math.hypot(v2x, v2y)
            if l1 < 1e-9 or l2 < 1e-9:
                berubah = True
                continue
            kos = max(-1.0, min(1.0, (v1x * v2x + v1y * v2y) / (l1 * l2)))
            sudut = math.degrees(math.acos(kos))
            if abs(180.0 - sudut) <= toleransi_derajat:
                berubah = True
                continue
            baru.append(p_cur)
        if len(baru) >= 3:
            hasil = baru
        else:
            break
    return hasil


def _sudut_dalam_poligon(titik: list[tuple[float, float]]) -> list[float]:
    """
    Hitung sudut dalam (0-360 derajat) di setiap vertex poligon tertutup.
    Sudut < 180 berarti cembung; > 180 berarti cekung (misalnya lekukan huruf L).
    """
    n = len(titik)
    if n < 3:
        return []
    luas2 = sum(
        titik[i][0] * titik[(i + 1) % n][1] - titik[(i + 1) % n][0] * titik[i][1]
        for i in range(n)
    )
    ccw = luas2 >= 0
    sudut: list[float] = []
    for i in range(n):
        p_prev = titik[(i - 1) % n]
        p_cur = titik[i]
        p_next = titik[(i + 1) % n]
        # Vektor ke prev dan ke next
        ux, uy = p_prev[0] - p_cur[0], p_prev[1] - p_cur[1]
        vx, vy = p_next[0] - p_cur[0], p_next[1] - p_cur[1]
        lu, lv = math.hypot(ux, uy), math.hypot(vx, vy)
        if lu < 1e-9 or lv < 1e-9:
            sudut.append(180.0)
            continue
        kos = max(-1.0, min(1.0, (ux * vx + uy * vy) / (lu * lv)))
        a = math.degrees(math.acos(kos))
        # Cross product (prev - cur) x (next - cur): untuk CCW, belok kiri (cekung) jika cross > 0
        silang = ux * vy - uy * vx
        cekung = (silang > 0) if ccw else (silang < 0)
        sudut.append(round(360.0 - a if cekung else a, 2))
    return sudut


def _rotasi_sisi_deg(
    titik_target: list[tuple[float, float]],
    titik_kand: list[tuple[float, float]],
    geser: int,
    terbalik: bool,
) -> float:
    """Estimasi sudut putar (derajat) dari poligon target ke poligon kandidat."""
    n = len(titik_target)
    t_sisi = (titik_target[1][0] - titik_target[0][0], titik_target[1][1] - titik_target[0][1])
    k_urut = list(reversed(titik_kand)) if terbalik else titik_kand
    p0 = k_urut[geser % n]
    p1 = k_urut[(geser + 1) % n]
    k_sisi = (p1[0] - p0[0], p1[1] - p0[1])
    selisih = math.degrees(math.atan2(k_sisi[1], k_sisi[0]) - math.atan2(t_sisi[1], t_sisi[0]))
    return round(selisih % 360.0, 1)


def _cocokkan_bentuk(
    sisi_target: list[float],
    sudut_target: list[float] | None,
    luas_target: float | None,
    sisi_kand: list[float],
    sudut_kand: list[float],
    luas_kand: float,
    izinkan_cermin: bool = True,
    titik_target: list[tuple[float, float]] | None = None,
    titik_kand: list[tuple[float, float]] | None = None,
) -> tuple[float, dict[str, Any]]:
    """
    Hitung skor kemiripan bentuk (0-100) yang tahan terhadap rotasi, titik awal
    berbeda (pergeseran siklik), dan urutan balik/cerminan.
    """
    n = len(sisi_target)
    if n != len(sisi_kand) or n < 3:
        return (0.0, {"alasan": "jumlah_sudut_berbeda"})

    arah_list: list[tuple[bool, list[float], list[float]]] = [(False, sisi_kand, sudut_kand)]
    if izinkan_cermin:
        # Membalik urutan poligon membalik urutan sisi dan sudut (cermin / CW vs CCW).
        arah_list.append((True, list(reversed(sisi_kand)), list(reversed(sudut_kand))))

    terbaik: dict[str, Any] | None = None
    for terbalik, s_k, sd_k in arah_list:
        for geser in range(n):
            s_geser = s_k[geser:] + s_k[:geser]
            selisih_sisi = [abs(a - b) for a, b in zip(sisi_target, s_geser)]
            galat_sisi_rel = sum(
                abs(a - b) / max(a, b, 1.0) for a, b in zip(sisi_target, s_geser)
            ) / n

            galat_sudut_rel = 0.0
            maks_sudut = None
            if sudut_target is not None and len(sudut_target) == n:
                # Jika arah poligon dibalik, sudut di vertex i berkorespondensi dengan posisi terbalik
                sd_geser = sd_k[geser:] + sd_k[:geser]
                selisih_sd = [abs(a - b) for a, b in zip(sudut_target, sd_geser)]
                maks_sudut = max(selisih_sd)
                galat_sudut_rel = sum(d / 180.0 for d in selisih_sd) / n

            galat_luas_rel = 0.0
            if luas_target and luas_target > 0:
                galat_luas_rel = abs(luas_kand - luas_target) / luas_target

            bobot_total = 0.55 * galat_sisi_rel + (0.35 * galat_sudut_rel if sudut_target else 0.0) + (
                0.25 * galat_luas_rel if luas_target else 0.0
            )
            pembagi = 0.55 + (0.35 if sudut_target else 0.0) + (0.25 if luas_target else 0.0)
            skor = max(0.0, round(100.0 * (1.0 - bobot_total / pembagi), 2))

            if terbaik is None or skor > terbaik["skor"]:
                terbaik = {
                    "skor": skor,
                    "terbalik": terbalik,
                    "geser_awal": geser,
                    "maks_selisih_sisi": round(max(selisih_sisi), 3),
                    "maks_selisih_sudut": round(maks_sudut, 2) if maks_sudut is not None else None,
                    "sisi_terurut": [round(v, 2) for v in s_geser],
                }

    assert terbaik is not None
    if titik_target and titik_kand and len(titik_target) == len(titik_kand):
        terbaik["rotasi_derajat"] = _rotasi_sisi_deg(
            titik_target, titik_kand, terbaik["geser_awal"], terbaik["terbalik"]
        )
    return (terbaik["skor"], terbaik)


def _jarak_titik_ke_segmen(
    px: float, py: float, x1: float, y1: float, x2: float, y2: float
) -> float:
    dx, dy = x2 - x1, y2 - y1
    panjang2 = dx * dx + dy * dy
    if panjang2 < 1e-12:
        return math.hypot(px - x1, py - y1)
    t = max(0.0, min(1.0, ((px - x1) * dx + (py - y1) * dy) / panjang2))
    return math.hypot(px - (x1 + t * dx), py - (y1 + t * dy))


def _orientasi(ax: float, ay: float, bx: float, by: float, cx: float, cy: float) -> float:
    return (bx - ax) * (cy - ay) - (by - ay) * (cx - ax)


def _segmen_berpotongan(
    a1: tuple[float, float], a2: tuple[float, float], b1: tuple[float, float], b2: tuple[float, float]
) -> bool:
    o1 = _orientasi(a1[0], a1[1], a2[0], a2[1], b1[0], b1[1])
    o2 = _orientasi(a1[0], a1[1], a2[0], a2[1], b2[0], b2[1])
    o3 = _orientasi(b1[0], b1[1], b2[0], b2[1], a1[0], a1[1])
    o4 = _orientasi(b1[0], b1[1], b2[0], b2[1], a2[0], a2[1])
    if (o1 > 0) != (o2 > 0) and (o3 > 0) != (o4 > 0):
        return True
    eps = 1e-9
    return (
        abs(o1) <= eps and min(a1[0], a2[0]) - eps <= b1[0] <= max(a1[0], a2[0]) + eps and min(a1[1], a2[1]) - eps <= b1[1] <= max(a1[1], a2[1]) + eps
    ) or (
        abs(o2) <= eps and min(a1[0], a2[0]) - eps <= b2[0] <= max(a1[0], a2[0]) + eps and min(a1[1], a2[1]) - eps <= b2[1] <= max(a1[1], a2[1]) + eps
    )


def _jarak_poligon(titik_a: list[tuple[float, float]], titik_b: list[tuple[float, float]]) -> float:
    """Jarak tepi terpendek antar dua poligon tertutup (0.0 jika bersinggungan/overlap)."""
    na, nb = len(titik_a), len(titik_b)
    terdekat = float("inf")
    for i in range(na):
        a1, a2 = titik_a[i], titik_a[(i + 1) % na]
        for j in range(nb):
            b1, b2 = titik_b[j], titik_b[(j + 1) % nb]
            if _segmen_berpotongan(a1, a2, b1, b2):
                return 0.0
            d = min(
                _jarak_titik_ke_segmen(a1[0], a1[1], b1[0], b1[1], b2[0], b2[1]),
                _jarak_titik_ke_segmen(a2[0], a2[1], b1[0], b1[1], b2[0], b2[1]),
                _jarak_titik_ke_segmen(b1[0], b1[1], a1[0], a1[1], a2[0], a2[1]),
                _jarak_titik_ke_segmen(b2[0], b2[1], a1[0], a1[1], a2[0], a2[1]),
            )
            if d < terdekat:
                terdekat = d
    return terdekat


def _arah_kompas(dx: float, dy: float) -> str:
    """Arah mata angin dari (dx, dy) dengan Utara = +Y dan Timur = +X."""
    sudut = math.degrees(math.atan2(dx, dy)) % 360.0
    arah = ("Utara", "Timur Laut", "Timur", "Tenggara", "Selatan", "Barat Daya", "Barat", "Barat Laut")
    return arah[int((sudut + 22.5) // 45) % 8]


def _bangun_poligon_dari_sisi(
    titik_awal: tuple[float, float],
    arah_awal_derajat: float,
    panjang_sisi: list[float],
    sudut_dalam: list[float] | None = None,
    arah_putar: Literal["ccw", "cw"] = "ccw",
) -> tuple[list[tuple[float, float]], float]:
    """
    Hitung koordinat titik sudut poligon dari patok awal, arah sisi pertama (derajat
    matematis dari +X), daftar panjang sisi, dan sudut dalam. Mengembalikan
    (daftar_titik, galat_penutup_m).
    """
    n = len(panjang_sisi)
    if n < 3:
        raise GalatAutoCAD("panjang_sisi minimal berisi 3 sisi.")
    if any(s <= 0 for s in panjang_sisi):
        raise GalatAutoCAD("Setiap panjang sisi harus lebih dari 0.")

    if sudut_dalam is None:
        sudut_sudut = [(n - 2) * 180.0 / n] * n
    else:
        if len(sudut_dalam) != n:
            raise GalatAutoCAD("Jumlah sudut_dalam harus sama dengan jumlah panjang_sisi.")
        sudut_sudut = [float(s) for s in sudut_dalam]

    x, y = float(titik_awal[0]), float(titik_awal[1])
    theta = math.radians(arah_awal_derajat)
    titik: list[tuple[float, float]] = [(x, y)]
    tanda = 1.0 if arah_putar == "ccw" else -1.0

    for i in range(n - 1):
        x += float(panjang_sisi[i]) * math.cos(theta)
        y += float(panjang_sisi[i]) * math.sin(theta)
        titik.append((x, y))
        theta += tanda * math.radians(180.0 - sudut_sudut[i + 1])

    x_akhir = x + float(panjang_sisi[-1]) * math.cos(theta)
    y_akhir = y + float(panjang_sisi[-1]) * math.sin(theta)
    galat_penutup = math.hypot(x_akhir - titik[0][0], y_akhir - titik[0][1])
    return (titik, galat_penutup)


def _poligon_tumpang_tindih(
    titik_a: list[tuple[float, float]], titik_b: list[tuple[float, float]]
) -> bool:
    """
    Cek apakah dua poligon bertumpang tindih secara area (berimpit di garis batas saja
    tidak dihitung sebagai tumpang tindih).
    """
    na, nb = len(titik_a), len(titik_b)
    # Cek perpotongan segmen sejati (tidak termasuk bersentuhan di ujung/garis batas)
    eps = 1e-4
    for i in range(na):
        a1, a2 = titik_a[i], titik_a[(i + 1) % na]
        for j in range(nb):
            b1, b2 = titik_b[j], titik_b[(j + 1) % nb]
            o1 = _orientasi(a1[0], a1[1], a2[0], a2[1], b1[0], b1[1])
            o2 = _orientasi(a1[0], a1[1], a2[0], a2[1], b2[0], b2[1])
            o3 = _orientasi(b1[0], b1[1], b2[0], b2[1], a1[0], a1[1])
            o4 = _orientasi(b1[0], b1[1], b2[0], b2[1], a2[0], a2[1])
            if (o1 > eps and o2 < -eps or o1 < -eps and o2 > eps) and (
                o3 > eps and o4 < -eps or o3 < -eps and o4 > eps
            ):
                return True

    # Cek pusat dan titik tengah sisi yang masuk jauh ke dalam poligon lain
    cx_a, cy_a = _pusat_poligon(titik_a)
    cx_b, cy_b = _pusat_poligon(titik_b)
    if _titik_dalam_poligon(cx_a, cy_a, titik_b, eps=-1e-3) or _titik_dalam_poligon(
        cx_b, cy_b, titik_a, eps=-1e-3
    ):
        return True
    return False


# ---------------------------------------------------------------------------
# Teks dan angka (tanpa COM)
# ---------------------------------------------------------------------------


def _bersihkan_mtext(mentah: str) -> str:
    """Buang kode format MText seperti {\\fArial|b0;...}, \\H0.8x;, \\P."""
    teks = mentah.replace("\\P", "\n").replace("\\~", " ")
    teks = re.sub(r"\\[A-Za-z][^;\\{}]*;", "", teks)
    return teks.replace("{", "").replace("}", "").strip()


def _token_angka(teks: str) -> list[str]:
    """Ambil setiap kelompok angka (boleh berpemisah . - /) sebagai digit saja."""
    return [re.sub(r"\D", "", t) for t in re.findall(r"\d[\d.\-/]*\d|\d", teks)]


def _pembuat_pencocok(kata_kunci: str, beda_huruf: bool = False) -> Callable[[str], bool]:
    """
    Buat fungsi pencocok teks. Kata kunci yang berupa nomor (NIB, nomor hak)
    dicocokkan berdasarkan digitnya saja, sehingga "10.05.04.07.00123" cocok dengan
    "1005040700123". Kata kunci lain dicocokkan sebagai potongan teks.
    """
    kunci = kata_kunci.strip()
    digit = re.sub(r"\D", "", kunci)
    if re.fullmatch(r"[\d\s.\-/]+", kunci) and len(digit) >= 5:
        return lambda teks: any(digit in token for token in _token_angka(teks))

    def _rapikan(s: str) -> str:
        s = " ".join(s.split())
        return s if beda_huruf else s.casefold()

    kunci_rapi = _rapikan(kunci)
    return lambda teks: kunci_rapi in _rapikan(teks)


def _angka_id(teks: str) -> float | None:
    """
    Ubah angka format Indonesia menjadi float.
    "1.234" -> 1234, "1.234,56" -> 1234.56, "12,5" -> 12.5, "12.50" -> 12.5.
    """
    s = teks.strip().rstrip(".,")
    if not s:
        return None
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def _unik(daftar: list[Any]) -> list[Any]:
    hasil: list[Any] = []
    for item in daftar:
        if item not in hasil:
            hasil.append(item)
    return hasil


def _urai_surat_ukur(teks: str) -> dict[str, Any]:
    """
    Ambil NIB, luas, nomor surat ukur, nomor hak, dan kandidat panjang sisi dari
    teks PDF. Pola dibuat longgar karena format dokumen BPN bervariasi; hasilnya
    perlu dibaca ulang oleh AI atau pengguna sebelum dipakai sebagai acuan final.
    """
    nib = _unik(
        [
            re.sub(r"\D", "", m)
            for m in re.findall(r"\bNIB\b[^\d\n]{0,12}(\d[\d.\s\-]{6,26}\d)", teks, re.IGNORECASE)
            if len(re.sub(r"\D", "", m)) >= 8
        ]
    )
    luas = _unik(
        [
            v
            for m in re.findall(
                r"luas[^\d\n]{0,30}?(\d[\d.,]*)\s*(?:m\s*2|m²|m\^2|meter\s+persegi)",
                teks,
                re.IGNORECASE,
            )
            if (v := _angka_id(m)) is not None and v > 0
        ]
    )
    nomor_su = _unik(
        re.findall(
            r"(?:surat\s+ukur|\bSU\b)[^\n\d]{0,20}?(?:no(?:mor|\.)?\s*[:.]?\s*)?(\d[\w./\-]{2,40})",
            teks,
            re.IGNORECASE,
        )
    )
    nomor_hak = _unik(
        re.findall(
            r"(?:hak\s+milik|hak\s+guna\s+bangunan|hak\s+pakai|\bHM\b|\bHGB\b)[^\n\d]{0,15}?(\d[\d./\-]{0,30})",
            teks,
            re.IGNORECASE,
        )
    )
    sisi = [
        v
        for m in re.findall(r"(?<![\d.,])(\d{1,4}[.,]\d{1,3})\s*m(?![²2a-zA-Z])", teks, re.IGNORECASE)
        if (v := _angka_id(m)) is not None and 0 < v < 10000
    ][:50]
    return {
        "nib": nib,
        "luas_m2": luas,
        "nomor_surat_ukur": nomor_su[:5],
        "nomor_hak": nomor_hak[:5],
        "kandidat_sisi_m": sisi,
    }


def _urai_halaman(spesifikasi: str, total: int) -> list[int]:
    """Ubah "1-3,5" menjadi indeks halaman berbasis nol. Kosong berarti semua halaman."""
    if not spesifikasi.strip():
        return list(range(total))
    hasil: list[int] = []
    for bagian in spesifikasi.split(","):
        bagian = bagian.strip()
        if not bagian:
            continue
        try:
            if "-" in bagian:
                awal_s, akhir_s = bagian.split("-", 1)
                awal, akhir = int(awal_s), int(akhir_s)
            else:
                awal = akhir = int(bagian)
        except ValueError as exc:
            raise GalatAutoCAD(f"Rentang halaman '{bagian}' tidak valid. Contoh: 1-3,5") from exc
        if awal < 1 or akhir < awal:
            raise GalatAutoCAD(f"Rentang halaman '{bagian}' tidak valid.")
        hasil.extend(i - 1 for i in range(awal, min(akhir, total) + 1))
    return _unik(hasil)


# ---------------------------------------------------------------------------
# Koneksi AutoCAD
# ---------------------------------------------------------------------------


def _ambil_autocad() -> Any:
    galat_terakhir: pywintypes.com_error | None = None
    for prog_id in PROGID_AUTOCAD:
        try:
            return win32com.client.GetActiveObject(prog_id)
        except pywintypes.com_error as exc:
            galat_terakhir = exc
            if exc.hresult in HR_TIDAK_ADA:
                continue
            raise
    if galat_terakhir is not None:
        raise galat_terakhir
    raise GalatAutoCAD("AutoCAD Map 3D 2021 tidak ditemukan.")


@contextmanager
def sesi_autocad() -> Iterator[tuple[Any, Any]]:
    """Inisialisasi COM di thread ini, lalu kembalikan (aplikasi, dokumen aktif)."""
    pythoncom.CoInitialize()
    try:
        try:
            acad = _coba_ulang(_ambil_autocad)
            if _coba_ulang(lambda: acad.Documents.Count) == 0:
                raise GalatAutoCAD("AutoCAD sudah terbuka, tetapi belum ada file DWG yang dibuka.")
            doc = _coba_ulang(lambda: acad.ActiveDocument)
            _coba_ulang(lambda: doc.Name)
        except pywintypes.com_error as exc:
            raise GalatAutoCAD(_pesan_com(exc)) from exc
        yield acad, doc
    finally:
        pythoncom.CoUninitialize()


@contextmanager
def tanda_undo(doc: Any) -> Iterator[None]:
    """Satukan perubahan dalam satu langkah Undo, sehingga cukup satu kali Ctrl+Z."""
    dimulai = False
    try:
        doc.StartUndoMark()
        dimulai = True
    except Exception:  # noqa: BLE001
        pass
    try:
        yield
    finally:
        if dimulai:
            try:
                doc.EndUndoMark()
            except Exception:  # noqa: BLE001
                pass


def _ambil_objek(doc: Any, handle: str) -> tuple[str, Any]:
    h = _cek_handle(handle)
    try:
        return h, _coba_ulang(lambda: doc.HandleToObject(h))
    except pywintypes.com_error as exc:
        if exc.hresult in HR_SIBUK:
            raise
        raise GalatAutoCAD(f"Objek dengan handle '{h}' tidak ditemukan di DWG aktif.") from exc


def _varian_titik(x: float, y: float, z: float = 0.0) -> Any:
    return win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, (float(x), float(y), float(z)))


def _pilih(doc: Any, tipe_dxf: str, layer: str = "", kotak: tuple[float, float, float, float] | None = None) -> list[Any]:
    """
    Ambil entitas ModelSpace lewat SelectionSet terfilter. Filter layer mendukung
    wildcard AutoCAD (contoh "BIDANG*"). Bila `kotak` diisi, AutoCAD sendiri yang
    menyaring titik sisip di dalam kotak, sehingga jauh lebih ringan di DWG besar.
    Jika filter kotak ditolak, otomatis kembali ke pemindaian penuh.
    """

    def _seleksi(pakai_kotak: bool) -> list[Any]:
        ss = _coba_ulang(lambda: doc.SelectionSets.Add(f"MCP_{uuid.uuid4().hex[:8]}"))
        try:
            kode: list[int] = [0, 410]
            nilai: list[Any] = [tipe_dxf, "Model"]
            if layer.strip():
                kode.append(8)
                nilai.append(layer.strip())
            if pakai_kotak and kotak:
                x1, y1, x2, y2 = kotak
                kode += [-4, 10, -4, 10]
                nilai += [">,>,*", _varian_titik(x1, y1), "<,<,*", _varian_titik(x2, y2)]
            f_kode = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_I2, kode)
            f_nilai = win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, nilai)
            _coba_ulang(lambda: ss.Select(5, None, None, f_kode, f_nilai))  # 5 = acSelectionSetAll
            return [ss.Item(i) for i in range(ss.Count)]
        finally:
            try:
                ss.Delete()
            except Exception:  # noqa: BLE001
                pass

    if kotak:
        try:
            return _seleksi(True)
        except pywintypes.com_error as exc:
            if exc.hresult in HR_SIBUK:
                raise
            log.info("Filter kotak ditolak AutoCAD, beralih ke pemindaian penuh: %s", exc)
    return _seleksi(False)


def _fokus_jendela(acad: Any) -> None:
    """Bawa jendela AutoCAD ke depan."""
    try:
        hwnd = int(acad.HWND)
        if hwnd:
            user32 = ctypes.windll.user32
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            user32.SetForegroundWindow(hwnd)
    except Exception:  # noqa: BLE001
        pass


def _kotak_objek(ent: Any) -> tuple[float, float, float, float] | None:
    try:
        p_min, p_maks = ent.GetBoundingBox()
        return (float(p_min[0]), float(p_min[1]), float(p_maks[0]), float(p_maks[1]))
    except Exception:  # noqa: BLE001
        return None


def _zoom_ke(acad: Any, doc: Any, ent: Any, h: str, pilih: bool, fokus: bool) -> dict[str, Any]:
    kotak = _kotak_objek(ent)
    if kotak is None:
        raise GalatAutoCAD(f"Batas objek '{h}' tidak bisa dibaca, zoom dibatalkan.")
    x1, y1, x2, y2 = kotak
    jarak = max(max(x2 - x1, y2 - y1) * 0.25, 5.0)
    acad.ZoomWindow(_varian_titik(x1 - jarak, y1 - jarak), _varian_titik(x2 + jarak, y2 + jarak))
    ent.Highlight(True)
    terpilih = False
    if pilih:
        try:
            doc.SendCommand(f'\x03\x03(sssetfirst nil (ssadd (handent "{h}"))) ')
            terpilih = True
        except pywintypes.com_error:
            pass
    if fokus:
        _fokus_jendela(acad)
    return {"zoom": True, "terpilih": terpilih}


def _posisi_teks(ent: Any) -> tuple[float, float]:
    """
    Posisi teks yang sebenarnya. TEXT atau atribut yang rata tengah/kanan menyimpan
    posisi di TextAlignmentPoint, sedangkan InsertionPoint-nya bisa (0,0).
    """
    if ent.ObjectName in ("AcDbText", "AcDbAttribute"):
        try:
            if int(ent.HorizontalAlignment) != 0 or int(ent.VerticalAlignment) != 0:
                p = ent.TextAlignmentPoint
                if abs(float(p[0])) > 1e-9 or abs(float(p[1])) > 1e-9:
                    return (float(p[0]), float(p[1]))
        except Exception:  # noqa: BLE001
            pass
    p = ent.InsertionPoint
    return (float(p[0]), float(p[1]))


def _kumpulkan_teks(
    doc: Any,
    layer: str = "",
    kotak: tuple[float, float, float, float] | None = None,
    cocok: Callable[[str], bool] | None = None,
) -> list[dict[str, Any]]:
    """
    Kumpulkan TEXT, MTEXT, dan atribut blok. Isi teks dicocokkan lebih dulu, baru
    posisinya dibaca, agar panggilan COM tidak terbuang untuk teks yang tidak relevan.
    """
    hasil: list[dict[str, Any]] = []
    for ent in _pilih(doc, "TEXT,MTEXT,INSERT", layer, kotak):
        nama = ent.ObjectName
        if nama == "AcDbBlockReference":
            try:
                if not ent.HasAttributes:
                    continue
                atribut = ent.GetAttributes()
            except Exception:  # noqa: BLE001
                continue
            for a in atribut:
                isi = str(a.TextString).strip()
                if not isi or (cocok and not cocok(isi)):
                    continue
                x, y = _posisi_teks(a)
                hasil.append(
                    {"h": ent.Handle, "jenis": "atribut", "tag": a.TagString, "teks": isi, "layer": ent.Layer, "x": x, "y": y}
                )
            continue

        mentah = str(ent.TextString)
        isi = _bersihkan_mtext(mentah) if nama == "AcDbMText" else mentah.strip()
        if not isi or (cocok and not cocok(isi)):
            continue
        x, y = _posisi_teks(ent)
        hasil.append(
            {"h": ent.Handle, "jenis": "mteks" if nama == "AcDbMText" else "teks", "teks": isi, "layer": ent.Layer, "x": x, "y": y}
        )
    return hasil


def _teks_keluaran(t: dict[str, Any], jarak: float | None = None) -> dict[str, Any]:
    keluaran = {
        "h": t["h"],
        "teks": t["teks"],
        "jenis": t["jenis"],
        "tag": t.get("tag"),
        "layer": t["layer"],
        "xy": [_r(t["x"]), _r(t["y"])],
    }
    if jarak is not None:
        keluaran["jarak"] = _r(jarak, 2)
    return keluaran


# ---------------------------------------------------------------------------
# Poligon bidang
# ---------------------------------------------------------------------------


class Poligon:
    """Poligon bidang dengan pembacaan properti COM yang malas (lazy) dan di-cache."""

    __slots__ = ("ent", "titik", "kotak", "ujung_berimpit", "_luas", "_h", "_layer")

    def __init__(self, ent: Any, titik: list[tuple[float, float]], ujung_berimpit: bool) -> None:
        self.ent = ent
        self.titik = titik
        self.ujung_berimpit = ujung_berimpit
        xs = [p[0] for p in titik]
        ys = [p[1] for p in titik]
        self.kotak = (min(xs), min(ys), max(xs), max(ys))
        self._luas: float | None = None
        self._h: str | None = None
        self._layer: str | None = None

    @property
    def luas(self) -> float:
        if self._luas is None:
            try:
                self._luas = float(self.ent.Area)
            except Exception:  # noqa: BLE001
                self._luas = _luas_shoelace(self.titik)
        return self._luas

    @property
    def h(self) -> str:
        if self._h is None:
            self._h = str(self.ent.Handle)
        return self._h

    @property
    def layer(self) -> str:
        if self._layer is None:
            self._layer = str(self.ent.Layer)
        return self._layer

    @property
    def lengkung(self) -> bool:
        """Deteksi segmen lengkung dari selisih luas AutoCAD dan luas garis lurus (tanpa GetBulge per titik)."""
        return abs(self.luas - _luas_shoelace(self.titik)) > max(1e-4, self.luas * 1e-6)

    def memuat(self, x: float, y: float) -> bool:
        x1, y1, x2, y2 = self.kotak
        if not (x1 - 1e-6 <= x <= x2 + 1e-6 and y1 - 1e-6 <= y <= y2 + 1e-6):
            return False
        return _titik_dalam_poligon(x, y, self.titik)

    def ringkas(self, detail: bool = False) -> dict[str, Any]:
        cx, cy = _pusat_poligon(self.titik)
        data: dict[str, Any] = {
            "h": self.h,
            "layer": self.layer,
            "luas": _r(self.luas, 2),
            "pusat": [_r(cx), _r(cy)],
            "titik": len(self.titik),
            "lengkung": True if self.lengkung else None,
            "ujung_berimpit": True if self.ujung_berimpit else None,
        }
        if detail:
            x1, y1, x2, y2 = self.kotak
            data["sisi"] = _panjang_sisi(self.titik)
            data["kotak"] = [_r(x1), _r(y1), _r(x2), _r(y2)]
        return data


def _titik_polyline(ent: Any) -> list[tuple[float, float]]:
    koordinat = ent.Coordinates
    langkah = 2 if ent.ObjectName == "AcDbPolyline" else 3
    return [(float(koordinat[i]), float(koordinat[i + 1])) for i in range(0, len(koordinat) - langkah + 1, langkah)]


def _buat_poligon(ent: Any) -> Poligon | None:
    """
    Ubah entitas menjadi Poligon bila tertutup. Polyline yang tidak ditandai Closed
    tetapi titik awal dan akhirnya berimpit (umum di data ukur) juga diterima.
    """
    if ent.ObjectName not in OBJEK_POLIGON:
        return None
    try:
        tertutup = bool(ent.Closed)
        titik = _titik_polyline(ent)
    except Exception:  # noqa: BLE001
        return None
    berimpit = len(titik) >= 4 and math.hypot(titik[0][0] - titik[-1][0], titik[0][1] - titik[-1][1]) < 1e-6
    if berimpit:
        titik = titik[:-1]
    if not (tertutup or berimpit) or len(titik) < 3:
        return None
    return Poligon(ent, titik, berimpit and not tertutup)


def _muat_poligon(doc: Any, layer: str = "") -> list[Poligon]:
    return [p for ent in _pilih(doc, DXF_POLIGON, layer) if (p := _buat_poligon(ent)) is not None]


# ---------------------------------------------------------------------------
# PDF
# ---------------------------------------------------------------------------


def _baca_teks_pdf(file_pdf: str, halaman: str = "") -> tuple[str, int, list[int]]:
    jalur = Path(file_pdf.strip().strip('"')).expanduser()
    if not jalur.is_file():
        raise GalatAutoCAD(f"File PDF tidak ditemukan: {jalur}")
    if jalur.suffix.lower() != ".pdf":
        raise GalatAutoCAD("File harus berekstensi .pdf.")
    if jalur.stat().st_size > BATAS_UKURAN_PDF:
        raise GalatAutoCAD("Ukuran PDF melebihi 50 MB.")
    try:
        from pypdf import PdfReader
    except ImportError as exc:
        raise GalatAutoCAD("Pustaka pypdf belum terpasang. Jalankan: pip install pypdf") from exc

    pembaca = PdfReader(str(jalur))
    if pembaca.is_encrypted:
        try:
            pembaca.decrypt("")
        except Exception as exc:  # noqa: BLE001
            raise GalatAutoCAD("PDF terkunci kata sandi dan tidak bisa dibaca.") from exc
    total = len(pembaca.pages)
    indeks = _urai_halaman(halaman, total)
    teks = "\n".join((pembaca.pages[i].extract_text() or "") for i in indeks)
    return teks, total, indeks


def _optimalkan_gambar_jpeg(data_mentah: bytes, maks_sisi: int = 1600) -> bytes:
    """Ubah gambar scan (PNG/TIFF/JPEG) menjadi JPEG terkompresi agar ringan dikirim."""
    try:
        from PIL import Image, ImageOps

        with Image.open(io.BytesIO(data_mentah)) as img:
            img = ImageOps.exif_transpose(img)
            if img.mode != "RGB":
                img = img.convert("RGB")
            w, h = img.size
            if max(w, h) > maks_sisi:
                skala = maks_sisi / float(max(w, h))
                img = img.resize((max(1, int(w * skala)), max(1, int(h * skala))), Image.Resampling.LANCZOS)
            keluar = io.BytesIO()
            img.save(keluar, format="JPEG", quality=82, optimize=True)
            return keluar.getvalue()
    except ImportError:
        if data_mentah.startswith(b"\xff\xd8"):
            return data_mentah
        raise GalatAutoCAD("Pustaka Pillow belum terpasang untuk memproses gambar scan. Jalankan: pip install Pillow")


def _ekstrak_gambar_pdf(file_pdf: str, indeks: list[int], maks_gambar: int = 3) -> list[bytes]:
    """Ekstrak gambar halaman dari PDF hasil scan (foto) sebagai daftar byte JPEG."""
    jalur = Path(file_pdf.strip().strip('"')).expanduser()
    gambar: list[bytes] = []
    try:
        from pypdf import PdfReader

        pembaca = PdfReader(str(jalur))
        if pembaca.is_encrypted:
            pembaca.decrypt("")
        for i in indeks:
            for item in pembaca.pages[i].images:
                try:
                    gambar.append(_optimalkan_gambar_jpeg(item.data))
                except Exception:  # noqa: BLE001
                    continue
                if len(gambar) >= maks_gambar:
                    return gambar
    except Exception:  # noqa: BLE001
        pass

    if not gambar:
        try:
            import fitz  # type: ignore

            with fitz.open(str(jalur)) as doc_pdf:
                for i in indeks:
                    pix = doc_pdf[i].get_pixmap(dpi=150)
                    gambar.append(_optimalkan_gambar_jpeg(pix.tobytes("jpeg")))
                    if len(gambar) >= maks_gambar:
                        break
        except ImportError:
            pass
    return gambar


def _ocr_windows_gambar(daftar_jpeg: list[bytes]) -> str:
    """
    Jalankan OCR bawaan Windows 10/11 (Windows.Media.Ocr) pada gambar scan tanpa
    memerlukan paket eksternal. Mengembalikan string kosong bila tidak tersedia.
    """
    if not daftar_jpeg or sys.platform != "win32":
        return ""
    ps_script = r"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime] | Out-Null
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
})[0]
function Await-WinRT($op, [Type]$type) {
    $task = $asTaskGeneric.MakeGenericMethod($type).Invoke($null, @($op))
    $task.Wait() | Out-Null
    return $task.Result
}
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if (-not $engine) { exit 0 }
foreach ($path in $args) {
    $file = Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])
    $stream = Await-WinRT ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $decoder = Await-WinRT ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = Await-WinRT ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $res = Await-WinRT ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    Write-Output $res.Text
}
"""
    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            paths: list[str] = []
            for idx, data in enumerate(daftar_jpeg):
                p = Path(tmpdir) / f"hal_{idx}.jpg"
                p.write_bytes(data)
                paths.append(str(p))
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-Command", ps_script, *paths],
                capture_output=True,
                text=True,
                timeout=15,
                check=False,
            )
            return proc.stdout.strip() if proc.returncode == 0 else ""
    except Exception:  # noqa: BLE001
        return ""


# ---------------------------------------------------------------------------
# Tool: informasi dan pencarian (hanya membaca)
# ---------------------------------------------------------------------------


@mcp.tool(annotations=BACA, structured_output=False)
def info_gambar(tampilkan_layer: bool = False, saring_layer: str = "") -> str:
    """
    Cek koneksi ke AutoCAD dan tampilkan nama file DWG aktif beserta jumlah layer.

    Args:
        tampilkan_layer: True untuk ikut mengirim daftar nama layer (maks. 200).
        saring_layer: Potongan nama layer untuk menyaring daftar, tidak peka huruf besar/kecil.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            nama_layer = [lyr.Name for lyr in doc.Layers]
            data: dict[str, Any] = {
                "ok": True,
                "dwg": doc.Name,
                "path": doc.FullName or "(belum disimpan)",
                "jumlah_layer": len(nama_layer),
            }
            if tampilkan_layer or saring_layer.strip():
                kunci = saring_layer.strip().casefold()
                cocok = [n for n in nama_layer if kunci in n.casefold()]
                data["layer"] = cocok[:200]
                data["layer_terpotong"] = True if len(cocok) > 200 else None
            return data

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def cari_bidang_luas(
    luas_target: float,
    toleransi_persen: float = 5.0,
    layer: str = "",
    batas: int = 10,
    detail: bool = False,
) -> str:
    """
    Cari poligon tertutup yang luasnya mendekati luas_target, diurutkan dari selisih terkecil.

    Args:
        luas_target: Luas acuan dalam satuan DWG (umumnya m2).
        toleransi_persen: Batas selisih luas dalam persen.
        layer: Filter layer, mendukung wildcard AutoCAD seperti "BIDANG*".
        batas: Jumlah kandidat maksimum yang dikirim.
        detail: True untuk ikut mengirim panjang sisi dan kotak batas tiap kandidat.
    """
    if luas_target <= 0:
        return _json({"ok": False, "pesan": "luas_target harus lebih dari 0."})
    if toleransi_persen < 0 or batas < 1:
        return _json({"ok": False, "pesan": "toleransi_persen tidak boleh negatif dan batas minimal 1."})

    minimum = luas_target * (1 - toleransi_persen / 100)
    maksimum = luas_target * (1 + toleransi_persen / 100)

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            cocok = [p for p in _muat_poligon(doc, layer) if minimum <= p.luas <= maksimum]
            cocok.sort(key=lambda p: abs(p.luas - luas_target))
            kandidat = []
            for p in cocok[:batas]:
                data = p.ringkas(detail)
                data["selisih_persen"] = _r(abs(p.luas - luas_target) / luas_target * 100, 2)
                kandidat.append(data)
            return {
                "ok": True,
                "rentang": [_r(minimum, 2), _r(maksimum, 2)],
                "total": len(cocok),
                "terpotong": True if len(cocok) > batas else None,
                "kandidat": kandidat,
            }

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def cari_bidang_di_titik(x: float, y: float, layer: str = "", detail: bool = False) -> str:
    """
    Cari poligon tertutup yang memuat titik (x, y). Hasil diurutkan dari luas terkecil,
    sehingga bidang paling dalam muncul pertama.

    Args:
        x: Koordinat X titik.
        y: Koordinat Y titik.
        layer: Filter layer, mendukung wildcard AutoCAD.
        detail: True untuk ikut mengirim panjang sisi dan kotak batas.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            cocok = [p for p in _muat_poligon(doc, layer) if p.memuat(x, y)]
            cocok.sort(key=lambda p: p.luas)
            return {"ok": True, "total": len(cocok), "bidang": [p.ringkas(detail) for p in cocok[:20]]}

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def cari_teks(kata_kunci: str, layer: str = "", batas: int = 20, beda_huruf: bool = False) -> str:
    """
    Cari TEXT, MTEXT, dan atribut blok yang memuat kata kunci, misalnya NIB, nomor hak,
    nama jalan, atau nama pemilik. Kata kunci berupa nomor dicocokkan per digit, jadi
    titik atau strip pemisah tidak berpengaruh.

    Args:
        kata_kunci: Teks atau nomor yang dicari.
        layer: Filter layer, mendukung wildcard AutoCAD.
        batas: Jumlah hasil maksimum.
        beda_huruf: True agar huruf besar dan kecil dibedakan.
    """
    if not kata_kunci.strip():
        return _json({"ok": False, "pesan": "kata_kunci tidak boleh kosong."})
    if batas < 1:
        return _json({"ok": False, "pesan": "batas minimal 1."})

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            hasil = _kumpulkan_teks(doc, layer, cocok=_pembuat_pencocok(kata_kunci, beda_huruf))
            return {
                "ok": True,
                "total": len(hasil),
                "terpotong": True if len(hasil) > batas else None,
                "teks": [_teks_keluaran(t) for t in hasil[:batas]],
            }

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def teks_sekitar(x: float, y: float, radius: float = 50.0, batas: int = 30) -> str:
    """
    Tampilkan teks dan atribut blok dalam radius tertentu dari titik (x, y), diurutkan
    dari yang terdekat. Berguna untuk memeriksa NIB, nama jalan, atau batas tetangga.

    Args:
        x: Koordinat X pusat.
        y: Koordinat Y pusat.
        radius: Jari-jari pencarian dalam satuan DWG.
        batas: Jumlah hasil maksimum.
    """
    if radius <= 0 or batas < 1:
        return _json({"ok": False, "pesan": "radius harus lebih dari 0 dan batas minimal 1."})

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            # Kotak diperlebar agar atribut blok yang bergeser dari titik sisip bloknya tetap terjangkau.
            lebar = radius * 2
            kotak = (x - lebar, y - lebar, x + lebar, y + lebar)
            hasil = []
            for t in _kumpulkan_teks(doc, kotak=kotak):
                jarak = math.hypot(t["x"] - x, t["y"] - y)
                if jarak <= radius:
                    hasil.append((jarak, t))
            hasil.sort(key=lambda item: item[0])
            return {
                "ok": True,
                "total": len(hasil),
                "terpotong": True if len(hasil) > batas else None,
                "teks": [_teks_keluaran(t, j) for j, t in hasil[:batas]],
            }

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def detail_objek(handle: str, sertakan_titik: bool = True) -> str:
    """
    Tampilkan properti lengkap sebuah objek: luas, panjang sisi, dan titik sudut untuk
    polyline; isi atribut untuk blok; isi dan posisi untuk teks.

    Args:
        handle: Entity Handle objek (heksadesimal).
        sertakan_titik: False untuk tidak mengirim daftar koordinat titik sudut.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            h, ent = _ambil_objek(doc, handle)
            nama = ent.ObjectName
            data: dict[str, Any] = {"ok": True, "h": h, "objek": nama, "layer": ent.Layer, "warna": int(ent.Color)}
            kotak = _kotak_objek(ent)
            if kotak:
                data["kotak"] = [_r(v) for v in kotak]

            if nama in OBJEK_POLIGON:
                titik = _titik_polyline(ent)
                p = _buat_poligon(ent)
                data["tertutup"] = p is not None
                data["panjang"] = _r(ent.Length, 2)
                if p is not None:
                    data.update(p.ringkas(detail=True))
                else:
                    data["titik"] = len(titik)
                if sertakan_titik:
                    data["koordinat"] = [[_r(px), _r(py)] for px, py in (p.titik if p else titik)]
            elif nama in ("AcDbText", "AcDbMText"):
                mentah = str(ent.TextString)
                x, y = _posisi_teks(ent)
                data["teks"] = _bersihkan_mtext(mentah) if nama == "AcDbMText" else mentah.strip()
                data["xy"] = [_r(x), _r(y)]
                data["tinggi"] = _r(ent.Height, 2)
            elif nama == "AcDbBlockReference":
                try:
                    data["blok"] = ent.EffectiveName
                except Exception:  # noqa: BLE001
                    data["blok"] = ent.Name
                if ent.HasAttributes:
                    data["atribut"] = {a.TagString: str(a.TextString).strip() for a in ent.GetAttributes()}
            elif nama == "AcDbLine":
                a, b = ent.StartPoint, ent.EndPoint
                data["dari"] = [_r(a[0]), _r(a[1])]
                data["ke"] = [_r(b[0]), _r(b[1])]
                data["panjang"] = _r(ent.Length, 2)
            elif nama == "AcDbCircle":
                c = ent.Center
                data["pusat"] = [_r(c[0]), _r(c[1])]
                data["radius"] = _r(ent.Radius)
                data["luas"] = _r(ent.Area, 2)
            return data

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def zoom_objek(handle: str, pilih: bool = True, fokus: bool = True) -> str:
    """
    Zoom ke objek dan tandai objeknya di layar AutoCAD untuk pemeriksaan visual.

    Args:
        handle: Entity Handle objek.
        pilih: True untuk memilih objek sehingga grip-nya tampil.
        fokus: True untuk membawa jendela AutoCAD ke depan.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (acad, doc):
            h, ent = _ambil_objek(doc, handle)
            return {"ok": True, "h": h, "objek": ent.ObjectName, **_zoom_ke(acad, doc, ent, h, pilih, fokus)}

    return _jalankan(_eksekusi)


# ---------------------------------------------------------------------------
# Tool: PDF dan validasi
# ---------------------------------------------------------------------------


@mcp.tool(annotations=BACA, structured_output=False)
def baca_pdf_surat_ukur(
    file_pdf: str,
    halaman: str = "",
    sertakan_teks: bool = False,
    maks_gambar: int = 3,
) -> list[TextContent | ImageContent]:
    """
    Baca PDF surat ukur atau sertifikat, baik yang berbasis teks maupun hasil foto
    scan. Untuk PDF berbasis teks, mengembalikan NIB, luas, nomor surat ukur, dan
    kandidat panjang sisi. Untuk PDF hasil scan, menjalankan OCR Windows dan juga
    mengirim gambar halaman langsung agar AI dapat membaca angka sisi dan sketsanya.

    Args:
        file_pdf: Path lengkap file PDF.
        halaman: Halaman yang dibaca, contoh "1" atau "1-3,5". Kosong berarti semua.
        sertakan_teks: True untuk ikut mengirim teks mentah (maks. 3000 karakter).
        maks_gambar: Jumlah maksimum gambar scan yang dikirim saat PDF berupa foto.
    """
    try:
        teks, total, indeks = _baca_teks_pdf(file_pdf, halaman)
        if len(teks.strip()) >= 20:
            data: dict[str, Any] = {
                "ok": True,
                "sumber": "teks_pdf",
                "jumlah_halaman": total,
                "halaman_dibaca": [i + 1 for i in indeks],
                **_urai_surat_ukur(teks),
                "catatan": "Hasil ekstraksi pola teks. Periksa ulang sebelum dijadikan acuan.",
            }
            if sertakan_teks:
                data["teks"] = teks[:3000]
                data["teks_terpotong"] = True if len(teks) > 3000 else None
            return [TextContent(type="text", text=_json(data))]

        # PDF hasil foto scan: ekstrak gambar halaman + jalankan OCR Windows
        gambar_list = _ekstrak_gambar_pdf(file_pdf, indeks, maks_gambar=max(1, maks_gambar))
        if not gambar_list:
            return [
                TextContent(
                    type="text",
                    text=_json(
                        {
                            "ok": False,
                            "jumlah_halaman": total,
                            "pesan": (
                                "PDF tidak memiliki lapisan teks dan gambar di dalamnya gagal diekstrak. "
                                "Buka file PDF langsung di AI client atau pasang pymupdf (pip install pymupdf)."
                            ),
                        }
                    ),
                )
            ]

        teks_ocr = _ocr_windows_gambar(gambar_list)
        info_ocr = _urai_surat_ukur(teks_ocr) if teks_ocr else {}
        data_scan: dict[str, Any] = {
            "ok": True,
            "sumber": "foto_scan",
            "jumlah_halaman": total,
            "halaman_dibaca": [i + 1 for i in indeks],
            "jumlah_gambar": len(gambar_list),
            **info_ocr,
            "catatan": (
                "PDF hasil foto scan. Gambar halaman dilampirkan agar Anda dapat membaca "
                "langsung NIB, luas, bentuk sketsa, panjang sisi, dan nama tetangga."
            ),
        }
        if sertakan_teks and teks_ocr:
            data_scan["teks_ocr"] = teks_ocr[:3000]

        konten: list[TextContent | ImageContent] = [TextContent(type="text", text=_json(data_scan))]
        for g in gambar_list:
            konten.append(
                ImageContent(
                    type="image",
                    data=base64.b64encode(g).decode("ascii"),
                    mime_type="image/jpeg",
                )
            )
        return konten
    except GalatAutoCAD as exc:
        return [TextContent(type="text", text=_json({"ok": False, "pesan": str(exc)}))]
    except Exception as exc:  # noqa: BLE001
        log.exception("Galat membaca PDF")
        return [TextContent(type="text", text=_json({"ok": False, "pesan": f"Galat membaca PDF: {exc}"}))]


@mcp.tool(annotations=BACA, structured_output=False)
def validasi_bidang(
    kata_kunci: str = "",
    luas_target: float = 0.0,
    toleransi_persen: float = 2.0,
    panjang_sisi: list[float] | None = None,
    toleransi_sisi: float = 0.5,
    file_pdf: str = "",
    layer_bidang: str = "",
    zoom: bool = True,
) -> str:
    """
    Validasi satu bidang dalam sekali panggilan: cari teks NIB/kata kunci (termasuk
    atribut blok), temukan poligon yang memuatnya, lalu bandingkan luas dan panjang
    sisi dengan dokumen. Bila teks tidak ditemukan, kandidat dicari berdasarkan luas.

    Args:
        kata_kunci: NIB, nomor hak, atau teks penanda bidang. Diambil dari PDF bila kosong.
        luas_target: Luas menurut dokumen (m2). Diambil dari PDF bila 0.
        toleransi_persen: Batas selisih luas yang masih dianggap sesuai.
        panjang_sisi: Panjang sisi menurut dokumen (m), urutan bebas.
        toleransi_sisi: Batas selisih per sisi dalam meter.
        file_pdf: Opsional. PDF surat ukur/sertifikat sebagai sumber NIB dan luas.
        layer_bidang: Filter layer poligon bidang, mendukung wildcard AutoCAD.
        zoom: True untuk zoom ke bidang terbaik setelah validasi.
    """

    def _eksekusi() -> dict[str, Any]:
        kunci = kata_kunci.strip()
        luas = float(luas_target or 0)
        catatan: list[str] = []
        sumber: dict[str, Any] = {}

        if file_pdf.strip():
            teks_pdf, _, indeks_pdf = _baca_teks_pdf(file_pdf)
            if len(teks_pdf.strip()) < 20:
                gambar_scan = _ekstrak_gambar_pdf(file_pdf, indeks_pdf, maks_gambar=2)
                teks_pdf = _ocr_windows_gambar(gambar_scan)
                if teks_pdf:
                    sumber["pdf_ocr"] = True
            if len(teks_pdf.strip()) < 20:
                catatan.append(
                    "PDF hasil foto scan tidak terbaca otomatis oleh OCR; panggil baca_pdf_surat_ukur untuk melihat gambar scannya."
                )
            else:
                hasil_pdf = _urai_surat_ukur(teks_pdf)
                if not kunci and hasil_pdf["nib"]:
                    kunci = hasil_pdf["nib"][0]
                    sumber["nib_dari_pdf"] = kunci
                if luas <= 0 and hasil_pdf["luas_m2"]:
                    luas = hasil_pdf["luas_m2"][0]
                    sumber["luas_dari_pdf"] = luas
                if len(hasil_pdf["nib"]) > 1 or len(hasil_pdf["luas_m2"]) > 1:
                    catatan.append("PDF memuat lebih dari satu NIB atau luas; yang pertama dipakai.")

        if not kunci and luas <= 0:
            raise GalatAutoCAD("Isi kata_kunci atau luas_target, atau berikan file_pdf yang berisi NIB/luas.")

        with sesi_autocad() as (acad, doc):
            poligon = _muat_poligon(doc, layer_bidang)
            kandidat: list[tuple[Poligon, dict[str, Any] | None]] = []

            if kunci:
                teks_cocok = _kumpulkan_teks(doc, cocok=_pembuat_pencocok(kunci))
                for t in teks_cocok[:10]:
                    memuat = sorted((p for p in poligon if p.memuat(t["x"], t["y"])), key=lambda p: p.luas)
                    if memuat and all(memuat[0] is not k[0] for k in kandidat):
                        kandidat.append((memuat[0], t))
                if not teks_cocok:
                    catatan.append(f"Teks '{kunci}' tidak ditemukan di DWG.")
                elif not kandidat:
                    catatan.append("Teks ditemukan, tetapi tidak berada di dalam poligon tertutup mana pun.")

            if not kandidat and luas > 0:
                rentang = max(toleransi_persen, 5.0) / 100
                dekat = sorted(
                    (p for p in poligon if abs(p.luas - luas) <= luas * rentang),
                    key=lambda p: abs(p.luas - luas),
                )
                kandidat = [(p, None) for p in dekat[:5]]
                if kandidat:
                    catatan.append("Kandidat dicari berdasarkan luas karena tidak ada teks penanda yang cocok.")

            if not kandidat:
                return {
                    "ok": True,
                    "hasil": "tidak_ditemukan",
                    "kata_kunci": kunci or None,
                    "luas_target": luas or None,
                    "sumber": sumber,
                    "catatan": catatan,
                }

            penilaian = []
            for p, t in kandidat:
                nilai: dict[str, Any] = p.ringkas()
                lolos = True
                if t is not None:
                    nilai["penanda"] = {"h": t["h"], "teks": t["teks"]}
                if luas > 0:
                    selisih = p.luas - luas
                    nilai["selisih_luas"] = _r(selisih, 2)
                    nilai["selisih_persen"] = _r(abs(selisih) / luas * 100, 2)
                    lolos = lolos and abs(selisih) / luas * 100 <= toleransi_persen
                if panjang_sisi:
                    cek = _cocokkan_sisi(panjang_sisi, _panjang_sisi(p.titik), toleransi_sisi)
                    nilai["cek_sisi"] = cek
                    lolos = lolos and cek["lolos"]
                    if p.lengkung:
                        catatan.append(f"Bidang {p.h} memiliki segmen lengkung; panjang sisi dihitung sebagai garis lurus.")
                nilai["sesuai"] = lolos
                penilaian.append(nilai)

            penilaian.sort(key=lambda n: (not n["sesuai"], n.get("selisih_persen", 0)))
            terbaik = penilaian[0]
            if zoom:
                _, ent = _ambil_objek(doc, terbaik["h"])
                _zoom_ke(acad, doc, ent, terbaik["h"], pilih=True, fokus=True)

            return {
                "ok": True,
                "hasil": "sesuai" if terbaik["sesuai"] else "tidak_sesuai",
                "kata_kunci": kunci or None,
                "luas_target": luas or None,
                "toleransi_persen": toleransi_persen,
                "sumber": sumber,
                "bidang": terbaik,
                "kandidat_lain": [n["h"] for n in penilaian[1:]],
                "catatan": _unik(catatan),
            }

    return _jalankan(_eksekusi)


# ---------------------------------------------------------------------------
# Tool: mengubah gambar
# ---------------------------------------------------------------------------


def _atur_gaya(doc: Any, ent: Any, layer: str = "", warna: int | None = None) -> None:
    target = layer.strip()
    if target:
        try:
            doc.Layers.Item(target)
        except pywintypes.com_error:
            doc.Layers.Add(target)
        ent.Layer = target
    if warna is not None:
        ent.Color = int(warna)


@mcp.tool(annotations=UBAH, structured_output=False)
def gambar(
    jenis: Literal["polyline", "garis", "lingkaran", "teks"],
    titik: list[list[float]],
    tertutup: bool = True,
    radius: float = 0.0,
    isi_teks: str = "",
    tinggi_teks: float = 2.5,
    rotasi_derajat: float = 0.0,
    layer: str = "",
    warna: int | None = None,
    fokus: bool = False,
) -> str:
    """
    Gambar objek baru di ModelSpace. Seluruh penambahan masuk satu langkah Undo.

    Args:
        jenis: "polyline" (min. 2 titik, 3 bila tertutup), "garis" (2 titik),
            "lingkaran" (1 titik pusat + radius), atau "teks" (1 titik + isi_teks).
        titik: Daftar koordinat [[x, y], ...].
        tertutup: Khusus polyline, True untuk menutup poligon.
        radius: Khusus lingkaran.
        isi_teks: Khusus teks.
        tinggi_teks: Khusus teks.
        rotasi_derajat: Khusus teks.
        layer: Layer tujuan, dibuat otomatis bila belum ada.
        warna: Kode ACI (1 merah, 2 kuning, 3 hijau, 5 biru, 7 putih).
        fokus: True untuk membawa jendela AutoCAD ke depan.
    """
    try:
        _cek_warna(warna)
        if any(len(t) < 2 for t in titik):
            raise GalatAutoCAD("Setiap titik harus berisi minimal [x, y].")
        perlu = {"polyline": 3 if tertutup else 2, "garis": 2, "lingkaran": 1, "teks": 1}[jenis]
        if len(titik) < perlu:
            raise GalatAutoCAD(f"Jenis '{jenis}' memerlukan minimal {perlu} titik.")
        if jenis == "lingkaran" and radius <= 0:
            raise GalatAutoCAD("Radius lingkaran harus lebih dari 0.")
        if jenis == "teks" and (not isi_teks.strip() or tinggi_teks <= 0):
            raise GalatAutoCAD("Teks memerlukan isi_teks dan tinggi_teks lebih dari 0.")
    except GalatAutoCAD as exc:
        return _json({"ok": False, "pesan": str(exc)})

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (acad, doc):
            ms = doc.ModelSpace
            with tanda_undo(doc):
                if jenis == "polyline":
                    datar = [float(v) for t in titik for v in (t[0], t[1])]
                    ent = ms.AddLightWeightPolyline(
                        win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, datar)
                    )
                    if tertutup:
                        try:
                            ent.Closed = True
                        except AttributeError:
                            # Sebagian dispatch COM dinamis menolak set Closed; tutup dengan titik akhir = titik awal.
                            ent.AddVertex(
                                len(titik),
                                win32com.client.VARIANT(
                                    pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(titik[0][0]), float(titik[0][1])]
                                ),
                            )
                elif jenis == "garis":
                    ent = ms.AddLine(_varian_titik(*titik[0][:2]), _varian_titik(*titik[1][:2]))
                elif jenis == "lingkaran":
                    ent = ms.AddCircle(_varian_titik(*titik[0][:2]), float(radius))
                else:
                    ent = ms.AddText(isi_teks, _varian_titik(*titik[0][:2]), float(tinggi_teks))
                    if rotasi_derajat:
                        ent.Rotation = math.radians(rotasi_derajat)
                _atur_gaya(doc, ent, layer, warna)
                ent.Update()
            if fokus:
                _fokus_jendela(acad)

            data: dict[str, Any] = {"ok": True, "h": ent.Handle, "objek": ent.ObjectName, "layer": ent.Layer}
            if jenis == "polyline":
                data["luas"] = _r(ent.Area, 2) if tertutup else None
                data["panjang"] = _r(ent.Length, 2)
            elif jenis == "garis":
                data["panjang"] = _r(ent.Length, 2)
            elif jenis == "lingkaran":
                data["luas"] = _r(ent.Area, 2)
            return data

    return _jalankan(_eksekusi)


@mcp.tool(annotations=UBAH, structured_output=False)
def geser_objek(handle: str, dx: float, dy: float, konfirmasi: bool = False) -> str:
    """
    Geser objek sejauh (dx, dy). Tanpa konfirmasi=True, tool hanya menampilkan pratinjau
    agar data bidang tidak bergeser tanpa sengaja.

    Args:
        handle: Entity Handle objek.
        dx: Pergeseran sumbu X dalam satuan DWG.
        dy: Pergeseran sumbu Y dalam satuan DWG.
        konfirmasi: True untuk benar-benar menggeser.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            h, ent = _ambil_objek(doc, handle)
            data = {"h": h, "objek": ent.ObjectName, "layer": ent.Layer, "geser": [dx, dy]}
            if not konfirmasi:
                return {"ok": True, "pratinjau": True, **data, "pesan": "Belum digeser. Ulangi dengan konfirmasi=True."}
            with tanda_undo(doc):
                ent.Move(_varian_titik(0, 0), _varian_titik(dx, dy))
                ent.Update()
            return {"ok": True, **data}

    return _jalankan(_eksekusi)


@mcp.tool(annotations=UBAH, structured_output=False)
def ubah_gaya_objek(handle: str, layer: str = "", warna: int | None = None) -> str:
    """
    Ubah layer dan/atau warna objek, misalnya untuk menandai hasil validasi
    (3 hijau untuk sesuai, 1 merah untuk perlu diperiksa).

    Args:
        handle: Entity Handle objek.
        layer: Layer tujuan, dibuat otomatis bila belum ada.
        warna: Kode ACI 0 sampai 256.
    """
    if not layer.strip() and warna is None:
        return _json({"ok": False, "pesan": "Isi minimal salah satu: layer atau warna."})

    def _eksekusi() -> dict[str, Any]:
        _cek_warna(warna)
        with sesi_autocad() as (_, doc):
            h, ent = _ambil_objek(doc, handle)
            with tanda_undo(doc):
                _atur_gaya(doc, ent, layer, warna)
                ent.Update()
            return {"ok": True, "h": h, "layer": ent.Layer, "warna": int(ent.Color)}

    return _jalankan(_eksekusi)


@mcp.tool(annotations=HAPUS, structured_output=False)
def hapus_objek(handle: str, konfirmasi: bool = False) -> str:
    """
    Hapus objek. Tanpa konfirmasi=True, tool hanya menampilkan objek yang akan dihapus.
    Penghapusan masih bisa dibatalkan dengan Ctrl+Z di AutoCAD.

    Args:
        handle: Entity Handle objek.
        konfirmasi: True untuk benar-benar menghapus.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (_, doc):
            h, ent = _ambil_objek(doc, handle)
            data = {"h": h, "objek": ent.ObjectName, "layer": ent.Layer}
            if not konfirmasi:
                return {"ok": True, "pratinjau": True, **data, "pesan": "Belum dihapus. Ulangi dengan konfirmasi=True."}
            with tanda_undo(doc):
                ent.Delete()
            doc.Regen(0)  # 0 = viewport aktif saja
            return {"ok": True, "dihapus": True, **data}

    return _jalankan(_eksekusi)


# ---------------------------------------------------------------------------
# Konversi koordinat TM-3 / UTM <-> WGS84 (tanpa pustaka eksternal)
# ---------------------------------------------------------------------------

WGS84_A = 6378137.0
WGS84_F = 1.0 / 298.257223563
WGS84_E2 = 2.0 * WGS84_F - WGS84_F * WGS84_F
WGS84_EP2 = WGS84_E2 / (1.0 - WGS84_E2)


def _urai_sistem_koordinat(kode: str) -> tuple[str, float, float, float, float]:
    """
    Urai kode sistem koordinat Indonesia menjadi (nama, lon0_deg, k0, fe, fn).
    Mendukung:
    - TM-3 Indonesia: "TM3-49.2", "49.2", "EPSG:23830".."EPSG:23845"
    - UTM WGS84: "UTM-49S", "49S", "49N", "EPSG:32746".."32754", "EPSG:32646".."32654"
    """
    s = kode.strip().upper().replace(" ", "")
    if not s:
        raise GalatAutoCAD("sistem_koordinat harus diisi, misalnya 'TM3-49.2' atau 'UTM-49S'.")

    if s.startswith("EPSG:"):
        try:
            epsg = int(s[5:])
        except ValueError as exc:
            raise GalatAutoCAD(f"Kode EPSG tidak valid: '{kode}'.") from exc
        if 23830 <= epsg <= 23845:
            idx = epsg - 23830
            lon0 = 94.5 + idx * 3.0
            zona = f"{46 + (idx + 1) // 2}.{(idx + 1) % 2 + 1}"
            return (f"TM3-{zona} (EPSG:{epsg})", lon0, 0.9999, 200000.0, 1500000.0)
        if 32701 <= epsg <= 32760:
            z = epsg - 32700
            return (f"UTM-{z}S (EPSG:{epsg})", (z - 1) * 6.0 - 177.0, 0.9996, 500000.0, 10000000.0)
        if 32601 <= epsg <= 32660:
            z = epsg - 32600
            return (f"UTM-{z}N (EPSG:{epsg})", (z - 1) * 6.0 - 177.0, 0.9996, 500000.0, 0.0)
        raise GalatAutoCAD(f"EPSG:{epsg} belum didukung. Gunakan TM-3 (23830-23845) atau UTM WGS84.")

    m_tm3 = re.fullmatch(r"(?:TM3[-_]?)?(\d{2})\.([12])", s)
    if m_tm3:
        z_utm, belahan = int(m_tm3.group(1)), int(m_tm3.group(2))
        if not 46 <= z_utm <= 54:
            raise GalatAutoCAD("Zona TM-3 Indonesia berada di rentang 46.2 sampai 54.1.")
        lon0 = (z_utm * 6.0 - 183.0) + (-1.5 if belahan == 1 else 1.5)
        return (f"TM3-{z_utm}.{belahan}", lon0, 0.9999, 200000.0, 1500000.0)

    m_utm = re.fullmatch(r"(?:UTM[-_]?)?(\d{1,2})([NS])", s)
    if m_utm:
        z, hemi = int(m_utm.group(1)), m_utm.group(2)
        if not 1 <= z <= 60:
            raise GalatAutoCAD("Zona UTM harus 1 sampai 60.")
        fn = 10000000.0 if hemi == "S" else 0.0
        return (f"UTM-{z}{hemi}", (z - 1) * 6.0 - 177.0, 0.9996, 500000.0, fn)

    raise GalatAutoCAD(
        f"Format sistem_koordinat '{kode}' tidak dikenal. Contoh: 'TM3-49.2', 'UTM-49S', 'EPSG:23836', atau 'EPSG:32749'."
    )


def _meridian_arc(lat_rad: float) -> float:
    e2 = WGS84_E2
    e4 = e2 * e2
    e6 = e4 * e2
    return WGS84_A * (
        (1.0 - e2 / 4.0 - 3.0 * e4 / 64.0 - 5.0 * e6 / 256.0) * lat_rad
        - (3.0 * e2 / 8.0 + 3.0 * e4 / 32.0 + 45.0 * e6 / 1024.0) * math.sin(2.0 * lat_rad)
        + (15.0 * e4 / 256.0 + 45.0 * e6 / 1024.0) * math.sin(4.0 * lat_rad)
        - (35.0 * e6 / 3072.0) * math.sin(6.0 * lat_rad)
    )


def _wgs84_ke_tm(lat: float, lon: float, lon0_deg: float, k0: float, fe: float, fn: float) -> tuple[float, float]:
    """Konversi (lat, lon) derajat WGS84 ke koordinat planar (x, y) meter."""
    phi = math.radians(lat)
    lam = math.radians(lon)
    lam0 = math.radians(lon0_deg)

    sin_p, cos_p, tan_p = math.sin(phi), math.cos(phi), math.tan(phi)
    n = WGS84_A / math.sqrt(1.0 - WGS84_E2 * sin_p * sin_p)
    t = tan_p * tan_p
    c = WGS84_EP2 * cos_p * cos_p
    a_val = cos_p * (lam - lam0)
    m = _meridian_arc(phi)

    x = fe + k0 * n * (
        a_val
        + (1.0 - t + c) * (a_val**3) / 6.0
        + (5.0 - 18.0 * t + t * t + 72.0 * c - 58.0 * WGS84_EP2) * (a_val**5) / 120.0
    )
    y = fn + k0 * (
        m
        + n
        * tan_p
        * (
            a_val * a_val / 2.0
            + (5.0 - t + 9.0 * c + 4.0 * c * c) * (a_val**4) / 24.0
            + (61.0 - 58.0 * t + t * t + 600.0 * c - 330.0 * WGS84_EP2) * (a_val**6) / 720.0
        )
    )
    return (x, y)


def _tm_ke_wgs84(x: float, y: float, lon0_deg: float, k0: float, fe: float, fn: float) -> tuple[float, float]:
    """Konversi koordinat planar (x, y) meter ke (lat, lon) derajat WGS84."""
    e1 = (1.0 - math.sqrt(1.0 - WGS84_E2)) / (1.0 + math.sqrt(1.0 - WGS84_E2))
    m = (y - fn) / k0
    mu = m / (WGS84_A * (1.0 - WGS84_E2 / 4.0 - 3.0 * (WGS84_E2**2) / 64.0 - 5.0 * (WGS84_E2**3) / 256.0))

    phi1 = (
        mu
        + (3.0 * e1 / 2.0 - 27.0 * (e1**3) / 32.0) * math.sin(2.0 * mu)
        + (21.0 * (e1**2) / 16.0 - 55.0 * (e1**4) / 32.0) * math.sin(4.0 * mu)
        + (151.0 * (e1**3) / 96.0) * math.sin(6.0 * mu)
        + (1097.0 * (e1**4) / 512.0) * math.sin(8.0 * mu)
    )

    sin1, cos1, tan1 = math.sin(phi1), math.cos(phi1), math.tan(phi1)
    n1 = WGS84_A / math.sqrt(1.0 - WGS84_E2 * sin1 * sin1)
    r1 = WGS84_A * (1.0 - WGS84_E2) / ((1.0 - WGS84_E2 * sin1 * sin1) ** 1.5)
    t1 = tan1 * tan1
    c1 = WGS84_EP2 * cos1 * cos1
    d = (x - fe) / (n1 * k0)

    lat_rad = phi1 - (n1 * tan1 / r1) * (
        d * d / 2.0
        - (5.0 + 3.0 * t1 + 10.0 * c1 - 4.0 * c1 * c1 - 9.0 * WGS84_EP2) * (d**4) / 24.0
        + (61.0 + 90.0 * t1 + 298.0 * c1 + 45.0 * t1 * t1 - 252.0 * WGS84_EP2 - 3.0 * c1 * c1) * (d**6) / 720.0
    )
    lon_rad = math.radians(lon0_deg) + (
        d
        - (1.0 + 2.0 * t1 + c1) * (d**3) / 6.0
        + (5.0 - 2.0 * c1 + 28.0 * t1 - 3.0 * c1 * c1 + 8.0 * WGS84_EP2 + 24.0 * t1 * t1) * (d**5) / 120.0
    ) / cos1
    return (math.degrees(lat_rad), math.degrees(lon_rad))


# ---------------------------------------------------------------------------
# Klien HTTP ringan untuk API geospasial publik
# ---------------------------------------------------------------------------


def _http_json(url: str, params: dict[str, Any] | None = None, timeout: int = BATAS_HTTP_DETIK) -> Any:
    """Ambil JSON dari API publik lewat HTTPS/HTTP dengan batas waktu singkat."""
    full_url = url if not params else f"{url}?{urllib.parse.urlencode(params)}"
    parsed = urllib.parse.urlparse(full_url)
    if parsed.scheme not in ("http", "https"):
        raise GalatAutoCAD("URL layanan harus memakai skema http atau https.")
    req = urllib.request.Request(
        full_url,
        headers={"User-Agent": "mcp-autocad-map3d/1.0 (referensi bidang tanah)"},
    )
    ctx = ssl.create_default_context()
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        return json.loads(resp.read().decode("utf-8", "replace"))


def _query_arcgis_titik(layer_url: str, lat: float, lon: float) -> dict[str, Any]:
    """Query satu layer ArcGIS REST (MapServer/<id> atau FeatureServer/<id>) pada titik (lat, lon)."""
    base = layer_url.strip().rstrip("/")
    if not base.endswith("/query"):
        base = f"{base}/query"
    try:
        data = _http_json(
            base,
            {
                "geometry": f"{lon},{lat}",
                "geometryType": "esriGeometryPoint",
                "inSR": 4326,
                "spatialRel": "esriSpatialRelIntersects",
                "outFields": "*",
                "returnGeometry": "false",
                "f": "json",
            },
        )
        if "error" in data:
            return {"ok": False, "galat": data["error"].get("message", "galat ArcGIS")}
        fitur = [f.get("attributes", {}) for f in data.get("features", [])[:5]]
        return {"ok": True, "jumlah": len(data.get("features", [])), "fitur": fitur}
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "galat": str(exc)}


def _reverse_geocode_osm(lat: float, lon: float) -> dict[str, Any]:
    try:
        data = _http_json(
            "https://nominatim.openstreetmap.org/reverse",
            {"lat": lat, "lon": lon, "format": "jsonv2", "zoom": 18, "addressdetails": 1},
        )
        if "error" in data:
            return {"ok": False, "galat": data["error"]}
        adr = data.get("address", {})
        return {
            "ok": True,
            "alamat": data.get("display_name"),
            "desa": adr.get("village") or adr.get("suburb") or adr.get("hamlet"),
            "kecamatan": adr.get("city_district") or adr.get("district") or adr.get("municipality"),
            "kabupaten": adr.get("county") or adr.get("city"),
            "provinsi": adr.get("state"),
        }
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "galat": str(exc)}


def _tautan_peta(lat: float, lon: float) -> dict[str, str]:
    return {
        "bhumi": f"https://bhumi.atrbpn.go.id/peta?lat={lat:.6f}&lng={lon:.6f}&zoom=18",
        "google_maps": f"https://www.google.com/maps?q={lat:.6f},{lon:.6f}",
        "osm": f"https://www.openstreetmap.org/?mlat={lat:.6f}&mlon={lon:.6f}#map=18/{lat:.6f}/{lon:.6f}",
    }


@mcp.tool(annotations=BACA, structured_output=False)
def konversi_koordinat(
    sistem_koordinat: str,
    x: float | None = None,
    y: float | None = None,
    lat: float | None = None,
    lon: float | None = None,
) -> str:
    """
    Konversi koordinat antara sistem proyeksi DWG (TM-3 Indonesia atau UTM WGS84)
    dan koordinat geografis WGS84 (lintang/bujur). Isi (x, y) untuk ke WGS84, atau
    isi (lat, lon) untuk ke koordinat DWG.

    Args:
        sistem_koordinat: Contoh "TM3-49.2", "UTM-49S", "EPSG:23836", atau "EPSG:32749".
        x: Easting DWG dalam meter (jika mengonversi ke WGS84).
        y: Northing DWG dalam meter (jika mengonversi ke WGS84).
        lat: Lintang WGS84 derajat desimal, mis. -7.15 (jika mengonversi ke DWG).
        lon: Bujur WGS84 derajat desimal, mis. 111.88 (jika mengonversi ke DWG).
    """

    def _eksekusi() -> dict[str, Any]:
        nama, lon0, k0, fe, fn = _urai_sistem_koordinat(sistem_koordinat)
        if x is not None and y is not None:
            o_lat, o_lon = _tm_ke_wgs84(float(x), float(y), lon0, k0, fe, fn)
            return {
                "ok": True,
                "sistem": nama,
                "dwg": [_r(x), _r(y)],
                "wgs84": [round(o_lat, 7), round(o_lon, 7)],
                "tautan": _tautan_peta(o_lat, o_lon),
            }
        if lat is not None and lon is not None:
            o_x, o_y = _wgs84_ke_tm(float(lat), float(lon), lon0, k0, fe, fn)
            return {
                "ok": True,
                "sistem": nama,
                "wgs84": [round(float(lat), 7), round(float(lon), 7)],
                "dwg": [_r(o_x), _r(o_y)],
            }
        raise GalatAutoCAD("Isi pasangan (x, y) atau pasangan (lat, lon).")

    return _jalankan(_eksekusi)


@mcp.tool(annotations=BACA, structured_output=False)
def cek_referensi_spasial(
    aksi: Literal["cek_titik", "cari_lokasi", "katalog"] = "cek_titik",
    handle: str = "",
    x: float | None = None,
    y: float | None = None,
    sistem_koordinat: str = "",
    lat: float | None = None,
    lon: float | None = None,
    kata_kunci: str = "",
    url_arcgis: str = "",
    cek_esdm: bool = True,
) -> str:
    """
    Cek lokasi bidang tanah terhadap layanan geospasial publik Indonesia dan buat
    tautan langsung ke BHUMI ATR/BPN, Google Maps, dan OpenStreetMap.

    Args:
        aksi: "cek_titik" (cek wilayah & overlay ESDM/ArcGIS), "cari_lokasi" (cari alamat
            lewat OSM Nominatim), atau "katalog" (daftar portal & API yang tersedia).
        handle: Opsional. Ambil titik pusat objek DWG ini (wajib isi sistem_koordinat).
        x: Koordinat X DWG jika tidak memakai handle/lat-lon (wajib isi sistem_koordinat).
        y: Koordinat Y DWG jika tidak memakai handle/lat-lon (wajib isi sistem_koordinat).
        sistem_koordinat: Sistem koordinat DWG, mis. "TM3-49.2", "UTM-49S", "EPSG:23836".
        lat: Lintang WGS84 jika sudah diketahui langsung.
        lon: Bujur WGS84 jika sudah diketahui langsung.
        kata_kunci: Alamat/desa/kecamatan untuk aksi="cari_lokasi".
        url_arcgis: Opsional. URL layer ArcGIS REST (.../MapServer/0) untuk ikut di-query.
        cek_esdm: True untuk ikut mengecek layer ESDM (air tanah, karst, KRB gunung api).
    """

    def _eksekusi() -> dict[str, Any]:
        if aksi == "katalog":
            return {"ok": True, "katalog": KATALOG_GEOSPASIAL}

        if aksi == "cari_lokasi":
            kunci = kata_kunci.strip()
            if not kunci:
                raise GalatAutoCAD("Isi kata_kunci untuk mencari lokasi.")
            hasil = _http_json(
                "https://nominatim.openstreetmap.org/search",
                {"q": kunci, "format": "jsonv2", "limit": 5, "countrycodes": "id"},
            )
            sistem_info = _urai_sistem_koordinat(sistem_koordinat) if sistem_koordinat.strip() else None
            lokasi = []
            for item in hasil:
                i_lat, i_lon = float(item["lat"]), float(item["lon"])
                baris: dict[str, Any] = {
                    "nama": item.get("display_name"),
                    "wgs84": [round(i_lat, 7), round(i_lon, 7)],
                }
                if sistem_info:
                    ox, oy = _wgs84_ke_tm(i_lat, i_lon, *sistem_info[1:])
                    baris["dwg"] = [_r(ox), _r(oy)]
                lokasi.append(baris)
            return {"ok": True, "kata_kunci": kunci, "sistem": sistem_info[0] if sistem_info else None, "lokasi": lokasi}

        # aksi == "cek_titik"
        dwg_xy: list[float] | None = None
        if lat is not None and lon is not None:
            t_lat, t_lon = float(lat), float(lon)
        else:
            if not sistem_koordinat.strip():
                raise GalatAutoCAD(
                    "Isi sistem_koordinat (mis. 'TM3-49.2' atau 'UTM-49S') agar koordinat DWG bisa diubah ke WGS84."
                )
            _, lon0, k0, fe, fn = _urai_sistem_koordinat(sistem_koordinat)
            if handle.strip():
                with sesi_autocad() as (_, doc):
                    _, ent = _ambil_objek(doc, handle)
                    p = _buat_poligon(ent)
                    if p is not None:
                        px, py = _pusat_poligon(p.titik)
                    else:
                        kotak = _kotak_objek(ent)
                        if kotak is None:
                            raise GalatAutoCAD("Gagal membaca koordinat objek.")
                        px, py = (kotak[0] + kotak[2]) / 2.0, (kotak[1] + kotak[3]) / 2.0
            elif x is not None and y is not None:
                px, py = float(x), float(y)
            else:
                raise GalatAutoCAD("Isi handle, (x, y), atau (lat, lon).")
            dwg_xy = [_r(px), _r(py)]
            t_lat, t_lon = _tm_ke_wgs84(px, py, lon0, k0, fe, fn)

        tugas: dict[str, Callable[[], dict[str, Any]]] = {
            "wilayah": lambda: _reverse_geocode_osm(t_lat, t_lon),
        }
        if cek_esdm:
            for kunci_esdm in ("esdm_air_tanah", "esdm_karst", "esdm_krb_gunung"):
                url_layanan = KATALOG_GEOSPASIAL[kunci_esdm]["url"]
                tugas[kunci_esdm] = lambda u=url_layanan: _query_arcgis_titik(u, t_lat, t_lon)
        if url_arcgis.strip():
            tugas["arcgis_kustom"] = lambda: _query_arcgis_titik(url_arcgis, t_lat, t_lon)

        hasil_cek: dict[str, Any] = {}
        with ThreadPoolExecutor(max_workers=len(tugas)) as pool:
            futures = {nama: pool.submit(fn) for nama, fn in tugas.items()}
            for nama, fut in futures.items():
                hasil_cek[nama] = fut.result()

        esdm_ringkas = {
            k: hasil_cek.pop(k)
            for k in ("esdm_air_tanah", "esdm_karst", "esdm_krb_gunung")
            if k in hasil_cek
        }
        return {
            "ok": True,
            "dwg": dwg_xy,
            "wgs84": [round(t_lat, 7), round(t_lon, 7)],
            "wilayah": hasil_cek.get("wilayah"),
            "esdm": esdm_ringkas or None,
            "arcgis_kustom": hasil_cek.get("arcgis_kustom"),
            "tautan": _tautan_peta(t_lat, t_lon),
        }

    return _jalankan(_eksekusi)


# ---------------------------------------------------------------------------
# Pencocokan bentuk (puzzle) & analisis tetangga terdekat
# ---------------------------------------------------------------------------


def _analisis_tetangga(
    target: Poligon,
    semua_poligon: list[Poligon],
    semua_teks: list[dict[str, Any]],
    radius_tetangga: float,
    batas_tetangga: int,
) -> dict[str, Any]:
    """
    Cari semua poligon tetangga di sekitar `target` beserta arah mata angin,
    jarak tepi, panjang sisi, luas, dan teks/NIB yang ada di dalam masing-masing tetangga.
    """
    tx1, ty1, tx2, ty2 = target.kotak
    cx_t, cy_t = _pusat_poligon(target.titik)

    tetangga_ditemukan: list[tuple[float, dict[str, Any]]] = []
    for p in semua_poligon:
        if p.h == target.h:
            continue
        px1, py1, px2, py2 = p.kotak
        # Saring cepat dengan kotak batas + radius_tetangga
        if (
            px2 < tx1 - radius_tetangga
            or px1 > tx2 + radius_tetangga
            or py2 < ty1 - radius_tetangga
            or py1 > ty2 + radius_tetangga
        ):
            continue
        jarak = _jarak_poligon(target.titik, p.titik)
        if jarak > radius_tetangga:
            continue

        cx_p, cy_p = _pusat_poligon(p.titik)
        teks_dalam = [
            {"h": t["h"], "teks": t["teks"], "jenis": t["jenis"], "tag": t.get("tag")}
            for t in semua_teks
            if p.memuat(t["x"], t["y"])
        ]
        info_p: dict[str, Any] = {
            "h": p.h,
            "layer": p.layer,
            "luas": _r(p.luas, 2),
            "arah": _arah_kompas(cx_p - cx_t, cy_p - cy_t),
            "jarak_tepi_m": _r(jarak, 2),
            "hubungan": "berimpit_sisi" if jarak <= 0.5 else "berdekatan",
            "titik": len(p.titik),
            "sisi": _panjang_sisi(p.titik),
            "pusat": [_r(cx_p), _r(cy_p)],
            "teks_di_dalam": teks_dalam[:5],
        }
        tetangga_ditemukan.append((jarak, info_p))

    tetangga_ditemukan.sort(key=lambda item: (item[0], -item[1]["luas"]))

    # Teks di luar poligon sekitar bidang (mis. nama jalan, sungai, gang)
    teks_luar: list[tuple[float, dict[str, Any]]] = []
    for t in semua_teks:
        if (
            tx1 - radius_tetangga - 10 <= t["x"] <= tx2 + radius_tetangga + 10
            and ty1 - radius_tetangga - 10 <= t["y"] <= ty2 + radius_tetangga + 10
        ):
            if target.memuat(t["x"], t["y"]):
                continue
            d = math.hypot(t["x"] - cx_t, t["y"] - cy_t)
            teks_luar.append((d, _teks_keluaran(t, d)))
    teks_luar.sort(key=lambda item: item[0])

    return {
        "total_tetangga": len(tetangga_ditemukan),
        "tetangga": [item[1] for item in tetangga_ditemukan[:batas_tetangga]],
        "teks_sekitar": [item[1] for item in teks_luar[:10]],
    }


def _skor_tetangga_harapan(
    tetangga_aktual: list[dict[str, Any]],
    tetangga_harapan: list[dict[str, Any]],
) -> dict[str, Any]:
    """
    Cocokkan daftar tetangga harapan (mis. [{"arah": "Utara", "luas": 300}])
    terhadap tetangga aktual yang ditemukan di DWG.
    """
    sisa = list(tetangga_aktual)
    cocok_list: list[dict[str, Any]] = []
    jumlah_cocok = 0

    for h in tetangga_harapan:
        h_arah = str(h.get("arah", "")).strip().casefold()
        h_luas = float(h.get("luas", 0) or 0)
        h_tol = float(h.get("toleransi_persen", 15.0) or 15.0)

        kandidat_idx: int | None = None
        skor_terbaik = -1.0
        for idx, t in enumerate(sisa):
            if h_arah and t["arah"].casefold() != h_arah:
                continue
            if h_luas > 0:
                selisih_p = abs(t["luas"] - h_luas) / h_luas * 100.0
                if selisih_p > h_tol:
                    continue
                skor_item = 100.0 - selisih_p
            else:
                skor_item = 100.0
            if skor_item > skor_terbaik:
                skor_terbaik = skor_item
                kandidat_idx = idx

        if kandidat_idx is not None:
            t_cocok = sisa.pop(kandidat_idx)
            jumlah_cocok += 1
            cocok_list.append({"harapan": h, "cocok_handle": t_cocok["h"], "luas_aktual": t_cocok["luas"], "arah_aktual": t_cocok["arah"]})
        else:
            cocok_list.append({"harapan": h, "cocok_handle": None})

    skor_persen = round(jumlah_cocok / len(tetangga_harapan) * 100.0, 1) if tetangga_harapan else 100.0
    return {"skor_tetangga_persen": skor_persen, "cocok": jumlah_cocok, "total_harapan": len(tetangga_harapan), "rincian": cocok_list}


@mcp.tool(annotations=BACA, structured_output=False)
def cari_bidang_puzzle(
    titik: list[list[float]] | None = None,
    panjang_sisi: list[float] | None = None,
    sudut_dalam: list[float] | None = None,
    luas_target: float = 0.0,
    toleransi_luas_persen: float = 15.0,
    handle: str = "",
    layer_bidang: str = "",
    radius_tetangga: float = 5.0,
    batas_kandidat: int = 5,
    batas_tetangga: int = 12,
    izinkan_cermin: bool = True,
    sertakan_tetangga: bool = True,
    tetangga_harapan: list[dict[str, Any]] | None = None,
    zoom: bool = True,
) -> str:
    """
    Cari bidang tanah berdasarkan bentuk geometrisnya seperti puzzle (tahan rotasi,
    titik awal berbeda, dan arah balik), meski tanpa NIB. Juga memetakan denah
    tetangga terdekat secara rinci (arah, jarak tepi, luas, sisi, dan teks di dalamnya).

    Cara pakai:
    - Mode puzzle koordinat: isi `titik` [[x1,y1],[x2,y2],...] dari sketsa/DWG lain.
    - Mode puzzle ukuran: isi `panjang_sisi` (berurutan keliling) dan opsional `sudut_dalam` / `luas_target`.
    - Mode inspeksi tetangga langsung: isi `handle` bidang untuk melihat bentuk & seluruh tetangganya.

    Args:
        titik: Daftar koordinat [[x, y], ...] bentuk bidang yang dicari.
        panjang_sisi: Daftar panjang sisi berurutan keliling (meter).
        sudut_dalam: Opsional. Daftar sudut dalam tiap sudut (derajat, 0-360).
        luas_target: Opsional. Luas target (m2); dihitung otomatis bila `titik` diisi.
        toleransi_luas_persen: Batas toleransi luas kandidat saat penyaringan awal.
        handle: Isi handle bila hanya ingin menganalisis bentuk & tetangga bidang tertentu.
        layer_bidang: Filter layer poligon, mendukung wildcard AutoCAD.
        radius_tetangga: Jarak maksimum dari tepi bidang untuk mencari tetangga (meter).
        batas_kandidat: Jumlah kandidat terbaik yang dikembalikan.
        batas_tetangga: Jumlah maksimum tetangga per kandidat.
        izinkan_cermin: True agar bentuk terbalik/tercermin tetap dicocokkan.
        sertakan_tetangga: True untuk menyertakan analisis denah tetangga terdekat.
        tetangga_harapan: Opsional. Daftar tetangga dari denah untuk mempersempit hasil,
            contoh [{"arah": "Utara", "luas": 300, "toleransi_persen": 15}].
        zoom: True untuk zoom ke kandidat terbaik.
    """

    def _eksekusi() -> dict[str, Any]:
        with sesi_autocad() as (acad, doc):
            semua_poligon = _muat_poligon(doc, layer_bidang)
            semua_teks = _kumpulkan_teks(doc) if sertakan_tetangga else []

            # Mode 1: Analisis detail & tetangga untuk handle tertentu
            if handle.strip():
                h_bersih, _ = _ambil_objek(doc, handle)
                target_p = next((p for p in semua_poligon if p.h.upper() == h_bersih), None)
                if target_p is None:
                    raise GalatAutoCAD(f"Poligon tertutup dengan handle '{h_bersih}' tidak ditemukan.")
                titik_rapi = _hapus_titik_segaris(target_p.titik)
                info_bidang: dict[str, Any] = {
                    **target_p.ringkas(detail=True),
                    "sudut_disederhanakan": len(titik_rapi),
                    "sisi_rapi": _panjang_sisi(titik_rapi),
                    "sudut_dalam": _sudut_dalam_poligon(titik_rapi),
                    "teks_di_dalam": [
                        {"h": t["h"], "teks": t["teks"], "jenis": t["jenis"], "tag": t.get("tag")}
                        for t in semua_teks
                        if target_p.memuat(t["x"], t["y"])
                    ][:5],
                }
                if sertakan_tetangga:
                    info_bidang.update(
                        _analisis_tetangga(target_p, semua_poligon, semua_teks, radius_tetangga, batas_tetangga)
                    )
                if zoom:
                    _, ent = _ambil_objek(doc, h_bersih)
                    _zoom_ke(acad, doc, ent, h_bersih, pilih=True, fokus=True)
                return {"ok": True, "mode": "inspeksi_tetangga", "bidang": info_bidang}

            # Mode 2: Pencarian bentuk puzzle
            titik_target_rapi: list[tuple[float, float]] | None = None
            sisi_target: list[float] | None = None
            sudut_target: list[float] | None = list(sudut_dalam) if sudut_dalam else None
            luas_acuan: float | None = float(luas_target) if luas_target > 0 else None

            if titik:
                if len(titik) < 3 or any(len(t) < 2 for t in titik):
                    raise GalatAutoCAD("titik minimal berisi 3 koordinat [x, y].")
                titik_target_rapi = _hapus_titik_segaris([(float(t[0]), float(t[1])) for t in titik])
                sisi_target = _panjang_sisi(titik_target_rapi)
                if sudut_target is None:
                    sudut_target = _sudut_dalam_poligon(titik_target_rapi)
                if luas_acuan is None:
                    luas_acuan = _luas_shoelace(titik_target_rapi)
            elif panjang_sisi:
                if len(panjang_sisi) < 3:
                    raise GalatAutoCAD("panjang_sisi minimal berisi 3 sisi.")
                sisi_target = [float(s) for s in panjang_sisi]
            else:
                raise GalatAutoCAD("Isi `titik`, `panjang_sisi`, atau `handle`.")

            n_target = len(sisi_target)
            terpilih: list[tuple[float, Poligon, dict[str, Any]]] = []
            for p in semua_poligon:
                if luas_acuan and luas_acuan > 0:
                    if abs(p.luas - luas_acuan) / luas_acuan * 100.0 > toleransi_luas_persen:
                        continue
                titik_kand = _hapus_titik_segaris(p.titik)
                if len(titik_kand) != n_target:
                    continue
                sisi_kand = _panjang_sisi(titik_kand)
                sudut_kand = _sudut_dalam_poligon(titik_kand)
                skor, detail_bentuk = _cocokkan_bentuk(
                    sisi_target,
                    sudut_target,
                    luas_acuan,
                    sisi_kand,
                    sudut_kand,
                    p.luas,
                    izinkan_cermin=izinkan_cermin,
                    titik_target=titik_target_rapi,
                    titik_kand=titik_kand,
                )
                terpilih.append((skor, p, {**detail_bentuk, "sudut_dalam": sudut_kand}))

            terpilih.sort(key=lambda item: item[0], reverse=True)
            kandidat_hasil: list[dict[str, Any]] = []

            # Ambil lebih banyak dulu bila ada filter tetangga_harapan supaya peringkatnya akurat
            kolam = terpilih[: max(batas_kandidat * 3, batas_kandidat)] if tetangga_harapan else terpilih[:batas_kandidat]
            for skor, p, detail_bentuk in kolam:
                item: dict[str, Any] = {
                    **p.ringkas(detail=True),
                    "skor_bentuk_persen": skor,
                    "detail_bentuk": detail_bentuk,
                    "teks_di_dalam": [
                        {"h": t["h"], "teks": t["teks"], "jenis": t["jenis"], "tag": t.get("tag")}
                        for t in semua_teks
                        if p.memuat(t["x"], t["y"])
                    ][:5],
                }
                if luas_acuan and luas_acuan > 0:
                    item["selisih_luas_persen"] = _r(abs(p.luas - luas_acuan) / luas_acuan * 100.0, 2)
                if sertakan_tetangga:
                    item.update(_analisis_tetangga(p, semua_poligon, semua_teks, radius_tetangga, batas_tetangga))
                    if tetangga_harapan:
                        cek_t = _skor_tetangga_harapan(item["tetangga"], tetangga_harapan)
                        item["cek_tetangga_harapan"] = cek_t
                        item["skor_gabungan_persen"] = round(0.65 * skor + 0.35 * cek_t["skor_tetangga_persen"], 2)
                kandidat_hasil.append(item)

            if tetangga_harapan:
                kandidat_hasil.sort(key=lambda x: x.get("skor_gabungan_persen", x["skor_bentuk_persen"]), reverse=True)
            kandidat_hasil = kandidat_hasil[:batas_kandidat]

            if zoom and kandidat_hasil:
                h_terbaik = kandidat_hasil[0]["h"]
                _, ent = _ambil_objek(doc, h_terbaik)
                _zoom_ke(acad, doc, ent, h_terbaik, pilih=True, fokus=True)

            return {
                "ok": True,
                "mode": "cari_puzzle",
                "target": {"jumlah_sudut": n_target, "sisi": sisi_target, "sudut_dalam": sudut_target, "luas": _r(luas_acuan, 2) if luas_acuan else None},
                "total_cocok_bentuk": len(terpilih),
                "kandidat": kandidat_hasil,
            }

    return _jalankan(_eksekusi)


@mcp.tool(annotations=UBAH, structured_output=False)
def plot_bidang_kw4(
    panjang_sisi: list[float],
    sudut_dalam: list[float] | None = None,
    titik_awal: list[float] | None = None,
    arah_derajat: float = 0.0,
    handle_tetangga: str = "",
    indeks_sisi_tetangga: int = 0,
    arah_putar: Literal["ccw", "cw"] = "ccw",
    cek_tumpang_tindih: bool = True,
    simpan_ke_dwg: bool = False,
    layer: str = "KW4_BARU",
    warna: int | None = 2,
    fokus: bool = True,
) -> str:
    """
    Hitung koordinat dan gambarkan poligon bidang KW4 (bidang terdaftar yang belum
    terpetakan di DWG) dari ukuran sisi Surat Ukur. Dapat menempel langsung ke salah
    satu sisi poligon tetangga atau dimulai dari patok koordinat tertentu.

    Secara default `simpan_ke_dwg=False` hanya menampilkan pratinjau koordinat, luas,
    galat penutup, dan cek tumpang tindih. Ulangi dengan `simpan_ke_dwg=True` untuk
    menggambarnya ke AutoCAD.

    Args:
        panjang_sisi: Panjang sisi keliling dari Surat Ukur (meter), minimal 3 sisi.
        sudut_dalam: Opsional. Sudut dalam tiap titik (derajat). Kosong berarti siku/sama sudut.
        titik_awal: Koordinat [x, y] patok awal jika tidak menempel ke tetangga.
        arah_derajat: Arah sisi pertama dalam derajat (0=+X/Timur, 90=+Y/Utara) bila pakai titik_awal.
        handle_tetangga: Opsional. Handle bidang tetangga tempat bidang KW4 menempel.
        indeks_sisi_tetangga: Indeks sisi tetangga (mulai 0) yang menjadi sisi bersama.
        arah_putar: "ccw" (belok kiri) atau "cw" (belok kanan) untuk memilih sisi lahan kosong.
        cek_tumpang_tindih: True untuk mengecek tabrakan dengan bidang lain di DWG.
        simpan_ke_dwg: True untuk benar-benar menggambar LWPOLYLINE tertutup ke ModelSpace.
        layer: Layer tujuan di AutoCAD (default "KW4_BARU").
        warna: Kode warna ACI (default 2 = kuning).
        fokus: True untuk zoom dan menampilkan jendela AutoCAD saat menyimpan.
    """

    def _eksekusi() -> dict[str, Any]:
        _cek_warna(warna)
        with sesi_autocad() as (acad, doc):
            semua_poligon = _muat_poligon(doc) if (handle_tetangga.strip() or cek_tumpang_tindih) else []
            patok: tuple[float, float]
            arah: float

            if handle_tetangga.strip():
                h_t, _ = _ambil_objek(doc, handle_tetangga)
                tetangga = next((p for p in semua_poligon if p.h.upper() == h_t), None)
                if tetangga is None:
                    raise GalatAutoCAD(f"Poligon tetangga '{h_t}' tidak ditemukan.")
                n_t = len(tetangga.titik)
                idx = indeks_sisi_tetangga % n_t
                p1 = tetangga.titik[idx]
                p2 = tetangga.titik[(idx + 1) % n_t]
                patok = p1
                arah = math.degrees(math.atan2(p2[1] - p1[1], p2[0] - p1[0]))
            elif titik_awal and len(titik_awal) >= 2:
                patok = (float(titik_awal[0]), float(titik_awal[1]))
                arah = float(arah_derajat)
            else:
                raise GalatAutoCAD("Isi `handle_tetangga` atau `titik_awal` [x, y].")

            titik_baru, galat_penutup = _bangun_poligon_dari_sisi(
                patok, arah, panjang_sisi, sudut_dalam=sudut_dalam, arah_putar=arah_putar
            )
            luas_baru = _luas_shoelace(titik_baru)

            tumpang_tindih: list[str] = []
            if cek_tumpang_tindih:
                xs = [p[0] for p in titik_baru]
                ys = [p[1] for p in titik_baru]
                bx1, by1, bx2, by2 = min(xs), min(ys), max(xs), max(ys)
                for p in semua_poligon:
                    px1, py1, px2, py2 = p.kotak
                    if px2 < bx1 or px1 > bx2 or py2 < by1 or py1 > by2:
                        continue
                    if _poligon_tumpang_tindih(titik_baru, p.titik):
                        tumpang_tindih.append(p.h)

            hasil: dict[str, Any] = {
                "ok": True,
                "pratinjau": not simpan_ke_dwg,
                "luas_m2": _r(luas_baru, 2),
                "galat_penutup_m": _r(galat_penutup, 4),
                "koordinat": [[_r(px), _r(py)] for px, py in titik_baru],
                "tumpang_tindih_dengan": tumpang_tindih,
            }

            if not simpan_ke_dwg:
                hasil["pesan"] = (
                    "Pratinjau KW4 siap. Ulangi dengan simpan_ke_dwg=True untuk menggambar ke AutoCAD."
                    if not tumpang_tindih
                    else "Terdeteksi tumpang tindih dengan bidang lain; coba ubah arah_putar atau indeks_sisi_tetangga."
                )
                return hasil

            datar = [float(v) for px, py in titik_baru for v in (px, py)]
            with tanda_undo(doc):
                ent = doc.ModelSpace.AddLightWeightPolyline(
                    win32com.client.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, datar)
                )
                try:
                    ent.Closed = True
                except AttributeError:
                    ent.AddVertex(
                        len(titik_baru),
                        win32com.client.VARIANT(
                            pythoncom.VT_ARRAY | pythoncom.VT_R8, [titik_baru[0][0], titik_baru[0][1]]
                        ),
                    )
                _atur_gaya(doc, ent, layer, warna)
                ent.Update()
                h_baru = ent.Handle
            if fokus:
                _zoom_ke(acad, doc, ent, h_baru, pilih=True, fokus=True)
            hasil["h"] = h_baru
            hasil["layer"] = ent.Layer
            return hasil

    return _jalankan(_eksekusi)


if __name__ == "__main__":
    mcp.run()
