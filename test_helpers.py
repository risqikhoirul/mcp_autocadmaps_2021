"""
Unit test untuk fungsi murni dan alur tool utama server.py.

AutoCAD tidak dibutuhkan: koneksi COM diganti objek tiruan. Bila pywin32 atau
paket mcp tidak terpasang, modul pengganti minimal dipakai agar server.py tetap
bisa diimpor.
"""

import json
import sys
import types
import unittest
from contextlib import contextmanager


def _pasang_pengganti() -> None:
    try:
        import pythoncom  # noqa: F401
        import pywintypes  # noqa: F401
        import win32com.client  # noqa: F401
    except ImportError:
        pythoncom = types.ModuleType("pythoncom")
        pythoncom.VT_ARRAY, pythoncom.VT_R8, pythoncom.VT_I2, pythoncom.VT_VARIANT = 0x2000, 5, 2, 12
        pythoncom.CoInitialize = pythoncom.CoUninitialize = lambda: None
        sys.modules["pythoncom"] = pythoncom

        pywintypes = types.ModuleType("pywintypes")

        class com_error(Exception):
            def __init__(self, hresult=0, strerror="", excepinfo=None, argerror=None):
                super().__init__(strerror)
                self.hresult = hresult
                self.excepinfo = excepinfo

        pywintypes.com_error = com_error
        sys.modules["pywintypes"] = pywintypes

        win32com = types.ModuleType("win32com")
        client = types.ModuleType("win32com.client")
        client.VARIANT = lambda vt, val: (vt, val)
        client.GetActiveObject = lambda prog_id: None
        win32com.client = client
        sys.modules["win32com"] = win32com
        sys.modules["win32com.client"] = client

    try:
        from mcp.server.mcpserver import MCPServer  # noqa: F401
        from mcp.types import ToolAnnotations  # noqa: F401
    except ImportError:
        mcp_pkg = types.ModuleType("mcp")
        server_pkg = types.ModuleType("mcp.server")
        mcpserver_mod = types.ModuleType("mcp.server.mcpserver")
        types_mod = types.ModuleType("mcp.types")

        class MCPServer:
            def __init__(self, name):
                self.name = name

            def tool(self, **_kwargs):
                return lambda fn: fn

            def run(self):
                pass

        types_mod.ToolAnnotations = lambda **kwargs: kwargs
        types_mod.TextContent = lambda **kwargs: types.SimpleNamespace(**kwargs)
        types_mod.ImageContent = lambda **kwargs: types.SimpleNamespace(**kwargs)
        mcpserver_mod.MCPServer = MCPServer
        sys.modules.update(
            {"mcp": mcp_pkg, "mcp.server": server_pkg, "mcp.server.mcpserver": mcpserver_mod, "mcp.types": types_mod}
        )


_pasang_pengganti()

import pywintypes  # noqa: E402
import server  # noqa: E402


# ---------------------------------------------------------------------------
# Objek tiruan AutoCAD
# ---------------------------------------------------------------------------


class PolylineTiruan:
    ObjectName = "AcDbPolyline"

    def __init__(self, handle, titik, layer="BIDANG", closed=True):
        self.Handle = handle
        self.Layer = layer
        self.Closed = closed
        self.Coordinates = tuple(v for p in titik for v in p)
        self.Area = server._luas_shoelace([tuple(p) for p in titik])


class TeksTiruan:
    ObjectName = "AcDbText"
    HorizontalAlignment = 0
    VerticalAlignment = 0

    def __init__(self, handle, isi, x, y, layer="NIB"):
        self.Handle = handle
        self.TextString = isi
        self.InsertionPoint = (x, y, 0.0)
        self.Layer = layer


class AtributTiruan:
    ObjectName = "AcDbAttribute"
    HorizontalAlignment = 0
    VerticalAlignment = 0

    def __init__(self, tag, isi, x, y):
        self.TagString = tag
        self.TextString = isi
        self.InsertionPoint = (x, y, 0.0)


class BlokTiruan:
    ObjectName = "AcDbBlockReference"
    HasAttributes = True

    def __init__(self, handle, atribut, layer="LABEL"):
        self.Handle = handle
        self.Layer = layer
        self._atribut = atribut

    def GetAttributes(self):
        return self._atribut


ENTITAS = [
    PolylineTiruan("A1", [(0, 0), (20, 0), (20, 10), (0, 10)]),  # luas 200
    PolylineTiruan("A2", [(30, 0), (45, 0), (45, 10), (30, 10)]),  # luas 150
    PolylineTiruan("A3", [(50, 0), (60, 0), (60, 10), (50, 10), (50, 0)], closed=False),  # berimpit, luas 100
    TeksTiruan("T1", "NIB 10.05.04.07.00123", 5, 5),
    BlokTiruan("B1", [AtributTiruan("NIB", "10050407009", 35, 5)]),
]


def _pilih_tiruan(_doc, tipe_dxf, layer="", kotak=None):
    tipe = set(tipe_dxf.split(","))
    peta = {"AcDbPolyline": "LWPOLYLINE", "AcDbText": "TEXT", "AcDbBlockReference": "INSERT"}
    return [e for e in ENTITAS if peta[e.ObjectName] in tipe]


@contextmanager
def _sesi_tiruan():
    yield object(), object()


class DenganAutoCADTiruan(unittest.TestCase):
    def setUp(self):
        self._asli = (server._pilih, server.sesi_autocad)
        server._pilih = _pilih_tiruan
        server.sesi_autocad = _sesi_tiruan

    def tearDown(self):
        server._pilih, server.sesi_autocad = self._asli


# ---------------------------------------------------------------------------
# Fungsi murni
# ---------------------------------------------------------------------------


class UjiGeometri(unittest.TestCase):
    def test_pusat_persegi_panjang(self):
        self.assertEqual(server._pusat_poligon([(0, 0), (10, 0), (10, 6), (0, 6)]), (5.0, 3.0))

    def test_pusat_titik_segaris(self):
        self.assertEqual(server._pusat_poligon([(0, 0), (5, 0), (10, 0)]), (5.0, 0.0))

    def test_luas_shoelace(self):
        self.assertAlmostEqual(server._luas_shoelace([(0, 0), (4, 0), (4, 3)]), 6.0)

    def test_titik_dalam_poligon(self):
        persegi = [(0, 0), (10, 0), (10, 10), (0, 10)]
        self.assertTrue(server._titik_dalam_poligon(5, 5, persegi))
        self.assertTrue(server._titik_dalam_poligon(0, 5, persegi))
        self.assertFalse(server._titik_dalam_poligon(15, 5, persegi))

    def test_titik_dalam_poligon_cekung(self):
        bentuk_l = [(0, 0), (10, 0), (10, 4), (4, 4), (4, 10), (0, 10)]
        self.assertTrue(server._titik_dalam_poligon(2, 8, bentuk_l))
        self.assertFalse(server._titik_dalam_poligon(8, 8, bentuk_l))

    def test_panjang_sisi(self):
        self.assertEqual(server._panjang_sisi([(0, 0), (3, 0), (0, 4)]), [3.0, 5.0, 4.0])

    def test_cocokkan_sisi_urutan_bebas(self):
        hasil = server._cocokkan_sisi([10.0, 20.0, 10.0, 20.0], [20.1, 10.0, 19.9, 10.2], 0.5)
        self.assertTrue(hasil["lolos"])
        self.assertNotIn("rincian", hasil)

    def test_cocokkan_sisi_jumlah_berbeda(self):
        hasil = server._cocokkan_sisi([10.0, 20.0, 10.0], [10.0, 20.0, 10.0, 20.0], 0.5)
        self.assertFalse(hasil["lolos"])
        self.assertIn("rincian", hasil)


class UjiTeks(unittest.TestCase):
    def test_bersihkan_mtext(self):
        mentah = r"{\fArial|b0|i0;Jl. Merdeka\PNo. 12\~UTARA}"
        self.assertEqual(server._bersihkan_mtext(mentah), "Jl. Merdeka\nNo. 12 UTARA")

    def test_pencocok_nomor_abaikan_pemisah(self):
        cocok = server._pembuat_pencocok("10.05.04.07.00123")
        self.assertTrue(cocok("NIB: 1005040700123"))
        self.assertFalse(cocok("NIB: 1005040700124"))
        self.assertFalse(server._pembuat_pencocok("12345")("123 45"))

    def test_pencocok_teks_biasa(self):
        self.assertTrue(server._pembuat_pencocok("jl  merdeka")("JL. MERDEKA".replace(".", "")))
        self.assertFalse(server._pembuat_pencocok("Merdeka", beda_huruf=True)("MERDEKA"))

    def test_angka_format_indonesia(self):
        self.assertEqual(server._angka_id("1.234"), 1234.0)
        self.assertEqual(server._angka_id("1.234,56"), 1234.56)
        self.assertEqual(server._angka_id("12,5"), 12.5)
        self.assertEqual(server._angka_id("12.50"), 12.5)
        self.assertIsNone(server._angka_id("abc"))

    def test_urai_surat_ukur(self):
        teks = (
            "SURAT UKUR Nomor : 00456/Sukamaju/2021\n"
            "NIB : 10.05.04.07.00123\n"
            "Luas : 1.234 M2\n"
            "Hak Milik No. 789\n"
            "Sisi utara 25,40 m, sisi timur 48,58 m"
        )
        hasil = server._urai_surat_ukur(teks)
        self.assertEqual(hasil["nib"], ["1005040700123"])
        self.assertEqual(hasil["luas_m2"], [1234.0])
        self.assertEqual(hasil["nomor_surat_ukur"], ["00456/Sukamaju/2021"])
        self.assertEqual(hasil["nomor_hak"], ["789"])
        self.assertEqual(hasil["kandidat_sisi_m"], [25.4, 48.58])

    def test_urai_halaman(self):
        self.assertEqual(server._urai_halaman("", 3), [0, 1, 2])
        self.assertEqual(server._urai_halaman("1-2,5", 3), [0, 1])
        with self.assertRaises(server.GalatAutoCAD):
            server._urai_halaman("x", 3)

    def test_cek_handle(self):
        self.assertEqual(server._cek_handle(" 1a2f "), "1A2F")
        with self.assertRaises(server.GalatAutoCAD):
            server._cek_handle("")
        with self.assertRaises(server.GalatAutoCAD):
            server._cek_handle('1A")(command "ERASE')

    def test_json_ringkas_buang_kosong(self):
        self.assertEqual(server._json({"a": 1, "b": None, "c": [], "d": {"e": ""}}), '{"a":1}')

    def test_coba_ulang_saat_sibuk(self):
        status = {"panggilan": 0}

        def tidak_stabil():
            status["panggilan"] += 1
            if status["panggilan"] < 3:
                raise pywintypes.com_error(-2147418111, "sibuk")
            return "ok"

        self.assertEqual(server._coba_ulang(tidak_stabil, ulang=3, jeda=0.001), "ok")
        self.assertEqual(status["panggilan"], 3)


# ---------------------------------------------------------------------------
# Alur tool dengan AutoCAD tiruan
# ---------------------------------------------------------------------------


class UjiTool(DenganAutoCADTiruan):
    def test_cari_bidang_luas(self):
        hasil = json.loads(server.cari_bidang_luas(155, toleransi_persen=5))
        self.assertTrue(hasil["ok"])
        self.assertEqual([k["h"] for k in hasil["kandidat"]], ["A2"])
        self.assertNotIn("sisi", hasil["kandidat"][0])

    def test_polyline_ujung_berimpit_dianggap_tertutup(self):
        hasil = json.loads(server.cari_bidang_luas(100, toleransi_persen=1))
        self.assertEqual(hasil["kandidat"][0]["h"], "A3")
        self.assertTrue(hasil["kandidat"][0]["ujung_berimpit"])

    def test_cari_bidang_di_titik(self):
        hasil = json.loads(server.cari_bidang_di_titik(35, 5))
        self.assertEqual([b["h"] for b in hasil["bidang"]], ["A2"])

    def test_cari_teks_termasuk_atribut(self):
        hasil = json.loads(server.cari_teks("1005040700"))
        self.assertEqual({t["h"] for t in hasil["teks"]}, {"T1", "B1"})
        atribut = next(t for t in hasil["teks"] if t["h"] == "B1")
        self.assertEqual(atribut["tag"], "NIB")

    def test_teks_sekitar(self):
        hasil = json.loads(server.teks_sekitar(5, 5, radius=3))
        self.assertEqual([t["h"] for t in hasil["teks"]], ["T1"])

    def test_validasi_bidang_sesuai(self):
        hasil = json.loads(
            server.validasi_bidang(
                kata_kunci="10.05.04.07.00123", luas_target=201, panjang_sisi=[20, 10, 20, 10], zoom=False
            )
        )
        self.assertEqual(hasil["hasil"], "sesuai")
        self.assertEqual(hasil["bidang"]["h"], "A1")
        self.assertEqual(hasil["bidang"]["penanda"]["h"], "T1")

    def test_validasi_bidang_tidak_sesuai(self):
        hasil = json.loads(server.validasi_bidang(kata_kunci="1005040700123", luas_target=250, zoom=False))
        self.assertEqual(hasil["hasil"], "tidak_sesuai")
        self.assertEqual(hasil["bidang"]["selisih_luas"], -50.0)

    def test_validasi_bidang_cadangan_luas(self):
        hasil = json.loads(server.validasi_bidang(kata_kunci="99999999", luas_target=150, zoom=False))
        self.assertEqual(hasil["bidang"]["h"], "A2")
        self.assertTrue(any("tidak ditemukan" in c for c in hasil["catatan"]))

    def test_validasi_tanpa_masukan(self):
        hasil = json.loads(server.validasi_bidang(zoom=False))
        self.assertFalse(hasil["ok"])

    def test_gambar_validasi_masukan(self):
        hasil = json.loads(server.gambar("lingkaran", [[0, 0]], radius=0))
        self.assertFalse(hasil["ok"])
        hasil = json.loads(server.gambar("polyline", [[0, 0], [1, 1]], tertutup=True))
        self.assertFalse(hasil["ok"])

    def test_pdf_tidak_ada(self):
        konten = server.baca_pdf_surat_ukur(r"D:\tidak\ada.pdf")
        hasil = json.loads(konten[0].text)
        self.assertFalse(hasil["ok"])
        self.assertIn("tidak ditemukan", hasil["pesan"])

    def test_pdf_hasil_foto_scan(self):
        import io
        from PIL import Image

        buf = io.BytesIO()
        Image.new("RGB", (200, 100), color="white").save(buf, format="PNG")
        jpeg_bytes = server._optimalkan_gambar_jpeg(buf.getvalue())
        self.assertTrue(jpeg_bytes.startswith(b"\xff\xd8"))

        asli = (server._baca_teks_pdf, server._ekstrak_gambar_pdf, server._ocr_windows_gambar)
        server._baca_teks_pdf = lambda _p, _h="": ("", 1, [0])
        server._ekstrak_gambar_pdf = lambda _p, _i, maks_gambar=3: [jpeg_bytes]
        server._ocr_windows_gambar = lambda _g: "SURAT UKUR\nNIB 10.05.04.07.00123\nLuas 250 m2"
        try:
            konten = server.baca_pdf_surat_ukur("scan.pdf")
            self.assertEqual(len(konten), 2)
            meta = json.loads(konten[0].text)
            self.assertTrue(meta["ok"])
            self.assertEqual(meta["sumber"], "foto_scan")
            self.assertEqual(meta["nib"], ["1005040700123"])
            self.assertEqual(meta["luas_m2"], [250.0])
            self.assertEqual(konten[1].mime_type, "image/jpeg")
        finally:
            server._baca_teks_pdf, server._ekstrak_gambar_pdf, server._ocr_windows_gambar = asli


class UjiKoordinatDanReferensi(DenganAutoCADTiruan):
    def test_urai_sistem_koordinat(self):
        nama, lon0, k0, fe, fn = server._urai_sistem_koordinat("TM3-49.2")
        self.assertIn("49.2", nama)
        self.assertEqual((lon0, k0, fe, fn), (112.5, 0.9999, 200000.0, 1500000.0))

        nama_epsg, lon0_e, *_ = server._urai_sistem_koordinat("EPSG:23836")
        self.assertIn("23836", nama_epsg)
        self.assertEqual(lon0_e, 112.5)

        nama_utm, lon0_u, k0_u, fe_u, fn_u = server._urai_sistem_koordinat("UTM-49S")
        self.assertEqual((lon0_u, k0_u, fe_u, fn_u), (111.0, 0.9996, 500000.0, 10000000.0))

        with self.assertRaises(server.GalatAutoCAD):
            server._urai_sistem_koordinat("TIDAK_ADA")

    def test_bolak_balik_tm3_dan_utm(self):
        lat_asal, lon_asal = -7.1502, 111.8815
        for kode in ("TM3-49.2", "UTM-49S", "EPSG:23834"):
            _, lon0, k0, fe, fn = server._urai_sistem_koordinat(kode)
            x, y = server._wgs84_ke_tm(lat_asal, lon_asal, lon0, k0, fe, fn)
            lat_balik, lon_balik = server._tm_ke_wgs84(x, y, lon0, k0, fe, fn)
            self.assertAlmostEqual(lat_balik, lat_asal, places=7)
            self.assertAlmostEqual(lon_balik, lon_asal, places=7)

    def test_tool_konversi_koordinat(self):
        ke_wgs = json.loads(server.konversi_koordinat("TM3-49.2", x=131630.0, y=709000.0))
        self.assertTrue(ke_wgs["ok"])
        lat, lon = ke_wgs["wgs84"]
        self.assertTrue(-8.0 < lat < -6.5 and 111.0 < lon < 113.0)
        self.assertIn("bhumi", ke_wgs["tautan"])

        ke_dwg = json.loads(server.konversi_koordinat("TM3-49.2", lat=lat, lon=lon))
        self.assertAlmostEqual(ke_dwg["dwg"][0], 131630.0, places=1)
        self.assertAlmostEqual(ke_dwg["dwg"][1], 709000.0, places=1)

    def test_referensi_spasial_katalog(self):
        hasil = json.loads(server.cek_referensi_spasial(aksi="katalog"))
        self.assertTrue(hasil["ok"])
        self.assertIn("bhumi_atrbpn", hasil["katalog"])
        self.assertIn("esdm_air_tanah", hasil["katalog"])

    def test_referensi_spasial_cek_titik_tiruan(self):
        asli_http = server._http_json

        def _http_tiruan(url, params=None, timeout=10):
            if "nominatim.openstreetmap.org/reverse" in url:
                return {"display_name": "Sukamaju, Bojonegoro", "address": {"village": "Sukamaju", "county": "Bojonegoro"}}
            return {"features": [{"attributes": {"zona": "Aman"}}]}

        server._http_json = _http_tiruan
        try:
            hasil = json.loads(server.cek_referensi_spasial(aksi="cek_titik", lat=-7.15, lon=111.88))
            self.assertTrue(hasil["ok"])
            self.assertEqual(hasil["wilayah"]["desa"], "Sukamaju")
            self.assertEqual(hasil["esdm"]["esdm_air_tanah"]["jumlah"], 1)
            self.assertIn("bhumi", hasil["tautan"])
        finally:
            server._http_json = asli_http


class UjiPuzzleDanTetangga(DenganAutoCADTiruan):
    def test_hapus_titik_segaris(self):
        # Persegi panjang 10x5 dengan 1 titik ekstra di tengah sisi bawah
        kotak_kotor = [(0, 0), (5, 0), (10, 0), (10, 5), (0, 5)]
        rapi = server._hapus_titik_segaris(kotak_kotor)
        self.assertEqual(len(rapi), 4)

    def test_sudut_dalam_bentuk_l(self):
        bentuk_l = [(0, 0), (10, 0), (10, 4), (4, 4), (4, 10), (0, 10)]
        sudut = server._sudut_dalam_poligon(bentuk_l)
        self.assertEqual(sudut, [90.0, 90.0, 90.0, 270.0, 90.0, 90.0])

    def test_jarak_poligon_dan_arah(self):
        a = [(0, 0), (10, 0), (10, 10), (0, 10)]
        b_nempel = [(10, 0), (20, 0), (20, 10), (10, 10)]
        c_seberang = [(0, 14), (10, 14), (10, 24), (0, 24)]
        self.assertEqual(server._jarak_poligon(a, b_nempel), 0.0)
        self.assertAlmostEqual(server._jarak_poligon(a, c_seberang), 4.0)
        self.assertEqual(server._arah_kompas(0, 15), "Utara")
        self.assertEqual(server._arah_kompas(15, 0), "Timur")

    def test_cari_bidang_puzzle_rotasi_dan_tetangga(self):
        # Bentuk L diputar 90 derajat & digeser ke (100, 100), ditambah 2 tetangga
        l_asal = [(0, 0), (10, 0), (10, 4), (4, 4), (4, 10), (0, 10)]
        l_putar = [(100 - y, 100 + x) for x, y in l_asal]
        # Geser titik awal 2 posisi agar menguji pergeseran siklik
        l_putar_geser = l_putar[2:] + l_putar[:2]

        tetangga_utara = [(90, 112), (100, 112), (100, 122), (90, 122)]  # luas 100, jarak 2m di Utara
        tetangga_timur = [(100, 100), (115, 100), (115, 110), (100, 110)]  # luas 150, nempel di Timur

        asli_pilih = server._pilih
        entitas_uji = [
            PolylineTiruan("P1", l_putar_geser),
            PolylineTiruan("N1", tetangga_utara),
            PolylineTiruan("E1", tetangga_timur),
            TeksTiruan("TN1", "NIB 99887766", 95, 117),
        ]

        def _pilih_uji(_doc, tipe_dxf, layer="", kotak=None):
            tipe = set(tipe_dxf.split(","))
            peta = {"AcDbPolyline": "LWPOLYLINE", "AcDbText": "TEXT", "AcDbBlockReference": "INSERT"}
            return [e for e in entitas_uji if peta[e.ObjectName] in tipe]

        asli_ambil = server._ambil_objek
        server._pilih = _pilih_uji
        server._ambil_objek = lambda _doc, h: (h.upper(), next(e for e in entitas_uji if e.Handle == h.upper()))
        try:
            hasil = json.loads(
                server.cari_bidang_puzzle(
                    titik=l_asal,
                    radius_tetangga=5.0,
                    tetangga_harapan=[{"arah": "Utara", "luas": 100}],
                    zoom=False,
                )
            )
            self.assertTrue(hasil["ok"])
            self.assertEqual(hasil["kandidat"][0]["h"], "P1")
            self.assertGreaterEqual(hasil["kandidat"][0]["skor_bentuk_persen"], 99.0)
            self.assertEqual(hasil["kandidat"][0]["total_tetangga"], 2)
            self.assertEqual(hasil["kandidat"][0]["cek_tetangga_harapan"]["cocok"], 1)

            # Cek mode inspeksi tetangga langsung via handle
            inspeksi = json.loads(server.cari_bidang_puzzle(handle="P1", radius_tetangga=5.0, zoom=False))
            self.assertEqual(inspeksi["mode"], "inspeksi_tetangga")
            nempel = next(t for t in inspeksi["bidang"]["tetangga"] if t["h"] == "E1")
            self.assertEqual(nempel["hubungan"], "berimpit_sisi")
            utara = next(t for t in inspeksi["bidang"]["tetangga"] if t["h"] == "N1")
            self.assertEqual(utara["teks_di_dalam"][0]["teks"], "NIB 99887766")
        finally:
            server._pilih = asli_pilih
            server._ambil_objek = asli_ambil

    def test_plot_bidang_kw4_menempel_tetangga(self):
        # Tetangga A1: (0,0)->(20,0)->(20,10)->(0,10), sisi indeks 2 adalah (20,10)->(0,10)
        asli_ambil = server._ambil_objek
        server._ambil_objek = lambda _doc, h: (h.upper(), next(e for e in server._pilih(None, "LWPOLYLINE") if e.Handle == h.upper()))
        try:
            # Putar "cw" dari sisi atas A1 -> mengarah ke lahan kosong di Utara (y=10..25), tidak overlap
            bebas = json.loads(
                server.plot_bidang_kw4(
                    panjang_sisi=[20.0, 15.0, 20.0, 15.0],
                    handle_tetangga="A1",
                    indeks_sisi_tetangga=2,
                    arah_putar="cw",
                    simpan_ke_dwg=False,
                )
            )
            self.assertTrue(bebas["ok"])
            self.assertTrue(bebas["pratinjau"])
            self.assertAlmostEqual(bebas["luas_m2"], 300.0)
            self.assertAlmostEqual(bebas["galat_penutup_m"], 0.0, places=4)
            self.assertNotIn("tumpang_tindih_dengan", bebas)

            # Putar "ccw" dari sisi atas A1 -> masuk ke dalam A1, harus terdeteksi tumpang tindih
            nabrak = json.loads(
                server.plot_bidang_kw4(
                    panjang_sisi=[20.0, 10.0, 20.0, 10.0],
                    handle_tetangga="A1",
                    indeks_sisi_tetangga=2,
                    arah_putar="ccw",
                    simpan_ke_dwg=False,
                )
            )
            self.assertIn("A1", nabrak["tumpang_tindih_dengan"])
        finally:
            server._ambil_objek = asli_ambil


if __name__ == "__main__":
    unittest.main()
