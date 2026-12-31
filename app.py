"""
MDM Automation - Streamlit app (Streamlit Community Cloud + Neon PostgreSQL)
Jalankan lokal : streamlit run app.py   (DATABASE_URL dari .streamlit/secrets.toml atau variabel lingkungan)
Deploy         : lihat DEPLOY.md

==============================================================================
PETA ISI SCRIPT (baca bagian ini dulu bila baru belajar kode ini)
==============================================================================
Aplikasi ini merapikan data outlet baru (dari Excel distributor), mencocokkannya dengan data master,
lalu menyimpan hasilnya ke database. Isi script diurutkan dari bagian dasar ke tampilan:

  MODUL 1   Kota            : kamus alias kota, pembersihan nama kota.
  MODUL 2   Nama & Segmen   : merapikan nama outlet (PNAMLANG) menjadi pola "NAMA (KOTA), SEGMEN".
  MODUL 2B  Cocokkan CUST_ID: mencari outlet baru yang ternyata sudah ada di master (nama + alamat mirip).
  MODUL 3   Mesin MDM       : run_mdm (menjalankan semua tahap), beri_id (membuat ID_STR_OUTLET),
                              selesaikan (menyusun master akhir), susun_log (catatan perubahan).
  MODUL 4   Pedoman ID      : kode segmen / provinsi / kab-kota untuk membentuk ID_STR_OUTLET.
  NEON      Database        : membaca & menulis master, pedoman, riwayat ke PostgreSQL (Neon).
  EXCEL     Unduhan         : membuat file Excel/CSV dan filter bergaya Excel.
  UI        Tampilan        : halaman Streamlit. Hanya ada 2 menu:
              1) "Update Data Baru"  -> page_update  (beranda + Tahap 1 & 2 + data pendukung)
              2) "Riwayat & Unduh"   -> page_riwayat (riwayat simpan, perubahan outlet, ganti ID,
                                        koreksi kota, unduhan master, unduhan ID baru)

Format ID_STR_OUTLET : KodeSegmen.KodeProvinsi.KodeKabKota.NomorUrut  (contoh 3.12.45.678)
Alur kerja pengguna  : unggah Excel -> Tahap 1 (periksa hasil cleansing) -> Tahap 2 (cocokkan dengan master,
                       putuskan baris yang sama dengan master) -> simpan ke master.
==============================================================================
"""
import io
import re
from collections import defaultdict

import streamlit as _st

import numpy as np
import pandas as pd

# ==============================================================================
# MODUL 1: STANDARDISASI KOTA & KAMUS ALIAS
# Tujuan: menyeragamkan nama kota. Nama lain/ibu kota kabupaten (mis. SOLO) diganti ke nama resmi (KOTA SURAKARTA).
# Untuk menambah alias baru, tambahkan satu baris pada KAMUS_17_DAERAH:  "NAMA ALIAS": "NAMA RESMI".
# ==============================================================================
KAMUS_17_DAERAH = {
    "SAMPIT": "KAB. KOTAWARINGIN TIMUR", "BATURAJA": "KAB. OGAN KOMERING ULU",
    "SUNGGUMINASA": "KAB. GOWA", "MUARABUNGO": "KAB. BUNGO", "MUARA BUNGO": "KAB. BUNGO",
    "TONDANO": "KAB. MINAHASA", "WATAMPONE": "KAB. BONE", "PADANGSIDEMPUAN": "KOTA PADANGSIDIMPUAN",
    "PADANGSIDIMPUAN": "KOTA PADANGSIDIMPUAN", "SEMARAPURA": "KAB. KLUNGKUNG",
    "SENGKANG": "KAB. WAJO", "TANJUNGTABALONG": "KAB. TABALONG", "TANJUNG TABALONG": "KAB. TABALONG",
    "BIAK": "KAB. BIAK NUMFOR", "AMBOINA": "KOTA AMBON", "LHOSEUMAWE": "KOTA LHOKSEUMAWE",
    "LHOKSEUMAWE": "KOTA LHOKSEUMAWE", "TANJUNG UBAN": "KAB. BINTAN", "TANJUNGUBAN": "KAB. BINTAN",
    "KUALATUNGKAL": "KAB. TANJUNG JABUNG BARAT", "KUALA TUNGKAL": "KAB. TANJUNG JABUNG BARAT",
    "MATARAM BARAT": "KOTA MATARAM", "MATARAMBARAT": "KOTA MATARAM",
    "SURABAYA BARAT": "KOTA SURABAYA", "SURABAYABARAT": "KOTA SURABAYA",
    "SOLO": "KOTA SURAKARTA", "PURWOKERTO": "KAB. BANYUMAS", "SERPONG": "KOTA TANGERANG SELATAN",
    # ibukota kabupaten -> nama kabupaten resmi
    "AMUNTAI": "KAB. HULU SUNGAI UTARA",
    "LIMBOTO": "KAB. GORONTALO",
    "LUBUKBASUNG": "KAB. AGAM",
    "LUBUK BASUNG": "KAB. AGAM",
    "POLEWALI": "KAB. POLEWALI MANDAR",
    "PLEIHARI": "KAB. TANAH LAUT",
    "PELAIHARI": "KAB. TANAH LAUT",
    "RANGKASBITUNG": "KAB. LEBAK",
    "TAHUNA": "KAB. KEPULAUAN SANGIHE",
    "TAKENGON": "KAB. ACEH TENGAH",
    "TANGGERONG": "KAB. KUTAI KARTANEGARA",
    "TENGGARONG": "KAB. KUTAI KARTANEGARA",
    "PUTUSSIBAU": "KAB. KAPUAS HULU",
    "KUALAKAPUAS": "KAB. KAPUAS",
    "KUALA KAPUAS": "KAB. KAPUAS",
    "PANYABUNGAN": "KAB. MANDAILING NATAL",
    "CIBINONG": "KAB. BOGOR",
    "CIPUTAT": "KOTA TANGERANG SELATAN",
    "BATUSANGKAR": "KAB. TANAH DATAR",
    "BATU SANGKAR": "KAB. TANAH DATAR",
}


def kota_dari_kamus(val):
    """True bila nama kota di data diganti lewat KAMUS_17_DAERAH (hasilnya sudah dipastikan benar, tidak perlu cek kecamatan)."""
    if val is None or pd.isna(val):
        return False
    s = re.sub(r"^(VIVA\s+(APOTEK|APT\.?|FARMA)\b|APOTEK\s+VIVA\b)[\s\-\:\.]*", "", str(val).strip(), flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s).strip().upper()
    return s in KAMUS_17_DAERAH or re.sub(r"[^A-Z0-9]", "", s) in KAMUS_17_DAERAH


def clean_viva_dan_daerah(val):
    if pd.isna(val):
        return val
    s = str(val).strip()
    s = re.sub(r"^(VIVA\s+(APOTEK|APT\.?|FARMA)\b|APOTEK\s+VIVA\b)[\s\-\:\.]*", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s).strip()
    s_upper = s.upper()
    s_nospace = re.sub(r"[^A-Z0-9]", "", s_upper)
    if s_upper in KAMUS_17_DAERAH:
        return KAMUS_17_DAERAH[s_upper]
    if s_nospace in KAMUS_17_DAERAH:
        return KAMUS_17_DAERAH[s_nospace]
    return s


# ==============================================================================
# MODUL 2: CLEANSING NAMA & SEGMENTASI
# Tujuan: membuang kata tambahan pada nama outlet (APOTEK, KLINIK PRATAMA, lokasi dalam kurung, dst.)
# lalu menyusun ulang menjadi pola: NAMA (KOTA), SEGMEN.  SEGMENT_SUFFIX = tabel segmen -> akhiran nama.
# ==============================================================================
SEGMENT_SUFFIX = {
    "APT": "APT", "APOTEK": "APT", "KFA": "APT", "INSTANSI": "PT", "PMI": "PMI",
    "RS.PEM": "RS", "RS PEM": "RS", "RSUD": "RSUD", "RSUP": "RSUP", "RS.SWA": "RS",
    "RS.SWASTA": "RS", "RS IHC": "RS", "RS.TNI-POL": "RS", "RS.UNIV": "RS UNIV",
    "MMR": "MART", "TENDER": "TENDER", "PKM": "PKM", "RET": "TOKO", "LAB": "LAB",
    "POL": "KLINIK", "TOB": "TO", "INS": "INS", "PBF": "PT", "DINKES": "DINKES", "USE": "USE",
}
# kata utuh (bukan substring) agar "UNIVERSAL" tidak ikut terdeteksi sebagai universitas
_UNIV_RE = re.compile(r"\b(UNIVERSITAS|UNIV|FAKULTAS|FKUI|UGM)\b")


# Kata kunci nama -> suffix khusus (hanya untuk konteks RS: segmen RS* atau nama memuat RS/RSU/RUMAH SAKIT)
_RS_KONTEKS = re.compile(r"^RS\b|\b(RS|RSU|RSUD|RSUP|RSIA|RSAD|RSAL|RSAU|RSB|RSJ|RUMAH SAKIT)\b")
_KATA_SUFIKS = [
    (re.compile(r"\bTNI\s*-?\s*AD\b"), "RSAD"),
    (re.compile(r"\bTNI\s*-?\s*AL\b"), "RSAL"),
    (re.compile(r"\bTNI\s*-?\s*AU\b"), "RSAU"),
    (re.compile(r"\bBHAYANGKARA\b"), "RSPOL"),
]
SUFIKS_EKSTRA = {"RSAD", "RSAL", "RSAU", "RSPOL"}


def bangun_nama(dasar, kota, segment, suffix=None):
    """Pola PNAMLANG_AKHIR di master: NAMA (KOTA), SUFFIX. `suffix` (jika ada) menggantikan suffix bawaan segmen."""
    seg = "" if segment is None or pd.isna(segment) else str(segment).strip().upper()
    suffix = suffix if (suffix is not None and not pd.isna(suffix) and str(suffix).strip()) else SEGMENT_SUFFIX.get(seg, "")
    t = "" if dasar is None or pd.isna(dasar) else str(dasar).strip()
    if not t:
        return ""
    if kota is not None and not pd.isna(kota) and str(kota).strip():
        t = f"{t} ({str(kota).strip()})"
    return f"{t}, {suffix}" if suffix else t


# Deskriptor fasilitas yang menumpang setelah koma di belakang nama, mis. 'SEPULU, PUSKESMAS', 'SAIYO, APT PARIAMAN',
# 'FAISAL, RSI., APT.', 'SKINVEST, KLINIK PRATAMA SIDOARJO': seluruh bagian setelah koma dibuang (suffix dibangun dari segmen).
_RX_DESKRIPTOR_KOMA = re.compile(
    r"\s*,\s*(?:KLINIK\s+(?:PRATAMA|UTAMA)\b.*|(?:UTAMA|PRATAMA)\s+KLINIK\b.*|KLINIK\.?\s*|"
    r"(?:PUSKESMAS|PKM|PKU|APOTEK|APOTIK|APT|RUMAH\s+SAKIT|RS[A-Z]{0,5})\b.*)$")
# 'PUTRI APT, BT SANGKAR' -> 'PUTRI' (APT di tengah nama, lokasi setelah koma)
_RX_APT_LOKASI = re.compile(r"^(.+?)\s+(?:APT|APOTEK|APOTIK)\.?\s*,.*$")
# Prefix fasilitas generik; \b mencegah 'APOTEKKU' terpotong jadi 'KU'. KLINIK PRATAMA/UTAMA dibuang utuh.
_RX_PREFIX_FASILITAS = re.compile(
    r"^(?:UPTD|UPT|PUSKESMAS|PKM|RUMAH\s+SAKIT|RSUD|RSUP|RSIA|RSAD|RSAL|RSAU|RSPOL|RSU?|"
    r"APOTEK|APOTIK|APT|AP|KLINIK\s+(?:PRATAMA|UTAMA)|KLINIK)\b\.?\s*[,:\-]?\s*")
# Awalan khusus rumah sakit: RSIA -> IBU DAN ANAK, RSI -> ISLAM, RUMKIT dibuang (sisa nama dipertahankan).
_AWALAN_RS_KHUSUS = (
    (re.compile(r"^RSIA\b\.?[\s,:\-]*"), "IBU DAN ANAK "),
    (re.compile(r"^RSI\b\.?[\s,:\-]*"), "ISLAM "),
    (re.compile(r"^RUMKIT\b\.?[\s,:\-]*"), ""),
)
_RX_DINKES = re.compile(r"^(?:DINAS\s+KESEHATAN|DINKES)\b\.?[\s,:\-]*")
_RX_WILAYAH_AWAL = re.compile(r"^(?:KABUPATEN|KAB|KOTA|PROVINSI|PROV)\b\.?\s+")
_RX_KURUNG_AKHIR = re.compile(r"\s*\(([^()]*)\)\s*$")
_KURUNG_NAMA = {"PERSERO", "TBK", "PERSERO TBK", "PERSERO, TBK"}   # kurung yang bagian dari nama, tidak dibuang


def _buang_kurung_akhir(name):
    """Buang kurung di akhir nama yang berisi singkatan/lokasi, mis. '(KAB. TGL)', '(BTG)', '(RANTAU PRAPAT)'.
    Lokasi resmi diambil dari kolom kota. Kurung yang memuat angka ('(24 JAM)') atau (PERSERO) dipertahankan."""
    while True:
        m = _RX_KURUNG_AKHIR.search(name)
        if not m or re.search(r"\d", m.group(1)) or m.group(1).strip() in _KURUNG_NAMA:
            return name
        name = name[:m.start()].rstrip()


def _buang_awalan_wilayah(t):
    t = t.strip(" ,.-")
    while _RX_WILAYAH_AWAL.match(t):
        t = _RX_WILAYAH_AWAL.sub("", t, count=1).strip(" ,.-")
    return t


def clean_name_parts(raw_name, raw_segment):
    """Kembalikan (nama dasar tanpa descriptor lokasi/fasilitas & suffix, segmen, suffix khusus)."""
    if pd.isna(raw_name) or str(raw_name).strip() == "":
        return "", "", None

    name = str(raw_name).strip().upper()
    segment = str(raw_segment).strip().upper() if pd.notna(raw_segment) else ""

    # Normalisasi format yang umum muncul dari Excel.
    name = re.sub(r'"{2,}', '"', name)
    name = re.sub(r"\s+", " ", name).strip()
    name = re.sub(r"\bK\s*-\s*24\b", "K24", name)
    ada_pt = bool(re.match(r"^PT\b", name))          # nama diawali PT: akhiran nama menjadi ', PT' (apa pun segmennya)
    name = re.sub(r"^PT\b\.?[\s,]*", "", name)

    # DINAS KESEHATAN / DINKES: nama = wilayahnya (tanpa KABUPATEN/KAB./KOTA/PROVINSI), segmen TDR, suffix DINKES.
    # Contoh: DINKES KABUPATEN PESISIR BARAT -> PESISIR BARAT; DINAS KESEHATAN PROVINSI KALBAR -> KALBAR.
    if _RX_DINKES.match(name):
        sisa = _RX_DINKES.sub("", name, count=1)
        sisa = re.sub(r"\s*,\s*(?:DINKES|TDR)\.?\s*$", "", sisa)
        sisa = _buang_kurung_akhir(sisa.strip())
        dasar = _buang_awalan_wilayah(sisa) or "DINAS KESEHATAN"
        return dasar, "TDR", "DINKES"

    # 'PUTRI APT, BT SANGKAR' -> 'PUTRI'; deskriptor fasilitas setelah koma ('SEPULU, PUSKESMAS') dibuang.
    name = _RX_APT_LOKASI.sub(r"\1", name)
    name = _RX_DESKRIPTOR_KOMA.sub("", name)
    # Kata layanan yang bukan bagian nama dibuang di posisi mana pun: RAWAT INAP, RAWAT JALAN, KLINIK PRATAMA/UTAMA.
    name = re.sub(r"\bRAWAT\s+(?:INAP|JALAN)\b", " ", name)
    name = re.sub(r"\s+KLINIK\s+(?:PRATAMA|UTAMA)\b", " ", name)
    name = re.sub(r"\s+", " ", name).strip()
    awal = name   # cadangan bila semua isi nama terbuang (mis. 'RSUD KAB. SORONG' -> 'SORONG')

    # Buang keterangan lokasi setelah slash, mis. /BONE, /JPR,
    # /SELAYAR, /BANGGAI LAUT. Descriptor segment di depannya juga dibuang.
    name = re.sub(
        r"\s*,?\s*(?:APT|APOTEK|APOTIK|KLINIK(?:\s+(?:PRATAMA|UTAMA))?|"
        r"RSU?\.?|RSUD|RSUP|RSIA|RSAD|RSAL|RSAU|RSPOL)?\s*/\s*[A-Z0-9][A-Z0-9 .'-]*$",
        "", name, flags=re.IGNORECASE)
    name = re.sub(r"\s*/\s*[A-Z0-9][A-Z0-9 .'-]*$", "", name)

    # Singkatan/lokasi dalam kurung di ujung nama dibuang: (KAB. TGL), (BTG), (KDS), (RANTAU PRAPAT).
    name = _buang_kurung_akhir(name)

    # Buang lokasi kabupaten yang tersisip di nama, dan kode lokasi seperti (PML).
    name = re.sub(r"\s+KAB(?:UPATEN)?\.?\s+[A-Z][A-Z .'-]*?(?:\s+\([A-Z0-9]+\))?$", "", name)
    name = re.sub(r"\s+\(PML\)\s*$", "", name)

    # Deteksi suffix khusus rumah sakit sebelum descriptor dibersihkan.
    konteks_rs = segment.startswith("RS") or bool(_RS_KONTEKS.search(name))
    suffix_khusus = None
    if konteks_rs:
        for rx, sfx in _KATA_SUFIKS:
            if rx.search(name):
                suffix_khusus = sfx
                break

    if _UNIV_RE.search(name) and (segment.startswith("RS") or re.search(r"\bRS\b", name)):
        segment = "RS.UNIV"
        if suffix_khusus is None:
            suffix_khusus = "RS UNIV"

    # RSIA / RSI / RUMKIT di depan nama diganti sebelum prefix generik dibuang.
    for rx, ganti in _AWALAN_RS_KHUSUS:
        if rx.match(name):
            sisa = rx.sub("", name, count=1).strip()
            if sisa:
                name = (ganti + sisa).strip()
            break

    # Prefix fasilitas generik. RSU. APBD -> nama tidak menyisakan APBD.
    for _ in range(3):   # bisa berlapis, mis. 'UPT PUSKESMAS RANTANG'
        tanpa = _RX_PREFIX_FASILITAS.sub("", name, count=1)
        if tanpa == name or not tanpa.strip():
            break
        name = tanpa

    # Descriptor fasilitas generik di ujung nama.
    name = re.sub(r"(?:,\s*|\s+)KLINIK\s+(?:PRATAMA|UTAMA)\s*$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"(?:,\s*)RSU\.?\s+APBD\s*$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"(?:,\s*|\s+)(?:KLINIK|APOTEK|APOTIK|APT|RSU|RSUD|RSUP|RSIA)\.?\s*$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"\s+APBD\s*$", "", name, flags=re.IGNORECASE)

    # Hapus suffix segment, termasuk format tanpa spasi: ',APT'.
    suffixes = sorted(set(SEGMENT_SUFFIX.values()) | SUFIKS_EKSTRA, key=len, reverse=True)
    for sfx in suffixes:
        name = re.sub(r",\s*" + re.escape(sfx) + r"\.?\s*$", "", name, flags=re.IGNORECASE)
        name = re.sub(r"\s+" + re.escape(sfx) + r"\.?\s*$", "", name, flags=re.IGNORECASE)

    name = re.sub(r"\s+", " ", name).strip(" ,.-")
    if not name:   # semua isi terbuang: pakai nama wilayah/inti dari teks awal ('RSUD KAB. SORONG' -> 'SORONG')
        name = _buang_awalan_wilayah(_buang_kurung_akhir(_RX_PREFIX_FASILITAS.sub("", awal, count=1)))
    if segment == "DINKES":   # segmen DINKES di data = TDR; nama tetap berakhiran ', DINKES'
        segment = "TDR"
        suffix_khusus = suffix_khusus or "DINKES"
    if ada_pt and suffix_khusus is None:
        suffix_khusus = "PT"
    return name, segment, suffix_khusus


def clean_name_and_segment(raw_name, raw_segment, kota=None):
    dasar, segment, sfx = clean_name_parts(raw_name, raw_segment)
    return bangun_nama(dasar, kota, segment, sfx), segment


def buang_lokasi_nama(nama, pedoman):
    """Buang lokasi di ujung nama bila lokasi itu nama kab/kota di pedoman, mis. 'AP.AMPUH - PATI' -> 'AP.AMPUH',
    'PADANG EYE CENTER, AGAM' -> 'PADANG EYE CENTER'. Lokasi resmi sudah ada di kolom kota. Tanpa pedoman: tidak diubah."""
    if nama is None or pd.isna(nama) or not pedoman or not pedoman.get("by_base"):
        return nama
    t = str(nama).strip().upper()
    for rx in (r"^(.*\S)\s+-\s+([A-Z][A-Z .']*)$", r"^(.*\S)\s*,\s*([A-Z][A-Z .']*)$"):
        m = re.match(rx, t)
        if m and _kunci_teks(m.group(2)) in pedoman["by_base"]:
            t = m.group(1).strip()
    return t


def buang_kota_di_akhir(dasar, kota):
    """Buang nama kota yang menempel di ujung nama dasar, mis. 'HERMINA BADUNG' + KAB. BADUNG -> 'HERMINA'.
    Nama tidak boleh sampai kosong: bila isinya hanya nama kota, dibiarkan."""
    if not dasar or kota is None or pd.isna(kota):
        return dasar
    k = re.sub(r"^(?:KAB|KOTA)\.?\s+", "", _norm_kab(kota))
    t = str(dasar)
    if k and t.upper().endswith(" " + k) and len(t) > len(k) + 1:
        return t[:-(len(k) + 1)].rstrip(" ,.-")
    return dasar


# Nama akhir 'NAMA (KOTA), SUFFIX' dipecah kembali bila pengguna mengedit nama langsung. Dengan begitu nama dasar dan
# akhiran hasil edit manual (mis. ', PT') ikut terbawa saat kota/segmen diubah kemudian, tidak hilang.
_RX_NAMA_AKHIR = re.compile(r"^(.*?)(?:\s*\([^()]*\))?\s*,\s*([A-Z0-9][A-Z0-9 .]*)$")


def sinkron_dasar_dari_nama(d, i):
    """Perbarui kolom _NAMA_DASAR dan _SUFIKS baris i dari PNAMLANG_AKHIR yang diedit pengguna."""
    m = _RX_NAMA_AKHIR.match(str(d.at[i, "PNAMLANG_AKHIR"]).strip().upper())
    if not m or not m.group(1).strip(" ,"):
        return
    seg = str(d.at[i, "SEGMENT_BARU"]).strip().upper() if pd.notna(d.at[i, "SEGMENT_BARU"]) else ""
    sfx = m.group(2).strip()
    d.at[i, "_NAMA_DASAR"] = m.group(1).strip(" ,")
    d.at[i, "_SUFIKS"] = None if sfx == SEGMENT_SUFFIX.get(seg, "") else sfx


# ==============================================================================
# HELPER
# ==============================================================================
def pick(df, *cols):
    """Ambil nilai non-kosong pertama dari beberapa kolom kandidat (yang ada saja)."""
    out = pd.Series([np.nan] * len(df), index=df.index, dtype=object)
    for c in cols:
        if c in df.columns:
            s = df[c].replace(r"^\s*$", np.nan, regex=True)
            out = out.where(out.notna(), s)
    return out


def norm_keputusan(series):
    s = series.fillna("").astype(str).str.strip().str.upper()
    return s.str.replace(r"\.0$", "", regex=True)  # Excel sering membaca 0 sebagai 0.0


def _kunci_teks(v):
    return re.sub(r"[^A-Z0-9]", "", str(v).upper())


class IndeksKec(dict):
    """Peta kecamatan -> set kab/kota. Atribut: .prov (kab/kota -> set provinsi) dan .kel ((kecamatan, kab/kota) -> set kelurahan),
    dipakai untuk membedakan nama kecamatan yang kembar di banyak daerah."""
    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self.prov = {}
        self.kel = {}
        self.kelkab = {}   # kelurahan -> set kab/kota (untuk alamat yang hanya memuat kelurahan/desa)


def bangun_indeks_kecamatan(df_wil):
    """Peta kecamatan (tanpa spasi/tanda baca) -> set nama kab/kota (sudah dinormalkan) dari master wilayah."""
    if df_wil is None or not len(df_wil):
        return None
    peta = {str(c).strip().upper(): c for c in df_wil.columns}
    ck, cb = peta.get("KECAMATAN"), peta.get("KABUPATEN")
    if ck is None or cb is None:
        return None
    cp, cl = peta.get("PROVINSI"), peta.get("KELURAHAN")
    pakai = [c for c in (ck, cb, cp, cl) if c is not None]
    d = df_wil[pakai].dropna(subset=[ck, cb]).drop_duplicates()
    kosong = [None] * len(d)
    idx = IndeksKec()
    prov, kel, kelkab = defaultdict(set), defaultdict(set), defaultdict(set)
    for kec, kab, pv, kl in zip(d[ck], d[cb], d[cp] if cp else kosong, d[cl] if cl else kosong):
        key = _kunci_teks(kec)
        if not key:
            continue
        kn = _norm_kab(kab)
        idx.setdefault(key, set()).add(kn)
        if pv is not None and not pd.isna(pv):
            prov[kn].add(_kunci_teks(pv))
        if kl is not None and not pd.isna(kl):
            kel[(key, kn)].add(_kunci_teks(kl))
            kelkab[_kunci_teks(kl)].add(kn)
    idx.prov, idx.kel, idx.kelkab = dict(prov), dict(kel), dict(kelkab)
    return idx or None


def kota_resmi(k, pedoman):
    """True bila kota sudah berupa nama resmi di pedoman (mis. KOTA JAKARTA SELATAN); 'JAKARTA' saja bukan."""
    return bool(pedoman) and _norm_kab(k) in pedoman["wil"]


def cari_kota_dari_kecamatan(alamat, kota, kec_idx, pedoman=None):
    """Cari kecamatan di alamat (mis. '... LENTENG AGUNG - JAGAKARSA') lalu pilih kab/kota yang kecamatannya cocok
    dan namanya memuat kota generik (mis. JAKARTA). Kembalikan (kab/kota atau None, catatan)."""
    base = kunci_wilayah(kota)[1]
    if not base or not kec_idx:
        return None, ""
    # Nama kota ada sebagai KAB. dan KOTA (mis. MALANG): tanpa penanda 'KEC.' di alamat, tebakan dari kata di alamat
    # tidak cukup kuat, jadi kota tidak diubah otomatis (hanya diberi catatan agar dipilih manual).
    ganda = bool(pedoman) and len(pedoman.get("by_base", {}).get(base, [])) > 1
    mk = _RX_KEC.search(re.sub(r"\s+", " ", str(alamat).upper()))
    segs = [mk.group(1).strip(" .")] if mk else [x.strip() for x in re.split(r"\s*[-,;/()]\s*", str(alamat).upper()) if x.strip()]
    for seg in reversed(segs):
        words = re.sub(r"[^A-Z0-9 ]", " ", seg).split()
        hasil = set()
        for n in range(min(len(words), 3), 0, -1):
            for i in range(len(words) - n + 1):
                for kab in kec_idx.get("".join(words[i:i + n]), ()):
                    if base in kunci_wilayah(kab)[1]:
                        hasil.add(kab)
        if len(hasil) == 1 and ganda and not mk:
            return None, f"pilih KAB. atau KOTA (kecamatan di alamat mengarah ke {next(iter(hasil))})"
        if len(hasil) == 1:
            return next(iter(hasil)), ""
        if len(hasil) > 1:
            return None, "kecamatan di alamat cocok dengan beberapa kota (" + ", ".join(sorted(hasil)) + ")"
    return None, ""


# Kota/kab pusat distributor yang sering salah penulisan kota. Untuk kota ini, kecamatan di alamat diperiksa
# terhadap kota; bila tidak cocok HANYA diberi catatan (KOTA_BARU tidak diubah).
KOTA_PUSAT_DISTRIBUTOR = [
    "AMBON", "BALIKPAPAN", "BANDA ACEH", "BANDUNG", "BANJARMASIN", "BATAM", "BEKASI", "BENGKULU", "BOGOR", "CIREBON",
    "DENPASAR", "JAKARTA", "JAMBI", "JAYAPURA", "JEMBER", "KEDIRI", "KENDARI", "KUPANG", "LAMPUNG", "MADIUN", "MAKASSAR",
    "MALANG", "MANADO", "MATARAM", "YOGYAKARTA", "TERNATE", "TEGAL", "TASIKMALAYA", "TANGERANG", "SURAKARTA", "SURABAYA",
    "SORONG", "SIDOARJO", "SERANG", "SEMARANG", "SAMARINDA", "PURWOKERTO", "PONTIANAK", "PEMATANG SIANTAR", "PEKANBARU",
    "PANGKAL PINANG", "PALU", "PALEMBANG", "PALANGKARAYA", "PADANG", "MEDAN",
]
# Nama yang dipakai orang berbeda dari nama administratif: PURWOKERTO adalah kota di dalam KAB. BANYUMAS.
ALIAS_KOTA_PUSAT = {"PURWOKERTO": "BANYUMAS"}
# True: SEMUA kota diperiksa (kecamatan di alamat harus ada di kota itu). False: hanya kota di KOTA_PUSAT_DISTRIBUTOR.
PERIKSA_SEMUA_KOTA = True
_KUNCI_PUSAT = {_kunci_teks(n): ALIAS_KOTA_PUSAT.get(n, n) for n in KOTA_PUSAT_DISTRIBUTOR}

_RX_KEC = re.compile(
    r"\bKEC(?:AMATAN)?\.?\s+([A-Z0-9][A-Z0-9 .']*?)"
    r"(?=\s+(?:KAB(?:UPATEN)?|KOTA|KEL(?:URAHAN)?|DESA|PROV(?:INSI)?|RT|RW|NO|KODE)\b|\s*[,;()/]|$)")


def kota_pusat_distributor(kota):
    """Nama kota pusat distributor (dari daftar) yang termuat di nama kota, atau None. 'KOTA JAKARTA SELATAN' -> 'JAKARTA'."""
    if kota is None or pd.isna(kota):
        return None
    base = kunci_wilayah(kota)[1]
    if not base:
        return None
    for kunci, nama in _KUNCI_PUSAT.items():
        if kunci in base:
            return nama
    return None


# True: bila kecamatan 'KEC. X' tidak ada di kota yang tertulis dan kab/kota yang benar bisa dipastikan, KOTA_BARU diganti
# otomatis (catatan tetap ditulis agar user memeriksa). False: hanya catatan berisi kota yang disarankan.
KOREKSI_OTOMATIS_KOTA = True

# Tingkat keyakinan perubahan kota otomatis. Perubahan yang buktinya KUAT diberi awalan TAG_OTO. Catatannya TIDAK
# ditampilkan sebagai peringatan di kolom CATATAN PEMERIKSAAN (supaya pengguna tidak memeriksa yang sudah hampir pasti),
# tetapi dicatat di kolom terpisah CATATAN_PERUBAHAN agar tetap bisa ditelusuri.
# Keyakinan TINGGI (disembunyikan dari peringatan): dua bukti yang saling menguatkan, yaitu
#   (a) kecamatan/kelurahan di alamat ada di kota X DAN master mencatat kota X untuk CUST_ID yang sama;
#   (b) penanda 'KEC. X' di alamat tidak ada di kota tertulis, hanya ada di satu kab/kota, dan provinsinya sama / kelurahan cocok;
#   (c) aturan yang Anda tetapkan sendiri (alamat memuat KUTA + kota Denpasar -> KAB. BADUNG).
# Keyakinan SEDANG (tetap jadi peringatan): bukti tunggal, mis. salah ketik terdekat, kota tertulis eksplisit di alamat,
# hanya kelurahan/desa yang cocok.
TAG_OTO = "[OTO] "

_RX_KEL = re.compile(
    r"\b(?:KEL(?:URAHAN)?|DESA)\.?\s+([A-Z0-9][A-Z0-9 .']*?)"
    r"(?=\s+(?:KEC(?:AMATAN)?|KAB(?:UPATEN)?|KOTA|PROV(?:INSI)?|RT|RW|NO)\b|\s*[,;()/]|$)")


def periksa_kecamatan_kota_pusat(alamat, kota, kec_idx, pedoman=None, bukti_master=None):
    """Cek apakah kecamatan di alamat benar ada di kota. Kembalikan (kota koreksi atau None, catatan atau '').
    Kecamatan diambil dari penanda 'KEC. X'; bila tidak ada penanda, dari segmen terakhir alamat (hanya catatan, tidak
    pernah mengubah kota). Kota diganti hanya bila tepat satu kab/kota yang masuk akal setelah nama kecamatan kembar
    dipersempit dengan kelurahan di alamat ('KEL. Y') dan provinsi kota yang tertulis, dan buktinya kuat:
    kelurahan cocok, atau provinsinya sama dengan kota yang tertulis.
    bukti_master = kota yang SUDAH tercatat di master untuk CUST_ID + distributor yang sama. Bila kecamatan/kelurahan di alamat
    ada di kota itu, dua bukti saling menguatkan (alamat + master) sehingga kota langsung diubah otomatis."""
    if not kec_idx or kota is None or alamat is None or pd.isna(kota) or pd.isna(alamat):
        return None, ""
    nama = kota_pusat_distributor(kota)
    if not nama and not PERIKSA_SEMUA_KOTA:
        return None, ""
    a = re.sub(r"\s+", " ", str(alamat).upper())
    k = _norm_kab(kota)
    jenis_k, base_k = kunci_wilayah(k)
    if not base_k:
        return None, ""
    nama = nama or k                            # kota di luar daftar: dibandingkan dengan namanya sendiri
    resmi = jenis_k in ("KAB", "KOTA")          # kota sudah berawalan KAB./KOTA: kecamatan harus ada di kab/kota yang persis sama
    kunci_nama = _kunci_teks(ALIAS_KOTA_PUSAT.get(nama, nama)) if nama in ALIAS_KOTA_PUSAT else (
        _kunci_teks(nama) if nama in _KUNCI_PUSAT.values() else base_k)

    def di_kota(kab):
        j, b = kunci_wilayah(kab)
        return (j, b) == (jenis_k, base_k) if resmi else kunci_nama in b   # kota generik (mis. TEGAL, JAKARTA): KAB atau KOTA mana pun

    def daftar(cands):
        return ", ".join(sorted(cands)[:3]) + (" ..." if len(cands) > 3 else "")

    m = _RX_KEC.search(a)
    if m:
        kec_txt = m.group(1).strip(" .")
        kk = _kunci_teks(kec_txt)
        cands = kec_idx.get(kk)
        if not cands:
            return None, ""                    # kecamatan tidak dikenal di master wilayah: tidak bisa diuji
        if any(di_kota(c) for c in cands):
            return None, ""
        prov = getattr(kec_idx, "prov", {})
        kelm = getattr(kec_idx, "kel", {})
        prov_k = set()
        for kab, pv in prov.items():
            if di_kota(kab):
                prov_k |= pv
        narrowed, via_kel = set(cands), False
        mk = _RX_KEL.search(a)
        if mk:
            kelk = _kunci_teks(mk.group(1).strip(" ."))
            by_kel = {c for c in cands if kelk in kelm.get((kk, c), ())}
            if by_kel:
                narrowed, via_kel = by_kel, True
        if len(narrowed) > 1 and prov_k:
            sama = {c for c in narrowed if prov.get(c, set()) & prov_k}
            if sama:
                narrowed = sama
        dasar = f"kecamatan {kec_txt} tidak ada di {kota}"
        bm = _norm_kab(bukti_master) if bukti_master else ""
        if bm and bm in narrowed and KOREKSI_OTOMATIS_KOTA:      # alamat + master menunjuk kota yang sama
            kanon = kanonik_kota(bm, pedoman)
            return kanon, TAG_OTO + f"kecamatan {kec_txt} ada di {kanon}"
        if len(narrowed) == 1:
            kab = next(iter(narrowed))
            kuat = via_kel or bool(prov.get(kab, set()) & prov_k)
            kanon = kanonik_kota(kab, pedoman)
            if kuat and KOREKSI_OTOMATIS_KOTA:
                return kanon, TAG_OTO + f"kecamatan {kec_txt} ada di {kanon}"
            return None, f"{dasar} (ada di {kanon})"
        return None, f"{dasar} (ada di {daftar(narrowed)})"
    mk = _RX_KEL.search(a)
    if mk:                                         # tanpa 'KEC.' tetapi ada 'KEL./DESA X'
        kel_txt = mk.group(1).strip(" .")
        kab_set = getattr(kec_idx, "kelkab", {}).get(_kunci_teks(kel_txt))
        if kab_set:
            if any(di_kota(c) for c in kab_set):
                return None, ""
            prov = getattr(kec_idx, "prov", {})
            prov_k = set()
            for kab_, pv in prov.items():
                if di_kota(kab_):
                    prov_k |= pv
            dasar = f"kelurahan {kel_txt} tidak ada di {kota}"
            bm = _norm_kab(bukti_master) if bukti_master else ""
            if bm and bm in kab_set and KOREKSI_OTOMATIS_KOTA:
                kanon = kanonik_kota(bm, pedoman)
                return kanon, TAG_OTO + f"kelurahan {kel_txt} ada di {kanon}"
            if len(kab_set) == 1:
                kab = next(iter(kab_set))
                kanon = kanonik_kota(kab, pedoman)
                if KOREKSI_OTOMATIS_KOTA and (prov.get(kab, set()) & prov_k):
                    return kanon, f"kota diubah dari {kota} ke {kanon}"
                return None, f"{dasar} (ada di {kanon})"
            return None, f"{dasar} (ada di {daftar(kab_set)})"
    # tanpa penanda KEC.: segmen terakhir alamat (hanya catatan)
    segs = [x.strip() for x in re.split(r"\s*[-,;/()]\s*", a) if x.strip()]
    if not segs:
        return None, ""
    words = re.sub(r"[^A-Z0-9 ]", " ", segs[-1]).split()
    ditemukan = {}
    for n in range(min(len(words), 3), 0, -1):
        for i in range(len(words) - n + 1):
            teks = " ".join(words[i:i + n])
            cands = kec_idx.get(_kunci_teks(teks))
            if cands:
                ditemukan[teks] = cands
    if not ditemukan:
        return None, ""
    if any(di_kota(c) for cands in ditemukan.values() for c in cands):
        return None, ""
    bm = _norm_kab(bukti_master) if bukti_master else ""
    if bm and KOREKSI_OTOMATIS_KOTA:
        # tanpa penanda KEC., tetapi kecamatan di alamat ada di kota yang dicatat master untuk CUST_ID yang sama
        for teks_, cands_ in ditemukan.items():
            if bm in cands_:
                kanon = kanonik_kota(bm, pedoman)
                return kanon, TAG_OTO + f"kecamatan {teks_} ada di {kanon}"
    teks, cands = max(ditemukan.items(), key=lambda kv: len(kv[0]))
    return None, f"kecamatan {teks} tidak ada di {kota} (ada di {daftar(cands)})"


# ---- Lapis 1: salah ketik nama kota (dibandingkan dengan nama resmi pedoman) ----
def perbaiki_typo_kota(k, pedoman, cutoff=0.86):
    """Nama resmi pedoman bila `k` hampir sama dengan SATU nama resmi (mis. PEMLANG -> KAB. PEMALANG), selain itu None.
    Tidak menyentuh nama generik/turunan (JAKARTA, SURABAYA BARAT) karena itu bukan salah ketik."""
    if k is None or pd.isna(k) or not pedoman or not pedoman.get("by_base"):
        return None
    j, base = kunci_wilayah(k)
    by_base = pedoman["by_base"]
    if len(base) < 5 or base in by_base:
        return None
    if any(b.startswith(base) or base.startswith(b) for b in by_base):
        return None
    from difflib import get_close_matches, SequenceMatcher
    m = [b for b in get_close_matches(base, list(by_base), n=2, cutoff=cutoff) if abs(len(b) - len(base)) <= 2]
    if not m:
        return None
    if len(m) == 2 and SequenceMatcher(None, base, m[1]).ratio() > SequenceMatcher(None, base, m[0]).ratio() - 0.04:
        return None                                  # dua kandidat sama dekat: ambigu
    kand = by_base[m[0]]
    if len(kand) == 1:
        return kand[0] if (j == "" or kand[0].startswith(j)) else None
    return next((c for c in kand if j and c.startswith(j)), None)


# ---- Lapis 2: nama kab/kota yang tertulis eksplisit di alamat ('KAB. PEMALANG', 'KOTA BANDUNG') ----
_RX_KAB_ALAMAT = re.compile(r"\b(KAB(?:UPATEN)?|KOTA)\.?\s+([A-Z][A-Z' ]*)")


def kota_eksplisit_di_alamat(alamat, pedoman):
    """Nama resmi kab/kota (ada di pedoman) yang tertulis dengan awalan KAB./KABUPATEN/KOTA di alamat, atau None."""
    if alamat is None or pd.isna(alamat) or not pedoman:
        return None
    a = re.sub(r"\s+", " ", str(alamat).upper())
    for m in _RX_KAB_ALAMAT.finditer(a):
        jenis = "KAB." if m.group(1).startswith("KAB") else "KOTA"
        kata = m.group(2).split()
        for n in range(min(len(kata), 3), 0, -1):
            kunci = _norm_kab(f"{jenis} {' '.join(kata[:n])}")
            if kunci in pedoman["wil"]:
                return kunci
    return None


def kota_dari_segmen_alamat(alamat, pedoman):
    """Nama resmi kab/kota dari segmen terakhir alamat tanpa awalan (mis. '... NGABANG - LANDAK' -> KAB. LANDAK).
    Hanya bila tepat satu kandidat di pedoman; selain itu None."""
    if alamat is None or pd.isna(alamat) or not pedoman or not pedoman.get("by_base"):
        return None
    segs = [x.strip() for x in re.split(r"\s*[-,;/()]\s*", str(alamat).upper()) if x.strip()]
    if not segs:
        return None
    kand = pedoman["by_base"].get(_kunci_teks(segs[-1]), [])
    return kand[0] if len(kand) == 1 else None


def _kota_sama(k, resmi_alamat):
    """True bila kota `k` (boleh generik, mis. JAKARTA) sesuai dengan nama resmi dari alamat."""
    jk, bk = kunci_wilayah(k)
    ja, ba = kunci_wilayah(resmi_alamat)
    return (jk, bk) == (ja, ba) if jk else (bk != "" and bk in ba)


# ---- Lapis 3-5: riwayat koreksi manual (tabel koreksi_kota) dan riwayat master per cust_id ----
def muat_riwayat_kota():
    """{kunci kota asal: {kota tujuan: jumlah}} dari koreksi manual user pada tahap 1. Kosong bila tabel belum ada."""
    try:
        if not inspect(engine()).has_table("koreksi_kota"):
            return {}
        d = pd.read_sql(text("SELECT kota_asal, kota_baru, COUNT(*) AS n FROM koreksi_kota GROUP BY 1, 2"), engine())
    except Exception:
        return {}
    out = defaultdict(dict)
    for a, b, n in zip(d["kota_asal"], d["kota_baru"], d["n"]):
        out[_kunci_teks(a)][b] = int(n)
    return dict(out)


def simpan_koreksi_kota(cl, nama_file=""):
    """Catat koreksi manual KOTA_BARU (nilai akhir berbeda dari hasil otomatis) agar jadi riwayat untuk batch berikutnya."""
    if "_KOTA_OTO" not in cl.columns:
        return 0
    baris = []
    kol_d = deteksi_kolom(cl, "distributor")
    for i in cl.index:
        oto, akhir, asal = cl.at[i, "_KOTA_OTO"], cl.at[i, "KOTA_BARU"], cl.at[i, "KOTA_ASAL"]
        if _t(akhir) and _t(asal) and _norm_kab(akhir) != _norm_kab(oto):
            baris.append({"kota_asal": _norm_kab(asal), "kota_oto": _norm_kab(oto) if _t(oto) else "", "kota_baru": _norm_kab(akhir),
                          "distributor": _tt(cl.at[i, kol_d]) if kol_d else "", "nama_file": nama_file})
    if baris:
        with engine().begin() as c:
            c.execute(text("INSERT INTO koreksi_kota (kota_asal, kota_oto, kota_baru, distributor, nama_file) "
                           "VALUES (:kota_asal, :kota_oto, :kota_baru, :distributor, :nama_file)"), baris)
    return len(baris)


def bangun_cust_kota(master):
    """{(distributor, cust_id): kota} dari master; dipakai membandingkan kota data baru dengan kota yang sudah tercatat."""
    if master is None or not len(master):
        return {}
    kc, kd = deteksi_kolom(master, "cust_id"), deteksi_kolom(master, "distributor")
    kk = "KOTA_BARU" if "KOTA_BARU" in master.columns else ("KOTA" if "KOTA" in master.columns else None)
    if not kc or not kk:
        return {}
    d = master[[c for c in (kc, kd, kk) if c]].dropna(subset=[kc, kk])
    dist = d[kd].astype(str).str.strip().str.upper() if kd else [""] * len(d)
    return {(a, str(b).strip()): c for a, b, c in zip(dist, d[kc], d[kk])}


def catatan_riwayat_kota(kota_asal, kota_kini, riwayat):
    """Catatan untuk kota pusat distributor tanpa bukti alamat: ke mana kota asal ini biasa dikoreksi sebelumnya."""
    tujuan = (riwayat or {}).get(_kunci_teks(kota_asal))
    if not tujuan:
        return ""
    kini = _norm_kab(kota_kini)
    lain = sum(n for k, n in tujuan.items() if k != kini)
    if lain < 2:   # koreksi ke kota lain baru 0-1 kali: belum cukup jadi petunjuk, dianggap bersih
        return ""
    top = sorted(tujuan.items(), key=lambda kv: -kv[1])[:3]
    return f"riwayat koreksi {_norm_kab(kota_asal)}: " + ", ".join(f"{k} ({n}x)" for k, n in top)


# Kategori catatan pemeriksaan tahap 1: (skor, label, potongan teks pemicu). Dicocokkan dari atas; yang pertama cocok menentukan
# kategori baris. Urutan tampilan: skor tertinggi dulu, di dalamnya per kategori (sesuai urutan daftar ini), lalu urutan file.
KATEGORI_MASALAH = [
    (3, "Kota diubah otomatis", ("kota diubah dari",)),
    (3, "Kota diduga salah ketik", ("salah ketik",)),
    (2, "Alamat tidak sesuai kota", ("(ada di ", "kecamatan di alamat")),
    (2, "CUST_ID kembar di file (isi berbeda)", ("CUST_ID kembar",)),
    (2, "CUST_ID sudah ada di master dengan kota lain", ("sudah ada di master",)),
    (2, "Kota harus dipilih manual", ("pilih salah satu antara", "pilih KAB. atau KOTA")),
    (2, "Riwayat koreksi kota", ("riwayat koreksi",)),
    (2, "Segmen tidak sesuai CHANNEL OUTLET", ("tidak sesuai CHANNEL",)),
    (1, "Nama kosong", ("Nama kosong",)),
    (1, "Nama masih kotor", ("Nama masih kotor",)),
    (1, "Segmen kosong / tidak ada di pedoman", ("Segmen",)),
    (1, "Kota ditentukan dari alamat", ("Kota ditentukan",)),
    (1, "Kota kosong / bukan nama resmi pedoman", ("Kota",)),
]


# Warna baris tabel Tahap 1 menurut level prioritas (lihat skor_risiko). Warna SELALU tampil, baik pilihan
# "Urutkan berdasarkan prioritas" aktif maupun tidak, supaya pengguna tahu baris mana yang dibenarkan lebih dulu.
# Warna memakai transparansi agar tetap terbaca di tema terang maupun gelap.
LABEL_PRIORITAS = {3: "🔴 Utama", 2: "🟠 Penting", 1: "🟡 Cek", 0: ""}
WARNA_PRIORITAS = {3: "rgba(255, 75, 75, 0.28)", 2: "rgba(255, 150, 40, 0.26)", 1: "rgba(255, 215, 0, 0.20)", 0: ""}


def level_prioritas(cat):
    """Level 3 (paling mendesak) .. 0 (bersih) dari teks CATATAN_CEK."""
    return kategori_masalah(cat)[0]


def warna_baris_prioritas(row):
    """Dipakai pandas Styler (axis=1): beri warna seluruh baris sesuai level prioritasnya."""
    w = WARNA_PRIORITAS.get(level_prioritas(row.get("CATATAN_CEK")), "")
    return [f"background-color: {w}" if w else "" for _ in row.index]


def kategori_masalah(cat):
    """(skor, urutan kategori, label) catatan pemeriksaan tahap 1. Bersih = (0, 0, '')."""
    c = "" if cat is None or pd.isna(cat) else str(cat)
    if not c:
        return 0, 0, ""
    for n, (skor, label, kunci) in enumerate(KATEGORI_MASALAH, 1):
        if any(x in c for x in kunci):
            return skor, n, label
    return 1, len(KATEGORI_MASALAH) + 1, "Catatan lain"


def skor_risiko(cat):
    """Level prioritas: 3 = kota diubah otomatis/salah ketik, 2 = kota/alamat/riwayat/segmen tidak sesuai, 1 = catatan lain, 0 = bersih."""
    return kategori_masalah(cat)[0]


# CHANNEL OUTLET -> SEGMENT. Hanya channel yang pasti; selain itu tidak dikonversi (segmen diisi manual).
# Urutan penting: pola yang lebih spesifik lebih dulu. KLINIK (termasuk KLINIK PRATAMA / KLINIK UTAMA) -> POL.
CHANNEL_KE_SEGMENT = [
    (re.compile(r"^PHARMACY REGULAR \(REG\)$"), "APT"),
    (re.compile(r"^HOSPITAL PRIVATE \(PVT\)$"), "RS.SWA"),
    (re.compile(r"^PUSKESMAS\b"), "PKM"),
    (re.compile(r"^APOTEK\b"), "APT"),
    (re.compile(r"^DINKES\b"), "TDR"),
    (re.compile(r"^PBF (REGULAR|SUBDIST)\b"), "PBF"),
    (re.compile(r"^KLINIK\b"), "POL"),
    (re.compile(r"^HEALTH PUBLIC CENTRE \(PUSKESMAS\)$"), "PKM"),
    (re.compile(r"^RUMAH SAKIT SWASTA\b"), "RS.SWA"),
]
# Teks channel diubah ke huruf besar dan spasi dirapatkan sebelum dicocokkan, jadi semua pola ditulis HURUF BESAR.
SEGMENT_SETARA = {"DINKES": "TDR"}   # segmen DINKES (hasil deteksi nama 'DINAS KESEHATAN') dianggap sama dengan TDR


def segment_dari_channel(ch):
    """Segmen hasil konversi CHANNEL OUTLET, atau None bila channel kosong / tidak termasuk daftar yang pasti."""
    if ch is None or pd.isna(ch):
        return None
    s = re.sub(r"[\s_]+", " ", str(ch).strip().upper())
    for rx, seg in CHANNEL_KE_SEGMENT:
        if rx.search(s):
            return seg
    return None


def segmen_dari_channel_df(seg, channel):
    """Isi segmen kosong dari channel dan cek kecocokan segmen yang sudah ada. Kembalikan (segmen, catatan) per baris."""
    seg_out, cat_out = [], []
    for s0, ch in zip(seg, channel):
        s_ = "" if s0 is None or pd.isna(s0) else str(s0).strip().upper()
        ch_t = "" if ch is None or pd.isna(ch) else str(ch).strip()
        sk = segment_dari_channel(ch)
        cat = ""
        if sk:
            if not s_:
                s0, cat = sk, f"Segmen kosong, diisi dari CHANNEL OUTLET ({ch_t} -> {sk})"
            elif SEGMENT_SETARA.get(s_, s_) != SEGMENT_SETARA.get(sk, sk):
                cat = f"Segmen {s_} tidak sesuai CHANNEL OUTLET ({ch_t} -> {sk})"
        elif not s_ and ch_t:
            cat = f"Segmen kosong, CHANNEL OUTLET '{ch_t}' tidak bisa dikonversi"
        seg_out.append(s0)
        cat_out.append(cat)
    return seg_out, cat_out


# Kolom data baru yang namanya diseragamkan agar cocok dengan kolom di master (nama kunci = tanpa spasi/tanda baca)
ALIAS_KOLOM_BARU = {"NAMAGROUPCHAIN": "NAMA_GROUP_CHAIN", "GROUPRSSWASTACHAINOTHERS": "GROUP_RS_SWASTA_CHAIN_OTHERS"}


def samakan_nama_kolom(d):
    ren = {}
    for c in d.columns:
        baku = ALIAS_KOLOM_BARU.get(re.sub(r"[^A-Z0-9]", "", str(c).upper()))
        if baku and c != baku:
            ren[c] = baku
    return d.rename(columns=ren) if ren else d


def clean_dataframe_baru(df, pedoman=None, kec_idx=None, kol_alamat=None, riwayat=None, cust_kota=None):
    """Cleansing kota + nama + segmen pada data calon outlet baru (PNAMLANG_AKHIR = NAMA (KOTA), SUFFIX).
    Dengan `pedoman`, KOTA_BARU dinormalkan ke nama resmi pedoman (tambah KAB./KOTA, perbaiki spasi)."""
    df = df.copy()
    df["KOTA_ASAL"] = pick(df, "KOTA", "KOTA_CLEAN")          # kota sebelum cleansing
    df["KOTA_BARU"] = pick(df, "KOTA_CLEAN", "KOTA").apply(clean_viva_dan_daerah).apply(lambda v: kanonik_kota(v, pedoman))
    # Kota masih generik (mis. JAKARTA): tentukan dari kecamatan di alamat memakai master wilayah
    df["_CAT_KEC"] = ""     # catatan yang perlu diperiksa (anomali)
    df["_CAT_OTO"] = ""     # perubahan otomatis berkeyakinan tinggi (hanya untuk ditelusuri)
    df["_KOTA_OTO"] = df["KOTA_BARU"]
    kol_a = kol_alamat if (kol_alamat and kol_alamat in df.columns) else deteksi_kolom(df, "alamat")
    if pedoman and kol_a:
        kol_c, kol_d = deteksi_kolom(df, "cust_id"), deteksi_kolom(df, "distributor")
        n_ = len(df)
        cids = df[kol_c] if kol_c else [None] * n_
        dsts = df[kol_d] if kol_d else [None] * n_
        dari_kamus = pick(df, "KOTA_CLEAN", "KOTA").map(kota_dari_kamus)   # kota sudah diganti lewat KAMUS_17_DAERAH
        memo_typo = {}
        kota_n, cat_n, oto_n = [], [], []
        for k, a, kamus, k0, cid, dst in zip(df["KOTA_BARU"], df[kol_a], dari_kamus, df["KOTA_ASAL"], cids, dsts):
            cat, diubah = [], False
            km_master = None   # kota yang sudah tercatat di master untuk CUST_ID + distributor yang sama (bukti tambahan)
            if cust_kota and cid is not None and not pd.isna(cid):
                dk0 = "" if dst is None or pd.isna(dst) else str(dst).strip().upper()
                km_master = cust_kota.get((dk0, str(cid).strip()))
            if not pd.isna(k) and str(k).strip():
                # Lapis 1: salah ketik terhadap nama resmi pedoman (hasil kamus sudah pasti benar)
                if not kamus and not kota_resmi(k, pedoman):
                    if k not in memo_typo:
                        memo_typo[k] = perbaiki_typo_kota(k, pedoman)
                    if memo_typo[k]:
                        cat.append(f"diduga salah ketik: {k} -> {memo_typo[k]}")
                        k, diubah = memo_typo[k], True
                # Aturan khusus: alamat memuat KUTA tetapi kota tertulis DENPASAR -> yang benar KAB. BADUNG
                if (not pd.isna(a) and not kamus and kunci_wilayah(k)[1] == "DENPASAR"
                        and re.search(r"\bKUTA\b", str(a).upper())):
                    cat.append(TAG_OTO + "alamat memuat KUTA, ada di KAB. BADUNG")
                    k, diubah = kanonik_kota("KAB. BADUNG", pedoman), True
                if not pd.isna(a) and not kamus:
                    # Lapis 2a: kab/kota tertulis eksplisit di alamat (KAB. X / KOTA X)
                    eks = kota_eksplisit_di_alamat(a, pedoman)
                    if eks and _kota_sama(k, eks):
                        if not kota_resmi(k, pedoman):
                            cat.append(f"Kota ditentukan dari teks alamat ({k} -> {eks})")
                            k, diubah = eks, True
                        eks_cocok = True
                    elif eks:
                        cat.append(f"kota diubah dari {k} ke {eks}")
                        k, diubah, eks_cocok = eks, True, True
                    else:
                        eks_cocok = False
                    # Lapis 2b: kecamatan / kelurahan di alamat harus ada di kota itu (memerlukan master wilayah)
                    if not eks_cocok and kec_idx:
                        if not kota_resmi(k, pedoman):
                            kab, c1 = cari_kota_dari_kecamatan(a, k, kec_idx, pedoman)
                            if kab:
                                kn = kanonik_kota(kab, pedoman)
                                c1, k, diubah = f"Kota ditentukan dari kecamatan di alamat ({k} -> {kn})", kn, True
                            if c1:
                                cat.append(c1)
                        if not any(("kecamatan" in x or "KEC." in x or "KEL." in x or "alamat" in x) for x in cat):
                            kn2, c2 = periksa_kecamatan_kota_pusat(a, k, kec_idx, pedoman, bukti_master=km_master)
                            if kn2:
                                k, diubah = kn2, True   # dikoreksi otomatis; catatan tetap ditulis agar user memeriksa
                            if c2:
                                cat.append(c2)
                # Lapis 4: kota yang sudah tercatat di master untuk cust_id yang sama
                if km_master:
                    km = km_master
                    if km and _norm_kab(km) != _norm_kab(k):
                        seg_kota = None if (a is None or pd.isna(a) or kamus) else kota_dari_segmen_alamat(a, pedoman)
                        if seg_kota and _norm_kab(seg_kota) == _norm_kab(km):
                            # dua bukti sejalan (alamat + master untuk cust_id yang sama): koreksi otomatis
                            cat.append(TAG_OTO + f"alamat dan master menunjuk {_norm_kab(km)}")
                            k, diubah = _norm_kab(km), True
                        else:
                            cat.append(f"CUST_ID ini sudah ada di master dengan kota {_norm_kab(km)}")
                # Lapis 3: kota pusat distributor tanpa bukti alamat -> tampilkan riwayat koreksi
                if not kamus and not diubah and not cat and riwayat and kota_pusat_distributor(k):
                    c3 = catatan_riwayat_kota(k0, k, riwayat)
                    if c3:
                        cat.append(c3)
            # pisahkan: keyakinan tinggi -> kolom CATATAN_PERUBAHAN; sisanya -> CATATAN PEMERIKSAAN
            oto_n.append(" | ".join(x[len(TAG_OTO):] for x in cat if x.startswith(TAG_OTO)))
            cat = [x for x in cat if not x.startswith(TAG_OTO)]
            kota_n.append(k)
            cat_n.append(" | ".join(cat))
        df["KOTA_BARU"] = pd.Series(kota_n, index=df.index, dtype=object)
        df["_CAT_KEC"] = pd.Series(cat_n, index=df.index, dtype=object)
        df["_CAT_OTO"] = pd.Series(oto_n, index=df.index, dtype=object)
    df["PNAMLANG_ASAL"] = pick(df, "PNAMLANG", "PNAMLANG_CLEAN")  # nama sebelum cleansing
    nama = pick(df, "PNAMLANG_CLEAN", "PNAMLANG")
    seg = pick(df, "SEGMENT_CLEAN", "SEGMENT")
    kol_ch = deteksi_kolom(df, "channel")
    seg_l, cat_seg = segmen_dari_channel_df(seg, df[kol_ch] if kol_ch else [None] * len(df))
    # Segmen masih kosong tetapi nama memuat RSUD/RSUP: rumah sakit pemerintah (RS.PEM, suffix RS)
    for k_, (s0, n0) in enumerate(zip(seg_l, nama)):
        if _s(s0) == "" and not pd.isna(n0) and re.search(r"\b(?:RSUD|RSUP)\b", str(n0).upper()):
            seg_l[k_] = "RS.PEM"
            cat_seg[k_] = "Segmen kosong, diisi RS.PEM dari nama RSUD/RSUP"
    df["_CAT_SEG"] = pd.Series(cat_seg, index=df.index, dtype=object)
    seg = pd.Series(seg_l, index=df.index, dtype=object)
    parts = []
    kota_l = list(df["KOTA_BARU"])
    for n, s_, ch, k_ in zip(nama, seg, (df[kol_ch] if kol_ch else [None] * len(df)), kota_l):
        n = buang_lokasi_nama(n, pedoman)                 # lokasi di ujung nama (' - PATI', ', AGAM') dibuang
        d_, sg_, sf_ = clean_name_parts(n, s_)
        d_ = buang_kota_di_akhir(d_, k_)                  # nama kota yang menempel di nama dasar dibuang
        if sg_ == "TDR" and sf_ is None and re.match(r"^DINKES\b", re.sub(r"[\s_]+", " ", _t(ch).strip().upper())):
            sf_ = "DINKES"   # segmen TDR + CHANNEL OUTLET DINKES: nama berakhiran ', DINKES'
        parts.append((d_, sg_, sf_))
    df["_NAMA_DASAR"] = [p[0] for p in parts]
    df["SEGMENT_BARU"] = [p[1] for p in parts]
    df["_SUFIKS"] = [p[2] for p in parts]
    df["PNAMLANG_AKHIR"] = [bangun_nama(p[0], k, p[1], p[2]) for p, k in zip(parts, df["KOTA_BARU"])]
    return df


def rapatkan(df):
    """Taruh kolom hasil cleansing tepat di sebelah kolom aslinya (KOTA|KOTA_BARU, PNAMLANG|PNAMLANG_AKHIR)."""
    cols = list(df.columns)
    for asal, hasil in (("KOTA", "KOTA_BARU"), ("PNAMLANG", "PNAMLANG_AKHIR")):
        if asal in cols and hasil in cols and cols.index(hasil) != cols.index(asal) + 1:
            cols.remove(hasil)
            cols.insert(cols.index(asal) + 1, hasil)
    return df[cols]


# ==============================================================================
# MODUL 2B: PENCOCOKAN CUST_ID (nama + alamat mirip -> eliminasi, beda -> cek manual)
# Tujuan: menemukan data baru yang CUST_ID-nya sudah ada di master. Kemiripan dihitung dari nama dan alamat
# (fungsi sim). Hasilnya TIDAK diputuskan otomatis: tiap baris diputuskan manual di tab 'Penetapan ID Outlet'.
# ==============================================================================
from difflib import SequenceMatcher

KANDIDAT_KOLOM = {
    "cust_id": ["CUSTID", "CUSTOMERID", "IDCUST", "IDCUSTOMER", "KODECUSTOMER", "KODECUST"],
    "alamat": ["ALAMAT", "ALAMATCLEAN", "ALAMAT1", "ADDRESS", "ALAMATLENGKAP"],
    "distributor": ["DISTRIBUTOR", "NAMADISTRIBUTOR", "DISTRIBUTORNAME", "KODEDISTRIBUTOR", "DISTRIB", "DIST"],
    "channel": ["CHANNELOUTLET", "CHANNEL"],
}
STOP_NAMA = {"APOTEK", "APOTIK", "APT", "KLINIK", "RS", "RSU", "RUMAH", "SAKIT", "TOKO", "PT", "CV", "UD"}
STOP_ALAMAT = {"JL", "JALAN", "NO", "NOMOR", "RT", "RW", "KEL", "KELURAHAN", "KEC", "KECAMATAN", "KAB", "KOTA"}


def deteksi_kolom(df, jenis):
    peta = {re.sub(r"[^A-Z0-9]", "", str(c).upper()): c for c in df.columns}
    for k in KANDIDAT_KOLOM[jenis]:
        if k in peta:
            return peta[k]
    return None


def _norm_id(v):
    if v is None or pd.isna(v):
        return None
    s = re.sub(r"\.0$", "", str(v).strip().upper())
    return s or None


def _norm_dist(v):
    return "" if v is None or pd.isna(v) else re.sub(r"\s+", " ", str(v).strip().upper())


def _is_khusus(v, daftar):
    d = _norm_dist(v)
    return bool(d) and any(re.search(r"\b" + re.escape(t) + r"\b", d) for t in daftar)


def sim(a, b, stop=()):
    """Skor kemiripan 0..1; None jika salah satu kosong."""
    if a is None or b is None or pd.isna(a) or pd.isna(b):
        return None
    ta = [t for t in re.sub(r"[^A-Z0-9 ]", " ", str(a).upper()).split() if t not in stop]
    tb = [t for t in re.sub(r"[^A-Z0-9 ]", " ", str(b).upper()).split() if t not in stop]
    if not ta or not tb:
        return None
    r1 = SequenceMatcher(None, " ".join(ta), " ".join(tb)).ratio()
    r2 = SequenceMatcher(None, " ".join(sorted(ta)), " ".join(sorted(tb))).ratio()
    return max(r1, r2)


def _tanpa_kota(v):
    """Buang '(KOTA ...)' dan akhiran ', APT' berulang agar nama master & nama baru sebanding."""
    if v is None or pd.isna(v):
        return v
    t = re.sub(r"\([^)]*\)", " ", str(v))
    t = re.sub(r"(,\s*[A-Z ]+?)(\1)+\s*$", r"\1", t.upper())
    return t


LABEL_AKSI = {
    "BARU": "ID BARU",
    "ELIMINASI": "HAPUS (duplikat)",
    "TIMPA": "PERBARUI NAMA MASTER",
    "TIMPA_GABUNG": "PERBARUI NAMA MASTER + GABUNG ROW",
    "GABUNG_LAMA": "GABUNG ROW (NAMA LAMA)",
}
AKSI_DARI_LABEL = {v: k for k, v in LABEL_AKSI.items()}


def _aksi_sah(aksi, via):
    """Sesuaikan aksi dengan jenis kecocokan. cust_id sama persis: tidak ada 'gabung' (cust_id sudah ada di master).
    Tail saja: 'timpa' selalu diikuti gabung row (tail = outlet sama, cust_id lain)."""
    if aksi == "SAMA":
        aksi = "ELIMINASI"
    if via == "CUST_ID":
        return {"TIMPA_GABUNG": "TIMPA", "GABUNG_LAMA": "ELIMINASI"}.get(aksi, aksi)
    return "TIMPA_GABUNG" if aksi == "TIMPA" else aksi


def cocokkan_cust(df_new, df_lama, cfg, keputusan, cache=None):
    """Cocokkan baris data baru ke master lewat cust_id (dan tail untuk distributor khusus).
    Aksi per baris: ELIMINASI | TIMPA (nama semua baris ber-ID_STR sama diganti) | GABUNG_LAMA (tambah row, nama lama)
    | TIMPA_GABUNG (nama diganti + tambah row) | BARU (jadi ID baru)."""
    kb, km = cfg["kol_baru"], cfg["kol_master"]
    hasil = {"eliminasi": [], "manual": [], "update": [], "gabung": [], "semua": [], "paksa_baru": set(), "info": []}
    if not kb.get("cust_id") or not km.get("cust_id"):
        hasil["info"].append("Pencocokan cust_id dilewati: kolom cust_id tidak ada di "
                             + ("data baru" if not kb.get("cust_id") else "master") + ".")
        return hasil
    khusus = [t.strip().upper() for t in cfg.get("distributor_khusus", []) if t.strip()]
    ada_dist = bool(kb.get("distributor") and km.get("distributor"))
    pakai_dist = bool(cfg.get("lingkup_distributor") and ada_dist)
    tail_aktif = bool(ada_dist and khusus)
    min_tail = cfg.get("min_tail", 3)
    if not ada_dist:
        hasil["info"].append("Kolom distributor tidak ada di data baru/master: cust_id dicocokkan tanpa lingkup distributor, "
                             "dan pencocokan tail cust_id tidak dijalankan.")
    an, aa = cfg["ambang_nama"], cfg["ambang_alamat"]
    ada_alamat = bool(kb.get("alamat") and km.get("alamat"))
    if not ada_alamat:
        hasil["info"].append("Kolom alamat tidak ada di data baru/master: kemiripan dinilai dari nama saja.")

    # Indeks cust_id/tail/ID_STR master tidak berubah selama master & pengaturan sama: dibuat sekali lalu dipakai ulang
    sig_idx = (km.get("cust_id"), km.get("distributor"), pakai_dist, tail_aktif, tuple(khusus), min_tail, len(df_lama))
    ada_cache = cache is not None and cache.get("idx") is not None and cache["idx"][0] == sig_idx
    if ada_cache:
        _, idx1, idx2, idmap = cache["idx"]
    else:
        idx1, idx2 = defaultdict(list), defaultdict(list)
        dm = df_lama[km["distributor"]] if km.get("distributor") else [""] * len(df_lama)
        for ix, c, d in zip(df_lama.index, df_lama[km["cust_id"]], dm):
            c = _norm_id(c)
            if c is None:
                continue
            dn = _norm_dist(d) if pakai_dist else ""
            idx1[(dn, c)].append(ix)
            if tail_aktif and "-" in c and _is_khusus(d, khusus):
                t = c.rsplit("-", 1)[1].strip()
                if len(t) >= min_tail:
                    idx2[(dn, t)].append(ix)
        idmap = defaultdict(list)  # ID_STR_OUTLET -> index baris master (untuk menampilkan cust_id lain di outlet yang sama)
        for ix, i_ in zip(df_lama.index, df_lama["ID_STR_OUTLET"].astype(str)):
            idmap[i_].append(ix)
        if cache is not None:
            cache["idx"] = (sig_idx, idx1, idx2, idmap)

    nama_m = df_lama["PNAMLANG_AKHIR"]
    alamat_m = df_lama[km["alamat"]] if km.get("alamat") else None
    for _, row in df_new.iterrows():
        c = _norm_id(row[kb["cust_id"]])
        if c is None:
            continue
        d_raw = row[kb["distributor"]] if kb.get("distributor") else ""
        dn = _norm_dist(d_raw) if pakai_dist else ""
        cand, via = idx1.get((dn, c), []), "CUST_ID"
        if not cand and tail_aktif and "-" in c and _is_khusus(d_raw, khusus):
            t = c.rsplit("-", 1)[1].strip()
            if len(t) >= min_tail:
                cand, via = idx2.get((dn, t), []), "TAIL CUST_ID"
        if not cand:
            continue
        alamat_b = row[kb["alamat"]] if kb.get("alamat") else None
        best = None
        for mi in cand:
            sn = sim(_tanpa_kota(row["PNAMLANG_AKHIR"]), _tanpa_kota(nama_m.at[mi]), STOP_NAMA)
            sa = sim(alamat_b, alamat_m.at[mi], STOP_ALAMAT) if (ada_alamat and alamat_m is not None) else None
            ok_n = sn is not None and sn >= an
            ok_a = sa is None or sa >= aa
            skor = (ok_n and ok_a, (sn or 0) + (sa or 0))
            if best is None or skor > best[0]:
                best = (skor, mi, sn, sa, ok_n, ok_a)
        _, mi, sn, sa, ok_n, ok_a = best
        if not ok_n and not ok_a:
            sebab = "NAMA & ALAMAT BERUBAH"
        elif not ok_n:
            sebab = "NAMA BERUBAH"
        elif not ok_a:
            sebab = "ALAMAT BERUBAH"
        else:
            sebab = "MIRIP"
        id_m = df_lama.at[mi, "ID_STR_OUTLET"]
        baris_id = idmap.get(str(id_m), [mi])
        lain = []
        for x in baris_id:
            v = df_lama.at[x, km["cust_id"]]
            if pd.notna(v) and str(v) not in lain:
                lain.append(str(v))
        jenis_match = "CUST_ID" if via == "CUST_ID" else "TAIL"
        if ok_n and ok_a:
            saran = ""   # nama & alamat mirip = bukan anomali, tidak perlu catatan
        else:
            saran = sebab + ": periksa, bisa outlet berbeda"
        rec = {
            "BARIS_EXCEL": row["BARIS_EXCEL"], "JENIS_MATCH": jenis_match, "MATCH_PADA": via,
            "CUST_ID_BARU": row[kb["cust_id"]], "DISTRIBUTOR_BARU": d_raw if kb.get("distributor") else "",
            "PNAMLANG_ASAL": row.get("PNAMLANG_ASAL"), "PNAMLANG_BARU": row["PNAMLANG_AKHIR"], "ALAMAT_BARU": alamat_b,
            "KOTA_BARU": row.get("KOTA_BARU"), "SEGMENT_BARU": row.get("SEGMENT_BARU"),
            "ID_STR_OUTLET_MASTER": id_m,
            "CUST_ID_MASTER": df_lama.at[mi, km["cust_id"]],
            "DISTRIBUTOR_MASTER": df_lama.at[mi, km["distributor"]] if km.get("distributor") else "",
            "PNAMLANG_MASTER": nama_m.at[mi], "ALAMAT_MASTER": alamat_m.at[mi] if alamat_m is not None else None,
            "KOTA_MASTER": df_lama.at[mi, "KOTA_BARU"] if "KOTA_BARU" in df_lama.columns else None,
            "SEGMENT_MASTER": df_lama.at[mi, "SEGMENT_BARU"] if "SEGMENT_BARU" in df_lama.columns else None,
            "JML_ROW_ID_STR_MASTER": len(baris_id), "CUST_ID_DI_ID_STR": ", ".join(lain[:8]) + (" ..." if len(lain) > 8 else ""),
            "JML_KANDIDAT": len(cand),
            "SKOR_NAMA": None if sn is None else round(sn, 2), "SKOR_ALAMAT": None if sa is None else round(sa, 2),
            "KEMIRIPAN": sebab, "SARAN": saran, "NAMA_KOTOR": "; ".join(cek_nama_kotor(row["PNAMLANG_AKHIR"])),
            "_IDX_MASTER": mi, "_KOTA": row.get("KOTA_BARU"), "_SEG": row.get("SEGMENT_BARU"), "_ALAMAT_RAW": alamat_b,
        }
        # Tidak ada aksi otomatis: setiap baris diputuskan sendiri di tab 'Keputusan cust_id'.
        kep = keputusan.get(row["BARIS_EXCEL"])
        aksi = None if not kep else ("BARU" if kep == "BARU" else _aksi_sah(kep, jenis_match))
        rec["AKSI"] = aksi
        hasil["semua"].append(rec)
        if aksi is None:
            hasil["manual"].append(rec)
        elif aksi == "BARU":
            hasil["paksa_baru"].add(row["BARIS_EXCEL"])
        elif aksi == "ELIMINASI":
            hasil["eliminasi"].append(rec)
        else:
            if aksi in ("TIMPA", "TIMPA_GABUNG"):
                hasil["update"].append(rec)
            if aksi in ("GABUNG_LAMA", "TIMPA_GABUNG"):
                hasil["gabung"].append(rec)
    return hasil


# ==============================================================================
# MODUL 3: MDM ENGINE
# Tujuan: pusat proses. run_mdm menjalankan cleansing -> pencocokan -> deteksi duplikat; beri_id membuat ID;
# selesaikan menyusun master akhir; susun_log mencatat setiap perubahan.
# ==============================================================================
KOLOM_LOG = ["DISTRIBUTOR", "KOCAB", "CABANG_DIST", "CUST_ID", "ID_STR_OUTLET", "PNAMLANG", "PNAMLANG_AKHIR",
             "ALAMAT", "KOTA_BARU", "SEGMENT"]


def snap_log(row):
    """Ambil kolom-kolom KOLOM_LOG dari satu baris data (ID_STR_OUTLET diisi oleh L sendiri)."""
    out = {}
    for k in KOLOM_LOG:
        if k == "ID_STR_OUTLET":
            continue
        v = row.get(k)
        if (v is None or pd.isna(v)) and k == "SEGMENT":
            v = row.get("SEGMENT_BARU")
        if (v is None or pd.isna(v)) and k == "PNAMLANG":
            v = row.get("PNAMLANG_ASAL")
        out[k] = v
    return out


def log_tampil(df):
    """Tampilan log perubahan: JENIS + kolom data yang terkena perubahan."""
    if df is None or len(df) == 0:
        return df
    d = df.copy()
    kol = ["SUMBER", "JENIS"] + KOLOM_LOG
    for c in kol:
        if c not in d.columns:
            d[c] = None
    return d[kol]


def _nkey(v):
    return re.sub(r"[^A-Z0-9]", "", str(_tanpa_kota(v)).upper())


def _kunci_nks(d):
    """Kunci nama+kota+segmen untuk deteksi duplikat dengan master."""
    return (d["PNAMLANG_AKHIR"].map(_nkey) + "|" + d["KOTA_BARU"].map(lambda x: kunci_wilayah(x)[1]) + "|"
            + d["SEGMENT_BARU"].astype(str).str.strip().str.upper())


def prefix_id(kota, seg, pedoman, prefix_map=None):
    """Prefix ID_STR_OUTLET (segmen.provinsi.kab/kota) dari pedoman; cadangan: prefix yang sudah dipakai master untuk (kota, segmen)."""
    sc = pedoman["seg"].get(_s(seg)) if pedoman else None
    wc = pedoman["wil"].get(_norm_kab(kota)) if pedoman else None
    if sc is not None and wc is not None:
        return f"{sc}.{wc[0]}.{wc[1]}"
    return (prefix_map or {}).get((kota, seg))


def prefix_dari_id(i):
    t = str(i).rsplit(".", 1)
    return t[0] if len(t) == 2 and t[1].isdigit() else None


def run_mdm(df_lama, sheets_baru, df_wilayah=None, timpa_pasangan=False, fallback_prefix="1.10.31",
            sheet_baru="Data_Baru", sheet_match=None,
            cust_cfg=None, keputusan_manual=None, pedoman=None, kota_override=None, nama_override=None, master_nama_override=None,
            cache=None, df_bersih=None, ganti_id=False, segmen_override=None):
    log = []
    id_berubah, id_tetap = [], []

    def L(jenis, id_, detail, row=None):
        e = {"JENIS": jenis, "ID_STR_OUTLET": id_, "DETAIL": detail}
        if row is not None:
            e.update(snap_log(row))
        log.append(e)

    if sheet_baru not in sheets_baru:
        raise ValueError(f"Sheet data baru '{sheet_baru}' tidak ditemukan. Sheet tersedia: {list(sheets_baru)}")
    df_lama = df_lama.copy()
    ids_asli = df_lama[["ID_STR_OUTLET"]].copy()  # untuk nomor urut: ID hasil merge tidak boleh dipakai ulang
    df_murni = sheets_baru[sheet_baru].copy()
    df_murni["BARIS_EXCEL"] = df_murni.index + 2  # perkiraan nomor baris di Excel (baris 1 = header)
    for kolom, kandidat in (("nama", ("PNAMLANG_CLEAN", "PNAMLANG")), ("kota", ("KOTA_CLEAN", "KOTA"))):
        if not any(c in df_murni.columns for c in kandidat):
            raise ValueError(
                f"Sheet '{sheet_baru}' tidak punya kolom {kolom} ({' / '.join(kandidat)}). "
                f"Kolom yang ada: {list(df_murni.columns)}"
            )

    for c in ["ID_STR_OUTLET"]:
        if c not in df_lama.columns:
            raise ValueError(f"Kolom '{c}' tidak ada di master lama.")
    # --- Siapkan kolom standar master lama (hanya jika belum ada) ---
    if "KOTA_BARU" not in df_lama.columns:
        df_lama["KOTA_BARU"] = pick(df_lama, "KOTA_CLEAN", "KOTA").apply(clean_viva_dan_daerah)
        L("INFO", "", "Kolom KOTA_BARU tidak ada di master lama, dibuat dari KOTA_CLEAN/KOTA.")
    if "SEGMENT_BARU" not in df_lama.columns:
        df_lama["SEGMENT_BARU"] = pick(df_lama, "SEGMENT_CLEAN", "SEGMENT")
        L("INFO", "", "Kolom SEGMENT_BARU tidak ada di master lama, dibuat dari SEGMENT_CLEAN/SEGMENT.")
    if "PNAMLANG_AKHIR" not in df_lama.columns:
        nm = pick(df_lama, "PNAMLANG_CLEAN", "PNAMLANG")
        sg = df_lama["SEGMENT_BARU"]
        df_lama["PNAMLANG_AKHIR"] = [clean_name_and_segment(n, s, k)[0] for n, s, k in zip(nm, sg, df_lama["KOTA_BARU"])]
        L("INFO", "", "Kolom PNAMLANG_AKHIR tidak ada di master lama, dibuat dari PNAMLANG_CLEAN/PNAMLANG.")

    # Kunci nama+kota+segmen master dihitung sekali (mahal untuk 86 ribu baris); hanya baris master yang namanya diubah dihitung ulang
    kl_dasar = cache.get("kunci_lama") if cache is not None else None
    if kl_dasar is None or len(kl_dasar) != len(df_lama) or not kl_dasar.index.equals(df_lama.index):
        kl_dasar = _kunci_nks(df_lama)
        if cache is not None:
            cache["kunci_lama"] = kl_dasar
    diubah_master = set()
    # Keputusan cust_id/tail dibuat per baris di tab 'Keputusan cust_id'
    merge_map = {}
    df_setuju = pd.DataFrame()
    df_ditolak = pd.DataFrame()

    # --- B. Calon ID baru + sorting ---
    # df_bersih = hasil cleansing tahap 1 (sudah diperiksa/diedit pengguna); tanpa itu, cleansing dijalankan di sini
    df_murni = df_bersih.copy() if df_bersih is not None else clean_dataframe_baru(df_murni, pedoman)
    # Kota/segmen yang dipilih user di tab Penetapan ID Outlet: nama akhir dibangun ulang mengikuti kota dan segmen
    df_murni["SEGMENT_BARU"] = df_murni["SEGMENT_BARU"].astype(object)
    for ix_, b_ in zip(df_murni.index, df_murni["BARIS_EXCEL"]):
        k_ = (kota_override or {}).get(b_)
        sg_ = (segmen_override or {}).get(b_)
        if k_ or sg_:
            if k_:
                df_murni.at[ix_, "KOTA_BARU"] = k_
            if sg_:
                df_murni.at[ix_, "SEGMENT_BARU"] = sg_
            df_murni.at[ix_, "PNAMLANG_AKHIR"] = bangun_nama(
                df_murni.at[ix_, "_NAMA_DASAR"], df_murni.at[ix_, "KOTA_BARU"], df_murni.at[ix_, "SEGMENT_BARU"],
                df_murni.at[ix_, "_SUFIKS"])
        n_ = (nama_override or {}).get(b_)   # nama yang diedit user di tab Keputusan cust_id menang atas hasil cleansing
        if n_:
            df_murni.at[ix_, "PNAMLANG_AKHIR"] = n_

    if cust_cfg:
        for k_ in ("cust_id", "alamat", "distributor"):
            a_, b_ = cust_cfg["kol_baru"].get(k_), cust_cfg["kol_master"].get(k_)
            if a_ and b_ and a_ != b_ and a_ in df_murni.columns and b_ not in df_murni.columns:
                df_murni[b_] = df_murni[a_]

    df_all = df_murni   # salinan acuan (semua baris data baru) untuk melengkapi kolom di log
    peta_baris = {b_: ix_ for ix_, b_ in zip(df_all.index, df_all["BARIS_EXCEL"])}

    def rb(b):
        ix = peta_baris.get(b)
        return None if ix is None else df_all.loc[ix]

    # --- B0. Pencocokan cust_id (nama + alamat mirip -> eliminasi; beda -> cek manual) ---
    cek_manual = pd.DataFrame()
    cust_match = pd.DataFrame()
    n_cust_elim = n_timpa = n_gabung = 0
    paksa_baru = set()
    df_gabung = pd.DataFrame()
    master_cust_awal = pd.DataFrame()
    if cust_cfg:
        hc = cocokkan_cust(df_murni, df_lama, cust_cfg, keputusan_manual or {}, cache=cache)
        for t in hc["info"]:
            L("INFO", "", t)
        paksa_baru = hc["paksa_baru"]

        # Nama master yang diedit user di tab Keputusan cust_id: ganti di SEMUA baris master ber-ID_STR sama
        peta_rec = {r_["BARIS_EXCEL"]: r_ for r_ in hc["semua"]}
        for b_, n_ in (master_nama_override or {}).items():
            r_ = peta_rec.get(b_)
            if r_ is None:
                continue
            id_m_ = r_["ID_STR_OUTLET_MASTER"]
            sama_ = df_lama.index[df_lama["ID_STR_OUTLET"].astype(str) == str(id_m_)]
            lama_ = df_lama.at[r_["_IDX_MASTER"], "PNAMLANG_AKHIR"]
            df_lama.loc[sama_, "PNAMLANG_AKHIR"] = n_
            diubah_master.update(sama_)
            for x_ in hc["semua"]:
                if str(x_["ID_STR_OUTLET_MASTER"]) == str(id_m_):
                    x_["PNAMLANG_MASTER"] = n_   # tampilan di menu ikut berubah
            L("EDIT NAMA MASTER", id_m_, f"{len(sama_)} baris ber-ID_STR sama: '{lama_}' -> '{n_}'", row=rb(b_))

        # Cuplikan baris master yang dicocokkan, diambil SEBELUM nama/kota/segmen/ID-nya diperbarui. Dipakai preview di panel
        # perbandingan agar data duplikat tetap tampil walaupun ID_STR_OUTLET master berganti (mis. klinik naik jadi RS).
        id_cocok = {str(r_["ID_STR_OUTLET_MASTER"]) for r_ in hc["semua"]}
        master_cust_awal = df_lama[df_lama["ID_STR_OUTLET"].astype(str).isin(id_cocok)].copy()

        for r in hc["eliminasi"]:
            L("CUST_ID SAMA (DIHAPUS)", r["ID_STR_OUTLET_MASTER"],
              f"[{r['MATCH_PADA']}] '{r['PNAMLANG_BARU']}' ~ '{r['PNAMLANG_MASTER']}' (nama {r['SKOR_NAMA']}, alamat {r['SKOR_ALAMAT']}) - {r['KEMIRIPAN']}", row=rb(r["BARIS_EXCEL"]))
        # TIMPA: PNAMLANG_AKHIR (dan KOTA_BARU agar nama konsisten) diganti di SEMUA baris master ber-ID_STR_OUTLET sama
        seq_lokal, prefix_map_m = None, None
        for r in hc["update"]:
            mi = r["_IDX_MASTER"]
            id_m = df_lama.at[mi, "ID_STR_OUTLET"]   # ID saat ini (bisa sudah diganti oleh record lain di outlet yang sama)
            sama_id = df_lama.index[df_lama["ID_STR_OUTLET"].astype(str) == str(id_m)]
            lama_n, lama_k = df_lama.at[mi, "PNAMLANG_AKHIR"], df_lama.at[mi, "KOTA_BARU"]
            lama_s = df_lama.at[mi, "SEGMENT_BARU"]
            df_lama.loc[sama_id, "PNAMLANG_AKHIR"] = r["PNAMLANG_BARU"]
            diubah_master.update(sama_id)
            kota_b, seg_b = r["_KOTA"], r.get("_SEG")
            kota_beda = pd.notna(kota_b) and _s(lama_k) != _s(kota_b)
            seg_beda = pd.notna(seg_b) and _s(seg_b) != "" and _s(lama_s) != _s(seg_b)
            if pd.notna(kota_b):
                df_lama.loc[sama_id, "KOTA_BARU"] = kota_b
            cat_kota = f"; KOTA {lama_k} -> {kota_b}" if kota_beda else ""
            kota_t = kota_b if kota_beda else lama_k
            seg_t = seg_b if seg_beda else lama_s
            sebab = "; ".join(x for x in ((f"kota {lama_k} -> {kota_b}" if kota_beda else ""),
                                            (f"segmen {lama_s} -> {seg_b}" if seg_beda else "")) if x)
            if kota_beda or seg_beda:
                if seq_lokal is None:
                    ms_, prefix_map_m = peta_id(df_lama, ids_asli)
                    seq_lokal = defaultdict(int, ms_)
                pref_baru = prefix_id(kota_t, seg_t, pedoman, prefix_map_m)
                pref_kini = prefix_dari_id(id_m)
                rec_id = {"ID_LAMA": id_m, "PNAMLANG_LAMA": lama_n, "PNAMLANG_BARU": r["PNAMLANG_BARU"],
                          "KOTA_LAMA": lama_k, "KOTA_BARU": kota_t, "SEGMENT_LAMA": lama_s, "SEGMENT_BARU": seg_t,
                          "SEBAB": sebab, "JML_ROW": len(sama_id), "CUST_ID_BARU": r.get("CUST_ID_BARU"),
                          "BARIS_EXCEL": r["BARIS_EXCEL"]}
                if ganti_id and pref_baru is None:
                    id_tetap.append({**rec_id, "ID_STR_OUTLET": id_m, "ALASAN": "Kode wilayah/segmen tidak ditemukan di pedoman; ID tidak diganti"})
                elif ganti_id and pref_baru != pref_kini:
                    seq_lokal[pref_baru] += 1
                    id_baru = f"{pref_baru}.{seq_lokal[pref_baru]}"
                    df_lama.loc[sama_id, "ID_STR_OUTLET"] = id_baru
                    if seg_beda:
                        df_lama.loc[sama_id, "SEGMENT_BARU"] = seg_b
                    id_berubah.append({**rec_id, "ID_BARU": id_baru})
                    L("GANTI ID", id_baru, f"{id_m} -> {id_baru} ({sebab}); {len(sama_id)} baris master ber-ID sama", row=rb(r["BARIS_EXCEL"]))
                else:
                    if ganti_id and seg_beda:
                        df_lama.loc[sama_id, "SEGMENT_BARU"] = seg_b
                    if pref_baru is not None and pref_baru != pref_kini:
                        id_tetap.append({**rec_id, "ID_STR_OUTLET": id_m,
                                         "ALASAN": f"ID tidak diganti (opsi ganti ID mati); kode ID sesuai data baru: {pref_baru}, kode ID sekarang: {pref_kini}"})
                    elif seg_beda and not ganti_id:
                        id_tetap.append({**rec_id, "ID_STR_OUTLET": id_m,
                                         "ALASAN": "Segmen di data baru berbeda; segmen master tidak diubah (opsi ganti ID mati)"})
            L("PERBARUI PNAMLANG", id_m, f"[{r['MATCH_PADA']}] {len(sama_id)} baris ber-ID_STR sama: "
              f"'{lama_n}' -> '{r['PNAMLANG_BARU']}'{cat_kota}" + ("; periksa ID_STR_OUTLET" if kota_beda and not ganti_id else ""),
              row=rb(r["BARIS_EXCEL"]))
        # GABUNG: baris baru ditambahkan ke master dengan ID_STR_OUTLET outlet yang cocok (bukan ID baru)
        df_gabung = pd.DataFrame()
        peta_gab = {r["BARIS_EXCEL"]: r for r in hc["gabung"]}
        if peta_gab:
            kb_, km_ = cust_cfg["kol_baru"], cust_cfg["kol_master"]
            df_gabung = df_murni[df_murni["BARIS_EXCEL"].isin(peta_gab)].copy()
            for k_ in ("cust_id", "alamat", "distributor"):
                if kb_.get(k_) and km_.get(k_) and kb_[k_] != km_[k_]:
                    df_gabung[km_[k_]] = df_gabung[kb_[k_]]
            mis = [peta_gab[b]["_IDX_MASTER"] for b in df_gabung["BARIS_EXCEL"]]
            for kol in ("ID_STR_OUTLET", "PNAMLANG_AKHIR", "KOTA_BARU", "SEGMENT_BARU"):  # ikut outlet master (setelah timpa)
                df_gabung[kol] = [df_lama.at[m, kol] for m in mis]
            for (_, g), b in zip(df_gabung.iterrows(), df_gabung["BARIS_EXCEL"]):
                r = peta_gab[b]
                L("GABUNG ROW", g["ID_STR_OUTLET"],
                  f"[{r['MATCH_PADA']}] cust_id {r['CUST_ID_BARU']} ditambahkan ke outlet '{g['PNAMLANG_AKHIR']}' "
                  f"({'nama ditimpa' if r in hc['update'] else 'nama master lama dipertahankan'})", row=rb(b))
        if hc["manual"]:
            cek_manual = pd.DataFrame(hc["manual"])
            cek_manual = cek_manual[[c for c in cek_manual.columns if not c.startswith("_")]]
        if hc["semua"]:  # semua baris yang cocok cust_id/tail, lengkap dengan keputusan terakhir (AKSI kosong = belum diputuskan)
            cust_match = pd.DataFrame(hc["semua"])
            cust_match = cust_match[[c for c in cust_match.columns if not c.startswith("_")]]
        n_cust_elim = len(hc["eliminasi"])
        n_timpa, n_gabung = len(hc["update"]), len(hc["gabung"])
        hapus = {r["BARIS_EXCEL"] for r in hc["eliminasi"] + hc["manual"] + hc["update"] + hc["gabung"]}
        df_murni = df_murni[~df_murni["BARIS_EXCEL"].isin(hapus)]

    if len(df_murni):
        df_murni = df_murni.copy()
        df_murni["_CATATAN_DUP"] = ""
        for c_ in KOLOM_SAMA:
            df_murni[c_] = pd.Series([None] * len(df_murni), index=df_murni.index, dtype=object)
        idmap_m = defaultdict(list)   # ID_STR_OUTLET -> index baris master (untuk data pembanding)
        for ix_, i_ in zip(df_lama.index, df_lama["ID_STR_OUTLET"].astype(str)):
            idmap_m[i_].append(ix_)

        kunci = _kunci_nks
        kl = kl_dasar
        if diubah_master:
            kl = kl_dasar.copy()
            idx_u = [i_ for i_ in df_lama.index if i_ in diubah_master]
            kl.loc[idx_u] = _kunci_nks(df_lama.loc[idx_u])
        peta_master = defaultdict(list)
        for ix_, k_ in zip(df_lama.index, kl):
            peta_master[k_].append(ix_)
        km = kunci(df_murni)
        # Nama yang masih kotor tidak dicocokkan dengan master berdasarkan nama+kota+segmen; barisnya tetap di tab Pemeriksaan Data Baru
        kotor_baris = {b_ for b_, n_ in zip(df_murni["BARIS_EXCEL"], df_murni["PNAMLANG_AKHIR"]) if cek_nama_kotor(n_)}
        cfg_ = cust_cfg or {}
        kol_ab = (cfg_.get("kol_baru") or {}).get("alamat") or deteksi_kolom(df_murni, "alamat")
        kol_am = (cfg_.get("kol_master") or {}).get("alamat") or deteksi_kolom(df_lama, "alamat")
        kol_cm = (cfg_.get("kol_master") or {}).get("cust_id") or deteksi_kolom(df_lama, "cust_id")
        pakai_alamat = bool(kol_ab and kol_am and kol_ab in df_murni.columns and kol_am in df_lama.columns)
        if not pakai_alamat:
            L("INFO", "", "Cek duplikat nama+kota+segmen tanpa alamat (kolom alamat tidak ditemukan di data baru/master).")
        for ix_, k_, b_ in zip(df_murni.index, km, df_murni["BARIS_EXCEL"]):
            cand = peta_master.get(k_)
            if not cand:
                continue
            if b_ in kotor_baris:
                df_murni.at[ix_, "_CATATAN_DUP"] = (
                    f"Nama masih kotor, sehingga belum dicocokkan dengan master; setelah dibersihkan kemungkinan sama dengan "
                    f"outlet master {df_lama.at[cand[0], 'ID_STR_OUTLET']}. Perbaiki nama (tahap 1) lalu jalankan ulang pencocokan")
                continue
            if b_ in paksa_baru:
                continue
            skor, mi_best = None, cand[0]
            if pakai_alamat:
                sk = [(sim(df_murni.at[ix_, kol_ab], df_lama.at[mi_, kol_am], STOP_ALAMAT), mi_) for mi_ in cand]
                sk = [t_ for t_ in sk if t_[0] is not None]
                if sk:
                    skor, mi_best = max(sk, key=lambda t_: t_[0])
            id_m = df_lama.at[mi_best, "ID_STR_OUTLET"]
            alamat_info = f"alamat mirip {skor:.2f}" if skor is not None else "alamat tidak dapat dibandingkan"
            df_murni.at[ix_, "_CATATAN_DUP"] = (f"Nama+kota+segmen sama dengan outlet master {id_m} ({alamat_info}), tetapi CUST_ID berbeda; "
                                                f"wajib diputuskan: centang GABUNG (jadi row baru ber-ID {id_m}) jika outlet yang sama, "
                                                f"setujui jika outlet berbeda (jadi ID baru), atau HAPUS")
            df_murni.at[ix_, "ID_MASTER_SAMA"] = id_m
            df_murni.at[ix_, "ALAMAT_MASTER_SAMA"] = df_lama.at[mi_best, kol_am] if pakai_alamat else None
            df_murni.at[ix_, "_NAMA_MASTER_SAMA"] = df_lama.at[mi_best, "PNAMLANG_AKHIR"]
            df_murni.at[ix_, "_KOTA_MASTER_SAMA"] = df_lama.at[mi_best, "KOTA_BARU"]
            df_murni.at[ix_, "_SEG_MASTER_SAMA"] = df_lama.at[mi_best, "SEGMENT_BARU"]
            df_murni.at[ix_, "PNAMLANG_MASTER_SAMA"] = df_lama.at[mi_best, "PNAMLANG_AKHIR"]
            df_murni.at[ix_, "SKOR_ALAMAT_SAMA"] = None if skor is None else round(skor, 2)
            baris_id_ = idmap_m.get(str(id_m), [])
            df_murni.at[ix_, "JML_ROW_MASTER_SAMA"] = len(baris_id_)
            if kol_cm:
                cl_ = []
                for x_ in baris_id_:
                    v_ = df_lama.at[x_, kol_cm]
                    if pd.notna(v_) and str(v_) not in cl_:
                        cl_.append(str(v_))
                df_murni.at[ix_, "CUST_ID_MASTER_SAMA"] = ", ".join(cl_[:8]) + (" ..." if len(cl_) > 8 else "")
        nm_map = dict(zip(km, df_murni["PNAMLANG_AKHIR"]))
        for k_ in km[km.duplicated(keep=False)].unique():
            L("PERINGATAN", "", f"Muncul lebih dari sekali di file data baru: {nm_map[k_]}")
    df_ditolak = clean_dataframe_baru(df_ditolak) if len(df_ditolak) else df_ditolak
    df_calon = pd.concat([df_murni] + ([df_ditolak] if len(df_ditolak) else []), ignore_index=True)
    if df_calon.empty:
        df_calon = pd.DataFrame(columns=list(df_murni.columns) + [c for c in ("KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR") if c not in df_murni.columns])
    df_calon = df_calon.sort_values(
        by=["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR"], ascending=True, na_position="last"
    ).reset_index(drop=True)

    max_seq, prefix_map = peta_id(df_lama, ids_asli)
    return {
        "master_lama": df_lama,
        "calon": df_calon,
        "log": pd.DataFrame(log),
        "cek_manual": cek_manual,
        "cust_match": cust_match,
        "master_cust_awal": master_cust_awal,
        "gabung": df_gabung,
        "id_berubah": pd.DataFrame(id_berubah),
        "id_tetap": pd.DataFrame(id_tetap),
        "max_seq": max_seq,
        "prefix_map": prefix_map,
        "stats": {
            "Data master": len(df_lama),
            "CUST_ID duplikat (tereliminasi)": n_cust_elim,
            "PNAMLANG diperbarui": n_timpa,
            "Duplikat lintas distributor": n_gabung,
        },
    }


# ==============================================================================
# MODUL 4: PEDOMAN ID_STR_OUTLET  (Segment.Provinsi.Kab/Kota.Urutan)
# Tujuan: membaca file pedoman (kode segmen, provinsi, kab/kota) dan memakainya untuk membentuk prefix ID.
# ==============================================================================
def _norm_kab(v):
    """Samakan penulisan: KABUPATEN/KAB/KAB. -> 'KAB. ', 'KOTA ADM(INISTRASI)' -> 'KOTA '."""
    if v is None or pd.isna(v):
        return ""
    s = re.sub(r"\s+", " ", str(v).strip().upper())
    s = re.sub(r"^KOTA (ADMINISTRASI|ADM\.?) ", "KOTA ", s)  # pedoman: KOTA ADMINISTRASI JAKARTA X = KOTA JAKARTA X
    s = re.sub(r"^(KABUPATEN|KAB)(\.\s*|\s+)", "KAB. ", s)
    return s


def kunci_wilayah(v):
    """(jenis, nama tanpa spasi/tanda baca). jenis = 'KAB', 'KOTA', atau '' bila tidak ada awalan."""
    s = _norm_kab(v)
    m = re.match(r"^(KAB|KOTA)\.?\s+(.*)$", s)
    jenis, sisa = (m.group(1), m.group(2)) if m else ("", s)
    return jenis, re.sub(r"[^A-Z0-9]", "", sisa)


def kanonik_kota(val, pedoman):
    """Ubah ke nama resmi pedoman. Nama yang hanya ada sebagai KAB atau KOTA otomatis diberi awalannya;
    nama yang ada sebagai keduanya (mis. BOGOR) dibiarkan jika tanpa awalan."""
    if val is None or pd.isna(val) or not pedoman or not pedoman.get("by_base"):
        return val
    s = _norm_kab(val)
    if not s:
        return val
    j, base = kunci_wilayah(s)
    kand = pedoman["by_base"].get(base, [])
    if not kand:
        return s
    if len(kand) == 1:
        c = kand[0]
        return c if (j == "" or c.startswith(j)) else s   # awalan eksplisit yang bertentangan dibiarkan (akan ditandai)
    for c in kand:                                           # ada KAB dan KOTA
        if j and c.startswith(j):
            return c
    return s


def parse_pedoman(data):
    """Baca sheet pedoman: tabel SEGMENT (+kode) dan tabel Provinsi/Kab-Kota (+kode)."""
    raw = pd.read_excel(io.BytesIO(data), sheet_name=0, header=None)
    hdr = None
    for i in range(min(len(raw), 30)):
        v = [str(x).strip().upper() for x in raw.iloc[i]]
        if "SEGMENT" in v and "KODE PROVINSI" in v and "KODE KAB/KOTA" in v:
            hdr = i
            break
    if hdr is None:
        raise ValueError("Baris judul pedoman (SEGMENT, Provinsi, Kode Provinsi, Kab/Kota, Kode Kab/Kota) tidak ditemukan.")
    v = [str(x).strip().upper() for x in raw.iloc[hdr]]
    last = lambda n: max(i for i, x in enumerate(v) if x == n)
    sc, pc, pk, kc, kk = last("SEGMENT"), last("PROVINSI"), last("KODE PROVINSI"), last("KAB/KOTA"), last("KODE KAB/KOTA")
    seg, wil = [], []
    for r in range(hdr + 1, len(raw)):
        if pd.notna(raw.iat[r, sc]) and pd.notna(raw.iat[r, sc + 1]):
            seg.append((str(raw.iat[r, sc]).strip().upper(), int(raw.iat[r, sc + 1])))
        if pd.notna(raw.iat[r, kc]) and pd.notna(raw.iat[r, kk]) and pd.notna(raw.iat[r, pk]):
            wil.append((str(raw.iat[r, pc]).strip().upper(), int(raw.iat[r, pk]),
                        str(raw.iat[r, kc]).strip().upper(), int(raw.iat[r, kk])))
    return (pd.DataFrame(seg, columns=["SEGMENT", "KODE_SEGMENT"]),
            pd.DataFrame(wil, columns=["PROVINSI", "KODE_PROVINSI", "KAB_KOTA", "KODE_KAB_KOTA"]))


def bangun_pedoman(df_seg, df_wil):
    segm = {str(a).strip().upper(): int(b) for a, b in zip(df_seg["SEGMENT"], df_seg["KODE_SEGMENT"])}
    wm, amb = {}, set()
    for k, kp, kk in zip(df_wil["KAB_KOTA"], df_wil["KODE_PROVINSI"], df_wil["KODE_KAB_KOTA"]):
        key = _norm_kab(k)
        if key in wm and wm[key] != (int(kp), int(kk)):
            amb.add(key)
        wm.setdefault(key, (int(kp), int(kk)))
    by_base = defaultdict(list)
    for key in wm:
        by_base[kunci_wilayah(key)[1]].append(key)
    return {"seg": segm, "wil": wm, "amb": amb, "by_base": dict(by_base),
            "n_prov": int(df_wil["KODE_PROVINSI"].nunique()), "n_wil": len(df_wil)}


def peta_id(df_lama, ids_asli=None):
    """Nomor urut tertinggi per prefix, dan prefix master per (kota, segmen)."""
    max_seq, prefix_map = defaultdict(int), {}
    for src in (df_lama, ids_asli):
        if src is None:
            continue
        p = src["ID_STR_OUTLET"].dropna().astype(str).str.rsplit(".", n=1, expand=True)
        if p.shape[1] != 2:
            continue
        ok = p[1].str.isdigit().fillna(False)
        g = pd.DataFrame({"p": p.loc[ok, 0], "s": p.loc[ok, 1].astype(int)}).groupby("p")["s"].max()
        for k, v in g.items():
            max_seq[k] = max(max_seq[k], int(v))
    ids = df_lama[["ID_STR_OUTLET", "KOTA_BARU", "SEGMENT_BARU"]].dropna()
    p = ids["ID_STR_OUTLET"].astype(str).str.rsplit(".", n=1, expand=True)
    if p.shape[1] == 2:
        ids = ids.assign(PREFIX=p[0])
        first = ids.drop_duplicates(["KOTA_BARU", "SEGMENT_BARU"])
        prefix_map = {(k, s): x for k, s, x in zip(first["KOTA_BARU"], first["SEGMENT_BARU"], first["PREFIX"])}
    return dict(max_seq), prefix_map


def _s(v):
    return "" if v is None or pd.isna(v) else str(v).strip().upper()


KOLOM_SAMA = ["ID_MASTER_SAMA", "PNAMLANG_MASTER_SAMA", "ALAMAT_MASTER_SAMA", "SKOR_ALAMAT_SAMA",
              "CUST_ID_MASTER_SAMA", "JML_ROW_MASTER_SAMA", "_NAMA_MASTER_SAMA", "_KOTA_MASTER_SAMA", "_SEG_MASTER_SAMA"]
KOLOM_TEKNIS_REVIEW = {"GABUNG", "NAMA_KOTOR", "ID_MASTER_SAMA", "PNAMLANG_MASTER_SAMA", "ALAMAT_MASTER_SAMA",
                       "SKOR_ALAMAT_SAMA", "CUST_ID_MASTER_SAMA", "JML_ROW_MASTER_SAMA", "KEPUTUSAN"}


def cek_nama_kotor(nama):
    """Daftar masalah pada PNAMLANG_AKHIR. Pola yang diharapkan: NAMA (KOTA), SEGMENT."""
    if nama is None or pd.isna(nama) or not str(nama).strip():
        return []
    t, m = str(nama).strip(), []
    if "-" in t:
        m.append("ada tanda '-'")
    if t.count(",") > 1:
        m.append(f"tanda ',' {t.count(',')} kali")
    if "/" in t or "\\" in t:
        m.append("ada tanda '/'")
    if re.search(r"[;:`@#*+=\[\]{}|<>?!~^_%$]", t):
        m.append("ada simbol tidak lazim")
    if t.count('"') % 2:
        m.append("tanda petik tidak berpasangan")
    if t.count("(") != t.count(")") or t.count("(") > 1 or re.search(r"\(\s*\)", t):
        m.append("tanda kurung tidak wajar")
    if re.search(r"\s{2,}", t) or re.search(r"\.{2,}", t):
        m.append("spasi/titik ganda")
    if re.search(r"^[\s,.\-]|[\s,\-]$", t):
        m.append("diawali/diakhiri tanda baca")
    if t != t.upper():
        m.append("ada huruf kecil")
    if not re.search(r",\s*[A-Z0-9][A-Z0-9 .]*$", t):
        m.append("belum ada ', SEGMENT' di akhir")
    return m


def beri_id(calon, max_seq, prefix_map, pedoman, known_wil=None):
    """Beri ID_STR_OUTLET (pratinjau) + CATATAN_CEK. Urutan alfabet: kota, segmen, nama. Baris BUANG dilewati."""
    d = calon.copy()
    if "BUANG" not in d.columns:
        d["BUANG"] = False
    d["BUANG"] = d["BUANG"].fillna(False).astype(bool)
    ids = pd.Series("", index=d.index, dtype=object)
    cat = pd.Series("", index=d.index, dtype=object)
    seg_map = pedoman["seg"] if pedoman else {}
    wil_map = pedoman["wil"] if pedoman else {}
    amb = pedoman["amb"] if pedoman else set()
    nm = d["PNAMLANG_AKHIR"].map(_s)
    kt = d["KOTA_BARU"].map(_norm_kab)
    sg = d["SEGMENT_BARU"].map(_s)
    if "GABUNG" not in d.columns:
        d["GABUNG"] = False
    d["GABUNG"] = d["GABUNG"].fillna(False).astype(bool)
    idm = d["ID_MASTER_SAMA"].fillna("").astype(str).str.strip() if "ID_MASTER_SAMA" in d.columns else pd.Series("", index=d.index)
    gab = d["GABUNG"] & (idm != "") & ~d["BUANG"]   # digabung: ID mengikuti outlet master, tidak memakai nomor urut baru
    aktif = ~d["BUANG"] & ~gab
    dupkey = nm + "|" + kt + "|" + sg
    dup = dupkey[aktif].duplicated(keep=False).reindex(d.index, fill_value=False) & (nm != "")
    nk = pd.Series("", index=d.index, dtype=object)
    seq = dict(max_seq)
    order = sorted(d.index[aktif], key=lambda i: (kt[i] == "", kt[i], sg[i], nm[i]))
    for i in order:
        notes = []
        k, s = kt[i], sg[i]
        sc, wc = seg_map.get(s), wil_map.get(k)
        if pedoman:
            if not s:
                notes.append("Segmen kosong")
            elif sc is None:
                notes.append(f"Segmen '{s}' tidak ada di pedoman")
            if not k:
                notes.append("Kota kosong")
            elif wc is None:
                kand = pedoman.get("by_base", {}).get(kunci_wilayah(k)[1], [])
                if len(kand) > 1:
                    notes.append(f"Kota '{k}' ada sebagai {' dan '.join(kand)} di pedoman; pilih salah satu di kolom KOTA_BARU")
                else:
                    notes.append(f"Kota '{k}' tidak ada di pedoman")
            elif k in amb:
                notes.append("Nama kota ganda di pedoman (pastikan provinsinya)")
        else:
            notes.append("Pedoman ID belum diunggah (buka Update Data Baru > Data pendukung > Pedoman penamaan ID)")
        mp = prefix_map.get((d.at[i, "KOTA_BARU"], d.at[i, "SEGMENT_BARU"]))
        prefix = None
        if sc is not None and wc is not None:
            prefix = f"{sc}.{wc[0]}.{wc[1]}"
            if mp and mp != prefix:
                notes.append(f"Prefix pedoman ({prefix}) berbeda dari master ({mp})")
        elif mp:
            prefix = mp
            notes.append("Prefix diambil dari master (tidak lengkap di pedoman)")
        if prefix is None:
            notes.append("ID belum bisa dibuat (kode tidak ditemukan)")
        else:
            seq[prefix] = seq.get(prefix, 0) + 1
            ids[i] = f"{prefix}.{seq[prefix]}"
        if not nm[i]:
            notes.append("Nama kosong")
        if s == "RS.TNI-POL" and not re.search(r",\s*(RSAD|RSAL|RSAU|RSPOL)\s*$", str(d.at[i, "PNAMLANG_AKHIR"]).upper()):
            notes.append("Segmen RS.TNI-POL: suffix di belakang koma (RSAD/RSAL/RSAU/RSPOL) tidak bisa dipastikan; "
                         "isi manual di PNAMLANG_AKHIR")
        kotor = cek_nama_kotor(d.at[i, "PNAMLANG_AKHIR"])
        if kotor:
            nk[i] = "; ".join(kotor)
            notes.append("Nama masih kotor: " + nk[i])
        if d.at[i, "GABUNG"] and idm[i] == "":
            notes.append("GABUNG dipilih tetapi tidak ada outlet master yang cocok")
        if dup[i]:
            notes.append("Muncul lebih dari sekali di file data baru")
        if known_wil and k and not kota_dikenal(k, known_wil):
            notes.append("Kota tidak ada di master_wilayah")
        cd = d.at[i, "_CATATAN_DUP"] if "_CATATAN_DUP" in d.columns else ""
        if isinstance(cd, str) and cd:
            notes.append(cd)
        cat[i] = "; ".join(notes)
    for i in d.index[gab]:
        ids[i], cat[i] = idm[i], ""
    d["ID_STR_OUTLET"] = ids
    d["CATATAN_CEK"] = cat
    d["NAMA_KOTOR"] = nk
    return d


def terapkan_edit(rv, ed, max_seq, prefix_map, pedoman, known_wil):
    """Terapkan hasil edit pengguna (kota/nama akhir/segmen/centang), nama akhir otomatis ikut kota & segmen."""
    d = rv.copy()
    idx = ed.index
    for c in ("KOTA_BARU", "SEGMENT_BARU"):
        d[c] = d[c].astype(object)
        d.loc[idx, c] = [None if _s(x) == "" else _s(x) for x in ed[c]]
    d["PNAMLANG_AKHIR"] = d["PNAMLANG_AKHIR"].astype(object)
    d.loc[idx, "PNAMLANG_AKHIR"] = ed["PNAMLANG_AKHIR"].values
    if "_NAMA_DASAR" in d.columns and "_SUFIKS" in d.columns:   # nama diedit langsung: simpan nama dasar & akhirannya
        for i in idx:
            if str(ed.at[i, "PNAMLANG_AKHIR"]) != str(rv.at[i, "PNAMLANG_AKHIR"]):
                sinkron_dasar_dari_nama(d, i)
    for c in ("SETUJU", "BUANG", "GABUNG"):
        if c not in ed.columns:
            continue
        d[c] = d[c].astype(bool) if c in d.columns else False
        d.loc[idx, c] = ed[c].fillna(False).astype(bool).values
    ubah = [i for i in idx
            if _s(rv.at[i, "KOTA_BARU"]) != _s(d.at[i, "KOTA_BARU"]) or _s(rv.at[i, "SEGMENT_BARU"]) != _s(d.at[i, "SEGMENT_BARU"])]
    for i in ubah:
        if str(ed.at[i, "PNAMLANG_AKHIR"]) == str(rv.at[i, "PNAMLANG_AKHIR"]):  # nama tidak diedit langsung -> ikut kota/segmen
            suf = d.at[i, "_SUFIKS"] if "_SUFIKS" in d.columns else None
            d.at[i, "PNAMLANG_AKHIR"] = bangun_nama(d.at[i, "_NAMA_DASAR"], d.at[i, "KOTA_BARU"], d.at[i, "SEGMENT_BARU"], suf)
    return beri_id(d, max_seq, prefix_map, pedoman, known_wil)


def siapkan_rv(calon, res, pedoman, known_wil):
    rv = calon.copy().reset_index(drop=True)
    for c in ("KOTA_ASAL", "PNAMLANG_ASAL", "_NAMA_DASAR", "KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR"):
        if c not in rv.columns:
            rv[c] = None
    rv["_KOTA_AWAL"], rv["_AKHIR_AWAL"], rv["_SEG_AWAL"] = rv["KOTA_BARU"], rv["PNAMLANG_AKHIR"], rv["SEGMENT_BARU"]
    rv["SETUJU"] = False
    rv["BUANG"] = False
    rv["GABUNG"] = False
    for c in KOLOM_SAMA:
        if c not in rv.columns:
            rv[c] = None
    return beri_id(rv, res["max_seq"], res["prefix_map"], pedoman, known_wil)


SUMBER_REVIEW, SUMBER_SAMA, SUMBER_CUST, SUMBER_OTO = (
    "Review cleansing & ID baru", "Sama dengan outlet master", "Keputusan cust_id", "Cek otomatis")
JENIS_SUMBER_ENGINE = {"GANTI ID": SUMBER_CUST, "CUST_ID SAMA (DIHAPUS)": SUMBER_CUST, "PERBARUI PNAMLANG": SUMBER_CUST, "GABUNG ROW": SUMBER_CUST,
                       "EDIT NAMA MASTER": SUMBER_CUST}


def susun_log(res, rv):
    """Log perubahan dari SEMUA tab: keputusan cust_id (dari mesin), serta Review dan 'Sama dengan outlet master'
    (dari keadaan rv saat ini). Kolom SUMBER menunjukkan tab asalnya. Tidak memerlukan semua baris sudah ber-ID."""
    log = []
    lg = res.get("log")
    for e in (lg.to_dict("records") if lg is not None and len(lg) else []):
        e = dict(e)
        e["SUMBER"] = JENIS_SUMBER_ENGINE.get(e.get("JENIS"), SUMBER_OTO)
        log.append(e)
    L = lambda sumber, j, i, d, row=None: log.append(
        {"SUMBER": sumber, "JENIS": j, "ID_STR_OUTLET": i, "DETAIL": d, **(snap_log(row) if row is not None else {})})
    cm = res.get("cust_match")
    cust_baru = set(cm.loc[cm["AKSI"] == "BARU", "BARIS_EXCEL"]) if cm is not None and len(cm) else set()
    for _, r in rv.iterrows():
        ada_m = _t(r.get("ID_MASTER_SAMA")).strip() != ""
        sm = SUMBER_SAMA if ada_m else (SUMBER_CUST if r.get("BARIS_EXCEL") in cust_baru else SUMBER_REVIEW)
        nama = r["PNAMLANG_AKHIR"]
        if r["BUANG"]:
            L(sm, "DIHAPUS (DUPLIKAT)", "", f"{nama} (baris {r.get('BARIS_EXCEL')}) tidak dijadikan ID baru", row=r)
            continue
        if r["GABUNG"] and ada_m:
            L(sm, "GABUNG ROW (OUTLET SAMA)", r["ID_STR_OUTLET"],
              f"'{nama}' (baris {r.get('BARIS_EXCEL')}) digabung ke outlet master; nama+kota+segmen sama, "
              f"alamat baru '{r.get('ALAMAT')}' vs master '{r.get('ALAMAT_MASTER_SAMA')}'; row baru dengan ID master", row=r)
            continue
        # Satu outlet = satu baris log ('ID BARU'). Edit manual dan persetujuan dicatat DI DALAM keterangannya,
        # bukan baris terpisah, supaya hasil unduhan tidak merekam outlet yang sama dua kali.
        ket = " (diputuskan outlet berbeda dari master " + _t(r.get("ID_MASTER_SAMA")) + ")" if ada_m and r["SETUJU"] else ""
        if (_s(r["KOTA_BARU"]) != _s(r["_KOTA_AWAL"]) or _s(r["SEGMENT_BARU"]) != _s(r["_SEG_AWAL"])
                or _s(nama) != _s(r["_AKHIR_AWAL"])):
            ket += (f"; diedit manual dari {r['_AKHIR_AWAL']} / {r['_KOTA_AWAL']} / {r['_SEG_AWAL']}")
        if r["SETUJU"] and _t(r.get("CATATAN_CEK")).strip() and not ada_m:
            ket += f"; catatan disetujui ({r['CATATAN_CEK']})"
        L(sm, "ID BARU", r["ID_STR_OUTLET"], f"{nama} | {r['KOTA_BARU']} | {r['SEGMENT_BARU']}{ket}", row=r)
    return pd.DataFrame(log)


def selesaikan(res, rv):
    """Susun master final dari master lama + calon (setelah edit & persetujuan)."""
    calon = rv[~rv["BUANG"]].copy()
    if (calon["ID_STR_OUTLET"].fillna("") == "").any():
        raise ValueError("Masih ada baris tanpa ID_STR_OUTLET. Perbaiki kota/segmen atau centang HAPUS.")
    log_df = susun_log(res, rv)
    log = log_df.to_dict("records")
    L = lambda j, i, d, row=None: log.append(
        {"SUMBER": SUMBER_OTO, "JENIS": j, "ID_STR_OUTLET": i, "DETAIL": d, **(snap_log(row) if row is not None else {})})
    calon = calon.sort_values("ID_STR_OUTLET", kind="stable")
    kolom_calon = list(calon.columns)
    gm = calon["GABUNG"].astype(bool) & (calon["ID_MASTER_SAMA"].fillna("").astype(str).str.strip() != "")
    calon_gab = calon[gm].copy()
    calon = calon[~gm]
    for kol_, sumber_ in (("PNAMLANG_AKHIR", "_NAMA_MASTER_SAMA"), ("KOTA_BARU", "_KOTA_MASTER_SAMA"), ("SEGMENT_BARU", "_SEG_MASTER_SAMA")):
        calon_gab[kol_] = calon_gab[sumber_]   # nama/kota/segmen mengikuti outlet master
    df_lama = res["master_lama"]
    baku = ["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR"]
    kolom_master = list(df_lama.columns) + [c for c in baku if c not in df_lama.columns]
    teknis = {"BARIS_EXCEL", "SETUJU", "BUANG", "CATATAN_CEK", "KOTA_ASAL", "PNAMLANG_ASAL", "SUMBER", "GRUP",
              "KEPUTUSAN", "KEPUTUSAN (isi manual)", "OPSI_NAMA"} | KOLOM_TEKNIS_REVIEW
    dibuang = [c for c in kolom_calon if c not in kolom_master and c not in teknis and not str(c).startswith("_")]
    if dibuang:
        L("INFO", "", "Kolom data baru yang tidak ada di skema master (tidak dimasukkan): " + ", ".join(map(str, dibuang)))
    bagian = [df_lama, calon[[c for c in calon.columns if c in kolom_master]]]
    gabung_res = res.get("gabung")
    ekstra = [g for g in (gabung_res if gabung_res is not None else pd.DataFrame(), calon_gab) if len(g)]
    for g in ekstra:   # row tambahan ber-ID master: dari pencocokan cust_id/tail dan dari opsi GABUNG di Review
        bagian.append(g[[c for c in g.columns if c in kolom_master]])
    gabung = pd.concat(ekstra, ignore_index=True) if ekstra else pd.DataFrame()
    df_final = pd.concat(bagian, ignore_index=True)
    df_final = df_final.reindex(columns=kolom_master)
    perlu = []
    for _, r in rv[~rv["BUANG"] & (rv["CATATAN_CEK"].astype(str).str.strip() != "")].iterrows():
        perlu.append({"MASALAH": r["CATATAN_CEK"], "ID_STR_OUTLET": r["ID_STR_OUTLET"], "DETAIL": r["PNAMLANG_AKHIR"],
                      "DISETUJUI": "YA" if r["SETUJU"] else "BELUM"})
    dup = df_final[df_final["ID_STR_OUTLET"].isin(set(calon["ID_STR_OUTLET"])) & df_final["ID_STR_OUTLET"].duplicated(keep=False)]
    for _, r in dup.iterrows():
        perlu.append({"MASALAH": "ID baru bentrok dengan ID lain", "ID_STR_OUTLET": r["ID_STR_OUTLET"],
                      "DETAIL": r.get("PNAMLANG_AKHIR", ""), "DISETUJUI": "BELUM"})
    id_baru = calon[[c for c in calon.columns if not str(c).startswith("_") and c not in
                     ({"SETUJU", "BUANG", "KOTA_ASAL", "PNAMLANG_ASAL"} | KOLOM_TEKNIS_REVIEW)]]
    id_baru = id_baru[["ID_STR_OUTLET"] + [c for c in id_baru.columns if c != "ID_STR_OUTLET"]]
    stats = dict(res["stats"])
    stats.update({"ID baru dibuat": len(calon), "Digabung ke outlet master (Review)": len(calon_gab),
                  "Master final": len(df_final), "Perlu dicek": len(perlu)})
    return {"master": df_final, "id_baru": id_baru, "log": pd.DataFrame(log), "cek_manual": res["cek_manual"], "cust_match": res.get("cust_match", pd.DataFrame()),
            "gabung": gabung if gabung is not None else pd.DataFrame(),
            "perlu_cek": pd.DataFrame(perlu, columns=["MASALAH", "ID_STR_OUTLET", "DETAIL", "DISETUJUI"]), "stats": stats}


OPSI_REVIEW = ["(belum)", "SETUJU", "HAPUS"]
OPSI_SAMA = ["(belum)", "ID BARU (outlet berbeda)", "GABUNG KE MASTER"]


def tabel_review(rv, sama):
    """Tabel tampilan Review dengan kolom centang SETUJU / GABUNG / BUANG (tidak pernah dua centang sekaligus).
    sama=False: baris tanpa pembanding master; sama=True: baris yang nama+kota+segmennya sama dengan outlet master."""
    mask = rv["ID_MASTER_SAMA"].fillna("").astype(str).str.strip() != ""
    d = rv[mask if sama else ~mask].copy()
    buang = d["BUANG"].fillna(False).astype(bool)
    gab = d["GABUNG"].fillna(False).astype(bool) & bool(sama) & ~buang
    d["BUANG"] = buang
    d["GABUNG"] = gab
    d["SETUJU"] = d["SETUJU"].fillna(False).astype(bool) & ~buang & ~gab
    return d


def keputusan_ke_data(rv, ed):
    """Ubah hasil edit tabel (kolom centang) menjadi kolom SETUJU/BUANG/GABUNG untuk terapkan_edit.
    Centang yang baru ditekan menang atas centang lama pada baris yang sama (BUANG > GABUNG > SETUJU)."""
    sub = rv.loc[ed.index].copy()
    ambil = lambda t, c: t[c].fillna(False).astype(bool) if c in t.columns else pd.Series(False, index=ed.index)
    b, g, s_ = ambil(ed, "BUANG"), ambil(ed, "GABUNG"), ambil(ed, "SETUJU")
    pb, pg, ps = ambil(sub, "BUANG"), ambil(sub, "GABUNG"), ambil(sub, "SETUJU")
    nb, ng, ns = b & ~pb, g & ~pg, s_ & ~ps
    baru = nb | ng | ns
    fb = np.where(baru, nb, b)
    fg = np.where(baru, ng & ~nb, g & ~b)
    fs = np.where(baru, ns & ~nb & ~ng, s_ & ~b & ~g)
    sub["BUANG"], sub["GABUNG"], sub["SETUJU"] = fb.astype(bool), fg.astype(bool), fs.astype(bool)
    for c in ("KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR"):
        if c in ed.columns:
            sub[c] = ed[c].values
    return sub


def master_serupa(df_lama, id_str, nama_baru, alamat_baru):
    """Semua baris master ber-ID_STR_OUTLET tertentu, diurutkan dari yang paling mirip dengan data baru."""
    sub = df_lama[df_lama["ID_STR_OUTLET"].astype(str) == str(id_str)].copy()
    kol_a = deteksi_kolom(df_lama, "alamat")
    sub["SKOR_NAMA"] = [None if (v := sim(_tanpa_kota(nama_baru), _tanpa_kota(n), STOP_NAMA)) is None else round(v, 2)
                        for n in sub["PNAMLANG_AKHIR"]]
    sub["SKOR_ALAMAT"] = [None if kol_a is None or (v := sim(alamat_baru, a, STOP_ALAMAT)) is None else round(v, 2)
                          for a in (sub[kol_a] if kol_a else [None] * len(sub))]
    sub = sub.sort_values(["SKOR_ALAMAT", "SKOR_NAMA"], ascending=False, na_position="last")
    kol = [deteksi_kolom(df_lama, "cust_id"), deteksi_kolom(df_lama, "distributor"), "PNAMLANG_AKHIR", kol_a,
           "KOTA_BARU", "SEGMENT_BARU", "SKOR_NAMA", "SKOR_ALAMAT"]
    return sub[[c for c in dict.fromkeys(kol) if c and c in sub.columns]]


# ------------------------------------------------------------------------------
# TABEL KEPUTUSAN (tab 'Sama dengan outlet master' & 'Keputusan cust_id'): susunan kolom
#   KEPUTUSAN | CATATAN_CEK | ID_STR_OUTLET_BARU | DATA_BARU (PNAMLANG, ALAMAT, KOTA) | DATA_LAMA (PNAMLANG, ALAMAT, KOTA)
# ------------------------------------------------------------------------------
KEP_BARU, KEP_GABUNG, KEP_BUANG, KEP_BELUM = "ID BARU (outlet berbeda)", "GABUNG KE MASTER", "HAPUS", "(belum)"
LABEL_BARU, LABEL_LAMA = "🟦 ", "🟧 "   # penanda kelompok kolom: DATA_BARU / DATA_LAMA (master)


def _t(v):
    return "" if v is None or pd.isna(v) else str(v)


def keputusan_sama_label(d):
    """Label keputusan per baris tab 'Sama dengan outlet master' dari centang BUANG / GABUNG / SETUJU."""
    return pd.Series(np.select([d["GABUNG"].astype(bool), d["SETUJU"].astype(bool)],
                               [KEP_GABUNG, KEP_BARU], default=KEP_BELUM), index=d.index, dtype=object)


def id_baru_tampil(kep, id_str):
    """ID_STR_OUTLET_BARU baru terisi setelah ada keputusan: ID BARU (nomor urut) atau GABUNG (ID outlet master).
    BUANG dan yang belum diputuskan dikosongkan."""
    ok = kep.isin([KEP_BARU, KEP_GABUNG])
    return id_str.fillna("").astype(str).where(ok, "")


def tabel_sama_editor(rv, kol_ab, pilih=None):
    """Tabel editor tab 'Sama dengan outlet master' (indeks = indeks rv)."""
    d = tabel_review(rv, True)
    kep = keputusan_sama_label(d)
    t = pd.DataFrame({
        "DETAIL": [pilih is not None and i == pilih for i in d.index],
        "KEPUTUSAN": kep,
        "CATATAN_CEK": d["CATATAN_CEK"],
        "ID_STR_OUTLET_BARU": id_baru_tampil(kep, d["ID_STR_OUTLET"]),
        "PNAMLANG_BARU": d["PNAMLANG_AKHIR"],
        "ALAMAT_BARU": d[kol_ab] if kol_ab and kol_ab in d.columns else "",
        "KOTA_BARU": d["KOTA_BARU"],
        "PNAMLANG_MASTER": d["PNAMLANG_MASTER_SAMA"],
        "ALAMAT_MASTER": d["ALAMAT_MASTER_SAMA"],
        "KOTA_MASTER": d["_KOTA_MASTER_SAMA"],
        "ID_STR_OUTLET_MASTER": d["ID_MASTER_SAMA"],
    }, index=d.index)
    for c in t.columns:
        if c != "DETAIL":
            t[c] = t[c].map(_t)
    return t


def sama_edit_ke_rv(rv, ed):
    """Hasil edit tabel (KEPUTUSAN, PNAMLANG_BARU, KOTA_BARU) -> kolom yang dipahami terapkan_edit."""
    sub = rv.loc[ed.index, ["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "SETUJU", "BUANG", "GABUNG"]].copy()
    sub["KOTA_BARU"] = [None if _s(x) == "" else str(x) for x in ed["KOTA_BARU"]]
    sub["PNAMLANG_AKHIR"] = ed["PNAMLANG_BARU"].map(_t).values
    k = ed["KEPUTUSAN"]
    sub["BUANG"], sub["GABUNG"], sub["SETUJU"] = (k == KEP_BUANG).values, (k == KEP_GABUNG).values, (k == KEP_BARU).values
    return sub


def pilih_detail(ed_detail, lama):
    """Satu baris DETAIL saja: centang yang baru ditekan menang; None bila tidak ada yang tercentang."""
    on = [i for i, v in ed_detail.items() if bool(v)]
    if not on:
        return None
    baru = [i for i in on if i != lama]
    return baru[-1] if baru else on[-1]


def aksi_id_cust(aksi, id_rv, id_master, id_ganti=None):
    """ID_STR_OUTLET_BARU untuk baris cust_id: BARU -> ID baru dari rv; GABUNG ROW -> ID outlet master;
    PERBARUI NAMA MASTER -> ID master terbaru (ID hasil penggantian bila segmen/kota berubah, selain itu ID master saat ini); lainnya kosong."""
    if aksi == "BARU":
        return _t(id_rv)
    if aksi in ("TIMPA", "TIMPA_GABUNG"):
        return _t(id_ganti) or _t(id_master)
    if aksi == "GABUNG_LAMA":
        return _t(id_master)
    return ""


def info_id_cust(res):
    """{BARIS_EXCEL: (ID master hasil penggantian atau '', catatan)} untuk keputusan PERBARUI NAMA MASTER yang kota/segmennya berubah."""
    out = {}
    idt, idb = res.get("id_tetap"), res.get("id_berubah")
    if idt is not None and len(idt):
        for r in idt.to_dict("records"):
            out[r["BARIS_EXCEL"]] = ("", _t(r.get("ALASAN")))
    if idb is not None and len(idb):
        for r in idb.to_dict("records"):
            out[r["BARIS_EXCEL"]] = (_t(r.get("ID_BARU")),
                                     f"ID_STR_OUTLET master berganti {_t(r.get('ID_LAMA'))} -> {_t(r.get('ID_BARU'))} ({_t(r.get('SEBAB'))})")
    return out


def tabel_cust_editor(cmatch, rv, jenis, opsi_label, pilih=None, info_id=None):
    """Tabel editor keputusan cust_id (indeks = BARIS_EXCEL). Baris yang sudah jadi calon ID baru memakai nilai terkini di rv,
    sehingga edit di tab Review dan di sini saling mengikuti."""
    d = cmatch[cmatch["JENIS_MATCH"] == jenis]
    rvx = rv.drop_duplicates("BARIS_EXCEL").set_index("BARIS_EXCEL") if len(rv) else rv.set_index("BARIS_EXCEL")
    info_id = info_id or {}
    baris, kep, idb, nama, kota, seg, cat = [], [], [], [], [], [], []
    for _, r in d.iterrows():
        b, a = r["BARIS_EXCEL"], r["AKSI"]
        a = None if a is None or pd.isna(a) else a
        in_rv = a == "BARU" and b in rvx.index
        kep.append(LABEL_AKSI[a] if a in LABEL_AKSI and LABEL_AKSI[a] in opsi_label else opsi_label[0])
        id_ganti, cat_id = info_id.get(b, ("", "")) if a in ("TIMPA", "TIMPA_GABUNG") else ("", "")
        idb.append(aksi_id_cust(a, rvx.at[b, "ID_STR_OUTLET"] if in_rv else "", r["ID_STR_OUTLET_MASTER"], id_ganti))
        cat.append("; ".join(x for x in (_t(r["SARAN"]), cat_id) if x))
        nama.append(_t(rvx.at[b, "PNAMLANG_AKHIR"]) if in_rv else _t(r["PNAMLANG_BARU"]))
        kota.append(_t(rvx.at[b, "KOTA_BARU"]) if in_rv else _t(r["KOTA_BARU"]))
        seg.append(_t(rvx.at[b, "SEGMENT_BARU"]) if in_rv else _t(r["SEGMENT_BARU"]))
        baris.append(b)
    t = pd.DataFrame({
        "DETAIL": [pilih is not None and b == pilih for b in baris],
        "KEPUTUSAN": kep,
        "CATATAN_CEK": cat,
        "ID_STR_OUTLET_BARU": idb,
        "PNAMLANG_BARU": nama,
        "ALAMAT_BARU": [_t(x) for x in d["ALAMAT_BARU"]],
        "KOTA_BARU": kota,
        "SEGMENT_BARU": seg,
        "PNAMLANG_MASTER": [_t(x) for x in d["PNAMLANG_MASTER"]],
        "ALAMAT_MASTER": [_t(x) for x in d["ALAMAT_MASTER"]],
        "KOTA_MASTER": [_t(x) for x in d["KOTA_MASTER"]],
        "SEGMENT_MASTER": [_t(x) for x in d["SEGMENT_MASTER"]],
        "ID_STR_OUTLET_MASTER": [_t(x) for x in d["ID_STR_OUTLET_MASTER"]],
        "CUST_ID_BARU": [_t(x) for x in d["CUST_ID_BARU"]],
        "CUST_ID_MASTER": [_t(x) for x in d["CUST_ID_MASTER"]],
        "SKOR_NAMA": [_t(x) for x in d["SKOR_NAMA"]],
        "SKOR_ALAMAT": [_t(x) for x in d["SKOR_ALAMAT"]],
        "NAMA_KOTOR": [_t(x) for x in d["NAMA_KOTOR"]],
    }, index=pd.Index(baris, name="BARIS_EXCEL"))
    return t


def selisih_cust(t0, ed):
    """Bandingkan tabel cust sebelum/sesudah diedit. Kembalikan dict baris -> {kolom: nilai baru} untuk
    KEPUTUSAN / PNAMLANG_BARU / KOTA_BARU / SEGMENT_BARU / PNAMLANG_MASTER yang berubah."""
    out = {}
    for b in ed.index:
        if b not in t0.index:
            continue
        ch = {c: _t(ed.at[b, c]).strip() for c in ("KEPUTUSAN", "PNAMLANG_BARU", "KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_MASTER")
              if _t(ed.at[b, c]).strip() != _t(t0.at[b, c]).strip()}
        if ch:
            out[b] = ch
    return out


def terapkan_selisih_overrides(selisih, keputusan, ko, no, pm, label_ke_aksi=None, so=None):
    """Ubah dict keputusan/override dari selisih tabel cust. Mengembalikan salinan baru (dec, ko, no, pm, so)."""
    label_ke_aksi = label_ke_aksi or AKSI_DARI_LABEL
    dec, ko, no, pm, so = dict(keputusan), dict(ko), dict(no), dict(pm), dict(so or {})
    for b, ch in selisih.items():
        if "KEPUTUSAN" in ch:
            a = label_ke_aksi.get(ch["KEPUTUSAN"])
            if a is None:
                dec.pop(b, None)
            else:
                dec[b] = a
        if "KOTA_BARU" in ch:
            if ch["KOTA_BARU"]:
                ko[b] = ch["KOTA_BARU"]
            else:
                ko.pop(b, None)
            if "PNAMLANG_BARU" not in ch:
                no.pop(b, None)          # hanya kota yang diganti: nama dibangun ulang mengikuti kota
        if "SEGMENT_BARU" in ch:
            if ch["SEGMENT_BARU"]:
                so[b] = ch["SEGMENT_BARU"]
            else:
                so.pop(b, None)
            if "PNAMLANG_BARU" not in ch:
                no.pop(b, None)          # hanya segmen yang diganti: nama dibangun ulang mengikuti segmen
        if "PNAMLANG_BARU" in ch:
            if ch["PNAMLANG_BARU"]:
                no[b] = ch["PNAMLANG_BARU"]
            else:
                no.pop(b, None)
        if "PNAMLANG_MASTER" in ch and ch["PNAMLANG_MASTER"]:
            pm[b] = ch["PNAMLANG_MASTER"]
    return dec, ko, no, pm, so


# ==============================================================================
# PENYIMPANAN NEON POSTGRESQL (master permanen, pedoman, riwayat)
# Semua fungsi baca/tulis database ada di sini. Penyimpanan hasil update dibuat INKREMENTAL
# (hanya baris yang berubah/baru) dalam satu transaksi: bila gagal di tengah, semua perubahan dibatalkan.
# ==============================================================================
import hashlib
import os
import pickle
import uuid
import zlib
from datetime import datetime
from zoneinfo import ZoneInfo

from sqlalchemy import create_engine, inspect, text
from sqlalchemy import types as _T

TABLE_MASTER = "master_outlet"
LOCK_KEY = 8600086  # advisory lock: dua penyimpanan bersamaan tidak boleh berjalan berbarengan


def now_wib():
    return datetime.now(ZoneInfo("Asia/Jakarta"))


def minggu_default():
    iso = now_wib().isocalendar()
    return f"{iso[0]}-W{iso[1]:02d}"


def get_database_url():
    """st.secrets['DATABASE_URL'] (Streamlit Cloud) atau variabel lingkungan DATABASE_URL (skrip lokal)."""
    url = None
    try:
        url = _st.secrets["DATABASE_URL"]
    except Exception:
        url = os.environ.get("DATABASE_URL")
    if not url:
        raise RuntimeError("DATABASE_URL tidak ditemukan. Isi di Streamlit Cloud > Settings > Secrets "
                           "(atau .streamlit/secrets.toml / variabel lingkungan DATABASE_URL untuk pemakaian lokal).")
    url = str(url).strip()
    for awal in ("postgres://", "postgresql://"):   # paksa driver psycopg2
        if url.startswith(awal):
            return "postgresql+psycopg2://" + url[len(awal):]
    return url


@_st.cache_resource
def engine():
    # pool_pre_ping + pool_recycle: Neon menidurkan compute saat idle
    return create_engine(get_database_url(), pool_pre_ping=True, pool_recycle=300, pool_size=3, max_overflow=2)


def ensure_meta_tables():
    with engine().begin() as c:
        c.execute(text(
            "CREATE TABLE IF NOT EXISTS riwayat_batch (id SERIAL PRIMARY KEY, waktu TIMESTAMPTZ DEFAULT now(), "
            "batch_week TEXT, nama_file TEXT, hash_file TEXT, ringkasan TEXT)"))
        c.execute(text("ALTER TABLE riwayat_batch ADD COLUMN IF NOT EXISTS jenis TEXT"))
        c.execute(text(
            "CREATE TABLE IF NOT EXISTS log_perubahan (id SERIAL PRIMARY KEY, batch_id INTEGER, jenis TEXT, "
            "id_str_outlet TEXT, detail TEXT)"))
        c.execute(text(
            "CREATE TABLE IF NOT EXISTS koreksi_kota (id SERIAL PRIMARY KEY, waktu TIMESTAMPTZ DEFAULT now(), "
            "kota_asal TEXT, kota_oto TEXT, kota_baru TEXT, distributor TEXT, nama_file TEXT)"))
        c.execute(text(
            "CREATE TABLE IF NOT EXISTS draft_kerja (token TEXT PRIMARY KEY, waktu TIMESTAMPTZ DEFAULT now(), "
            "nama_file TEXT, tahap INTEGER, payload BYTEA)"))
        c.execute(text(
            "CREATE TABLE IF NOT EXISTS riwayat_id (id SERIAL PRIMARY KEY, waktu TIMESTAMPTZ DEFAULT now(), batch_id INTEGER, "
            "id_lama TEXT, id_baru TEXT, pnamlang_lama TEXT, pnamlang_baru TEXT, kota_lama TEXT, kota_baru TEXT, "
            "segmen_lama TEXT, segmen_baru TEXT, sebab TEXT, jml_row INTEGER, cust_id TEXT, nama_file TEXT)"))


def _wib_str(v):
    if v is None:
        return ""
    ts = pd.Timestamp(v)
    ts = ts.tz_localize("UTC") if ts.tzinfo is None else ts
    return ts.tz_convert("Asia/Jakarta").strftime("%Y-%m-%d %H:%M:%S")


def db_ready():
    return inspect(engine()).has_table(TABLE_MASTER)


def table_columns(table=TABLE_MASTER):
    return [c["name"] for c in inspect(engine()).get_columns(table)]


def master_info():
    """(jumlah baris master, (id, waktu WIB, jenis, nama_file) riwayat terakhir atau None)."""
    with engine().connect() as c:
        n = c.execute(text(f"SELECT COUNT(*) FROM {TABLE_MASTER}")).scalar()
        r = c.execute(text("SELECT id, waktu, COALESCE(jenis, 'UPDATE'), nama_file FROM riwayat_batch "
                           "ORDER BY id DESC LIMIT 1")).first()
    return int(n), (None if r is None else (int(r[0]), _wib_str(r[1]), r[2], r[3]))


@_st.cache_data(ttl=3600, show_spinner="Mengambil data master dari Neon...")
def _load_master_cd(ver):
    """Master penuh dari Neon. `ver` = (jumlah baris, id riwayat terakhir): cache otomatis diperbarui saat master berubah."""
    return pd.read_sql(text(f"SELECT * FROM {TABLE_MASTER}"), engine())


def load_master():
    n, last = master_info()
    return _load_master_cd((n, last[0] if last else 0, len(table_columns())))   # jumlah kolom ikut kunci cache: kolom baru langsung terbaca


def load_wilayah():
    if not inspect(engine()).has_table("wilayah"):
        return None
    return pd.read_sql(text("SELECT * FROM wilayah"), engine())


def save_pedoman(df_seg, df_wil):
    with engine().begin() as c:
        df_seg.to_sql("pedoman_segment", c, if_exists="replace", index=False)
        df_wil.to_sql("pedoman_wilayah", c, if_exists="replace", index=False)
    _st.session_state.pop("db_cache", None)   # pedoman di cache sesi harus dibaca ulang, kalau tidak segmen/kota baru tidak terbaca


def load_pedoman():
    insp = inspect(engine())
    if not (insp.has_table("pedoman_segment") and insp.has_table("pedoman_wilayah")):
        return None
    seg = pd.read_sql(text("SELECT * FROM pedoman_segment"), engine())
    wil = pd.read_sql(text("SELECT * FROM pedoman_wilayah"), engine())
    if seg.empty or wil.empty:
        return None
    return bangun_pedoman(seg, wil)


def load_riwayat(limit=50):
    d = pd.read_sql(text("SELECT id, waktu, COALESCE(jenis, 'UPDATE') AS jenis, batch_week, nama_file, hash_file, ringkasan "
                         "FROM riwayat_batch ORDER BY id DESC LIMIT :n"), engine(), params={"n": int(limit)})
    d["waktu"] = d["waktu"].map(_wib_str)
    return d


def daftar_batch_update():
    d = pd.read_sql(text("SELECT id, waktu, nama_file FROM riwayat_batch WHERE COALESCE(jenis, 'UPDATE') = 'UPDATE' "
                         "ORDER BY id DESC"), engine())
    d["waktu"] = d["waktu"].map(_wib_str)
    return d


def load_id_baru(batch=None):
    """Baris master yang mendapat ID baru (log 'ID BARU') pada satu batch update, atau semua batch bila batch=None."""
    sub = "SELECT id_str_outlet FROM log_perubahan WHERE jenis = 'ID BARU'" + (" AND batch_id = :b" if batch is not None else "")
    return pd.read_sql(text(f'SELECT * FROM {TABLE_MASTER} WHERE "ID_STR_OUTLET" IN ({sub})'), engine(),
                       params={"b": int(batch)} if batch is not None else None)


def hash_sudah_disimpan(h):
    with engine().connect() as c:
        return c.execute(text("SELECT 1 FROM riwayat_batch WHERE hash_file = :h AND COALESCE(jenis, 'UPDATE') = 'UPDATE' LIMIT 1"),
                         {"h": h}).first() is not None


# ------------------------------------------------------------------------------
# menulis ke master
# ------------------------------------------------------------------------------
def _str_val(v):
    if v is None or (not isinstance(v, (list, tuple, dict, set)) and pd.isna(v)):
        return None
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _samakan_tipe(df, info):
    """Sesuaikan tipe kolom data dengan tipe kolom di tabel (teks -> str, angka -> numerik)."""
    for col in info:
        name, tp = col["name"], col["type"]
        if name not in df.columns:
            continue
        if isinstance(tp, (_T.Integer, _T.Numeric)):
            df[name] = pd.to_numeric(df[name], errors="coerce")
        elif isinstance(tp, _T.String):
            df[name] = df[name].map(_str_val).astype(object)
    return df


def _log_ke_tabel(conn, batch_id, df_log):
    if df_log is None or not len(df_log):
        return
    log = pd.DataFrame({
        "batch_id": batch_id, "jenis": df_log["JENIS"].astype(str).values,
        "id_str_outlet": df_log["ID_STR_OUTLET"].map(_t).values,
        "detail": [(f"[{r.SUMBER}] " if getattr(r, "SUMBER", None) else "") + str(r.DETAIL)
                   for r in df_log.itertuples(index=False)]})
    log.to_sql("log_perubahan", conn, if_exists="append", index=False, method="multi", chunksize=500)


def simpan_master_awal(df, nama_file, hash_file, ringkasan, df_wil=None, batch_week="INITIAL"):
    """Isi/ganti tabel master_outlet (inisialisasi). Satu transaksi: gagal di tengah = tabel lama tetap utuh."""
    d = df.copy()
    for c in d.columns:
        if d[c].dtype == object:
            d[c] = d[c].map(_str_val).astype(object)
    d["created_at"] = pd.Timestamp(now_wib())
    d["batch_week"] = batch_week
    ensure_meta_tables()
    chunk = 2000
    with engine().begin() as conn:
        for i in range(0, len(d), chunk):
            d.iloc[i:i + chunk].to_sql(TABLE_MASTER, conn, if_exists="replace" if i == 0 else "append",
                                       index=False, method="multi")
        conn.execute(text(f'CREATE INDEX IF NOT EXISTS idx_master_id ON {TABLE_MASTER} ("ID_STR_OUTLET")'))
        conn.execute(text(f"CREATE INDEX IF NOT EXISTS idx_master_batch ON {TABLE_MASTER} (batch_week)"))
        kc = deteksi_kolom(d, "cust_id")
        if kc:
            conn.execute(text(f'CREATE INDEX IF NOT EXISTS idx_master_cust ON {TABLE_MASTER} ("{kc.replace(chr(34), chr(34) * 2)}")'))
        if df_wil is not None:
            df_wil.to_sql("wilayah", conn, if_exists="replace", index=False)
        conn.execute(text("INSERT INTO riwayat_batch (batch_week, nama_file, hash_file, ringkasan, jenis) "
                          "VALUES (:b, :n, :h, :r, 'INISIALISASI')"),
                     {"b": batch_week, "n": nama_file, "h": hash_file, "r": ringkasan})
    _st.cache_data.clear()


def simpan_update(df_final, df_asli, df_log, nama_file, hash_file, ringkasan, batch_week, df_idchg=None):
    """Simpan hasil update mingguan SECARA INKREMENTAL dalam satu transaksi (bukan menulis ulang 86 ribu baris):
    (1) UPDATE nama/kota baris master yang ditimpa (semua row ber-ID_STR_OUTLET sama), (2) INSERT baris baru
    (ID baru + gabung row) dengan created_at & batch_week, (3) catat riwayat & log. Gagal = semuanya dibatalkan."""
    n = len(df_asli)
    lama = df_final.iloc[:n]
    baru = df_final.iloc[n:].copy()
    mask = ((lama["PNAMLANG_AKHIR"].map(_t).values != df_asli["PNAMLANG_AKHIR"].map(_t).values)
            | (lama["KOTA_BARU"].map(_t).values != df_asli["KOTA_BARU"].map(_t).values)
            | (lama["SEGMENT_BARU"].map(_t).values != df_asli["SEGMENT_BARU"].map(_t).values)
            | (lama["ID_STR_OUTLET"].map(_t).values != df_asli["ID_STR_OUTLET"].map(_t).values))
    ubah = lama[mask].assign(ID_LAMA=df_asli["ID_STR_OUTLET"].map(_t).values[mask])
    ubah = ubah.drop_duplicates("ID_LAMA")
    waktu = pd.Timestamp(now_wib())
    ensure_meta_tables()
    with engine().begin() as conn:
        # created_at = kapan baris dibuat; batch_week = batch pembuatnya; updated_at = kapan baris terakhir DIUBAH
        # (mis. nama/kota/segmen berubah atau ID_STR_OUTLET berganti). Baris yang belum pernah diubah: updated_at kosong.
        tipe_kol = {"created_at": "TIMESTAMPTZ DEFAULT now()", "batch_week": "TEXT", "updated_at": "TIMESTAMPTZ"}
        for kol, tipe in tipe_kol.items():
            conn.execute(text(f"ALTER TABLE {TABLE_MASTER} ADD COLUMN IF NOT EXISTS {kol} {tipe}"))
        conn.execute(text("SELECT pg_advisory_xact_lock(:k)"), {"k": LOCK_KEY})
        # pengaman: ID baru tidak boleh sudah dipakai (mis. oleh penyimpanan lain sejak proses dijalankan)
        id_lama = set(df_asli["ID_STR_OUTLET"].dropna().astype(str))
        id_kandidat = sorted({str(i) for i in baru["ID_STR_OUTLET"].dropna()} - id_lama)
        if id_kandidat:
            bentrok = [r[0] for r in conn.execute(
                text(f'SELECT DISTINCT "ID_STR_OUTLET" FROM {TABLE_MASTER} WHERE "ID_STR_OUTLET" = ANY(:ids)'), {"ids": id_kandidat})]
            if bentrok:
                raise ValueError("Master berubah sejak proses dijalankan; ID berikut sudah dipakai: "
                                 + ", ".join(bentrok[:5]) + ". Jalankan ulang cek & cleansing.")
        if len(ubah):
            id_pindah = {_t(r.ID_STR_OUTLET) for r in ubah.itertuples(index=False)
                         if _t(r.ID_STR_OUTLET) != _t(r.ID_LAMA)} - set(ubah["ID_LAMA"])
            if id_pindah:   # ID hasil penggantian tidak boleh sudah dipakai outlet lain di database
                pakai = [r[0] for r in conn.execute(
                    text(f'SELECT DISTINCT "ID_STR_OUTLET" FROM {TABLE_MASTER} WHERE "ID_STR_OUTLET" = ANY(:ids)'),
                    {"ids": sorted(id_pindah)})]
                if pakai:
                    raise ValueError("ID pengganti sudah dipakai di master: " + ", ".join(pakai[:5]) + ". Jalankan ulang cek & cleansing.")
            kol_tbl = {c["name"] for c in inspect(conn).get_columns(TABLE_MASTER)}
            set_sql = ('"PNAMLANG_AKHIR" = :n, "KOTA_BARU" = :k, "ID_STR_OUTLET" = :i, updated_at = :w'
                       + (', "SEGMENT_BARU" = :s' if "SEGMENT_BARU" in kol_tbl else ""))
            conn.execute(text(f'UPDATE {TABLE_MASTER} SET {set_sql} WHERE "ID_STR_OUTLET" = :lama'),
                         [{"n": _t(r.PNAMLANG_AKHIR), "k": (None if _t(r.KOTA_BARU) == "" else _t(r.KOTA_BARU)),
                           "s": (None if _t(r.SEGMENT_BARU) == "" else _t(r.SEGMENT_BARU)),
                           "i": _t(r.ID_STR_OUTLET), "lama": _t(r.ID_LAMA), "w": waktu} for r in ubah.itertuples(index=False)])
        info = inspect(conn).get_columns(TABLE_MASTER)
        kolom_tbl = [c["name"] for c in info]
        out = baru.drop(columns=[c for c in ("created_at", "batch_week", "updated_at") if c in baru.columns]).copy()
        out["created_at"] = waktu
        out["batch_week"] = batch_week
        out = out[[c for c in out.columns if c in kolom_tbl]].copy()
        out = _samakan_tipe(out, info)
        if len(out):
            out.to_sql(TABLE_MASTER, conn, if_exists="append", index=False, method="multi", chunksize=500)
        bid = conn.execute(text("INSERT INTO riwayat_batch (batch_week, nama_file, hash_file, ringkasan, jenis) "
                                "VALUES (:b, :n, :h, :r, 'UPDATE') RETURNING id"),
                           {"b": batch_week, "n": nama_file, "h": hash_file,
                            "r": f"{ringkasan}; baris master diubah: {len(ubah)}; baris ditambah: {len(out)}"}).scalar()
        _log_ke_tabel(conn, bid, df_log)
        simpan_batch_it(conn, bid, *baris_batch(df_final, df_asli))
        if df_idchg is not None and len(df_idchg):
            conn.execute(text(
                "INSERT INTO riwayat_id (batch_id, id_lama, id_baru, pnamlang_lama, pnamlang_baru, kota_lama, kota_baru, "
                "segmen_lama, segmen_baru, sebab, jml_row, cust_id, nama_file) VALUES (:b, :il, :ib, :nl, :nb, :kl, :kb, :sl, :sb, "
                ":sebab, :jr, :cid, :nf)"),
                [{"b": bid, "il": _t(r.ID_LAMA), "ib": _t(r.ID_BARU), "nl": _t(r.PNAMLANG_LAMA), "nb": _t(r.PNAMLANG_BARU),
                  "kl": _t(r.KOTA_LAMA), "kb": _t(r.KOTA_BARU), "sl": _t(r.SEGMENT_LAMA), "sb": _t(r.SEGMENT_BARU),
                  "sebab": _t(r.SEBAB), "jr": int(r.JML_ROW), "cid": _t(r.CUST_ID_BARU), "nf": nama_file}
                 for r in df_idchg.itertuples(index=False)])
    _st.cache_data.clear()
    return bid


# ==============================================================================
# EXCEL
# Pembuat file Excel unduhan. xlsxwriter dipakai bila terpasang (lebih cepat untuk puluhan ribu baris).
# ==============================================================================
# ------------------------------------------------------------------------------
# DRAFT PEKERJAAN (tahan refresh / tombol Kembali browser)
# Session Streamlit hilang bila halaman dimuat ulang (mis. swipe/Back di Chrome). Agar pekerjaan yang belum disimpan ke master
# tidak hilang, keadaan kerja disimpan ke tabel draft_kerja di Neon dengan token di URL (?s=...). Saat halaman dibuka lagi
# dengan token yang sama (atau lewat tombol 'Pulihkan' di sidebar), pekerjaan dipulihkan. Draft dihapus setelah disimpan ke master
# atau setelah 14 hari.
# ------------------------------------------------------------------------------
KUNCI_DRAFT = ["nama_file", "hash", "batch_week", "base_ver", "tahap", "cl", "cl_run", "kol_cl", "info_bersih", "n_cust_cocok",
               "kec_ada", "run_args", "ganti_id_aktif", "ganti_id", "keputusan", "kota_override", "nama_override",
               "segmen_override", "master_nama_override", "rv", "rv_ver", "tab_aktif", "sama_pilih", "cust_pilih", "saved", "fname"]
KUNCI_KERJA_LAIN = ["res", "cl_snap", "cl_snap_key", "cl_grp", "cl_snap_base", "draft_sig", "draft_info", "xlsx", "draft_dihapus"]
DRAFT_HARI = 14


def _sig_draft(ss):
    """Sidik jari ringan keadaan kerja; draft hanya ditulis ulang bila berubah."""
    h = hashlib.md5()
    for k in ("tahap", "saved", "tab_aktif", "ganti_id_aktif", "cl_run", "hash", "sama_pilih", "cust_pilih"):
        h.update(repr(ss.get(k)).encode())
    for k in ("keputusan", "kota_override", "nama_override", "segmen_override", "master_nama_override"):
        h.update(repr(sorted((ss.get(k) or {}).items(), key=lambda kv: str(kv[0]))).encode())
    for k, kols in (("cl", ("KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR")),
                    ("rv", ("KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "SETUJU", "BUANG", "GABUNG"))):
        d = ss.get(k)
        if d is not None and len(d):
            h.update(str(len(d)).encode())
            h.update(str(int(pd.util.hash_pandas_object(d[[c for c in kols if c in d.columns]].astype(str), index=False).sum())).encode())
    return h.hexdigest()


def draft_simpan(st):
    """Simpan keadaan kerja ke Neon bila berubah sejak penyimpanan terakhir. Tidak pernah mengganggu aplikasi bila gagal."""
    ss = st.session_state
    tok = ss.get("sesi_token")
    if not tok or ss.get("cl") is None:
        return
    try:
        sig = _sig_draft(ss)
        if ss.get("draft_sig") == sig:
            return
        data = {k: ss.get(k) for k in KUNCI_DRAFT if k in ss}
        ra = dict(data.get("run_args") or {})
        ra.pop("df_bersih", None)   # sama dengan cl; dibuat ulang saat pemulihan
        data["run_args"] = ra
        blob = zlib.compress(pickle.dumps(data, protocol=4), 3)
        with engine().begin() as c:
            c.execute(text(
                "INSERT INTO draft_kerja (token, waktu, nama_file, tahap, payload) VALUES (:t, now(), :n, :s, :p) "
                "ON CONFLICT (token) DO UPDATE SET waktu = now(), nama_file = :n, tahap = :s, payload = :p"),
                {"t": tok, "n": _t(ss.get("nama_file")), "s": int(ss.get("tahap") or 0), "p": blob})
        ss["draft_sig"] = sig
        ss.pop("draft_dihapus", None)
    except Exception:
        pass


def draft_hapus(st):
    ss = st.session_state
    tok = ss.get("sesi_token")
    if not tok or ss.get("draft_dihapus"):
        return
    try:
        with engine().begin() as c:
            c.execute(text("DELETE FROM draft_kerja WHERE token = :t"), {"t": tok})
        ss["draft_dihapus"] = True
    except Exception:
        pass


def draft_catat(st):
    """Dipanggil di akhir halaman Update: simpan draft, atau hapus bila hasil sudah tersimpan ke master."""
    if st.session_state.get("saved"):
        draft_hapus(st)
    else:
        draft_simpan(st)


def draft_pulihkan(st, tok):
    """Pulihkan keadaan kerja dari draft bertoken `tok`. True bila berhasil."""
    ss = st.session_state
    try:
        with engine().connect() as c:
            r = c.execute(text("SELECT payload, waktu FROM draft_kerja WHERE token = :t"), {"t": tok}).first()
        if r is None:
            return False
        data = pickle.loads(zlib.decompress(bytes(r[0])))
        if data.get("cl") is None or data.get("saved"):
            return False
        ss.update(data)
        ss["sesi_token"] = tok
        cl = ss["cl"]
        ra = dict(ss.get("run_args") or {})
        ra["df_bersih"] = cl
        ss["run_args"] = ra
        ss["sh_baru"] = {ra["sheet_baru"]: cl.head(1)}   # run_mdm hanya memeriksa keberadaan sheet & kolom; isi diambil dari df_bersih
        c_ = cache_db(st)
        ss["pedoman"], ss["known"] = c_["pedoman"], c_["known"]
        ss["cl_run"] = ss.get("cl_run", 0) + 1
        for k in KUNCI_KERJA_LAIN:
            ss.pop(k, None)
        if data.get("tahap") == 2 and data.get("rv") is not None:
            _jalankan(st, ss.get("keputusan", {}), pertahankan=True)   # hitung ulang pencocokan; edit & centang dari draft dipertahankan
        _, last = master_info()
        basi = (last[0] if last else 0) != data.get("base_ver")
        ss["draft_info"] = (f"Pekerjaan yang belum disimpan dipulihkan dari draft ({_wib_str(r[1])[:16]} WIB, file {_t(data.get('nama_file'))})."
                            + (" Master berubah sejak draft dibuat; jalankan ulang cleansing sebelum menyimpan." if basi else ""))
        return True
    except Exception as e:
        ss["draft_info"] = f"Draft tidak bisa dipulihkan ({e}). Mulai dari awal."
        return False


def sesi_awal(st):
    """Beri token sesi (di URL ?s=...) dan pulihkan draft bila halaman dimuat ulang dengan token yang sama."""
    ss = st.session_state
    if "sesi_token" in ss:
        return
    tok = None
    try:
        tok = st.query_params.get("s")
    except Exception:
        pass
    ss["sesi_token"] = tok or uuid.uuid4().hex[:12]
    if not tok:
        try:
            st.query_params["s"] = ss["sesi_token"]
        except Exception:
            pass
    elif ss.get("cl") is None:
        draft_pulihkan(st, tok)


def sidebar_draft(st):
    """Sidebar: tombol pulihkan draft terakhir (bila halaman dibuka tanpa token) dan tombol mulai dari awal."""
    ss = st.session_state
    try:
        if ss.get("cl") is None:
            with engine().begin() as c:
                c.execute(text("DELETE FROM draft_kerja WHERE waktu < now() - make_interval(days => :d)"), {"d": DRAFT_HARI})
                r = c.execute(text("SELECT token, nama_file, waktu, tahap FROM draft_kerja ORDER BY waktu DESC LIMIT 1")).first()
            if r:
                st.sidebar.info(f"Ada pekerjaan yang belum disimpan: {_t(r[1])} (tahap {r[3]}, {_wib_str(r[2])[:16]} WIB).")
                if st.sidebar.button("Pulihkan pekerjaan terakhir", key="pulihkan_draft"):
                    ok = draft_pulihkan(st, r[0])
                    if ok:
                        try:
                            st.query_params["s"] = r[0]
                        except Exception:
                            pass
                    st.rerun()
        elif not ss.get("saved"):
            if st.sidebar.button("Mulai dari awal (buang draft)", key="reset_draft"):
                draft_hapus(st)
                for k in KUNCI_DRAFT + KUNCI_KERJA_LAIN + ["sh_baru", "sh_hash", "tab_widget", "res"]:
                    ss.pop(k, None)
                ss["sesi_token"] = uuid.uuid4().hex[:12]
                try:
                    st.query_params["s"] = ss["sesi_token"]
                except Exception:
                    pass
                st.rerun()
    except Exception:
        pass


def _engine():
    try:
        import xlsxwriter  # noqa: F401
        return "xlsxwriter"  # jauh lebih cepat untuk 86K baris
    except ImportError:
        return "openpyxl"


def df_to_excel_bytes(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine=_engine()) as xw:
        for name, d in sheets.items():
            d.to_excel(xw, sheet_name=name, index=False)
    return buf.getvalue()


def to_excel_bytes(res):
    sheets = {
        "MASTER_FINAL": rapatkan(res["master"]), "ID_BARU": rapatkan(res["id_baru"]),
        "LOG_PERUBAHAN": res["log"], "PERLU_DICEK": res["perlu_cek"],
    }
    if len(res.get("cust_match", [])):
        sheets["KEPUTUSAN_CUST"] = res["cust_match"]
    if len(res.get("gabung", [])):
        sheets["GABUNG_ROW"] = res["gabung"][[c for c in res["gabung"].columns if not str(c).startswith("_")]]
    return df_to_excel_bytes(sheets)


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def nama_file_master():
    return f"DATA_MASTER_{now_wib():%Y%m%d}.xlsx"


# ------------------------------------------------------------------------------
# FILTER BERGAYA EXCEL (dipakai di beberapa tabel) + EKSPOR HASIL FILTER
# filter_excel = antarmuka filter (kolom + kondisi + nilai). tampil_filter_export = filter + pratinjau + unduhan.
# ------------------------------------------------------------------------------
OP_FILTER = {
    "pilih nilai (daftar)": "daftar", "mengandung": "has", "tidak mengandung": "nothas", "sama dengan": "eq",
    "diawali": "starts", "diakhiri": "ends", "kosong": "blank", "tidak kosong": "notblank",
    "lebih besar dari (>)": "gt", "lebih besar atau sama (>=)": "ge", "lebih kecil dari (<)": "lt",
    "lebih kecil atau sama (<=)": "le", "antara (angka)": "between",
}


def _angka(v):
    try:
        t = str(v).strip().replace(",", ".")
        return float(t) if t else None
    except ValueError:
        return None


def mask_kondisi(s, op, nilai):
    """Mask boolean satu kondisi filter pada Series s. None bila nilai belum diisi (kondisi diabaikan).
    op: kode di OP_FILTER. Teks tidak membedakan huruf besar/kecil."""
    t = s.astype(str).where(s.notna(), "")
    kosong = t.str.strip() == ""
    tl = t.str.strip().str.lower()
    if op == "blank":
        return kosong
    if op == "notblank":
        return ~kosong
    if op == "daftar":
        if not nilai:
            return None
        m = t.isin({str(v) for v in nilai if v != "(kosong)"})
        return (m | kosong) if "(kosong)" in nilai else m
    if op in ("has", "nothas", "eq", "starts", "ends"):
        q = str(nilai or "").strip().lower()
        if not q:
            return None
        return {"has": lambda: tl.str.contains(q, regex=False), "nothas": lambda: ~tl.str.contains(q, regex=False),
                "eq": lambda: tl == q, "starts": lambda: tl.str.startswith(q), "ends": lambda: tl.str.endswith(q)}[op]()
    x = pd.to_numeric(t.str.replace(",", ".", regex=False), errors="coerce")
    if op == "between":
        lo, hi = _angka(nilai[0]), _angka(nilai[1])
        if lo is None and hi is None:
            return None
        m = pd.Series(True, index=s.index)
        if lo is not None:
            m &= x >= lo
        if hi is not None:
            m &= x <= hi
        return m
    a = _angka(nilai)
    if a is None:
        return None
    return {"gt": x > a, "ge": x >= a, "lt": x < a, "le": x <= a}[op]


def filter_excel(st, df, key):
    """UI filter seperti Excel: banyak kondisi (kolom + operator + nilai) digabung DAN/ATAU, lalu urut & pilih kolom."""
    n_key = f"{key}_nkond"
    st.session_state.setdefault(n_key, 1)

    def _tambah():
        st.session_state[n_key] += 1

    def _reset():
        for k in [k for k in st.session_state if str(k).startswith(f"{key}_")]:
            del st.session_state[k]

    kolom = list(df.columns)
    mode = st.radio("Gabungkan kondisi dengan", ["DAN (semua terpenuhi)", "ATAU (salah satu terpenuhi)"],
                    horizontal=True, key=f"{key}_mode")
    mask = None
    for i in range(st.session_state[n_key]):
        c1, c2, c3 = st.columns([2, 2, 4])
        kol = c1.selectbox("Kolom", kolom, key=f"{key}_c{i}_kol", index=None, placeholder="pilih kolom",
                           label_visibility="visible" if i == 0 else "collapsed")
        if kol is None:
            continue
        op_label = c2.selectbox("Kondisi", list(OP_FILTER), key=f"{key}_c{i}_op",
                                label_visibility="visible" if i == 0 else "collapsed")
        op = OP_FILTER[op_label]
        nilai = None
        if op == "daftar":
            uniq = df[kol].dropna().astype(str)
            uniq = sorted(uniq[uniq.str.strip() != ""].unique())
            if len(uniq) > 5000:
                c3.warning("Terlalu banyak nilai unik; gunakan 'mengandung'.")
            else:
                opsi = (["(kosong)"] if len(uniq) < len(df) and df[kol].isna().any() else []) + uniq
                nilai = c3.multiselect("Nilai", opsi, key=f"{key}_c{i}_val", placeholder="pilih satu atau beberapa nilai (kosong = semua)",
                                       label_visibility="visible" if i == 0 else "collapsed")
        elif op in ("has", "nothas", "eq", "starts", "ends", "gt", "ge", "lt", "le"):
            nilai = c3.text_input("Nilai", key=f"{key}_c{i}_val", label_visibility="visible" if i == 0 else "collapsed")
        elif op == "between":
            d1, d2 = c3.columns(2)
            nilai = (d1.text_input("Dari", key=f"{key}_c{i}_lo"), d2.text_input("Sampai", key=f"{key}_c{i}_hi"))
        m = mask_kondisi(df[kol], op, nilai)
        if m is not None:
            mask = m if mask is None else ((mask & m) if mode.startswith("DAN") else (mask | m))
    b1, b2, _ = st.columns([1, 1, 4])
    b1.button("+ Tambah kondisi", key=f"{key}_add", on_click=_tambah)
    b2.button("Reset filter", key=f"{key}_reset", on_click=_reset)
    hasil = df if mask is None else df[mask]
    with st.expander("Urutkan dan pilih kolom yang ditampilkan/diekspor"):
        u1, u2 = st.columns([3, 1])
        urut = u1.selectbox("Urutkan berdasarkan", ["(tanpa urutan)"] + kolom, key=f"{key}_urut")
        naik = u2.radio("Arah", ["A-Z / kecil-besar", "Z-A / besar-kecil"], key=f"{key}_arah") == "A-Z / kecil-besar"
        pilih_kol = st.multiselect("Kolom (kosong = semua kolom)", kolom, key=f"{key}_kolom")
    if urut != "(tanpa urutan)":
        x = pd.to_numeric(hasil[urut], errors="coerce")
        angka = x.notna().any() and x.notna().sum() >= hasil[urut].notna().sum() * 0.9
        kunci = x if angka else hasil[urut].astype(str).str.lower().where(hasil[urut].notna())
        hasil = hasil.assign(_kunci_urut=kunci.values).sort_values(
            "_kunci_urut", ascending=naik, na_position="last", kind="stable").drop(columns="_kunci_urut")
    if pilih_kol:
        hasil = hasil[pilih_kol]
    return hasil


def tampil_filter_export(st, df, key, nama_dasar):
    """Filter bergaya Excel + pratinjau + unduh Excel/CSV dari hasil filter (file dibuat setelah tombol Siapkan ditekan)."""
    hasil = filter_excel(st, df, key)
    st.write(f"Hasil filter: **{len(hasil):,}** dari {len(df):,} baris")
    st.dataframe(hasil.head(500), width="stretch")
    if len(hasil) > 500:
        st.caption("Pratinjau menampilkan 500 baris pertama; file unduhan memuat seluruh hasil filter.")
    if len(hasil) == 0:
        return hasil
    sig = (len(hasil), tuple(map(str, hasil.columns)), int(pd.util.hash_pandas_object(hasil.index, index=False).sum()),
           tuple(hasil.index[:5]))
    sk = f"{key}_file"
    if st.button("Siapkan file Excel & CSV dari hasil filter", key=f"{key}_siap"):
        with st.spinner(f"Menyusun {len(hasil):,} baris..."):
            nama = f"{nama_dasar}_{now_wib():%Y%m%d_%H%M}"
            st.session_state[sk] = (sig, nama, df_to_excel_bytes({"HASIL_FILTER": hasil}),
                                    hasil.to_csv(index=False).encode("utf-8-sig"))
    siap = st.session_state.get(sk)
    if siap and siap[0] == sig:
        d1, d2 = st.columns(2)
        d1.download_button(f"Unduh {siap[1]}.xlsx", siap[2], file_name=siap[1] + ".xlsx", mime=XLSX_MIME, key=f"{key}_dl_x")
        d2.download_button(f"Unduh {siap[1]}.csv", siap[3], file_name=siap[1] + ".csv", mime="text/csv", key=f"{key}_dl_c")
    elif siap:
        st.caption("Filter berubah sejak file disiapkan. Tekan tombol di atas lagi untuk memperbarui file.")
    return hasil


def master_cached(st):
    """Master dari database, disimpan di session_state selama versinya (riwayat terakhir) belum berubah."""
    n, last = master_info()
    ver = (last[0] if last else 0, n, len(table_columns()))
    c = st.session_state.get("master_cache")
    if not c or c[0] != ver:
        st.session_state["master_cache"] = (ver, load_master())
    return st.session_state["master_cache"][1]


# ==============================================================================
# FILE UNTUK IT (format "Data ke IT"): sheet mst_cust, mst_cust_dist, REVIEW, RINGKASAN
# Sumber: master keseluruhan, atau hanya data dari satu proses cleansing (batch).
# Referensi KOCAB AAM dan METD disimpan di database (Update Data Baru > Data pendukung).
# ==============================================================================
KOLOM_IT = ["DISTRIBUTOR", "KOCAB", "NACABDIST", "CABANG_DIST", "CUST_ID", "ID_STR_OUTLET", "PNAMLANG_AKHIR", "ALAMAT",
            "KOTA_BARU", "SEGMENT", "SEGMENT_BARU"]
KOLOM_DIST_IT = ["DISTRIBUTOR", "STR_CUST_ID", "KOCAB", "CUST_ID", "id_outlet_cabang"]
KOLOM_REVIEW_IT = KOLOM_DIST_IT + ["KOCAB_ASLI", "CUST_ID_ASLI", "NACABDIST", "CABANG_DIST", "ALASAN_REVIEW"]
LEBAR_IT = {
    "mst_cust": [13, 45, 55, 11, 36],
    "mst_cust_dist": [16, 14, 10, 14, 20],
    "REVIEW": [16, 14, 10, 14, 20, 18, 15, 20, 20, 42],
    "RINGKASAN": [26, 12],
}


def norm_it(v):
    """Kode yang konsisten untuk pencocokan: huruf besar, tanpa '.0', NAN/NONE/NULL dianggap kosong."""
    if v is None or pd.isna(v):
        return ""
    v = str(v).strip().upper()
    if v in ("NAN", "NONE", "NULL"):
        return ""
    return re.sub(r"\.0$", "", v)


def ambil_cust_id(v):
    """Bagian setelah tanda hubung pertama: 3324-238893 -> 238893."""
    v = norm_it(v)
    return v.split("-", 1)[1].strip() if "-" in v else v


def siapkan_data_it(df):
    """Samakan nama kolom master ke KOLOM_IT (kolom yang tidak ada diisi kosong)."""
    peta = {re.sub(r"[^A-Z0-9]", "", str(c).upper()): c for c in df.columns}
    jenis = {"CUST_ID": "cust_id", "DISTRIBUTOR": "distributor", "ALAMAT": "alamat"}
    out = pd.DataFrame(index=df.index)
    for k in KOLOM_IT:
        asal = peta.get(re.sub(r"[^A-Z0-9]", "", k))
        if asal is None and k in jenis:
            asal = deteksi_kolom(df, jenis[k])
        out[k] = df[asal].map(_str_val).astype(object) if asal is not None else None
    return out.reset_index(drop=True)


def indeks_aam(aam):
    idx = {}
    if aam is not None:
        for r in aam.to_dict("records"):
            if norm_it(r.get("KOCAB")) and norm_it(r.get("NACAB")):
                idx.setdefault(norm_it(r["KOCAB"]), []).append(r)
    return idx


def indeks_metd(metd):
    idx = {}
    if metd is not None:
        for r in metd.to_dict("records"):
            cabang = norm_it(r.get("Kode Cabang Peha"))
            if not cabang:
                continue
            for k in (norm_it(r.get("Kode Outlet")), norm_it(r.get("Nomor Cek Outlet"))):
                if k:
                    idx.setdefault(k, set()).add(cabang)
    return idx


def mapping_aam(row, idx):
    """KOCAB AAM -> NACAB. Bila kandidat lebih dari satu, dipersempit dengan NACABDIST / CABANG_DIST."""
    kode = norm_it(row.get("KOCAB"))
    if not kode:
        return "", "KOCAB kosong"
    if not idx:
        return "", "Referensi AAM belum diunggah"
    kandidat = idx.get(kode, [])
    if not kandidat:
        return "", "KOCAB tidak ditemukan di referensi AAM"
    if len(kandidat) == 1:
        return norm_it(kandidat[0]["NACAB"]), "OK"
    nd, cd = norm_it(row.get("NACABDIST")), norm_it(row.get("CABANG_DIST"))
    hasil = {norm_it(r["NACAB"]) for r in kandidat
             if (nd and nd == norm_it(r.get("NACABDIST"))) or (cd and cd == norm_it(r.get("CABANG_DIST")))}
    if len(hasil) == 1:
        return next(iter(hasil)), "OK"
    return "", "Mapping AAM ambigu" if hasil else "Mapping AAM perlu dicek"


def mapping_metd(cust_asli, cust_bersih, idx):
    if not idx:
        return "", "Referensi METD belum diunggah"
    kandidat = set()
    for k in (cust_asli, cust_bersih):
        if k:
            kandidat |= idx.get(k, set())
    if len(kandidat) == 1:
        return next(iter(kandidat)), "OK"
    if kandidat:
        return "", "Mapping METD ambigu"
    return "", "CUST_ID tidak ditemukan di referensi METD"


def buat_mst_cust(data):
    """Satu baris per ID_STR_OUTLET (baris pertama). `data` = hasil siapkan_data_it."""
    seg = data["SEGMENT_BARU"].where(data["SEGMENT_BARU"].map(norm_it) != "", data["SEGMENT"])
    d = pd.DataFrame({
        "STR_CUST_ID": data["ID_STR_OUTLET"].map(norm_it), "STR_PNAMLANG": data["PNAMLANG_AKHIR"], "ALAMAT": data["ALAMAT"],
        "SEGMENT": seg, "KAB/KOTA (DAERAH TK II)": data["KOTA_BARU"],
    })
    return d[d["STR_CUST_ID"] != ""].drop_duplicates("STR_CUST_ID").reset_index(drop=True)


def buat_mst_cust_dist(data, aam, metd):
    """Kembalikan (mst_cust_dist tanpa duplikat id_outlet_cabang, review)."""
    idx_a, idx_m = indeks_aam(aam), indeks_metd(metd)
    hasil, review = [], []
    for row in data.to_dict("records"):
        dist, sid = norm_it(row["DISTRIBUTOR"]), norm_it(row["ID_STR_OUTLET"])
        cust_asli, kocab_asli = norm_it(row["CUST_ID"]), norm_it(row["KOCAB"])
        cust = ambil_cust_id(cust_asli)
        kocab, status = "", "OK"
        if not sid:
            status = "ID_STR_OUTLET kosong"
        elif not cust:
            status = "CUST_ID kosong"
        elif dist == "AAM":
            kocab, status = mapping_aam(row, idx_a)
        elif dist == "METD":
            kocab, status = mapping_metd(cust_asli, cust, idx_m)
        else:   # KFTD, NUSINDO, dan distributor lain memakai KOCAB apa adanya
            kocab = kocab_asli
            if not kocab:
                status = "KOCAB kosong"
        rec = {"DISTRIBUTOR": dist, "STR_CUST_ID": sid, "KOCAB": kocab, "CUST_ID": cust,
               "id_outlet_cabang": f"{cust}-{kocab}" if cust and kocab else ""}
        hasil.append(rec)
        if status != "OK":
            review.append({**rec, "KOCAB_ASLI": kocab_asli, "CUST_ID_ASLI": cust_asli,
                           "NACABDIST": norm_it(row["NACABDIST"]), "CABANG_DIST": norm_it(row["CABANG_DIST"]),
                           "ALASAN_REVIEW": status})
    dist_df = pd.DataFrame(hasil, columns=KOLOM_DIST_IT)
    ganda = (dist_df["id_outlet_cabang"] != "") & dist_df["id_outlet_cabang"].duplicated()
    return dist_df[~ganda].reset_index(drop=True), pd.DataFrame(review, columns=KOLOM_REVIEW_IT)


def susun_file_it(data_cust, data_dist, aam, metd):
    """4 sheet format IT. Kedua argumen data = hasil siapkan_data_it (boleh data yang sama)."""
    mst_cust = buat_mst_cust(data_cust)
    dist, review = buat_mst_cust_dist(data_dist, aam, metd)
    ringkasan = pd.DataFrame([
        ["Total baris CSV", len(data_dist)],
        ["Total STR_CUST_ID unik", data_dist["ID_STR_OUTLET"].map(norm_it).replace("", pd.NA).nunique()],
        ["Total mst_cust", len(mst_cust)],
        ["Total mst_cust_dist", len(dist)],
        ["Total review", len(review)],
    ] + [[f"Total {n}", int((dist["DISTRIBUTOR"] == n).sum())] for n in ("AAM", "KFTD", "NUSINDO", "METD")],
        columns=["KETERANGAN", "JUMLAH"])
    return {"mst_cust": mst_cust, "mst_cust_dist": dist, "REVIEW": review, "RINGKASAN": ringkasan}


def file_it_bytes(sheets):
    """Excel dengan tampilan sama seperti contoh: judul tebal, rata tengah, bergaris; lebar kolom diatur."""
    buf = io.BytesIO()
    mesin = _engine()
    opsi = {"options": {"strings_to_formulas": False, "strings_to_urls": False}} if mesin == "xlsxwriter" else {}
    with pd.ExcelWriter(buf, engine=mesin, engine_kwargs=opsi) as xw:
        for nama, d in sheets.items():
            d.to_excel(xw, sheet_name=nama, index=False)
            ws = xw.sheets[nama]
            if mesin == "xlsxwriter":
                judul = xw.book.add_format({"bold": True, "align": "center", "valign": "top", "border": 1})
                for i, (kol, lebar) in enumerate(zip(d.columns, LEBAR_IT[nama])):
                    ws.write(0, i, kol, judul)
                    ws.set_column(i, i, lebar)
            else:
                from openpyxl.styles import Alignment, Border, Font, Side
                from openpyxl.utils import get_column_letter
                garis = Side(style="thin")
                for i, lebar in enumerate(LEBAR_IT[nama][:len(d.columns)], 1):
                    sel = ws.cell(1, i)
                    sel.font = Font(bold=True)
                    sel.alignment = Alignment(horizontal="center", vertical="top")
                    sel.border = Border(left=garis, right=garis, top=garis, bottom=garis)
                    ws.column_dimensions[get_column_letter(i)].width = lebar
    return buf.getvalue()


def nama_file_it(akhiran=""):
    bulan = "jan feb mar apr mei jun jul agu sep okt nov des".split()
    w = now_wib()
    return f"Data ke IT {w.day} {bulan[w.month - 1]}{akhiran}.xlsx"


def baris_batch(df_final, df_asli):
    """Data milik satu proses cleansing: (baris untuk mst_cust, baris untuk mst_cust_dist).
    mst_cust      : outlet yang mendapat baris baru, berganti ID, atau berubah nama/kota/segmen.
    mst_cust_dist : baris baru (ID baru + gabung row) dan semua baris outlet yang ID-nya berganti."""
    n = len(df_asli)
    lama, baru = df_final.iloc[:n], df_final.iloc[n:]
    beda = lambda k: lama[k].map(_t).values != df_asli[k].map(_t).values
    ganti = beda("ID_STR_OUTLET")
    ubah = ganti | beda("PNAMLANG_AKHIR") | beda("KOTA_BARU") | beda("SEGMENT_BARU")
    ids = set(baru["ID_STR_OUTLET"].dropna().astype(str)) | set(lama.loc[ubah, "ID_STR_OUTLET"].dropna().astype(str))
    wakil = df_final[df_final["ID_STR_OUTLET"].astype(str).isin(ids)].drop_duplicates("ID_STR_OUTLET")
    return siapkan_data_it(wakil), siapkan_data_it(pd.concat([lama[ganti], baru]))


def simpan_batch_it(conn, batch_id, data_cust, data_dist):
    """Potret data batch, supaya file IT per batch tetap bisa ditarik walau master berubah kemudian."""
    d = pd.concat([data_cust.assign(jenis="cust"), data_dist.assign(jenis="dist")], ignore_index=True)
    if len(d):
        d.assign(batch_id=int(batch_id)).to_sql("it_batch", conn, if_exists="append", index=False, method="multi", chunksize=500)


def load_batch_it(batch_id):
    """(data mst_cust, data mst_cust_dist, lengkap). lengkap=False: batch disimpan sebelum fitur ini ada,
    sehingga hanya baris baru yang bisa dikenali (dari waktu simpan)."""
    if inspect(engine()).has_table("it_batch"):
        d = pd.read_sql(text("SELECT * FROM it_batch WHERE batch_id = :b"), engine(), params={"b": int(batch_id)})
        if len(d):
            return (d[d["jenis"] == "cust"][KOLOM_IT].reset_index(drop=True),
                    d[d["jenis"] == "dist"][KOLOM_IT].reset_index(drop=True), True)
    d = pd.read_sql(text(
        f"SELECT m.* FROM {TABLE_MASTER} m JOIN riwayat_batch r ON r.id = :b AND m.batch_week = r.batch_week "
        "AND m.created_at BETWEEN r.waktu - interval '10 minutes' AND r.waktu + interval '1 minute'"),
        engine(), params={"b": int(batch_id)})
    d = siapkan_data_it(d)
    return d, d, False


def load_gabungan_it(batch_ids):
    """Gabungan data beberapa proses: (data mst_cust, data mst_cust_dist, daftar id proses yang datanya tidak lengkap).
    Proses terbaru diutamakan bila outlet yang sama muncul lebih dari sekali; ID yang sudah diganti sesudah suatu
    proses (tercatat di riwayat_id) diperbarui ke ID terbaru."""
    ganti = pd.DataFrame()
    if inspect(engine()).has_table("riwayat_id"):
        ganti = pd.read_sql(text("SELECT batch_id, id_lama, id_baru FROM riwayat_id ORDER BY batch_id, id"), engine())
    cust, dist, tak_lengkap = [], [], []
    for b in sorted(batch_ids, reverse=True):
        c, d, lengkap = load_batch_it(b)
        if not lengkap:
            tak_lengkap.append(b)
        if len(ganti):
            for _, g in ganti[ganti["batch_id"] > b].groupby("batch_id"):
                peta = dict(zip(g["id_lama"], g["id_baru"]))
                for x in (c, d):
                    x["ID_STR_OUTLET"] = x["ID_STR_OUTLET"].map(lambda v: peta.get(v, v))
        cust.append(c)
        dist.append(d)
    return pd.concat(cust, ignore_index=True), pd.concat(dist, ignore_index=True), tak_lengkap


def simpan_referensi(tabel, df):
    with engine().begin() as c:
        df.to_sql(tabel, c, if_exists="replace", index=False, method="multi", chunksize=1000)


def load_referensi(tabel):
    if not inspect(engine()).has_table(tabel):
        return None
    return pd.read_sql(text(f"SELECT * FROM {tabel}"), engine())


REFERENSI_IT = (
    ("ref_aam", "Master Nacab AAM", ["KOCAB", "NACAB"], ["NACABDIST", "CABANG_DIST"]),
    ("ref_metd", "Master kocab METD", ["Kode Outlet", "Nomor Cek Outlet", "Kode Cabang Peha"], []),
)


def page_referensi_it(st):
    st.markdown("#### Referensi KOCAB untuk file IT")
    for tabel, judul, wajib, tambahan in REFERENSI_IT:
        ada = load_referensi(tabel)
        st.markdown(f"**{judul}**: " + (f"tersimpan {len(ada):,} baris." if ada is not None else "belum diunggah."))
        f = st.file_uploader(f"File {judul} (.xlsx)", type=["xlsx"], key=f"up_{tabel}")
        if not f:
            continue
        d = pd.read_excel(f, dtype=str)
        d.columns = [str(c).strip() for c in d.columns]
        kurang = [c for c in wajib if c not in d.columns]
        if kurang:
            st.error(f"Kolom tidak ditemukan: {', '.join(kurang)}. Kolom yang ada: {list(d.columns)}")
            continue
        d = d[wajib + [c for c in tambahan if c in d.columns]].dropna(how="all")
        if st.button(f"Simpan {judul} ({len(d):,} baris)", key=f"simpan_{tabel}"):
            simpan_referensi(tabel, d)
            st.success("Tersimpan.")


def tombol_file_it(st, key, sig, ambil, akhiran=""):
    """Tombol 'Siapkan' lalu 'Unduh'. ambil() -> (data mst_cust, data mst_cust_dist). File disusun ulang bila `sig` berubah."""
    aam, metd = load_referensi("ref_aam"), load_referensi("ref_metd")
    belum = [n for n, d in (("AAM", aam), ("METD", metd)) if d is None]
    if belum:
        st.warning(f"Referensi {' dan '.join(belum)} belum diunggah (Update Data Baru > Data pendukung > Referensi KOCAB). "
                   "Baris distributor tersebut akan masuk sheet REVIEW tanpa KOCAB.")
    sig = (sig, tuple(belum))
    if st.button("Siapkan file untuk IT", key=f"{key}_siap"):
        with st.spinner("Menyusun file..."):
            sheets = susun_file_it(*ambil(), aam, metd)
            st.session_state[key] = (sig, nama_file_it(akhiran), file_it_bytes(sheets), sheets["RINGKASAN"])
    siap = st.session_state.get(key)
    if siap and siap[0] == sig:
        st.dataframe(siap[3], hide_index=True)
        st.download_button(f"Unduh {siap[1]}", siap[2], file_name=siap[1], mime=XLSX_MIME, key=f"{key}_dl")


# ==============================================================================
# UI STREAMLIT
# Bagian tampilan. Urutan fungsi: tampil_beranda -> page_update (Tahap 1 & 2) -> page_pedoman, page_wilayah,
# page_inisialisasi (data pendukung) -> page_riwayat (riwayat & unduhan) -> main (menu).
# ==============================================================================
def siapkan_master_std(df):
    """Pastikan master punya KOTA_BARU, SEGMENT_BARU, PNAMLANG_AKHIR (dibuat dari kolom mentah bila belum ada)."""
    d, info = df.copy(), []
    if "KOTA_BARU" not in d.columns:
        d["KOTA_BARU"] = pick(d, "KOTA_CLEAN", "KOTA").apply(clean_viva_dan_daerah)
        info.append("Kolom KOTA_BARU dibuat dari KOTA_CLEAN/KOTA.")
    if "SEGMENT_BARU" not in d.columns:
        d["SEGMENT_BARU"] = pick(d, "SEGMENT_CLEAN", "SEGMENT")
        info.append("Kolom SEGMENT_BARU dibuat dari SEGMENT_CLEAN/SEGMENT.")
    if "PNAMLANG_AKHIR" not in d.columns:
        nm = pick(d, "PNAMLANG_CLEAN", "PNAMLANG")
        d["PNAMLANG_AKHIR"] = [clean_name_and_segment(n, s, k)[0] for n, s, k in zip(nm, d["SEGMENT_BARU"], d["KOTA_BARU"])]
        info.append("Kolom PNAMLANG_AKHIR dibuat dari PNAMLANG_CLEAN/PNAMLANG.")
    return d, info


def page_inisialisasi(st):
    st.subheader("Inisialisasi master (cukup sekali)")
    st.caption("Untuk file besar (86 ribu baris) lebih aman memakai skrip `upload_initial_master.py` dari laptop; "
               "halaman ini disediakan sebagai alternatif.")
    if db_ready():
        n, _ = master_info()
        st.warning(f"Database sudah berisi master ({n:,} baris). Menjalankan ini akan MENGGANTI seluruh master.")
    f_master = st.file_uploader("File master lama (.xlsx)", type=["xlsx"], key="init_master")
    sheet = None
    if f_master:
        dm = f_master.getvalue()
        hm = hashlib.sha256(dm).hexdigest()
        if st.session_state.get("init_hash") != hm:
            st.session_state["init_sheets"] = pd.ExcelFile(io.BytesIO(dm)).sheet_names
            st.session_state["init_hash"] = hm
        daftar = st.session_state["init_sheets"]
        sheet = st.selectbox("Sheet master", daftar, index=daftar.index("Hasil ID") if "Hasil ID" in daftar else 0)
    konfirmasi = st.checkbox("Saya yakin", value=not db_ready())
    if st.button("Simpan ke database", type="primary", disabled=not (f_master and sheet and konfirmasi)):
        with st.spinner("Membaca dan menyimpan ke Neon..."):
            data = f_master.getvalue()
            df = pd.read_excel(io.BytesIO(data), sheet_name=sheet, dtype=str)   # dtype=str: ID/cust_id tidak rusak
            df.columns = [str(c).strip() for c in df.columns]
            if "ID_STR_OUTLET" not in df.columns:
                st.error("Kolom ID_STR_OUTLET tidak ditemukan di sheet ini.")
                return
            df = df.dropna(how="all")
            df["ID_STR_OUTLET"] = df["ID_STR_OUTLET"].str.strip()
            df = df[df["ID_STR_OUTLET"].notna() & (df["ID_STR_OUTLET"] != "")]
            df, info = siapkan_master_std(df)
            simpan_master_awal(df, f_master.name, hashlib.sha256(data).hexdigest(), f"{len(df)} baris")
        for i in info:
            st.caption(i)
        st.success(f"Master tersimpan: {len(df):,} baris. Lanjut ke menu 'Update Data Baru'.")


def master_columns():
    return table_columns()


def _known_dari(df_wil):
    """Peta nama-kota (tanpa spasi/awalan) -> set jenis. Tahan variasi KAB./KABUPATEN/spasi."""
    if df_wil is None:
        return None
    peta = defaultdict(set)
    for c in df_wil.select_dtypes(include="object").columns:
        for x in df_wil[c].dropna():
            j, b = kunci_wilayah(x)
            if b:
                peta[b].add(j)
    return dict(peta) or None


def kota_dikenal(k, known):
    j, b = kunci_wilayah(k)
    if b not in known:
        return False
    js = known[b]
    return j == "" or "" in js or j in js


def _rerun(st):
    """Muat ulang hanya bagian hasil (fragment) bila sedang di dalam fragment; jika tidak, muat ulang penuh."""
    try:
        st.rerun(scope="fragment")
    except TypeError:        # Streamlit lama tanpa parameter scope
        st.rerun()
    except Exception as e:   # bukan di dalam fragment
        if type(e).__name__ == "StreamlitAPIException":
            st.rerun()
        else:
            raise


def cache_db(st):
    """Master, wilayah, dan pedoman dari database disimpan di session_state selama file database belum berubah, supaya tiap
    keputusan tidak membaca ulang 86 ribu baris. 'mdm' menampung indeks cust_id & kunci duplikat yang dipakai run_mdm."""
    n_, last_ = master_info()
    ver = (n_, last_[0] if last_ else 0, len(table_columns()))   # berubah setiap master berubah (jumlah baris / riwayat terakhir)
    c = st.session_state.get("db_cache")
    if not c or c["ver"] != ver:
        wil = load_wilayah()
        c = {"ver": ver, "wil": wil, "pedoman": load_pedoman(), "known": _known_dari(wil), "kec": bangun_indeks_kecamatan(wil),
             "master": load_master(), "mdm": {}, "riw": muat_riwayat_kota()}
        c["cust_kota"] = bangun_cust_kota(c["master"])
        st.session_state["db_cache"] = c
    return c


def _jalankan(st, keputusan, pertahankan=False):
    a = st.session_state["run_args"]
    c = cache_db(st)
    wil, pedoman, known = c["wil"], c["pedoman"], c["known"]
    bersih = a.get("df_bersih")   # isi data diambil dari hasil tahap 1; sheet hanya dipakai untuk validasi nama & kolom
    sheets = {a["sheet_baru"]: bersih.head(1)} if bersih is not None else st.session_state["sh_baru"]
    res = run_mdm(c["master"], sheets, wil, a["timpa"], a["fallback"],
                  a["sheet_baru"], a["sheet_match"], a["cust_cfg"], keputusan, pedoman=pedoman,
                  kota_override=st.session_state.get("kota_override", {}), nama_override=st.session_state.get("nama_override", {}),
                  master_nama_override=st.session_state.get("master_nama_override", {}), cache=c["mdm"],
                  df_bersih=a.get("df_bersih"), ganti_id=bool(st.session_state.get("ganti_id_aktif", False)),
                  segmen_override=st.session_state.get("segmen_override", {}))
    rv = siapkan_rv(res["calon"], res, pedoman, known)
    lama = st.session_state.get("rv")
    if pertahankan and lama is not None and len(rv):  # edit & centang yang sudah dibuat tidak hilang
        pl = lama.drop_duplicates("BARIS_EXCEL").set_index("BARIS_EXCEL")
        ko_, no_ = st.session_state.get("kota_override", {}), st.session_state.get("nama_override", {})
        so_ = st.session_state.get("segmen_override", {})
        for i, b in zip(rv.index, rv["BARIS_EXCEL"]):
            if b in pl.index:
                # baris yang kota/segmen/namanya diubah di tab Penetapan ID Outlet: mengikuti pilihan itu, bukan edit lama di Review
                for c in ("KOTA_BARU", "PNAMLANG_AKHIR", "SEGMENT_BARU", "SETUJU", "BUANG", "GABUNG", "_NAMA_DASAR", "_SUFIKS"):
                    if ((c == "KOTA_BARU" and b in ko_) or (c == "SEGMENT_BARU" and b in so_)
                            or (c == "PNAMLANG_AKHIR" and (b in ko_ or b in no_ or b in so_))):
                        continue
                    rv.at[i, c] = pl.at[b, c]
                if (b in ko_ or b in so_) and b not in no_:   # nama ikut kota/segmen terbaru (termasuk edit di tab Review)
                    rv.at[i, "PNAMLANG_AKHIR"] = bangun_nama(rv.at[i, "_NAMA_DASAR"], rv.at[i, "KOTA_BARU"],
                                                              rv.at[i, "SEGMENT_BARU"], rv.at[i, "_SUFIKS"] if "_SUFIKS" in rv.columns else None)
        rv = beri_id(rv, res["max_seq"], res["prefix_map"], pedoman, known)
    st.session_state.update(res=res, rv=rv, rv_ver=st.session_state.get("rv_ver", 0) + 1,
                            pedoman=pedoman, known=known, keputusan=dict(keputusan))
    if not pertahankan:  # run baru: mulai dari tab Review. Rerun biasa tidak mengubah tab.
        st.session_state["tab_aktif"] = "review"
        st.session_state["draft_cust"] = {}
        st.session_state["draft_kota"] = {}
        st.session_state["draft_nama"] = {}
        st.session_state["kota_override"] = {}
        st.session_state["nama_override"] = {}
        st.session_state["segmen_override"] = {}
        st.session_state["draft_master"] = {}
        st.session_state["master_nama_override"] = {}
    st.session_state.pop("xlsx", None)


def buang_header_ganda_dan_kosong(d):
    """Buang (a) baris yang seluruh selnya kosong dan (b) baris header yang berulang di tengah data
    (baris yang isinya sama dengan nama kolom, mis. DISTRIBUTOR | KOCAB | NACABDIST | ...).
    Kembalikan (df bersih, jumlah baris kosong dibuang, jumlah header ganda dibuang).
    Nomor baris Excel asli dipertahankan lewat kolom BARIS_EXCEL (harus sudah ada sebelum fungsi ini dipanggil)."""
    if d is None or not len(d):
        return d, 0, 0
    teks = d.drop(columns=["BARIS_EXCEL"], errors="ignore").fillna("").astype(str)
    teks = teks.apply(lambda s: s.str.strip())

    # (a) baris kosong: semua sel kosong
    kosong = (teks == "").all(axis=1)

    # (b) header ganda: banyak sel pada baris itu sama dengan nama kolom
    nama_kolom = [re.sub(r"[^A-Z0-9]", "", str(c).upper()) for c in teks.columns if not str(c).startswith("Unnamed")]
    nama_kolom = [c for c in nama_kolom if c]
    batas = max(2, int(np.ceil(len(nama_kolom) * 0.5)))   # minimal separuh kolom cocok
    norm = teks.apply(lambda s: s.str.upper().str.replace(r"[^A-Z0-9]", "", regex=True))
    cocok = norm.isin(nama_kolom).sum(axis=1)
    header = (cocok >= batas) & ~kosong

    bersih = d[~(kosong | header)].reset_index(drop=True)
    return bersih, int(kosong.sum()), int(header.sum())


def gabung_duplikat_persis(d):
    """Baris yang SELURUH isinya sama persis (termasuk CUST_ID) digabung jadi satu (baris pertama dipertahankan).
    Baris dengan CUST_ID + distributor sama tetapi isi kolom lain berbeda TIDAK digabung otomatis; ditandai di kolom _CAT_DUP
    (baris dan kolom yang berbeda) supaya diputuskan manual. Kembalikan (df, jumlah baris digabung)."""
    kc, kd = deteksi_kolom(d, "cust_id"), deteksi_kolom(d, "distributor")
    d = d.copy()
    d["_CAT_DUP"] = ""
    if not kc or not len(d):
        return d, 0
    kolom_cmp = [c for c in d.columns if c not in ("BARIS_EXCEL", "_CAT_DUP")]
    teks = d[kolom_cmp].fillna("").astype(str).apply(lambda s: s.str.strip())
    ada_id = d[kc].map(lambda v: _norm_id(v) is not None)
    dup = teks.duplicated(keep="first") & ada_id
    n_dup = int(dup.sum())
    if n_dup:
        d, teks, ada_id = d[~dup], teks[~dup], ada_id[~dup]
    kunci = pd.Series([f"{_norm_dist(x) if kd else ''}|{_norm_id(c) or ''}" for x, c in
                       zip(d[kd] if kd else [""] * len(d), d[kc])], index=d.index)
    kunci = kunci[ada_id]
    for _, idxs in kunci.groupby(kunci).groups.items():
        idxs = list(idxs)
        if len(idxs) < 2:
            continue
        sub = teks.loc[idxs]
        beda = [c for c in kolom_cmp if sub[c].nunique() > 1]
        for ix in idxs:
            lain = [str(d.at[j, "BARIS_EXCEL"]) for j in idxs if j != ix]
            d.at[ix, "_CAT_DUP"] = (f"CUST_ID kembar dengan baris {', '.join(lain[:4])}" + (" ..." if len(lain) > 4 else "")
                                    + (f"; beda di: {', '.join(map(str, beda[:4]))}" + (" ..." if len(beda) > 4 else "")))
    return d, n_dup


def siapkan_murni(sheets_baru, sheet_baru):
    """Sheet data baru + nomor baris Excel; validasi kolom nama & kota."""
    if sheet_baru not in sheets_baru:
        raise ValueError(f"Sheet data baru '{sheet_baru}' tidak ditemukan. Sheet tersedia: {list(sheets_baru)}")
    d = samakan_nama_kolom(sheets_baru[sheet_baru].copy())   # 'NAMA GROUP CHAIN' -> NAMA_GROUP_CHAIN, dst.
    d["BARIS_EXCEL"] = d.index + 2  # nomor baris Excel ASLI (baris 1 = header); dihitung SEBELUM baris dibuang
    d, n_kosong, n_header = buang_header_ganda_dan_kosong(d)
    d, n_dup = gabung_duplikat_persis(d)
    d.attrs["info_bersih"] = (n_kosong, n_header, n_dup)
    for kolom, kandidat in (("nama", ("PNAMLANG_CLEAN", "PNAMLANG")), ("kota", ("KOTA_CLEAN", "KOTA"))):
        if not any(c in d.columns for c in kandidat):
            raise ValueError(f"Sheet '{sheet_baru}' tidak memiliki kolom {kolom} ({' / '.join(kandidat)}). "
                             f"Kolom yang ada: {list(d.columns)}")
    return d


def opsi_kota_ped(pedoman, tampil_kota, sekarang=""):
    """Daftar pilihan KOTA_BARU dari pedoman, ditambah nilai di luar pedoman yang sedang dipakai."""
    if not pedoman:
        return None
    opsi = sorted(pedoman["wil"].keys())
    tambahan = sorted({str(v) for v in list(tampil_kota) + [sekarang] if _t(v) and str(v) not in opsi})
    return opsi + tambahan


SEGMENT_OPSI = ["APT", "HANDOVER", "INS", "INS.PST", "KFA", "MMR", "PBF", "PKM", "PMI", "POL", "RET", "RS.PEM", "RS.SWA",
                "RS.TNI-POL", "RS.UNIV", "TDR", "TDR.PST", "TOB", "USE", "LAB", "PEHA"]


def opsi_segment(tampil=(), sekarang=""):
    """Pilihan SEGMENT_BARU (dropdown). Nilai di luar daftar yang sedang dipakai ditambahkan di akhir agar tidak hilang."""
    extra = sorted({str(v) for v in list(tampil) + [sekarang] if _t(v) and str(v) not in SEGMENT_OPSI})
    return SEGMENT_OPSI + extra


def col_segment(st, opsi, label="SEGMENT_BARU (pilih)"):
    return st.column_config.SelectboxColumn(label, options=opsi, help="Pilih salah satu segmen.")


def _tt(v):
    s_ = _str_val(v)
    return "" if s_ is None else s_


# Catatan yang hanya berupa pemberitahuan "sudah dibetulkan otomatis dengan bukti kuat" TIDAK ditampilkan di
# kolom CATATAN PEMERIKSAAN, agar pengguna hanya melihat baris yang benar-benar anomali.
# Catatan seperti "diubah otomatis", "salah ketik", "alamat tidak sesuai" tetap tampil karena perlu dicek manual.
CATATAN_INFO_SAJA = ("Kota ditentukan dari", "Segmen kosong, diisi dari CHANNEL OUTLET")


def hanya_anomali(catatan):
    """Buang bagian catatan yang hanya informasi (lihat CATATAN_INFO_SAJA); sisakan yang perlu dicek."""
    if catatan is None or pd.isna(catatan) or not str(catatan):
        return ""
    return " | ".join(x for x in str(catatan).split(" | ") if x and not x.startswith(CATATAN_INFO_SAJA))


def catatan_cleansing(cl, pedoman):
    """CATATAN_CEK tahap 1: masalah pada kota, segmen, dan nama hasil cleansing."""
    seg_map = pedoman["seg"] if pedoman else {}
    wil_map = pedoman["wil"] if pedoman else {}
    out = []
    cat_seg = cl["_CAT_SEG"] if "_CAT_SEG" in cl.columns else [""] * len(cl)
    cat_dup = cl["_CAT_DUP"] if "_CAT_DUP" in cl.columns else [""] * len(cl)
    for k, sg, n, ck, cs, cd in zip(cl["KOTA_BARU"], cl["SEGMENT_BARU"], cl["PNAMLANG_AKHIR"], cl["_CAT_KEC"], cat_seg, cat_dup):
        notes, kk, ss_ = [], _norm_kab(k), _s(sg)
        if pedoman:
            if not ss_:
                notes.append("Segmen kosong")
            elif ss_ not in seg_map:
                notes.append(f"Segmen '{ss_}' tidak ada di pedoman")
            if not kk:
                notes.append("Kota kosong")
            elif kk not in wil_map:
                kand = pedoman.get("by_base", {}).get(kunci_wilayah(kk)[1], [])
                if len(kand) > 1:
                    notes.append(f"pilih salah satu antara {' dan '.join(kand)}")
                else:
                    notes.append(f"Kota '{kk}' belum berupa nama resmi")
        if not _s(n):
            notes.append("Nama kosong")
        if ss_ == "RS.TNI-POL" and not re.search(r",\s*(RSAD|RSAL|RSAU|RSPOL)\s*$", _s(n)):
            notes.append("Segmen RS.TNI-POL: isi suffix RSAD/RSAL/RSAU/RSPOL manual")
        kotor = cek_nama_kotor(n)
        if kotor:
            notes.append("Nama masih kotor: " + "; ".join(kotor))
        for c_ in (hanya_anomali(ck), hanya_anomali(cs), _t(cd)):   # hanya anomali yang ditampilkan
            if c_:
                notes.append(c_)
        out.append(" | ".join(notes))
    return pd.Series(out, index=cl.index, dtype=object)


def tabel_cleansing(cl, kol, pedoman):
    """Tabel tampilan tahap 1 (indeks = indeks cl)."""
    def kolom(k):
        c = kol.get(k)
        return cl[c] if c and c in cl.columns else pd.Series("", index=cl.index)
    cat_ = catatan_cleansing(cl, pedoman)
    t = pd.DataFrame({
        "CATATAN_CEK": cat_,
        "CATATAN_PERUBAHAN": cl["_CAT_OTO"] if "_CAT_OTO" in cl.columns else "",   # keyakinan tinggi: info saja, bukan peringatan
        "PNAMLANG_ASAL": cl["PNAMLANG_ASAL"],
        "PNAMLANG_AKHIR": cl["PNAMLANG_AKHIR"],
        "ALAMAT": kolom("alamat"),
        "KOTA_ASAL": cl["KOTA_ASAL"],
        "KOTA_BARU": cl["KOTA_BARU"],
        "SEGMENT_BARU": cl["SEGMENT_BARU"],
        "CHANNEL_OUTLET": kolom("channel"),   # acuan pengisian/pengecekan segmen; hanya tampil di tahap 1
        "DISTRIBUTOR": kolom("distributor"),
        "CUST_ID": kolom("cust_id"),
    }, index=cl.index)
    for c in t.columns:
        t[c] = t[c].map(_tt).astype(object)
    return t


def terapkan_edit_cleansing(cl, ed):
    """Terapkan edit KOTA_BARU / SEGMENT_BARU / PNAMLANG_AKHIR; nama akhir ikut kota & segmen bila nama tidak diedit langsung."""
    d = cl.copy()
    if "_CAT_SEG" not in d.columns:
        d["_CAT_SEG"] = ""
    for c in ("KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "_CAT_KEC", "_CAT_SEG"):
        d[c] = d[c].astype(object)
    for i in ed.index:
        k_old, s_old, n_old = _s(d.at[i, "KOTA_BARU"]), _s(d.at[i, "SEGMENT_BARU"]), _t(d.at[i, "PNAMLANG_AKHIR"])
        k_new, s_new, n_new = _s(ed.at[i, "KOTA_BARU"]), _s(ed.at[i, "SEGMENT_BARU"]), _t(ed.at[i, "PNAMLANG_AKHIR"])
        if (k_new, s_new, n_new) == (k_old, s_old, n_old):
            continue
        if k_new != k_old:
            d.at[i, "_CAT_KEC"] = ""
            if "_CAT_OTO" in d.columns:
                d.at[i, "_CAT_OTO"] = ""   # kota sudah diputuskan manual; info perubahan otomatis tidak relevan lagi
        if s_new != s_old:
            d.at[i, "_CAT_SEG"] = ""   # segmen sudah diputuskan manual; catatan channel tidak relevan lagi
        d.at[i, "KOTA_BARU"] = k_new or None
        d.at[i, "SEGMENT_BARU"] = s_new or None
        if n_new != n_old:
            d.at[i, "PNAMLANG_AKHIR"] = n_new
            sinkron_dasar_dari_nama(d, i)   # akhiran hasil edit (mis. ', PT') terbawa saat kota/segmen diubah lagi
        else:
            d.at[i, "PNAMLANG_AKHIR"] = bangun_nama(d.at[i, "_NAMA_DASAR"], k_new or None, s_new or None, d.at[i, "_SUFIKS"])
    return d


def cl_base_val(df, i, kol):
    return df.at[i, kol]


# ------------------------------------------------------------------------------
# TAHAP 1 DIBAGI PER KELOMPOK (container). Setiap baris masuk ke SATU kelompok sesuai jenis masalah utamanya
# (lihat KATEGORI_MASALAH), ditambah dua kelompok informasi: perubahan kota otomatis berbukti kuat, dan data bersih.
# Tiap kelompok punya penjelasan/peringatan sendiri supaya pengguna tahu apa yang harus dilakukan di kelompok itu.
# ------------------------------------------------------------------------------
GRUP_OTO = "Kota diubah otomatis (bukti kuat, info saja)"
GRUP_BERSIH = "Data bersih (tanpa catatan)"
GRUP_URUT = list(dict.fromkeys([lab for _, lab, _ in KATEGORI_MASALAH] + ["Catatan lain", GRUP_OTO, GRUP_BERSIH]))
LEVEL_GRUP = {**{lab: sk for sk, lab, _ in KATEGORI_MASALAH}, "Catatan lain": 1, GRUP_OTO: 0, GRUP_BERSIH: 0}
IKON_LEVEL = {3: "🔴", 2: "🟠", 1: "🟡", 0: "🟢"}


def ikon_grup(label):
    """Ikon kelompok: merah/oranye/kuning menurut level; biru = kota diubah otomatis (info); hijau = bersih."""
    return "🔵" if label == GRUP_OTO else IKON_LEVEL[LEVEL_GRUP.get(label, 1)]
PETUNJUK_GRUP = {
    "Kota diubah otomatis": "Sistem mengganti kota dengan satu bukti (mis. alamat menyebut kota lain); catatan menunjukkan kota asal dan kota baru. "
                            "Pastikan kota barunya benar; bila salah, pilih kota yang benar di kolom KOTA_BARU.",
    "Riwayat koreksi kota": "Kota asal ini sudah beberapa kali Anda koreksi ke kota lain pada batch sebelumnya (catatan menunjukkan tujuannya). "
                            "Cek apakah koreksi yang sama berlaku. Koreksi yang baru 1x tidak ditandai.",
    "Kota diduga salah ketik": "Nama kota mirip dengan satu kota resmi, sehingga diperbaiki otomatis. Cek bahwa perbaikannya tepat.",
    "Alamat tidak sesuai kota": "Kecamatan atau kota di alamat tidak cocok dengan kota yang tertulis, tetapi sistem belum cukup yakin untuk mengubahnya. "
                                "Periksa alamat lalu pilih KOTA_BARU yang benar.",
    "CUST_ID sudah ada di master dengan kota lain": "CUST_ID ini sudah tercatat di master dengan kota berbeda. Pastikan outlet yang sama atau perbaiki kotanya.",
    "Kota harus dipilih manual": "Sistem tidak bisa menentukan kota (ada beberapa kemungkinan). Pilih KOTA_BARU dari daftar.",
    "Segmen tidak sesuai CHANNEL OUTLET": "Segmen di data berbeda dengan hasil konversi CHANNEL OUTLET (lihat kolom CHANNEL_OUTLET). Pilih SEGMENT_BARU yang benar.",
    "Nama kosong": "Nama outlet kosong. Isi PNAMLANG_AKHIR secara manual.",
    "Nama masih kotor": "Nama masih memuat tanda atau kata yang tidak lazim. Rapikan PNAMLANG_AKHIR (pola: NAMA (KOTA), SEGMEN).",
    "Segmen kosong / tidak ada di pedoman": "Segmen kosong atau tidak dikenal pedoman, sehingga ID belum bisa dibuat. Pilih SEGMENT_BARU.",
    "Kota ditentukan dari alamat": "Kota ditentukan dari teks alamat. Cukup dicek sekilas.",
    "Kota kosong / bukan nama resmi pedoman": "Kota kosong atau belum berupa nama resmi di pedoman. Pilih KOTA_BARU dari daftar.",
    "Catatan lain": "Catatan lain yang perlu dibaca. Lihat kolom CATATAN PEMERIKSAAN.",
    GRUP_OTO: "Kota di baris-baris ini sudah diganti otomatis dengan dua bukti yang saling menguatkan (mis. kecamatan di alamat dan data master). "
              "Tidak perlu diperiksa; kolom CATATAN PERUBAHAN menjelaskan alasannya. Bila ada yang keliru, ubah KOTA_BARU.",
    "CUST_ID kembar di file (isi berbeda)": "CUST_ID (dan distributor) yang sama muncul lebih dari sekali di file dengan isi kolom yang berbeda "
                                            "(baris dan kolom yang beda disebut di catatan). Baris yang persis sama sudah digabung otomatis. "
                                            "Tentukan mana yang benar; baris yang tidak dipakai bisa diputuskan HAPUS di Tahap 2.",
    GRUP_BERSIH: "Tidak ada catatan. Tidak perlu diperiksa.",
}


def grup_cleansing(catatan, oto):
    """Nama kelompok sebuah baris Tahap 1: jenis masalah utamanya; bila tanpa catatan -> kota otomatis (info) atau bersih."""
    if _t(catatan):
        return kategori_masalah(catatan)[2]
    return GRUP_OTO if _t(oto) else GRUP_BERSIH


def ringkas_nama_kotor(nama_list):
    """Ringkasan masalah nama yang masih kotor, mis. 'ada tanda - (2), belum ada , SEGMENT di akhir (1)'. Kosong bila bersih semua."""
    from collections import Counter
    hitung, n_baris = Counter(), 0
    for n in nama_list:
        m = cek_nama_kotor(n)
        if m:
            n_baris += 1
            hitung.update(m)
    return n_baris, ", ".join(f"{k} ({v})" for k, v in hitung.most_common(4))


def tampil_cleansing(st):
    """Tahap 1: hasil cleansing kota + PNAMLANG untuk diperiksa/diedit sebelum dicocokkan dengan master."""
    ss = st.session_state
    cl = ss.get("cl")
    if cl is None:
        return
    pedoman, kol = ss.get("pedoman"), ss.get("kol_cl", {})
    st.divider()
    st.subheader("Tahap 1: Hasil Cleansing")
    st.write(f"File: **{ss['nama_file']}** ({len(cl):,} baris)")
    nk_, nh_, nd_ = (tuple(ss.get("info_bersih", (0, 0, 0))) + (0, 0, 0))[:3]
    if nk_ or nh_ or nd_:
        st.info(f"Dibersihkan otomatis sebelum cleansing: {nh_:,} baris header ganda dan {nk_:,} baris kosong dibuang; "
                f"{nd_:,} baris yang persis sama (termasuk CUST_ID) digabung jadi satu.")
    if not pedoman:
        st.warning("Pedoman ID belum diunggah (buka Update Data Baru > Data pendukung > Pedoman penamaan ID). Kota dan segmen tidak dapat divalidasi.")
    t_full = tabel_cleansing(cl, kol, pedoman)
    grup_full = pd.Series([grup_cleansing(c, o) for c, o in zip(t_full["CATATAN_CEK"], t_full["CATATAN_PERUBAHAN"])],
                          index=t_full.index, dtype=object)
    n_cek = int((t_full["CATATAN_CEK"] != "").sum())
    st.write(f"Baris yang perlu diperiksa: **{n_cek:,}** dari {len(t_full):,}")

    # Ringkasan jumlah per kelompok + total nama yang masih kotor (rincian ada di tiap kelompok)
    hit = grup_full.value_counts()
    ring = pd.DataFrame([{"Kelompok": f"{ikon_grup(g)} {g}", "Jumlah baris": int(hit[g])}
                         for g in GRUP_URUT if g in hit.index])
    if len(ring):
        st.dataframe(ring, hide_index=True, width="stretch")
    n_kt, rinci_kt = ringkas_nama_kotor(cl["PNAMLANG_AKHIR"])
    if n_kt:
        st.warning(f"{n_kt} nama outlet masih kotor ({rinci_kt}). Peringatan dan rinciannya ada di kelompok masing-masing di bawah.")

    hanya = st.checkbox("Sembunyikan kelompok yang tidak perlu diperiksa (kota diubah otomatis berbukti kuat dan data bersih)",
                        value=False, key="hanya_cl")
    # Tabel dibekukan (snapshot) selama filter/file tidak berubah. Data yang diberikan ke editor tidak ikut berubah saat user
    # mengedit, sehingga tabel tidak di-reset dan posisi scroll tetap. Hasil edit dihitung dari snapshot + perubahan user.
    kunci_snap = (ss.get("cl_run", 0), bool(hanya))
    if ss.get("cl_snap_key") != kunci_snap:
        t0 = t_full[~grup_full.isin([GRUP_OTO, GRUP_BERSIH])] if hanya else t_full
        t0 = t0.copy()
        t0["KOTA_BARU"] = t0["KOTA_BARU"].map(lambda v: v if _t(v) else None).astype(object)
        t0["SEGMENT_BARU"] = t0["SEGMENT_BARU"].map(lambda v: v if _t(v) else None).astype(object)
        t0.insert(0, "NO.", [int(i_) + 1 for i_ in t0.index])
        t0.insert(1, "PRIORITAS", t0["CATATAN_CEK"].map(lambda c: LABEL_PRIORITAS[level_prioritas(c)]))
        ss.update(cl_snap=t0, cl_grp=grup_full.loc[t0.index], cl_snap_base=cl, cl_snap_key=kunci_snap)
    t0, cl_base, grup = ss["cl_snap"], ss["cl_snap_base"], ss["cl_grp"]
    if len(t0) == 0:
        st.info("Tidak ada baris untuk ditampilkan.")
    else:
        opsi_k = opsi_kota_ped(pedoman, t0["KOTA_BARU"].dropna())
        if opsi_k:
            col_kota = st.column_config.SelectboxColumn(
                "KOTA_BARU (pilih)", options=opsi_k,
                help="Pilihan berasal dari file pedoman. Nilai di luar pedoman ditampilkan di akhir daftar.")
        else:
            col_kota = st.column_config.TextColumn("KOTA_BARU (edit)")
        cfg = {
            "NO.": kolom_no(st),
            "PRIORITAS": st.column_config.TextColumn("PRIORITAS", help="Urutan yang perlu dibenarkan lebih dulu: Utama > Penting > Cek."),
            "CATATAN_CEK": st.column_config.TextColumn("CATATAN PEMERIKSAAN"),
            "CATATAN_PERUBAHAN": st.column_config.TextColumn(
                "CATATAN PERUBAHAN", help="Alasan kota diubah otomatis (bukti kuat). Informasi saja, tidak perlu diperiksa."),
            "PNAMLANG_AKHIR": st.column_config.TextColumn("PNAMLANG_AKHIR (edit)"),
            "KOTA_BARU": col_kota,
            "SEGMENT_BARU": col_segment(st, opsi_segment(t0["SEGMENT_BARU"].dropna())),
        }
        edit = ["KOTA_BARU", "PNAMLANG_AKHIR", "SEGMENT_BARU"]
        st.caption("Ikon kelompok: 🔴 Utama · 🟠 Penting · 🟡 Cek · 🔵/🟢 tidak perlu diperiksa. "
                   "Kelompok diurutkan dari yang paling perlu dibenarkan lebih dulu.")
        eds, tampil = [], []
        for n_g, label in enumerate(GRUP_URUT):
            sub = t0[grup == label]
            if sub.empty:
                continue
            level = LEVEL_GRUP.get(label, 1)
            with st.expander(f"{ikon_grup(label)} {label} ({len(sub):,})", expanded=level >= 1):
                st.caption(PETUNJUK_GRUP.get(label, ""))
                # kolom catatan hanya yang relevan per kelompok: CATATAN PERUBAHAN hanya di kelompok kota diubah otomatis (bukti kuat)
                buang_kol = ["CATATAN_PERUBAHAN"] if label != GRUP_OTO else ["CATATAN_CEK"]
                if label == GRUP_BERSIH:
                    buang_kol = ["CATATAN_PERUBAHAN", "CATATAN_CEK"]
                sub = sub.drop(columns=[c for c in buang_kol if c in sub.columns])
                # peringatan nama kotor khusus untuk kelompok ini (bukan satu peringatan global)
                n_kg, rinci_g = ringkas_nama_kotor(sub["PNAMLANG_AKHIR"])
                if n_kg and label != GRUP_BERSIH:
                    st.warning(f"{n_kg} dari {len(sub)} baris di kelompok ini namanya masih kotor: {rinci_g}.")
                if label == GRUP_BERSIH and not st.checkbox(f"Tampilkan {len(sub):,} baris bersih", key=f"tampil_bersih_{kunci_snap}"):
                    continue
                argumen = dict(key=f"cl_{kunci_snap}_{n_g}", hide_index=True, width="stretch",
                               disabled=[c for c in sub.columns if c not in edit], column_config=cfg)
                ed_g = st.data_editor(sub, **argumen)   # baris tabel tidak diwarnai; prioritas ditandai ikon kelompok & kolom PRIORITAS
                eds.append(ed_g)
                tampil.append(sub)
        # edit user -> data aktif (tanpa memuat ulang tabel, agar posisi scroll tidak kembali ke atas)
        if eds:
            ed, t_tampil = pd.concat(eds), pd.concat(tampil)
            ss["cl"] = terapkan_edit_cleansing(cl_base, ed) if not ed[edit].fillna("").astype(str).equals(
                t_tampil[edit].fillna("").astype(str)) else cl_base
            cl = ss["cl"]
            diubah = [i_ for i_ in t_tampil.index
                      if (_s(cl.at[i_, "KOTA_BARU"]), _s(cl.at[i_, "SEGMENT_BARU"]), _t(cl.at[i_, "PNAMLANG_AKHIR"]))
                      != (_s(cl_base_val(cl_base, i_, "KOTA_BARU")), _s(cl_base_val(cl_base, i_, "SEGMENT_BARU")),
                          _t(cl_base_val(cl_base, i_, "PNAMLANG_AKHIR")))]
            if diubah:
                with st.expander(f"Pratinjau {len(diubah)} baris yang Anda ubah (PNAMLANG_AKHIR mengikuti kota/segmen)"):
                    prev = tabel_cleansing(cl, kol, pedoman).loc[diubah, ["PNAMLANG_AKHIR", "KOTA_BARU", "SEGMENT_BARU", "CATATAN_CEK"]]
                    prev.insert(0, "NO.", [int(i_) + 1 for i_ in prev.index])
                    st.dataframe(prev, hide_index=True, width="stretch")
    st.divider()
    if st.button("Lanjut: Cocokkan dengan Master", type="primary", key="lanjut_master"):
        try:
            with st.spinner("Mencocokkan dengan data master..."):
                try:   # Lapis 5: koreksi manual kota disimpan sebagai riwayat untuk batch berikutnya
                    if simpan_koreksi_kota(ss["cl"], ss.get("nama_file", "")):
                        (ss.get("db_cache") or {})["riw"] = muat_riwayat_kota()
                except Exception:
                    pass
                ss["run_args"]["df_bersih"] = ss["cl"]
                _jalankan(st, {})
                ss["tahap"] = 2
        except Exception as e:
            st.error(f"Gagal: {e}")
            return
        _rerun(st)


def cocokkan_kolom(kolom_baru, jenis, kol_master):
    """Cocokkan kolom data baru dengan kolom master untuk `jenis` (cust_id/alamat/distributor) secara otomatis.
    Kembalikan (nama kolom di data baru atau None, pesan kesalahan atau '')."""
    from difflib import get_close_matches
    norm = lambda v: re.sub(r"[^A-Z0-9]", "", str(v).upper())
    dn = {norm(c): c for c in kolom_baru}
    if kol_master is None:
        ada = next((dn[k] for k in KANDIDAT_KOLOM[jenis] if k in dn), None)
        return ada, f"Kolom {jenis} tidak ditemukan pada data master."
    if norm(kol_master) in dn:
        return dn[norm(kol_master)], ""
    ada = next((dn[k] for k in KANDIDAT_KOLOM[jenis] if k in dn), None)
    if ada is None:
        mirip = get_close_matches(norm(kol_master), list(dn), n=1, cutoff=0.7)
        ada = dn[mirip[0]] if mirip else None
    if ada is None:
        return None, (f"Kolom {jenis} tidak ditemukan pada data baru (data master: '{kol_master}'). "
                      f"Pencocokan yang memerlukan kolom ini dilewati.")
    return ada, (f"Kolom {jenis} berbeda: data baru '{ada}', data master '{kol_master}'. "
                 f"Pastikan kedua kolom memuat data yang sama.")


def tampil_beranda(st):
    """Halaman awal yang ringkas: penjelasan singkat + data pendukung (dibuka hanya bila dibutuhkan)."""
    st.subheader("Update Data Baru")
    st.write("Aplikasi ini merapikan data outlet baru, lalu memasukkannya ke data master dengan aman.")
    with st.expander("Cara memakai (4 langkah)"):
        st.markdown(
            "1. **Unggah** file Excel data outlet baru, atau ketik langsung lewat **Input manual** (untuk 1-2 outlet).\n"
            "2. **Tahap 1 - Periksa kerapian**: nama, kota, dan segmen dirapikan otomatis. Cek hanya baris yang diberi catatan.\n"
            "3. **Tahap 2 - Cocokkan dengan master**: putuskan outlet yang ternyata sudah ada (ID baru / gabung / hapus).\n"
            "4. **Simpan** ke master. Hasilnya bisa dilihat di menu *Riwayat & Unduh*.")
    with st.expander("Data pendukung (jarang diubah)"):
        st.caption("Dibuka hanya bila Anda perlu menyiapkan atau mengubah data acuan.")
        pilih = st.radio("Pilih salah satu", ["Pedoman penamaan ID", "Daftar wilayah", "Referensi KOCAB (file IT)", "Master awal (isi pertama kali)"],
                         index=None, horizontal=True, key="pendukung_pilih")
        if pilih == "Pedoman penamaan ID":
            page_pedoman(st)
        elif pilih == "Daftar wilayah":
            page_wilayah(st)
        elif pilih == "Referensi KOCAB (file IT)":
            page_referensi_it(st)
        elif pilih == "Master awal (isi pertama kali)":
            page_inisialisasi(st)


CARA_UPLOAD = "Upload file Excel"
CARA_MANUAL = "Input manual (outlet baru SFA)"
SHEET_MANUAL = "Input_Manual"


def _cfg_cust(st, kolom_baru):
    """Konfigurasi pencocokan CUST_ID; pencocokan kolom otomatis, notifikasi hanya bila nama kolom berbeda."""
    kol_m = master_columns()
    kb_map, km_map = {}, {}
    for jenis in ("cust_id", "alamat", "distributor"):
        km_map[jenis] = deteksi_kolom(pd.DataFrame(columns=kol_m), jenis)
        kb_map[jenis], pesan = cocokkan_kolom(kolom_baru, jenis, km_map[jenis])
        if pesan:
            st.error(pesan)
    return {
        "kol_baru": kb_map, "kol_master": km_map,
        "ambang_nama": 0.80, "ambang_alamat": 0.70, "lingkup_distributor": True, "min_tail": 3,
        "distributor_khusus": ["KFTD", "AAM"],
    }


def _proses_cleansing(st, sh_baru, sheet_baru, cust_cfg, h, nama_file, last):
    """Jalankan cleansing tahap 1 (dipakai oleh upload file maupun input manual). True bila berhasil."""
    timpa, fallback = False, ""
    try:
        with st.spinner("Memproses cleansing..."):
            ss = st.session_state
            ss.pop("draft_info", None)
            ss.pop("draft_dihapus", None)
            c = cache_db(st)
            murni = siapkan_murni(sh_baru, sheet_baru)
            ss["info_bersih"] = murni.attrs.get("info_bersih", (0, 0, 0))
            kb = (cust_cfg or {}).get("kol_baru") or {}
            cl = clean_dataframe_baru(murni, c["pedoman"], c["kec"], kb.get("alamat"), c.get("riw"), c.get("cust_kota"))
            kol_cl = {k: (kb.get(k) or deteksi_kolom(cl, k)) for k in ("alamat", "distributor", "cust_id", "channel")}
            try:   # jumlah baris yang cust_id / tail-nya sudah ada di master (diputuskan di tahap 2)
                n_cust = len(cocokkan_cust(cl, c["master"], cust_cfg, {}, cache=c["mdm"])["semua"]) if cust_cfg else 0
            except Exception:
                n_cust = 0
            ss["run_args"] = dict(timpa=timpa, fallback=fallback, sheet_baru=sheet_baru,
                                  sheet_match=None, cust_cfg=cust_cfg)
            ss.pop("ganti_id", None)
            ss.update(ganti_id_aktif=True)   # PERBARUI NAMA MASTER: ID_STR_OUTLET master mengikuti segmen/kota terbaru
            ss.update(cl=cl, cl_ver=0, cl_run=ss.get("cl_run", 0) + 1, kol_cl=kol_cl, n_cust_cocok=n_cust, kec_ada=bool(c["kec"]), tahap=1, res=None, rv=None,
                      pedoman=c["pedoman"], known=c["known"], fname=nama_file_master(),
                      base_ver=last[0] if last else 0, hash=h, nama_file=nama_file, saved=False,
                      batch_week=minggu_default(), sama_pilih=None, cust_pilih=None)
            ss.pop("xlsx", None)
        return True
    except Exception as e:
        st.error(f"Gagal: {e}")
        return False


def _input_upload(st, last):
    f_baru = st.file_uploader("Upload data baru (.xlsx)", type=["xlsx"])
    if not f_baru:
        return
    data = f_baru.getvalue()
    h = hashlib.sha256(data).hexdigest()
    if st.session_state.get("sh_hash") != h:
        st.session_state["sh_baru"] = pd.read_excel(io.BytesIO(data), sheet_name=None)
        st.session_state["sh_hash"] = h
    sh_baru = st.session_state["sh_baru"]
    daftar = list(sh_baru)
    st.caption("Sheet di file: " + ", ".join(f"{k} ({len(v):,} baris)" for k, v in sh_baru.items()))
    sheet_baru = st.selectbox(
        "Pilih sheet data baru", daftar, index=daftar.index("Data_Baru") if "Data_Baru" in daftar else 0)
    cust_cfg = _cfg_cust(st, sh_baru[sheet_baru].columns)
    if st.button("Jalankan Cleansing Data", type="primary"):
        _proses_cleansing(st, sh_baru, sheet_baru, cust_cfg, h, f_baru.name, last)


def kolom_input_manual(kol_master):
    """Kolom tabel input manual. Nama kolom mengikuti master bila ada, supaya tersimpan ke kolom yang benar."""
    acuan = pd.DataFrame(columns=list(kol_master))
    kol = {j: deteksi_kolom(acuan, j) or baku for j, baku in
           (("distributor", "DISTRIBUTOR"), ("cust_id", "CUST_ID"), ("alamat", "ALAMAT"), ("channel", "CHANNEL_OUTLET"))}
    daftar = [kol["distributor"], "KOCAB", "NACABDIST", "CABANG_DIST", kol["cust_id"], "PNAMLANG", kol["alamat"],
              "KOTA", "SEGMENT", kol["channel"]]
    daftar += [c for c in ALIAS_KOLOM_BARU.values() if c in kol_master]
    return daftar, kol


def rapikan_input_manual(df, kol_distributor):
    """Buang spasi berlebih, kosongkan sel tanpa isi, buang baris yang kosong seluruhnya."""
    d = df.copy()
    for c in d.columns:
        d[c] = pd.Series([_t(v).strip() or np.nan for v in d[c]], index=d.index, dtype=object)
    d = d.dropna(how="all").reset_index(drop=True)
    d[kol_distributor] = d[kol_distributor].map(lambda v: v.upper() if isinstance(v, str) else v)
    return d


def _input_manual(st, last):
    """Ketik langsung 1-2 outlet baru tanpa membuat file Excel. Alur selanjutnya sama dengan upload file."""
    ss = st.session_state
    kolom, kol = kolom_input_manual(master_columns())
    ver = ss.setdefault("manual_ver", 0)
    st.caption("Satu baris = satu outlet. Wajib: **PNAMLANG**, **ALAMAT**, **KOTA**, dan **SEGMENT**. Isi juga DISTRIBUTOR dan CUST_ID "
               "agar outlet bisa dicocokkan dengan master. Tambah baris lewat baris kosong / tombol **+** di tabel.")
    cfg = {c: st.column_config.TextColumn(c) for c in kolom}
    cfg["PNAMLANG"] = st.column_config.TextColumn("PNAMLANG (nama outlet) *", width="medium")
    cfg["KOTA"] = st.column_config.TextColumn("KOTA *")
    cfg[kol["alamat"]] = st.column_config.TextColumn(f"{kol['alamat']} *", width="large")
    cfg["SEGMENT"] = st.column_config.SelectboxColumn("SEGMENT *", options=SEGMENT_OPSI)
    kosong = pd.DataFrame({c: pd.Series([None], dtype=object) for c in kolom})
    # form: mengetik di tabel tidak memuat ulang halaman, dan sel terakhir ikut terbaca saat tombol ditekan
    with st.form("form_manual", border=False):
        isi = st.data_editor(kosong, num_rows="dynamic", hide_index=True, width="stretch",
                             column_config=cfg, key=f"manual_{ver}")
        c1, c2 = st.columns([3, 1])
        jalankan = c1.form_submit_button("Jalankan Cleansing Data", type="primary")
        hapus = c2.form_submit_button("Kosongkan tabel")
    if hapus:
        ss["manual_ver"] = ver + 1
        _rerun(st)
    if not jalankan:
        return
    d = rapikan_input_manual(isi, kol["distributor"])
    if not len(d):
        st.error("Tabel masih kosong. Isi minimal satu outlet.")
        return
    wajib = ("PNAMLANG", kol["alamat"], "KOTA", "SEGMENT")
    kurang = [f"baris {i + 1}: {', '.join(k for k in wajib if pd.isna(d.at[i, k]))}"
              for i in d.index if any(pd.isna(d.at[i, k]) for k in wajib)]
    if kurang:
        st.error("Kolom wajib belum diisi (" + "; ".join(kurang) + ").")
        return
    sh_baru = {SHEET_MANUAL: d}
    h = hashlib.sha256(d.to_csv(index=False).encode()).hexdigest()
    cust_cfg = _cfg_cust(st, d.columns)
    _proses_cleansing(st, sh_baru, SHEET_MANUAL, cust_cfg, h, f"Input manual {now_wib():%Y-%m-%d %H:%M}", last)


def page_update(st):
    """Menu 1: beranda + alur Update Data Baru (unggah / input manual -> Tahap 1 -> Tahap 2 -> simpan)."""
    tampil_beranda(st)
    st.divider()
    if st.session_state.get("draft_info"):
        st.info(st.session_state["draft_info"])
    if not db_ready():
        st.warning("Master belum ada di database. Buka 'Data pendukung > Master awal' di halaman ini terlebih dahulu.")
        return
    n, last = master_info()
    c1, c2, c3 = st.columns(3)
    c1.metric("Baris master", f"{n:,}")
    c2.metric("Update terakhir", last[1][:16] if last else "-")
    c3.metric("Versi", last[0] if last else 0)
    if load_pedoman() is None:
        st.warning("Pedoman ID belum diunggah (buka Update Data Baru > Data pendukung > Pedoman penamaan ID). Tanpa pedoman, kota/segmen baru tidak bisa diberi ID.")

    cara = st.radio("Cara memasukkan data", [CARA_UPLOAD, CARA_MANUAL], horizontal=True, key="cara_input")
    if cara == CARA_MANUAL:
        _input_manual(st, last)
    else:
        _input_upload(st, last)

    def _isi():
        tahap = st.session_state.get("tahap")
        if tahap == 2:
            tampil_hasil_update(st)
        elif tahap == 1:
            tampil_cleansing(st)
        draft_catat(st)

    _fragment(st, _isi)


def _fragment(st, fn):
    """Jalankan fn sebagai fragment Streamlit: edit tabel/pilihan di dalamnya hanya memuat ulang bagian ini, bukan seluruh halaman
    (uploader, pengaturan, dan query database di atasnya tidak ikut dijalankan lagi). Streamlit lama tanpa fragment: berjalan biasa."""
    frag = getattr(st, "fragment", None) or getattr(st, "experimental_fragment", None)
    (frag(fn) if frag else fn)()


WARNA_TAB = {"review": "blue", "sama": "orange", "cust": "green", "log": "violet", "master": "gray"}

PETUNJUK_REVIEW = """**1. Periksa dan edit data**
- Kolom **KOTA_BARU**, **SEGMENT_BARU**, dan **PNAMLANG_AKHIR** dapat diedit langsung pada tabel.
- Perubahan pada **KOTA_BARU** atau **SEGMENT_BARU** akan otomatis menyesuaikan **PNAMLANG_AKHIR** dan ID outlet.

**2. Tentukan keputusan untuk setiap baris**
- **SETUJU:** pilih setelah data diperiksa dan dinyatakan benar, termasuk baris yang memiliki catatan pemeriksaan (**CATATAN PEMERIKSAAN**).
- **HAPUS:** pilih jika data merupakan duplikat yang tidak perlu dibuatkan ID outlet baru.
- Pastikan seluruh catatan pemeriksaan, termasuk nama outlet yang masih belum bersih, telah ditinjau sebelum menentukan keputusan.

**3. Periksa data yang sudah ada di master**

Data dengan nama outlet, kota, dan segmen yang sama dengan data master tersedia pada tab **Outlet yang Sudah Terdaftar di Master**. Periksa tab tersebut untuk memastikan apakah data merupakan outlet yang sudah terdaftar."""

PETUNJUK_SAMA = """Data pada tab ini memiliki nama outlet, kota, dan segmen yang sama dengan outlet yang sudah terdaftar di master, tetapi **CUST_ID-nya berbeda** dari yang ada di master. Alamat bisa mirip atau berbeda (lihat kolom skor/alamat). Setiap baris wajib diputuskan.

1. Centang **DETAIL** pada baris data untuk membandingkannya dengan data outlet yang sudah terdaftar di master.
2. Tentukan keputusan berdasarkan hasil pemeriksaan:
   * **ID BARU**: jika data tersebut merupakan outlet yang berbeda. Sistem membuat ID_STR_OUTLET baru.
   * **GABUNG KE MASTER**: jika data tersebut merupakan outlet yang sama. Tidak dibuat ID baru dan tidak ada outlet baru; data ditambahkan sebagai baris (row) baru pada master dengan ID_STR_OUTLET outlet yang sudah ada, sehingga CUST_ID baru (distributor/cabang lain) tercatat di bawah outlet tersebut. Nama, kota, dan segmen mengikuti outlet master.
   * **HAPUS**: jika data tidak dipakai.
3. Tombol **Gabung ke master semua** menerapkan GABUNG KE MASTER sekaligus ke seluruh baris di tab ini yang belum diputuskan (centang **Termasuk baris yang sudah diputuskan ID BARU** untuk menimpa keputusan ID BARU juga). Baris yang sudah HAPUS tidak ikut. Gunakan hanya setelah yakin semua baris di tab ini memang outlet yang sama; **Batalkan gabung semua** mengembalikannya ke belum diputuskan.
4. Pilih **Tampilkan hanya data yang belum diputuskan** untuk memfilter baris yang masih memerlukan keputusan."""

PETUNJUK_CUST = """**Keterangan warna**
- 🟦 **Data Baru**: data outlet yang sedang diproses.
- 🟧 **Data Master**: data outlet yang sudah terdaftar.

**Kolom yang dapat diedit**
- **KEPUTUSAN**: tentukan tindakan untuk setiap data.
- **PNAMLANG_BARU**: ubah nama outlet jika diperlukan.
- **KOTA_BARU**: perbaiki kota outlet jika diperlukan.
- **SEGMENT_BARU**: perbaiki segmen outlet jika diperlukan (mis. outlet naik dari klinik ke RS). **PNAMLANG_BARU** otomatis mengikuti segmen dan kota yang dipilih, kecuali nama diedit langsung.
- **PNAMLANG_MASTER**: ubah nama outlet pada data master jika diperlukan.

**Pilihan keputusan**
- **ID BARU**: digunakan jika data merupakan outlet yang berbeda. Sistem akan membuat ID outlet baru.
- **GABUNG ROW**: digunakan jika data merupakan outlet yang sama, tetapi perlu dicatat sebagai baris baru pada master. ID outlet yang sudah ada tetap digunakan.
- **PERBARUI NAMA MASTER**: digunakan untuk memperbarui nama outlet pada master. Perubahan nama akan diterapkan pada seluruh baris yang memiliki ID outlet yang sama. Jika segmen atau kota berubah dan opsi ganti ID aktif, ID_STR_OUTLET master ikut diganti mengikuti segmen/kota terbaru dan hasilnya tampil di kolom **ID_STR_OUTLET_BARU**.

**Ketentuan pemrosesan**
- Kolom **ID_STR_OUTLET_BARU** terisi otomatis setelah keputusan dipilih, sesuai dengan jenis keputusan.
- Nomor urut ID baru bersifat sementara hingga seluruh data selesai diputuskan.
- Data dengan status (belum diputuskan) tidak akan diubah atau disimpan.
- Setiap perubahan pada tabel akan langsung diterapkan pada panel perbandingan, begitu pula sebaliknya.
- Centang **DETAIL** untuk menampilkan perbandingan data baru dengan data master di bawah tabel."""


def kolom_no(st):
    return st.column_config.NumberColumn("NO.", pinned=True, width="small", format="%d")


def pilih_tab(st, label_tab):
    """Pemilih tab dengan penanda jelas: titik hijau + label berwarna + banner 'Sedang dibuka'. Tab terpilih tidak bisa kosong."""
    ss = st.session_state
    aktif = ss.get("tab_aktif")
    if aktif not in label_tab:
        aktif = ss["tab_aktif"] = next(iter(label_tab))

    def fmt(k):
        return ("🟢 " if k == ss.get("tab_aktif") else "⚪ ") + label_tab[k]

    if hasattr(st, "segmented_control"):
        ss["tab_widget"] = aktif

        def _sinkron():
            v = ss.get("tab_widget")
            if v is None:        # klik ulang pada tab yang aktif tidak boleh mengosongkan pilihan
                ss["tab_widget"] = ss.get("tab_aktif")
            else:
                ss["tab_aktif"] = v

        st.segmented_control("Tampilan", list(label_tab), format_func=fmt, key="tab_widget", on_change=_sinkron,
                             label_visibility="collapsed")
        return ss["tab_aktif"]
    return st.radio("Tampilan", list(label_tab), format_func=fmt, key="tab_aktif", horizontal=True, label_visibility="collapsed")


def tampil_hasil_update(st):
    """Bagian hasil di Update mingguan (metrik, tab, simpan). Berjalan sebagai fragment."""


    res = st.session_state.get("res")
    if not res:
        return
    rv = st.session_state["rv"]
    st.divider()
    if st.button("Kembali ke hasil cleansing", key="kembali_cl", disabled=bool(st.session_state.get("saved"))):
        st.session_state["tahap"] = 1
        _rerun(st)
    st.write(f"Hasil untuk file: **{st.session_state['nama_file']}**")
    ada_master = rv["ID_MASTER_SAMA"].fillna("").astype(str).str.strip() != ""
    aktif = rv[~rv["BUANG"] & ~(rv["GABUNG"] & ada_master)]
    n_gab_rv = int((~rv["BUANG"]).sum() - len(aktif))
    n_kotor = int((aktif["NAMA_KOTOR"].astype(str).str.strip() != "").sum())
    perlu = aktif["CATATAN_CEK"].astype(str).str.strip() != ""
    n_perlu, n_setuju = int(perlu.sum()), int((perlu & aktif["SETUJU"]).sum())
    n_noid = int((aktif["ID_STR_OUTLET"] == "").sum())
    stats = dict(res["stats"])
    stats["Calon ID_STR baru"] = len(aktif)
    items = list(stats.items())
    for i in range(0, len(items), 4):
        cols = st.columns(4)
        for col, (k, v) in zip(cols, items[i:i + 4]):
            col.metric(k, f"{v:,}")
    idb, idt = res.get("id_berubah", pd.DataFrame()), res.get("id_tetap", pd.DataFrame())
    if len(idb):
        st.warning(f"**{len(idb)} outlet master akan berganti ID_STR_OUTLET** saat disimpan (kota/segmen berubah). "
                   "Pastikan sistem lain yang memakai ID lama ikut diperbarui. Riwayatnya tercatat di menu Riwayat & Unduh > Riwayat ganti ID.")
        with st.expander("Daftar ID yang berganti"):
            st.dataframe(idb[["ID_LAMA", "ID_BARU", "SEBAB", "PNAMLANG_LAMA", "PNAMLANG_BARU", "JML_ROW", "CUST_ID_BARU"]],
                         hide_index=True, width="stretch")
    if len(idt):
        st.info(f"{len(idt)} outlet master berubah kota/segmen tetapi ID_STR_OUTLET tidak berganti. Aktifkan opsi ganti ID di tab "
                "'Penetapan ID Outlet' bila ID perlu mengikuti.")
        with st.expander("Daftar outlet yang ID-nya tidak berganti"):
            st.dataframe(idt[["ID_STR_OUTLET", "SEBAB", "ALASAN", "PNAMLANG_LAMA", "PNAMLANG_BARU"]], hide_index=True, width="stretch")
    cm = res.get("cek_manual", pd.DataFrame())
    # Pengganti st.tabs: st.tabs kembali ke tab pertama setiap _rerun(st) (itu penyebab klik BUANG pindah ke Cek manual).
    # Pilihan tab disimpan di session_state sehingga tetap di tab yang sedang dibuka.
    n_cm_tab = len(res.get("cust_match", []))
    n_cm_belum = len(res.get("cek_manual", []))
    label_tab = {"review": f"Pemeriksaan Data Baru ({int((~ada_master).sum())})",
                 "sama": f"Outlet Terdaftar di Master ({int(ada_master.sum())})",
                 "cust": f"Penetapan ID Outlet ({n_cm_tab})",
                 "log": "Riwayat Perubahan Data",
                 "master": "Data Master Outlet (500 baris)"}
    if st.session_state.get("tab_aktif") not in label_tab:
        st.session_state["tab_aktif"] = "review"
    blok = []
    if n_noid:
        blok.append(f"{n_noid} baris belum punya ID (perbaiki kota/segmen di tab Pemeriksaan dan Validasi Data Baru atau putuskan HAPUS).")
    if n_perlu - n_setuju:
        blok.append(f"{n_perlu - n_setuju} baris bertanda perlu dicek belum diputuskan (SETUJU / GABUNG / HAPUS).")
    if not st.session_state.get("saved"):
        for b_ in blok:
            st.error(b_)
    tab = pilih_tab(st, label_tab)

    if tab == "log":
        tampil_filter_export(st, log_tampil(susun_log(res, rv)), "upd_log", "LOG_PERUBAHAN")
    if tab == "master":
        st.caption("Seluruh master sebelum ID baru digabung (setelah timpa nama dari keputusan cust_id, bila ada).")
        tampil_filter_export(st, rapatkan(res["master_lama"]), "upd_master", "MASTER_LAMA")

    EDIT = ["SETUJU", "BUANG", "KOTA_BARU", "PNAMLANG_AKHIR", "SEGMENT_BARU"]

    def _opsi_kota(tampil_kota, sekarang=""):
        ped = st.session_state.get("pedoman")
        if not ped:
            return None
        opsi = sorted(ped["wil"].keys())
        tambahan = sorted({str(v) for v in list(tampil_kota) + [sekarang] if _t(v) and str(v) not in opsi})
        return opsi + tambahan

    def _tabel_review():
        d = tabel_review(rv, False)
        kolom = ["SETUJU", "BUANG", "CATATAN_CEK", "ID_STR_OUTLET", "PNAMLANG_ASAL", "PNAMLANG_AKHIR", "ALAMAT",
                 "KOTA_ASAL", "KOTA_BARU", "SEGMENT_BARU", "DISTRIBUTOR", "CUST_ID"]
        kolom = [c for c in kolom if c in d.columns]
        c1, c2 = st.columns(2)
        hanya = c1.checkbox("Tampilkan hanya data yang memerlukan pemeriksaan", value=False)
        hanya_kotor = c2.checkbox("Tampilkan hanya nama outlet yang belum bersih", value=False)
        tampil = d[kolom]
        if hanya:
            tampil = tampil[(d["CATATAN_CEK"].astype(str).str.strip() != "") | d["BUANG"]]
        if hanya_kotor:
            tampil = tampil[d["NAMA_KOTOR"].astype(str).str.strip() != ""]
        if len(tampil) == 0:
            st.info("Tidak ada baris untuk ditampilkan.")
            return
        no_r = pd.Series(range(1, len(d) + 1), index=d.index)
        tampil = tampil.copy()
        tampil["SEGMENT_BARU"] = tampil["SEGMENT_BARU"].map(lambda v: v if _t(v) else None).astype(object)
        tampil.insert(0, "NO.", no_r.loc[tampil.index].values)
        opsi_k = _opsi_kota(tampil["KOTA_BARU"].dropna())
        if opsi_k:
            col_kota = st.column_config.SelectboxColumn(
                "KOTA_BARU (pilih dari pedoman)", options=opsi_k,
                help="Pilihan berasal dari file pedoman, sehingga penulisan seragam (mis. KOTA BANDAR LAMPUNG). "
                     "Nilai di luar pedoman ditampilkan di akhir daftar dan ditandai di CATATAN PEMERIKSAAN.")
        else:
            col_kota = st.column_config.TextColumn("KOTA_BARU (edit)")
        cfg = {
            "SETUJU": st.column_config.CheckboxColumn(
                "SETUJU", pinned=True, help="Centang bila baris sudah dicek dan disetujui."),
            "BUANG": st.column_config.CheckboxColumn(
                "HAPUS", pinned=True, help="Centang bila baris tidak jadi dibuat ID baru (duplikat / tidak diproses)."),
            "KOTA_BARU": col_kota,
            "PNAMLANG_AKHIR": st.column_config.TextColumn("PNAMLANG_AKHIR (edit)"),
            "SEGMENT_BARU": col_segment(st, opsi_segment(tampil["SEGMENT_BARU"].dropna())),
            "ID_STR_OUTLET": st.column_config.TextColumn("ID_STR_OUTLET (pratinjau)"),
            "NO.": kolom_no(st),
            "CATATAN_CEK": st.column_config.TextColumn("CATATAN PEMERIKSAAN"),
        }
        ed = st.data_editor(
            tampil, key=f"rv_review_{st.session_state['rv_ver']}", hide_index=True, width="stretch",
            disabled=[c for c in tampil.columns if c not in EDIT], column_config=cfg)
        baru = terapkan_edit(rv, keputusan_ke_data(rv, ed), res["max_seq"], res["prefix_map"],
                             st.session_state.get("pedoman"), st.session_state.get("known"))
        sig = lambda x: tabel_review(x, False)[kolom].fillna("").astype(str)
        if not sig(baru).equals(sig(rv)):
            st.session_state["rv"] = baru
            st.session_state["rv_ver"] += 1
            _rerun(st)

    def _kota_none(t):
        t = t.copy()
        t["KOTA_BARU"] = t["KOTA_BARU"].map(lambda v: v if _t(v) else None).astype(object)
        return t

    def _panel_sama(ix, kol_ab):
        """Perbandingan data baru vs data master untuk baris yang dipilih (DETAIL), sekaligus tempat memutuskan & mengedit.
        Edit di sini langsung mengubah tabel di atasnya, dan sebaliknya (keduanya membaca/menulis rv)."""
        r = rv.loc[ix]
        k = f"sm_{ix}_{st.session_state['rv_ver']}"
        id_m = r["ID_MASTER_SAMA"]
        lab_now = keputusan_sama_label(rv.loc[[ix]]).iloc[0]
        id_now = id_baru_tampil(pd.Series([lab_now], dtype=object), pd.Series([r["ID_STR_OUTLET"]], dtype=object)).iloc[0]
        st.markdown(f"**{_t(r['PNAMLANG_AKHIR'])}** dibandingkan dengan master **{id_m}**")
        if _t(r["CATATAN_CEK"]):
            st.caption("CATATAN PEMERIKSAAN: " + _t(r["CATATAN_CEK"]))
        c1, c2 = st.columns(2)
        with c1:
            st.markdown(f"{LABEL_BARU}Data baru")
            st.text_input("ID_STR_OUTLET_BARU", value=id_now or "(terisi setelah keputusan ID BARU / GABUNG)", disabled=True,
                          key=k + "_id")
            nama = st.text_input("PNAMLANG_BARU (edit)", value=_t(r["PNAMLANG_AKHIR"]), key=k + "_n")
            kota_now = _t(r["KOTA_BARU"])
            opsi_k = _opsi_kota([], kota_now)
            if opsi_k:
                kota = st.selectbox("KOTA_BARU (pilih dari pedoman)", opsi_k,
                                    index=opsi_k.index(kota_now) if kota_now in opsi_k else None, key=k + "_k") or ""
            else:
                kota = st.text_input("KOTA_BARU (edit)", value=kota_now, key=k + "_k")
            seg_now = _t(r["SEGMENT_BARU"])
            opsi_s = opsi_segment([], seg_now)
            seg = st.selectbox("SEGMENT_BARU (pilih)", opsi_s, index=opsi_s.index(seg_now) if seg_now in opsi_s else None,
                               key=k + "_s") or ""
            kol_cid, kol_dis = deteksi_kolom(rv, "cust_id"), deteksi_kolom(rv, "distributor")
            info = [("PNAMLANG_ASAL", r.get("PNAMLANG_ASAL")), ("ALAMAT_BARU", r.get(kol_ab) if kol_ab else None),
                    ("CUST_ID", r.get(kol_cid) if kol_cid else None), ("DISTRIBUTOR", r.get(kol_dis) if kol_dis else None)]
            st.dataframe(pd.DataFrame({"kolom": [a for a, _ in info], "nilai": [_t(b) for _, b in info]}),
                         hide_index=True, width="stretch")
            lab = st.selectbox("KEPUTUSAN", OPSI_SAMA, index=OPSI_SAMA.index(lab_now), key=k + "_d",
                               help="ID BARU (outlet berbeda) = dibuatkan ID baru. GABUNG KE MASTER = outlet yang sama, jadi row baru "
                                    "ber-ID_STR_OUTLET master.")
        with c2:
            st.markdown(f"{LABEL_LAMA}Data master {id_m} ({int(r['JML_ROW_MASTER_SAMA'] or 0)} baris, diurutkan dari yang paling mirip)")
            st.dataframe(master_serupa(res["master_lama"], id_m, r["PNAMLANG_AKHIR"], r.get(kol_ab) if kol_ab else None),
                         hide_index=True, width="stretch")
        if (nama != _t(r["PNAMLANG_AKHIR"]) or _s(kota) != _s(r["KOTA_BARU"]) or _s(seg) != _s(r["SEGMENT_BARU"])
                or lab != lab_now):
            ed = rv.loc[[ix], ["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "SETUJU", "BUANG", "GABUNG"]].copy()
            ed["KOTA_BARU"], ed["SEGMENT_BARU"], ed["PNAMLANG_AKHIR"] = kota or None, seg or None, nama
            ed["BUANG"], ed["GABUNG"], ed["SETUJU"] = lab == KEP_BUANG, lab == KEP_GABUNG, lab == KEP_BARU
            st.session_state["rv"] = terapkan_edit(rv, ed, res["max_seq"], res["prefix_map"],
                                                   st.session_state.get("pedoman"), st.session_state.get("known"))
            st.session_state["rv_ver"] += 1
            _rerun(st)

    def _tabel_sama():
        d = tabel_review(rv, True)
        if len(d) == 0:
            st.info("Tidak ada baris untuk ditampilkan.")
            return
        kol_ab = (((st.session_state.get("run_args") or {}).get("cust_cfg") or {}).get("kol_baru", {}).get("alamat")
                  or deteksi_kolom(rv, "alamat"))
        # DETAIL disimpan sebagai BARIS_EXCEL (stabil); indeks rv bergeser bila keputusan cust_id mengubah daftar calon
        cari = rv.index[rv["BARIS_EXCEL"] == st.session_state.get("sama_pilih")]
        pilih = cari[0] if len(cari) else None
        sver = st.session_state.setdefault("sama_ver", 0)
        hanya = st.checkbox("Tampilkan hanya data yang belum diputuskan", value=False, key="hanya_sama")
        t0 = tabel_sama_editor(rv, kol_ab, pilih)
        no_s = pd.Series(range(1, len(t0) + 1), index=t0.index)
        if hanya:
            t0 = t0[(t0["KEPUTUSAN"] == KEP_BELUM) | t0["DETAIL"]]
        if len(t0) == 0:
            st.info("Semua baris sudah diputuskan.")
            return
        t0 = _kota_none(t0)
        t0.insert(0, "NO.", no_s.loc[t0.index].values)
        opsi_k = _opsi_kota(t0["KOTA_BARU"].dropna())
        if opsi_k:
            col_kota = st.column_config.SelectboxColumn(LABEL_BARU + "KOTA_BARU (pilih)", options=opsi_k,
                                                        help="Pilihan dari file pedoman; nilai di luar pedoman ada di akhir daftar.")
        else:
            col_kota = st.column_config.TextColumn(LABEL_BARU + "KOTA_BARU (edit)")
        cfg = {
            "DETAIL": st.column_config.CheckboxColumn("DETAIL", pinned=True, help="Centang satu baris untuk membuka perbandingan di bawah."),
            "NO.": kolom_no(st),
            "KEPUTUSAN": st.column_config.SelectboxColumn("KEPUTUSAN", options=OPSI_SAMA, required=True, pinned=True),
            "CATATAN_CEK": st.column_config.TextColumn("CATATAN PEMERIKSAAN"),
            "ID_STR_OUTLET_BARU": st.column_config.TextColumn("ID_STR_OUTLET_BARU", help="Terisi setelah keputusan ID BARU / GABUNG."),
            "PNAMLANG_BARU": st.column_config.TextColumn(LABEL_BARU + "PNAMLANG_BARU (edit)"),
            "ALAMAT_BARU": st.column_config.TextColumn(LABEL_BARU + "ALAMAT_BARU"),
            "KOTA_BARU": col_kota,
            "PNAMLANG_MASTER": st.column_config.TextColumn(LABEL_LAMA + "PNAMLANG_MASTER"),
            "ALAMAT_MASTER": st.column_config.TextColumn(LABEL_LAMA + "ALAMAT_MASTER"),
            "KOTA_MASTER": st.column_config.TextColumn(LABEL_LAMA + "KOTA_MASTER"),
            "ID_STR_OUTLET_MASTER": st.column_config.TextColumn(LABEL_LAMA + "ID_STR_OUTLET_MASTER"),
        }
        boleh = {"DETAIL", "KEPUTUSAN", "PNAMLANG_BARU", "KOTA_BARU"}
        ed = st.data_editor(t0, key=f"sama_{st.session_state['rv_ver']}_{sver}_{int(hanya)}", hide_index=True, width="stretch",
                            disabled=[c for c in t0.columns if c not in boleh] if not st.session_state.get("saved") else list(t0.columns),
                            column_config=cfg)
        pil = pilih_detail(ed["DETAIL"], pilih)
        baru = terapkan_edit(rv, sama_edit_ke_rv(rv, ed), res["max_seq"], res["prefix_map"],
                             st.session_state.get("pedoman"), st.session_state.get("known"))
        sig = lambda x: tabel_sama_editor(x, kol_ab).drop(columns="DETAIL").fillna("").astype(str)
        berubah = not sig(baru).equals(sig(rv))
        tick_rapi = {i for i, v in ed["DETAIL"].items() if v} == ({pil} if pil is not None else set())
        if berubah:
            st.session_state["rv"] = baru
            st.session_state["rv_ver"] += 1
        if berubah or pil != pilih or not tick_rapi:
            st.session_state["sama_pilih"] = None if pil is None else (st.session_state["rv"].at[pil, "BARIS_EXCEL"])
            st.session_state["sama_ver"] = sver + 1
            st.session_state.pop("xlsx", None)
            _rerun(st)
        if pil is None:
            st.info("Centang DETAIL pada satu baris untuk melihat perbandingan dengan data master dan mengedit di panel.")
            return
        _panel_sama(pil, kol_ab)

    if tab == "review":
        if not st.session_state.get("pedoman"):
            st.warning("Pedoman ID belum diunggah (buka Update Data Baru > Data pendukung > Pedoman penamaan ID). ID hanya bisa dibuat dari prefix master.")
        with st.expander("Petunjuk Pemeriksaan dan Pembersihan Data"):
            st.markdown(PETUNJUK_REVIEW)
        rr = rv[~ada_master]
        putus = rr["SETUJU"].astype(bool) | rr["BUANG"].astype(bool)
        kotor_ = (rr["NAMA_KOTOR"].astype(str).str.strip() != "") & ~putus
        belum_ = (rr["CATATAN_CEK"].astype(str).str.strip() != "") & ~putus
        m1, m2, m3 = st.columns(3)
        m1.metric("Nama masih kotor", int(kotor_.sum()))
        m2.metric("Sudah diputuskan", int(putus.sum()))
        m3.metric("Belum diputuskan", int(belum_.sum()))
        if not st.session_state.get("saved"):
            target = ~ada_master & ~rv["BUANG"].astype(bool)
            a1, a2, _ = st.columns([1, 1, 3])
            if a1.button(f"Setujui semua ({int(target.sum())})", key="setuju_semua", disabled=not target.any(),
                         help="Mencentang SETUJU pada semua baris di tab ini yang belum dihapus. Periksa dulu catatan pemeriksaan."):
                baru_ = rv.copy()
                baru_.loc[target, "SETUJU"] = True
                st.session_state["rv"] = baru_
                st.session_state["rv_ver"] += 1
                st.session_state.pop("xlsx", None)
                _rerun(st)
            if a2.button("Batalkan semua setuju", key="batal_setuju",
                         disabled=not bool((~ada_master & rv["SETUJU"].astype(bool)).any())):
                baru_ = rv.copy()
                baru_.loc[~ada_master, "SETUJU"] = False
                st.session_state["rv"] = baru_
                st.session_state["rv_ver"] += 1
                st.session_state.pop("xlsx", None)
                _rerun(st)
        _tabel_review()

    if tab == "sama":
        with st.expander("Petunjuk Pemeriksaan Data"):
            st.markdown(PETUNJUK_SAMA)
        lab_s = keputusan_sama_label(tabel_review(rv, True))
        m1, m2, m3 = st.columns(3)
        m1.metric("ID BARU (outlet berbeda)", int((lab_s == KEP_BARU).sum()))
        m2.metric("Gabung ke master", int((lab_s == KEP_GABUNG).sum()))
        m3.metric("Belum diputuskan", int((lab_s == KEP_BELUM).sum()))
        if not st.session_state.get("saved"):
            sm_ = rv["ID_MASTER_SAMA"].fillna("").astype(str).str.strip() != ""
            aktif_ = sm_ & ~rv["BUANG"].astype(bool)
            timpa_ = st.checkbox("Termasuk baris yang sudah diputuskan ID BARU", value=False, key="gab_semua_timpa",
                                 help="Bila dicentang, keputusan ID BARU pada baris di tab ini ikut diganti menjadi GABUNG KE MASTER.")
            tgt_ = aktif_ & ~rv["GABUNG"].astype(bool) & (timpa_ | ~rv["SETUJU"].astype(bool))
            ada_gab_ = aktif_ & rv["GABUNG"].astype(bool)
            g1, g2, _ = st.columns([1, 1, 3])
            if g1.button(f"Gabung ke master semua ({int(tgt_.sum())})", key="gabung_semua", disabled=not tgt_.any(),
                         help="Semua baris di tab ini dianggap outlet yang sama dengan outlet master: tidak dibuat ID baru, "
                              "ditambahkan sebagai row baru ber-ID_STR_OUTLET master (nama/kota/segmen mengikuti master). "
                              "Periksa dulu perbandingannya; baris yang sudah HAPUS tidak ikut."):
                ed_ = rv.loc[tgt_, ["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "SETUJU", "BUANG", "GABUNG"]].copy()
                ed_["BUANG"], ed_["GABUNG"], ed_["SETUJU"] = False, True, False
                st.session_state["rv"] = terapkan_edit(rv, ed_, res["max_seq"], res["prefix_map"],
                                                       st.session_state.get("pedoman"), st.session_state.get("known"))
                st.session_state["rv_ver"] += 1
                st.session_state.pop("xlsx", None)
                _rerun(st)
            if g2.button(f"Batalkan gabung semua ({int(ada_gab_.sum())})", key="batal_gabung_semua", disabled=not ada_gab_.any(),
                         help="Mengembalikan baris yang berstatus GABUNG KE MASTER di tab ini menjadi belum diputuskan."):
                ed_ = rv.loc[ada_gab_, ["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "SETUJU", "BUANG", "GABUNG"]].copy()
                ed_["BUANG"], ed_["GABUNG"], ed_["SETUJU"] = False, False, False
                st.session_state["rv"] = terapkan_edit(rv, ed_, res["max_seq"], res["prefix_map"],
                                                       st.session_state.get("pedoman"), st.session_state.get("known"))
                st.session_state["rv_ver"] += 1
                st.session_state.pop("xlsx", None)
                _rerun(st)
        _tabel_sama()

    if tab == "cust":
        ui_tab_cust(st, res, rv, _opsi_kota)

    if st.session_state.get("saved"):
        st.success("Sudah tersimpan ke master di database.")
    else:
        st.warning("Hasil ini belum disimpan ke master.")
        ok = st.checkbox("Saya sudah memeriksa hasil di atas dan siap menyimpan ke master")
        ok_pending = True
        if len(cm):
            ok_pending = st.checkbox(f"Saya mengerti {len(cm)} baris cust_id/tail yang belum diputuskan (tab 'Keputusan cust_id') "
                                     "TIDAK ikut tersimpan")
        sudah = hash_sudah_disimpan(st.session_state.get("hash", ""))
        ok_id = True
        n_idb = len(res.get("id_berubah", []))
        if n_idb:
            ok_id = st.checkbox(f"Saya mengerti {n_idb} outlet master akan berganti ID_STR_OUTLET")
        ok_ulang = True
        if sudah:
            ok_ulang = st.checkbox("File ini pernah disimpan sebelumnya; saya sengaja menyimpannya lagi")
        if st.button("Simpan ke master", disabled=bool(blok) or not (ok and ok_pending and ok_ulang and ok_id)):
            _, now_last = master_info()
            ver_now = now_last[0] if now_last else 0
            if ver_now != st.session_state["base_ver"]:
                st.error("Master berubah sejak proses dijalankan. Jalankan ulang cek & cleansing.")
            else:
                with st.spinner("Menyimpan..."):
                    fin = selesaikan(res, rv)
                    simpan_update(
                        fin["master"], cache_db(st)["master"], fin["log"], st.session_state["nama_file"], st.session_state["hash"],
                        "; ".join(f"{k}: {v}" for k, v in fin["stats"].items()),
                        st.session_state.get("batch_week") or minggu_default(),
                        df_idchg=res.get("id_berubah"),
                    )
                st.session_state["saved"] = True
                st.rerun()   # muat ulang penuh: metrik 'Baris master' di atas ikut diperbarui


BAGIAN_CUST = (
    ("CUST_ID", "CUST_ID Sama dengan Data Master",
     "Outlet yang sama dengan cust_id yang sama. Biasanya dihapus, atau nama master diperbarui bila nama berubah.",
     ["TIMPA", "ELIMINASI", "BARU"]),
    ("TAIL", "Akhiran CUST_ID Sama (Distributor Tertentu)",
     "Ujung cust_id sama dengan outlet master tetapi cust_id lengkapnya berbeda. Biasanya digabung sebagai row baru di outlet tersebut.",
     ["GABUNG_LAMA", "TIMPA_GABUNG", "ELIMINASI", "BARU"]),
)
LABEL_CUST_BELUM = "(belum diputuskan)"


def terapkan_selisih_cust(st, rv, res, selisih):
    """Terapkan selisih tabel cust. Perubahan keputusan, atau edit nama/kota baris yang bukan calon ID baru, menjalankan ulang
    pencocokan. Edit nama/kota pada calon ID baru yang sudah ada di rv cukup memperbarui rv (cepat). Selalu diakhiri _rerun(st)."""
    ss = st.session_state
    dec, ko, no, pm, so = terapkan_selisih_overrides(selisih, ss.get("keputusan", {}), ss.get("kota_override", {}),
                                                     ss.get("nama_override", {}), ss.get("master_nama_override", {}),
                                                     so=ss.get("segmen_override", {}))
    ada_rv = set(rv["BARIS_EXCEL"])
    penuh = any(("KEPUTUSAN" in ch) or ("PNAMLANG_MASTER" in ch) or (b not in ada_rv) for b, ch in selisih.items())
    if penuh:
        ss["kota_override"], ss["nama_override"], ss["master_nama_override"], ss["segmen_override"] = ko, no, pm, so
        with st.spinner("Memproses ulang..."):
            _jalankan(st, dec, pertahankan=True)
    else:
        idx = {b: rv.index[rv["BARIS_EXCEL"] == b][0] for b in selisih}
        sub = rv.loc[list(idx.values()), ["KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_AKHIR", "SETUJU", "BUANG", "GABUNG"]].copy()
        for b, ch in selisih.items():
            if "KOTA_BARU" in ch:
                sub.at[idx[b], "KOTA_BARU"] = ch["KOTA_BARU"] or None
            if "SEGMENT_BARU" in ch:
                sub.at[idx[b], "SEGMENT_BARU"] = ch["SEGMENT_BARU"] or None
            if "PNAMLANG_BARU" in ch:
                sub.at[idx[b], "PNAMLANG_AKHIR"] = ch["PNAMLANG_BARU"]
        ss["rv"] = terapkan_edit(rv, sub, res["max_seq"], res["prefix_map"], ss.get("pedoman"), ss.get("known"))
        ss["rv_ver"] += 1
    ss["cust_ver"] = ss.get("cust_ver", 0) + 1
    ss.pop("xlsx", None)
    _rerun(st)


def ui_tab_cust(st, res, rv, opsi_kota):
    """Tab 'Keputusan cust_id' di Update mingguan: tabel + panel perbandingan, susunan kolom sama dengan tab 'Sama dengan outlet master'."""
    cmatch = res.get("cust_match", pd.DataFrame())
    if len(cmatch) == 0:
        st.success("Tidak ada baris data baru yang cocok dengan master lewat cust_id maupun tail cust_id.")
        return
    ss = st.session_state
    saved = bool(ss.get("saved"))
    cver = ss.setdefault("cust_ver", 0)
    n_belum = int(cmatch["AKSI"].isna().sum())
    if saved:
        st.warning("Hasil ini sudah disimpan ke master. Jalankan ulang cek & cleansing untuk mengubah keputusan.")
    with st.expander("Petunjuk Pemeriksaan Data"):
        st.markdown(PETUNJUK_CUST)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Cust_id sama persis", int((cmatch["JENIS_MATCH"] == "CUST_ID").sum()))
    c2.metric("Hanya tail sama", int((cmatch["JENIS_MATCH"] == "TAIL").sum()))
    c3.metric("Sudah diputuskan", len(cmatch) - n_belum)
    c4.metric("Belum diputuskan", n_belum)

    st.checkbox("ID_STR_OUTLET master ikut diganti bila segmen atau kota berubah (khusus keputusan PERBARUI NAMA MASTER)",
                value=True, key="ganti_id", disabled=saved,
                help="Aktif (bawaan): segmen dan kota master diperbarui, lalu ID_STR_OUTLET dibuat ulang mengikuti segmen dan kota terbaru "
                     "dengan nomor urut berikutnya (mis. outlet naik dari klinik ke RS). Semua baris master ber-ID sama ikut berganti. "
                     "Riwayat ID dicatat saat disimpan. Mati: kota master ikut diperbarui, tetapi ID_STR_OUTLET dan segmen master tetap.")
    if not saved and bool(ss.get("ganti_id", False)) != bool(ss.get("ganti_id_aktif", False)):
        ss["ganti_id_aktif"] = bool(ss.get("ganti_id", False))
        with st.spinner("Memproses ulang..."):
            _jalankan(st, ss.get("keputusan", {}), pertahankan=True)
        ss["cust_ver"] = cver + 1
        _rerun(st)
    hanya = st.checkbox("Tampilkan hanya yang belum diputuskan", value=False, key="hanya_cust")
    pilih = ss.get("cust_pilih")
    if pilih not in set(cmatch["BARIS_EXCEL"]):
        pilih = None
    boleh = {"DETAIL", "KEPUTUSAN", "PNAMLANG_BARU", "KOTA_BARU", "SEGMENT_BARU", "PNAMLANG_MASTER"}
    info_id = info_id_cust(res)
    semua_t0, semua_ed, opsi_per_baris = [], [], {}
    for jenis, judul, ket, opsi in BAGIAN_CUST:
        opsi_label = [LABEL_CUST_BELUM] + [LABEL_AKSI[o] for o in opsi]
        t_full = tabel_cust_editor(cmatch, rv, jenis, opsi_label, pilih, info_id)
        t_full.insert(0, "NO.", list(range(1, len(t_full) + 1)))
        for b in t_full.index:
            opsi_per_baris[b] = opsi_label
        t0 = t_full[(t_full["KEPUTUSAN"] == LABEL_CUST_BELUM) | t_full["DETAIL"]] if hanya else t_full
        st.markdown(f"#### {judul} ({len(t0)})")
        st.caption(ket)
        if jenis == "TAIL" and not saved:
            tail_df = cmatch[cmatch["JENIS_MATCH"] == "TAIL"]
            belum_t = tail_df[tail_df["AKSI"].isna()]["BARIS_EXCEL"].tolist()
            gab_t = tail_df[tail_df["AKSI"] == "GABUNG_LAMA"]["BARIS_EXCEL"].tolist()
            g1, g2, _ = st.columns([1.3, 1.3, 3])
            if g1.button(f"Gabung row semua ({len(belum_t)})", key="gab_tail_semua", disabled=not belum_t,
                         help="Semua baris di bagian ini yang belum diputuskan dijadikan GABUNG ROW (outlet sama, nama master dipertahankan). "
                              "Periksa dulu perbandingannya."):
                terapkan_selisih_cust(st, rv, res, {b: {"KEPUTUSAN": LABEL_AKSI["GABUNG_LAMA"]} for b in belum_t})
            if g2.button(f"Batalkan gabung semua ({len(gab_t)})", key="batal_gab_tail", disabled=not gab_t,
                         help="Mengembalikan baris berstatus GABUNG ROW di bagian ini menjadi belum diputuskan."):
                terapkan_selisih_cust(st, rv, res, {b: {"KEPUTUSAN": LABEL_CUST_BELUM} for b in gab_t})
        if len(t0) == 0:
            st.info("Tidak ada baris.")
            continue
        t0 = t0.copy()
        t0["KOTA_BARU"] = t0["KOTA_BARU"].map(lambda v: v if _t(v) else None).astype(object)
        t0["SEGMENT_BARU"] = t0["SEGMENT_BARU"].map(lambda v: v if _t(v) else None).astype(object)
        opsi_k = opsi_kota(t0["KOTA_BARU"].dropna())
        if opsi_k:
            col_kota = st.column_config.SelectboxColumn(LABEL_BARU + "KOTA_BARU (pilih)", options=opsi_k,
                                                        help="Pilihan dari file pedoman; nilai di luar pedoman ada di akhir daftar.")
        else:
            col_kota = st.column_config.TextColumn(LABEL_BARU + "KOTA_BARU (edit)")
        cfg = {
            "DETAIL": st.column_config.CheckboxColumn("DETAIL", pinned=True, help="Centang satu baris untuk membuka perbandingan di bawah."),
            "NO.": kolom_no(st),
            "KEPUTUSAN": st.column_config.SelectboxColumn("KEPUTUSAN", options=opsi_label, required=True, pinned=True),
            "CATATAN_CEK": st.column_config.TextColumn("CATATAN PEMERIKSAAN"),
            "ID_STR_OUTLET_BARU": st.column_config.TextColumn(
                "ID_STR_OUTLET_BARU", help="Terisi setelah keputusan ID BARU / GABUNG ROW / PERBARUI NAMA MASTER."),
            "SEGMENT_BARU": col_segment(st, opsi_segment(t0["SEGMENT_BARU"].dropna()), LABEL_BARU + "SEGMENT_BARU (pilih)"),
            "SEGMENT_MASTER": st.column_config.TextColumn(LABEL_LAMA + "SEGMENT_MASTER"),
            "PNAMLANG_BARU": st.column_config.TextColumn(LABEL_BARU + "PNAMLANG_BARU (edit)"),
            "ALAMAT_BARU": st.column_config.TextColumn(LABEL_BARU + "ALAMAT_BARU"),
            "KOTA_BARU": col_kota,
            "PNAMLANG_MASTER": st.column_config.TextColumn(
                LABEL_LAMA + "PNAMLANG_MASTER (edit)", help="Berlaku ke semua baris master ber-ID_STR_OUTLET sama."),
            "ALAMAT_MASTER": st.column_config.TextColumn(LABEL_LAMA + "ALAMAT_MASTER"),
            "KOTA_MASTER": st.column_config.TextColumn(LABEL_LAMA + "KOTA_MASTER"),
            "ID_STR_OUTLET_MASTER": st.column_config.TextColumn(LABEL_LAMA + "ID_STR_OUTLET_MASTER"),
        }
        ed = st.data_editor(
            t0, key=f"cust_{jenis}_{ss['rv_ver']}_{cver}_{int(hanya)}", hide_index=True, width="stretch",
            disabled=[c for c in t0.columns if c not in boleh] if not saved else list(t0.columns), column_config=cfg)
        semua_t0.append(t0)
        semua_ed.append(ed)

    if not semua_ed:
        return
    t0_all, ed_all = pd.concat(semua_t0), pd.concat(semua_ed)
    selisih = selisih_cust(t0_all, ed_all) if not saved else {}
    if selisih:
        terapkan_selisih_cust(st, rv, res, selisih)   # berakhir dengan _rerun(st)
    pil = pilih_detail(ed_all["DETAIL"], pilih)
    tick_rapi = {i for i, v in ed_all["DETAIL"].items() if v} == ({pil} if pil is not None else set())
    if pil != pilih or not tick_rapi:
        ss["cust_pilih"] = pil
        ss["cust_ver"] = cver + 1
        _rerun(st)
    if pil is None:
        st.info("Centang DETAIL pada satu baris untuk melihat perbandingan dengan data master dan mengedit di panel.")
        return
    panel_cust(st, res, rv, cmatch, pil, t0_all.loc[[pil]], opsi_per_baris[pil], opsi_kota, saved)


def panel_cust(st, res, rv, cmatch, b, t_row, opsi_label, opsi_kota, saved):
    """Panel perbandingan untuk satu baris cust_id: data baru (kiri, bisa diedit) vs data master ber-ID_STR yang sama (kanan)."""
    ss = st.session_state
    r = cmatch[cmatch["BARIS_EXCEL"] == b].iloc[0]
    tr = t_row.iloc[0]
    k = f"cp_{b}_{ss['rv_ver']}_{ss.get('cust_ver', 0)}"
    id_m = r["ID_STR_OUTLET_MASTER"]
    st.markdown(f"**{_t(tr['PNAMLANG_BARU'])}** dibandingkan dengan master **{id_m}**")
    if _t(r["SARAN"]):
        st.caption("CATATAN PEMERIKSAAN: " + _t(r["SARAN"]) + (f" | nama masih kotor: {r['NAMA_KOTOR']}" if _t(r["NAMA_KOTOR"]) else ""))
    c1, c2 = st.columns(2)
    with c1:
        st.markdown(f"{LABEL_BARU}Data baru")
        st.text_input("ID_STR_OUTLET_BARU", value=_t(tr["ID_STR_OUTLET_BARU"]) or "(terisi setelah keputusan ID BARU / GABUNG ROW / PERBARUI NAMA MASTER)",
                      disabled=True, key=k + "_id")
        nama = st.text_input("PNAMLANG_BARU (edit)", value=_t(tr["PNAMLANG_BARU"]), key=k + "_n", disabled=saved)
        kota_now = _t(tr["KOTA_BARU"])
        opsi_k = opsi_kota([], kota_now)
        if opsi_k:
            kota = st.selectbox("KOTA_BARU (pilih dari pedoman)", opsi_k, index=opsi_k.index(kota_now) if kota_now in opsi_k else None,
                                key=k + "_k", disabled=saved) or ""
        else:
            kota = st.text_input("KOTA_BARU (edit)", value=kota_now, key=k + "_k", disabled=saved)
        seg_now = _t(tr["SEGMENT_BARU"])
        opsi_s = opsi_segment([], seg_now)
        seg = st.selectbox("SEGMENT_BARU (pilih)", opsi_s, index=opsi_s.index(seg_now) if seg_now in opsi_s else None,
                           key=k + "_s", disabled=saved) or ""
        kep = st.selectbox("KEPUTUSAN", opsi_label, index=opsi_label.index(tr["KEPUTUSAN"]), key=k + "_d", disabled=saved)
        info = [("PNAMLANG_ASAL", r.get("PNAMLANG_ASAL")), ("ALAMAT_BARU", r.get("ALAMAT_BARU")),
                ("CUST_ID_BARU", r.get("CUST_ID_BARU")), ("DISTRIBUTOR_BARU", r.get("DISTRIBUTOR_BARU")),
                ("SKOR_NAMA / SKOR_ALAMAT", f"{_t(r['SKOR_NAMA'])} / {_t(r['SKOR_ALAMAT'])}")]
        st.dataframe(pd.DataFrame({"kolom": [a for a, _ in info], "nilai": [_t(v) for _, v in info]}),
                     hide_index=True, width="stretch")
    with c2:
        st.markdown(f"{LABEL_LAMA}Data master {id_m} ({int(r['JML_ROW_ID_STR_MASTER'] or 0)} baris, kondisi sebelum diperbarui, "
                    "diurutkan dari yang paling mirip)")
        id_ganti_, _ = info_id_cust(res).get(b, ("", ""))
        if id_ganti_ and ss.get("ganti_id_aktif") and _s(tr["KEPUTUSAN"]) in ("PERBARUI NAMA MASTER", "PERBARUI NAMA MASTER + GABUNG ROW"):
            st.caption(f"Setelah disimpan, ID_STR_OUTLET master ini berganti menjadi {id_ganti_}.")
        nama_m = st.text_input("PNAMLANG_MASTER (edit, berlaku ke semua baris ber-ID_STR ini)", value=_t(tr["PNAMLANG_MASTER"]),
                               key=k + "_m", disabled=saved)
        st.dataframe(master_serupa(res["master_cust_awal"] if len(res.get("master_cust_awal", [])) else res["master_lama"],
                                   id_m, nama or tr["PNAMLANG_BARU"], r.get("ALAMAT_BARU")),
                     hide_index=True, width="stretch")
    if saved:
        return
    ed1 = t_row.copy()
    ed1["PNAMLANG_BARU"], ed1["KOTA_BARU"], ed1["KEPUTUSAN"], ed1["PNAMLANG_MASTER"] = nama, kota, kep, nama_m
    ed1["SEGMENT_BARU"] = seg
    selisih = selisih_cust(t_row, ed1)
    if selisih:
        terapkan_selisih_cust(st, rv, res, selisih)


KOLOM_WILAYAH = ["provinsi", "kabupaten", "kecamatan", "kelurahan", "kode_kel"]


def save_wilayah(df):
    """Ganti seluruh tabel wilayah di Neon (satu transaksi, bertahap per 5000 baris)."""
    with engine().begin() as c:
        for i in range(0, len(df), 5000):
            df.iloc[i:i + 5000].to_sql("wilayah", c, if_exists="replace" if i == 0 else "append",
                                       index=False, method="multi", chunksize=1000)
    _st.cache_data.clear()


def page_wilayah(st):
    st.subheader("Master Wilayah")
    st.caption("Kolom yang dibutuhkan: provinsi, kabupaten, kecamatan (kelurahan dan kode_kel bersifat opsional). "
               "Dipakai untuk menentukan kota dari kecamatan pada alamat saat cleansing.")
    w = load_wilayah()
    if w is None or w.empty:
        st.warning("Belum ada master wilayah tersimpan.")
    else:
        kab = next((c for c in w.columns if str(c).lower() == "kabupaten"), None)
        st.success(f"Master wilayah tersimpan: {len(w):,} baris" + (f", {w[kab].nunique():,} kab/kota." if kab else "."))
    f = st.file_uploader("File master wilayah (.csv / .xlsx)", type=["csv", "xlsx"], key="wilayah_up")
    if not f:
        return
    try:
        if f.name.lower().endswith(".csv"):
            d = pd.read_csv(f, dtype=str, sep=None, engine="python", encoding="utf-8-sig")
        else:
            d = pd.read_excel(f, dtype=str)
    except Exception as e:
        st.error(f"Gagal membaca file: {e}")
        return
    d.columns = [str(c).strip().lower() for c in d.columns]
    kurang = [c for c in ("provinsi", "kabupaten", "kecamatan") if c not in d.columns]
    if kurang:
        st.error(f"Kolom tidak ditemukan: {', '.join(kurang)}. Kolom yang ada: {list(d.columns)}")
        return
    d = d[[c for c in KOLOM_WILAYAH if c in d.columns]].dropna(how="all")
    st.write(f"Terbaca: {len(d):,} baris, {d['kabupaten'].nunique():,} kab/kota, {d['kecamatan'].nunique():,} kecamatan.")
    st.dataframe(d.head(200), width="stretch")
    ok = st.checkbox("Saya yakin menggantikan master wilayah yang ada", value=(w is None or w.empty))
    if st.button("Simpan ke database", type="primary", disabled=not ok, key="simpan_wilayah"):
        with st.spinner("Menyimpan ke Neon..."):
            save_wilayah(d)
            st.session_state.pop("db_cache", None)
        st.success(f"Master wilayah tersimpan: {len(d):,} baris.")


def load_pedoman_tabel():
    """Tabel pedoman apa adanya dari database: (tabel segmen, tabel wilayah), atau (None, None) bila belum ada."""
    insp = inspect(engine())
    if not (insp.has_table("pedoman_segment") and insp.has_table("pedoman_wilayah")):
        return None, None
    return (pd.read_sql(text("SELECT * FROM pedoman_segment"), engine()),
            pd.read_sql(text("SELECT * FROM pedoman_wilayah"), engine()))


def _cek_pedoman(seg, wil):
    """Periksa pedoman hasil edit. Kembalikan (segmen bersih, wilayah bersih, daftar masalah).
    Selama masih ada masalah, pedoman tidak boleh disimpan."""
    masalah = []
    seg, wil = seg.dropna(how="all").copy(), wil.dropna(how="all").copy()
    for d, teks, kode in ((seg, ["SEGMENT"], ["KODE_SEGMENT"]),
                          (wil, ["PROVINSI", "KAB_KOTA"], ["KODE_PROVINSI", "KODE_KAB_KOTA"])):
        for c in teks:
            d[c] = d[c].map(_t).str.strip().str.upper()
        for c in kode:
            d[c] = pd.to_numeric(d[c], errors="coerce")
    kurang_s = (seg["SEGMENT"] == "") | seg["KODE_SEGMENT"].isna()
    kurang_w = ((wil["PROVINSI"] == "") | (wil["KAB_KOTA"] == "")
                | wil["KODE_PROVINSI"].isna() | wil["KODE_KAB_KOTA"].isna())
    if kurang_s.any():
        masalah.append(f"{int(kurang_s.sum())} baris segmen belum lengkap (nama atau kode kosong / kode bukan angka).")
    if kurang_w.any():
        masalah.append(f"{int(kurang_w.sum())} baris wilayah belum lengkap (nama atau kode kosong / kode bukan angka).")
    if seg["SEGMENT"].duplicated().any():
        masalah.append("Nama segmen muncul lebih dari sekali: " + ", ".join(sorted(set(seg.loc[seg["SEGMENT"].duplicated(), "SEGMENT"]))[:5]))
    if not masalah:
        for d, kode in ((seg, ["KODE_SEGMENT"]), (wil, ["KODE_PROVINSI", "KODE_KAB_KOTA"])):
            for c in kode:
                d[c] = d[c].astype(int)
    return seg, wil, masalah


def _unggah_pedoman(st):
    """Cara kedua mengisi pedoman: unggah file Excel Pedoman Penamaan Outlet (dibaca oleh parse_pedoman)."""
    f = st.file_uploader("File pedoman (.xlsx)", type=["xlsx"], key="pedoman_up")
    if not f:
        return
    try:
        seg, wil = parse_pedoman(f.getvalue())
    except Exception as e:
        st.error(f"Gagal membaca pedoman: {e}")
        return
    st.write(f"Terbaca: {len(seg)} segmen, {wil['KODE_PROVINSI'].nunique()} provinsi, {len(wil)} kab/kota.")
    c1, c2 = st.columns(2)
    c1.dataframe(seg, width="stretch")
    c2.dataframe(wil, width="stretch", height=300)
    st.warning("Menyimpan akan MENGGANTI seluruh pedoman yang ada.")
    if st.button("Simpan pedoman dari file", type="primary"):
        save_pedoman(seg, wil)
        st.session_state["pedoman_ver"] = st.session_state.get("pedoman_ver", 0) + 1
        st.success("Pedoman tersimpan.")


def page_pedoman(st):
    """Pedoman penamaan ID: tampil sebagai tabel yang bisa langsung diedit (ubah, tambah, hapus baris)."""
    st.markdown("#### Pedoman penamaan ID outlet")
    st.caption("Pedoman berisi kode untuk membentuk ID outlet: **Kode Segmen . Kode Provinsi . Kode Kab/Kota . Nomor urut**. "
               "Anda bisa melihat, mengubah, menambah, atau menghapus isinya di sini.")
    mode = st.radio("Pilih tindakan", ["Lihat & ubah pedoman", "Unggah file pedoman baru"], horizontal=True, key="pedoman_mode")
    if mode == "Unggah file pedoman baru":
        _unggah_pedoman(st)
        return
    seg0, wil0 = load_pedoman_tabel()
    if seg0 is None or seg0.empty or wil0 is None or wil0.empty:
        st.warning("Belum ada pedoman tersimpan. Pilih 'Unggah file pedoman baru' untuk mengisi pertama kali.")
        return
    ver = st.session_state.get("pedoman_ver", 0)   # naik tiap kali disimpan, supaya tabel editor dimuat ulang
    st.info("Mengubah kode di pedoman hanya berlaku untuk ID BARU. ID outlet yang sudah ada di master tidak ikut berubah.")
    t1, t2 = st.tabs(["Segmen", "Provinsi & Kab/Kota"])
    with t1:
        seg_e = st.data_editor(seg0, num_rows="dynamic", hide_index=True, width="stretch", key=f"ped_seg_{ver}")
    with t2:
        cari = st.text_input("Cari cepat (nama provinsi atau kab/kota)", key=f"ped_cari_{ver}")
        if cari.strip():
            q = cari.strip().upper()
            hit = wil0[wil0["PROVINSI"].astype(str).str.upper().str.contains(q, regex=False)
                       | wil0["KAB_KOTA"].astype(str).str.upper().str.contains(q, regex=False)]
            st.caption(f"{len(hit)} hasil (hanya untuk dilihat; edit dilakukan di tabel bawah).")
            st.dataframe(hit, hide_index=True, width="stretch")
        wil_e = st.data_editor(wil0, num_rows="dynamic", hide_index=True, width="stretch", height=400, key=f"ped_wil_{ver}")
    seg_b, wil_b, masalah = _cek_pedoman(seg_e, wil_e)
    for m in masalah:
        st.error(m)
    ada_ubah = not (seg_e.fillna("").astype(str).equals(seg0.fillna("").astype(str))
                    and wil_e.fillna("").astype(str).equals(wil0.fillna("").astype(str)))
    if st.button("Simpan perubahan pedoman", type="primary", disabled=bool(masalah) or not ada_ubah):
        save_pedoman(seg_b, wil_b)
        st.session_state["pedoman_ver"] = ver + 1
        st.success("Pedoman tersimpan.")
        st.rerun()


def load_log_perubahan(limit=3000):
    """Catatan perubahan per outlet (ID baru, gabung, hapus, ganti ID, dst.) dari semua penyimpanan."""
    d = pd.read_sql(text("SELECT l.id, r.waktu, l.batch_id, r.nama_file, l.jenis, l.id_str_outlet, l.detail "
                         "FROM log_perubahan l LEFT JOIN riwayat_batch r ON r.id = l.batch_id "
                         "ORDER BY l.id DESC LIMIT :n"), engine(), params={"n": int(limit)})
    d["waktu"] = d["waktu"].map(lambda v: "" if pd.isna(v) else _wib_str(v))
    return d


def load_koreksi_kota(limit=3000):
    """Koreksi kota manual oleh pengguna (dipakai sistem sebagai petunjuk untuk data berikutnya)."""
    d = pd.read_sql(text("SELECT id, waktu, kota_asal, kota_oto, kota_baru, distributor, nama_file FROM koreksi_kota "
                         "ORDER BY id DESC LIMIT :n"), engine(), params={"n": int(limit)})
    d["waktu"] = d["waktu"].map(lambda v: "" if pd.isna(v) else _wib_str(v))
    return d


BAGIAN_RIWAYAT = ["Riwayat penyimpanan", "Riwayat perubahan per outlet", "Riwayat ganti ID", "Riwayat koreksi kota",
                  "Unduh master", "Unduh outlet ber-ID baru", "Unduh file untuk IT"]


PILIHAN_IT = ["Data cleansing terakhir", "Keseluruhan master", "Pilih dari riwayat"]


def page_file_it(st):
    """Unduh file format IT: proses terakhir, seluruh master, atau proses mana saja yang dipilih."""
    st.caption("Excel berisi sheet mst_cust, mst_cust_dist, REVIEW, dan RINGKASAN. "
               "Data cleansing baru muncul di sini setelah disimpan ke master.")
    cakupan = st.radio("Data yang diambil", PILIHAN_IT, horizontal=True, key="it_cakupan")
    if cakupan == "Keseluruhan master":
        def _semua():
            d = siapkan_data_it(master_cached(st))
            return d, d
        tombol_file_it(st, "it_file", ("semua", master_info()), _semua)
        return
    bt = daftar_batch_update()
    if bt.empty:
        st.info("Belum ada data cleansing yang tersimpan.")
        return
    info = {int(r.id): f"Update #{r.id} - {r.waktu[:16]} - {r.nama_file}" for r in bt.itertuples()}
    if cakupan == "Data cleansing terakhir":
        pilih = [next(iter(info))]
        st.write(info[pilih[0]])
    else:
        semua = st.checkbox("Pilih semua riwayat", key="it_semua_riwayat")
        pilih = list(info) if semua else st.multiselect(
            "Pilih satu atau beberapa proses (terbaru di atas)", list(info), format_func=info.get, key="it_pilih")
        if not pilih:
            st.info("Pilih minimal satu proses.")
            return
    data_cust, data_dist, tak_lengkap = load_gabungan_it(pilih)
    if tak_lengkap:
        st.info("Untuk " + ", ".join(f"Update #{b}" for b in tak_lengkap) + " (disimpan sebelum fitur ini ada) hanya baris "
                "baru yang disertakan, tanpa outlet lama yang nama atau ID-nya diubah.")
    tombol_file_it(st, "it_file", (tuple(pilih), master_info()), lambda: (data_cust, data_dist))


def page_riwayat(st, bagian=None):
    """Menu 3: semua riwayat dan unduhan, dipecah per jenis. Bagian dipilih dari sidebar (di bawah menu 'Riwayat & Unduh');
    hanya bagian yang dipilih yang dijalankan (lebih cepat)."""
    st.subheader("Riwayat & Unduh")
    if not db_ready():
        st.info("Belum ada data.")
        return
    if bagian is None:   # cadangan bila dipanggil tanpa sidebar
        bagian = st.radio("Pilih bagian", BAGIAN_RIWAYAT, horizontal=True, key="riwayat_bagian_alt")
    else:
        st.markdown(f"##### {bagian}")

    if bagian == "Riwayat penyimpanan":
        st.caption("Setiap data disimpan ke master, satu baris tercatat di sini (kapan, file apa, ringkasannya).")
        st.dataframe(load_riwayat(), hide_index=True, width="stretch")

    elif bagian == "Riwayat perubahan per outlet":
        st.caption("Rincian yang terjadi pada tiap outlet: ID baru, gabung, hapus, nama diperbarui, ID berganti, dan lainnya.")
        tampil_filter_export(st, load_log_perubahan(), "riw_log", "RIWAYAT_PERUBAHAN_OUTLET")

    elif bagian == "Riwayat ganti ID":
        page_riwayat_id(st)

    elif bagian == "Riwayat koreksi kota":
        st.caption("Kota yang Anda koreksi manual pada Tahap 1. Sistem memakainya sebagai petunjuk untuk data berikutnya.")
        kk = load_koreksi_kota()
        if kk.empty:
            st.info("Belum ada koreksi kota yang tercatat.")
        else:
            tampil_filter_export(st, kk, "riw_kota", "RIWAYAT_KOREKSI_KOTA")

    elif bagian == "Unduh master":
        st.caption("Tambahkan kondisi filter per kolom (daftar nilai, mengandung, kosong, angka, dan seterusnya), "
                   "lalu siapkan file dari hasil filternya.")
        tampil_filter_export(st, rapatkan(master_cached(st)), "mst", "MASTER")

    elif bagian == "Unduh file untuk IT":
        page_file_it(st)

    else:   # Unduh outlet ber-ID baru
        bt = daftar_batch_update()
        if bt.empty:
            st.caption("Belum ada update yang tersimpan.")
        else:
            opsi = [None] + list(bt["id"])
            info = {r.id: f"Update #{r.id} - {r.waktu[:16]} - {r.nama_file}" for r in bt.itertuples()}
            pilih = st.selectbox(
                "Ambil dari", opsi, index=1,
                format_func=lambda b: "Semua update" if b is None else info[b] + (" (terbaru)" if b == bt["id"].iloc[0] else ""))
            df_id = load_id_baru(pilih)
            st.caption(f"{len(df_id):,} baris master dengan ID baru. Baris yang digabung ke outlet lama tidak termasuk.")
            if len(df_id):
                tampil_filter_export(st, rapatkan(df_id), f"idb{pilih}", "ID_BARU")

    st.caption("Backup & pemulihan data ditangani Neon (Dashboard > Restore / branch). Disarankan juga pg_dump berkala.")


def daftar_id_kosong(master, id_lama_map=None):
    """ID_STR_OUTLET lengkap yang kosong: nomor urut dari 1 sampai nomor tertinggi pada tiap kelompok (segmen.provinsi.kab/kota)
    yang tidak dipakai outlet mana pun. id_lama_map: {ID lama: ID pengganti} dari riwayat ID yang berganti (penyebab kosong)."""
    id_lama_map = id_lama_map or {}
    ids = master["ID_STR_OUTLET"].dropna().astype(str).drop_duplicates()
    p = ids.str.rsplit(".", n=1, expand=True)
    if p.shape[1] != 2:
        return pd.DataFrame(columns=["KODE_ID", "KETERANGAN"])
    ok = p[1].str.isdigit().fillna(False)
    d = pd.DataFrame({"kode": p.loc[ok, 0], "urut": p.loc[ok, 1].astype(int)})
    baris = []
    for kode, g in d.groupby("kode", sort=True):
        ada = set(g["urut"])
        for n in range(1, max(ada) + 1):
            if n in ada:
                continue
            id_ = f"{kode}.{n}"
            baris.append({"KODE_ID": id_, "KETERANGAN": (f"ID lama, sudah diganti menjadi {id_lama_map[id_]}" if id_ in id_lama_map
                                                          else "Tidak ada riwayat penggantian")})
    return pd.DataFrame(baris, columns=["KODE_ID", "KETERANGAN"])


def id_tidak_sesuai(master, pedoman):
    """Baris master yang kode ID-nya (segmen.provinsi.kab/kota) berbeda dari hasil SEGMENT_BARU + KOTA_BARU saat ini: ID tidak mengikuti
    perubahan kota/segmen. ID_STR_SEHARUSNYA = ID lengkap yang akan dipakai: kode yang sesuai + nomor urut berikutnya setelah nomor tertinggi."""
    if not pedoman or not {"ID_STR_OUTLET", "KOTA_BARU", "SEGMENT_BARU"} <= set(master.columns):
        return pd.DataFrame()
    d = master[["ID_STR_OUTLET", "KOTA_BARU", "SEGMENT_BARU"] + [c for c in ("PNAMLANG_AKHIR",) if c in master.columns]].dropna(
        subset=["ID_STR_OUTLET"]).drop_duplicates("ID_STR_OUTLET").copy()
    d["_KODE_SKRG"] = d["ID_STR_OUTLET"].astype(str).map(prefix_dari_id)
    kombinasi = d[["KOTA_BARU", "SEGMENT_BARU"]].drop_duplicates()
    peta = {(k, sg): prefix_id(k, sg, pedoman) for k, sg in zip(kombinasi["KOTA_BARU"], kombinasi["SEGMENT_BARU"])}
    d["_KODE_SEHARUSNYA"] = [peta.get((k, sg)) for k, sg in zip(d["KOTA_BARU"], d["SEGMENT_BARU"])]
    d = d[d["_KODE_SEHARUSNYA"].notna() & d["_KODE_SKRG"].notna() & (d["_KODE_SKRG"] != d["_KODE_SEHARUSNYA"])]
    if d.empty:
        return d.drop(columns=["_KODE_SKRG", "_KODE_SEHARUSNYA"]).reset_index(drop=True)
    max_seq, _ = peta_id(master)
    d = d.assign(_urut=pd.to_numeric(d["ID_STR_OUTLET"].astype(str).str.rsplit(".", n=1).str[-1], errors="coerce")).sort_values(
        ["_KODE_SEHARUSNYA", "_KODE_SKRG", "_urut"], kind="stable")
    seq, ids = dict(max_seq), []
    for kode in d["_KODE_SEHARUSNYA"]:
        seq[kode] = seq.get(kode, 0) + 1
        ids.append(f"{kode}.{seq[kode]}")
    d["ID_STR_SEHARUSNYA"] = ids
    return d.drop(columns=["_KODE_SKRG", "_KODE_SEHARUSNYA", "_urut"]).reset_index(drop=True)


def load_riwayat_id():
    with engine().connect() as c:
        if not inspect(c).has_table("riwayat_id"):
            return pd.DataFrame()
    d = pd.read_sql(text("SELECT r.waktu, r.batch_id, r.id_lama, r.id_baru, r.sebab, r.kota_lama, r.kota_baru, r.segmen_lama, "
                         "r.segmen_baru, r.pnamlang_lama, r.pnamlang_baru, r.jml_row, r.cust_id, r.nama_file FROM riwayat_id r "
                         "ORDER BY r.id DESC"), engine())
    d["waktu"] = d["waktu"].map(_wib_str)
    return d


def load_kota_berubah_id_tetap():
    """Dari log lama: perbaruan outlet yang kotanya berganti (ID tidak ikut berganti pada masa itu)."""
    d = pd.read_sql(text(
        "SELECT r.waktu, l.batch_id, r.nama_file, l.id_str_outlet, l.detail FROM log_perubahan l "
        "LEFT JOIN riwayat_batch r ON r.id = l.batch_id "
        "WHERE l.jenis = 'PERBARUI PNAMLANG' AND l.detail LIKE '%; KOTA %->%' ORDER BY l.id DESC"), engine())
    if len(d):
        d["waktu"] = d["waktu"].map(_wib_str)
        m = d["detail"].str.extract(r";\s*KOTA\s+(.*?)\s+->\s+(.*?)(?:\s*\(periksa prefix ID\)|;\s*periksa (?:prefix ID|ID_STR_OUTLET)|;|$)")
        d.insert(4, "kota_lama", m[0])
        d.insert(5, "kota_baru", m[1])
    return d


def page_riwayat_id(st):
    """Riwayat ID_STR_OUTLET: (1) ID yang berganti, (2) nomor ID yang kosong, (3) ID tidak sesuai kota/segmen."""
    st.markdown("#### Riwayat ganti ID outlet")
    if not db_ready():
        st.info("Belum ada data.")
        return
    st.caption("Ringkasan semua perubahan ID_STR_OUTLET selama ini, bukan hanya dari data baru terakhir.")
    t1, t2, t3 = st.tabs(["Perubahan ID Outlet", "ID yang Kosong", "ID tidak sesuai kota/segmen"])
    with t1:
        ri = load_riwayat_id()
        st.markdown("**ID yang berganti karena kota/segmen berubah (tercatat di sistem)**")
        if ri.empty:
            st.caption("Belum ada ID yang berganti. Pencatatan dimulai sejak opsi ganti ID dipakai.")
        else:
            st.dataframe(ri, hide_index=True, width="stretch")
            st.download_button("Unduh (CSV)", ri.to_csv(index=False).encode("utf-8-sig"), "riwayat_ganti_id.csv", "text/csv")
        st.markdown("**Kota outlet berubah tetapi ID tidak berganti (dari log lama)**")
        lg = load_kota_berubah_id_tetap()
        if lg.empty:
            st.caption("Tidak ada catatan.")
        else:
            st.caption("Outlet dengan nama/kota diperbarui lewat keputusan PERBARUI NAMA MASTER; ID tidak berubah saat itu.")
            st.dataframe(lg, hide_index=True, width="stretch")
            st.download_button("Unduh (CSV)", lg.to_csv(index=False).encode("utf-8-sig"), "kota_berubah_id_tetap.csv", "text/csv")
    master = master_cached(st)
    with t2:
        ri = load_riwayat_id()
        lama_map = {}
        if len(ri):
            for a_, b_ in zip(ri["id_lama"], ri["id_baru"]):   # riwayat terbaru di atas: yang pertama dipakai
                lama_map.setdefault(a_, b_)
        kosong = daftar_id_kosong(master, lama_map)
        if kosong.empty:
            st.success("Tidak ada ID yang kosong: nomor urut ID_STR_OUTLET berurutan tanpa lompatan untuk setiap kombinasi segmen dan kota.")
        else:
            n_ganti = int(kosong["KETERANGAN"].str.startswith("ID lama").sum())
            st.write(f"**{len(kosong):,} ID_STR_OUTLET kosong**, {n_ganti:,} di antaranya karena ID-nya pernah diganti.")
            # st.caption("ID kosong = ID_STR_OUTLET yang nomor urutnya berada di bawah nomor tertinggi pada kelompok segmen dan kota yang sama, "
            #            "tetapi tidak dipakai outlet mana pun. Penyebab selain ID diganti belum diketahui, mis. data dihapus atau penomoran "
            #            "bawaan master awal. ID baru selalu memakai nomor setelah yang tertinggi dan tidak mengisi ID yang kosong.")
            st.dataframe(kosong, hide_index=True, width="stretch")
            st.download_button("Unduh (CSV)", kosong.to_csv(index=False).encode("utf-8-sig"), "id_str_outlet_kosong.csv", "text/csv")
    with t3:
        sal = id_tidak_sesuai(master, load_pedoman())
        if sal.empty:
            st.success("Semua ID_STR_OUTLET sesuai dengan kota dan segmen master saat ini (atau pedoman belum diunggah).")
        else:
            st.write(f"**{len(sal):,} outlet** punya ID_STR_OUTLET yang kode segmen/kotanya berbeda dari kota + segmen saat ini.")
            # st.caption("Biasanya karena kota atau segmen master diubah tanpa mengganti ID. Termasuk perubahan dari masa sebelum riwayat ID dicatat. "
            #    "ID_STR_SEHARUSNYA memakai kode yang sesuai kota + segmen saat ini dan nomor urut berikutnya setelah nomor tertinggi; "
            #    "nomor pastinya ditetapkan saat ID benar-benar diganti.")
            st.dataframe(sal, hide_index=True, width="stretch")
            st.download_button("Unduh (CSV)", sal.to_csv(index=False).encode("utf-8-sig"), "id_tidak_sesuai.csv", "text/csv")


# ------------------------------------------------------------------------------
# KOREKSI DATA MASTER (mengubah data yang SUDAH tersimpan di Neon)
# Unit edit = outlet (semua baris master ber-ID_STR_OUTLET sama): nama, kota, segmen, dan (opsional) ID mengikuti kota/segmen.
# ------------------------------------------------------------------------------

def tabel_outlet_master(m):
    """Satu baris per ID_STR_OUTLET untuk pencarian dan koreksi."""
    kc = deteksi_kolom(m, "cust_id")
    ka = deteksi_kolom(m, "alamat")
    kd = deteksi_kolom(m, "distributor")

    g = m.groupby("ID_STR_OUTLET", sort=False)

    agg = {
        "PNAMLANG_AKHIR": ("PNAMLANG_AKHIR", "first"),
        "KOTA_BARU": ("KOTA_BARU", "first"),
        "SEGMENT_BARU": ("SEGMENT_BARU", "first"),
        "JML_ROW": ("PNAMLANG_AKHIR", "size"),
    }

    if "PNAMLANG_CLEAN" in m.columns:
        agg["PNAMLANG_CLEAN"] = ("PNAMLANG_CLEAN", "first")

    if ka:
        agg["ALAMAT"] = (ka, "first")

    d = g.agg(**agg).reset_index()

    for kol, nama in ((kc, "CUST_ID"), (kd, "DISTRIBUTOR")):
        if kol:
            peta = g[kol].agg(
                lambda s: ", ".join(
                    pd.unique(s.dropna().astype(str))[:5]
                )
            )
            d[nama] = d["ID_STR_OUTLET"].map(peta)

    return d



def simpan_koreksi_master(perubahan, pedoman=None, ganti_id=False):
    """Terapkan koreksi ke master di Neon dalam satu transaksi. perubahan = list dict {id, nama, kota, segmen, lama: (nama, kota, segmen)}.
    Semua baris ber-ID_STR_OUTLET sama ikut diubah. Bila ganti_id, ID mengikuti kode segmen/kota baru dengan nomor urut berikutnya.
    Dicatat di riwayat_batch (jenis KOREKSI), log_perubahan, dan riwayat_id. Kembalikan (id batch, daftar (id_lama, id_baru))."""
    waktu = pd.Timestamp(now_wib())
    ensure_meta_tables()
    ganti, seq = [], {}
    with engine().begin() as conn:
        conn.execute(text(f"ALTER TABLE {TABLE_MASTER} ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ"))
        conn.execute(text("SELECT pg_advisory_xact_lock(:k)"), {"k": LOCK_KEY})
        kol_tbl = {c["name"] for c in inspect(conn).get_columns(TABLE_MASTER)}
        log = []
        for p in perubahan:
            id_lama, id_baru = p["id"], p["id"]
            if ganti_id and pedoman:
                pref = prefix_id(p["kota"], p["segmen"], pedoman)
                if pref and pref != prefix_dari_id(id_lama):
                    if pref not in seq:
                        ids = [r[0] for r in conn.execute(
                            text(f'SELECT DISTINCT "ID_STR_OUTLET" FROM {TABLE_MASTER} WHERE "ID_STR_OUTLET" LIKE :p'), {"p": pref + ".%"})]
                        seq[pref] = max([int(i.rsplit(".", 1)[1]) for i in ids if i.rsplit(".", 1)[1].isdigit()] or [0])
                    seq[pref] += 1
                    id_baru = f"{pref}.{seq[pref]}"
            set_sql = '"PNAMLANG_AKHIR" = :n, "KOTA_BARU" = :k, "ID_STR_OUTLET" = :i, updated_at = :w'
            par = {"n": p["nama"], "k": p["kota"], "i": id_baru, "w": waktu, "lama": id_lama}
            if "SEGMENT_BARU" in kol_tbl:
                set_sql += ', "SEGMENT_BARU" = :s'
                par["s"] = p["segmen"]
            r = conn.execute(text(f'UPDATE {TABLE_MASTER} SET {set_sql} WHERE "ID_STR_OUTLET" = :lama'), par)
            if r.rowcount == 0:
                raise ValueError(f"Outlet {id_lama} tidak ditemukan di master (mungkin sudah berubah). Muat ulang halaman.")
            p["jml_row"], p["id_baru"] = r.rowcount, id_baru
            nl, kl, sl = p["lama"]
            log.append({"jenis": "KOREKSI MASTER", "id_str_outlet": id_baru,
                        "detail": (f"[Koreksi Data Master] '{nl}' / {kl} / {sl} -> '{p['nama']}' / {p['kota']} / {p['segmen']}"
                                   + (f"; ID {id_lama} -> {id_baru}" if id_baru != id_lama else "") + f"; {r.rowcount} baris master")})
            if id_baru != id_lama:
                ganti.append((id_lama, id_baru))
        bid = conn.execute(text("INSERT INTO riwayat_batch (batch_week, nama_file, hash_file, ringkasan, jenis) "
                                "VALUES (:b, :n, :h, :r, 'KOREKSI') RETURNING id"),
                           {"b": minggu_default(), "n": "KOREKSI MANUAL", "h": uuid.uuid4().hex,
                            "r": f"{len(perubahan)} outlet dikoreksi; ID berganti: {len(ganti)}"}).scalar()
        conn.execute(text("INSERT INTO log_perubahan (batch_id, jenis, id_str_outlet, detail) VALUES (:b, :j, :i, :d)"),
                     [{"b": bid, "j": x["jenis"], "i": x["id_str_outlet"], "d": x["detail"]} for x in log])
        idc = [p for p in perubahan if p["id_baru"] != p["id"]]
        if idc:
            conn.execute(text(
                "INSERT INTO riwayat_id (batch_id, id_lama, id_baru, pnamlang_lama, pnamlang_baru, kota_lama, kota_baru, "
                "segmen_lama, segmen_baru, sebab, jml_row, cust_id, nama_file) VALUES (:b, :il, :ib, :nl, :nb, :kl, :kb, :sl, :sb, "
                ":sebab, :jr, '', 'KOREKSI MANUAL')"),
                [{"b": bid, "il": p["id"], "ib": p["id_baru"], "nl": p["lama"][0], "nb": p["nama"], "kl": p["lama"][1], "kb": p["kota"],
                  "sl": p["lama"][2], "sb": p["segmen"], "sebab": "koreksi manual", "jr": int(p["jml_row"])} for p in idc])
    _st.cache_data.clear()
    return bid, ganti



def page_koreksi(st):
    """Pencarian dan koreksi data master."""
    ss = st.session_state

    st.subheader("Koreksi Data Master")
    st.caption(
        "Cari outlet berdasarkan nama, ID, kota, segmen, atau alamat. "
        "Isi satu atau beberapa kolom sesuai kebutuhan."
    )

    if ss.get("kor_ok"):
        st.success(ss.pop("kor_ok"))

    if not db_ready():
        st.info("Master belum ada di database.")
        return

    m = master_cached(st)
    ver = ss["master_cache"][0]

    kc = ss.get("kor_cache")
    if not kc or kc[0] != ver:
        with st.spinner("Menyiapkan data master..."):
            ss["kor_cache"] = (ver, tabel_outlet_master(m))

    outlet = ss["kor_cache"][1]

    # Reset pencarian
    def reset_kor():
        for k in (
            "kor_nama_cari",
            "kor_id_cari",
            "kor_clean_cari",
            "kor_kota_cari",
            "kor_segmen_cari",
            "kor_alamat_cari",
        ):
            st.session_state[k] = ""

        st.session_state["kor_cari"] = False
        st.session_state.pop("kor_ok_cek", None)

    st.button(
        "Reset Pencarian",
        key="kor_reset",
        on_click=reset_kor
    )

    # Form pencarian
    with st.form("form_cari_koreksi"):
        st.markdown("### Cari Data Master")

        nama = st.text_input(
            "PNAMLANG_AKHIR",
            key="kor_nama_cari",
            placeholder="Masukkan nama outlet..."
        )

        st.markdown("**Filter tambahan (Opsional)**")

        c1, c2 = st.columns(2)

        with c1:
            id_cari = st.text_input(
                "ID_STR_OUTLET",
                key="kor_id_cari",
                placeholder="Masukkan ID outlet"
            )

            clean_cari = st.text_input(
                "PNAMLANG_CLEAN",
                key="kor_clean_cari",
                placeholder="Masukkan nama cleansing"
            )

            kota = st.text_input(
                "KOTA_BARU",
                key="kor_kota_cari",
                placeholder="Masukkan kota"
            )

        with c2:
            segmen = st.text_input(
                "SEGMENT_BARU",
                key="kor_segmen_cari",
                placeholder="Masukkan segmen"
            )

            alamat = st.text_input(
                "ALAMAT",
                key="kor_alamat_cari",
                placeholder="Masukkan alamat"
            )

        cari = st.form_submit_button(
            "Cari Data",
            type="primary",
            width="stretch"
        )

    if cari:
        ss["kor_cari"] = True
        ss.pop("kor_ok_cek", None)

    if not ss.get("kor_cari"):
        st.info("Masukkan kata kunci pencarian, lalu tekan Cari Data.")
        return

    # Filter otomatis: beberapa kolom menggunakan logika AND.
    hasil = outlet.copy()

    filter_cari = {
        "PNAMLANG_AKHIR": nama,
        "ID_STR_OUTLET": id_cari,
        "PNAMLANG_CLEAN": clean_cari,
        "KOTA_BARU": kota,
        "SEGMENT_BARU": segmen,
        "ALAMAT": alamat,
    }

    for kolom, nilai in filter_cari.items():
        if nilai and kolom in hasil.columns:
            mask = (
                hasil[kolom]
                .fillna("")
                .astype(str)
                .str.contains(
                    nilai.strip(),
                    case=False,
                    regex=False
                )
            )
            hasil = hasil[mask]

    st.divider()
    st.write(
        f"**Hasil pencarian: {len(hasil):,} outlet** "
        f"dari {len(outlet):,} outlet."
    )

    if len(hasil) == 0:
        st.warning("Data outlet tidak ditemukan.")
        return

    BATAS = 300

    if len(hasil) > BATAS:
        st.info(
            f"Menampilkan {BATAS} outlet pertama. "
            "Tambahkan filter agar hasil lebih spesifik."
        )

    t0 = hasil.head(BATAS).copy()

    for c in ("KOTA_BARU", "SEGMENT_BARU"):
        t0[c] = t0[c].map(
            lambda v: v if _t(v) else None
        ).astype(object)

    t0 = t0.set_index("ID_STR_OUTLET", drop=False)

    pedoman = load_pedoman()

    opsi_k = opsi_kota_ped(
        pedoman,
        t0["KOTA_BARU"].dropna()
    )

    cfg = {
        "PNAMLANG_AKHIR": st.column_config.TextColumn(
            "PNAMLANG_AKHIR (edit)"
        ),
        "KOTA_BARU": (
            st.column_config.SelectboxColumn(
                "KOTA_BARU (pilih)",
                options=opsi_k
            )
            if opsi_k
            else st.column_config.TextColumn("KOTA_BARU (edit)")
        ),
        "SEGMENT_BARU": col_segment(
            st,
            opsi_segment(t0["SEGMENT_BARU"].dropna())
        ),
        "JML_ROW": st.column_config.NumberColumn(
            "JML_ROW",
            format="%d"
        ),
    }

    kolom_edit = [
        "PNAMLANG_AKHIR",
        "KOTA_BARU",
        "SEGMENT_BARU",
    ]

    kunci = int(
        pd.util.hash_pandas_object(
            t0["ID_STR_OUTLET"],
            index=False
        ).sum()
    )

    ed = st.data_editor(
        t0,
        key=f"kor_ed_{ver}_{kunci}",
        hide_index=True,
        width="stretch",
        column_config=cfg,
        disabled=[
            c for c in t0.columns
            if c not in kolom_edit
        ],
    )

    perubahan = []
    masalah = []

    for id_ in ed.index:
        a = t0.loc[id_]
        b = ed.loc[id_]

        lama = (
            _t(a["PNAMLANG_AKHIR"]).strip(),
            _s(a["KOTA_BARU"]),
            _s(a["SEGMENT_BARU"]),
        )

        baru = (
            _t(b["PNAMLANG_AKHIR"]).strip(),
            _s(b["KOTA_BARU"]),
            _s(b["SEGMENT_BARU"]),
        )

        if lama == baru:
            continue

        if not baru[0]:
            masalah.append(
                f"{id_}: nama tidak boleh kosong."
            )
            continue

        perubahan.append({
            "id": id_,
            "nama": baru[0],
            "kota": baru[1] or None,
            "segmen": baru[2] or None,
            "lama": (
                _t(a["PNAMLANG_AKHIR"]),
                _t(a["KOTA_BARU"]),
                _t(a["SEGMENT_BARU"]),
            ),
        })

    for x in masalah:
        st.error(x)

    if not perubahan:
        st.caption("Belum ada perubahan.")
        return

    ganti_id = st.checkbox(
        "ID_STR_OUTLET ikut diganti bila kota/segmen berubah",
        value=False,
        key="kor_ganti_id",
        disabled=not pedoman,
        help=(
            "Jika aktif, ID dibuat ulang mengikuti kode pedoman "
            "dan riwayat perubahan ID dicatat."
        ),
    )

    prev = pd.DataFrame([{
        "ID_STR_OUTLET": p["id"],
        "NAMA_LAMA": p["lama"][0],
        "NAMA_BARU": p["nama"],
        "KOTA_LAMA": p["lama"][1],
        "KOTA_BARU": _t(p["kota"]),
        "SEGMEN_LAMA": p["lama"][2],
        "SEGMEN_BARU": _t(p["segmen"]),
        "KODE_ID_BARU": (
            prefix_id(p["kota"], p["segmen"], pedoman)
            or "tidak ditemukan di pedoman"
        ) if (ganti_id and pedoman) else "",
    } for p in perubahan])

    st.write(f"**{len(perubahan)} outlet akan diubah:**")
    st.dataframe(prev, hide_index=True, width="stretch")

    if pedoman:
        tak_dikenal = [
            p["id"] for p in perubahan
            if (
                p["kota"]
                and _norm_kab(p["kota"]) not in pedoman["wil"]
            )
            or (
                p["segmen"]
                and _s(p["segmen"]) not in pedoman["seg"]
            )
        ]

        if tak_dikenal:
            st.warning(
                f"{len(tak_dikenal)} outlet memakai kota/segmen "
                "yang tidak ada di pedoman."
            )

    ok = st.checkbox(
        "Saya sudah memeriksa perubahan dan siap menyimpannya.",
        key="kor_ok_cek"
    )

    if st.button(
        "Simpan Koreksi ke Master",
        type="primary",
        disabled=not ok or bool(masalah)
    ):
        try:
            with st.spinner("Menyimpan koreksi..."):
                bid, ganti = simpan_koreksi_master(
                    perubahan,
                    pedoman,
                    ganti_id
                )

        except Exception as e:
            st.error(f"Gagal menyimpan: {e}")
            return

        ss.pop("kor_cache", None)
        ss.pop("kor_ok_cek", None)
        ss["kor_ok"] = (
            f"Koreksi tersimpan (riwayat #{bid}): "
            f"{len(perubahan)} outlet diubah"
            + (
                f", {len(ganti)} ID berganti."
                if ganti else "."
            )
        )

        if ss.get("tahap") and not ss.get("saved"):
            ss["kor_ok"] += (
                " Master berubah: bila ada pekerjaan Update Data Baru "
                "yang belum disimpan, jalankan ulang cleansing."
            )

        st.rerun()



def main():
    import streamlit as st

    st.set_page_config(page_title="MDM Automation", layout="wide")
    st.title("Master Data Management (MDM) Automation")
    try:
        with engine().connect() as c:
            c.execute(text("SELECT 1"))
        ensure_meta_tables()
    except Exception as e:
        st.error(f"Tidak dapat terhubung ke database Neon: {e}")
        st.info("Periksa DATABASE_URL di Settings > Secrets (harus memuat ?sslmode=require).")
        st.stop()
    # Hanya 2 menu utama. Pedoman, wilayah, dan master awal ada di "Update Data Baru > Data pendukung";
    # riwayat ganti ID dan riwayat lainnya ada di "Riwayat & Unduh".
    sesi_awal(st)
    menu = st.sidebar.radio("Menu", ["Update Data Baru", "Koreksi Data Master", "Riwayat & Unduh"], key="menu_utama")
    bagian = None
    if menu == "Riwayat & Unduh":   # rincian menu ada tepat di bawah menu utama
        bagian = st.sidebar.radio("Rincian Riwayat & Unduh", BAGIAN_RIWAYAT, key="riwayat_bagian",
                                  format_func=lambda b: "   ↳ " + b)
    st.sidebar.caption("Database: Neon PostgreSQL")
    sidebar_draft(st)
    if menu == "Update Data Baru":
        page_update(st)
    elif menu == "Koreksi Data Master":
        page_koreksi(st)
    else:
        page_riwayat(st, bagian)


if __name__ == "__main__":
    main()
