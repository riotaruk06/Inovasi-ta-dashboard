# -*- coding: utf-8 -*-
import os
import re
import json
import tempfile
from datetime import datetime

import docx
from docx.oxml.ns import qn
import pandas as pd
import altair as alt
import streamlit as st

LOCAL_DOCX = "skripsi progress taruk.docx"
LOCAL_PEDOMAN_PDF = "Pedoman Tugas Akhir Tahun 2024.pdf"
MANUAL_STATE_FILE = "status_manual.json"

st.set_page_config(
    page_title="INOVASI-TA | Monitoring & Audit Skripsi",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .ios-banner {
        background: linear-gradient(90deg, #0F294A 0%, #1E4E8C 100%);
        padding: 18px 24px;
        border-radius: 10px;
        color: white;
        margin-bottom: 16px;
    }
    .ios-banner h2 { margin: 0; font-size: 24px; letter-spacing: 0.5px; }
    .ios-banner p  { margin: 4px 0 0 0; font-size: 13px; color: #D6E4F0; }
    </style>
    """,
    unsafe_allow_html=True,
)


def extract_segments(doc):
    idx_bab1 = 0
    idx_bab2 = len(doc.paragraphs)
    idx_bab3 = len(doc.paragraphs)
    idx_dp = len(doc.paragraphs)

    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip().upper()
        if t.startswith("BAB I.") or t == "BAB I PENDAHULUAN":
            idx_bab1 = i
        elif t.startswith("BAB II.") or t == "BAB II TINJAUAN PUSTAKA":
            idx_bab2 = i
        elif t.startswith("BAB III") and idx_bab3 == len(doc.paragraphs):
            idx_bab3 = i
        elif t == "DAFTAR PUSTAKA":
            idx_dp = i

    def collect(start, end, label):
        return [
            (label, f"P{i+1}", doc.paragraphs[i].text)
            for i in range(start, end)
            if doc.paragraphs[i].text.strip()
        ]

    awal = collect(0, idx_bab1, "Bagian Awal")
    bab1 = collect(idx_bab1, idx_bab2, "Bab I")
    bab2 = collect(idx_bab2, idx_bab3, "Bab II")
    dp = collect(idx_dp, len(doc.paragraphs), "Daftar Pustaka")

    tbl_items = []
    for t_idx, tbl in enumerate(doc.tables[:11], start=1):
        for r_idx, row in enumerate(tbl.rows, start=1):
            for c_idx, cell in enumerate(row.cells, start=1):
                ctxt = cell.text.strip()
                if ctxt:
                    bab_lbl = "Bab I" if t_idx <= 2 else "Bab II"
                    tbl_items.append((bab_lbl, f"Tabel#{t_idx} B{r_idx}K{c_idx}", ctxt))

    return {
        "idx": (idx_bab1, idx_bab2, idx_bab3, idx_dp),
        "awal": awal,
        "bab1": bab1,
        "bab2": bab2,
        "dp": dp,
        "b12_all": bab1 + bab2 + tbl_items,
    }


def make_snippet(text, start, end, radius=36):
    s = max(0, start - radius)
    e = min(len(text), end + radius)
    snip = text[s:e].replace("\n", " ").strip()
    return ("..." if s > 0 else "") + snip + ("..." if e < len(text) else "")


def run_audit_from_path(docx_path, manual_state):
    doc = docx.Document(docx_path)
    segs = extract_segments(doc)
    idx_bab1, idx_bab2, idx_bab3, idx_dp = segs["idx"]

    checklist = []

    # 1. Kertas A4
    non_a4 = [
        f"Sec {i}"
        for i, s in enumerate(doc.sections, 1)
        if {round(s.page_width.cm, 1), round(s.page_height.cm, 1)} != {21.0, 29.7}
    ]
    checklist.append({
        "ID": "PED-01", "Bagian": "Bagian Awal", "Kategori": "Tata Letak & Pedoman 2024",
        "Parameter": "Ukuran Kertas A4 (21,0 x 29,7 cm)",
        "Hasil": "Semua section A4" if not non_a4 else f"Non-A4 di {', '.join(non_a4)}",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not non_a4 else "PERLU PERBAIKAN",
        "Panduan": "Layout -> Size -> pilih A4 untuk seluruh dokumen."
    })

    # 2. Margin 3 - 2.5 - 3 - 2.5
    bad_m = []
    for i, s in enumerate(doc.sections, 1):
        m = (round(s.top_margin.cm, 2), round(s.bottom_margin.cm, 2),
             round(s.left_margin.cm, 2), round(s.right_margin.cm, 2))
        if m != (3.0, 2.5, 3.0, 2.5):
            bad_m.append(f"Sec {i} {m}")
    checklist.append({
        "ID": "PED-02", "Bagian": "Bagian Awal", "Kategori": "Tata Letak & Pedoman 2024",
        "Parameter": "Margin 3,0 (Atas) - 2,5 (Bawah) - 3,0 (Kiri) - 2,5 (Kanan) cm",
        "Hasil": "Semua section sesuai" if not bad_m else f"Salah di {len(bad_m)} section, misal {bad_m[0]}",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not bad_m else "PERLU PERBAIKAN",
        "Panduan": "Layout -> Margins -> Custom Margins -> 3 / 2.5 / 3 / 2.5 -> Apply to Whole document."
    })

    # 3. Nomor halaman Romawi
    sec1_pg = doc.sections[0]._sectPr.find(qn("w:pgNumType"))
    sec1_fmt = sec1_pg.get(qn("w:fmt")) if sec1_pg is not None else None
    has_roman = (sec1_fmt == "lowerRoman")
    checklist.append({
        "ID": "PED-03", "Bagian": "Bagian Awal", "Kategori": "Tata Letak & Pedoman 2024",
        "Parameter": "Nomor Halaman Romawi (Bagian Awal) & Arab mulai 1 (Bab I)",
        "Hasil": "Format Romawi & Arab terpisah" if has_roman else "Bagian awal masih angka Arab, Bab I belum mulai dari 1",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if has_roman else "PERLU PERBAIKAN",
        "Panduan": "Pasang Section Break sebelum BAB I -> format Romawi (i, ii) di awal & Arab mulai 1 di Bab I."
    })

    # 4. Urutan Pernyataan Keaslian sebelum Pengesahan
    pos_peng = next((i for i, p in enumerate(doc.paragraphs[:idx_bab1]) if "HALAMAN PENGESAHAN" in p.text.upper()), 999)
    pos_keas = next((i for i, p in enumerate(doc.paragraphs[:idx_bab1]) if "PERNYATAAN KEASLIAN" in p.text.upper()), 999)
    order_ok = pos_keas < pos_peng
    checklist.append({
        "ID": "PED-04", "Bagian": "Bagian Awal", "Kategori": "Struktur & Anonimitas",
        "Parameter": "Urutan Bagian Awal (Pernyataan Keaslian sebelum Pengesahan)",
        "Hasil": "Urutan sesuai Pedoman 2024" if order_ok else "Halaman Pengesahan masih di depan Pernyataan Keaslian",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if order_ok else "PERLU PERBAIKAN",
        "Panduan": "Tukar posisi Pernyataan Keaslian ke sebelum Halaman Pengesahan, lalu update Daftar Isi."
    })

    # 5. Koma gelar di Pengesahan
    awal_txt = "\n".join(x[2] for x in segs["awal"])
    gelar_bad = ("Pratama M.Kom" in awal_txt) or ("Pratama M.Si" in awal_txt)
    checklist.append({
        "ID": "PED-05", "Bagian": "Bagian Awal", "Kategori": "Struktur & Anonimitas",
        "Parameter": "Tanda Koma Sebelum Gelar di Halaman Pengesahan",
        "Hasil": "Penulisan gelar sudah rapi" if not gelar_bad else "Masih ada nama dosen tanpa koma sebelum gelar M.Kom./M.Si.",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not gelar_bad else "PERLU PERBAIKAN",
        "Panduan": "Tambahkan tanda koma sebelum gelar M.Kom. dan M.Si."
    })

    # 6. Anonimitas PT XYZ & IQQA
    leaks = []
    for bab, loc, txt in segs["b12_all"]:
        for kw in ["Pertamina", "IQAD", "Integrated Quantity Assurance Downstream"]:
            if re.search(r"\b" + re.escape(kw) + r"\b", txt, re.IGNORECASE):
                leaks.append(f"{kw} ({bab})")
    checklist.append({
        "ID": "PED-06", "Bagian": "Bab I", "Kategori": "Struktur & Anonimitas",
        "Parameter": "Anonimitas PT XYZ & Konsistensi Fungsi IQQA (0 'Pertamina' / 'IQAD')",
        "Hasil": "Bersih (0 kebocoran)" if not leaks else f"Ditemukan {len(leaks)} kemunculan: {', '.join(leaks[:3])}",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not leaks else "PERLU PERBAIKAN",
        "Panduan": "Ganti 'Pertamina' -> 'PT XYZ' dan 'subfungsi IQAD' -> 'fungsi IQQA'."
    })

    # 7. Posisi judul tabel di atas
    body_elems = list(doc.element.body)
    tbl_below = []
    for b_idx, el in enumerate(body_elems):
        if el.tag.endswith("}tbl"):
            for nxt in body_elems[b_idx + 1 : b_idx + 3]:
                if nxt.tag.endswith("}p"):
                    ntxt = "".join(nxt.itertext()).strip()
                    if re.match(r"^Tabel\s+\d+", ntxt):
                        tbl_below.append(ntxt[:30])
                    break
    checklist.append({
        "ID": "PED-07", "Bagian": "Bab I & II", "Kategori": "Tabel, Gambar & Persamaan",
        "Parameter": "Posisi Judul Tabel Wajib di Atas Tabel (Rata Kiri)",
        "Hasil": "Semua judul tabel di atas" if not tbl_below else f"{len(tbl_below)} judul tabel masih di bawah tabel",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not tbl_below else "PERLU PERBAIKAN",
        "Panduan": "Pindahkan judul Tabel 1.1 dan Tabel 2.1 s.d. 2.4 ke atas tabel."
    })

    # 8. Spasi caption
    bad_caps = [
        txt.strip()[:25]
        for _, _, txt in segs["awal"] + segs["bab1"] + segs["bab2"]
        if re.match(r"^(Tabel|Gambar)\s+\d+\.\s+\d+", txt.strip())
    ]
    checklist.append({
        "ID": "PED-08", "Bagian": "Bab I & II", "Kategori": "Tabel, Gambar & Persamaan",
        "Parameter": "Format Nomor Caption Rapat (Tabel 1.1 / Gambar 1.1)",
        "Hasil": "Semua caption rapat" if not bad_caps else f"{len(bad_caps)} caption berspasi berlebih (misal: {bad_caps[0]})",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not bad_caps else "PERLU PERBAIKAN",
        "Panduan": "Hapus spasi setelah titik pada caption lalu Update Field Daftar Tabel/Gambar."
    })

    # 9. Gambar 2.7 & 2.8
    miss_img = []
    for g_lbl in ["Gambar 2. 7", "Gambar 2.7", "Gambar 2. 8", "Gambar 2.8"]:
        for i in range(idx_bab2, idx_bab3):
            if doc.paragraphs[i].text.strip().startswith(g_lbl):
                has_pic = any(
                    ("w:drawing" in doc.paragraphs[k]._element.xml)
                    or ("v:imagedata" in doc.paragraphs[k]._element.xml)
                    for k in range(max(idx_bab2, i - 2), i + 1)
                )
                if not has_pic:
                    miss_img.append(doc.paragraphs[i].text.strip()[:30])
    checklist.append({
        "ID": "PED-09", "Bagian": "Bab II", "Kategori": "Tabel, Gambar & Persamaan",
        "Parameter": "Kelengkapan Visual Gambar 2.7 & Gambar 2.8",
        "Hasil": "Semua gambar terpasang" if not miss_img else f"Gambar kosong: {', '.join(miss_img)}",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not miss_img else "PERLU PERBAIKAN",
        "Panduan": "Sisipkan ulang ilustrasi Gambar 2.7 dan Gambar 2.8."
    })

    # 10. Subbab 2.11 Penelitian Terdahulu
    bab2_txt = "\n".join(x[2] for x in segs["bab2"])
    old_kating = any(k in bab2_txt for k in ["K-Medoids", "K-Means", "Sulawesi Selatan", "Provinsi Riau"])
    checklist.append({
        "ID": "PED-10", "Bagian": "Bab II", "Kategori": "Tabel, Gambar & Persamaan",
        "Parameter": "Subbab 2.11 Penelitian Terdahulu (Bukan Draf Kating)",
        "Hasil": "Sudah relevan dengan topik TA" if not old_kating else "Masih berisi tabel K-Medoids / sekolah Riau",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if not old_kating else "PERLU PERBAIKAN",
        "Panduan": "Ganti dengan 5-7 jurnal Supply Loss, Text Mining, & AHP dan ubah ke Tabel 2.10."
    })

    # 11. Nomor persamaan
    has_eq = bool(re.search(r"\(2\.1\)", bab2_txt))
    checklist.append({
        "ID": "PED-11", "Bagian": "Bab II", "Kategori": "Tabel, Gambar & Persamaan",
        "Parameter": "Penomoran Persamaan Matematika ((2.1), (2.2), dst.)",
        "Hasil": "Nomor persamaan terdeteksi" if has_eq else "Belum ada nomor persamaan (2.1) dst.",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if has_eq else "PERLU PERBAIKAN",
        "Panduan": "Beri nomor (2.1)-(2.4) pada rumus R1-R4 dan (2.5)-(2.12) pada rumus AHP."
    })

    # 12. Daftar Pustaka >= 20 unik & bebas duplikat
    dp_list = [x[2].strip() for x in segs["dp"] if x[2].strip() not in ("DAFTAR PUSTAKA", "LAMPIRAN")]
    dup_cnt = len(dp_list) - len(set(dp_list))
    dp_ok = (len(set(dp_list)) >= 20) and (dup_cnt == 0)
    checklist.append({
        "ID": "PED-12", "Bagian": "Daftar Pustaka", "Kategori": "Sitasi & Daftar Pustaka",
        "Parameter": "Minimal 20 Referensi Unik & Bebas Duplikat",
        "Hasil": f"{len(set(dp_list))} referensi unik (0 duplikat)" if dp_ok else f"{len(dp_list)} baris ({dup_cnt} duplikat terdeteksi)",
        "Metode": "OTOMATIS", "Status": "SUDAH BAGUS" if dp_ok else "PERLU PERBAIKAN",
        "Panduan": "Hapus blok bibliografi ganda di bawah Zulkipli et al., lalu Refresh Mendeley."
    })

    # Item Cek Manual (Checkbox)
    manual_defs = [
        ("MAN-01", "Bab II", "Tabel, Gambar & Persamaan", "Blur/Sensor Logo Perusahaan pada Gambar 2.12 (Dashboard IOS)",
         "Samar/tutup logo PERTAMINA & PIEDCC di pojok kanan atas gambar."),
        ("MAN-02", "Bab II", "Tabel, Gambar & Persamaan", "Crop Bersih Gambar 2.5 & Gambar 2.16 dari Header Buku Asli",
         "Buang teks 'FIGURE 11.2' (Gbr 2.5) dan 'of the AHP 5' (Gbr 2.16)."),
        ("MAN-03", "Bab II", "Tabel, Gambar & Persamaan", "Cantumkan Sumber Sitasi pada Caption Gambar 2.2 s.d. 2.17",
         "Tambahkan (Penulis, Tahun) di akhir judul setiap gambar kutipan."),
        ("MAN-04", "Daftar Pustaka", "Sitasi & Daftar Pustaka", "Perbaikan Metadata Rusak di Mendeley (10+ Entri)",
         "Betulkan kolom Author, Title, dan Journal di Mendeley lalu Refresh Word."),
        ("MAN-05", "Bagian Awal", "Struktur & Anonimitas", "Konfirmasi Panjang Judul Skripsi dengan Pembimbing",
         "Pastikan ke Pembimbing apakah judul tetap atau dipadatkan ke <=15 kata inti."),
    ]
    for mid, mbag, mkat, mpar, mpan in manual_defs:
        is_done = bool(manual_state.get(mid, False))
        checklist.append({
            "ID": mid, "Bagian": mbag, "Kategori": mkat, "Parameter": mpar,
            "Hasil": "Dicentang selesai oleh penulis" if is_done else "Menunggu verifikasi visual / manual",
            "Metode": "MANUAL", "Status": "SUDAH BAGUS" if is_done else "PERLU PERBAIKAN",
            "Panduan": mpan
        })

    # RADAR TEMUAN SPESIFIK
    rules = [
        ("STR-01", "Bab I & II", "Struktur & Anonimitas", r"\bPertamina\b", "Kata 'Pertamina' masih muncul", "Ganti menjadi 'PT XYZ' / 'Dokumen Internal PT XYZ'"),
        ("STR-02", "Bab I", "Struktur & Anonimitas", r"\b(IQAD|Integrated Quantity Assurance Downstream)\b", "Masih menyebut 'subfungsi IQAD'", "Seragamkan menjadi 'fungsi IQQA'"),
        ("STR-03", "Bab II", "Struktur & Anonimitas", r"jumlah alternatifnya tidak terbatas dan multi-objective", "Definisi MADM & MODM terbalik", "MADM = alternatif terbatas; MODM = tidak terbatas"),
        ("TGP-01", "Bab I & II", "Tabel, Gambar & Persamaan", r"^(Tabel|Gambar)\s+\d+\.\s+\d+", "Spasi berlebih pada nomor Caption", "Hapus spasi setelah titik (Tabel 1.1, Gambar 1.2)"),
        ("TGP-02", "Bab II", "Tabel, Gambar & Persamaan", r"pada (Gambar|Tabel)\s*$", "Rujukan Gambar/Tabel hilang nomornya", "Lengkapi nomor ('Gambar 2.10.', 'Gambar 2.16.', 'Tabel 2.9.')"),
        ("TGP-03", "Bab II", "Tabel, Gambar & Persamaan", r"(K-Medoids|Sulawesi Selatan|Provinsi Riau)", "Subbab 2.11 masih draf kating", "Ganti ke jurnal Supply Loss/AHP (Tabel 2.10)"),
        ("TGP-04", "Bab II", "Tabel, Gambar & Persamaan", r"\bwij\b", "Simbol 'wij' vs 'ωij' tidak konsisten", "Seragamkan simbol rumus dan keterangannya"),
        ("SIT-01", "Bab II", "Sitasi & Daftar Pustaka", r"Chopra\s*&\s*Meindl\s*\(2026\)", "Salah tahun sitasi Chopra & Meindl (2026)", "Ubah menjadi Chopra & Meindl (2016)"),
        ("SIT-02", "Daftar Pustaka", "Sitasi & Daftar Pustaka", r"^(Fmea, U\.|Mada, U\. G\.|Lawe, P\.|Piya, S\..*Oman|Hatłas-sowi|Candrasmurti.*Correponding|Cardenas.*Kozine.*Kozine)", "Metadata Mendeley rusak di Daftar Pustaka", "Edit Author & Title di Mendeley lalu Refresh"),
        ("SIT-03", "Daftar Pustaka", "Sitasi & Daftar Pustaka", r"^Review of maritime transport\.", "Entri 'Review of maritime transport' tanpa penulis", "Tambahkan 'UNCTAD' sebagai Author di Mendeley"),
        ("TYP-01", "Bab I", "Typo & EYD Bab I", r"\.\s+sebagai negara kepulauan", "Huruf kecil & spasi ganda di awal kalimat", "Ubah menjadi '. Sebagai negara kepulauan'"),
        ("TYP-02", "Bab I", "Typo & EYD Bab I", r"\bmewujudukan\b", "Typo: 'mewujudukan'", "Perbaiki menjadi 'mewujudkan'"),
        ("TYP-03", "Bab I & II", "Typo & EYD Bab I", r"\bdi (dukung|izinkan|distribusikan|evaluasi)\b", "Awalan 'di-' dipisah ('di dukung', 'di izinkan', dll.)", "Gabungkan: didukung, diizinkan, didistribusikan, dievaluasi"),
        ("TYP-04", "Bab I", "Typo & EYD Bab I", r"manajemen awal kapal", "Typo makna: 'manajemen awal kapal'", "Ubah menjadi 'manajemen awak kapal'"),
        ("TYP-05", "Bab I", "Typo & EYD Bab I", r"\b(yan signifikan|Jangkuan)\b", "Typo: 'yan signifikan' / 'Jangkuan'", "Ubah menjadi 'yang signifikan' / 'Jangkauan'"),
        ("TYP-06", "Bab I", "Typo & EYD Bab I", r"\bBernama\b", "Kapitalisasi salah: 'Bernama'", "Ubah menjadi 'bernama'"),
        ("TYP-07", "Bab I", "Typo & EYD Bab I", r"Artifical Intelligence", "Typo: 'Artifical Intelligence'", "Ubah menjadi 'Artificial Intelligence'"),
        ("TYP-08", "Bab I", "Typo & EYD Bab I", r"kehilangan rill", "Typo: 'kehilangan rill'", "Ubah menjadi 'kehilangan riil'"),
        ("TYP-09", "Bab I", "Typo & EYD Bab I", r"\b(Sikronisasi|sarfras|menujukkan)\b", "Typo sekitar Tabel 1.2 ('Sikronisasi', 'sarfras', 'menujukkan')", "Ubah menjadi 'Sinkronisasi', 'sarfas', 'menunjukkan'"),
        ("TYP-10", "Bab I & II", "Typo & EYD Bab I", r"\b(MCMD|MAMD|MOMD)\b", "Singkatan terbalik ('MCMD', 'MAMD', 'MOMD')", "Ganti semua dengan Ctrl+H -> MCDM, MADM, MODM"),
        ("TYP-11", "Bab I", "Typo & EYD Bab I", r"(Consistency Rasio|biaya-biaya manfaat|R3 single port maupun multiport,)", "Typo di Batasan & Manfaat", "Ubah ke 'Consistency Ratio', 'biaya-manfaat', tambah ')'"),
        ("TYP-12", "Bab II", "Typo & EYD Bab II", r"\b(manufactures|mecapai)\b", "Typo Subbab 2.1 ('manufactures', 'mecapai')", "Ubah menjadi 'manufacturers', 'mencapai'"),
        ("TYP-13", "Bab II", "Typo & EYD Bab II", r"logistik maritim hanya berfokus pada perpindahan kargo melintasi lautan secara individual, logistik maritim", "Klausa terulang ganda di Subbab 2.2.1", "Hapus klausa yang terulang"),
        ("TYP-14", "Bab II", "Typo & EYD Bab II", r"\b(Menindahkan|freight forwading|infrastrtuktur|sebagai diilustrasikan)\b", "Typo Subbab 2.2 ('Menindahkan', 'forwading', 'infrastrtuktur')", "Perbaiki: Memindahkan, freight forwarding, infrastruktur, sebagaimana"),
        ("TYP-15", "Bab II", "Typo & EYD Bab II", r"\b(konteks indonesia|kosisten|dosmetik|keterlamnbatan)\b", "Typo Subbab 2.3 ('kosisten', 'dosmetik', 'keterlamnbatan')", "Perbaiki: konteks Indonesia, konsisten, domestik, keterlambatan"),
        ("TYP-16", "Bab II", "Typo & EYD Bab II", r"(manual deeping|teknologi, teknologi|karena karena|memgukur|measurement uncetainty|masa aktualnya)", "Typo & kata ganda Subbab 2.4 ('manual deeping', 'karena karena', dll.)", "Ubah ke 'manual dipping', hapus kata ganda, 'mengukur', 'uncertainty', 'massa'"),
        ("TYP-17", "Bab II", "Typo & EYD Bab II", r"(\bdann\b|\bMengapus\b|penyusutanb|\bsistemn\b|dimulai dari tahapan pemeriksaan fisik di lokasi, perkembangannya secara terbuka, dimulai dari)", "Typo & frasa dobel Subbab 2.6-2.7", "Perbaiki: dan, Menghapus, penyusutan, sistem; hapus frasa berulang"),
        ("TYP-18", "Bab II", "Typo & EYD Bab II", r"\b(insiyur|nontekniks|kerusahakan)\b", "Typo Subbab 2.8 ('insiyur', 'nontekniks', 'kerusahakan')", "Perbaiki: insinyur, nonteknis, kerusakan"),
        ("TYP-19", "Bab II", "Typo & EYD Bab II", r"(Secara struktural, sistem pengambilan keputusan tanpa menggantikan peran pertimbangan manusia\. Secara struktural|\bantribut\b|Validitas Iimiah|Kesederhaaan|di berbagai di bidang|\bditengah\b|consistency ration)", "Kalimat dobel & typo Subbab 2.9", "Hapus kalimat dobel; perbaiki: atribut, Ilmiah, Kesederhanaan, di tengah, ratio"),
        ("TYP-20", "Bab II", "Typo & EYD Bab II", r"(tingkat bahwa|\benak matriks\b|rata-rata-rata geometrik|general rangking|kriteria i terhadap j\(xji\))", "Typo Subbab 2.10 ('tingkat bahwa', 'enak matriks', 'rangking')", "Perbaiki: tingkat bawah, enam matriks, rata-rata geometrik, ranking, j (xij)"),
    ]

    radar = []
    for rid, bag, kat, pat, desc, fix in rules:
        pool = segs["dp"] if bag == "Daftar Pustaka" else segs["b12_all"]
        flags = 0 if rid in ("STR-02", "TYP-06") else re.IGNORECASE
        hits = []
        for b_name, loc, txt in pool:
            for m in re.finditer(pat, txt, flags):
                hits.append(f"[{b_name} {loc}] {make_snippet(txt, m.start(), m.end())}")
        radar.append({
            "ID": rid, "Bagian": bag, "Kategori": kat, "Temuan": desc,
            "Perbaikan": fix, "Sisa": len(hits),
            "Cuplikan": " | ".join(hits[:2]) if hits else "Bersih",
            "Status": "PERLU PERBAIKAN" if hits else "SUDAH BAGUS",
        })

    # Cek duplikat Daftar Pustaka
    seen, dups = set(), []
    for _, loc, e in segs["dp"]:
        ce = e.strip()
        if ce in ("DAFTAR PUSTAKA", "LAMPIRAN", ""):
            continue
        if ce in seen:
            dups.append(f"[{loc}] {ce[:45]}...")
        seen.add(ce)
    radar.append({
        "ID": "SIT-04", "Bagian": "Daftar Pustaka", "Kategori": "Sitasi & Daftar Pustaka",
        "Temuan": "Entri Daftar Pustaka ganda (blok bibliografi tertumpuk)",
        "Perbaikan": "Hapus blok bibliografi kedua di bawah Zulkipli lalu Refresh Mendeley",
        "Sisa": len(dups), "Cuplikan": " | ".join(dups[:2]) if dups else "Bersih",
        "Status": "PERLU PERBAIKAN" if dups else "SUDAH BAGUS",
    })

    return pd.DataFrame(checklist), pd.DataFrame(radar)


# =============================================================================
# SIDEBAR: MENU UPLOAD SKRIPSI & FILTER ALA IOS
# =============================================================================
if "manual_state" not in st.session_state:
    if os.path.exists(MANUAL_STATE_FILE):
        try:
            with open(MANUAL_STATE_FILE, "r", encoding="utf-8") as f:
                st.session_state.manual_state = json.load(f)
        except Exception:
            st.session_state.manual_state = {}
    else:
        st.session_state.manual_state = {}

with st.sidebar:
    st.header("📤 Upload Draft Skripsi")
    uploaded_docx = st.file_uploader(
        "Unggah file Word (.docx) untuk di-scan:",
        type=["docx"],
        help="File hanya dipindai sementara di memori dan tidak pernah diubah atau disimpan ke server publik.",
    )
    st.divider()
    st.header("🎛️ Filter Panel")

# Tentukan sumber file (prioritaskan hasil upload; fallback ke file lokal jika ada)
active_name = None
tmp_scan_path = None
is_temp_upload = False

if uploaded_docx is not None:
    active_name = uploaded_docx.name
    fd, tmp_scan_path = tempfile.mkstemp(suffix=".docx")
    os.close(fd)
    with open(tmp_scan_path, "wb") as f:
        f.write(uploaded_docx.getvalue())
    is_temp_upload = True
elif os.path.exists(LOCAL_DOCX):
    active_name = f"{LOCAL_DOCX} (Lokal)"
    tmp_scan_path = LOCAL_DOCX

# Header Banner
now_str = datetime.now().strftime("%d %b %Y, %H:%M:%S")
st.markdown(
    f"""
    <div class="ios-banner">
        <h2>📊 INOVASI-TA — Dashboard Audit & Monitoring Tugas Akhir</h2>
        <p>Dokumen Aktif: <b>{active_name or 'Belum ada file diunggah'}</b> &nbsp;|&nbsp; Waktu Pindai: {now_str} &nbsp;|&nbsp; Referensi: Pedoman TA PEM Akamigas 2024</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Jika belum ada file yang diunggah dan tidak ada file lokal
if tmp_scan_path is None:
    st.info("👈 Silakan unggah file draft skripsi (**.docx**) melalui menu **Upload Draft Skripsi** di panel kiri untuk memulai pemindaian otomatis.")
    st.stop()

try:
    df_ped, df_rad = run_audit_from_path(tmp_scan_path, st.session_state.manual_state)
finally:
    if is_temp_upload and tmp_scan_path and os.path.exists(tmp_scan_path):
        os.remove(tmp_scan_path)

# Lanjutan Sidebar Filter
with st.sidebar:
    all_bagian = sorted(set(df_ped["Bagian"]).union(set(df_rad["Bagian"])))
    sel_bagian = st.multiselect("Pilih Bagian / Bab", all_bagian, default=all_bagian)

    all_kat = sorted(set(df_ped["Kategori"]).union(set(df_rad["Kategori"])))
    sel_kat = st.multiselect("Pilih Kategori Audit", all_kat, default=all_kat)

    sel_status = st.radio("Filter Status", ["Semua", "PERLU PERBAIKAN", "SUDAH BAGUS"], index=0)

    if st.button("🔄 Pindai Ulang", type="primary", width="stretch"):
        st.rerun()

# Terapkan filter
f_ped = df_ped[df_ped["Bagian"].isin(sel_bagian) & df_ped["Kategori"].isin(sel_kat)].copy()
f_rad = df_rad[df_rad["Bagian"].isin(sel_bagian) & df_rad["Kategori"].isin(sel_kat)].copy()
if sel_status != "Semua":
    f_ped = f_ped[f_ped["Status"] == sel_status]
    f_rad = f_rad[f_rad["Status"] == sel_status]

# KPI Cards & Progress Bar
total_all = len(df_ped) + len(df_rad)
done_all = (df_ped["Status"] == "SUDAH BAGUS").sum() + (df_rad["Status"] == "SUDAH BAGUS").sum()
todo_all = total_all - done_all
sisa_typo = int(df_rad["Sisa"].sum())
pct_ready = done_all / total_all if total_all else 1.0

c1, c2, c3, c4 = st.columns(4)
c1.metric("Total Item Audit", f"{total_all} item")
c2.metric("Sudah Bagus", f"{done_all} item", f"{pct_ready:.1%}")
c3.metric("Perlu Perbaikan", f"{todo_all} item")
c4.metric("Sisa Titik Typo/Isu", f"{sisa_typo} titik")

st.progress(pct_ready, text=f"Kesiapan Bab I & Bab II terhadap Pedoman 2024: {pct_ready:.1%}")

# 4 Tab Utama (Sudah ada Tab Pedoman 2024)
tab1, tab2, tab3, tab4 = st.tabs([
    "📈 Ringkasan & Grafik",
    f"✅ Checklist Pedoman ({len(f_ped)})",
    f"🔎 Radar Temuan & Typo ({len(f_rad)})",
    "📖 Pedoman Skripsi 2024",
])

with tab1:
    st.subheader("Progres Perbaikan per Kategori")
    comb = pd.concat([df_ped[["Kategori", "Status"]], df_rad[["Kategori", "Status"]]], ignore_index=True)
    grp = comb.groupby(["Kategori", "Status"]).size().reset_index(name="Jumlah")

    chart = (
        alt.Chart(grp)
        .mark_bar()
        .encode(
            y=alt.Y("Kategori:N", sort="-x", title=None),
            x=alt.X("Jumlah:Q", title="Jumlah Item Audit"),
            color=alt.Color(
                "Status:N",
                scale=alt.Scale(domain=["SUDAH BAGUS", "PERLU PERBAIKAN"], range=["#2E7D32", "#C62828"]),
                legend=alt.Legend(orient="top"),
            ),
            tooltip=["Kategori", "Status", "Jumlah"],
        )
        .properties(height=300)
    )
    st.altair_chart(chart, width="stretch")

    col_ok, col_fix = st.columns(2)
    with col_ok:
        st.success(f"**Sudah Bagus ({done_all} item)** — Parameter ini sudah sesuai Pedoman 2024 atau sudah bersih dari typo.")
    with col_fix:
        st.error(f"**Perlu Perbaikan ({todo_all} item)** — Buka tab Checklist atau Radar Temuan untuk melihat lokasi detailnya.")

with tab2:
    st.subheader("Checklist Kepatuhan Pedoman Tugas Akhir 2024")
    auto_df = f_ped[f_ped["Metode"] == "OTOMATIS"][["ID", "Bagian", "Kategori", "Parameter", "Hasil", "Status", "Panduan"]]
    st.markdown("**1. Deteksi Otomatis dari File Word**")
    st.dataframe(auto_df, width="stretch", hide_index=True)

    st.markdown("**2. Verifikasi Visual / Manual (Centang Langsung di Sini)**")
    man_df = f_ped[f_ped["Metode"] == "MANUAL"]
    if man_df.empty:
        st.caption("Tidak ada item manual pada filter saat ini.")
    else:
        changed = False
        for _, row in man_df.iterrows():
            mid = row["ID"]
            curr = bool(st.session_state.manual_state.get(mid, False))
            checked = st.checkbox(f"**[{mid}] {row['Parameter']}** — _{row['Panduan']}_", value=curr, key=f"chk_{mid}")
            if checked != curr:
                st.session_state.manual_state[mid] = checked
                changed = True
        if changed:
            try:
                with open(MANUAL_STATE_FILE, "w", encoding="utf-8") as f:
                    json.dump(st.session_state.manual_state, f, indent=2, ensure_ascii=False)
            except Exception:
                pass
            st.rerun()

with tab3:
    st.subheader("Radar Temuan Spesifik (Typo, Sitasi, Anonimitas & Struktur)")
    cari = st.text_input("Cari kata kunci temuan (misal: MCMD, Pertamina, Tabel, Mendeley):", "")
    show_rad = f_rad.copy()
    if cari.strip():
        mask = show_rad.apply(lambda r: cari.lower() in " ".join(r.astype(str)).lower(), axis=1)
        show_rad = show_rad[mask]

    st.dataframe(
        show_rad[["ID", "Bagian", "Kategori", "Temuan", "Perbaikan", "Sisa", "Cuplikan", "Status"]],
        width="stretch",
        hide_index=True,
    )

with tab4:
    st.subheader("📖 Ringkasan Pedoman Tugas Akhir PEM Akamigas 2024")
    st.caption("Acuan cepat tata tulis resmi agar tidak perlu bolak-balik membuka file PDF 65 halaman.")

    pedoman_data = [
        ("Ukuran Kertas", "A4 (21,0 x 29,7 cm)", "Bab V, 5.1"),
        ("Jarak Spasi", "1,5 spasi (isi utama); 1 spasi (bagian awal & abstrak)", "Bab V, 5.2 & 5.13"),
        ("Margin Halaman", "Atas 3,0 cm | Bawah 2,5 cm | Kiri 3,0 cm | Kanan 2,5 cm", "Bab V, 5.3"),
        ("Jenis & Ukuran Huruf", "Times New Roman, Normal, 12 pt (istilah asing cetak miring/italic)", "Bab V, 5.4"),
        ("Nomor Halaman", "Bagian Awal: Romawi kecil (i, ii, iii) | Bab I–Lampiran: Arab mulai 1 (tengah bawah, 1,5 cm)", "Bab V, 5.5"),
        ("Judul Skripsi", "Maksimal 15 kata inti (tanpa kata sambung/depan) & maksimal 3 baris", "Bab V, 5.9.a"),
        ("Urutan Bagian Awal", "Cover -> Halaman Judul -> Pernyataan Keaslian -> Pengesahan -> Kata Pengantar -> Abstrak -> Daftar Isi/Tabel/Gambar", "Bab IV, 4.1"),
        ("Penulisan Tabel", "Nomor & Judul di ATAS tabel, rata kiri, nomor dicetak tebal (Tabel 1.1). Angka rata kanan, teks rata kiri.", "Bab V, 5.6.f"),
        ("Penulisan Gambar", "Nomor & Judul di BAWAH gambar, rata kiri, nomor dicetak tebal (Gambar 1.1). Wajib cantumkan sumber jika kutipan.", "Bab V, 5.6.g & 5.8"),
        ("Persamaan Matematika", "Dinomori dua angka Arab dalam kurung di sisi kanan, misal (2.1), (2.2).", "Bab II, hal. 8"),
        ("Syarat Referensi & Similarity", "Minimal 20 referensi (keterbaruan 10 tahun terakhir, gaya APA/IEEE); Similarity Index maksimal 25%.", "Bab III & IV, 4.3"),
    ]
    st.dataframe(
        pd.DataFrame(pedoman_data, columns=["Aspek Tata Tulis", "Ketentuan Resmi Pedoman 2024", "Rujukan"]),
        width="stretch",
        hide_index=True,
    )

    if os.path.exists(LOCAL_PEDOMAN_PDF):
        with open(LOCAL_PEDOMAN_PDF, "rb") as pdf_f:
            st.download_button(
                "📥 Unduh PDF Lengkap Pedoman TA PEM Akamigas 2024",
                data=pdf_f.read(),
                file_name=LOCAL_PEDOMAN_PDF,
                mime="application/pdf",
            )