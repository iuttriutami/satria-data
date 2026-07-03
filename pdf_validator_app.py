"""
PDF Format & Word Count Validator
==================================
Aplikasi Streamlit MANDIRI (tidak butuh Google Colab) untuk memvalidasi
naskah lomba (PDF) terhadap kriteria:
- Font: Times New Roman 12pt (persamaan matematika BOLEH pakai Cambria Math)
- Margin: 3 cm (atas, bawah, kiri, kanan)
- Jumlah kata: 2000-3000 (di luar Header/ID, Daftar Pustaka, dan Lampiran)
- Perataan: Justify
- Spasi baris: HARUS 1.5 (dihitung sebagai rasio terhadap ukuran font)

Fitur:
- Bisa upload BANYAK file PDF sekaligus, hasil direkap dalam satu tabel di layar.
- Hasil bersifat deterministik & di-cache: file yang sama selalu menghasilkan
  angka yang sama persis, dan tidak dihitung ulang jika sudah pernah dianalisis.
- Semua hasil ditampilkan LANGSUNG di halaman aplikasi (tidak ada file
  Excel/CSV yang diekspor).

Baris header/ID berulang (mis. kode naskah "SEC_(...)" yang muncul di tiap
halaman) dideteksi otomatis dan DIKELUARKAN dari SEMUA pengecekan.

--------------------------------------------------------------------------
CARA MENJALANKAN (lokal, di komputer sendiri):
    pip install streamlit pdfplumber pandas
    streamlit run pdf_validator_app.py

CARA AGAR ORANG LAIN BISA MEMAKAINYA TANPA INSTALL APA PUN
(tanpa Google Colab, tanpa coding):
    1. Upload file ini ke sebuah repo GitHub (bisa privat/publik).
    2. Buka https://share.streamlit.io -> Sign in -> "New app".
    3. Pilih repo tsb, pilih file "pdf_validator_app.py" sebagai entry point.
    4. Klik Deploy. Streamlit Cloud akan memberi Anda sebuah URL publik
       (mis. https://nama-app-anda.streamlit.app) yang bisa dibagikan ke
       siapa saja -- mereka tinggal buka link itu di browser, upload PDF,
       dan langsung lihat hasilnya. Tidak perlu install Python/Colab sama
       sekali di sisi mereka.
--------------------------------------------------------------------------
"""

import re
import io
import statistics
from collections import Counter

import streamlit as st
import pdfplumber
import pandas as pd

# ----------------------------------------------------------------------------
# KONFIGURASI KRITERIA (silakan sesuaikan dengan pedoman lomba yang berlaku)
# ----------------------------------------------------------------------------
TARGET_FONT_NAME_KEYWORDS = ["timesnewroman", "times"]
TARGET_FONT_SIZE = 12.0
FONT_SIZE_TOLERANCE = 0.5          # pt

# Font khusus PERSAMAAN MATEMATIKA yang diperbolehkan selain Times New Roman.
# Sengaja hanya "cambria math" (bukan "cambria" polos), supaya teks biasa
# yang tidak sengaja memakai font Cambria tetap dianggap pelanggaran.
ALLOWED_MATH_FONT_KEYWORDS = [
    "cambriamath", "symbol", "msam", "msbm", "euclidmathone", "euclidmathtwo", "mtextra",
]
OTHER_FONT_TOLERANCE_PCT = 2.0     # toleransi % karakter di luar Times/Math

TARGET_MARGIN_CM = 3.0
MARGIN_TOLERANCE_CM = 0.3          # toleransi pengukuran

WORD_COUNT_MIN = 2000
WORD_COUNT_MAX = 3000

# Spasi baris HARUS 1.5 -> dihitung sebagai rasio (gap antar baris / ukuran font)
LINE_SPACING_TARGET_MULTIPLIER = 1.5
LINE_SPACING_TOLERANCE_RATIO = 0.15   # rasio 1.35-1.65 dianggap OK (setara ±1.8pt @12pt)

# Heading yang menandai batas bagian yang DIKECUALIKAN dari word count
EXCLUDE_SECTION_HEADINGS = [
    r"daftar\s+pustaka",
    r"lampiran",
    r"appendix",
]

CM_TO_PT = 28.3465  # 1 cm = 28.3465 pt (72 pt / inch, 2.54 cm / inch)


def _norm(name):
    return name.lower().replace(" ", "").replace("-", "")


# ----------------------------------------------------------------------------
# EKSTRAKSI DATA DARI PDF
# ----------------------------------------------------------------------------
def extract_pdf_data(file_bytes):
    """Ekstrak char-level data, ukuran halaman, dan teks per halaman menggunakan pdfplumber."""
    pages_data = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for i, page in enumerate(pdf.pages):
            chars = page.chars  # list of dict: text, fontname, size, x0, x1, top, bottom, ...
            text = page.extract_text() or ""
            pages_data.append({
                "page_number": i + 1,
                "width": page.width,
                "height": page.height,
                "chars": chars,
                "text": text,
            })
    return pages_data


# ----------------------------------------------------------------------------
# DETEKSI & PENGECUALIAN BARIS HEADER/ID DARI SEMUA PENGECEKAN
# ----------------------------------------------------------------------------
def detect_header_lines(pages_data, manual_pattern=""):
    """Deteksi baris ID/header berulang (mis. kode naskah) yang muncul di hampir tiap halaman."""
    full_lines = [l for p in pages_data for l in p["text"].split("\n")]
    line_counter = Counter(l.strip() for l in full_lines if l.strip())
    n_pages = len(pages_data)
    auto_header_lines = {
        l for l, c in line_counter.items()
        if c >= max(2, n_pages - 1) and len(l) < 60
    }
    if manual_pattern and manual_pattern.strip():
        auto_header_lines.add(manual_pattern.strip())
    return auto_header_lines


def filter_out_header_chars(pages_data, header_lines):
    """Salinan pages_data dengan karakter pada baris header/ID DIBUANG, sehingga
    tidak ikut memengaruhi pengecekan font, margin, spasi, dan perataan."""
    filtered_pages = []
    for page in pages_data:
        chars = [c for c in page["chars"] if c["text"].strip() != ""]
        lines = {}
        for c in chars:
            lines.setdefault(round(c["top"], 0), []).append(c)
        keep_chars = []
        for _, chs in lines.items():
            chs_sorted = sorted(chs, key=lambda c: c["x0"])
            line_text = "".join(c["text"] for c in chs_sorted).strip()
            if line_text in header_lines:
                continue
            keep_chars.extend(chs)
        new_page = dict(page)
        new_page["chars"] = keep_chars
        filtered_pages.append(new_page)
    return filtered_pages


# ----------------------------------------------------------------------------
# 1. CEK FONT & UKURAN FONT (dengan pengecualian font matematika)
# ----------------------------------------------------------------------------
def check_font(pages_data):
    """pages_data di sini sudah harus TANPA karakter header/ID."""
    font_counter = Counter()
    for page in pages_data:
        for ch in page["chars"]:
            if ch["text"].strip() == "":
                continue
            font_counter[ch["fontname"]] += 1

    if not font_counter:
        return {
            "font_ok": False, "size_ok": False, "dominant_size": None,
            "times_pct": 0, "math_pct": 0, "other_pct": 100,
            "other_fonts_detail": {}, "font_distribution": {},
        }

    total_chars = sum(font_counter.values())

    times_n = sum(c for f, c in font_counter.items()
                  if any(k in _norm(f) for k in TARGET_FONT_NAME_KEYWORDS))
    math_n = sum(c for f, c in font_counter.items()
                 if any(k in _norm(f) for k in ALLOWED_MATH_FONT_KEYWORDS))
    other_n = total_chars - times_n - math_n

    times_pct = round(times_n / total_chars * 100, 1)
    math_pct = round(math_n / total_chars * 100, 1)
    other_pct = round(other_n / total_chars * 100, 1)

    font_ok = other_pct <= OTHER_FONT_TOLERANCE_PCT

    other_fonts_detail = {
        f: round(c / total_chars * 100, 1) for f, c in font_counter.items()
        if not any(k in _norm(f) for k in TARGET_FONT_NAME_KEYWORDS + ALLOWED_MATH_FONT_KEYWORDS)
    }
    other_fonts_detail = dict(sorted(other_fonts_detail.items(), key=lambda x: -x[1])[:5])

    # Ukuran font HANYA dievaluasi dari karakter Times New Roman
    # (karakter simbol matematika kadang punya metrik ukuran berbeda secara wajar)
    size_counter = Counter()
    for page in pages_data:
        for ch in page["chars"]:
            if ch["text"].strip() == "" or ch["text"] == " ":
                continue
            if any(k in _norm(ch["fontname"]) for k in TARGET_FONT_NAME_KEYWORDS):
                size_counter[round(ch["size"], 1)] += 1

    if size_counter:
        dominant_size, _ = size_counter.most_common(1)[0]
        size_ok = abs(dominant_size - TARGET_FONT_SIZE) <= FONT_SIZE_TOLERANCE
    else:
        dominant_size, size_ok = None, False

    font_distribution = {f: round(c / total_chars * 100, 1) for f, c in font_counter.most_common(5)}

    return {
        "font_ok": font_ok, "size_ok": size_ok, "dominant_size": dominant_size,
        "times_pct": times_pct, "math_pct": math_pct, "other_pct": other_pct,
        "other_fonts_detail": other_fonts_detail, "font_distribution": font_distribution,
    }


# ----------------------------------------------------------------------------
# 2. CEK MARGIN
# ----------------------------------------------------------------------------
def check_margins(pages_data):
    """pages_data di sini sudah harus TANPA karakter header/ID.
    Estimasi margin dari bounding box teks vs ukuran halaman (median antar halaman)."""
    results = []
    for page in pages_data:
        chars = page["chars"]
        if not chars:
            continue
        x0 = min(c["x0"] for c in chars)
        x1 = max(c["x1"] for c in chars)
        top = min(c["top"] for c in chars)
        bottom = max(c["bottom"] for c in chars)

        results.append({
            "page": page["page_number"],
            "left_cm": x0 / CM_TO_PT,
            "right_cm": (page["width"] - x1) / CM_TO_PT,
            "top_cm": top / CM_TO_PT,
            "bottom_cm": (page["height"] - bottom) / CM_TO_PT,
        })

    if not results:
        return {"ok": False, "median": None, "detail": []}

    median_margins = {
        "left_cm": statistics.median(r["left_cm"] for r in results),
        "right_cm": statistics.median(r["right_cm"] for r in results),
        "top_cm": statistics.median(r["top_cm"] for r in results),
        "bottom_cm": statistics.median(r["bottom_cm"] for r in results),
    }

    ok = all(abs(v - TARGET_MARGIN_CM) <= MARGIN_TOLERANCE_CM for v in median_margins.values())

    return {"ok": ok, "median": median_margins, "detail": results}


# ----------------------------------------------------------------------------
# 3. CEK SPASI BARIS (harus 1.5x ukuran font)
# ----------------------------------------------------------------------------
def check_line_spacing(pages_data, font_size=None):
    """pages_data di sini sudah harus TANPA karakter header/ID.
    Rasio = gap dominan antar baris / ukuran font. Spasi 1.5 berarti rasio ~1.5."""
    all_gaps = []
    for page in pages_data:
        lines = {}
        for ch in page["chars"]:
            lines.setdefault(round(ch["top"], 0), []).append(ch)
        tops = sorted(lines.keys())
        for a, b in zip(tops, tops[1:]):
            gap = b - a
            if 0 < gap < 40:  # buang gap antar-paragraf/antar-halaman yang ekstrem
                all_gaps.append(round(gap, 1))

    if not all_gaps or not font_size:
        return {"ok": False, "dominant_gap": None, "ratio": None, "expected_gap": None}

    dominant_gap, _ = Counter(all_gaps).most_common(1)[0]
    ratio = dominant_gap / font_size
    expected_gap = font_size * LINE_SPACING_TARGET_MULTIPLIER

    ok = abs(ratio - LINE_SPACING_TARGET_MULTIPLIER) <= LINE_SPACING_TOLERANCE_RATIO

    return {
        "ok": ok, "dominant_gap": dominant_gap, "ratio": round(ratio, 2),
        "expected_gap": round(expected_gap, 1),
    }


# ----------------------------------------------------------------------------
# 4. CEK PERATAAN (JUSTIFY)
# ----------------------------------------------------------------------------
def check_alignment(pages_data):
    """pages_data di sini sudah harus TANPA karakter header/ID."""
    right_edges = []
    for page in pages_data:
        lines = {}
        for ch in page["chars"]:
            lines.setdefault(round(ch["top"], 0), []).append(ch)
        for _, chs in lines.items():
            x1 = max(c["x1"] for c in chs)
            right_edges.append(x1)

    if len(right_edges) < 10:
        return {"ok": False, "consistency_pct": None}

    mode_edge = Counter(round(e, -1) for e in right_edges).most_common(1)[0][0]
    close_count = sum(1 for e in right_edges if abs(e - mode_edge) <= 15)
    consistency_pct = close_count / len(right_edges) * 100

    ok = consistency_pct >= 55

    return {"ok": ok, "consistency_pct": round(consistency_pct, 1)}


# ----------------------------------------------------------------------------
# 5. HITUNG JUMLAH KATA (exclude header/ID, daftar pustaka, lampiran)
# ----------------------------------------------------------------------------
def clean_and_count_words(pages_data, header_lines):
    """pages_data di sini pakai versi ASLI (belum difilter), karena butuh page['text']
    utuh untuk mendeteksi heading 'Daftar Pustaka' / 'Lampiran'."""
    exclude_regex = re.compile("(" + "|".join(EXCLUDE_SECTION_HEADINGS) + ")", re.IGNORECASE)

    full_lines = [l for p in pages_data for l in p["text"].split("\n")]

    kept_lines = []
    stop = False
    for line in full_lines:
        stripped = line.strip()
        if not stripped:
            continue
        if exclude_regex.search(stripped) and len(stripped) < 60:
            stop = True
        if stop:
            continue
        if stripped in header_lines:
            continue
        kept_lines.append(stripped)

    clean_text = " ".join(kept_lines)
    words = clean_text.split()
    word_count = len(words)

    return {
        "word_count": word_count,
        "ok": WORD_COUNT_MIN <= word_count <= WORD_COUNT_MAX,
        "clean_text_preview": clean_text[:1500],
    }


# ----------------------------------------------------------------------------
# STREAMLIT UI
# ----------------------------------------------------------------------------
def badge(ok):
    return "✅ OK" if ok else "❌ TIDAK SESUAI"


@st.cache_data(show_spinner=False)
def analyze_pdf(file_bytes: bytes, header_pattern: str) -> dict:
    """
    Fungsi INTI analisis satu file PDF, di-cache oleh Streamlit berdasarkan
    (file_bytes, header_pattern). Karena semua langkah di dalamnya bersifat
    deterministik (tidak ada elemen acak/random), memanggil fungsi ini dengan
    file yang SAMA akan selalu menghasilkan output yang SAMA PERSIS -- dan
    berkat cache, pemanggilan ulang untuk file yang sama juga jadi instan
    (tidak dihitung ulang dari nol).
    """
    pages_data_raw = extract_pdf_data(file_bytes)
    header_lines = detect_header_lines(pages_data_raw, header_pattern)
    pages_data_clean = filter_out_header_chars(pages_data_raw, header_lines)

    font_result = check_font(pages_data_clean)
    margin_result = check_margins(pages_data_clean)
    spacing_result = check_line_spacing(pages_data_clean, font_size=font_result.get("dominant_size"))
    align_result = check_alignment(pages_data_clean)
    wordcount_result = clean_and_count_words(pages_data_raw, header_lines)

    overall_ok = all([
        font_result["font_ok"], font_result["size_ok"],
        margin_result["ok"], spacing_result["ok"],
        align_result["ok"], wordcount_result["ok"],
    ])

    return {
        "n_pages": len(pages_data_raw),
        "header_lines": sorted(header_lines),
        "font": font_result,
        "margin": margin_result,
        "spacing": spacing_result,
        "alignment": align_result,
        "wordcount": wordcount_result,
        "overall_ok": overall_ok,
    }


def render_report(filename, result):
    """Render laporan detail satu file (dipakai berulang untuk mode banyak file)."""
    font_result = result["font"]
    margin_result = result["margin"]
    spacing_result = result["spacing"]
    align_result = result["alignment"]
    wordcount_result = result["wordcount"]

    st.success(f"Berhasil menganalisis {result['n_pages']} halaman.")

    if result["header_lines"]:
        st.info("🆔 Baris header/ID berulang terdeteksi & dikecualikan dari semua pengecekan: "
                + ", ".join(f"`{h}`" for h in result["header_lines"]))

    if result["overall_ok"]:
        st.success("### ✅ Semua kriteria terpenuhi")
    else:
        st.error("### ❌ Ada kriteria yang belum terpenuhi — lihat detail di bawah")

    col1, col2, col3 = st.columns(3)

    # --- FONT ---
    with col1:
        st.subheader("🔤 Font")
        st.write(f"Times New Roman: **{font_result['times_pct']}%**")
        st.write(f"Cambria Math / simbol matematika (diizinkan): **{font_result['math_pct']}%**")
        st.write(f"Font lain / bermasalah: **{font_result['other_pct']}%**")
        st.write(f"Status font: {badge(font_result['font_ok'])}")
        st.write(f"Ukuran font (dari teks Times): **{font_result['dominant_size']} pt**")
        st.write(f"Status ukuran: {badge(font_result['size_ok'])}")
        if font_result["other_fonts_detail"]:
            st.caption("Detail font 'bermasalah' (bukan Times/Math):")
            st.json(font_result["other_fonts_detail"])

    # --- MARGIN ---
    with col2:
        st.subheader("📐 Margin")
        if margin_result["median"]:
            m = margin_result["median"]
            st.write(f"Kiri: **{m['left_cm']:.2f} cm**")
            st.write(f"Kanan: **{m['right_cm']:.2f} cm**")
            st.write(f"Atas: **{m['top_cm']:.2f} cm**")
            st.write(f"Bawah: **{m['bottom_cm']:.2f} cm**")
            st.write(f"Status: {badge(margin_result['ok'])}")
        else:
            st.warning("Tidak dapat mendeteksi margin.")

    # --- SPASI & PERATAAN ---
    with col3:
        st.subheader("📏 Spasi & Perataan")
        if spacing_result["dominant_gap"] is not None:
            st.write(f"Gap dominan antar baris: **{spacing_result['dominant_gap']} pt**")
            st.write(f"Ekspektasi 1.5x font ({font_result['dominant_size']}pt): "
                     f"**{spacing_result['expected_gap']} pt**")
            st.write(f"Rasio terdeteksi: **{spacing_result['ratio']}x** "
                     f"(target {LINE_SPACING_TARGET_MULTIPLIER}x ± {LINE_SPACING_TOLERANCE_RATIO})")
        st.write(f"Status spasi: {badge(spacing_result['ok'])}")
        st.write(f"Konsistensi tepi kanan (indikasi justify): **{align_result['consistency_pct']}%**")
        st.write(f"Status perataan: {badge(align_result['ok'])}")

    st.divider()

    # --- WORD COUNT ---
    st.subheader("📝 Jumlah Kata (di luar Header/ID, Daftar Pustaka, Lampiran)")
    wc = wordcount_result["word_count"]
    st.metric("Jumlah kata terhitung", f"{wc:,}".replace(",", "."))
    st.write(f"Rentang yang diizinkan: {WORD_COUNT_MIN}–{WORD_COUNT_MAX} kata")
    st.write(f"Status: {badge(wordcount_result['ok'])}")

    if wc > WORD_COUNT_MAX:
        st.warning(f"⚠️ Kelebihan **{wc - WORD_COUNT_MAX:,}** kata dari batas maksimum.".replace(",", "."))
    elif wc < WORD_COUNT_MIN:
        st.warning(f"⚠️ Kekurangan **{WORD_COUNT_MIN - wc:,}** kata dari batas minimum.".replace(",", "."))

    with st.expander("👁️ Preview teks yang dihitung (1500 karakter pertama)"):
        st.text(wordcount_result["clean_text_preview"])


def build_summary_row(filename, result):
    """Satu baris ringkasan untuk tabel rekap semua file."""
    return {
        "File": filename,
        "Halaman": result["n_pages"],
        "Font OK": "✅" if result["font"]["font_ok"] else "❌",
        "Ukuran Font OK": "✅" if result["font"]["size_ok"] else "❌",
        "Margin OK": "✅" if result["margin"]["ok"] else "❌",
        "Spasi 1.5 OK": "✅" if result["spacing"]["ok"] else "❌",
        "Justify OK": "✅" if result["alignment"]["ok"] else "❌",
        "Jumlah Kata": result["wordcount"]["word_count"],
        "Jml. Kata OK": "✅" if result["wordcount"]["ok"] else "❌",
        "KESELURUHAN": "✅ LULUS" if result["overall_ok"] else "❌ TIDAK LULUS",
    }


def main():
    st.set_page_config(page_title="PDF Format & Word Count Validator", page_icon="📄", layout="wide")
    st.title("📄 PDF Format & Word Count Validator")
    st.caption(
        "Font Times New Roman 12pt (persamaan matematika boleh Cambria Math) · Margin 3cm · "
        "Jumlah kata 2000-3000 (di luar Header/ID, Daftar Pustaka, Lampiran) · Justify · Spasi 1.5 "
        "· Mendukung banyak file sekaligus · Hasil konsisten untuk file yang sama (di-cache) · "
        "Semua hasil tampil di halaman ini, tidak ada file Excel/CSV yang diunduh."
    )

    with st.sidebar:
        st.header("⚙️ Pengaturan Kriteria")
        st.write(f"Font size target: **{TARGET_FONT_SIZE} pt** (±{FONT_SIZE_TOLERANCE})")
        st.write(f"Toleransi font non-Times/Math: **{OTHER_FONT_TOLERANCE_PCT}%**")
        st.write(f"Margin target: **{TARGET_MARGIN_CM} cm** (±{MARGIN_TOLERANCE_CM})")
        st.write(f"Jumlah kata: **{WORD_COUNT_MIN}–{WORD_COUNT_MAX}**")
        st.write(f"Spasi baris target: **{LINE_SPACING_TARGET_MULTIPLIER}x** (±{LINE_SPACING_TOLERANCE_RATIO})")
        st.divider()
        header_pattern = st.text_input(
            "Pola teks header/ID berulang (opsional, berlaku untuk SEMUA file)",
            placeholder="mis. SEC_( SD2026020000751)",
            help="Jika header/ID punya format tetap, masukkan di sini agar pasti dikecualikan "
                 "dari SEMUA pengecekan (font, margin, spasi, perataan, jumlah kata)."
        )
        st.divider()
        if st.button("🗑️ Bersihkan cache hasil analisis"):
            analyze_pdf.clear()
            st.success("Cache dibersihkan. Upload ulang untuk menghitung dari awal.")

    uploaded_files = st.file_uploader(
        "Upload PDF naskah (boleh pilih banyak file sekaligus)",
        type=["pdf"],
        accept_multiple_files=True,
    )

    if not uploaded_files:
        st.info("Silakan upload satu atau beberapa file PDF untuk mulai validasi.")
        return

    st.write(f"📁 **{len(uploaded_files)} file** akan dianalisis.")

    summary_rows = []
    results_by_file = {}

    progress = st.progress(0.0, text="Memulai analisis...")
    for i, uploaded_file in enumerate(uploaded_files):
        filename = uploaded_file.name
        file_bytes = uploaded_file.getvalue()  # bytes stabil, dasar cache key

        progress.progress((i) / len(uploaded_files), text=f"Menganalisis: {filename}")

        # analyze_pdf di-cache oleh Streamlit berdasarkan (file_bytes, header_pattern).
        # File yang identik -> selalu menghasilkan objek hasil yang identik, dan
        # pemanggilan berikutnya untuk file yang sama akan diambil dari cache (instan).
        result = analyze_pdf(file_bytes, header_pattern)

        results_by_file[filename] = result
        summary_rows.append(build_summary_row(filename, result))

    progress.progress(1.0, text="Selesai.")
    progress.empty()

    # ------------------------------------------------------------------
    # TABEL REKAP SEMUA FILE
    # ------------------------------------------------------------------
    st.divider()
    st.subheader("📊 Rekap Semua File")

    summary_df = pd.DataFrame(summary_rows)
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    n_pass = sum(1 for r in summary_rows if r["KESELURUHAN"].startswith("✅"))
    st.write(f"**{n_pass} dari {len(summary_rows)} file LULUS semua kriteria.**")


    # ------------------------------------------------------------------
    # DETAIL PER FILE
    # ------------------------------------------------------------------
    st.divider()
    st.subheader("🔍 Detail per File")
    for filename, result in results_by_file.items():
        label = "✅" if result["overall_ok"] else "❌"
        with st.expander(f"{label} {filename}"):
            render_report(filename, result)

    st.divider()
    st.caption(
        "⚠️ Catatan: deteksi margin, spasi, dan perataan bersifat estimasi berdasarkan "
        "posisi karakter dalam PDF (bukan pembacaan file .docx asli), sehingga bisa sedikit "
        "meleset jika PDF berasal dari scan/gambar atau memiliki elemen non-standar (tabel, gambar).\n\n"
        "🔁 Karena seluruh proses analisis bersifat deterministik (tanpa elemen acak) dan "
        "hasilnya di-cache berdasarkan isi file, mengunggah file yang SAMA berkali-kali akan "
        "selalu menghasilkan angka yang SAMA PERSIS."
    )


if __name__ == "__main__":
    main()
