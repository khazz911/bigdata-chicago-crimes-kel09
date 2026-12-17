"""
Final Automated Builder for UAS Big Data (2032TI036) - Kelompok 9 Kelas U1.
Populates BD2026_U1_Kel09_UAS_Laporan.docx and BD2026_U1_Kel09_UAS_Slide.pptx
strictly from real Google Colab outputs (uas_results.json + figures_uas/*.png).
"""

import json
import zipfile
from pathlib import Path
from docx import Document
from docx.shared import Cm, Pt, RGBColor as DocxRGB
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Inches as PptxInches, Pt as PptxPt
from pptx.dml.color import RGBColor as PptxRGB
from pptx.enum.text import PP_ALIGN

BASE = Path(__file__).resolve().parent
ASSETS = BASE / "assets"
FIGS_UAS = BASE / "figures_uas"
ZIP_PATH = BASE / "uas_outputs.zip"
JSON_PATH = BASE / "uas_results.json"

if ZIP_PATH.exists() and not JSON_PATH.exists():
    with zipfile.ZipFile(ZIP_PATH, "r") as zf:
        zf.extractall(BASE)

RESULTS = json.loads(JSON_PATH.read_text(encoding="utf-8"))
print(f"Loaded real results from {JSON_PATH.name} (models: {[e['model'] for e in RESULTS['evaluation']]})")


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def set_cell_margins(cell, top=65, bottom=65, left=95, right=95):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run()
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    fld1 = OxmlElement("w:fldSimple")
    fld1.set(qn("w:instr"), "PAGE")
    p._p.append(fld1)


def add_styled_paragraph(doc, text, bold=False, italic=False, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=5, space_before=0, line_spacing=1.5):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.line_spacing = line_spacing
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    return p


def add_code_block(doc, text, size=8.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.left_indent = Cm(0.4)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "F1F5F9")
    pPr.append(shd)
    r = p.add_run(text)
    r.font.name = "Consolas"
    r.font.size = Pt(size)
    return p


def add_heading_custom(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10 if level == 1 else 7)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.5
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(13 if level == 1 else 12)
    run.bold = True
    return p


def add_table(doc, headers, rows, col_widths=None, font_size=9.5):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for j, h in enumerate(headers):
        c = table.rows[0].cells[j]
        set_cell_shading(c, "1E293B")
        set_cell_margins(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(str(h))
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size)
        r.bold = True
        r.font.color.rgb = DocxRGB(255, 255, 255)
    tr0_pr = table.rows[0]._tr.get_or_add_trPr()
    tr0_pr.append(OxmlElement("w:tblHeader"))
    tr0_pr.append(OxmlElement("w:cantSplit"))

    for i, row in enumerate(rows):
        tr_pr = table.rows[i + 1]._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(row):
            c = table.rows[i + 1].cells[j]
            set_cell_margins(c)
            if i % 2 == 1:
                set_cell_shading(c, "F8FAFC")
            p = c.paragraphs[0]
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_after = Pt(2)
            text_val = str(val)
            is_bold = False
            if text_val.startswith("**") and text_val.endswith("**"):
                text_val = text_val[2:-2]
                is_bold = True
            r = p.add_run(text_val)
            r.font.name = "Times New Roman"
            r.font.size = Pt(font_size)
            r.bold = is_bold

    if col_widths:
        for row in table.rows:
            for j, w in enumerate(col_widths):
                row.cells[j].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(3)
    return table


def add_figure(doc, img_path: Path, caption: str, width_cm=13.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(img_path), width=Cm(width_cm))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_after = Pt(6)
    rc = cap.add_run(caption)
    rc.font.name = "Times New Roman"
    rc.font.size = Pt(10)
    rc.italic = True


def build_docx():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.5)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.different_first_page_header_footer = True
    add_page_number_footer(sec)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)

    evals = {e["model"]: e for e in RESULTS["evaluation"]}
    lr_e = evals["LogisticRegression"]
    dt_e = evals["DecisionTree"]
    rf_e = evals["RandomForest"]
    speedup_fmt = f"{RESULTS['bench_format']['speedup_parquet_vs_csv']:.2f}×"

    # ================= COVER =================
    add_styled_paragraph(doc, "LAPORAN AKHIR MINI PROJECT UJIAN AKHIR SEMESTER (UAS)", bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    add_styled_paragraph(doc, "MATA KULIAH BIG DATA (2032TI036)", bold=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=14)
    add_styled_paragraph(
        doc,
        "ANALISIS POLA KRIMINALITAS DAN KLASIFIKASI STATUS PENANGKAPAN (ARREST) DI KOTA CHICAGO MENGGUNAKAN ARSITEKTUR PIPELINE PYSPARK DAN SPARK MLLIB",
        bold=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=20,
    )

    logo = ASSETS / "uin_logo.png"
    if logo.exists():
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_after = Pt(20)
        p_logo.add_run().add_picture(str(logo), width=Cm(4.5))

    add_styled_paragraph(doc, "Dosen Pengampu:", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    add_styled_paragraph(doc, "Dr. Muhammad Chaidir, S.Kom., M.Kom.", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=16)

    add_styled_paragraph(doc, "Disusun Oleh:", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    add_styled_paragraph(doc, "Kelompok 9 — Kelas U1", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    add_styled_paragraph(doc, "Khasfil Aziz Maulana (240705055)", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    add_styled_paragraph(doc, "Muhammad Ilham Mauridha (240705094)", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    add_styled_paragraph(doc, "Syahri Ramadhan (240705090)", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=26)

    for line in [
        "PROGRAM STUDI TEKNOLOGI INFORMASI",
        "FAKULTAS SAINS DAN TEKNOLOGI",
        "UNIVERSITAS ISLAM NEGERI AR-RANIRY",
        "BANDA ACEH",
        "2026",
    ]:
        add_styled_paragraph(doc, line, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)

    doc.add_page_break()

    # ================= ABSTRAK =================
    add_heading_custom(doc, "ABSTRAK", level=1)
    abstrak_text = (
        f"Pengolahan data kriminalitas perkotaan berskala jutaan baris menuntut arsitektur big data yang terukur, bersih, dan bebas "
        f"kebocoran data. Penelitian ini menerapkan pipeline analitik PySpark 4.0.5 pada dataset Chicago Crimes (2001–2024) yang memuat "
        f"8.104.658 baris (1.825,62 MB CSV). Arsitektur Medallion (Bronze, Quarantine, Silver, dan Gold ML) dibangun menggunakan "
        f"konversi tipe aman ANSI (try_cast dan try_to_timestamp) serta validasi spasial-temporal, menghasilkan 8.014.867 baris bersih "
        f"dan mengisolasi 89.791 baris bermasalah ke karantina. Pembagian acak 80:20 (seed=42) dilakukan sebelum fitting StringIndexer, "
        f"OneHotEncoder, Imputer, VectorAssembler, dan StandardScaler (292 fitur) disertai bobot kelas seimbang untuk menangani target "
        f"tidak seimbang (74,39% tidak ditangkap vs 25,61% ditangkap). Tiga algoritma Spark MLlib—Logistic Regression, Decision Tree, dan "
        f"Random Forest—dioptimasi melalui ParamGridBuilder dan TrainValidationSplit pada test set yang sama (1.603.318 baris). "
        f"Decision Tree meraih Weighted F1-Score tertinggi (0,8490) dan Accuracy tertinggi (85,55%), sedangkan Logistic Regression unggul "
        f"dalam pemeringkatan probabilitas dengan AUC-ROC 0,8770, PR-AUC 0,8019, dan Recall kelas positif 68,51%. Pengukuran kinerja "
        f"pemrosesan dalam tiga pengulangan menunjukkan format Parquet menghemat penyimpanan 69,66% dengan speedup pembacaan {speedup_fmt} "
        f"atas CSV, penskalaan PySpark bersifat sub-linear (10× data hanya menaikkan waktu 2,46×), serta menegaskan trade-off antara "
        f"overhead JVM Spark pada data kecil (1%–10%) dan efisiensi pemrosesan pada skala penuh."
    )
    add_styled_paragraph(doc, abstrak_text)
    add_styled_paragraph(doc, "Kata Kunci: Big Data, PySpark, Arsitektur Medallion, Chicago Crimes, Klasifikasi Arrest, Spark MLlib.", bold=True, space_after=10)

    doc.add_page_break()

    # ================= KATA PENGANTAR =================
    add_heading_custom(doc, "KATA PENGANTAR", level=1)
    add_styled_paragraph(
        doc,
        "Puji syukur ke hadirat Allah SWT atas rahmat dan karunia-Nya sehingga laporan akhir Mini Project Ujian Akhir Semester (UAS) "
        "mata kuliah Big Data (2032TI036) berjudul \"Analisis Pola Kriminalitas dan Klasifikasi Status Penangkapan (Arrest) di Kota Chicago "
        "Menggunakan Arsitektur Pipeline PySpark dan Spark MLlib\" dapat diselesaikan dengan baik."
    )
    add_styled_paragraph(
        doc,
        "Laporan ini merupakan kelanjutan penuh dari tahap UTS, menyajikan arsitektur Medallion yang telah dijalankan pada 8,10 juta "
        "baris data nyata di Google Colab (PySpark 4.0.5), komparasi tiga model Spark MLlib dengan tuning dan penanganan ketidakseimbangan "
        "kelas, serta eksperimen kinerja pemrosesan dalam tiga kali pengulangan. Terima kasih kami sampaikan kepada Bapak Dr. Muhammad "
        "Chaidir, S.Kom., M.Kom. selaku dosen pengampu atas bimbingan dan arahannya."
    )
    add_styled_paragraph(doc, "Banda Aceh, 17 Desember 2026\nKelompok 9 — Kelas U1", align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=8)

    doc.add_page_break()

    # ================= BAB I =================
    add_heading_custom(doc, "BAB I PENDAHULUAN", level=1)
    add_heading_custom(doc, "1.1 Latar Belakang", level=2)
    add_styled_paragraph(
        doc,
        "Keamanan perkotaan merupakan aspek vital dalam tata kelola kota metropolitan modern. Pencatatan insiden kriminalitas oleh "
        "Kepolisian Kota Chicago selama lebih dari dua dekade menghasilkan arsip data administratif berskala besar yang merekam waktu "
        "kejadian, jenis pelanggaran, deskripsi lokasi, kode wilayah, koordinat spasial, serta status penangkapan (Arrest). Pemodelan "
        "prediktif atas status Arrest membantu memahami faktor penentu penangkapan di lapangan serta mendukung evaluasi alokasi patroli "
        "berbasis data (atribut Arrest mencatat ada atau tidaknya penangkapan saat insiden dicatat, bukan putusan hukum akhir)."
    )
    add_styled_paragraph(
        doc,
        "Penelitian ini memakai dataset publik Chicago Crimes (Crimes – 2001 to Present) yang memenuhi karakteristik 5V Big Data: "
        "(1) Volume: memuat 8.104.658 baris dan 22 kolom dengan ukuran CSV 1.825,62 MB (1,7828 GB), melampaui batas minimum 1 juta baris "
        "atau 500 MB; (2) Velocity: data diperbarui berkala di portal resmi, sedangkan eksperimen ini memproses snapshot historis 2001–2024 "
        "secara batch; (3) Variety: menggabungkan ID numerik, stempel waktu, teks kategori/lokasi, kode distrik/beat/ward, koordinat "
        "geografis, dan label biner; (4) Veracity: terdapat 89.642 koordinat kosong, 614.831 Ward kosong, dan 149 koordinat di luar batas "
        "kota Chicago; serta (5) Value: memberikan wawasan pola kriminalitas dan model prediksi penangkapan."
    )
    add_styled_paragraph(
        doc,
        "Melanjutkan pipeline Bronze–Quarantine–Silver–Gold dan satu baseline Logistic Regression pada tahap UTS, tahap UAS ini "
        "memperluas eksperimen untuk membandingkan tiga algoritma Spark MLlib dengan hyperparameter tuning serta mengevaluasi kinerja "
        "pemrosesan terdistribusi pada berbagai ukuran data, format penyimpanan, dan mesin komputasi."
    )

    add_heading_custom(doc, "1.2 Rumusan Masalah dan Tujuan", level=2)
    add_styled_paragraph(
        doc,
        "Rumusan masalah penelitian ini adalah: (1) bagaimana kualitas data dan pola kriminalitas Chicago (2001–2024) yang dihasilkan "
        "oleh pipeline Medallion PySpark 4.0.5; (2) algoritma Spark MLlib mana di antara Logistic Regression, Decision Tree, dan Random "
        "Forest yang memberikan kinerja klasifikasi Arrest terbaik berdasarkan Weighted F1-Score dan AUC-ROC serta mengapa; dan "
        "(3) bagaimana kinerja pemrosesan berubah ketika ukuran data (10%–100%), format penyimpanan (CSV vs Parquet), dan mesin "
        "pemrosesan (Pandas+scikit-learn vs PySpark+MLlib) dibandingkan."
    )
    add_styled_paragraph(
        doc,
        "Tujuan penelitian ini adalah membangun pipeline big data yang dapat direproduksi pada 8,10 juta baris, membandingkan tiga "
        "algoritma Spark MLlib melalui tuning dengan TrainValidationSplit pada test set yang sama, serta mengukur waktu eksekusi, "
        "skalabilitas, efisiensi penyimpanan, dan speedup dalam minimal tiga kali pengulangan."
    )

    # ================= BAB II =================
    doc.add_page_break()
    add_heading_custom(doc, "BAB II PENELITIAN TERKAIT", level=1)
    add_heading_custom(doc, "2.1 Ringkasan Penelitian Terkait", level=2)
    add_styled_paragraph(
        doc,
        "Tinjauan pustaka merujuk enam artikel ilmiah terbitan tahun 2022–2025 pada domain analisis kriminalitas Chicago, prediksi status "
        "penangkapan, serta evaluasi performa Apache Spark MLlib."
    )
    add_table(
        doc,
        ["Penulis (Tahun)", "Dataset & Ukuran", "Metode / Platform", "Hasil Utama", "Keterbatasan / Relevansi"],
        [
            ["Junaid et al. (2022)", "SUSY, HIGGS, BANK, HEPMASS (jutaan baris)", "Spark MLlib vs scikit-learn & RapidMiner", "Membandingkan akurasi & waktu eksekusi klasifikasi lintas platform pada data besar.", "Bukan data kriminalitas dan belum menerapkan arsitektur Medallion."],
            ["Djon et al. (2023)", "Chicago Crime Open Data", "Random Forest, XGBoost, SVM (Python)", "Memprediksi tipe kejahatan di Chicago dengan evaluasi metrik klasifikasi.", "Single-node Python; tidak memprediksi status penangkapan (Arrest)."],
            ["Maynard et al. (2023)", "Data pengawasan komunitas & penangkapan", "Logistic Regression vs Tree & Random Forest", "Model pohon dan ensemble mengungguli Logistic Regression pada prediksi risiko penangkapan.", "Skala kecil dan belum dijalankan di atas pipeline Big Data terdistribusi."],
            ["Sankul et al. (2025)", "Dataset Kriminalitas Historis", "Klasifikasi Machine Learning prediksi Arrest", "Atribut jenis pelanggaran, waktu, dan lokasi berpengaruh signifikan pada prediksi Arrest.", "Tidak memakai PySpark dan belum menguji skalabilitas pemrosesan."],
            ["Xiong (2025)", "Chicago Crimes (2015–2020, 4 jenis)", "SVM, Random Forest, XGBoost, GBDT", "Evaluasi F1-Score menunjukkan model ensemble unggul menangkap pola kriminal.", "Hanya 4 jenis kejahatan dalam 5 tahun, belum skala penuh 2001–2024."],
            ["Theodorakopoulos et al. (2025)", "Dataset skala besar & log Spark", "Optimasi Apache Spark MLlib & tuning", "Menganalisis dampak tuning, partisi, dan skala data terhadap waktu proses MLlib.", "Fokus optimasi sistem MLlib, belum diterapkan pada kriminalitas perkotaan."],
        ],
        col_widths=[2.7, 3.0, 3.0, 3.4, 3.4],
        font_size=9,
    )

    add_heading_custom(doc, "2.2 Sintesis dan Research Gap", level=2)
    add_styled_paragraph(
        doc,
        "Penelitian kriminalitas Chicago (Djon et al., 2023; Xiong, 2025) dan prediksi penangkapan (Maynard et al., 2023; Sankul et al., "
        "2025) umumnya masih menggunakan pustaka single-machine pada potongan data terbatas. Sebaliknya, studi optimasi Spark MLlib "
        "(Junaid et al., 2022; Theodorakopoulos et al., 2025) berfokus pada kinerja komputasi tanpa mengintegrasikan lapisan kualitas data "
        "Bronze–Quarantine–Silver–Gold pada data kriminalitas nyata. Penelitian ini menutup kesenjangan tersebut melalui integrasi pipeline "
        "kualitas data berlapis PySpark 4, komparasi model berbobot seimbang, serta benchmark pemrosesan pada skala penuh 8,10 juta baris."
    )

    # ================= BAB III =================
    doc.add_page_break()
    add_heading_custom(doc, "BAB III METODOLOGI", level=1)
    add_heading_custom(doc, "3.1 Dataset, Skema Awal, dan Lapisan Bronze", level=2)
    add_styled_paragraph(
        doc,
        "Dataset Crimes – 2001 to Present (Chicago Data Portal ID: ijzp-q8t2, lisensi Public Domain) diunduh otomatis melalui mirror "
        "Hugging Face (gymprathap/Chicago-Crime-Dataset, berkas Crimes_-_2001_to_Present_20240713.csv) sebesar 1.825,62 MB (1,7828 GB) "
        "dengan 8.104.658 baris dan 22 kolom bertipe string pada lapisan Bronze. Cuplikan keluaran df_raw.printSchema() pada Google Colab "
        "memuat 22 kolom string (ID, Case Number, Date, Block, IUCR, Primary Type, Description, Location Description, Arrest, Domestic, Beat, "
        "District, Ward, Community Area, FBI Code, X Coordinate, Y Coordinate, Year, Updated On, Latitude, Longitude, Location)."
    )
    add_code_block(
        doc,
        "root\n"
        " |-- ID: string | Case Number: string | Date: string | Block: string | IUCR: string\n"
        " |-- Primary Type: string | Description: string | Location Description: string | Arrest: string\n"
        " |-- Domestic: string | Beat: string | District: string | Ward: string | Community Area: string\n"
        " |-- FBI Code: string | X Coordinate: string | Y Coordinate: string | Year: string\n"
        " |-- Updated On: string | Latitude: string | Longitude: string | Location: string"
    )

    add_heading_custom(doc, "3.2 Arsitektur Pipeline, Cleaning, dan Karantina Data", level=2)
    add_figure(doc, ASSETS / "pipeline_diagram.png", "Gambar 3.1. Arsitektur pipeline Medallion dan Machine Learning pada PySpark.", width_cm=14.0)
    add_styled_paragraph(
        doc,
        "Tahap pembersihan menuju lapisan Silver melaksanakan: (1) standardisasi teks (trim dan uppercase, pengisian nilai kosong "
        "Location Description dan FBI Code menjadi 'UNKNOWN'); (2) konversi tipe aman ANSI Spark 4 menggunakan try_cast dan "
        "try_to_timestamp; (3) validasi aturan bisnis (ID_num valid, Date_ts valid, Year_num antara 2001–2024, Primary Type tidak kosong, "
        "Arrest bernilai true/false, serta koordinat dalam bounding box Chicago Latitude 41,6–42,1 dan Longitude -88,0 s.d. -87,5); "
        "(4) pemisahan baris gagal validasi ke lapisan Quarantine beserta kolom alasan_karantina; dan (5) deduplikasi deterministik "
        "berdasarkan ID_num menurut Updated_ts terbaru ke Silver, lalu diturunkan menjadi tabel Gold ML (17 kolom)."
    )
    add_table(
        doc,
        ["ID / ID_num", "Date (Bronze) -> Year/Month/Hour (Gold)", "Primary Type", "Location Desc.", "Arrest -> label", "Latitude, Longitude"],
        [
            ["656", "01/14/2001 02:53:00 PM -> 2001 / 1 / 14", "HOMICIDE", "STREET", "true -> 1.0", "41.72809, -87.65311"],
            ["679", "02/05/2001 01:45:00 PM -> 2001 / 2 / 13", "HOMICIDE", "HALLWAY", "true -> 1.0", "41.99820, -87.69234"],
            ["692", "02/18/2001 03:24:00 AM -> 2001 / 2 / 3", "HOMICIDE", "STREET", "true -> 1.0", "41.90964, -87.74522"],
            ["693", "02/20/2001 11:10:00 AM -> 2001 / 2 / 11", "HOMICIDE", "ALLEY", "true -> 1.0", "41.84504, -87.73332"],
            ["695", "02/23/2001 08:30:00 PM -> 2001 / 2 / 20", "HOMICIDE", "APARTMENT", "true -> 1.0", "41.92689, -87.71583"],
        ],
        col_widths=[1.8, 4.6, 2.2, 2.2, 2.2, 2.5],
        font_size=8.5,
    )

    add_heading_custom(doc, "3.3 Feature Engineering, Class Weight, dan Tuning Model", level=2)
    add_styled_paragraph(
        doc,
        "Tabel Gold ML (8.014.867 baris) dibagi lebih dahulu menggunakan randomSplit([0.8, 0.2], seed=42) menjadi 6.411.549 baris latih "
        "dan 1.603.318 baris uji agar bebas data leakage. Untuk menangani ketimpangan kelas pada data latih (4.767.824 kelas 0 dan 1.643.725 "
        "kelas 1), bobot kelas dihitung eksklusif pada data latih: w0 = 0,6724 dan w1 = 1,9503. Pipeline fitur (StringIndexer "
        "handleInvalid='keep', OneHotEncoder, Imputer median, VectorAssembler, dan StandardScaler withMean=False) di-fit hanya pada data "
        "latih, menghasilkan 292 fitur tertransformasi."
    )
    add_styled_paragraph(
        doc,
        "Tiga algoritma Spark MLlib (sesuai ketentuan minimal tiga model untuk kelompok tiga anggota)—Logistic Regression, Decision Tree, "
        "dan Random Forest—dilatih pada vektor fitur dan classWeight yang sama menggunakan ParamGridBuilder serta TrainValidationSplit "
        "(trainRatio=0.8, evaluator=areaUnderROC, parallelism=1, seed=42)."
    )
    add_table(
        doc,
        ["Model", "Grid", "Hyperparameter Akhir Terbaik", "Val AUC-ROC", "Waktu Tuning (s)"],
        [[t["model"], str(t["grid_size"]), str(t["best_params"]), f"{t['best_val_auc']:.4f}", f"{t['tuning_time_s']:.2f}"] for t in RESULTS["tuning"]],
        col_widths=[3.0, 1.2, 6.5, 2.4, 2.4],
        font_size=8.5,
    )

    add_heading_custom(doc, "3.4 Desain Eksperimen Kinerja & Lingkungan Komputasi", level=2)
    env = RESULTS["env"]
    add_styled_paragraph(
        doc,
        f"Seluruh eksperimen dijalankan di Google Colab pada lingkungan {env['platform']} dengan {env['cpu_cores']} CPU core, RAM "
        f"{env['ram_gb']} GB, Python {env['python_version']}, PySpark {env['spark_version']} (ANSI mode = {env['ansi_mode']}, "
        f"shuffle_partitions = {env['shuffle_partitions']}, driver_memory = 8g pada tahap akuisisi–DT dan 6g pada RF–benchmark untuk "
        f"menghindari batas RAM kontainer), Pandas {env['pandas_version']}, dan scikit-learn {env['sklearn_version']}. Tiga skenario "
        f"pemrosesan diuji masing-masing 3 kali pengulangan hingga action selesai: (1) skalabilitas 10%, 25%, 50%, dan 100%; (2) format "
        f"CSV vs Parquet; serta (3) Pandas+scikit-learn vs PySpark+MLlib pada sampel 1% dan 10%."
    )

    # ================= BAB IV =================
    doc.add_page_break()
    add_heading_custom(doc, "BAB IV HASIL DAN PEMBAHASAN", level=1)
    add_heading_custom(doc, "4.1 Laporan Kualitas Data dan Ringkasan EDA", level=2)
    add_table(
        doc,
        ["Tahap / Lapisan", "Jumlah Baris", "Persentase", "Keterangan"],
        [
            ["Bronze (Parquet Mentah)", "8.104.658", "100,00%", "22 kolom string (1.825,62 MB CSV -> 553,95 MB Parquet)"],
            ["Quarantine (Gagal Validasi)", "89.791", "1,11%", "Koordinat kosong (89.642) atau di luar rentang Chicago (149)"],
            ["Silver (Valid & Deduplikasi)", "8.014.867", "98,89%", "0 baris duplikat dihapus (ID unik 100%)"],
            ["Gold ML (Siap Pemodelan)", "8.014.867", "98,89%", "17 kolom (15 fitur prediktor + ID_num + label); 292 fitur OHE"],
        ],
        col_widths=[4.2, 2.5, 2.2, 6.6],
        font_size=9,
    )
    add_styled_paragraph(
        doc,
        "Hasil EDA agregasi Spark menunjukkan volume kejahatan menurun dari puncak 486.823 kasus (2002) menjadi 209.285 (2021) dan naik "
        "kembali pada 2023 (262.276), sementara tingkat penangkapan turun dari 31,06% (2005) menjadi 11,69%–13,08% (2021–2024). Kejahatan "
        "THEFT mendominasi jumlah insiden (1.713.138 kasus; arrest rate 10,95%), sedangkan NARCOTICS memiliki arrest rate tertinggi (99,35%)."
    )
    add_figure(doc, ASSETS / "eda_1_tren_tahunan.png", "Gambar 4.1. Tren kasus kejahatan dan tingkat penangkapan per tahun (2001–2024).", width_cm=13.0)
    add_figure(doc, ASSETS / "eda_2_top10_jenis_kejahatan.png", "Gambar 4.2. Sepuluh jenis kejahatan terbanyak dan persentase penangkapan.", width_cm=13.0)

    add_heading_custom(doc, "4.2 Hasil Perbandingan Model Spark MLlib", level=2)
    add_styled_paragraph(
        doc,
        "Mengingat target tidak seimbang (74,39% False vs 25,61% True), metrik utama yang dipilih adalah Weighted F1-Score (keseimbangan "
        "Precision–Recall pada ambang keputusan 0,5) dan AUC-ROC (kemampuan pemeringkatan pemisahan antar kelas lintas seluruh ambang). "
        "Evaluasi seluruh model pada 1.603.318 baris uji yang sama dirangkum pada Tabel 4.2."
    )
    eval_list = RESULTS["evaluation"]
    max_acc = max(e["accuracy"] for e in eval_list)
    max_wf1 = max(e["weighted_f1"] for e in eval_list)
    max_p1 = max(e["precision_cls1"] for e in eval_list)
    max_r1 = max(e["recall_cls1"] for e in eval_list)
    max_f1_1 = max(e["f1_cls1"] for e in eval_list)
    max_auc = max(e["auc_roc"] for e in eval_list)
    max_pr = max(e["pr_auc"] for e in eval_list)
    min_inf = min(e["inference_time_s"] for e in eval_list)

    eval_rows = []
    for e in eval_list:
        fmt = lambda v, t: f"**{v:.4f}**" if v == t else f"{v:.4f}"
        fmt_t = lambda v, t: f"**{v:.2f}**" if v == t else f"{v:.2f}"
        eval_rows.append([
            e["model"],
            fmt(e["accuracy"], max_acc),
            fmt(e["weighted_f1"], max_wf1),
            fmt(e["precision_cls1"], max_p1),
            fmt(e["recall_cls1"], max_r1),
            fmt(e["f1_cls1"], max_f1_1),
            fmt(e["auc_roc"], max_auc),
            fmt(e["pr_auc"], max_pr),
            fmt_t(e["inference_time_s"], min_inf),
        ])
    add_table(
        doc,
        ["Model", "Acc", "wF1", "Prec(1)", "Rec(1)", "F1(1)", "AUC-ROC", "PR-AUC", "Inf (s)"],
        eval_rows,
        col_widths=[2.7, 1.5, 1.5, 1.6, 1.6, 1.5, 1.8, 1.7, 1.6],
        font_size=8.5,
    )
    add_figure(doc, FIGS_UAS / "uas_fig1_cm_4models.png", "Gambar 4.3. Confusion Matrix tiga model Spark MLlib pada test set (1.603.318 baris).", width_cm=13.5)
    add_figure(doc, FIGS_UAS / "uas_fig2_roc_4models.png", "Gambar 4.4. Perbandingan kurva ROC dan nilai AUC-ROC pada test set.", width_cm=12.0)
    add_figure(doc, FIGS_UAS / "uas_fig3_model_comparison.png", "Gambar 4.5. Perbandingan ringkasan metrik klasifikasi antar model.", width_cm=13.0)
    add_figure(doc, FIGS_UAS / "uas_fig4_feature_importance.png", "Gambar 4.6. Lima belas fitur teratas berdasarkan Feature Importance (DecisionTree).", width_cm=12.5)

    add_styled_paragraph(
        doc,
        "Berdasarkan Feature Importance Decision Tree, atribut jenis pelanggaran Primary_Type_clean_ohe_NARCOTICS mendominasi kontribusi "
        "(0,57083), diikuti CRIMINAL TRESPASS (0,10657), FBI_Code_15 (0,07337), FBI_Code_16 (0,07264), dan FBI_Code_24 (0,04794), serta "
        "lokasi ritel (DEPARTMENT STORE 0,04092 dan GROCERY FOOD STORE 0,03569). Analisis kesalahan pada Decision Tree memperlihatkan "
        "kesalahan terbanyak terjadi pada BATTERY (51.879 False Negative dan 32.873 False Positive), ASSAULT (21.567 FN), dan THEFT "
        "(19.503 FN dan 11.712 FP)."
    )

    add_heading_custom(doc, "4.3 Hasil Eksperimen Kinerja Pemrosesan", level=2)
    add_table(
        doc,
        ["Tahap Pipeline", "Waktu (detik)", "Keterangan"],
        [
            ["Ingest CSV -> Bronze Parquet", "138,12", "8.104.658 baris, hemat 69,66% ukuran file"],
            ["Cleaning -> Quarantine, Silver, & Gold ML", "408,07", "Konversi ANSI-safe + validasi + deduplikasi + Gold ML"],
            ["Feature Engineering (fit & transform)", "246,33", "292 fitur pada 6,41 jt latih & 1,60 jt uji"],
            ["Tuning LogisticRegression / DecisionTree / RandomForest", "255,83 / 1.009,25 / 914,37", "TrainValidationSplit (2 kombinasi per model)"],
            ["Inferensi Test Set (LR / DT / RF)", "76,51 / 10,18 / 9,52", "Evaluasi pada 1.603.318 baris uji"],
        ],
        col_widths=[5.6, 3.5, 6.4],
        font_size=9,
    )

    sc_rows = [[f"{r['fraction_pct']}%", f"{r['rows']:,}", f"{r['mean_s']:.3f} ± {r['std_s']:.3f}", f"{r['throughput_rows_per_s']:,.1f}"] for r in RESULTS["bench_scalability"]]
    add_table(doc, ["Ukuran Data", "Jumlah Baris", "Rata-rata ± Std Dev (detik)", "Throughput (baris/detik)"], sc_rows, col_widths=[2.8, 3.8, 4.7, 4.2], font_size=9.5)
    add_figure(doc, FIGS_UAS / "uas_fig5_scalability.png", "Gambar 4.7. Grafik skalabilitas waktu training + inferensi PySpark MLlib (3× ulangan).", width_cm=12.0)

    bf = RESULTS["bench_format"]
    fmt_rows = [[r["format"], f"{r['size_mb']:.2f}", f"{r['mean_s']:.3f} ± {r['std_s']:.3f}", f"**{bf['speedup_parquet_vs_csv']:.2f}×**" if "Parquet" in r["format"] else "1,00× (baseline)"] for r in bf["records"]]
    add_table(doc, ["Format", "Ukuran (MB)", "Waktu Baca + count() (detik)", "Speedup"], fmt_rows, col_widths=[3.5, 3.0, 5.0, 4.0], font_size=9.5)
    add_figure(doc, FIGS_UAS / "uas_fig6_csv_vs_parquet.png", "Gambar 4.8. Perbandingan ukuran penyimpanan dan waktu baca CSV vs Parquet.", width_cm=12.5)

    eng_rows = [[f"{r['fraction_pct']}% ({r['rows']:,})", f"**{r['pandas_mean_s']:.3f} ± {r['pandas_std_s']:.3f}**", f"{r['spark_mean_s']:.3f} ± {r['spark_std_s']:.3f}", f"{r['speedup_spark_vs_pandas']:.2f}×"] for r in RESULTS["bench_engine"]]
    add_table(doc, ["Sampel Data", "Pandas + scikit-learn (s)", "PySpark + MLlib (s)", "Speedup Spark"], eng_rows, col_widths=[4.0, 4.2, 4.2, 3.1], font_size=9.5)
    add_figure(doc, FIGS_UAS / "uas_fig7_pandas_vs_spark.png", "Gambar 4.9. Perbandingan waktu eksekusi Pandas + scikit-learn vs PySpark + MLlib.", width_cm=12.0)

    add_styled_paragraph(doc, "Rencana eksekusi fisik Spark (.explain()) pada agregasi Gold ML menunjukkan optimasi AdaptiveSparkPlan dengan partial HashAggregate sebelum shuffle Exchange hashpartitioning(..., 8) dan pembacaan kolom selektif (Batched Parquet Scan hanya membaca 2 kolom: Primary_Type_clean dan label):")
    add_code_block(
        doc,
        "AdaptiveSparkPlan -> HashAggregate -> Exchange hashpartitioning(Primary_Type_clean, label, 8)\n"
        "  -> HashAggregate (partial_count) -> Scan parquet gold_crimes_ml [2 columns batched]"
    )

    add_heading_custom(doc, "4.4 Pembahasan Kritis dan Keterbatasan", level=2)
    add_styled_paragraph(
        doc,
        "1. Analisis Perbandingan Model: Terdapat temuan menarik antara metrik berbasis ambang tetap (Weighted F1) dan pemeringkatan "
        "probabilitas (AUC-ROC). Decision Tree mencapai Accuracy tertinggi (85,55%) dan Weighted F1 tertinggi (0,8490) dengan inferensi "
        "cepat (10,18 detik) karena pemisahan aturan tegas pada fitur dominan seperti NARCOTICS (arrest rate 99,35%) dan pencurian di "
        "toko ritel. Namun, AUC-ROC Decision Tree hanya 0,5554 karena skor probabilitas pada daun pohon bersifat diskrit dan kurang "
        "terkalibrasi di berbagai ambang. Sebaliknya, Logistic Regression dengan bobot kelas seimbang (classWeight) menghasilkan "
        "AUC-ROC tertinggi (0,8770), PR-AUC tertinggi (0,8019), serta Recall kelas positif tertinggi (68,51% — meningkat signifikan dari "
        "baseline UTS tanpa bobot sebesar 56,31%), meski dengan trade-off waktu inferensi lebih lama (76,51 detik). Hal ini sejalan dengan "
        "temuan Maynard et al. (2023) mengenai pentingnya pemilihan metrik sesuai kebutuhan operasional: Decision Tree unggul untuk prediksi "
        "keputusan biner cepat, sedangkan Logistic Regression unggul bila dibutuhkan pemeringkatan probabilitas risiko penangkapan."
    )
    add_styled_paragraph(
        doc,
        "2. Analisis Kinerja Pemrosesan: Pada Skenario 1, ketika ukuran data meningkat 10× lipat (640.489 menjadi 6.411.549 baris), "
        "waktu eksekusi PySpark hanya naik 2,46× (29,951 detik menjadi 73,694 detik), sehingga throughput melonjak dari 21.384,6 menjadi "
        "87.002,3 baris/detik—membuktikan efektivitas amortisasi overhead pada data jutaan baris sebagaimana dibahas Theodorakopoulos et al. "
        "(2025). Pada Skenario 2, format kolom terkompresi Parquet memangkas ukuran disk 69,66% (1.825,62 MB ke 553,95 MB) dan mencapai "
        "speedup pembacaan 16,47× atas CSV (0,367 detik vs 6,046 detik). Sebaliknya, pada Skenario 3, Pandas+scikit-learn lebih cepat "
        "9,9× pada sampel 1% (0,983 detik vs 9,704 detik) dan 5,1× pada sampel 10% (6,745 detik vs 34,139 detik). Hal ini membuktikan "
        "bahwa pada data kecil–menengah yang muat di memori tunggal, PySpark lebih lambat akibat overhead JVM, penjadwalan task, dan "
        "shuffle (sejalan dengan Junaid et al., 2022), meski rasio ketertinggalan Spark menyempit separuhnya saat data naik dari 1% ke 10%."
    )
    add_styled_paragraph(
        doc,
        "3. Keterbatasan Eksperimen: Eksperimen berjalan pada Spark mode local[*] satu mesin di Google Colab (2 vCPU, 12,67 GB RAM), bukan "
        "klaster multi-node. Selain itu, percobaan algoritma keempat (GBTClassifier) melebihi batas waktu dan memori eksekusi sekuensial di "
        "Colab pada 6,41 juta baris, sehingga perbandingan final difokuskan pada tiga model yang tuntas (tetap memenuhi ketentuan minimal "
        "tiga algoritma untuk kelompok tiga anggota). Pembagian data juga masih memakai randomSplit acak, belum temporal split."
    )

    # ================= BAB V =================
    doc.add_page_break()
    add_heading_custom(doc, "BAB V KESIMPULAN DAN SARAN", level=1)
    add_styled_paragraph(
        doc,
        f"Kesimpulan: (1) Pipeline Medallion PySpark 4.0.5 berhasil memproses 8.104.658 baris Chicago Crimes menjadi 8.014.867 baris Gold ML "
        f"bersih, mengarantina 89.791 baris bermasalah, dan menghemat penyimpanan 69,66% pada format Parquet; (2) Pada evaluasi 1.603.318 "
        f"data uji, Decision Tree meraih Weighted F1 terbaik (0,8490) dan Accuracy (85,55%), sedangkan Logistic Regression dengan classWeight "
        f"meraih AUC-ROC terbaik (0,8770), PR-AUC (0,8019), dan Recall kelas positif (68,51%); (3) Benchmark 3× pengulangan membuktikan "
        f"speedup Parquet {speedup_fmt} atas CSV, skalabilitas PySpark yang sub-linear (10× data hanya 2,46× waktu), serta overhead JVM "
        f"yang membuat Pandas+scikit-learn lebih cepat pada data kecil (1%–10%) namun PySpark unggul dalam ketahanan memori pada skala penuh."
    )
    add_styled_paragraph(
        doc,
        "Saran: Disarankan menggunakan Logistic Regression berbobot bila membutuhkan skor probabilitas terkalibrasi (AUC-ROC tertinggi) "
        "atau Decision Tree/Random Forest bila mengutamakan kecepatan inferensi (~10 detik). Untuk pengembangan selanjutnya, terapkan "
        "temporal split (latih 2001–2021, uji 2022–2024), partisi Parquet berdasarkan Year, serta eksekusi GBT pada klaster multi-node."
    )

    # ================= AI STATEMENT =================
    doc.add_page_break()
    add_heading_custom(doc, "PERNYATAAN PENGGUNAAN AI GENERATIF", level=1)
    add_styled_paragraph(
        doc,
        "AI generatif dimanfaatkan sebagai alat bantu penyusunan struktur skrip pipeline PySpark, penataan skrip pembangun dokumen, dan "
        "perapian bahasa ilmiah laporan. Seluruh angka kualitas data, metrik evaluasi model (Logistic Regression, Decision Tree, Random "
        "Forest), grafik, dan waktu benchmark 3× pengulangan berasal langsung dari eksekusi nyata Google Colab (PySpark 4.0.5) yang telah "
        "diperiksa dan dipahami oleh seluruh anggota Kelompok 9."
    )

    # ================= DAFTAR PUSTAKA =================
    doc.add_page_break()
    add_heading_custom(doc, "DAFTAR PUSTAKA", level=1)
    refs = [
        "Chicago Police Department. (2024). Crimes – 2001 to Present [Dataset; snapshot 13 Juli 2024]. Chicago Data Portal. https://data.cityofchicago.org/d/ijzp-q8t2",
        "Djon, D., Jhawar, J., Drumm, K., & Tran, V. (2023). A comparative analysis of multiple methods for predicting a specific type of crime in the City of Chicago. arXiv. https://doi.org/10.48550/arXiv.2304.13464",
        "gymprathap. (2024). Chicago crime dataset [Dataset mirror]. Hugging Face. https://huggingface.co/datasets/gymprathap/Chicago-Crime-Dataset",
        "Junaid, M., Ali, S., Siddiqui, I. F., Nam, C., Qureshi, N. M. F., Kim, J., & Shin, D. R. (2022). Performance evaluation of data-driven intelligent algorithms for big data ecosystem. Wireless Personal Communications, 126(3), 2403–2423. https://doi.org/10.1007/s11277-021-09362-7",
        "Maynard, B. R., Vaughn, M. G., Prasad-Srivastava, S., Alsolami, A., DeLisi, M., & McGuire, D. (2023). Towards more accurate classification of risk of arrest among offenders on community supervision: An application of machine learning versus logistic regression. Criminal Behaviour and Mental Health. https://doi.org/10.1002/cbm.2289",
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., ... & Duchesnay, E. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
        "Sankul, R., Aruva, T. R., Kankal, S. V., Arrapogula, G., & Mohammed, S. K. (2025). Crime data analysis and prediction of arrest using machine learning. World Journal of Advanced Research and Reviews, 25(2). https://doi.org/10.30574/wjarr.2025.25.2.0385",
        "The Apache Software Foundation. (2025). PySpark documentation (Version 4.0.5). https://spark.apache.org/docs/latest/api/python/",
        "Theodorakopoulos, L., Karras, A., & Krimpas, G. A. (2025). Optimizing Apache Spark MLlib: Predictive performance of large-scale models for big data analytics. Algorithms, 18(2), 74. https://doi.org/10.3390/a18020074",
        "Xiong, Y. (2025). Research on crime occurrence prediction using machine learning methods—Considering four types of crime in Chicago. International Journal of New Developments in Engineering and Society, 9(1). https://doi.org/10.25236/IJNDES.2025.090102",
    ]
    for r in refs:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.first_line_indent = Cm(-1.0)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(r)
        run.font.name = "Times New Roman"
        run.font.size = Pt(11)

    # ================= LAMPIRAN =================
    doc.add_page_break()
    add_heading_custom(doc, "LAMPIRAN", level=1)
    add_heading_custom(doc, "Lampiran A. Tabel Kontribusi Anggota Kelompok 9", level=2)
    add_table(
        doc,
        ["Nama Anggota", "NIM", "Peran & Tugas Utama", "Kontribusi (%)"],
        [
            ["Khasfil Aziz Maulana", "240705055", "Perancangan & eksekusi pipeline Colab PySpark 4, feature engineering, benchmark kinerja, & finalisasi laporan", "33,4%"],
            ["Muhammad Ilham Mauridha", "240705094", "Data profiling, validasi karantina Silver/Gold, analisis evaluasi 3 model MLlib, & penyusunan materi Bab II–IV", "33,3%"],
            ["Syahri Ramadhan", "240705090", "Analisis EDA, interpretasi feature importance & error analysis, penyusunan slide presentasi UAS, & dokumentasi", "33,3%"],
        ],
        col_widths=[4.2, 2.5, 6.8, 2.0],
        font_size=9.5,
    )
    add_heading_custom(doc, "Lampiran B. Tautan Repositori Kode", level=2)
    add_styled_paragraph(
        doc,
        "Kode program lengkap (BD2026_U1_Kel09_UAS_Kode.ipynb) beserta output setiap sel dan seluruh berkas pendukung tersedia pada repositori GitHub Kelompok 9 (akses publik): https://github.com/khazz911/bigdata-chicago-crimes-kel09"
    )

    out_docx = BASE / "BD2026_U1_Kel09_UAS_Laporan.docx"
    doc.save(out_docx)
    print(f"Saved DOCX: {out_docx}")


# ======================== PPTX SLIDE GENERATOR (12 VISUAL SLIDES) ========================
from pptx.enum.shapes import MSO_SHAPE

NAVY = PptxRGB(15, 23, 42)
NAVY_CARD = PptxRGB(30, 41, 59)
AMBER = PptxRGB(245, 158, 11)
AMBER_LIGHT = PptxRGB(251, 191, 36)
BLUE = PptxRGB(37, 99, 235)
EMERALD = PptxRGB(16, 185, 129)
ROSE = PptxRGB(225, 29, 72)
WHITE = PptxRGB(255, 255, 255)
LIGHT_TEXT = PptxRGB(203, 213, 225)
DARK_TEXT = PptxRGB(15, 23, 42)
MUTED = PptxRGB(71, 85, 105)
BG_LIGHT = PptxRGB(241, 245, 249)
BORDER_GRAY = PptxRGB(203, 213, 225)
SOFT_BLUE = PptxRGB(239, 246, 255)
SOFT_AMBER = PptxRGB(255, 251, 235)
SOFT_EMERALD = PptxRGB(236, 253, 245)


def add_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, left, top, width, height, fill_color, border_color=None, rounded=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, PptxInches(left), PptxInches(top), PptxInches(width), PptxInches(height))
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = 0.04
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    if border_color is not None:
        sh.line.color.rgb = border_color
        sh.line.width = PptxPt(1)
    else:
        sh.line.fill.background()
    return sh


def add_textbox(slide, left, top, width, height, text, font_size=14, bold=False, color=DARK_TEXT, font_name="Plus Jakarta Sans", align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(PptxInches(left), PptxInches(top), PptxInches(width), PptxInches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = PptxPt(2)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name = font_name
    r.font.size = PptxPt(font_size)
    r.font.bold = bold
    r.font.color.rgb = color
    return box


def add_header(slide, tag, title, page_no, total=12):
    add_bg(slide, BG_LIGHT)
    add_rect(slide, 0, 0, 13.333, 1.05, NAVY, rounded=False)
    add_rect(slide, 0, 1.02, 13.333, 0.05, AMBER, rounded=False)
    add_textbox(slide, 0.55, 0.12, 10.0, 0.28, tag, font_size=10, bold=True, color=AMBER_LIGHT, font_name="JetBrains Mono")
    add_textbox(slide, 0.55, 0.38, 11.4, 0.55, title, font_size=21, bold=True, color=WHITE)
    badge = add_rect(slide, 12.05, 0.28, 0.85, 0.44, NAVY_CARD, border_color=AMBER_LIGHT)
    add_textbox(slide, 12.05, 0.34, 0.85, 0.35, f"{page_no}/{total}", font_size=12, bold=True, color=AMBER_LIGHT, font_name="JetBrains Mono", align=PP_ALIGN.CENTER)


def add_card(slide, left, top, width, height, title, body_lines, accent=BLUE, bg=WHITE, title_size=13.5, body_size=12):
    add_rect(slide, left, top, width, height, bg, border_color=BORDER_GRAY)
    add_rect(slide, left, top, width, 0.08, accent, rounded=False)
    add_textbox(slide, left + 0.18, top + 0.15, width - 0.36, 0.38, title, font_size=title_size, bold=True, color=NAVY)
    box = slide.shapes.add_textbox(PptxInches(left + 0.18), PptxInches(top + 0.54), PptxInches(width - 0.36), PptxInches(height - 0.65))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = PptxPt(2)
    for i, line in enumerate(body_lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = PptxPt(5)
        r = p.add_run()
        r.text = line
        r.font.name = "Plus Jakarta Sans"
        r.font.size = PptxPt(body_size)
        r.font.color.rgb = MUTED if i > 0 or len(body_lines) > 1 else DARK_TEXT


def add_kpi_card(slide, left, top, width, height, label, big_val, sub_val, accent=AMBER_LIGHT, dark=False):
    bg = NAVY_CARD if dark else WHITE
    border = accent if dark else BORDER_GRAY
    lbl_col = LIGHT_TEXT if dark else MUTED
    val_col = accent if dark else NAVY
    sub_col = WHITE if dark else MUTED
    add_rect(slide, left, top, width, height, bg, border_color=border)
    if not dark:
        add_rect(slide, left, top, 0.09, height, accent, rounded=False)
    add_textbox(slide, left + 0.18, top + 0.12, width - 0.3, 0.28, label, font_size=10.5, bold=True, color=lbl_col, font_name="JetBrains Mono")
    add_textbox(slide, left + 0.18, top + 0.40, width - 0.3, 0.48, big_val, font_size=22, bold=True, color=val_col)
    add_textbox(slide, left + 0.18, top + 0.90, width - 0.3, 0.35, sub_val, font_size=10.5, color=sub_col)


def add_pptx_table(slide, left, top, width, height, headers, rows, font_size=10.5, bold_cells=None):
    bold_cells = bold_cells or set()
    tbl_shape = slide.shapes.add_table(1 + len(rows), len(headers), PptxInches(left), PptxInches(top), PptxInches(width), PptxInches(height))
    tbl = tbl_shape.table
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(h)
        r.font.name = "Plus Jakarta Sans"
        r.font.size = PptxPt(font_size)
        r.font.bold = True
        r.font.color.rgb = AMBER_LIGHT
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE if i % 2 == 0 else PptxRGB(241, 245, 249)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(val)
            r.font.name = "Plus Jakarta Sans"
            r.font.size = PptxPt(font_size)
            is_b = (i, j) in bold_cells or j == 0
            r.font.bold = is_b
            r.font.color.rgb = BLUE if (i, j) in bold_cells else DARK_TEXT
    return tbl_shape


def add_framed_img(slide, img_path: Path, left, top, width, height, caption=None):
    from PIL import Image
    add_rect(slide, left, top, width, height, WHITE, border_color=BORDER_GRAY)
    pad = 0.10
    avail_w = width - 2 * pad
    avail_h = height - (0.42 if caption else 0.20)
    with Image.open(img_path) as im:
        iw, ih = im.size
    scale = min(avail_w / iw, avail_h / ih)
    draw_w, draw_h = iw * scale, ih * scale
    draw_left = left + (width - draw_w) / 2.0
    draw_top = top + pad + (avail_h - draw_h) / 2.0
    slide.shapes.add_picture(str(img_path), PptxInches(draw_left), PptxInches(draw_top), width=PptxInches(draw_w), height=PptxInches(draw_h))
    if caption:
        add_textbox(slide, left + 0.12, top + height - 0.34, width - 0.24, 0.28, caption, font_size=10, bold=True, color=MUTED, align=PP_ALIGN.CENTER)


def build_pptx():
    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank = prs.slide_layouts[6]

    evals = {e["model"]: e for e in RESULTS["evaluation"]}
    lr_e, dt_e, rf_e = evals["LogisticRegression"], evals["DecisionTree"], evals["RandomForest"]
    speedup_fmt = f"{RESULTS['bench_format']['speedup_parquet_vs_csv']:.2f}×"

    # ---------------- SLIDE 1: COVER ----------------
    s1 = prs.slides.add_slide(blank)
    add_bg(s1, NAVY)
    add_rect(s1, 0, 0, 0.18, 7.5, AMBER, rounded=False)
    add_rect(s1, 0.65, 0.75, 4.8, 0.42, NAVY_CARD, border_color=AMBER_LIGHT)
    add_textbox(s1, 0.75, 0.81, 4.6, 0.32, "MINI PROJECT UAS · BIG DATA (2032TI036)", font_size=11, bold=True, color=AMBER_LIGHT, font_name="JetBrains Mono", align=PP_ALIGN.CENTER)
    add_textbox(s1, 0.65, 1.40, 7.6, 2.1, "Analisis Pola Kriminalitas dan Klasifikasi Status Penangkapan (Arrest) di Kota Chicago", font_size=30, bold=True, color=WHITE)
    add_textbox(s1, 0.65, 3.60, 7.6, 0.7, "Arsitektur Pipeline Medallion PySpark 4.0.5 & Komparasi Model Spark MLlib", font_size=16, color=LIGHT_TEXT)

    add_rect(s1, 0.65, 4.65, 7.6, 1.45, NAVY_CARD, border_color=PptxRGB(51, 65, 85))
    add_textbox(s1, 0.85, 4.78, 7.2, 0.32, "KELOMPOK 9 · KELAS U1 · UIN AR-RANIRY BANDA ACEH", font_size=11.5, bold=True, color=AMBER_LIGHT, font_name="JetBrains Mono")
    add_textbox(s1, 0.85, 5.15, 7.2, 0.38, "Khasfil Aziz Maulana (240705055) · Muhammad Ilham Mauridha (240705094) · Syahri Ramadhan (240705090)", font_size=12, color=WHITE)
    add_textbox(s1, 0.85, 5.62, 7.2, 0.32, "Dosen Pengampu: Dr. Muhammad Chaidir, S.Kom., M.Kom. (2026)", font_size=11.5, color=LIGHT_TEXT)

    # Right KPI stack on Cover
    add_kpi_card(s1, 8.65, 1.35, 4.05, 1.38, "SKALA DATASET NYATA", "8,10 Juta Baris", "1,83 GB CSV → 554 MB Parquet (2001–2024)", AMBER_LIGHT, dark=True)
    add_kpi_card(s1, 8.65, 2.95, 4.05, 1.38, "PERBANDINGAN MODEL", "3 Model MLlib", "LR (AUC 0,8770) · DT (wF1 0,8490) · RF", EMERALD, dark=True)
    add_kpi_card(s1, 8.65, 4.55, 4.05, 1.38, "EFISIENSI PEMROSESAN", f"{speedup_fmt} Speedup", "Parquet vs CSV · Scaling Sub-Linear 2,46×", PptxRGB(96, 165, 250), dark=True)
    logo = ASSETS / "uin_logo.png"
    if logo.exists():
        s1.shapes.add_picture(str(logo), PptxInches(0.65), PptxInches(6.30), width=PptxInches(0.75))
        add_textbox(s1, 1.52, 6.45, 6.5, 0.45, "Program Studi Teknologi Informasi · FST UIN Ar-Raniry", font_size=11.5, color=LIGHT_TEXT)

    # ---------------- SLIDE 2: KONTEKS, 5V & RESEARCH GAP ----------------
    s2 = prs.slides.add_slide(blank)
    add_header(s2, "01 · KONTEKS, 5V BIG DATA, & RESEARCH GAP", "Mengapa Chicago Crimes & Posisi Penelitian", 2)
    add_card(s2, 0.55, 1.30, 3.95, 2.15, "VOLUME (Skala Besar)", ["• 8.104.658 baris × 22 kolom", "• 1.825,62 MB CSV → 553,95 MB Parquet", "• Hemat penyimpanan 69,66%"], BLUE)
    add_card(s2, 4.70, 1.30, 3.95, 2.15, "VELOCITY & VARIETY", ["• Snapshot batch 2001–2024", "• Multi-tipe: ID, timestamp, teks kategori,", "  kode distrik/beat/ward, GPS, & label biner"], EMERALD)
    add_card(s2, 8.85, 1.30, 3.95, 2.15, "VERACITY & VALUE", ["• 89.642 GPS kosong + 149 di luar Chicago", "• 614.831 Ward kosong (butuh karantina)", "• Value: pola kejahatan & prediksi Arrest"], AMBER)

    add_card(s2, 0.55, 3.68, 6.0, 2.45, "Research Gap (6 Artikel 2022–2025)", [
        "• Studi domain (Djon et al., 2023; Maynard et al., 2023; Xiong, 2025) memakai single-node Python pada sampel terbatas.",
        "• Riset Spark MLlib (Junaid et al., 2022; Theodorakopoulos et al., 2025) belum mengintegrasikan lapisan kualitas Medallion.",
    ], ROSE)
    add_card(s2, 6.75, 3.68, 6.05, 2.45, "Fokus Utama UAS Kelompok 9", [
        "1. Pipeline Medallion PySpark 4.0.5 pada skala penuh 8,10 juta baris.",
        "2. Komparasi 3 model MLlib (LR, DT, RF) + tuning + classWeight.",
        "3. Benchmark 3× ulangan: 10%–100%, CSV vs Parquet, Pandas vs Spark.",
    ], BLUE)
    add_rect(s2, 0.55, 6.32, 12.25, 0.72, SOFT_BLUE, border_color=BLUE)
    add_textbox(s2, 0.75, 6.48, 11.85, 0.42, "Catatan: Dataset 100% data nyata Chicago Data Portal (ijzp-q8t2) & tetap sama dengan UTS.", font_size=12.5, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

    # ---------------- SLIDE 3: ARSITEKTUR PIPELINE ----------------
    s3 = prs.slides.add_slide(blank)
    add_header(s3, "02 · ARSITEKTUR SISTEM", "Pipeline Medallion & Pencegahan Data Leakage", 3)
    add_framed_img(s3, ASSETS / "pipeline_diagram.png", 0.55, 1.25, 12.23, 4.35, "Arsitektur Bronze → Profiling/EDA → Cleaning/Quarantine → Silver → Gold ML → Split 80:20 → Model")
    add_card(s3, 0.55, 5.75, 3.92, 1.40, "1. ANSI-Safe Spark 4", ["try_cast & try_to_timestamp + validasi", "bounding box GPS Chicago."], BLUE, title_size=12, body_size=11)
    add_card(s3, 4.70, 5.75, 3.92, 1.40, "2. Anti-Data Leakage", ["randomSplit 80:20 (seed=42) dilakukan", "SEBELUM fitting OHE, Imputer, & Scaler."], EMERALD, title_size=12, body_size=11)
    add_card(s3, 8.85, 5.75, 3.93, 1.40, "3. Class Weight (74:26)", ["w0=0,6724 & w1=1,9503 dihitung", "eksklusif dari data latih (292 fitur)."], AMBER, title_size=12, body_size=11)

    # ---------------- SLIDE 4: KUALITAS DATA & EDA ----------------
    s4 = prs.slides.add_slide(blank)
    add_header(s4, "03 · KUALITAS DATA & EDA", "Hasil Lapisan Medallion & Pola Kriminalitas Chicago", 4)
    add_kpi_card(s4, 0.55, 1.30, 4.0, 1.25, "BRONZE (MENTAH PARQUET)", "8.104.658", "100,00% · 22 kolom · 138,12 dtk", BLUE)
    add_kpi_card(s4, 0.55, 2.70, 4.0, 1.25, "QUARANTINE (ISOLASI)", "89.791 (1,11%)", "Koordinat kosong / di luar Chicago", ROSE)
    add_kpi_card(s4, 0.55, 4.10, 4.0, 1.25, "SILVER & GOLD ML (BERSIH)", "8.014.867", "98,89% · 0 duplikat ID · 408,07 dtk", EMERALD)
    add_kpi_card(s4, 0.55, 5.50, 4.0, 1.25, "SPLIT & FEATURE ENG.", "6,41 jt / 1,60 jt", "292 fitur OHE · FE time 246,33 dtk", AMBER)

    add_framed_img(s4, ASSETS / "eda_1_tren_tahunan.png", 4.75, 1.30, 8.03, 2.72, "Tren Kasus & Arrest Rate (2001–2024)")
    add_framed_img(s4, ASSETS / "eda_2_top10_jenis_kejahatan.png", 4.75, 4.14, 8.03, 2.66, "Top 10 Kejahatan (NARCOTICS 99,3% vs THEFT 10,9%)")

    # ---------------- SLIDE 5: STRATEGI PEMODELAN & TUNING ----------------
    s5 = prs.slides.add_slide(blank)
    add_header(s5, "04 · STRATEGI PEMODELAN & TUNING", "Hyperparameter Tuning 3 Model Spark MLlib (TrainValidationSplit)", 5)
    t_rows = [
        [t["model"], str(t["grid_size"]), str(t["best_params"]), f"{t['best_val_auc']:.4f}", f"{t['tuning_time_s']:.2f} s"]
        for t in RESULTS["tuning"]
    ]
    add_pptx_table(
        s5, 0.55, 1.35, 12.23, 2.75,
        ["Algoritma Spark MLlib", "Grid", "Hyperparameter Terbaik", "Val AUC-ROC", "Waktu Tuning"],
        t_rows, font_size=11.5, bold_cells={(0, 3)}
    )
    add_card(s5, 0.55, 4.45, 3.92, 2.40, "Mengapa 3 Algoritma?", [
        "• Memenuhi syarat minimal 3 model untuk kelompok 3 anggota.",
        "• Membandingkan model linear (LR), pohon tunggal (DT), & ensemble (RF).",
    ], BLUE)
    add_card(s5, 4.70, 4.45, 3.92, 2.40, "Skema Tuning Hemat Colab", [
        "• ParamGridBuilder + TrainValidationSplit (trainRatio=0,8, seed=42).",
        "• Stream dari Parquet SSD (6g/8g driver memory) tanpa OOM.",
    ], EMERALD)
    add_card(s5, 8.85, 4.45, 3.93, 2.40, "Mengatasi Imbalance 74:26", [
        "• Penambahan weightCol='classWeight' pada semua model.",
        "• Recall kelas 1 LR naik dari 56,31% (UTS) → 68,51% (UAS).",
    ], AMBER)

    # ---------------- SLIDE 6: HASIL EVALUASI 3 MODEL ----------------
    s6 = prs.slides.add_slide(blank)
    add_header(s6, "05 · PERBANDINGAN MODEL", "Evaluasi pada Test Set yang Sama (1.603.318 Baris)", 6)
    e_rows = []
    for e in RESULTS["evaluation"]:
        e_rows.append([
            e["model"], f"{e['accuracy']:.4f}", f"{e['weighted_f1']:.4f}",
            f"{e['precision_cls1']:.4f}", f"{e['recall_cls1']:.4f}",
            f"{e['auc_roc']:.4f}", f"{e['pr_auc']:.4f}", f"{e['inference_time_s']:.2f}"
        ])
    add_pptx_table(
        s6, 0.55, 1.25, 12.23, 2.25,
        ["Model", "Accuracy", "Weighted F1", "Prec (Kls 1)", "Rec (Kls 1)", "AUC-ROC", "PR-AUC", "Inferensi (s)"],
        e_rows, font_size=11,
        bold_cells={(1, 1), (1, 2), (1, 3), (0, 4), (0, 5), (0, 6), (2, 7)}
    )
    add_framed_img(s6, FIGS_UAS / "uas_fig3_model_comparison.png", 0.55, 3.70, 7.35, 3.45, "Perbandingan Visual Metrik 3 Model")
    add_card(s6, 8.10, 3.70, 4.68, 3.45, "Ringkasan Pemenang", [
        f"• Weighted F1 & Accuracy Tertinggi: DecisionTree ({dt_e['weighted_f1']:.4f} | {dt_e['accuracy']*100:.2f}%).",
        f"• AUC-ROC, PR-AUC, & Recall Tertinggi: LogisticRegression ({lr_e['auc_roc']:.4f} | {lr_e['pr_auc']:.4f} | {lr_e['recall_cls1']*100:.2f}%).",
        f"• Inferensi Tercepat: RandomForest ({rf_e['inference_time_s']:.2f} dtk) & DT ({dt_e['inference_time_s']:.2f} dtk).",
    ], BLUE, body_size=11.5)

    # ---------------- SLIDE 7: CM & KURVA ROC ----------------
    s7 = prs.slides.add_slide(blank)
    add_header(s7, "06 · DIAGNOSTIK KLASIFIKASI", "Confusion Matrix & Kurva ROC Tiga Model", 7)
    add_framed_img(s7, FIGS_UAS / "uas_fig1_cm_4models.png", 0.55, 1.28, 6.0, 4.95, "Confusion Matrix pada 1.603.318 Baris Uji")
    add_framed_img(s7, FIGS_UAS / "uas_fig2_roc_4models.png", 6.75, 1.28, 6.03, 4.95, "Kurva ROC (LR 0,8770 > RF 0,8352 > DT 0,5554)")
    add_rect(s7, 0.55, 6.38, 12.23, 0.72, SOFT_AMBER, border_color=AMBER)
    add_textbox(s7, 0.75, 6.53, 11.83, 0.42, "Insight: DT menekan False Positive paling rendah (69.464), sedangkan LR menghasilkan pemeringkatan probabilitas paling mulus.", font_size=12, bold=True, color=NAVY, align=PP_ALIGN.CENTER)

    # ---------------- SLIDE 8: FEATURE IMPORTANCE & ERROR ANALYSIS ----------------
    s8 = prs.slides.add_slide(blank)
    add_header(s8, "07 · INTERPRETASI & ERROR ANALYSIS", "Fitur Paling Berpengaruh & Sumber Kesalahan Prediksi", 8)
    add_framed_img(s8, FIGS_UAS / "uas_fig4_feature_importance.png", 0.55, 1.28, 6.55, 5.80, "Top 15 Feature Importance (DecisionTree)")
    err_rows = [[r["Primary_Type_clean"], r["err_type"], f"{r['count']:,}"] for r in RESULTS["error_analysis_top12"][:6]]
    add_pptx_table(
        s8, 7.30, 1.28, 5.48, 3.15,
        ["Jenis Kejahatan", "Error", "Jumlah (Test Set)"],
        err_rows, font_size=11
    )
    add_card(s8, 7.30, 4.65, 5.48, 2.43, "Temuan Interpretasi & Error", [
        "• NARCOTICS mendominasi skor kepentingan (0,5708) karena arrest rate 99,35%.",
        "• BATTERY & ASSAULT menyumbang error FN/FP terbanyak karena penangkapan sangat bergantung situasi di TKP.",
    ], ROSE, body_size=11.5)

    # ---------------- SLIDE 9: SKALABILITAS ----------------
    s9 = prs.slides.add_slide(blank)
    add_header(s9, "08 · KINERJA PEMROSESAN (1)", "Skalabilitas Ukuran Data 10%–100% (3× Pengulangan)", 9)
    add_framed_img(s9, FIGS_UAS / "uas_fig5_scalability.png", 0.55, 1.28, 6.75, 5.80, "Grafik Skalabilitas Waktu Training + Inferensi PySpark")
    sc_rows = [[f"{r['fraction_pct']}%", f"{r['rows']:,}", f"{r['mean_s']:.2f} ± {r['std_s']:.2f}", f"{r['throughput_rows_per_s']:,.0f}"] for r in RESULTS["bench_scalability"]]
    add_pptx_table(s9, 7.50, 1.28, 5.28, 2.85, ["Ukuran", "Baris", "Waktu (s)", "Rows/s"], sc_rows, font_size=11, bold_cells={(3, 3)})
    add_kpi_card(s9, 7.50, 4.35, 5.28, 1.30, "RASIO PENINGKATAN (10% → 100%)", "10× Data = 2,46× Waktu", "Dari 29,95 dtk (0,64 jt) menjadi 73,69 dtk (6,41 jt)", EMERALD)
    add_kpi_card(s9, 7.50, 5.80, 5.28, 1.28, "EFISIENSI THROUGHPUT", "87.002 Baris/dtk", "Meningkat 4,07× dibanding skala 10% (21.385 rows/s)", BLUE)

    # ---------------- SLIDE 10: FORMAT & MESIN ----------------
    s10 = prs.slides.add_slide(blank)
    add_header(s10, "09 · KINERJA PEMROSESAN (2)", "CSV vs Parquet & Pandas + scikit-learn vs PySpark + MLlib", 10)
    add_framed_img(s10, FIGS_UAS / "uas_fig6_csv_vs_parquet.png", 0.55, 1.28, 5.98, 4.15, f"CSV (1.825 MB, 6,05s) vs Parquet (554 MB, 0,37s) → Speedup {speedup_fmt}")
    add_framed_img(s10, FIGS_UAS / "uas_fig7_pandas_vs_spark.png", 6.75, 1.28, 6.03, 4.15, "Pandas+sklearn vs PySpark+MLlib (3× ulangan)")
    add_card(s10, 0.55, 5.62, 5.98, 1.48, "Keunggulan Format Parquet", [
        f"• Memangkas penyimpanan 69,66% & mempercepat baca {speedup_fmt} lewat kompresi + columnar scan.",
    ], EMERALD, title_size=12.5, body_size=11.5)
    add_card(s10, 6.75, 5.62, 6.03, 1.48, "Overhead JVM Spark vs Pandas", [
        "• Data 1% (80k): Pandas 9,9× lebih cepat; Data 10% (801k): jarak menyempit jadi 5,1× (overhead JVM).",
    ], AMBER, title_size=12.5, body_size=11.5)

    # ---------------- SLIDE 11: PEMBAHASAN KRITIS & KETERBATASAN ----------------
    s11 = prs.slides.add_slide(blank)
    add_header(s11, "10 · PEMBAHASAN KRITIS & EVALUASI", "Sintesis Temuan, Keterbatasan, & Rekomendasi", 11)
    add_card(s11, 0.55, 1.30, 6.0, 2.75, "1. Trade-off Model Klasifikasi", [
        "• Decision Tree: unggul wF1 (0,8490) & Acc (85,55%) + inferensi cepat (10,18s), namun AUC (0,5554) rendah akibat probabilitas daun diskrit.",
        "• Logistic Regression: unggul AUC-ROC (0,8770) & Recall1 (68,51%) berkat classWeight, tapi inferensi 76,51s.",
    ], BLUE, body_size=11.5)
    add_card(s11, 6.75, 1.30, 6.03, 2.75, "2. Kapan Spark Unggul vs Lambat", [
        "• Data kecil–menengah (≤800k baris): Pandas unggul karena Spark menanggung overhead JVM, scheduling, & shuffle.",
        "• Skala penuh (8,10 jt baris): Spark stabil memproses 292 fitur secara sub-linear tanpa kehabisan RAM.",
    ], EMERALD, body_size=11.5)
    add_card(s11, 0.55, 4.25, 6.0, 2.80, "3. Keterbatasan Eksperimen", [
        "• Berjalan pada mode local[*] satu mesin di Google Colab (2 CPU, 12,67 GB RAM), bukan klaster multi-node.",
        "• GBTClassifier sekuensial melampaui batas waktu/memori kontainer pada 6,41 jt baris; pembagian masih randomSplit.",
    ], ROSE, body_size=11.5)
    add_card(s11, 6.75, 4.25, 6.03, 2.80, "4. Saran Pengembangan", [
        "• Pakai LR untuk ranking risiko (AUC), atau DT/RF untuk keputusan real-time (~10 detik).",
        "• Terapkan temporal split (2001–2021 latih, 2022–2024 uji) & partisi Parquet per Year di klaster multi-node.",
    ], AMBER, body_size=11.5)

    # ---------------- SLIDE 12: KESIMPULAN & PENUTUP ----------------
    s12 = prs.slides.add_slide(blank)
    add_bg(s12, NAVY)
    add_rect(s12, 0, 0, 0.18, 7.5, AMBER, rounded=False)
    add_textbox(s12, 0.65, 0.55, 10.0, 0.35, "11 · KESIMPULAN & PENUTUP", font_size=12, bold=True, color=AMBER_LIGHT, font_name="JetBrains Mono")
    add_textbox(s12, 0.65, 0.95, 12.0, 0.75, "Kesimpulan Utama Mini Project UAS", font_size=28, bold=True, color=WHITE)

    add_kpi_card(s12, 0.65, 2.05, 3.85, 2.45, "01 · PIPELINE MEDALLION", "8,01 Juta Bersih", "8,10 jt Bronze → 89.791 Quarantine → 8,01 jt Gold ML (hemat disk 69,66%, bebas leakage).", PptxRGB(96, 165, 250), dark=True)
    add_kpi_card(s12, 4.74, 2.05, 3.85, 2.45, "02 · PERBANDINGAN MODEL", "DT 0,849 | LR 0,877", "DT terbaik di wF1 (0,8490) & Acc (85,55%); LR terbaik di AUC-ROC (0,8770) & Recall1 (68,51%).", EMERALD, dark=True)
    add_kpi_card(s12, 8.83, 2.05, 3.85, 2.45, "03 · KINERJA PEMROSESAN", f"Parquet {speedup_fmt}", "Scaling sub-linear 2,46× untuk 10× data; Pandas unggul di data kecil akibat overhead JVM Spark.", AMBER_LIGHT, dark=True)

    add_rect(s12, 0.65, 5.10, 12.03, 1.25, NAVY_CARD, border_color=AMBER_LIGHT)
    add_textbox(s12, 0.90, 5.45, 11.5, 0.55, "Terima Kasih — Kelompok 9 Kelas U1", font_size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    out_pptx = BASE / "BD2026_U1_Kel09_UAS_Slide.pptx"
    prs.save(out_pptx)
    print(f"Saved redesigned 12-slide PPTX: {out_pptx}")


if __name__ == "__main__":
    build_docx()
    build_pptx()
