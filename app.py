import streamlit as st
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from datetime import date
from io import BytesIO
import re

st.set_page_config(page_title="Generator SPTJM RPATA", page_icon="📄", layout="centered")

MONTHS = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
]

def tanggal_id(d):
    if not d:
        return ""
    return f"{d.day} {MONTHS[d.month - 1]} {d.year}"

def clean(value):
    return str(value).strip() if value is not None else ""

def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)

def set_run_font(run, size=11, bold=False, italic=False):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic

def add_text(doc, text="", bold=False, align=None, size=11, before=0, after=0,
             left=0, first=0, keep=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.left_indent = Cm(left)
    p.paragraph_format.first_line_indent = Cm(first)
    if align is not None:
        p.alignment = align
    if keep:
        p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold)
    return p

def add_rich(doc, parts, align=None, left=0, first=0, after=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.left_indent = Cm(left)
    p.paragraph_format.first_line_indent = Cm(first)
    if align is not None:
        p.alignment = align
    for text, bold in parts:
        r = p.add_run(text)
        set_run_font(r, bold=bold)
    return p

def add_label(doc, label, value, left=0):
    add_rich(doc, [(f"{label:<15}: ", False), (clean(value), False)], left=left)

def build_doc(data, maintenance):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.0)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    style.font.size = Pt(11)

    add_text(doc, clean(data["kop"]) or "KOP SURAT KEMENTERIAN NEGARA/LEMBAGA",
             bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=12)
    add_text(doc, "SURAT PERNYATAAN TANGGUNG JAWAB MUTLAK",
             bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    if maintenance:
        add_text(doc, "PEMBAYARAN KEPADA PENYEDIA",
                 bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    else:
        add_text(doc, "PEMBAYARAN KEPADA PENYEDIA TANPA MASA PEMELIHARAAN",
                 bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_text(doc, f"Nomor {clean(data['nomor_sptjm'])}",
             align=WD_ALIGN_PARAGRAPH.CENTER, after=12)

    add_text(doc, "Yang bertanda tangan di bawah ini:")
    add_label(doc, "Nama", data["nama_ppk"], left=0.5)
    add_label(doc, "NIP/NRP", data["nip_ppk"], left=0.5)
    add_rich(doc, [("Jabatan         : Pejabat Pembuat Komitmen Satuan Kerja ", False),
                   (clean(data["nama_satker"]), False)], left=0.5, after=4)
    add_text(doc, "Menyatakan dengan sesungguhnya bahwa:", after=2)

    add_rich(doc, [
        ("1. Sehubungan dengan pekerjaan ", False), (clean(data["uraian_pekerjaan"]), False),
        (" yang dilaksanakan oleh Penyedia ", False), (clean(data["nama_penyedia"]), False),
        (" berdasarkan Kontrak nomor ", False), (clean(data["nomor_kontrak"]), False),
        (" tanggal ", False), (tanggal_id(data["tanggal_kontrak"]), False),
        (" nilai kontrak ", False), (clean(data["nilai_kontrak"]), False),
        (" dengan kondisi sebagai berikut:", False)
    ], left=0.5, first=-0.5, after=2)

    if maintenance:
        add_rich(doc, [
            ("a. telah dilakukan penampungan melalui Rekening Penampungan Akhir Tahun Anggaran (RPATA) sebesar Rp/mata uang valas*) ", False),
            (clean(data["nilai_rpata"]), False),
            (" berdasarkan SPM penampungan nomor ", False), (clean(data["nomor_spm"]), False),
            (" tanggal ", False), (tanggal_id(data["tanggal_spm"]), False),
            (" dan SP2D nomor ", False), (clean(data["nomor_sp2d"]), False),
            (" tanggal ", False), (tanggal_id(data["tanggal_sp2d"]), False), (".", False)
        ], left=1.0, first=-0.5, after=2)
        add_rich(doc, [
            ("b. sampai dengan tanggal ", False), (tanggal_id(data["tanggal_pemeriksaan"]), False),
            (" kemajuan pekerjaan telah terselesaikan 100% (seratus persen) atau sebesar Rp/mata uang valas*) ", False),
            (clean(data["nilai_pekerjaan"]), False),
            (" sesuai Berita Acara Serah Terima (BAST) nomor ", False), (clean(data["nomor_bast"]), False),
            (" tanggal ", False), (tanggal_id(data["tanggal_bast"]), False), (".", False)
        ], left=1.0, first=-0.5, after=2)
        add_rich(doc, [
            ("c. Penyedia telah menyampaikan jaminan pemeliharaan/jaminan pembayaran sesuai dengan ketentuan peraturan perundang-undangan yang diterbitkan oleh ", False),
            (clean(data["penerbit_jaminan"]), False), (" nomor jaminan ", False),
            (clean(data["nomor_jaminan"]), False), (" tanggal ", False),
            (tanggal_id(data["tanggal_jaminan"]), False),
            (" sebesar Rp/mata uang valas*) ", False), (clean(data["nilai_jaminan"]), False),
            (" (", False), (clean(data["terbilang_jaminan"]), False),
            (") dengan masa penjaminan dari tanggal ", False),
            (tanggal_id(data["mulai_penjaminan"]), False), (" hingga tanggal ", False),
            (tanggal_id(data["selesai_penjaminan"]), False), (".", False)
        ], left=1.0, first=-0.5, after=2)
        add_rich(doc, [
            ("d. atas penyelesaian pekerjaan sebagaimana dimaksud dalam huruf b di atas, diajukan permintaan pencairan dana dari Rekening Penampungan Akhir Tahun Anggaran (RPATA) untuk dipindahbukukan ke rekening Penyedia sebesar Rp/jenis mata uang valas*) ", False),
            (clean(data["nilai_pindahbukuan"]), False), (" (", False),
            (clean(data["terbilang_pembayaran"]), False), (").", False)
        ], left=1.0, first=-0.5, after=3)
    else:
        add_rich(doc, [
            ("a. telah dilakukan penampungan dana melalui Rekening Penampungan Akhir Tahun Anggaran (RPATA) sebesar Rp/mata uang valas*) ", False),
            (clean(data["nilai_rpata"]), False),
            (" berdasarkan SPM nomor ", False), (clean(data["nomor_spm"]), False),
            (" tanggal ", False), (tanggal_id(data["tanggal_spm"]), False),
            (" dan SP2D nomor ", False), (clean(data["nomor_sp2d"]), False),
            (" tanggal ", False), (tanggal_id(data["tanggal_sp2d"]), False), (".", False)
        ], left=1.0, first=-0.5, after=2)
        add_rich(doc, [
            ("b. kemajuan pekerjaan yang telah terselesaikan sampai dengan tanggal ", False),
            (tanggal_id(data["tanggal_selesai"]), False),
            (" adalah sebesar Rp/mata uang valas*) ", False), (clean(data["nilai_pekerjaan"]), False),
            (" sesuai Berita Acara Serah Terima (BAST) nomor ", False),
            (clean(data["nomor_bast"]), False), (" tanggal ", False),
            (tanggal_id(data["tanggal_bast"]), False), (".", False)
        ], left=1.0, first=-0.5, after=2)
        add_rich(doc, [
            ("c. atas penyelesaian pekerjaan sebagaimana dimaksud dalam huruf b di atas, diajukan permintaan pencairan dana dari Rekening Penampungan Akhir Tahun Anggaran (RPATA) untuk dipindahbukukan ke rekening Penyedia sebesar Rp/mata uang valas*) ", False),
            (clean(data["nilai_pindahbukuan"]), False), (" (", False),
            (clean(data["terbilang_pembayaran"]), False), (").", False)
        ], left=1.0, first=-0.5, after=3)

    add_text(doc, "2. Saya menyatakan perhitungan dan kondisi pekerjaan sebagaimana dimaksud pada angka 1 adalah benar adanya dan saya bertanggung jawab secara mutlak apabila terjadi kerugian negara atas pembayaran dari Rekening Penampungan Akhir Tahun Anggaran (RPATA) tersebut.",
             left=0.5, first=-0.5, after=3)
    add_text(doc, "3. Jika di kemudian hari terdapat kerugian negara dari pembayaran ini, saya bersedia bertanggung jawab.",
             left=0.5, first=-0.5, after=3)
    add_text(doc, "Demikian pernyataan ini kami buat dengan sebenar-benarnya.", after=12)

    add_text(doc, f"{clean(data['kota'])}, {tanggal_id(data['tanggal_surat'])}",
             align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_text(doc, "Pembuat Pernyataan", align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_text(doc, "Pejabat Pembuat Komitmen,", align=WD_ALIGN_PARAGRAPH.RIGHT, after=42)
    add_text(doc, clean(data["nama_ppk"]), align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True)
    add_text(doc, f"NIP/NRP {clean(data['nip_ppk'])}", align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_text(doc, "*) coret yang tidak perlu", size=9, before=8)

    out = BytesIO()
    doc.save(out)
    out.seek(0)
    return out

st.title("Generator SPTJM Pembayaran RPATA")
st.caption("Pilih jenis kontrak, lengkapi data satker, lalu unduh surat dalam format Word.")

jenis = st.radio(
    "Apakah kontrak mensyaratkan masa pemeliharaan?",
    ["Tidak dengan masa pemeliharaan (Lampiran H.II)",
     "Dengan masa pemeliharaan (Lampiran H.I)"],
    horizontal=False
)
maintenance = jenis.startswith("Dengan")

with st.form("form_sptjm"):
    st.subheader("A. Identitas surat dan satker")
    kop = st.text_area("Kop surat (opsional)", value="KOP SURAT KEMENTERIAN NEGARA/LEMBAGA",
                       help="Ganti dengan kop surat resmi satker; dapat dikosongkan.")
    c1, c2 = st.columns(2)
    with c1:
        nomor_sptjm = st.text_input("Nomor SPTJM")
        nama_ppk = st.text_input("Nama PPK")
        nip_ppk = st.text_input("NIP/NRP PPK")
        nama_satker = st.text_input("Nama satker")
    with c2:
        kota = st.text_input("Kota")
        tanggal_surat = st.date_input("Tanggal surat", value=date.today(), format="DD/MM/YYYY")

    st.subheader("B. Data pekerjaan dan kontrak")
    uraian_pekerjaan = st.text_area("Uraian pekerjaan")
    nama_penyedia = st.text_input("Nama penyedia")
    c1, c2 = st.columns(2)
    with c1:
        nomor_kontrak = st.text_input("Nomor kontrak")
        tanggal_kontrak = st.date_input("Tanggal kontrak", value=date.today(), key="tgl_kontrak", format="DD/MM/YYYY")
        nilai_kontrak = st.text_input("Nilai kontrak (Rp/mata uang valas)")
        nilai_rpata = st.text_input("Nilai kontrak yang ditampung di RPATA (Rp/mata uang valas)")
    with c2:
        nomor_spm = st.text_input("Nomor SPM penampungan RPATA")
        tanggal_spm = st.date_input("Tanggal SPM penampungan", value=date.today(), key="tgl_spm", format="DD/MM/YYYY")
        nomor_sp2d = st.text_input("Nomor SP2D")
        tanggal_sp2d = st.date_input("Tanggal SP2D", value=date.today(), key="tgl_sp2d", format="DD/MM/YYYY")

    st.subheader("C. Penyelesaian pekerjaan dan BAST")
    if maintenance:
        tanggal_pemeriksaan = st.date_input("Tanggal pemeriksaan pekerjaan", value=date.today(), key="tgl_periksa", format="DD/MM/YYYY")
    else:
        tanggal_selesai = st.date_input("Tanggal pekerjaan selesai", value=date.today(), key="tgl_selesai", format="DD/MM/YYYY")
    nilai_pekerjaan = st.text_input(
        "Nilai pekerjaan per tanggal pemeriksaan" if maintenance else
        "Nilai total pekerjaan pada tanggal selesai (Rp/mata uang valas)"
    )
    c1, c2 = st.columns(2)
    with c1:
        nomor_bast = st.text_input("Nomor BAST")
    with c2:
        tanggal_bast = st.date_input("Tanggal BAST", value=date.today(), key="tgl_bast", format="DD/MM/YYYY")

    if maintenance:
        st.subheader("D. Jaminan pemeliharaan")
        penerbit_jaminan = st.text_input("Nama penyedia/penerbit jaminan pemeliharaan")
        c1, c2 = st.columns(2)
        with c1:
            nomor_jaminan = st.text_input("Nomor jaminan pemeliharaan")
            tanggal_jaminan = st.date_input("Tanggal jaminan pemeliharaan", value=date.today(), key="tgl_jaminan", format="DD/MM/YYYY")
            nilai_jaminan = st.text_input("Nilai jaminan pemeliharaan (Rp/mata uang valas)")
            terbilang_jaminan = st.text_input("Terbilang nilai jaminan pemeliharaan")
        with c2:
            mulai_penjaminan = st.date_input("Tanggal mulai masa penjaminan", value=date.today(), key="tgl_mulai", format="DD/MM/YYYY")
            selesai_penjaminan = st.date_input("Tanggal selesai masa penjaminan", value=date.today(), key="tgl_akhir", format="DD/MM/YYYY")

    st.subheader("E. Pembayaran kepada penyedia")
    c1, c2 = st.columns(2)
    with c1:
        nilai_pindahbukuan = st.text_input("Nilai yang dipindahbukukan ke rekening penyedia (Rp/mata uang valas)")
    with c2:
        terbilang_pembayaran = st.text_input("Terbilang nilai pembayaran")
    submitted = st.form_submit_button("Buat dokumen Word", type="primary", use_container_width=True)

if submitted:
    required = {
        "Nomor SPTJM": nomor_sptjm, "Nama PPK": nama_ppk, "NIP/NRP PPK": nip_ppk,
        "Nama satker": nama_satker, "Uraian pekerjaan": uraian_pekerjaan,
        "Nama penyedia": nama_penyedia, "Nomor kontrak": nomor_kontrak,
        "Nilai kontrak": nilai_kontrak, "Nilai RPATA": nilai_rpata,
        "Nomor SPM": nomor_spm, "Nomor SP2D": nomor_sp2d,
        "Nilai pekerjaan": nilai_pekerjaan, "Nomor BAST": nomor_bast,
        "Nilai pindahbukukan": nilai_pindahbukuan, "Terbilang pembayaran": terbilang_pembayaran,
        "Kota": kota
    }
    if maintenance:
        required.update({
            "Nama penerbit jaminan": penerbit_jaminan, "Nomor jaminan": nomor_jaminan,
            "Nilai jaminan": nilai_jaminan, "Terbilang jaminan": terbilang_jaminan
        })
    missing = [k for k, v in required.items() if not clean(v)]
    if missing:
        st.error("Mohon lengkapi kolom wajib berikut: " + ", ".join(missing))
    else:
        data = {
            "kop": kop, "nomor_sptjm": nomor_sptjm, "nama_ppk": nama_ppk,
            "nip_ppk": nip_ppk, "nama_satker": nama_satker, "kota": kota,
            "tanggal_surat": tanggal_surat, "uraian_pekerjaan": uraian_pekerjaan,
            "nama_penyedia": nama_penyedia, "nomor_kontrak": nomor_kontrak,
            "tanggal_kontrak": tanggal_kontrak, "nilai_kontrak": nilai_kontrak,
            "nilai_rpata": nilai_rpata, "nomor_spm": nomor_spm,
            "tanggal_spm": tanggal_spm, "nomor_sp2d": nomor_sp2d,
            "tanggal_sp2d": tanggal_sp2d, "nilai_pekerjaan": nilai_pekerjaan,
            "nomor_bast": nomor_bast, "tanggal_bast": tanggal_bast,
            "nilai_pindahbukuan": nilai_pindahbukuan,
            "terbilang_pembayaran": terbilang_pembayaran
        }
        if maintenance:
            data.update({
                "tanggal_pemeriksaan": tanggal_pemeriksaan,
                "penerbit_jaminan": penerbit_jaminan, "nomor_jaminan": nomor_jaminan,
                "tanggal_jaminan": tanggal_jaminan, "nilai_jaminan": nilai_jaminan,
                "terbilang_jaminan": terbilang_jaminan,
                "mulai_penjaminan": mulai_penjaminan, "selesai_penjaminan": selesai_penjaminan
            })
            filename = "SPTJM_dengan_masa_pemeliharaan.docx"
        else:
            data["tanggal_selesai"] = tanggal_selesai
            filename = "SPTJM_tanpa_masa_pemeliharaan.docx"

        docx = build_doc(data, maintenance)
        st.success("Dokumen berhasil dibuat. Periksa kembali isi dan format sebelum ditandatangani.")
        st.download_button(
            "Unduh SPTJM dalam Word (.docx)",
            data=docx,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

st.divider()
st.caption("Catatan: aplikasi ini menyusun dokumen berdasarkan format Lampiran H.I/H.II yang diberikan. Pastikan data, redaksi, kop surat, dan hasil akhir telah diverifikasi oleh pejabat/ satker sebelum digunakan.")
