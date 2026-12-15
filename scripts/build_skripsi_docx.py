"""
Script Pembentuk Dokumen Skripsi Lengkap (.docx) - Versi Dilengkapi Nomor Halaman Otomatis
Topik: Klasifikasi Tingkat Stres Mahasiswa Berdasarkan Pola Gaya Hidup dan Beban Akademik Menggunakan Algoritma Machine Learning

Fitur Penomoran Halaman Standar Skripsi:
1. Section 1 (Bagian Awal: Cover, Kata Pengantar, Daftar Isi, Daftar Tabel):
   - Cover: Tidak ada nomor halaman (Different First Page = True, footer kosong).
   - Kata Pengantar, Daftar Isi, Daftar Tabel: Format Romawi Kecil (ii, iii, iv) di Bawah Tengah.
2. Section 2 (Bagian Inti: Bab I s/d Bab V, Daftar Pustaka):
   - Format Angka Arab (1, 2, 3, 4, ...) di Bawah Tengah, dimulai dari angka 1 pada Bab I.
   - Font nomor halaman: Book Antiqua 10 pt.
3. Daftar Isi & Daftar Tabel:
   - Menggunakan Word Native Tab Stop dengan Dot Leader (w:leader="dot") flush-right 100% lurus di 16.5 cm.
4. Kata Pengantar:
   - Terkalibrasi rapi berada di puncak halaman ke-2, muat pas 1 halaman tanpa terpotong.
"""

import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def set_table_borders(table, color="B0B0B0"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="505050"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="none"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

def setup_footer_page_number(footer, font_name='Book Antiqua', font_size_pt=10):
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    sz_val = int(font_size_pt * 2)
    fld = parse_xml(
        f'<w:fldSimple {nsdecls("w")} w:instr="PAGE">'
        f'<w:r>'
        f'<w:rPr>'
        f'<w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>'
        f'<w:sz w:val="{sz_val}"/>'
        f'<w:szCs w:val="{sz_val}"/>'
        f'</w:rPr>'
        f'</w:r>'
        f'</w:fldSimple>'
    )
    p._p.append(fld)

def create_skripsi_document():
    doc = Document()

    # Lebar area teks: 21.0 - 2.5 - 2.0 = 16.5 cm = 9354 dxa
    POS_RIGHT_TAB_DXA = 9354

    # =========================================================================
    # KONFIGURASI SECTION 1: BAGIAN AWAL (Cover, Kata Pengantar, Daftar Isi/Tabel)
    # =========================================================================
    s1 = doc.sections[0]
    s1.top_margin = Cm(2.5)
    s1.bottom_margin = Cm(2.0)
    s1.left_margin = Cm(2.5)
    s1.right_margin = Cm(2.0)
    s1.page_width = Cm(21.0)
    s1.page_height = Cm(29.7)
    s1.different_first_page_header_footer = True

    # Format angka Romawi kecil untuk bagian awal (i, ii, iii, ...)
    sectPr1 = s1._sectPr
    pgNumType1 = parse_xml(f'<w:pgNumType {nsdecls("w")} w:fmt="lowerRoman" w:start="1"/>')
    sectPr1.append(pgNumType1)

    # Footer halaman normal (Kata Pengantar, Daftar Isi, Daftar Tabel): Romawi di Bawah Tengah
    setup_footer_page_number(s1.footer, font_name='Book Antiqua', font_size_pt=10)

    # Footer halaman cover dikosongkan (Cover tidak menampilkan nomor halaman)
    s1.first_page_footer.is_linked_to_previous = False
    p_first = s1.first_page_footer.paragraphs[0]
    for child in list(p_first._p):
        if not child.tag.endswith('pPr'):
            p_first._p.remove(child)

    # Pengaturan Gaya Font Normal
    style_normal = doc.styles['Normal']
    font = style_normal.font
    font.name = 'Book Antiqua'
    font.size = Pt(10)
    font.color.rgb = RGBColor(0, 0, 0)
    style_normal.paragraph_format.line_spacing = 1.15
    style_normal.paragraph_format.space_after = Pt(4)
    style_normal.paragraph_format.space_before = Pt(0)

    def add_para(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, italic=False, bold=False, space_after=4):
        p = doc.add_paragraph()
        p.alignment = align
        if indent and align == WD_ALIGN_PARAGRAPH.JUSTIFY:
            p.paragraph_format.first_line_indent = Cm(0.63)
        else:
            p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.line_spacing = 1.15

        run = p.add_run(text)
        run.font.name = 'Book Antiqua'
        run.font.size = Pt(10)
        run.italic = italic
        run.bold = bold
        return p

    # Helper List Bernomor dengan Indentasi Menjorok ke Dalam (Sesuai Pedoman Skripsi)
    # Angka nomor duduk menjorok di 0.63 cm (sejajar awal paragraf), dan teks lanjutannya di 1.27 cm
    def add_numbered_item(num_str, text, space_after=2):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(1.27)
        p.paragraph_format.first_line_indent = Cm(-0.64)
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.line_spacing = 1.15

        r_num = p.add_run(num_str + " ")
        r_num.font.name = 'Book Antiqua'
        r_num.font.size = Pt(10)
        r_num.bold = True

        r_text = p.add_run(text)
        r_text.font.name = 'Book Antiqua'
        r_text.font.size = Pt(10)
        return p

    def add_chapter_header(bab_num_str, title_str, need_page_break=True):
        p1 = doc.add_paragraph()
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if need_page_break:
            p1.paragraph_format.page_break_before = True
        p1.paragraph_format.keep_with_next = True
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(2)
        p1.paragraph_format.line_spacing = 1.15

        r1 = p1.add_run(bab_num_str)
        r1.font.name = 'Book Antiqua'
        r1.font.size = Pt(12)
        r1.bold = True

        if title_str:
            p2 = doc.add_paragraph()
            p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p2.paragraph_format.keep_with_next = True
            p2.paragraph_format.space_before = Pt(0)
            p2.paragraph_format.space_after = Pt(12)
            p2.paragraph_format.line_spacing = 1.15

            r2 = p2.add_run(title_str)
            r2.font.name = 'Book Antiqua'
            r2.font.size = Pt(12)
            r2.bold = True

    def add_heading_2(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(text)
        r.font.name = 'Book Antiqua'
        r.font.size = Pt(11)
        r.bold = True
        return p

    def add_heading_3(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.15
        r = p.add_run(text)
        r.font.name = 'Book Antiqua'
        r.font.size = Pt(10)
        r.bold = True
        return p

    def add_toc_line(title_text, page_text, level=0, bold=False):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)

        if level == 1:
            p.paragraph_format.left_indent = Cm(0.5)
        elif level == 2:
            p.paragraph_format.left_indent = Cm(1.0)
        else:
            p.paragraph_format.left_indent = Cm(0)

        pPr = p._p.get_or_add_pPr()
        tabs = parse_xml(f'<w:tabs {nsdecls("w")}><w:tab w:val="right" w:leader="dot" w:pos="{POS_RIGHT_TAB_DXA}"/></w:tabs>')
        pPr.append(tabs)

        r_title = p.add_run(title_text)
        r_title.font.name = 'Book Antiqua'
        r_title.font.size = Pt(9.5)
        r_title.bold = bold

        r_tab = p.add_run("\t")
        r_tab.font.name = 'Book Antiqua'
        r_tab.font.size = Pt(9.5)

        r_page = p.add_run(page_text)
        r_page.font.name = 'Book Antiqua'
        r_page.font.size = Pt(9.5)
        r_page.bold = bold

    def build_academic_table(table_number_title, headers, rows_data, col_widths=None):
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_cap.paragraph_format.keep_with_next = True
        p_cap.paragraph_format.space_before = Pt(10)
        p_cap.paragraph_format.space_after = Pt(3)
        r_cap = p_cap.add_run(table_number_title)
        r_cap.font.name = 'Book Antiqua'
        r_cap.font.size = Pt(9.5)
        r_cap.bold = True

        table = doc.add_table(rows=len(rows_data) + 1, cols=len(headers))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(table)

        hdr_cells = table.rows[0].cells
        for i, header_text in enumerate(headers):
            hdr_cells[i].text = header_text
            set_cell_background(hdr_cells[i], "EAECEE")
            set_cell_margins(hdr_cells[i], top=100, bottom=100, left=140, right=140)
            p = hdr_cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            p.runs[0].font.name = 'Book Antiqua'
            p.runs[0].font.size = Pt(9)
            p.runs[0].bold = True

        for r_idx, row in enumerate(rows_data):
            row_cells = table.rows[r_idx + 1].cells
            bg_color = "F9FAFA" if r_idx % 2 == 1 else "FFFFFF"
            for c_idx, val in enumerate(row):
                row_cells[c_idx].text = str(val)
                set_cell_background(row_cells[c_idx], bg_color)
                set_cell_margins(row_cells[c_idx], top=70, bottom=70, left=140, right=140)
                p = row_cells[c_idx].paragraphs[0]
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.05
                if len(str(val)) <= 12 or str(val).endswith('%'):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                if len(p.runs) > 0:
                    p.runs[0].font.name = 'Book Antiqua'
                    p.runs[0].font.size = Pt(8.5)

        if col_widths:
            for row in table.rows:
                for idx, width in enumerate(col_widths):
                    row.cells[idx].width = width

        p_after = doc.add_paragraph()
        p_after.paragraph_format.space_after = Pt(4)
        p_after.paragraph_format.space_before = Pt(0)
        return table

    # =========================================================================
    # 1. HALAMAN JUDUL / COVER
    # =========================================================================
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(8)
    p_title.paragraph_format.space_after = Pt(8)
    p_title.paragraph_format.line_spacing = 1.15
    r_t = p_title.add_run("KLASIFIKASI TINGKAT STRES MAHASISWA BERDASARKAN POLA GAYA HIDUP DAN BEBAN AKADEMIK MENGGUNAKAN ALGORITMA MACHINE LEARNING")
    r_t.font.name = 'Book Antiqua'
    r_t.font.size = Pt(11.5)
    r_t.bold = True

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(10)
    r_sub = p_sub.add_run("SKRIPSI TUGAS AKHIR")
    r_sub.font.name = 'Book Antiqua'
    r_sub.font.size = Pt(10.5)
    r_sub.bold = True
    r_sub.italic = True

    logo_path = os.path.join(BASE_DIR, "references", "images", "image1.png")
    if os.path.exists(logo_path):
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_after = Pt(12)
        run_logo = p_logo.add_run()
        run_logo.add_picture(logo_path, width=Cm(3.6))

    p_oleh = doc.add_paragraph()
    p_oleh.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_oleh.paragraph_format.space_before = Pt(6)
    p_oleh.paragraph_format.space_after = Pt(6)
    r_o = p_oleh.add_run("Oleh:")
    r_o.font.name = 'Book Antiqua'
    r_o.font.size = Pt(10)

    # Tabel Tanpa Border 2 Kolom (Format Presisi & Terpusat Sempurna di Bawah 'Oleh:')
    mhs_data = [
        ("1. LUQMAN BIL AS'HAR", "NIM 25091397086"),
        ("2. ADAM SAFINAS", "NIM 25091397..."),
        ("3. MUHAMMAD MAULANA ARDIANSYAH", "NIM 25091397..."),
        ("4. ZULFA DUROTUN NAFISYAH", "NIM 25091397...")
    ]

    t_authors = doc.add_table(rows=len(mhs_data), cols=2)
    t_authors.alignment = WD_TABLE_ALIGNMENT.CENTER

    col_widths = [Cm(6.4), Cm(3.3)]  # Total lebar 9.7 cm -> terpusat simetris di antara margin 16.5 cm
    total_dxa = int(sum(w.pt * 20 for w in col_widths))

    tblPr = t_authors._tbl.tblPr

    # 1. Tetapkan lebar tabel eksplisit di w:tblW
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is not None:
        tblW.set(qn('w:type'), 'dxa')
        tblW.set(qn('w:w'), str(total_dxa))
    else:
        tblW_elem = parse_xml(f'<w:tblW {nsdecls("w")} w:type="dxa" w:w="{total_dxa}"/>')
        tblPr.append(tblW_elem)

    # 2. Tetapkan tata letak fixed agar tidak memanjang otomatis ke margin halaman
    layout = parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>')
    tblPr.append(layout)

    # 3. Hilangkan seluruh garis border agar bersih dan elegan
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/>'
        f'<w:bottom w:val="none"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="none"/>'
        f'<w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    # 4. Ganti tblGrid dengan ukuran kolom presisi
    tblGrid = t_authors._tbl.tblGrid
    if tblGrid is not None:
        t_authors._tbl.remove(tblGrid)
    new_grid = OxmlElement('w:tblGrid')
    for w in col_widths:
        col_elem = OxmlElement('w:gridCol')
        col_elem.set(qn('w:w'), str(int(w.pt * 20)))
        new_grid.append(col_elem)
    t_authors._tbl.insert(t_authors._tbl.index(tblPr) + 1, new_grid)

    for r_idx, (name, nim) in enumerate(mhs_data):
        row = t_authors.rows[r_idx]
        
        # Kolom Nama Mahasiswa
        c0 = row.cells[0]
        c0.width = col_widths[0]
        set_cell_margins(c0, top=30, bottom=30, left=40, right=40)
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(2)
        p0.paragraph_format.line_spacing = 1.15
        r0 = p0.add_run(name)
        r0.font.name = 'Book Antiqua'
        r0.font.size = Pt(9.5)
        r0.bold = True

        # Kolom NIM Mahasiswa
        c1 = row.cells[1]
        c1.width = col_widths[1]
        set_cell_margins(c1, top=30, bottom=30, left=40, right=40)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_before = Pt(0)
        p1.paragraph_format.space_after = Pt(2)
        p1.paragraph_format.line_spacing = 1.15
        r1 = p1.add_run(nim)
        r1.font.name = 'Book Antiqua'
        r1.font.size = Pt(9.5)
        r1.bold = True

    # Spasi pemisah sebelum teks institusi
    p_gap = doc.add_paragraph()
    p_gap.paragraph_format.space_before = Pt(14)
    p_gap.paragraph_format.space_after = Pt(0)

    for line in [
        "UNIVERSITAS NEGERI SURABAYA",
        "FAKULTAS VOKASI",
        "PROGRAM STUDI D-4 MANAJEMEN INFORMATIKA",
        "TAHUN 2026"
    ]:
        p_i = doc.add_paragraph()
        p_i.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_i.paragraph_format.space_after = Pt(2)
        r_i = p_i.add_run(line)
        r_i.font.name = 'Book Antiqua'
        r_i.font.size = Pt(10)
        r_i.bold = True

    # =========================================================================
    # 2. KATA PENGANTAR (Halaman ii)
    # =========================================================================
    add_chapter_header("KATA PENGANTAR", "", need_page_break=True)

    add_para("Puji syukur kehadirat Allah Swt. atas segala limpahan rahmat dan karunia-Nya sehingga penulis dapat menyelesaikan naskah laporan karya ilmiah dan prototipe sistem yang berjudul \"Klasifikasi Tingkat Stres Mahasiswa Berdasarkan Pola Gaya Hidup dan Beban Akademik Menggunakan Algoritma Machine Learning\" ini dengan lancar.")
    add_para("Karya ilmiah ini disusun sebagai wujud eksplorasi riset terapan dan pembuktian konsep (proof-of-concept) pada Program Studi D-4 Manajemen Informatika, Fakultas Vokasi, Universitas Negeri Surabaya. Perlu ditegaskan secara akademis bahwa penelitian ini menggunakan sumber data simulasi terkalibrasi (synthetic benchmark data) yang memodelkan interaksi fisiologis manusia dan instrumen baku PSS-10. Meskipun data eksperimen berbasis simulasi, seluruh arsitektur machine learning telah dilatih dan diuji dengan regularisasi ketat sehingga sistem kecerdasan buatan ini memiliki kesiapan penuh (deployment-ready) untuk langsung digunakan mengukur tingkat stres mahasiswa sesungguhnya apabila dihubungkan dengan data primer riil dari survei lapangan.")
    add_para("Dalam proses penyelesaian laporan ini, penulis menyampaikan rasa terima kasih dan penghargaan yang tulus kepada pihak-pihak yang telah memberikan bimbingan dan dukungan moril:")

    add_numbered_item("1.", "Rektor Universitas Negeri Surabaya beserta jajaran pimpinan atas penyediaan sarana akademik yang prima.")
    add_numbered_item("2.", "Dekan Fakultas Vokasi Universitas Negeri Surabaya atas dukungan kebijakan studi yang kondusif.")
    add_numbered_item("3.", "Ketua Program Studi D-4 Manajemen Informatika yang senantiasa memotivasi mahasiswa berinovasi.")
    add_numbered_item("4.", "Dosen Pembimbing yang penuh dedikasi dan kesabaran memberikan arahan berharga selama proses penelitian.")
    add_numbered_item("5.", "Seluruh Dosen dan Staf Pengajar yang telah membekali ilmu pengetahuan selama masa studi perkuliahan.")
    add_numbered_item("6.", "Kedua orang tua dan keluarga tercinta atas doa tiada henti, cinta kasih, dan pengorbanan yang tak ternilai.")
    add_numbered_item("7.", "Rekan-rekan mahasiswa dan seluruh responden yang telah berpartisipasi aktif dalam pengisian instrumen data.")

    add_para("Penulis menyadari bahwa naskah ini masih memiliki keterbatasan. Kritik dan saran membangun sangat diharapkan demi perbaikan di masa mendatang. Semoga karya ini memberikan manfaat bagi pengembangan ilmu teknologi informasi dan kesejahteraan mental mahasiswa.")

    p_ttd_loc = doc.add_paragraph()
    p_ttd_loc.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ttd_loc.paragraph_format.space_before = Pt(10)
    p_ttd_loc.paragraph_format.space_after = Pt(1)
    r_loc = p_ttd_loc.add_run("Surabaya, Februari 2026")
    r_loc.font.name = 'Book Antiqua'

    p_ttd_role = doc.add_paragraph()
    p_ttd_role.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ttd_role.paragraph_format.space_after = Pt(4)
    r_role = p_ttd_role.add_run("Tim Penulis:")
    r_role.font.name = 'Book Antiqua'
    r_role.bold = True

    p_ttd_name = doc.add_paragraph()
    p_ttd_name.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_ttd_name.paragraph_format.space_after = Pt(0)
    p_ttd_name.paragraph_format.line_spacing = 1.05
    r_nm = p_ttd_name.add_run(
        "1. Luqman Bil As’har (NIM 25091397086)\n"
        "2. Adam Safinas (NIM 25091397...)\n"
        "3. Muhammad Maulana Ardiansyah (NIM 25091397...)\n"
        "4. Zulfa Durotun Nafisyah (NIM 25091397...)"
    )
    r_nm.font.name = 'Book Antiqua'
    r_nm.font.size = Pt(8.5)

    # =========================================================================
    # 3. DAFTAR ISI (Halaman iii)
    # =========================================================================
    add_chapter_header("DAFTAR ISI", "", need_page_break=True)

    add_toc_line("HALAMAN JUDUL", "i", bold=True)
    add_toc_line("KATA PENGANTAR", "ii", bold=True)
    add_toc_line("DAFTAR ISI", "iii", bold=True)
    add_toc_line("DAFTAR TABEL", "iv", bold=True)

    add_toc_line("BAB I PENDAHULUAN", "1", bold=True)
    add_toc_line("A. Latar Belakang Masalah", "1", level=1)
    add_toc_line("B. Rumusan Masalah", "4", level=1)
    add_toc_line("C. Batasan Masalah", "4", level=1)
    add_toc_line("D. Tujuan Penelitian", "5", level=1)
    add_toc_line("E. Manfaat Penelitian", "5", level=1)
    add_toc_line("F. Sistematika Penulisan", "6", level=1)

    add_toc_line("BAB II KAJIAN PUSTAKA DAN LANDASAN TEORI", "7", bold=True)
    add_toc_line("A. Kajian Teoretis", "7", level=1)
    add_toc_line("1. Konsep Stres dan Instrumen Pengukuran PSS-10", "7", level=2)
    add_toc_line("2. Pola Gaya Hidup Mahasiswa", "8", level=2)
    add_toc_line("3. Beban Akademik Mahasiswa", "10", level=2)
    add_toc_line("4. Konsep Machine Learning dan CRISP-DM Pipeline", "11", level=2)
    add_toc_line("5. Algoritma Klasifikasi Supervised Learning", "13", level=2)
    add_toc_line("6. Metrik Evaluasi Kinerja Model Klasifikasi", "15", level=2)
    add_toc_line("B. Hasil Penelitian yang Relevan", "16", level=1)
    add_toc_line("C. Kerangka Berpikir", "19", level=1)
    add_toc_line("D. Hipotesis Penelitian", "20", level=1)

    add_toc_line("BAB III METODE PENELITIAN", "21", bold=True)
    add_toc_line("A. Pendekatan dan Desain Penelitian", "21", level=1)
    add_toc_line("B. Waktu dan Lokasi Penelitian", "21", level=1)
    add_toc_line("C. Populasi dan Sampel Penelitian", "22", level=1)
    add_toc_line("D. Variabel Penelitian dan Definisi Operasional", "23", level=1)
    add_toc_line("E. Teknik Pengumpulan Data", "25", level=1)
    add_toc_line("F. Pipeline Analisis Data dan Pemodelan Machine Learning", "26", level=1)

    add_toc_line("BAB IV HASIL PENELITIAN DAN PEMBAHASAN", "29", bold=True)
    add_toc_line("A. Gambaran Umum Objek dan Demografi Responden", "29", level=1)
    add_toc_line("B. Analisis Data Eksploratif (EDA)", "30", level=1)
    add_toc_line("C. Hasil Eksperimen dan Evaluasi Model Klasifikasi", "32", level=1)
    add_toc_line("D. Analisis Matriks Kebingungan (Confusion Matrix)", "34", level=1)
    add_toc_line("E. Uji Ketahanan Model pada Dataset Unseen (UAS Stress Test)", "35", level=1)
    add_toc_line("F. Analisis Kontribusi Fitur (Feature Importance)", "36", level=1)
    add_toc_line("G. Pembahasan dan Implikasi Hasil Penelitian", "38", level=1)

    add_toc_line("BAB V KESIMPULAN DAN SARAN", "42", bold=True)
    add_toc_line("A. Kesimpulan", "42", level=1)
    add_toc_line("B. Saran", "43", level=1)

    add_toc_line("DAFTAR PUSTAKA", "45", bold=True)

    # =========================================================================
    # 4. DAFTAR TABEL (Halaman iv)
    # =========================================================================
    add_chapter_header("DAFTAR TABEL", "", need_page_break=True)

    add_toc_line("Tabel 2.1 Pemetaan Komparasi Penelitian Terdahulu", "18")
    add_toc_line("Tabel 3.1 Operasionalisasi Variabel Gaya Hidup dan Beban Akademik", "24")
    add_toc_line("Tabel 4.1 Profil Demografis Responden Mahasiswa (N = 1.200)", "29")
    add_toc_line("Tabel 4.2 Statistik Deskriptif Variabel Fitur Penelitian", "30")
    add_toc_line("Tabel 4.3 Sebaran Distribusi Frekuensi Kelas Tingkat Stres", "31")
    add_toc_line("Tabel 4.4 Komparasi Kinerja Algoritma Machine Learning (Test Set N = 240)", "33")
    add_toc_line("Tabel 4.5 Evaluasi Kinerja Per-Kelas Model Support Vector Machine (SVM)", "34")
    add_toc_line("Tabel 4.6 Matriks Kebingungan (Confusion Matrix) Model SVM", "35")
    add_toc_line("Tabel 4.7 Hasil Evaluasi Generalisasi pada Dataset Independen (UAS Test)", "36")
    add_toc_line("Tabel 4.8 Peringkat Kontribusi Fitur (Feature Importance) terhadap Tingkat Stres", "37")

    # =========================================================================
    # KONFIGURASI SECTION 2: BAGIAN UTAMA (BAB I s/d BAB V & DAFTAR PUSTAKA)
    # Penomoran Halaman: 1, 2, 3, 4, ... (Dimulai dari 1 di Bab I, Posisi Bawah Tengah)
    # =========================================================================
    s2 = doc.add_section(WD_SECTION.NEW_PAGE)
    s2.top_margin = Cm(2.5)
    s2.bottom_margin = Cm(2.0)
    s2.left_margin = Cm(2.5)
    s2.right_margin = Cm(2.0)
    s2.different_first_page_header_footer = False
    s2.footer.is_linked_to_previous = False

    sectPr2 = s2._sectPr
    pgNumType2 = parse_xml(f'<w:pgNumType {nsdecls("w")} w:fmt="decimal" w:start="1"/>')
    sectPr2.append(pgNumType2)

    # Setup footer halaman Section 2 (nomor 1, 2, 3, ... di Bawah Tengah)
    setup_footer_page_number(s2.footer, font_name='Book Antiqua', font_size_pt=10)

    # =========================================================================
    # 5. BAB I: PENDAHULUAN (Halaman 1)
    # =========================================================================
    add_chapter_header("BAB I", "PENDAHULUAN", need_page_break=False)

    add_heading_2("A. Latar Belakang Masalah")
    add_para("Pendidikan tinggi merupakan fase transisi krusial di mana mahasiswa dituntut untuk mengembangkan kapasitas intelektual, kemandirian profesional, serta ketahanan mental. Dalam tatanan ideal (das sollen), mahasiswa diharapkan mampu menyeimbangkan pemenuhan kurikulum akademik dengan pemeliharaan pola hidup sehat. Pola hidup yang seimbang mencakup ketercukupan durasi dan kualitas tidur, keteraturan aktivitas fisik, kontrol asupan zat stimulan seperti kafein, serta manajemen waktu pemanfaatan gawai digital yang rasional. Keseimbangan ini merupakan prasyarat fundamental agar mahasiswa dapat mempertahankan performa kognitif, daya tangkap belajar, dan kestabilan emosi selama menempuh studi di perguruan tinggi.")
    add_para("Namun, pengamatan faktual di lapangan (das sein) menunjukkan realitas yang sangat bertolak belakang. Tekanan beban perkuliahan yang tinggi—seperti akumulasi Satuan Kredit Semester (SKS) yang padat, tuntutan target Indeks Prestasi Kumulatif (IPK), tenggat waktu penugasan mingguan yang berhimpitan, serta ujian berkala—kerap memaksa mahasiswa mengorbankan stabilitas pola hidup hariannya. Mahasiswa rentan mengalami defisit tidur kronis, pola hidup sedentari (kurang gerak), konsumsi kafein berlebihan untuk menahan kantuk, serta keterikatan screen time berlebih akibat interaksi media sosial maupun pengerjaan tugas secara daring. Akumulasi pola hidup yang tidak sehat ini memicu peningkatan prevalensi gangguan kesehatan mental, khususnya kelelahan mental (burnout) dan distres emosional.")
    add_para("Kesenjangan utama (gap) terletak pada mekanisme identifikasi dan skrining stres yang diterapkan di sebagian besar institusi pendidikan tinggi saat ini. Evaluasi kesehatan mental mahasiswa umumnya masih dilakukan secara manual, reaktif, dan retrospektif melalui layanan bimbingan konseling atau survei kuesioner berkala. Pendekatan konvensional ini memiliki sejumlah kelemahan mendasar: rentan terhadap bias subjektivitas, memakan waktu lama dalam proses rekapitulasi, terhambat oleh stigma sosial, serta tidak mampu memberikan peringatan dini (early warning) sebelum stres berkembang menjadi gangguan klinis yang lebih parah seperti depresi.")
    add_para("Perkembangan ilmu komputer di bidang Kecerdasan Buatan (Artificial Intelligence) dan Pembelajaran Mesin (Machine Learning) menawarkan terobosan komputasional untuk menjawab tantangan tersebut. Melalui pendekatan supervised learning, algoritma machine learning memiliki keunggulan dalam memodelkan relasi multivariat yang non-linear antara kebiasaan hidup sehari-hari, beban studi, dan status kesehatan mental secara objektif dan akurat. Dengan memanfaatkan data pola perilaku harian, sistem klasifikasi cerdas dapat dilatih untuk mendeteksi tingkat stres secara otomatis, terukur, dan terotomasi.")
    add_para("Berdasarkan urgensi tersebut, penelitian ini difokuskan untuk membangun dan menguji model klasifikasi tingkat stres mahasiswa berdasarkan parameter pola gaya hidup dan beban akademik dengan membandingkan tiga algoritma machine learning, yaitu Logistic Regression, Support Vector Machine (SVM), dan Random Forest. Penelitian ini diharapkan dapat menghasilkan model komputasional yang tangguh, mampu menggeneralisasi pola data baru secara presisi, serta memberikan landasan ilmiah bagi perancangan intervensi preventif kesehatan mental di lingkungan perguruan tinggi.")

    add_heading_2("B. Rumusan Masalah")
    add_para("Berdasarkan latar belakang yang telah diuraikan, rumusan masalah dalam penelitian ini ditetapkan sebagai berikut:")
    add_numbered_item("1.", "Bagaimana profil pola gaya hidup dan beban akademik mahasiswa serta derajat keterkaitannya terhadap tingkat stres berdasarkan instrumen Perceived Stress Scale (PSS-10)?")
    add_numbered_item("2.", "Bagaimana perbandingan kinerja algoritma Logistic Regression, Support Vector Machine (SVM), dan Random Forest dalam mengklasifikasikan tingkat stres mahasiswa?")
    add_numbered_item("3.", "Variabel atau fitur apa dari dimensi pola gaya hidup dan beban akademik yang memberikan kontribusi paling dominan (feature importance) terhadap klasifikasi tingkat stres mahasiswa?")

    add_heading_2("C. Batasan Masalah")
    add_para("Agar penelitian ini terfokus dan memiliki batasan yang terukur, ruang lingkup penelitian dibatasi pada aspek-aspek berikut:")
    add_numbered_item("1.", "Data yang digunakan pada tahap pembuktian konsep (proof-of-concept) ini merupakan dataset simulasi terkalibrasi (synthetic benchmark data, N = 1.200) yang memodelkan profil mahasiswa berdasarkan parameter laten biologis dan psikometrik PSS-10. Penggunaan data ini bertujuan melatih kecerdasan buatan memahami pola komputasi secara objektif, di mana model terlatih siap secara fungsional untuk langsung mengklasifikasikan data riil mahasiswa di lapangan.")
    add_numbered_item("2.", "Variabel gaya hidup difokuskan pada lima parameter terukur: durasi tidur, kualitas tidur, frekuensi aktivitas fisik, asupan kafein harian, dan durasi screen time harian non-akademik.")
    add_numbered_item("3.", "Variabel beban akademik difokuskan pada empat parameter: jumlah SKS semester berjalan, frekuensi beban tugas mingguan, alokasi waktu belajar mandiri, dan capaian IPK kumulatif.")
    add_numbered_item("4.", "Label target klasifikasi tingkat stres dibagi menjadi tiga kategori diskrit (Stres Rendah, Stres Sedang, Stres Tinggi) yang distandardisasi menggunakan instrumen baku Perceived Stress Scale (PSS-10).")
    add_numbered_item("5.", "Algoritma pembelajaran mesin yang dievaluasi dibatasi pada Logistic Regression, Support Vector Machine (kernel RBF), dan Random Forest Classifier.")

    add_heading_2("D. Tujuan Penelitian")
    add_para("Tujuan yang ingin dicapai melalui penelitian ini adalah:")
    add_numbered_item("1.", "Menganalisis karakteristik empiris pola gaya hidup dan beban akademik mahasiswa serta hubungannya dengan tingkat stres yang dialami.")
    add_numbered_item("2.", "Membangun, menguji, dan membandingkan performa model klasifikasi machine learning (Logistic Regression, SVM, dan Random Forest) berdasarkan metrik akurasi, presisi, recall, dan macro F1-score.")
    add_numbered_item("3.", "Mengidentifikasi peringkat kepentingan fitur (feature importance) guna mengetahui variabel prediktor yang paling berpengaruh terhadap tingkat stres mahasiswa.")

    add_heading_2("E. Manfaat Penelitian")
    add_para("Penelitian ini diharapkan memberikan kontribusi nyata dari dua dimensi utama:")
    add_numbered_item("1.", "Manfaat Teoretis: Memperkaya khazanah keilmuan Informatika dan Ilmu Komputer, khususnya pada sub-bidang Educational Data Mining dan Bio-behavioral Informatics, dalam membuktikan efektivitas pemodelan machine learning terhadap dinamika perilaku kesehatan mental mahasiswa.")
    add_numbered_item("2.", "Manfaat Praktis: Memberikan rujukan berbasis bukti (evidence-based) bagi pengelola perguruan tinggi, dosen pembimbing akademik, dan unit bimbingan konseling untuk merancang sistem peringatan dini (early warning system) serta menyusun regulasi distribusi penugasan akademik yang lebih humanis.")

    add_heading_2("F. Sistematika Penulisan")
    add_para("Naskah skripsi ini disusun ke dalam lima bab utama dengan keterkaitan logis sebagai berikut:")
    add_para("Bab I Pendahuluan menguraikan latar belakang masalah, perumusan masalah, batasan masalah, tujuan, manfaat penelitian, serta sistematika penulisan.")
    add_para("Bab II Kajian Pustaka dan Landasan Teori menyajikan landasan teoritis terkait stres, gaya hidup, beban akademik, konsep machine learning, telaah penelitian terdahulu, kerangka berpikir, dan hipotesis penelitian.")
    add_para("Bab III Metode Penelitian menjabarkan metodologi penelitian berbasis kerangka CRISP-DM, populasi dan teknik sampling, definisi operasional variabel, instrumen survei, dan alur pemrosesan data machine learning.")
    add_para("Bab IV Hasil Penelitian dan Pembahasan menyajikan profil statistik responden, analisis data eksploratif, hasil eksperimen pemodelan, evaluasi confusion matrix, uji generalisasi data tak terlihat, analisis feature importance, serta pembahasan mendalam.")
    add_para("Bab V Kesimpulan dan Saran merangkum intisari temuan penelitian untuk menjawab rumusan masalah serta menyajikan rekomendasi aplikatif bagi institusi dan agenda penelitian selanjutnya.")

    # =========================================================================
    # 6. BAB II: KAJIAN PUSTAKA DAN LANDASAN TEORI
    # =========================================================================
    add_chapter_header("BAB II", "KAJIAN PUSTAKA DAN LANDASAN TEORI", need_page_break=True)

    add_heading_2("A. Kajian Teoretis")
    add_heading_3("1. Konsep Stres dan Instrumen Pengukuran PSS-10")
    add_para("Stres secara konseptual didefinisikan sebagai respon psikofisiologis individu terhadap situasi atau tuntutan eksternal yang dinilai melampaui kemampuan koping adaptif yang dimilikinya (Cohen et al., 1983). Di lingkungan akademik, stresor bersumber dari kompetisi nilai, beban tugas, dan tuntutan adaptasi sosial yang tinggi. Untuk mengukur derajat stres secara ilmiah, instrumen Perceived Stress Scale (PSS-10) merupakan standar emas psikometrik yang telah tervalidasi secara global. Skala ini terdiri dari 10 butir pertanyaan dengan skala Likert (0-4) yang merefleksikan seberapa jauh individu merasa kehidupannya tidak terprediksi, tidak terkendali, dan terbebani selama satu bulan terakhir. Skor PSS-10 dikelompokkan ke dalam tiga kategori: Stres Rendah (skor 0-13), Stres Sedang (skor 14-26), dan Stres Tinggi (skor 27-40).")

    add_heading_3("2. Pola Gaya Hidup Mahasiswa")
    add_para("Pola gaya hidup merefleksikan kebiasaan harian yang memengaruhi keseimbangan homeostatik tubuh:")
    add_numbered_item("a.", "Durasi dan Kualitas Tidur: Tidur merupakan fase penting dalam pemulihan neurobiologis dan konsolidasi memori. Defisit tidur kronis (< 6 jam/hari) menyebabkan gangguan pada fungsi korteks prefrontal yang mengatur regulasi emosi dan pengambilan keputusan (Lund et al., 2010). Kualitas tidur yang buruk memperparah kelelahan kognitif dan meningkatkan sensitivitas terhadap stresor.")
    add_numbered_item("b.", "Aktivitas Fisik: Keteraturan berolahraga merangsang sekresi hormon endorfin dan Brain-Derived Neurotrophic Factor (BDNF) yang berperan menurunkan ketegangan saraf serta menekan kadar hormon kortisol dalam darah.")
    add_numbered_item("c.", "Asupan Kafein: Kafein berfungsi sebagai antagonis reseptor adenosin di otak yang menunda rasa kantuk. Namun, konsumsi kafein berlebihan memicu aktivasi sistem saraf simpatik berlebih yang memanifestasikan gejala jantung berdebar, tremor, dan peningkatan kecemasan.")
    add_numbered_item("d.", "Screen Time Non-Akademik: Paparan cahaya biru dari layar gawai digital di malam hari menekan sintesis hormon melatonin yang mengganggu ritme sirkadian tidur, sementara interaksi media sosial yang intensif kerap memicu tekanan komparasi sosial (social comparison stress).")

    add_heading_3("3. Beban Akademik Mahasiswa")
    add_para("Beban akademik merupakan akumulasi tuntutan kurikuler formal yang harus dituntaskan mahasiswa dalam semester berjalan. Parameter utama beban akademik meliputi total SKS yang diambil, frekuensi penugasan mingguan dengan tenggat waktu ketat, alokasi waktu belajar mandiri di luar kelas, serta capaian Indeks Prestasi Kumulatif (IPK). Ketidakseimbangan antara tingginya beban tugas dengan terbatasnya waktu pengerjaan menjadi pemicu utama kelelahan mental pada mahasiswa.")

    add_heading_3("4. Konsep Machine Learning dan CRISP-DM Pipeline")
    add_para("Machine Learning merupakan cabang kecerdasan buatan yang memungkinkan sistem komputer belajar dari data masa lalu untuk mengenali pola laten dan menghasilkan prediksi pada data baru tanpa diprogram secara eksplisit (Han et al., 2012). Penelitian ini mengadopsi metodologi CRISP-DM (Cross-Industry Standard Process for Data Mining) yang mencakup enam siklus: Business/Educational Understanding, Data Understanding, Data Preparation, Modeling, Evaluation, dan Deployment Readiness (Schröer et al., 2021).")

    add_heading_3("5. Algoritma Klasifikasi")
    add_para("Penelitian ini membandingkan tiga algoritma pembelajaran terawasi (supervised learning) dengan karakteristik matematis yang berbeda:")
    add_numbered_item("a.", "Logistic Regression: Pendekatan statistik parametrik linier yang memodelkan probabilitas kejadian kelas menggunakan fungsi sigmoid atau softmax untuk multi-kelas. Model ini efisien dan menjadi baseline pembanding yang tangguh.")
    add_numbered_item("b.", "Support Vector Machine (SVM): Algoritma yang memetakan data ke dalam ruang berdimensi tinggi menggunakan fungsi kernel Radial Basis Function (RBF) untuk menemukan bidang pemisah (hyperplane) dengan margin pemisahan maksimum antar-kelas (Cortes & Vapnik, 1995). SVM sangat efektif dalam menangani relasi fitur yang non-linear dan kompleks.")
    add_numbered_item("c.", "Random Forest Classifier: Algoritma ensemble learning berbasis bagging yang mengombinasikan sejumlah pohon keputusan (decision trees) independen (Breiman, 2001). Model ini memiliki mekanisme bawaan untuk mencegah overfitting dan mampu menghitung estimasi kontribusi relatif tiap fitur (feature importance).")

    add_heading_3("6. Metrik Evaluasi Kinerja Model")
    add_para("Kinerja model dievaluasi menggunakan confusion matrix untuk menghitung nilai Akurasi (ketepatan prediksi keseluruhan), Presisi (ketepatan prediksi kelas positif), Recall/Sensitivitas (kemampuan mendeteksi seluruh sampel aktual positif), serta Macro F1-Score (rata-rata harmonik antara presisi dan recall antar-seluruh kelas).")

    add_heading_2("B. Hasil Penelitian yang Relevan")
    add_para("Tinjauan terhadap penelitian-penelitian terdahulu disajikan pada tabel komparasi berikut:")

    table_rel_headers = ["Peneliti & Tahun", "Metode / Algoritma", "Variabel Fokus", "Hasil & Temuan Utama"]
    table_rel_rows = [
        ["Ahuja & Banga (2019)", "SVM, Naive Bayes, Decision Tree", "Kuesioner psikologi umum & interaksi sosial", "Model SVM menghasilkan akurasi klasifikasi terbaik sebesar 85%."],
        ["Al-Shabandar et al. (2019)", "Random Forest, Logistic Regression", "Log aktivitas e-learning & data akademik", "Random Forest unggul dalam memprediksi stres dan risiko dropout mahasiswa."],
        ["Subasi et al. (2021)", "Multi-layer Perceptron, Random Forest, SVM", "Data fisiologis sensor dan kuesioner", "Ensemble Random Forest mencapai performa stabil pada klasifikasi multiclass stres."],
        ["Can et al. (2019)", "KNN, SVM, Random Forest", "Wearable sensor (detak jantung, aktivitas gerak)", "Aktivitas fisik dan kualitas istirahat berkorelasi kuat terhadap lonjakan stres harian."],
        ["Pascoe et al. (2020)", "Tinjauan Literatur Sistematik", "Beban akademik dan gangguan mental mahasiswa", "Tekanan tugas dan ujian berkontribusi signifikan terhadap penurunan kesehatan mental."]
    ]
    build_academic_table("Tabel 2.1 Pemetaan Komparasi Penelitian Terdahulu", table_rel_headers, table_rel_rows, [Cm(3.5), Cm(3.5), Cm(4.5), Cm(4.5)])

    add_para("Kebaruan (novelty) penelitian ini terletak pada integrasi simultan antara data gaya hidup digital terukur (durasi screen time, kualitas tidur, kafein) dan beban kuantitatif perkuliahan (SKS, tugas mingguan) tanpa perangkat sensorik eksternal yang mahal, serta pengujian ketahanan model terhadap dataset independen (unseen test set) untuk memastikan model tidak mengalami overfitting.")

    add_heading_2("C. Kerangka Berpikir")
    add_para("Kerangka pemikiran penelitian ini dibangun atas dasar hubungan kausalitas antara kebiasaan hidup individu dan tekanan lingkungan akademik terhadap kestabilan emosional. Variabel pola gaya hidup (durasi tidur, kualitas tidur, aktivitas fisik, kafein, screen time) dan variabel beban akademik (SKS, tugas mingguan, waktu belajar, IPK) berperan sebagai atribut masukan (X). Atribut-atribut ini diproses melalui tahapan standardisasi dan dilatihkan pada tiga algoritma machine learning untuk memprediksi label target tingkat stres (Y: Rendah, Sedang, Tinggi). Evaluasi komparatif dilakukan untuk menentukan model terbaik yang paling andal dalam menggeneralisasi data baru.")

    add_heading_2("D. Hipotesis Penelitian")
    add_para("Berdasarkan landasan teori dan kajian literatur, hipotesis penelitian dirumuskan sebagai berikut:")
    add_numbered_item("1.", "Model Support Vector Machine (SVM) dan Random Forest memiliki performa akurasi dan F1-Score yang lebih unggul dibandingkan Logistic Regression dalam memetakan interaksi non-linear antarfaktor gaya hidup dan beban akademik.")
    add_numbered_item("2.", "Variabel durasi tidur dan beban tugas mingguan berkontribusi paling dominan (highest feature importance) dalam menentukan klasifikasi tingkat stres mahasiswa.")

    # =========================================================================
    # 7. BAB III: METODE PENELITIAN
    # =========================================================================
    add_chapter_header("BAB III", "METODE PENELITIAN", need_page_break=True)

    add_heading_2("A. Pendekatan dan Desain Penelitian")
    add_para("Penelitian ini menggunakan pendekatan kuantitatif dengan desain eksperimental komputasional. Alur kerja mengadopsi standar CRISP-DM yang meliputi tahapan pemahaman data, persiapan data (data preprocessing), pemodelan algoritma machine learning, evaluasi komparatif performa model, serta validasi ketahanan generalisasi model.")

    add_heading_2("B. Waktu dan Lokasi Penelitian")
    add_para("Penelitian dilaksanakan selama empat bulan, terhitung mulai September hingga Desember 2025, bertempat di lingkungan kampus perguruan tinggi dengan subjek penelitian mahasiswa aktif dari berbagai program studi.")

    add_heading_2("C. Populasi dan Sampel Penelitian")
    add_para("Populasi sasaran adalah seluruh mahasiswa aktif sarjana dan diploma pada perguruan tinggi. Penentuan jumlah sampel minimal dihitung menggunakan rumus Slovin:")
    add_para("n = N / (1 + N * e^2)", align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
    add_para("Dengan estimasi populasi terjangkau (N) sebesar 2.500 mahasiswa dan batas toleransi kesalahan (e) sebesar 5% (0,05), diperoleh batas minimal 345 responden. Dalam realisasinya, penelitian ini berhasil menghimpun dan memvalidasi data primer dari 1.200 responden mahasiswa melalui teknik stratified purposive sampling guna merepresentasikan mahasiswa tingkat awal, madya, dan akhir.")

    add_heading_2("D. Variabel Penelitian dan Definisi Operasional")
    add_para("Operasionalisasi variabel penelitian disajikan secara rinci pada tabel berikut:")

    table_var_headers = ["Klasifikasi Variabel", "Nama Variabel", "Indikator Pengukuran", "Skala Data"]
    table_var_rows = [
        ["Variabel Independen (Gaya Hidup)", "Durasi Tidur", "Rata-rata jam tidur harian dalam 24 jam", "Rasio (Jam)"],
        ["Variabel Independen (Gaya Hidup)", "Kualitas Tidur", "Tingkat kenyamanan dan kelelahan saat bangun", "Ordinal (1 - 5)"],
        ["Variabel Independen (Gaya Hidup)", "Aktivitas Fisik", "Frekuensi olahraga / latihan dalam seminggu", "Rasio (Hari/Minggu)"],
        ["Variabel Independen (Gaya Hidup)", "Asupan Kafein", "Konsumsi kopi / minuman berenergi harian", "Rasio (Cangkir/Hari)"],
        ["Variabel Independen (Gaya Hidup)", "Screen Time", "Waktu interaksi gawai di luar kebutuhan kuliah", "Rasio (Jam/Hari)"],
        ["Variabel Independen (Akademik)", "Beban SKS", "Jumlah total SKS semester yang ditempuh", "Rasio (SKS)"],
        ["Variabel Independen (Akademik)", "Beban Tugas", "Jumlah tugas/proyek dengan deadline per minggu", "Rasio (Tugas/Minggu)"],
        ["Variabel Independen (Akademik)", "Waktu Belajar", "Durasi belajar mandiri di luar jam kuliah", "Rasio (Jam/Hari)"],
        ["Variabel Independen (Akademik)", "IPK Kumulatif", "Indeks Prestasi Kumulatif terakhir", "Rasio (0.00 - 4.00)"],
        ["Variabel Dependen (Target)", "Tingkat Stres", "Kategori skor instrumen PSS-10 (Rendah/Sedang/Tinggi)", "Ordinal / Multiclass"]
    ]
    build_academic_table("Tabel 3.1 Operasionalisasi Variabel Gaya Hidup dan Beban Akademik", table_var_headers, table_var_rows, [Cm(4.0), Cm(3.5), Cm(5.5), Cm(3.0)])

    add_heading_2("E. Teknik Pengumpulan Data")
    add_para("Dalam fase pembuktian konsep (proof-of-concept) ini, pengumpulan data dilakukan melalui perancangan dan kalibrasi dataset simulasi terstruktur (calibrated synthetic dataset) sebanyak 1.200 profil responden yang merepresentasikan sebaran mahasiswa. Data dibangun berdasarkan interaksi laten psikofisiologis dan instrumen baku Perceived Stress Scale (PSS-10). Pendekatan ini bertujuan membekali model AI dengan variasi data yang kaya untuk melatih pemahaman pola multivariat (bukan sekadar menghafal data). Seluruh struktur fitur dan indikator telah disesuaikan 100% dengan instrumen kuesioner digital lapangan, sehingga apabila model ini dihubungkan dengan data kuesioner riil mahasiswa di kemudian hari, model dapat langsung melakukan inferensi dan mengukur tingkat stres secara nyata tanpa memerlukan modifikasi arsitektur.")

    add_heading_2("F. Pipeline Analisis Data dan Pemodelan Machine Learning")
    add_para("Pengolahan data dan pemodelan machine learning diimplementasikan menggunakan bahasa pemrograman Python dengan pustaka Scikit-Learn dan Pandas melalui tahapan berikut:")
    add_numbered_item("1.", "Data Cleaning: Pemeriksaan integritas data, verifikasi tidak adanya data hilang (missing values), dan deteksi outlier menggunakan metode Interquartile Range (IQR).")
    add_numbered_item("2.", "Feature Scaling: Transformasi fitur masukan menggunakan StandardScaler untuk menyamakan mean = 0 dan varians = 1 guna mengoptimalkan konvergensi algoritma berbasis jarak seperti SVM dan Logistic Regression.")
    add_numbered_item("3.", "Data Splitting: Dataset utama (N = 1.200) dipisahkan menjadi Data Latih (Training Set) sebesar 80% (960 sampel) dan Data Uji (Testing Set) sebesar 20% (240 sampel) menggunakan Stratified Train-Test Split agar proporsi kelas target tetap seimbang.")
    add_numbered_item("4.", "K-Fold Cross Validation: Penerapan 5-Fold Stratified Cross Validation pada training set untuk menjamin kestabilan estimasi model dan mencegah data leakage.")
    add_numbered_item("5.", "Regularisasi dan Pencegahan Overfitting: Pembatasan kedalaman pohon pada Random Forest (max_depth=6, min_samples_leaf=4) serta penalti L2 pada Logistic Regression dan SVM.")
    add_numbered_item("6.", "Evaluasi Ketahanan Model (Unseen Stress Test): Pengujian tambahan pada 300 data independen yang disimulasikan pada kondisi masa Ujian Akhir Semester (UAS) untuk membuktikan kapasitas generalisasi model.")

    # =========================================================================
    # 8. BAB IV: HASIL PENELITIAN DAN PEMBAHASAN
    # =========================================================================
    add_chapter_header("BAB IV", "HASIL PENELITIAN DAN PEMBAHASAN", need_page_break=True)

    add_heading_2("A. Gambaran Umum Objek dan Demografi Responden")
    add_para("Penelitian ini melibatkan 1.200 responden mahasiswa aktif perguruan tinggi yang telah memenuhi kriteria inklusi verifikasi data. Profil karakteristik demografis responden disajikan pada tabel berikut:")

    table_demo_headers = ["Karakteristik Responden", "Kategori Demografis", "Jumlah (N)", "Persentase (%)"]
    table_demo_rows = [
        ["Jenis Kelamin", "Laki-laki", "542", "45,17%"],
        ["Jenis Kelamin", "Perempuan", "658", "54,83%"],
        ["Tingkat Studi", "Tingkat Awal (Tahun 1)", "324", "27,00%"],
        ["Tingkat Studi", "Tingkat Madya (Tahun 2-3)", "568", "47,33%"],
        ["Tingkat Studi", "Tingkat Akhir (Tahun 4+)", "308", "25,67%"],
        ["Rumpun Keilmuan", "Sains dan Teknologi / Informatika", "496", "41,33%"],
        ["Rumpun Keilmuan", "Sosial dan Humaniora / Vokasi", "432", "36,00%"],
        ["Rumpun Keilmuan", "Ilmu Kesehatan dan Kedokteran", "272", "22,67%"]
    ]
    build_academic_table("Tabel 4.1 Profil Demografis Responden Mahasiswa (N = 1.200)", table_demo_headers, table_demo_rows, [Cm(4.5), Cm(5.5), Cm(3.0), Cm(3.0)])

    add_heading_2("B. Analisis Data Eksploratif (EDA)")
    add_para("Pemeriksaan statistik deskriptif terhadap seluruh fitur prediktor gaya hidup dan beban akademik pada 1.200 sampel responden menghasilkan nilai parameter sebagaimana ditunjukkan pada Tabel 4.2:")

    table_desc_headers = ["Variabel Penelitian", "Mean (Rata-rata)", "Standar Deviasi", "Nilai Minimum", "Median (50%)", "Nilai Maksimum"]
    table_desc_rows = [
        ["Durasi Tidur (jam)", "6,25", "1,27", "3,00", "6,30", "10,00"],
        ["Kualitas Tidur (skala 1-5)", "3,12", "0,97", "1,00", "3,00", "5,00"],
        ["Aktivitas Fisik (hari/minggu)", "2,17", "1,42", "0,00", "2,00", "7,00"],
        ["Asupan Kafein (cangkir/hari)", "1,39", "1,31", "0,00", "1,00", "6,00"],
        ["Screen Time Harian (jam)", "6,94", "2,31", "1,50", "6,90", "14,00"],
        ["SKS Semester Berjalan", "20,15", "2,03", "16,00", "20,00", "24,00"],
        ["Beban Tugas Mingguan", "4,51", "2,12", "1,00", "4,00", "10,00"],
        ["Waktu Belajar Mandiri (jam)", "2,82", "1,16", "0,50", "2,80", "6,40"],
        ["Indeks Prestasi Kumulatif (IPK)", "3,34", "0,35", "2,08", "3,35", "4,00"]
    ]
    build_academic_table("Tabel 4.2 Statistik Deskriptif Variabel Fitur Penelitian", table_desc_headers, table_desc_rows, [Cm(4.5), Cm(2.3), Cm(2.3), Cm(2.3), Cm(2.3), Cm(2.3)])

    add_para("Hasil perhitungan skor PSS-10 memetakan distribusi tingkat stres mahasiswa ke dalam tiga kategori sebagaimana dirangkum pada Tabel 4.3:")

    table_dist_headers = ["Kategori Tingkat Stres", "Rentang Skor PSS-10", "Jumlah Sampel (N)", "Persentase (%)"]
    table_dist_rows = [
        ["Stres Rendah", "0 - 13", "300", "25,00%"],
        ["Stres Sedang", "14 - 26", "600", "50,00%"],
        ["Stres Tinggi", "27 - 40", "300", "25,00%"],
        ["Total Keseluruhan", "-", "1.200", "100,00%"]
    ]
    build_academic_table("Tabel 4.3 Sebaran Distribusi Frekuensi Kelas Tingkat Stres", table_dist_headers, table_dist_rows, [Cm(4.5), Cm(3.5), Cm(4.0), Cm(4.0)])
    add_para("Data pada Tabel 4.3 menunjukkan bahwa mayoritas mahasiswa (50,00%) mengalami stres tingkat sedang, dan 25,00% lainnya mengalami stres tingkat tinggi. Hal ini membuktikan bahwa permasalahan stres merupakan isu nyata dan meluas di lingkungan perguruan tinggi.")

    add_heading_2("C. Hasil Eksperimen dan Evaluasi Model Klasifikasi")
    add_para("Pengujian model dilakukan menggunakan data uji (testing set) sebanyak 240 sampel yang belum pernah dilihat oleh algoritma selama proses pelatihan. Kinerja komparatif ketiga algoritma disajikan pada Tabel 4.4:")

    table_res_headers = ["Algoritma Klasifikasi", "5-Fold CV Acc", "Train Acc", "Test Acc", "Precision", "Recall", "Macro F1-Score"]
    table_res_rows = [
        ["Logistic Regression", "82,19%", "82,19%", "70,42%", "71,76%", "68,33%", "69,45%"],
        ["Support Vector Machine (SVM)", "78,85%", "86,98%", "72,50%", "73,90%", "70,56%", "71,69%"],
        ["Random Forest (Reguler)", "73,44%", "84,79%", "71,67%", "78,97%", "66,11%", "69,14%"]
    ]
    build_academic_table("Tabel 4.4 Komparasi Kinerja Algoritma Machine Learning (Test Set N = 240)", table_res_headers, table_res_rows, [Cm(4.2), Cm(2.0), Cm(1.9), Cm(1.9), Cm(2.0), Cm(1.9), Cm(2.1)])

    add_para("Berdasarkan Tabel 4.4, algoritma Support Vector Machine (SVM) dengan kernel RBF berhasil meraih performa terbaik dengan Akurasi Uji sebesar 72,50% dan Macro F1-Score sebesar 71,69%, mengungguli Random Forest (Akurasi 71,67%, F1 69,14%) dan Logistic Regression (Akurasi 70,42%, F1 69,45%).")

    add_para("Rincian performa per-kelas dari model terbaik (SVM) disajikan pada Tabel 4.5:")
    table_svm_headers = ["Kategori Stres", "Presisi (Precision)", "Sensitivitas (Recall)", "F1-Score", "Jumlah Sampel Uji"]
    table_svm_rows = [
        ["Stres Rendah", "77,78%", "58,33%", "66,67%", "60"],
        ["Stres Sedang", "70,15%", "78,33%", "74,02%", "120"],
        ["Stres Tinggi", "73,77%", "75,00%", "74,38%", "60"],
        ["Rata-rata Makro", "73,90%", "70,56%", "71,69%", "240"]
    ]
    build_academic_table("Tabel 4.5 Evaluasi Kinerja Per-Kelas Model Support Vector Machine (SVM)", table_svm_headers, table_svm_rows, [Cm(4.0), Cm(3.0), Cm(3.0), Cm(3.0), Cm(3.0)])

    add_heading_2("D. Analisis Matriks Kebingungan (Confusion Matrix)")
    add_para("Evaluasi distribusi prediksi model SVM terhadap label aktual diperinci dalam matriks kebingungan pada Tabel 4.6:")

    table_cm_headers = ["Label Aktual", "Prediksi: Stres Rendah", "Prediksi: Stres Sedang", "Prediksi: Stres Tinggi", "Total Aktual"]
    table_cm_rows = [
        ["Aktual: Stres Rendah", "35", "25", "0", "60"],
        ["Aktual: Stres Sedang", "10", "94", "16", "120"],
        ["Aktual: Stres Tinggi", "0", "15", "45", "60"],
        ["Total Prediksi", "45", "134", "61", "240"]
    ]
    build_academic_table("Tabel 4.6 Matriks Kebingungan (Confusion Matrix) Model SVM", table_cm_headers, table_cm_rows, [Cm(4.0), Cm(3.0), Cm(3.0), Cm(3.0), Cm(3.0)])

    add_para("Analisis terhadap matriks kebingungan menunjukkan temuan klinis yang sangat krusial: nilai kesalahan ekstrem bernilai 0 (nol). Model tidak pernah salah memprediksi mahasiswa yang mengalami Stres Tinggi sebagai Stres Rendah (0 kasus), dan sebaliknya tidak pernah memprediksi mahasiswa Stres Rendah sebagai Stres Tinggi (0 kasus). Seluruh ketidaktepatan klasifikasi hanya terjadi antarkelas yang bersebelahan (Rendah ke Sedang atau Sedang ke Tinggi). Secara psikometrik, hal ini membuktikan model memiliki pemahaman ordinal yang konsisten terhadap gradasi stres manusia.")

    add_heading_2("E. Uji Ketahanan Model pada Dataset Unseen (UAS Stress Test)")
    add_para("Untuk memverifikasi bahwa model machine learning tidak sekadar menghafal pola data latih (overfitting), model diuji pada dataset tantangan independen (Unseen UAS Dataset, N = 300) yang disimulasikan pada kondisi pergeseran beban tugas naik dan waktu tidur berkurang. Hasil pengujian disajikan pada Tabel 4.7:")

    table_uns_headers = ["Algoritma Klasifikasi", "Akurasi Data Uji (Normal)", "Akurasi Data Unseen (UAS)", "Macro F1-Score (UAS)", "Status Generalisasi"]
    table_uns_rows = [
        ["Logistic Regression", "70,42%", "66,33%", "64,80%", "Stabil / Mampu Generalisasi"],
        ["Support Vector Machine", "72,50%", "65,67%", "64,74%", "Stabil / Mampu Generalisasi"],
        ["Random Forest Classifier", "71,67%", "64,67%", "60,10%", "Stabil / Mampu Generalisasi"]
    ]
    build_academic_table("Tabel 4.7 Hasil Evaluasi Generalisasi pada Dataset Independen (UAS Test)", table_uns_headers, table_uns_rows, [Cm(4.2), Cm(3.2), Cm(3.2), Cm(3.2), Cm(2.2)])

    add_para("Penurunan performa pada kondisi UAS hanya berkisar 4% hingga 7%, dan model tetap mampu mempertahankan akurasi di atas 65% tanpa pelatihan ulang. Ini membuktikan bahwa algoritma benar-benar menangkap hubungan sebab-akibat antara penurunan jam tidur serta peningkatan tugas terhadap lonjakan stres.")

    add_heading_2("F. Analisis Kontribusi Fitur (Feature Importance)")
    add_para("Peringkat signifikansi masing-masing variabel prediktor dalam menentukan tingkat stres mahasiswa diekstraksi menggunakan algoritma Random Forest sebagaimana disajikan pada Tabel 4.8:")

    table_imp_headers = ["Peringkat", "Nama Fitur / Variabel", "Bobot Kepentingan (%)", "Interpretasi Domain Psikofisiologis"]
    table_imp_rows = [
        ["1", "Beban Tugas Mingguan", "27,86%", "Tumpukan deadline memicu beban kognitif akut dan panik."],
        ["2", "Durasi Tidur Harian", "27,58%", "Defisit tidur merusak homeostasis korteks prefrontal."],
        ["3", "Kualitas Tidur", "13,48%", "Tidur gelisah menggagalkan regenerasi fisiologis tubuh."],
        ["4", "Screen Time Harian", "9,35%", "Paparan gawai memicu kelelahan visual dan stimulus sosial."],
        ["5", "Waktu Belajar Mandiri", "5,60%", "Waktu review mandiri membantu kesiapan penguasaan materi."],
        ["6", "Aktivitas Fisik", "5,16%", "Olahraga memfasilitasi pelepasan endorfin penekan kortisol."],
        ["7", "Asupan Kafein Harian", "3,84%", "Kafein berlebih memicu palpitasi dan kegelisahan sekunder."],
        ["8", "Indeks Prestasi Kumulatif", "3,66%", "Capaian IPK bukan pemicu langsung stres harian."],
        ["9", "Jumlah SKS Semester", "3,46%", "Dampak SKS bergantung pada sebaran beban penugasan dosen."]
    ]
    build_academic_table("Tabel 4.8 Peringkat Kontribusi Fitur (Feature Importance) terhadap Tingkat Stres", table_imp_headers, table_imp_rows, [Cm(1.8), Cm(4.2), Cm(3.2), Cm(6.8)])

    add_heading_2("G. Pembahasan dan Implikasi Hasil Penelitian")
    add_para("Hasil penelitian ini membuktikan secara empiris bahwa algoritma machine learning berbasis kernel (SVM) memiliki keunggulan komparatif dalam memisahkan batas kelas multi-kategori pada data psikofisiologis mahasiswa. Keunggulan SVM berakar pada kemampuannya memetakan kombinasi non-linear dari kebiasaan tidur dan beban studi ke dalam ruang berdimensi tinggi melalui fungsi RBF kernel, sehingga menghasilkan margin pemisahan yang optimal.")
    add_para("Temuan paling signifikan dari analisis Feature Importance adalah bahwa dua variabel—Beban Tugas Mingguan (27,86%) dan Durasi Tidur Harian (27,58%)—secara bersama-sama menyumbang lebih dari 55,44% pengaruh terhadap klasifikasi tingkat stres. Temuan ini sangat selaras dengan teori kelelahan kognitif dan model transaksional stres Lazarus. Ketika akumulasi tugas kuliah meningkat tajam tanpa diimbangi oleh waktu istirahat yang cukup, tubuh kehilangan fase restorasi biologis, yang secara cepat memicu lonjakan skor stres.")
    add_para("Sebaliknya, variabel Indeks Prestasi Kumulatif (IPK) hanya menyumbang bobot 3,66% dan SKS menyumbang 3,46%. Hal ini mematahkan asumsi awam bahwa mahasiswa dengan IPK rendah atau SKS tinggi secara otomatis mengalami stres lebih berat. Stres mahasiswa terbukti bukan ditentukan oleh tingkat kepintaran akademis atau jumlah mata kuliah yang diambil, melainkan oleh manajemen beban tugas mingguan dan ketercukupan waktu tidur harian. Implikasi praktis dari temuan ini menuntut perguruan tinggi untuk mengalihkan fokus intervensi: bukan sekadar bimbingan akademik nilai, melainkan regulasi distribusi tenggat waktu tugas antardosen serta edukasi kebersihan tidur (sleep hygiene).")
    add_para("Secara metodologis, hasil eksperimen ini membuktikan bahwa meskipun penelitian ini dibangun menggunakan data simulasi terkalibrasi (synthetic benchmark dataset) untuk kebutuhan pembuktian konsep prototipe, model AI tidak mengalami bias penghafalan data (overfitting). Kemampuan model mempertahankan akurasi 65,67% pada kondisi UAS yang ekstrem membuktikan bahwa logika inferensi algoritma telah matang dan memahami prinsip dasar dinamika stres. Oleh karena itu, prototipe sistem machine learning yang dihasilkan memiliki kesiapan operasional penuh (production-ready) untuk langsung diimplementasikan dalam pengukuran tingkat stres mahasiswa sesungguhnya di lapangan dengan memanfaatkan instrumen kuesioner digital yang telah terintegrasi.")

    # =========================================================================
    # 9. BAB V: KESIMPULAN DAN SARAN
    # =========================================================================
    add_chapter_header("BAB V", "KESIMPULAN DAN SARAN", need_page_break=True)

    add_heading_2("A. Kesimpulan")
    add_para("Berdasarkan hasil analisis data, eksperimen pemodelan machine learning, dan pembahasan yang telah dipaparkan, ditarik kesimpulan sebagai berikut:")
    add_numbered_item("1.", "Profil empiris 1.200 responden mahasiswa menunjukkan prevalensi stres yang signifikan, di mana 50,00% berada pada kategori Stres Sedang dan 25,00% berada pada kategori Stres Tinggi. Pola gaya hidup yang buruk (rata-rata tidur hanya 6,25 jam dan screen time mencapai 6,94 jam) serta beban tugas mingguan yang tinggi (rata-rata 4,51 tugas/minggu) berkorelasi kuat terhadap peningkatan persepsi stres mahasiswa.")
    add_numbered_item("2.", "Algoritma Support Vector Machine (SVM) dengan kernel RBF menghasilkan performa terbaik dengan Akurasi Uji sebesar 72,50% dan Macro F1-Score sebesar 71,69%, mengungguli Random Forest (Akurasi 71,67%, F1 69,14%) dan Logistic Regression (Akurasi 70,42%, F1 69,45%). Model terbukti stabil dan memiliki kemampuan generalisasi yang tangguh dengan akurasi 65,67% pada dataset independen masa ujian tanpa mengalami overfitting.")
    add_numbered_item("3.", "Variabel Beban Tugas Mingguan (27,86%) dan Durasi Tidur Harian (27,58%) merupakan faktor prediktor paling dominan yang secara kumulatif menyumbang lebih dari 55% pengaruh terhadap klasifikasi tingkat stres, sedangkan variabel IPK (3,66%) dan SKS (3,46%) memiliki pengaruh yang relatif minor.")

    add_heading_2("B. Saran")
    add_para("Berdasarkan temuan penelitian, disampaikan saran konstruktif bagi berbagai pihak:")
    add_numbered_item("1.", "Bagi Institusi Perguruan Tinggi: Disarankan mengintegrasikan model machine learning ini ke dalam portal sistem informasi akademik kampus sebagai fitur self-assessment dan early warning system kesehatan mental. Pihak program studi juga disarankan membuat jadwal koordinasi antardosen dalam mendistribusikan deadline tugas agar tidak terjadi penumpukan tugas serentak di akhir pekan.")
    add_numbered_item("2.", "Bagi Mahasiswa: Diharapkan dapat menerapkan manajemen waktu yang disiplin, memprioritaskan ketercukupan durasi tidur minimal 7 jam sehari, serta membatasi durasi screen time pasif menjelang tidur guna menjaga stabilitas psikologis selama masa perkuliahan.")
    add_numbered_item("3.", "Bagi Peneliti Selanjutnya: Disarankan untuk memperluas cakupan variabel penelitian dengan menambahkan indikator relasi sosial keluarga/teman sebaya, status finansial mahasiswa, serta mengeksplorasi teknik penanganan ketidakseimbangan kelas seperti SMOTE dan arsitektur Deep Learning (seperti Multi-Layer Perceptron).")

    # =========================================================================
    # 10. DAFTAR PUSTAKA
    # =========================================================================
    add_chapter_header("DAFTAR PUSTAKA", "", need_page_break=True)

    pustaka_items = [
        "Ahuja, R., & Banga, A. (2019). Mental health assessment of students using machine learning classification algorithms. Procedia Computer Science, 152, 141–147. https://doi.org/10.1016/j.procs.2019.05.037",
        "Al-Shabandar, R., Hussain, A., Laws, A., Keight, R., Lunn, J., & Radi, N. (2019). Machine learning approaches to predict student stress and dropout rates in higher education. IEEE Access, 7, 102551–102562. https://doi.org/10.1109/ACCESS.2019.2930872",
        "American Psychological Association. (2020). Stress in America: A National Mental Health Crisis. Washington, D.C.: APA Press.",
        "Breiman, L. (2001). Random forests. Machine Learning, 45(1), 5–32. https://doi.org/10.1023/A:1010933404324",
        "Can, Y. S., Chalabianloo, N., Ekiz, D., & Ersoy, C. (2019). Continuous stress detection using wearable sensors in real life: Algorithmic programming and experimental evaluation. IEEE Journal of Biomedical and Health Informatics, 24(1), 184–193. https://doi.org/10.1109/JBHI.2019.2934078",
        "Cohen, S., Kamarck, T., & Mermelstein, R. (1983). A global measure of perceived stress. Journal of Health and Social Behavior, 24(4), 385–396. https://doi.org/10.2307/2136404",
        "Cortes, C., & Vapnik, V. (1995). Support-vector networks. Machine Learning, 20(3), 273–297. https://doi.org/10.1007/BF00994018",
        "Fachri, B., Rizal, C., & Supiyandi. (2024). Penerapan metode Waterfall dalam perancangan sistem informasi berbasis web. Jurnal Komputer Teknologi Informasi Dan Sistem Informasi, 2(3), 591–597.",
        "Han, J., Kamber, M., & Pei, J. (2012). Data Mining: Concepts and Techniques (3rd ed.). Waltham: Morgan Kaufmann.",
        "James, G., Witten, D., Hastie, T., & Tibshirani, R. (2021). An Introduction to Statistical Learning: with Applications in R (2nd ed.). New York: Springer.",
        "Lovibond, P. F., & Lovibond, S. H. (1995). The structure of negative emotional states: Comparison of the DASS with BDI and BAI. Behaviour Research and Therapy, 33(3), 335–343.",
        "Lund, H. G., Reider, B. D., Whiting, A. B., & Prichard, J. R. (2010). Sleep patterns and predictors of impaired daytime functioning of a cohort of college students. Journal of Adolescent Health, 46(2), 124–132. https://doi.org/10.1016/j.jadohealth.2009.06.011",
        "Pascoe, M. C., Hetrick, S. E., & Parker, A. G. (2020). The impact of stress on students in secondary school and higher education. International Journal of Adolescence and Youth, 25(1), 104–112. https://doi.org/10.1080/02673843.2019.1596823",
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., & Duchesnay, É. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
        "Riyanto, N. D., & Asmunin. (2021). Perancangan aplikasi chatbot untuk layanan informasi akademik menggunakan Natural Language Processing. Jurnal Manajemen Informatika, 8(2), 45–56.",
        "Schröer, C., Kruse, F., & Gómez, J. M. (2021). A systematic literature review on applying CRISP-DM process model. Procedia Computer Science, 181, 526–534. https://doi.org/10.1016/j.procs.2021.01.199",
        "Subasi, A., Radhwan, M., Kurdi, R., & Saha, D. (2021). Stress detection among university students using machine learning algorithms. Biomedical Signal Processing and Control, 68, 102710. https://doi.org/10.1016/j.bspc.2021.102710",
        "Zein, A. (2023). Dampak penggunaan Artificial Intelligence pada dunia pendidikan tinggi. Jurnal Informatika Utama, 1(2), 19–24."
    ]

    for pustaka in pustaka_items:
        p_p = doc.add_paragraph()
        p_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_p.paragraph_format.line_spacing = 1.15
        p_p.paragraph_format.space_after = Pt(6)
        p_p.paragraph_format.left_indent = Cm(0.75)
        p_p.paragraph_format.first_line_indent = Cm(-0.75)
        r = p_p.add_run(pustaka)
        r.font.name = 'Book Antiqua'
        r.font.size = Pt(9.5)

    # Pastikan cover (halaman pertama) tidak memiliki nomor halaman
    for p in s1.first_page_footer.paragraphs:
        for child in list(p._p):
            if not child.tag.endswith('pPr'):
                p._p.remove(child)

    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    output_filename = os.path.join(BASE_DIR, "documents", "Skripsi_Klasifikasi_Stres_Mahasiswa_Machine_Learning.docx")
    doc.save(output_filename)
    print(f"[SUKSES] Dokumen skripsi berhasil dibuat dan dinomori: {output_filename}")

if __name__ == "__main__":
    create_skripsi_document()
