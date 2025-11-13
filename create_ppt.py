#!/usr/bin/env python3
"""
Script untuk membuat presentasi PowerPoint dari Alur Kegiatan Kokurikuler
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_title_slide(prs, title, subtitle):
    """Membuat slide judul"""
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    subtitle_shape.text = subtitle
    
    # Format title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    return slide

def create_content_slide(prs, title, content_items):
    """Membuat slide dengan konten bullet points"""
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    title_shape.text = title
    
    # Format title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(32)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Add content
    body_shape = slide.placeholders[1]
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for i, item in enumerate(content_items):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = item
        p.level = 0
        p.font.size = Pt(18)
        p.space_before = Pt(6)
        p.space_after = Pt(6)
    
    return slide

def create_process_slide(prs, title, steps):
    """Membuat slide untuk proses/alur dengan numbering"""
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    title_shape.text = title
    
    # Format title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(32)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Add content with numbering
    body_shape = slide.placeholders[1]
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for i, step in enumerate(steps, 1):
        if i == 1:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = f"{i}. {step}"
        p.level = 0
        p.font.size = Pt(18)
        p.space_before = Pt(8)
        p.space_after = Pt(8)
    
    return slide

def main():
    """Fungsi utama untuk membuat presentasi"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Judul
    create_title_slide(
        prs,
        "ALUR KEGIATAN KOKURIKULER",
        "Panduan Pelaksanaan Kegiatan Kokurikuler"
    )
    
    # Slide 2: Pengertian Kokurikuler
    create_content_slide(
        prs,
        "Pengertian Kegiatan Kokurikuler",
        [
            "Kegiatan yang dilaksanakan untuk penguatan atau pendalaman kompetensi dari mata pelajaran",
            "Dilakukan di luar jam pelajaran tatap muka",
            "Bertujuan untuk meningkatkan pemahaman dan keterampilan peserta didik",
            "Terintegrasi dengan kurikulum yang berlaku"
        ]
    )
    
    # Slide 3: Tujuan Kegiatan Kokurikuler
    create_content_slide(
        prs,
        "Tujuan Kegiatan Kokurikuler",
        [
            "Memperdalam dan memperluas kompetensi mata pelajaran",
            "Mengembangkan keterampilan praktis peserta didik",
            "Meningkatkan motivasi belajar siswa",
            "Memberikan pengalaman belajar yang bermakna",
            "Mengoptimalkan pencapaian tujuan pembelajaran"
        ]
    )
    
    # Slide 4: Prinsip Pelaksanaan
    create_content_slide(
        prs,
        "Prinsip Pelaksanaan",
        [
            "Sesuai dengan kebutuhan dan minat peserta didik",
            "Terintegrasi dengan mata pelajaran",
            "Fleksibel dalam pelaksanaan",
            "Mendukung pencapaian kompetensi",
            "Melibatkan partisipasi aktif siswa"
        ]
    )
    
    # Slide 5: Alur Perencanaan
    create_process_slide(
        prs,
        "Alur Perencanaan Kegiatan",
        [
            "Identifikasi kebutuhan penguatan kompetensi",
            "Analisis karakteristik peserta didik",
            "Penyusunan program kegiatan kokurikuler",
            "Penentuan jadwal dan tempat pelaksanaan",
            "Persiapan sarana dan prasarana",
            "Sosialisasi kepada peserta didik dan orang tua"
        ]
    )
    
    # Slide 6: Alur Pelaksanaan
    create_process_slide(
        prs,
        "Alur Pelaksanaan Kegiatan",
        [
            "Pembukaan dan apersepsi",
            "Penyampaian tujuan kegiatan",
            "Pelaksanaan kegiatan inti",
            "Diskusi dan tanya jawab",
            "Praktik atau penerapan",
            "Refleksi dan evaluasi",
            "Penutup dan tindak lanjut"
        ]
    )
    
    # Slide 7: Bentuk Kegiatan
    create_content_slide(
        prs,
        "Bentuk-bentuk Kegiatan Kokurikuler",
        [
            "Praktikum dan eksperimen",
            "Kunjungan edukatif (field trip)",
            "Proyek penelitian sederhana",
            "Diskusi kelompok dan presentasi",
            "Workshop dan pelatihan",
            "Kompetisi dan lomba akademik"
        ]
    )
    
    # Slide 8: Penilaian dan Evaluasi
    create_content_slide(
        prs,
        "Penilaian dan Evaluasi",
        [
            "Penilaian proses selama kegiatan berlangsung",
            "Penilaian hasil karya atau produk",
            "Observasi partisipasi dan sikap siswa",
            "Portofolio kegiatan",
            "Laporan kegiatan",
            "Umpan balik dari peserta didik"
        ]
    )
    
    # Slide 9: Peran Guru
    create_content_slide(
        prs,
        "Peran Guru dalam Kegiatan Kokurikuler",
        [
            "Perencana dan perancang kegiatan",
            "Fasilitator pembelajaran",
            "Motivator dan pembimbing",
            "Evaluator kegiatan",
            "Koordinator dengan pihak terkait"
        ]
    )
    
    # Slide 10: Monitoring dan Tindak Lanjut
    create_process_slide(
        prs,
        "Monitoring dan Tindak Lanjut",
        [
            "Monitoring pelaksanaan kegiatan secara berkala",
            "Dokumentasi kegiatan",
            "Evaluasi ketercapaian tujuan",
            "Identifikasi kendala dan solusi",
            "Perbaikan program untuk kegiatan selanjutnya",
            "Pelaporan kepada pihak terkait"
        ]
    )
    
    # Slide 11: Kesimpulan
    create_content_slide(
        prs,
        "Kesimpulan",
        [
            "Kegiatan kokurikuler penting untuk penguatan kompetensi",
            "Pelaksanaan harus terencana dan terstruktur",
            "Melibatkan partisipasi aktif semua pihak",
            "Evaluasi berkelanjutan untuk perbaikan",
            "Mendukung pencapaian tujuan pendidikan secara optimal"
        ]
    )
    
    # Slide 12: Penutup
    slide_layout = prs.slide_layouts[6]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add text box for closing
    left = Inches(1)
    top = Inches(2.5)
    width = Inches(8)
    height = Inches(2)
    
    textbox = slide.shapes.add_textbox(left, top, width, height)
    text_frame = textbox.text_frame
    text_frame.text = "TERIMA KASIH"
    
    p = text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(54)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    
    # Save presentation
    output_file = "/vercel/sandbox/ALUR_KEGIATAN_KOKURIKULER.pptx"
    prs.save(output_file)
    print(f"✓ Presentasi berhasil dibuat: {output_file}")
    print(f"✓ Total slide: {len(prs.slides)}")

if __name__ == "__main__":
    main()
