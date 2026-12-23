import io
from datetime import datetime
import pandas as pd
from docx import Document
from docx.shared import Pt
from fpdf import FPDF


def _pdf_temizle(metin: str) -> str:
    """Standart PDF fontları için Türkçe karakterleri güvenli ASCII karşılıklarına çevirir."""
    if metin is None:
        return ""
    s = str(metin)
    tablo = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")
    return s.translate(tablo).encode("latin-1", "replace").decode("latin-1")


def talimat_docx_olustur(sozluk_df: pd.DataFrame, kurallar_df: pd.DataFrame, rev_no: str = "Rev.01") -> bytes:
    """Güncel Kod Sözlüğü ve Aktif Kurallar ile Word (.docx) formatında Kodlama Talimatı üretir."""
    doc = Document()
    tarih = datetime.now().strftime("%d.%m.%Y %H:%M")

    doc.add_heading("DIKKAN - ÜRÜN KODLAMA ALGORİTMASI VE KURAL TALİMATI", level=1)
    p = doc.add_paragraph()
    p.add_run(f"Revizyon: {rev_no}  |  Tarih: {tarih}").bold = True
    doc.add_paragraph(
        "Bu doküman, CANIAS ERP 24+1 haneli mamul kodlama yapısını ve aktif mühendislik/üretim "
        "kural kütüphanesini içermekte olup Dikkan Ürün Kural Kütüphanesi arayüzü tarafından otomatik oluşturulmuştur."
    )

    # Bölüm 1: Kod Algoritması / Sözlüğü
    doc.add_heading("1. 24+1 Karakterli Ürün Kodlama Algoritması", level=2)
    if sozluk_df.empty:
        doc.add_paragraph("Henüz tanımlı kod sözlüğü kaydı bulunmamaktadır.")
    else:
        tablo = doc.add_table(rows=1, cols=len(sozluk_df.columns))
        tablo.style = "Table Grid"
        for i, col in enumerate(sozluk_df.columns):
            cell = tablo.rows[0].cells[i]
            cell.text = str(col)
            for run in cell.paragraphs[0].runs:
                run.bold = True
                run.font.size = Pt(9)

        for _, row in sozluk_df.iterrows():
            cells = tablo.add_row().cells
            for i, col in enumerate(sozluk_df.columns):
                cells[i].text = str(row[col])
                for run in cells[i].paragraphs[0].runs:
                    run.font.size = Pt(8)

    # Bölüm 2: Aktif Kurallar
    doc.add_heading("2. Aktif Ürün Kuralları ve Uyarılar", level=2)
    if kurallar_df.empty:
        doc.add_paragraph("Aktif kural bulunmamaktadır.")
    else:
        for _, k in kurallar_df.iterrows():
            p_k = doc.add_paragraph()
            baslik = p_k.add_run(f"[{k.get('Karar No', '')} - {k.get('Öncelik / Seviye', '')}] {k.get('Konu', '')}\n")
            baslik.bold = True
            p_k.add_run(f"Filtre: {k.get('Etkilenen Kod Filtresi', '')}\n")
            p_k.add_run(f"Uyarı: {k.get('Kısa Uyarı Mesajı (Pop-up)', '')}\n")
            istisna = str(k.get("İstisna Koşulu ve Aksiyonu", "")).strip()
            if istisna:
                p_k.add_run(f"İstisna: {istisna}")

    buffer = io.BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def talimat_pdf_olustur(sozluk_df: pd.DataFrame, kurallar_df: pd.DataFrame, rev_no: str = "Rev.01") -> bytes:
    """Güncel Kod Sözlüğü ve Aktif Kurallar ile PDF formatında Kodlama Talimatı üretir."""
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    tarih = datetime.now().strftime("%d.%m.%Y %H:%M")

    # Kullanılabilir sayfa genişliği (pdf.epw)
    genislik = pdf.epw

    pdf.set_font("Helvetica", "B", 14)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 10, _pdf_temizle("DIKKAN - URUN KODLAMA VE KURAL TALIMATI"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "I", 10)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 7, _pdf_temizle(f"Revizyon: {rev_no}  |  Olusturma Tarihi: {tarih}"), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    # Bölüm 1: Kod Algoritması
    pdf.set_font("Helvetica", "B", 12)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 8, _pdf_temizle("1. 24+1 Karakterli Urun Kodlama Algoritmasi"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    for _, row in sozluk_df.iterrows():
        satir_metni = f"- [{row.get('Pozisyon', '')}] {row.get('Blok Adı', '')} | Kod: {row.get('Kod Değeri', '')} -> {row.get('Açıklama', '')}"
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(genislik, 6, _pdf_temizle(satir_metni))
    pdf.ln(4)

    # Bölüm 2: Aktif Kurallar
    pdf.set_font("Helvetica", "B", 12)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 8, _pdf_temizle("2. Aktif Urun Kurallari ve Uyarilar"), new_x="LMARGIN", new_y="NEXT")
    for _, k in kurallar_df.iterrows():
        pdf.set_font("Helvetica", "B", 9)
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(genislik, 6, _pdf_temizle(f"[{k.get('Karar No', '')} - {k.get('Öncelik / Seviye', '')}] {k.get('Konu', '')}"))
        pdf.set_font("Helvetica", "", 8)
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(genislik, 5, _pdf_temizle(f"Filtre: {k.get('Etkilenen Kod Filtresi', '')} | Uyari: {k.get('Kısa Uyarı Mesajı (Pop-up)', '')}"))
        istisna = str(k.get("İstisna Koşulu ve Aksiyonu", "")).strip()
        if istisna:
            pdf.set_x(pdf.l_margin)
            pdf.multi_cell(genislik, 5, _pdf_temizle(f"Istisna: {istisna}"))
        pdf.ln(2)

    return bytes(pdf.output())