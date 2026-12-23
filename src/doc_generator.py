import io
from datetime import datetime
from pathlib import Path
import pandas as pd
from docx import Document
from fpdf import FPDF

TALIMAT_YOLU = Path(__file__).resolve().parent.parent / "data" / "MAMUL-YEDEK PARÇA KODLAMA SİSTEMİ TALİMATI.docx"


def _pdf_temizle(metin: str) -> str:
    """Standart PDF fontları için Türkçe karakterleri güvenli ASCII karşılıklarına çevirir."""
    if metin is None:
        return ""
    s = str(metin)
    tablo = str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")
    return s.translate(tablo).encode("latin-1", "replace").decode("latin-1")


def talimat_docx_olustur(sozluk_df: pd.DataFrame, kurallar_df: pd.DataFrame, rev_no: str = "Rev.01") -> bytes:
    """
    data/ klasöründeki asıl 'MAMUL-YEDEK PARÇA KODLAMA SİSTEMİ TALİMATI.docx'
    dosyasını hiç bozmadan açar; sonuna güncel Revizyon/Tarih ve Aktif Kurallar
    (EK-2) bölümünü ekleyip döndürür.
    """
    tarih = datetime.now().strftime("%d.%m.%Y %H:%M")

    if TALIMAT_YOLU.exists():
        doc = Document(str(TALIMAT_YOLU))
    else:
        doc = Document()
        doc.add_heading("DIKKAN - ÜRÜN KODLAMA SİSTEMİ TALİMATI", level=1)
        doc.add_paragraph(
            f"Uyarı: Asıl talimat dosyası bulunamadı ({TALIMAT_YOLU.name}). "
            "Lütfen dosyayı data/ klasörüne kopyalayın."
        )

    doc.add_page_break()
    doc.add_heading("EK-2: GÜNCEL ÜRÜN KURAL KÜTÜPHANESİ (OTOMATİK EKLENEN BÖLÜM)", level=1)
    p = doc.add_paragraph()
    p.add_run(f"Revizyon: {rev_no}  |  Oluşturma Tarihi: {tarih}").bold = True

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
    """Güncel Kod Sözlüğü ve Aktif Kurallar ile PDF formatında Kodlama Talimatı özeti üretir."""
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    tarih = datetime.now().strftime("%d.%m.%Y %H:%M")
    genislik = pdf.epw

    pdf.set_font("Helvetica", "B", 14)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 10, _pdf_temizle("DIKKAN - URUN KODLAMA VE KURAL TALIMATI"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "I", 10)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 7, _pdf_temizle(f"Revizyon: {rev_no}  |  Olusturma Tarihi: {tarih}"), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 12)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 8, _pdf_temizle("1. 24+1 Karakterli Urun Kodlama Algoritmasi (8 Ana Alan)"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    for _, row in sozluk_df.iterrows():
        satir_metni = f"- [{row.get('Pozisyon', '')}] {row.get('Blok Adı', '')} | Kod: {row.get('Kod Değeri', '')} -> {row.get('Açıklama', '')}"
        pdf.set_x(pdf.l_margin)
        pdf.multi_cell(genislik, 6, _pdf_temizle(satir_metni))
    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 12)
    pdf.set_x(pdf.l_margin)
    pdf.cell(genislik, 8, _pdf_temizle("2. Aktif Urun Kurallari ve Uyarilar (EK-2)"), new_x="LMARGIN", new_y="NEXT")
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