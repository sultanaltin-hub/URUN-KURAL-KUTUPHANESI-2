import io
import pandas as pd
import streamlit as st
from code_parser import (
    API_MONOGRAM_SOZLUGU,
    API_TRIM_SOZLUGU,
    BASINC_KOMB_SOZLUGU,
    DOKUM_SOZLUGU,
    EK_DIJIT_SOZLUGU,
    FIGUR_SOZLUGU,
    MIL_SOZLUGU,
    STANDART_SOZLUGU,
    TRIM_SOZLUGU,
    VANA_TIPI_SOZLUGU,
    parse_dikkan_code,
)
from doc_generator import talimat_docx_olustur, talimat_pdf_olustur
from rule_engine import (
    dogal_dil_ara,
    eslesen_kurallari_bul,
    filtreyle_kurallari_bul,
    gecmisi_yukle,
    kod_sozlugu_ekle,
    kod_sozlugu_yukle,
    kural_guncelle,
    mail_metninden_kural_cikar,
    siradaki_karar_no,
    sistem_saglik_raporu,
    toplu_kod_kontrol,
    tum_kurallari_yukle,
    yeni_kural_ekle,
)

st.set_page_config(
    page_title="Dikkan Ürün Kural Kütüphanesi",
    page_icon="⚙️",
    layout="wide",
)

# ---------------------------------------------------------
# SOL MENÜ (SIDEBAR)
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("## ⚙️ **DİKKAN**")
    st.caption("Ürün Kural Kütüphanesi & CANIAS ERP Ön Kontrol Paneli")
    st.divider()
    kullanici_adi = st.text_input("İşlem Yapan (Audit Log için)", value="", placeholder="Örn: Sultan Altın")
    st.divider()
    st.markdown("**🔐 Yetkili Girişi (Düzenleme İçin)**")
    admin_sifre_girisi = st.text_input("Admin Şifresi", type="password", placeholder="Düzenleme için şifre...")
    try:
        beklenen_sifre = st.secrets.get("ADMIN_SIFRE", "dikkan2026")
    except Exception:
        beklenen_sifre = "dikkan2026"
    is_admin = (admin_sifre_girisi == beklenen_sifre)
    if is_admin:
        st.success("Admin modu aktif")
    else:
        st.caption("Görüntüleme modundasınız.")
    st.divider()
    st.markdown("**Hızlı Filtre Örnekleri:**")
    st.code("D0010147XTPPP18401000000", language=None)
    st.code("D0010%0100%", language=None)
    st.code("D0010%", language=None)

# ---------------------------------------------------------
# ÜST DASHBOARD & KPI ÖZET KARTLARI
# ---------------------------------------------------------
df_ozet = tum_kurallari_yukle()
aktif_df = df_ozet[df_ozet["Durum"] == "Aktif"]
sozluk_df = kod_sozlugu_yukle()

engel_sayisi = aktif_df["Öncelik / Seviye"].astype(str).str.lower().str.contains("engel|kritik").sum()
uyari_sayisi = aktif_df["Öncelik / Seviye"].astype(str).str.lower().str.contains("uyarı|uyari").sum()
bilgi_sayisi = len(aktif_df) - engel_sayisi - uyari_sayisi

st.title("⚙️ Dikkan Ürün Kural Kütüphanesi")
st.caption("CANIAS ERP 24+1 kod oluşturma, çözümleme, toplu kontrol ve canlı dokümantasyon merkezi")

k1, k2, k3, k4 = st.columns(4)
k1.metric("Toplam Aktif Kural", len(aktif_df))
k2.metric("⛔ Kesin Engel", int(engel_sayisi))
k3.metric("⚠️ Uyarı", int(uyari_sayisi))
k4.metric("ℹ️ Bilgi Notu", int(bilgi_sayisi))


def excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sonuclar")
    return buffer.getvalue()


def kural_karti_goster(s: dict):
    oncelik = str(s["oncelik"]).lower()
    baslik = f"[{s['karar_no']} - {s['oncelik']}] {s['konu']}"
    icerik = (
        f"**Etkilenen Filtre:** `{s['filtre']}`\n\n"
        f"**Uyarı:** {s['uyari']}\n\n"
        f"**İstisna:** {s['istisna']}"
    )
    if "engel" in oncelik or "kritik" in oncelik:
        st.error(f"### {baslik}\n{icerik}")
    elif "uyarı" in oncelik or "uyari" in oncelik:
        st.warning(f"### {baslik}\n{icerik}")
    else:
        st.info(f"### {baslik}\n{icerik}")


tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9 = st.tabs([
    "🔍 Kural Sorgula",
    "🧙 Kod Oluşturucu",
    "📖 Kod Algoritması & Talimat",
    "📦 Toplu Excel Kontrolü",
    "💬 Akıllı Asistan",
    "📋 Tüm Kurallar & Düzenle",
    "➕ Yeni Kural / Mailden Oku",
    "🕒 Değişiklik Geçmişi",
    "🩺 Sistem Sağlığı",
])

# ---------------------------------------------------------
# SEKME 1: KURAL SORGULA + KOD RÖNTGENİ
# ---------------------------------------------------------
with tab1:
    col1, col2 = st.columns([3, 1])
    with col1:
        girdi = st.text_input(
            "Mamul Kodu veya % Filtreli Arama Girin",
            value="D0010147XTPPP18401000000",
            placeholder="Örn: D0010147XTPPP18401000000 veya D0010%0100%",
        ).strip().upper()
    with col2:
        st.write("")
        st.write("")
        kontrol_btn = st.button("Kuralları Kontrol Et", type="primary", use_container_width=True)

    if girdi or kontrol_btn:
        if ("%" in girdi) or ("*" in girdi):
            st.info(f"🔎 **Filtreli Arama Modu:** `{girdi}` şablonu ile eşleşen aktif kurallar listeleniyor.")
            sonuclar = filtreyle_kurallari_bul(girdi)
        else:
            parsed = parse_dikkan_code(girdi)
            if "hata" in parsed:
                st.error(f"Kod çözümlenemedi: {parsed['hata']}")
                sonuclar = None
            else:
                m1, m2 = st.columns(2)
                m1.metric("Girilen Kod", parsed["ham_kod"])
                m2.metric("Çözümlenen DN", f"DN {parsed['dn_deger']}" if parsed.get("dn_deger") is not None else "Belirtilmedi")
                with st.expander("🩻 Kod Röntgeni (Blok Bazlı Çözümleme)", expanded=True):
                    st.dataframe(pd.DataFrame(parsed["parcalar"]), use_container_width=True, hide_index=True)
                    st.caption(f"Kod Uzunluğu: {parsed['uzunluk']} karakter | Ana Grup: `{parsed['urun_grubu']}`")
                sonuclar = eslesen_kurallari_bul(girdi)

        if sonuclar is not None:
            b1, b2 = st.columns([3, 1])
            b1.subheader(f"Aktif Kurallar ve Uyarılar ({len(sonuclar)} adet)")
            if sonuclar:
                sonuc_df = pd.DataFrame(sonuclar).rename(columns={
                    "karar_no": "Karar No", "oncelik": "Öncelik", "konu": "Konu",
                    "filtre": "Etkilenen Filtre", "uyari": "Uyarı Mesajı", "istisna": "İstisna ve Aksiyon",
                })
                b2.download_button(
                    "📥 Raporu Excel İndir",
                    data=excel_bytes(sonuc_df),
                    file_name=f"kural_raporu_{girdi.replace('%', '_').replace('*', '_')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
                for s in sonuclar:
                    kural_karti_goster(s)
            else:
                st.success("Bu sorgu için tanımlı aktif bir engel veya uyarı kuralı bulunamadı.")

# ---------------------------------------------------------
# SEKME 2: KOD OLUŞTURMA SİHİRBAZI (24+1 GERÇEK ALGORİTMA)
# ---------------------------------------------------------
with tab2:
    st.subheader("🧙 24+1 CANIAS Mamul Kodu Oluşturma Sihirbazı")
    st.caption("Seçimlerinizi yaptığınızda kod otomatik oluşturulur ve arka planda anlık kural kontrolü çalışır.")

    w1, w2, w3 = st.columns(3)
    sel_std = w1.selectbox(
        "1. Standart (1. Hane)",
        options=list(STANDART_SOZLUGU.keys()),
        format_func=lambda x: f"{x} - {STANDART_SOZLUGU[x]}",
    )
    sel_fig = w2.selectbox(
        "2. Figür (2-5. Hane)",
        options=list(FIGUR_SOZLUGU.keys()),
        format_func=lambda x: f"{x} - {FIGUR_SOZLUGU[x]}",
    )
    sel_tip = w3.selectbox(
        "4. Vana Tipi (10. Hane)",
        options=list(VANA_TIPI_SOZLUGU.keys()),
        format_func=lambda x: f"{x} - {VANA_TIPI_SOZLUGU[x]}",
        index=list(VANA_TIPI_SOZLUGU.keys()).index("T"),
    )

    if sel_std == "P":
        st.info("ℹ️ **API Standardı (`P`) seçildi:** Malzeme alanı 3 haneli **API Trim No** + 1 haneli **Monogram (`R/P/M`)** olarak oluşturulur.")
        a1, a2 = st.columns(2)
        sel_trim_api = a1.selectbox(
            "3a. API Trim Konfigürasyonu (6-8. Hane)",
            options=list(API_TRIM_SOZLUGU.keys()),
            format_func=lambda x: f"{x} - {API_TRIM_SOZLUGU[x][:55]}...",
        )
        sel_mono = a2.selectbox(
            "3b. Monogram / Burç Tipi (9. Hane)",
            options=list(API_MONOGRAM_SOZLUGU.keys()),
            format_func=lambda x: f"{x} - {API_MONOGRAM_SOZLUGU[x]}",
        )
        malzeme_kodu = f"{sel_trim_api}{sel_mono}"
    else:
        m1, m2, m3, m4 = st.columns(4)
        sel_dokum = m1.selectbox(
            "3a. Gövde / Kapak (6. Hane)",
            options=list(DOKUM_SOZLUGU.keys()),
            format_func=lambda x: f"{x} - {DOKUM_SOZLUGU[x]}",
        )
        sel_trim = m2.selectbox(
            "3b. Trim Malzemesi (7. Hane)",
            options=list(TRIM_SOZLUGU.keys()),
            format_func=lambda x: f"{x} - {TRIM_SOZLUGU[x]}",
        )
        sel_mil = m3.selectbox(
            "3c. Mil Malzemesi (8. Hane)",
            options=list(MIL_SOZLUGU.keys()),
            format_func=lambda x: f"{x} - {MIL_SOZLUGU[x]}",
        )
        sel_ozel_uyg = m4.text_input("3d. Özel Uygulama (9. Hane)", value="X", max_chars=1).strip().upper() or "X"
        malzeme_kodu = f"{sel_dokum}{sel_trim}{sel_mil}{sel_ozel_uyg}"

    b1, b2, b3, b4 = st.columns(4)
    sel_basinc = b1.selectbox(
        "5. Basınç / Flanş (11-16. Hane)",
        options=list(BASINC_KOMB_SOZLUGU.keys()),
        format_func=lambda x: f"{x} ({BASINC_KOMB_SOZLUGU[x]})",
        index=list(BASINC_KOMB_SOZLUGU.keys()).index("PPP184"),
    )
    dn_secenekler = [15, 20, 25, 32, 40, 50, 65, 80, 100, 125, 150, 200, 250, 300, 350, 400, 450, 500, 600, 700, 800, 900, 1000]
    sel_dn = b2.selectbox("6. Nominal Çap DN (17-20. Hane)", options=dn_secenekler, index=dn_secenekler.index(100))
    sel_ozel = b3.text_input("7. Özel Kod (21-24. Hane)", value="0000", max_chars=4).strip().upper().zfill(4)
    ek_ops = {"Yok (24 Hane)": "", **{f"{k} - {v}": k for k, v in EK_DIJIT_SOZLUGU.items()}}
    sel_ek_label = b4.selectbox("8. Ek Dijit (Ops. 25. Hane)", options=list(ek_ops.keys()))
    sel_ek = ek_ops[sel_ek_label]

    uretilen_kod = f"{sel_std}{sel_fig}{malzeme_kodu}{sel_tip}{sel_basinc}{sel_dn:04d}{sel_ozel}{sel_ek}"

    st.divider()
    st.markdown("### ✅ Oluşturulan CANIAS Mamul Kodu")
    st.code(uretilen_kod, language=None)
    st.caption(f"Uzunluk: **{len(uretilen_kod)} karakter** (`{sel_std} | {sel_fig} | {malzeme_kodu} | {sel_tip} | {sel_basinc} | {sel_dn:04d} | {sel_ozel}`{f' | {sel_ek}' if sel_ek else ''})")

    wiz_kurallar = eslesen_kurallari_bul(uretilen_kod)
    if wiz_kurallar:
        st.warning(f"Bu kombinasyon için **{len(wiz_kurallar)}** aktif kural / uyarı tespit edildi:")
        for s in wiz_kurallar:
            kural_karti_goster(s)
    else:
        st.success("🎉 Bu kod kombinasyonu için tanımlı aktif bir engel veya uyarı kuralı bulunamadı. Güvenle açılabilir.")

# ---------------------------------------------------------
# SEKME 3: KOD ALGORİTMASI (EXCEL KALICI) & TALİMAT (WORD + PDF)
# ---------------------------------------------------------
with tab3:
    st.subheader("📖 24+1 Ürün Kodlama Algoritması Rehberi")
    st.caption("Yeni başlayan ekip arkadaşları için kalıcı kod sözlüğü (Excel 'Kod_Sozlugu' sayfası) ve otomatik revize edilen doküman.")

    st.dataframe(sozluk_df, use_container_width=True, hide_index=True)

    with st.expander("➕ Kod Algoritmasına Kalıcı Yeni Blok / Değer Ekle"):
        if not is_admin:
            st.info("🔒 Kod sözlüğüne yeni kayıt eklemek için sol menüden Admin şifresiyle giriş yapmalısınız.")
        else:
            with st.form("sozluk_ekle_formu", clear_on_submit=True):
                s1, s2, s3 = st.columns(3)
                s_poz = s1.text_input("Pozisyon", placeholder="Örn: 1 - 5")
                s_blok = s2.text_input("Blok Adı", placeholder="Örn: Figür")
                s_kod = s3.text_input("Kod Değeri", placeholder="Örn: 0040")
                s_aciklama = st.text_input("Türkçe Karşılığı / Açıklama", placeholder="Örn: Emme Filtresi")
                s_not = st.text_input("Kural / Not", placeholder="Varsa dikkat edilecek not...")
                if st.form_submit_button("💾 Excel & GitHub'a Kaydet", type="primary"):
                    if s_poz and s_blok and s_kod and s_aciklama:
                        ok, msg = kod_sozlugu_ekle(
                            {
                                "Pozisyon": s_poz.strip(),
                                "Blok Adı": s_blok.strip(),
                                "Kod Değeri": s_kod.strip().upper(),
                                "Açıklama": s_aciklama.strip(),
                                "Not": s_not.strip(),
                            },
                            kullanici=kullanici_adi,
                        )
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)
                    else:
                        st.warning("Lütfen Pozisyon, Blok Adı, Kod Değeri ve Açıklama alanlarını doldurun.")

    st.divider()
    st.subheader("📄 Otomatik Revize Kodlama Talimatı İndir")
    rev_no = st.text_input("Doküman Revizyon No", value="Rev.01")
    d1, d2 = st.columns(2)
    with d1:
        docx_data = talimat_docx_olustur(sozluk_df, aktif_df, rev_no=rev_no)
        st.download_button(
            label="📝 Word (.docx) Talimatı İndir",
            data=docx_data,
            file_name=f"Dikkan_Kodlama_Talimati_{rev_no}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
        )
    with d2:
        pdf_data = talimat_pdf_olustur(sozluk_df, aktif_df, rev_no=rev_no)
        st.download_button(
            label="📕 PDF Talimatı İndir",
            data=pdf_data,
            file_name=f"Dikkan_Kodlama_Talimati_{rev_no}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

# ---------------------------------------------------------
# SEKME 4: TOPLU EXCEL KONTROLÜ
# ---------------------------------------------------------
with tab4:
    st.subheader("📦 Toplu Mamul Kodu Kontrolü")
    yuklenen = st.file_uploader("Excel dosyası yükle (.xlsx)", type=["xlsx"])
    manuel_liste = st.text_area("veya kodları alt alta yapıştırın:", placeholder="D0010147XTPPP18401000000\nD0010%0100%", height=110)

    if st.button("🚀 Toplu Kontrolü Başlat", type="primary"):
        kodlar = []
        if yuklenen is not None:
            df_in = pd.read_excel(yuklenen)
            kodlar.extend(df_in[df_in.columns[0]].dropna().astype(str).tolist())
        if manuel_liste.strip():
            kodlar.extend([s.strip() for s in manuel_liste.splitlines() if s.strip()])

        if not kodlar:
            st.warning("Lütfen bir Excel dosyası yükleyin veya en az bir mamul kodu yapıştırın.")
        else:
            rapor_df = toplu_kod_kontrol(kodlar)
            st.success(f"Toplam **{len(rapor_df)}** kod tarandı!")
            st.dataframe(rapor_df, use_container_width=True, hide_index=True)
            st.download_button(
                "📥 Toplu Kontrol Raporunu Excel İndir",
                data=excel_bytes(rapor_df),
                file_name="Dikkan_Toplu_Kontrol_Raporu.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ---------------------------------------------------------
# SEKME 5: AKILLI ASİSTAN
# ---------------------------------------------------------
with tab5:
    st.subheader("💬 Akıllı Kural Asistanı")
    soru = st.text_input("Sorunuzu yazın:", placeholder="Örn: pik buhar vana yay montajı veya DN80 klape")
    if soru:
        bulunanlar = dogal_dil_ara(soru)
        if not bulunanlar:
            st.warning("Sorunuzla doğrudan eşleşen aktif bir kural bulunamadı.")
        else:
            st.success(f"Sorunuzla ilgili **{len(bulunanlar)}** olası kural bulundu:")
            for s in bulunanlar[:6]:
                kural_karti_goster(s)

# ---------------------------------------------------------
# SEKME 6: TÜM KURALLAR & DÜZENLE
# ---------------------------------------------------------
with tab6:
    df_tum = tum_kurallari_yukle()
    gorunum = st.radio("Görünüm Modu:", ["📊 Tablo Görünümü", "🗂️ Kural Detay & Düzenleme Modu"], horizontal=True)

    if gorunum == "📊 Tablo Görünümü":
        f1, f2, f3 = st.columns([2, 1, 1])
        arama = f1.text_input("Tabloda Ara", placeholder="Karar No, Konu, Filtre veya Uyarı...")
        durum_secim = f2.multiselect("Durum", options=sorted(df_tum["Durum"].unique().tolist()), default=["Aktif"] if "Aktif" in df_tum["Durum"].values else [])
        oncelik_secim = f3.multiselect("Öncelik", options=sorted(df_tum["Öncelik / Seviye"].unique().tolist()))

        df_filtreli = df_tum.copy()
        if durum_secim:
            df_filtreli = df_filtreli[df_filtreli["Durum"].isin(durum_secim)]
        if oncelik_secim:
            df_filtreli = df_filtreli[df_filtreli["Öncelik / Seviye"].isin(oncelik_secim)]
        if arama:
            maske = df_filtreli.astype(str).apply(lambda satir: satir.str.contains(arama, case=False, na=False)).any(axis=1)
            df_filtreli = df_filtreli[maske]

        st.dataframe(df_filtreli, use_container_width=True, hide_index=True)
        st.download_button(
            "📥 Görüntülenen Tabloyu Excel İndir",
            data=excel_bytes(df_filtreli),
            file_name="Dikkan_Kural_Kutuphanesi_Filtreli.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        karar_listesi = df_tum["Karar No"].astype(str).tolist()
        if karar_listesi:
            secilen_karar = st.selectbox("İncelemek / Düzenlemek istediğiniz kuralı seçin:", karar_listesi)
            satir = df_tum[df_tum["Karar No"].astype(str) == secilen_karar].iloc[0]

            det_tab1, det_tab2, det_tab3 = st.tabs(["📌 Özet & Filtre", "⚠️ Uyarı & İstisna", "✏️ Kuralı Düzenle"])
            with det_tab1:
                c1, c2, c3 = st.columns(3)
                c1.metric("Karar No", satir["Karar No"])
                c2.metric("Öncelik", satir["Öncelik / Seviye"])
                c3.metric("Durum", satir["Durum"])
                st.write(f"**Konu:** {satir['Konu']}")
                st.write(f"**Etkilenen Kod Filtresi:** `{satir['Etkilenen Kod Filtresi']}`")
                st.write(f"**DN Aralığı:** {satir['DN Min'] or '-'} / {satir['DN Max'] or '-'}")

            with det_tab2:
                st.warning(f"**Kısa Uyarı Mesajı (Pop-up):**\n\n{satir['Kısa Uyarı Mesajı (Pop-up)']}")
                st.info(f"**İstisna Koşulu ve Aksiyonu:**\n\n{satir['İstisna Koşulu ve Aksiyonu'] or 'Tanımlı istisna yok.'}")

            with det_tab3:
                if not is_admin:
                    st.info("🔒 Kural düzenlemek için sol menüden Admin şifresiyle giriş yapmalısınız.")
                else:
                    with st.form("duzenle_formu"):
                        oncelik_ops = ["Kesin Engel", "Uyarı", "Bilgi"]
                        durum_ops = ["Aktif", "Pasif"]
                        d_c1, d_c2 = st.columns(2)
                        y_oncelik = d_c1.selectbox("Öncelik / Seviye", oncelik_ops, index=oncelik_ops.index(satir["Öncelik / Seviye"]) if satir["Öncelik / Seviye"] in oncelik_ops else 1)
                        y_durum = d_c2.selectbox("Durum", durum_ops, index=durum_ops.index(satir["Durum"]) if satir["Durum"] in durum_ops else 0)
                        y_konu = st.text_input("Konu", value=str(satir["Konu"]))
                        y_filtre = st.text_input("Etkilenen Kod Filtresi", value=str(satir["Etkilenen Kod Filtresi"]))
                        dn1, dn2 = st.columns(2)
                        y_dn_min = dn1.text_input("DN Min", value=str(satir["DN Min"]))
                        y_dn_max = dn2.text_input("DN Max", value=str(satir["DN Max"]))
                        y_uyari = st.text_area("Kısa Uyarı Mesajı (Pop-up)", value=str(satir["Kısa Uyarı Mesajı (Pop-up)"]))
                        y_istisna = st.text_area("İstisna Koşulu ve Aksiyonu", value=str(satir["İstisna Koşulu ve Aksiyonu"]))

                        if st.form_submit_button("💾 Değişiklikleri Kaydet", type="primary"):
                            ok, msg = kural_guncelle(secilen_karar, {
                                "Konu": y_konu.strip(),
                                "Öncelik / Seviye": y_oncelik,
                                "Durum": y_durum,
                                "Etkilenen Kod Filtresi": y_filtre.strip().upper(),
                                "DN Min": int(y_dn_min) if y_dn_min.strip().isdigit() else "",
                                "DN Max": int(y_dn_max) if y_dn_max.strip().isdigit() else "",
                                "Kısa Uyarı Mesajı (Pop-up)": y_uyari.strip(),
                                "İstisna Koşulu ve Aksiyonu": y_istisna.strip(),
                            }, kullanici=kullanici_adi)
                            if ok:
                                st.success(msg)
                            else:
                                st.error(msg)

# ---------------------------------------------------------
# SEKME 7: MAİLDEN OTOMATİK DOLDURMA & YENİ KURAL EKLEME
# ---------------------------------------------------------
with tab7:
    if not is_admin:
        st.info("🔒 Yeni kural eklemek için sol menüden Admin şifresiyle giriş yapmalısınız.")
    else:
        st.subheader("📧 Mail / Mesaj Metninden Otomatik Kural Çıkar")
        if "mail_taslak" not in st.session_state:
            st.session_state["mail_taslak"] = {
                "filtre": "", "dn_min": "", "dn_max": "",
                "oncelik": "Uyarı", "konu": "", "uyari": "", "istisna": "",
            }

        mail_girdi = st.text_area("E-posta / Teams Metni", height=120, placeholder="Mail metnini buraya yapıştırın...")
        if st.button("✨ Metni Oku ve Formu Otomatik Doldur"):
            if mail_girdi.strip():
                st.session_state["mail_taslak"] = mail_metninden_kural_cikar(mail_girdi)
                st.success("Metin analiz edildi! Aşağıdaki formu kontrol edip kaydedebilirsiniz.")

        st.divider()
        taslak = st.session_state["mail_taslak"]
        otomatik_no = siradaki_karar_no()

        with st.form("yeni_kural_formu"):
            c1, c2, c3 = st.columns(3)
            karar_no = c1.text_input("Karar No * (Otomatik Önerilen)", value=otomatik_no)
            oncelik_list = ["Kesin Engel", "Uyarı", "Bilgi"]
            oncelik = c2.selectbox("Öncelik / Seviye *", oncelik_list, index=oncelik_list.index(taslak["oncelik"]) if taslak["oncelik"] in oncelik_list else 1)
            durum = c3.selectbox("Durum", ["Aktif", "Pasif"])

            konu = st.text_input("Konu *", value=taslak["konu"])
            filtre = st.text_input("Etkilenen Kod Filtresi *", value=taslak["filtre"])
            d1, d2 = st.columns(2)
            dn_min = d1.text_input("DN Min (opsiyonel)", value=taslak["dn_min"])
            dn_max = d2.text_input("DN Max (opsiyonel)", value=taslak["dn_max"])
            uyari = st.text_area("Kısa Uyarı Mesajı (Pop-up) *", value=taslak["uyari"])
            istisna = st.text_area("İstisna Koşulu ve Aksiyonu", value=taslak["istisna"])

            if st.form_submit_button("💾 Kuralı Excel'e Kaydet", type="primary"):
                if not (karar_no.strip() and konu.strip() and filtre.strip() and uyari.strip()):
                    st.error("Lütfen yıldızlı (*) zorunlu alanları doldurun.")
                else:
                    basarili, mesaj = yeni_kural_ekle({
                        "Karar No": karar_no.strip().upper(),
                        "Konu": konu.strip(),
                        "Öncelik / Seviye": oncelik,
                        "Durum": durum,
                        "Etkilenen Kod Filtresi": filtre.strip().upper(),
                        "DN Min": int(dn_min) if dn_min.strip().isdigit() else "",
                        "DN Max": int(dn_max) if dn_max.strip().isdigit() else "",
                        "Kısa Uyarı Mesajı (Pop-up)": uyari.strip(),
                        "İstisna Koşulu ve Aksiyonu": istisna.strip(),
                    }, kullanici=kullanici_adi)
                    if basarili:
                        st.success(mesaj)
                    else:
                        st.error(mesaj)

# ---------------------------------------------------------
# SEKME 8: DEĞİŞİKLİK GEÇMİŞİ (AUDIT LOG)
# ---------------------------------------------------------
with tab8:
    st.subheader("🕒 Değişiklik Geçmişi (Audit Log)")
    df_gecmis = gecmisi_yukle()
    if df_gecmis.empty:
        st.info("Henüz kaydedilmiş bir ekleme veya güncelleme hareketi bulunmuyor.")
    else:
        st.dataframe(df_gecmis, use_container_width=True, hide_index=True)

# ---------------------------------------------------------
# SEKME 9: SİSTEM SAĞLIĞI & ÇAKIŞMA RAPORU
# ---------------------------------------------------------
with tab9:
    st.subheader("🩺 Kural Kütüphanesi Sağlık & Çakışma Raporu")
    rapor = sistem_saglik_raporu()

    s1, s2, s3, s4 = st.columns(4)
    s1.metric("Toplam Kural", rapor["toplam"])
    s2.metric("Aktif Kural", rapor["aktif"])
    s3.metric("Pasif Kural", rapor["pasif"])
    s4.metric("Aynı Filtrede Çoklu Kural", len(rapor["cakisan_filtreler"]))

    if not rapor["bos_uyari"].empty:
        st.error(f"Uyarı mesajı boş bırakılmış **{len(rapor['bos_uyari'])}** aktif kural var:")
        st.dataframe(rapor["bos_uyari"][["Karar No", "Konu", "Etkilenen Kod Filtresi"]], use_container_width=True, hide_index=True)

    if not rapor["bos_filtre"].empty:
        st.error(f"Kod filtresi boş bırakılmış **{len(rapor['bos_filtre'])}** aktif kural var:")
        st.dataframe(rapor["bos_filtre"][["Karar No", "Konu"]], use_container_width=True, hide_index=True)

    if not rapor["engel_istisnasiz"].empty:
        st.warning(f"İstisna/aksiyon notu boş olan **{len(rapor['engel_istisnasiz'])}** Kesin Engel kuralı var:")
        st.dataframe(rapor["engel_istisnasiz"][["Karar No", "Konu", "Etkilenen Kod Filtresi"]], use_container_width=True, hide_index=True)

    if not rapor["cakisan_filtreler"].empty:
        st.info("Aynı filtreye tanımlı birden fazla aktif kural (olası çakışma kontrolü için):")
        st.dataframe(rapor["cakisan_filtreler"], use_container_width=True, hide_index=True)
    else:
        st.success("Çakışan veya tekrar eden filtre bulunmadı.")