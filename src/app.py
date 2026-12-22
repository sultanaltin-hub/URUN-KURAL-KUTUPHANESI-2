import io
import pandas as pd
import streamlit as st
from code_parser import parse_dikkan_code
from rule_engine import (
    dogal_dil_ara,
    eslesen_kurallari_bul,
    filtreyle_kurallari_bul,
    gecmisi_yukle,
    kural_guncelle,
    mail_metninden_kural_cikar,
    siradaki_karar_no,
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
    st.markdown("**Hızlı Filtre Örnekleri:**")
    st.code("D0010147XTPPP18401000000", language=None)
    st.code("D0010%0100%", language=None)
    st.code("D0010%", language=None)

# ---------------------------------------------------------
# ÜST DASHBOARD & KPI ÖZET KARTLARI
# ---------------------------------------------------------
df_ozet = tum_kurallari_yukle()
aktif_df = df_ozet[df_ozet["Durum"] == "Aktif"]
engel_sayisi = aktif_df["Öncelik / Seviye"].astype(str).str.lower().str.contains("engel|kritik").sum()
uyari_sayisi = aktif_df["Öncelik / Seviye"].astype(str).str.lower().str.contains("uyarı|uyari").sum()
bilgi_sayisi = len(aktif_df) - engel_sayisi - uyari_sayisi

st.title("⚙️ Dikkan Ürün Kural Kütüphanesi")
st.caption("CANIAS ERP 24+1 kod kontrolü, toplu Excel tarama, akıllı asistan ve revizyon takip merkezi")

k1, k2, k3, k4 = st.columns(4)
k1.metric("Toplam Aktif Kural", len(aktif_df))
k2.metric("⛔ Kesin Engel", int(engel_sayisi))
k3.metric("⚠️ Uyarı", int(uyari_sayisi))
k4.metric("ℹ️ Bilgi Notu", int(bilgi_sayisi))

with st.expander("📊 Kural Dağılım Grafiği (Özet)", expanded=False):
    oncelik_dagilim = aktif_df["Öncelik / Seviye"].value_counts()
    st.bar_chart(oncelik_dagilim)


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


tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "🔍 Kural Sorgula",
    "📦 Toplu Excel Kontrolü",
    "💬 Akıllı Asistan",
    "📋 Tüm Kurallar & Düzenle",
    "➕ Yeni Kural / Mailden Oku",
    "🕒 Değişiklik Geçmişi",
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
# SEKME 2: TOPLU EXCEL KONTROLÜ
# ---------------------------------------------------------
with tab2:
    st.subheader("📦 Toplu Mamul Kodu Kontrolü")
    st.caption("İçinde mamul kodları veya % filtreleri olan bir Excel yükleyin ya da kodları satır satır yapıştırın.")

    yuklenen = st.file_uploader("Excel dosyası yükle (.xlsx)", type=["xlsx"])
    manuel_liste = st.text_area(
        "veya kodları alt alta yapıştırın:",
        placeholder="D0010147XTPPP18401000000\nD0010%0100%",
        height=110,
    )

    if st.button("🚀 Toplu Kontrolü Başlat", type="primary"):
        kodlar = []
        if yuklenen is not None:
            df_in = pd.read_excel(yuklenen)
            ilk_sutun = df_in.columns[0]
            kodlar.extend(df_in[ilk_sutun].dropna().astype(str).tolist())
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
# SEKME 3: AKILLI ASİSTAN
# ---------------------------------------------------------
with tab3:
    st.subheader("💬 Akıllı Kural Asistanı")
    st.caption("Mamul kodunu bilmeden doğal dille soru sorabilirsiniz. Örn: *'DN100 buhar vanada dikkat edilecek bir şey var mı?'*")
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
# SEKME 4: TÜM KURALLAR & DÜZENLE
# ---------------------------------------------------------
with tab4:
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
                            st.success(msg + " Sayfayı yenilediğinizde güncel halini görürsünüz.")
                        else:
                            st.error(msg)

# ---------------------------------------------------------
# SEKME 5: MAİLDEN OTOMATİK DOLDURMA & YENİ KURAL EKLEME
# ---------------------------------------------------------
with tab5:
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
# SEKME 6: DEĞİŞİKLİK GEÇMİŞİ (AUDIT LOG)
# ---------------------------------------------------------
with tab6:
    st.subheader("🕒 Değişiklik Geçmişi (Audit Log)")
    df_gecmis = gecmisi_yukle()
    if df_gecmis.empty:
        st.info("Henüz kaydedilmiş bir ekleme veya güncelleme hareketi bulunmuyor.")
    else:
        st.dataframe(df_gecmis, use_container_width=True, hide_index=True)