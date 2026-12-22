import io
import pandas as pd
import streamlit as st
from code_parser import parse_dikkan_code
from rule_engine import (
    eslesen_kurallari_bul,
    filtreyle_kurallari_bul,
    tum_kurallari_yukle,
    yeni_kural_ekle,
)

st.set_page_config(
    page_title="Dikkan Ürün Kural Kütüphanesi",
    page_icon="⚙️",
    layout="wide",
)

st.title("⚙️ Dikkan Ürün Kural Kütüphanesi")
st.caption("24+1 karakterli mamul kodları ve % jokerli filtreler için CANIAS ERP ön kontrol ve kurumsal hafıza paneli")


def excel_bytes(df: pd.DataFrame) -> bytes:
    """DataFrame'i indirilebilir Excel dosyasına çevirir."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Sonuclar")
    return buffer.getvalue()


tab1, tab2, tab3 = st.tabs(["🔍 Kural Sorgula", "📋 Tüm Kurallar", "➕ Yeni Kural Ekle"])

# ---------------------------------------------------------
# SEKME 1: KURAL SORGULA (Tam Kod veya % Filtreli Arama)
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
        filtre_modu = ("%" in girdi) or ("*" in girdi)

        if filtre_modu:
            st.info(f"🔎 **Filtreli Arama Modu:** `{girdi}` şablonu ile eşleşen aktif kurallar listeleniyor.")
            sonuclar = filtreyle_kurallari_bul(girdi)
        else:
            parsed = parse_dikkan_code(girdi)
            if "hata" in parsed:
                st.error(f"Kod çözümlenemedi: {parsed['hata']}")
                st.caption("İpucu: Tam kod yerine kısmi arama yapmak için `%` kullanabilirsiniz (Örn: `D0010%0100%`).")
                sonuclar = None
            else:
                st.subheader("Kod Özeti")
                m1, m2 = st.columns(2)
                m1.metric("Girilen Kod", parsed["ham_kod"])
                m2.metric(
                    "Çözümlenen DN",
                    f"DN {parsed['dn_deger']}" if parsed.get("dn_deger") is not None else "Belirtilmedi",
                )
                sonuclar = eslesen_kurallari_bul(girdi)

        if sonuclar is not None:
            baslik_col, indir_col = st.columns([3, 1])
            baslik_col.subheader(f"Aktif Kurallar ve Uyarılar ({len(sonuclar)} adet)")

            if sonuclar:
                sonuc_df = pd.DataFrame(sonuclar).rename(
                    columns={
                        "karar_no": "Karar No",
                        "oncelik": "Öncelik",
                        "konu": "Konu",
                        "filtre": "Etkilenen Filtre",
                        "uyari": "Uyarı Mesajı",
                        "istisna": "İstisna ve Aksiyon",
                    }
                )
                with indir_col:
                    st.download_button(
                        label="📥 Raporu Excel İndir",
                        data=excel_bytes(sonuc_df),
                        file_name=f"kural_raporu_{girdi.replace('%', '_').replace('*', '_')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

                for s in sonuclar:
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
            else:
                st.success("Bu sorgu için tanımlı aktif bir engel veya uyarı kuralı bulunamadı.")

# ---------------------------------------------------------
# SEKME 2: TÜM KURALLAR TABLOSU VE ARAMA
# ---------------------------------------------------------
with tab2:
    st.subheader("Tüm Kural Kütüphanesi Tablosu")
    df_tum = tum_kurallari_yukle()

    f1, f2, f3 = st.columns([2, 1, 1])
    arama = f1.text_input("Tabloda Ara (Karar No, Konu, Filtre veya Uyarı)", placeholder="Örn: buhar, AISI304, KRR-2026...")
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

    st.caption(f"Toplam **{len(df_filtreli)}** kayıt görüntüleniyor (Excel toplamı: {len(df_tum)}).")
    st.dataframe(df_filtreli, use_container_width=True, hide_index=True)

    st.download_button(
        label="📥 Görüntülenen Tabloyu Excel İndir",
        data=excel_bytes(df_filtreli),
        file_name="Dikkan_Kural_Kutuphanesi_Filtreli.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ---------------------------------------------------------
# SEKME 3: YENİ KURAL EKLEME FORMU
# ---------------------------------------------------------
with tab3:
    st.subheader("Yeni Mühendislik / ERP Kuralı Ekle")
    st.caption("Buradan eklediğiniz kural doğrudan `Dikkan_Urun_Kural_Kutuphanesi_CANIAS_Sablon.xlsx` dosyasına kaydedilir.")

    with st.form("yeni_kural_formu", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        karar_no = c1.text_input("Karar No *", placeholder="Örn: KRR-2026-015")
        oncelik = c2.selectbox("Öncelik / Seviye *", ["Kesin Engel", "Uyarı", "Bilgi"])
        durum = c3.selectbox("Durum", ["Aktif", "Pasif"])

        konu = st.text_input("Konu *", placeholder="Örn: Bronz küresel vanalarda gövde malzemesi kontrolü")
        filtre = st.text_input("Etkilenen Kod Filtresi *", placeholder="Örn: D0010% veya D0010%, D0020%")

        d1, d2 = st.columns(2)
        dn_min = d1.text_input("DN Min (opsiyonel)", placeholder="Örn: 15")
        dn_max = d2.text_input("DN Max (opsiyonel)", placeholder="Örn: 200")

        uyari = st.text_area("Kısa Uyarı Mesajı (Pop-up) *", placeholder="Kullanıcıya gösterilecek net uyarı mesajı...")
        istisna = st.text_area("İstisna Koşulu ve Aksiyonu", placeholder="Varsa istisna durumları ve yapılacak aksiyon...")

        kaydet_btn = st.form_submit_button("💾 Kuralı Excel'e Kaydet", type="primary")

        if kaydet_btn:
            if not (karar_no.strip() and konu.strip() and filtre.strip() and uyari.strip()):
                st.error("Lütfen yıldızlı (*) zorunlu alanları doldurun.")
            else:
                yeni_veri = {
                    "Karar No": karar_no.strip().upper(),
                    "Konu": konu.strip(),
                    "Öncelik / Seviye": oncelik,
                    "Durum": durum,
                    "Etkilenen Kod Filtresi": filtre.strip().upper(),
                    "DN Min": int(dn_min) if dn_min.strip().isdigit() else "",
                    "DN Max": int(dn_max) if dn_max.strip().isdigit() else "",
                    "Kısa Uyarı Mesajı (Pop-up)": uyari.strip(),
                    "İstisna Koşulu ve Aksiyonu": istisna.strip(),
                }
                basarili, mesaj = yeni_kural_ekle(yeni_veri)
                if basarili:
                    st.success(mesaj)
                else:
                    st.error(mesaj)