import streamlit as st
from code_parser import parse_dikkan_code
from rule_engine import eslesen_kurallari_bul, filtreyle_kurallari_bul

st.set_page_config(
    page_title="Dikkan Ürün Kural Kütüphanesi",
    page_icon="⚙️",
    layout="wide",
)

st.title("⚙️ Dikkan Ürün Kural Kütüphanesi")
st.caption("24+1 karakterli mamul kodları veya % jokerli filtreler için CANIAS ERP ön kontrol paneli")

st.divider()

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
        st.subheader(f"Aktif Kurallar ve Uyarılar ({len(sonuclar)} adet)")
        if not sonuclar:
            st.success("Bu sorgu için tanımlı aktif bir engel veya uyarı kuralı bulunamadı.")
        else:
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