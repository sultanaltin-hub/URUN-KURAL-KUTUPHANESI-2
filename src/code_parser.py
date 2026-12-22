import re


# İleride Dikkan'ın gerçek kod sözlüğüne göre kolayca genişletilebilir
URUN_TIPI_SOZLUGU = {
    "D0010": "Buhar Vanası (Genel Seri)",
    "D0020": "Küresel Vana",
    "D0030": "Sürgülü (Gate) Vana",
    "D0040": "Çekvalf",
    "D0050": "Pislik Tutucu / Filtre",
}


def parse_dikkan_code(mamul_kodu: str) -> dict:
    """
    24+1 karakterli Dikkan CANIAS mamul kodunu parçalarına ayırır.
    Örnek: D0010147XTPPP18401000000
    """
    if not mamul_kodu:
        return {"hata": "Lütfen bir mamul kodu girin."}

    kod = mamul_kodu.strip().upper()
    if len(kod) < 20:
        return {"hata": f"Kod çok kısa ({len(kod)} karakter). Tam mamul kodu genellikle 24-25 karakter olmalıdır."}

    # DN değerini kodun sonundaki 4 haneli çap bloğundan veya standart pozisyondan yakala
    dn_deger = None
    # Örn: D0010147XTPPP18401000000 -> 16-20. karakterler arası (0100 -> DN 100)
    if len(kod) >= 20 and kod[16:20].isdigit():
        dn_aday = int(kod[16:20])
        if 10 <= dn_aday <= 2000:
            dn_deger = dn_aday

    # Yedek DN yakalama (eğer pozisyon kaymışsa)
    if dn_deger is None:
        eslesmeler = re.findall(r"0(\d{3})", kod[12:])
        if eslesmeler:
            dn_deger = int(eslesmeler[0])

    # Kod bloklarını parçala (Kod Röntgeni tablosu için)
    urun_grubu = kod[0:5] if len(kod) >= 5 else kod
    parcalar = [
        {
            "Pozisyon": "1 - 5",
            "Blok": urun_grubu,
            "Açıklama": URUN_TIPI_SOZLUGU.get(urun_grubu, "Ürün Grubu / Ana Seri Kodu"),
        },
        {
            "Pozisyon": "6 - 8",
            "Blok": kod[5:8] if len(kod) >= 8 else "-",
            "Açıklama": "Tasarım / Gövde / Alt Seri Kodu",
        },
        {
            "Pozisyon": "9 - 13",
            "Blok": kod[8:13] if len(kod) >= 13 else "-",
            "Açıklama": "Malzeme / Trim / Sızdırmazlık Kodu",
        },
        {
            "Pozisyon": "14 - 16",
            "Blok": kod[13:16] if len(kod) >= 16 else "-",
            "Açıklama": "Bağlantı / Basınç Sınıfı (PN/Class)",
        },
        {
            "Pozisyon": "17 - 20",
            "Blok": kod[16:20] if len(kod) >= 20 else "-",
            "Açıklama": f"Nominal Çap — DN {dn_deger}" if dn_deger is not None else "Nominal Çap (DN)",
        },
        {
            "Pozisyon": "21 - Sonu",
            "Blok": kod[20:] if len(kod) > 20 else "-",
            "Açıklama": "Özel Varyasyon / Kumanda / Ek Özellik",
        },
    ]

    return {
        "ham_kod": kod,
        "uzunluk": len(kod),
        "urun_grubu": urun_grubu,
        "dn_deger": dn_deger,
        "parcalar": parcalar,
    }