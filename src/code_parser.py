import re

# Tablo 2: Standart Kod Alanı (1. Hane)
STANDART_SOZLUGU = {
    "D": "DIN Standardı",
    "J": "JIS Standardı",
    "P": "API Standardı",
    "B": "BS Standardı",
    "A": "ANSI Standardı",
    "V": "VG Standardı",
}

# Tablo 3: Figür Kod Alanı (2-5. Hane) - Sık kullanılan ve talimattaki örnekler
FIGUR_SOZLUGU = {
    "0010": "Buhar vana",
    "0011": "Buhar Vana İndikatörlü",
    "0012": "Körüklü Buhar Vana",
    "0013": "Ani Kapama Vana",
    "0014": "Self Closing Vana",
    "0015": "Dışşarj Vanası",
    "0016": "Seri 14 Sürgülü Vana",
    "0017": "Seri 15 Sürgülü Vana",
    "0018": "Seri 14 Sürgülü Vana İndikatörlü",
    "0019": "Seri 15 Sürgülü Vana İndikatörlü",
    "0020": "Seri 14 Sürgülü Vana Oringli",
    "0022": "Seri 14 Elastomer Sürgülü Vana",
    "0023": "Seri 14 Elastomer Sürgülü Vana",
    "0024": "Seri 14 Yükselen Milli Sürgülü Vana",
    "0025": "Seri 15 Yükselen Milli Sürgülü Vana",
    "0026": "Tek Küreli Vantuz",
    "0027": "Çift Küreli Vantuz",
    "0028": "Kelebek Vana Dişli Kutulu",
    "0029": "Tilting Çekvalf Karşı Ağırlıklı",
    "0030": "Demontaj",
    "0031": "Şamdıralı Vana",
    "0032": "Yangın Hidrantı",
    "0033": "Fırtına Vana",
    "0034": "Çalpara Çekvalf",
    "0035": "Toplu Çekvalf",
    "0036": "Y Tipi Pislik Tutucu",
    "0037": "T Tipi Pislik Tutucu",
    "0038": "Çamur Vana",
    "0039": "Ayak Vana",
    "0040": "Emme Filtresi",
    "0041": "Scupper",
    "0042": "Y Tipi Buhar Vana",
    "0043": "Y Tipi Buhar Çekvalf",
    "0044": "Buhar Çekvalf (Lift Tip)",
    "0050": "Buhar Vana (Bronz)",
    "0051": "Özel Tip Buhar Vana",
    "0052": "Kısa Tip Buhar Vana",
    "0053": "Ani Kapama Vana (Bronz)",
    "0067": "Seri 14 Sürgülü Vana (Bronz)",
    "0071": "Yangın Vana",
    "0073": "Çalpara Çekvalf (Bronz)",
    "0077": "Y Tipi Pislik Tutucu (Bronz)",
    "0079": "Çamur Vana (Bronz)",
    "0080": "Ayak Vana (Bronz)",
    "0089": "Küresel Vana Flanşlı İki Parçalı",
    "0099": "Dual Çekvalf",
    "0281": "Kelebek Vana Bare Shaft",
    "0286": "Çek Kelebek Vana",
    "0381": "Çamur Vana (Yeni Tasarım)",
    "0391": "Marine Tip Ayak Vanası",
    "0891": "Küresel Vana Dişli İki Parçalı",
    "0894": "Flanşlı Küresel Vana",
    "0896": "Dişli Küresel Vana",
    "0921": "Duo Çekvalf",
    "0991": "Dual Çekvalf Lug Tipi",
}

# Tablo 4: Ana Döküm Malzemesi (6. Hane)
DOKUM_SOZLUGU = {
    "1": "GG25 (Gri dökme demir)",
    "2": "GS-C25 (Çelik döküm)",
    "3": "GGG40.3 (Sfero döküm)",
    "4": "1.4308 (X5CrNi18-10 Paslanmaz)",
    "5": "RG5 (Kızıl bronz)",
    "6": "1.4408 (X5CrNiMo17-12-2 Paslanmaz)",
    "7": "RG7 (Fosfor bronz)",
    "0": "RG10 (Kalay bronz)",
    "W": "WCB / GS-C25 (Çelik döküm)",
    "A": "ALBR (Alüminyum bronz)",
    "C": "CuSn10 (Kalay bronz)",
    "E": "GGG50 (Sfero döküm)",
    "K": "GGG40 (Sfero döküm)",
    "L": "1.4409 (Paslanmaz çelik döküm)",
    "Y": "GGG70 (Sfero döküm)",
    "D": "1.4507 (Süper dubleks paslanmaz)",
    "T": "1.4571 (Paslanmaz çelik döküm)",
    "F": "CUNIFE (Bakır-Nikel-Demir)",
    "S": "BC (Bronz döküm)",
    "B": "BC6 (Alüminyum bronz)",
}

# Tablo 5: Trim Malzemesi (7. Hane)
TRIM_SOZLUGU = {
    "4": "AISI304", "5": "RG5", "6": "AISI316", "A": "ALBR", "0": "RG10",
    "7": "X20Cr13 / RG7", "C": "CuSn10", "L": "316L", "S": "STEEL / BC",
    "D": "1.4507", "T": "316Ti", "8": "Ms58", "E": "GGG50 / EPDM",
    "N": "NBR", "P": "POLYETHYLENE", "2": "GSC25", "K": "GGG40",
    "3": "GGG40.3", "B": "BC6", "F": "CUNIFE", "9": "SOM59",
}

# Tablo 6: Mil Malzemesi (8. Hane)
MIL_SOZLUGU = {
    "7": "X20Cr13", "9": "SOM59", "A": "AlBr", "6": "AISI316",
    "8": "Ms58", "C": "CuSn8", "4": "AISI304", "1": "AISI431",
    "L": "AISI316L", "D": "Duplex (1.4462/1.4507)", "T": "AISI316Ti",
    "M": "Monel", "E": "EPDM*", "P": "PTFE*",
}

# Tablo 7: Vana Tipi (10. Hane)
VANA_TIPI_SOZLUGU = {
    "D": "SDNR (Buhar Vana)",
    "S": "SDNR+yaylı (Buhar Vana) / TMG Spur dişli kutu (Sürgülü/Kelebek)",
    "T": "STOP (Buhar Vana)",
    "R": "Regüle (Buhar Vana) / TMG Miter+AUMA",
    "X": "Tip kategorisi boş",
    "B": "Üçgen somunlu (Çamur) / TMG Bevel dişli kutulu (Sürgülü/Kelebek)",
    "V": "TMG Bevel dişli kutulu + AUMA Aktüatör",
    "E": "AUMA aktüatörlü",
    "P": "TMG Spur dişli kutulu + AUMA Aktüatör",
    "M": "TMG Miter dişli kutulu",
    "Q": "Kulaklı (Çamur Vana)",
    "C": "Kaplinli (Yangın Vana)",
    "F": "Rakorlu (Yangın Vana)",
    "I": "İndikatörlü (Fırtına Vana)",
    "G": "Groove (Yangın Vana)",
    "L": "Kollu (Wafer Kelebek / Küresel)",
    "A": "Ayan dişli kutusu (ters kılavuzlu)",
}

# Tablo 8: Basınç / Flanş Standart Harfleri (11-13. Hane)
BASINC_HARF_SOZLUGU = {
    "P": "DIN", "A": "ANSI", "J": "JIS", "V": "VG", "S": "AS4087", "U": "Deliksiz", "X": "Belirtilmedi",
}

# Tablo 9: Sık kullanılan Basınç Kombinasyonları (11-16. Hane)
BASINC_KOMB_SOZLUGU = {
    "AAA001": "ANSI125/125/125", "AAA003": "ANSI150/150/150", "AAA004": "ANSI300/300/300",
    "AAA006": "ANSI600/600/600", "PAA084": "PN16/A150/A150", "PAA108": "PN25/A150/A150",
    "PPP181": "PN4/10/10", "PPP182": "PN6/6/6", "PPP183": "PN10/10/10",
    "PPP184": "PN16/16/16", "PPP185": "PN25/25/25", "PPP186": "PN40/40/40",
    "PPP063": "PN63/63/63", "JJJ001": "JIS10K/10K/10K", "JJJ004": "JIS16K/16K/16K",
    "JJJ005": "JIS20K/20K/20K", "JJJ007": "JIS5K/5K/5K",
}

# Tablo 11: Ek Dijit (25. Hane) ve API Monogram
EK_DIJIT_SOZLUGU = {
    "T": "Tedarik ürünü (al-sat)",
    "Y": "Yeni tasarım",
    "D": "Dikkan üretimi",
    "B": "Müşteri özel ürünü",
}

API_MONOGRAM_SOZLUGU = {
    "R": "Monogramsız – Replaceable Tip (Sökülebilir burç, Soudal Calofer 1500 Mastik)",
    "P": "Monogramsız – Pressed Tip (Çakma burç, Soudal Calofer 1500 Mastik)",
    "M": "Monogramlı Tip (Burçsuz, doğrudan gövdeye dolgu kaynak)",
}

API_TRIM_SOZLUGU = {
    "001": "Gövde: WCB/A105 | Trim: 8 | Sürgü: WCB/13Cr | Ring: A105/Stl | Mil: 13Cr",
    "002": "Gövde: CF3 | Trim: 12a | Mil: 304L",
    "003": "Gövde: LCB | Trim: 8b | Mil: 13Cr",
    "004": "Gövde: WC6 | Trim: 8C | Mil: 13Cr",
    "005": "Gövde: WCB | Trim: 5 | Mil: 13Cr",
    "006": "Gövde: WCB | Trim: 5b | Mil: 17-4 PH",
    "007": "Gövde: WCB | Trim: 12 | Mil: 316",
    "008": "Gövde: CF8M | Trim: 12 | Mil: 316",
    "013": "Gövde: WCB/A105 | Trim: 10 | Mil: AISI 316",
    "019": "Gövde: CF3M | Trim: 12 | Mil: 316L",
}


def parse_dikkan_code(mamul_kodu: str) -> dict:
    """
    Dikkan 24+1 karakterli CANIAS mamul kodunu (veya YP yedek parça kodunu)
    MAMUL-YEDEK PARÇA KODLAMA SİSTEMİ TALİMATI'na göre bloklarına ayırır.
    """
    if not mamul_kodu:
        return {"hata": "Lütfen bir mamul kodu girin."}

    kod = mamul_kodu.strip().upper()

    # 1. Yedek Parça veya Set Kodu Kontrolü (YP...)
    if kod.startswith("YP"):
        is_set = "SET" in kod
        return {
            "ham_kod": kod,
            "uzunluk": len(kod),
            "urun_grubu": "YP-SET" if is_set else "YP",
            "dn_deger": None,
            "parcalar": [
                {"Pozisyon": "1 - 2", "Blok": "YP", "Açıklama": "Yedek Parça / PROY Öneki"},
                {"Pozisyon": "3 - Sonu", "Blok": kod[2:], "Açıklama": "Yedek Parça Set Kodu" if is_set else "İlgili Ürün Ağacı Bileşen Kodu"},
            ],
        }

    # 2. Standart / API 24+1 Haneli Mamul Kodu Kontrolü
    if len(kod) < 20:
        return {"hata": f"Kod çok kısa ({len(kod)} karakter). Tam mamul kodu 24 karakter (opsiyonel 25. ek dijit) olmalıdır."}

    standart = kod[0]
    figur = kod[1:5]
    malzeme = kod[5:9]
    vana_tipi = kod[9]
    basinc = kod[10:16]
    dn_str = kod[16:20]
    ozel_kod = kod[20:24] if len(kod) >= 24 else kod[20:]
    ek_dijit = kod[24] if len(kod) >= 25 else ""

    dn_deger = int(dn_str) if dn_str.isdigit() else None
    is_api = (standart == "P")

    # Malzeme bloğunu çöz (API vs Standart)
    if is_api:
        trim_no = malzeme[:3]
        mono_kod = malzeme[3] if len(malzeme) == 4 else ""
        malzeme_aciklama = (
            f"API Trim {trim_no}: {API_TRIM_SOZLUGU.get(trim_no, 'API Trim Tanımları tablosunda')} | "
            f"Monogram ({mono_kod}): {API_MONOGRAM_SOZLUGU.get(mono_kod, 'Standart dışı')}"
        )
    else:
        govde = DOKUM_SOZLUGU.get(malzeme[0], f"Tanımsız ({malzeme[0]})")
        trim = TRIM_SOZLUGU.get(malzeme[1], f"Tanımsız ({malzeme[1]})")
        mil = MIL_SOZLUGU.get(malzeme[2], f"Tanımsız ({malzeme[2]})")
        ozel_uyg = malzeme[3] if len(malzeme) == 4 else "-"
        malzeme_aciklama = f"Gövde: {govde} | Trim: {trim} | Mil: {mil} | Özel Uygulama: {ozel_uyg}"

    # Basınç / Flanş bloğunu çöz
    if basinc in BASINC_KOMB_SOZLUGU:
        basinc_aciklama = BASINC_KOMB_SOZLUGU[basinc]
    else:
        b1 = BASINC_HARF_SOZLUGU.get(basinc[0], basinc[0])
        b2 = BASINC_HARF_SOZLUGU.get(basinc[1], basinc[1])
        b3 = BASINC_HARF_SOZLUGU.get(basinc[2], basinc[2])
        basinc_aciklama = f"Standartlar: {b1} / {b2} / {b3} | Kombinasyon: {basinc[3:]}"

    # Özel kod açıklaması
    if ozel_kod == "0000":
        ozel_aciklama = "Standart (Özel istek yok)"
    elif ozel_kod.startswith("P"):
        ozel_aciklama = "API Özel Kodu (DIKSPCODE ekranından kontrol edin)"
    else:
        ozel_aciklama = "Müşteri Özel Kodu (DIKSPCODE ekranından kontrol edin)"

    parcalar = [
        {"Pozisyon": "1", "Blok": standart, "Açıklama": STANDART_SOZLUGU.get(standart, "Tanımsız Standart")},
        {"Pozisyon": "2 - 5", "Blok": figur, "Açıklama": FIGUR_SOZLUGU.get(figur, "Diğer Figür (EK-1 Tablo 3)")},
        {"Pozisyon": "6 - 9", "Blok": malzeme, "Açıklama": malzeme_aciklama},
        {"Pozisyon": "10", "Blok": vana_tipi, "Açıklama": VANA_TIPI_SOZLUGU.get(vana_tipi, "Diğer / Özel Tahrik")},
        {"Pozisyon": "11 - 16", "Blok": basinc, "Açıklama": basinc_aciklama},
        {"Pozisyon": "17 - 20", "Blok": dn_str, "Açıklama": f"DN {dn_deger}" if dn_deger is not None else "Geçersiz DN"},
        {"Pozisyon": "21 - 24", "Blok": ozel_kod, "Açıklama": ozel_aciklama},
    ]

    if ek_dijit:
        parcalar.append({
            "Pozisyon": "25",
            "Blok": ek_dijit,
            "Açıklama": EK_DIJIT_SOZLUGU.get(ek_dijit, "Özel Ek Dijit"),
        })

    return {
        "ham_kod": kod,
        "uzunluk": len(kod),
        "urun_grubu": f"{standart}{figur}",
        "dn_deger": dn_deger,
        "parcalar": parcalar,
    }