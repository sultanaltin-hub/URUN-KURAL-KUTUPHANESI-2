import fnmatch
import re
import pandas as pd
from pathlib import Path
from code_parser import parse_dikkan_code

EXCEL_YOLU = Path(__file__).resolve().parent.parent / "data" / "Dikkan_Urun_Kural_Kutuphanesi_CANIAS_Sablon.xlsx"


def kurallari_yukle() -> pd.DataFrame:
    df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
    return df[df["Durum"] == "Aktif"].fillna("")


def _satirdan_sozluk(satir) -> dict:
    return {
        "karar_no": satir["Karar No"],
        "konu": satir["Konu"],
        "oncelik": satir["Öncelik / Seviye"],
        "uyari": satir["Kısa Uyarı Mesajı (Pop-up)"],
        "istisna": satir["İstisna Koşulu ve Aksiyonu"],
        "filtre": str(satir["Etkilenen Kod Filtresi"]),
    }


def eslesen_kurallari_bul(mamul_kodu: str) -> list:
    """Tam mamul kodu (24+1 hane) için kuralları bulur."""
    parsed = parse_dikkan_code(mamul_kodu)
    if "hata" in parsed:
        print("Hata:", parsed["hata"])
        return []

    df = kurallari_yukle()
    eslesenler = []
    kod = parsed["ham_kod"]
    dn = parsed["dn_deger"]

    for _, satir in df.iterrows():
        filtre_metni = str(satir["Etkilenen Kod Filtresi"])
        filtreler = [f.strip().upper().replace("%", "*") for f in filtre_metni.split(",") if f.strip()]

        if not any(fnmatch.fnmatch(kod, f) for f in filtreler):
            continue

        dn_min = int(satir["DN Min"]) if str(satir["DN Min"]).strip().isdigit() else None
        dn_max = int(satir["DN Max"]) if str(satir["DN Max"]).strip().isdigit() else None

        if dn is not None:
            if dn_min is not None and dn < dn_min:
                continue
            if dn_max is not None and dn > dn_max:
                continue

        eslesenler.append(_satirdan_sozluk(satir))

    return eslesenler


def _joker_eslesiyor_mu(kullanici_filtresi: str, kural_filtresi: str) -> bool:
    """
    Örn: kullanıcı 'D0010%0100%' yazdığında, kuraldaki 'D0010%' veya 'D%'
    gibi jokerli filtrelerle kesişip kesişmediğini kontrol eder.
    """
    u = kullanici_filtresi.strip().upper().replace("%", "*")
    k = kural_filtresi.strip().upper().replace("%", "*")

    # 1. Doğrudan fnmatch kontrolü
    if fnmatch.fnmatch(u, k) or fnmatch.fnmatch(k, u):
        return True

    # 2. Başlangıç (prefix) kesişimi: sabit ön ekler birbiriyle uyumlu mu?
    u_prefix = u.split("*")[0]
    k_prefix = k.split("*")[0]
    if not (u_prefix.startswith(k_prefix) or k_prefix.startswith(u_prefix)):
        return False

    # 3. Kuraldaki diğer sabit parçaların (varsa) kullanıcı filtresinde geçip geçmediği
    u_parcalar = [p for p in u.split("*") if p]
    k_parcalar = [p for p in k.split("*") if p]
    return True


def filtreyle_kurallari_bul(filtre_sorgusu: str) -> list:
    """% veya * içeren filtrelerle (örn: D0010%0100%) eşleşen kuralları bulur."""
    sorgu = filtre_sorgusu.strip().upper()
    df = kurallari_yukle()
    eslesenler = []

    # Sorgunun içinden olası DN değeri yakalama (örn: %0100% -> 100)
    dn_adaylari = [int(m) for m in re.findall(r"(?<!\d)0*(\d{2,4})(?!\d)", sorgu.replace("%", " ").replace("*", " "))]
    dn_tahmin = dn_adaylari[-1] if dn_adaylari else None

    for _, satir in df.iterrows():
        filtre_metni = str(satir["Etkilenen Kod Filtresi"])
        filtreler = [f.strip().upper() for f in filtre_metni.split(",") if f.strip()]

        if not any(_joker_eslesiyor_mu(sorgu, f) for f in filtreler):
            continue

        # Eğer sorgudan net bir DN yakalandıysa DN aralığını da filtrele
        if dn_tahmin is not None:
            dn_min = int(satir["DN Min"]) if str(satir["DN Min"]).strip().isdigit() else None
            dn_max = int(satir["DN Max"]) if str(satir["DN Max"]).strip().isdigit() else None
            if dn_min is not None and dn_tahmin < dn_min:
                continue
            if dn_max is not None and dn_tahmin > dn_max:
                continue

        eslesenler.append(_satirdan_sozluk(satir))

    return eslesenler