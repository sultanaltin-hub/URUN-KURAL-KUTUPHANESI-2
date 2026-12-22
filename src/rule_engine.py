import fnmatch
import re
import pandas as pd
from pathlib import Path
from code_parser import parse_dikkan_code

EXCEL_YOLU = Path(__file__).resolve().parent.parent / "data" / "Dikkan_Urun_Kural_Kutuphanesi_CANIAS_Sablon.xlsx"


def tum_kurallari_yukle() -> pd.DataFrame:
    """Aktif/Pasif ayırt etmeden tüm Excel tablosunu getirir."""
    df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
    return df.fillna("")


def kurallari_yukle() -> pd.DataFrame:
    """Sadece 'Aktif' durumdaki kuralları getirir."""
    df = tum_kurallari_yukle()
    return df[df["Durum"] == "Aktif"]


def yeni_kural_ekle(yeni_satir: dict) -> tuple[bool, str]:
    """Yeni bir kuralı Excel dosyasının sonuna ekler ve kaydeder."""
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
        # Sadece Excel'de var olan sütunlara göre eşleştir (hata riskini sıfırlar)
        satir_verisi = {col: yeni_satir.get(col, "") for col in df.columns}
        yeni_df = pd.concat([df, pd.DataFrame([satir_verisi])], ignore_index=True)

        with pd.ExcelWriter(EXCEL_YOLU, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            yeni_df.to_excel(writer, sheet_name="Kural_Kutuphanesi", index=False)

        return True, f"'{satir_verisi.get('Karar No', '')}' başarıyla Excel'e kaydedildi!"
    except PermissionError:
        return False, "Excel dosyası şu an bilgisayarınızda açık! Lütfen Excel'i kapatıp tekrar deneyin."
    except Exception as e:
        return False, f"Kayıt sırasında hata oluştu: {e}"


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
    u = kullanici_filtresi.strip().upper().replace("%", "*")
    k = kural_filtresi.strip().upper().replace("%", "*")

    if fnmatch.fnmatch(u, k) or fnmatch.fnmatch(k, u):
        return True

    u_prefix = u.split("*")[0]
    k_prefix = k.split("*")[0]
    if not (u_prefix.startswith(k_prefix) or k_prefix.startswith(u_prefix)):
        return False

    return True


def filtreyle_kurallari_bul(filtre_sorgusu: str) -> list:
    """% veya * içeren filtrelerle (örn: D0010%0100%) eşleşen kuralları bulur."""
    sorgu = filtre_sorgusu.strip().upper()
    df = kurallari_yukle()
    eslesenler = []

    dn_adaylari = [int(m) for m in re.findall(r"(?<!\d)0*(\d{2,4})(?!\d)", sorgu.replace("%", " ").replace("*", " "))]
    dn_tahmin = dn_adaylari[-1] if dn_adaylari else None

    for _, satir in df.iterrows():
        filtre_metni = str(satir["Etkilenen Kod Filtresi"])
        filtreler = [f.strip().upper() for f in filtre_metni.split(",") if f.strip()]

        if not any(_joker_eslesiyor_mu(sorgu, f) for f in filtreler):
            continue

        if dn_tahmin is not None:
            dn_min = int(satir["DN Min"]) if str(satir["DN Min"]).strip().isdigit() else None
            dn_max = int(satir["DN Max"]) if str(satir["DN Max"]).strip().isdigit() else None
            if dn_min is not None and dn_tahmin < dn_min:
                continue
            if dn_max is not None and dn_tahmin > dn_max:
                continue

        eslesenler.append(_satirdan_sozluk(satir))

    return eslesenler