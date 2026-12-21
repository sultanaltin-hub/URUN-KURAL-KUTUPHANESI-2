import fnmatch
import pandas as pd
from pathlib import Path
from code_parser import parse_dikkan_code

EXCEL_YOLU = Path(__file__).resolve().parent.parent / "data" / "Dikkan_Urun_Kural_Kutuphanesi_CANIAS_Sablon.xlsx"


def kurallari_yukle() -> pd.DataFrame:
    df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
    return df[df["Durum"] == "Aktif"].fillna("")


def eslesen_kurallari_bul(mamul_kodu: str) -> list:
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

        # DN aralığı kontrolü (varsa)
        dn_min = int(satir["DN Min"]) if str(satir["DN Min"]).strip().isdigit() else None
        dn_max = int(satir["DN Max"]) if str(satir["DN Max"]).strip().isdigit() else None

        if dn is not None:
            if dn_min is not None and dn < dn_min:
                continue
            if dn_max is not None and dn > dn_max:
                continue

        eslesenler.append({
            "karar_no": satir["Karar No"],
            "konu": satir["Konu"],
            "oncelik": satir["Öncelik / Seviye"],
            "uyari": satir["Kısa Uyarı Mesajı (Pop-up)"],
            "istisna": satir["İstisna Koşulu ve Aksiyonu"],
        })

    return eslesenler


if __name__ == "__main__":
    test_kodu = input("Test etmek istediğiniz mamul kodunu girin (Örn: D0010147XTPPP18400500000): ")
    sonuclar = eslesen_kurallari_bul(test_kodu)

    print(f"\n'{test_kodu}' için bulunan aktif kurallar ({len(sonuclar)} adet):\n" + "-" * 50)
    for s in sonuclar:
        print(f"[{s['karar_no']} - {s['oncelik']}] {s['konu']}")
        print(f"  Uyarı   : {s['uyari']}")
        print(f"  İstisna : {s['istisna']}\n")
        