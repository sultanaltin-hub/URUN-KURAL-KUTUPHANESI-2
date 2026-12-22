import fnmatch
import re
from datetime import datetime
from pathlib import Path
import pandas as pd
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


def gecmisi_yukle() -> pd.DataFrame:
    """Varsa 'Gecmis' (Audit Log) sayfasını getirir."""
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Gecmis")
        return df.fillna("")
    except Exception:
        return pd.DataFrame(columns=["Tarih / Saat", "İşlem", "Karar No", "Kullanıcı", "Detay"])


def _gecmise_kaydet(islem: str, karar_no: str, kullanici: str, detay: str):
    """Yapılan ekleme/güncelleme işlemlerini 'Gecmis' sayfasına kaydeder."""
    try:
        df_gecmis = gecmisi_yukle()
        yeni_kayit = pd.DataFrame([{
            "Tarih / Saat": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "İşlem": islem,
            "Karar No": karar_no,
            "Kullanıcı": kullanici.strip() if kullanici.strip() else "Belirtilmedi",
            "Detay": detay,
        }])
        guncel = pd.concat([yeni_kayit, df_gecmis], ignore_index=True)
        with pd.ExcelWriter(EXCEL_YOLU, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            guncel.to_excel(writer, sheet_name="Gecmis", index=False)
    except Exception:
        pass


def siradaki_karar_no() -> str:
    """Mevcut yıl için bir sonraki otomatik Karar No'yu üretir (Örn: KRR-2026-016)."""
    yil = datetime.now().year
    df = tum_kurallari_yukle()
    en_buyuk = 0
    for kn in df["Karar No"].astype(str):
        m = re.search(rf"KRR-{yil}-(\d+)", kn.upper())
        if m:
            en_buyuk = max(en_buyuk, int(m.group(1)))
    return f"KRR-{yil}-{en_buyuk + 1:03d}"


def _excel_yaz(df: pd.DataFrame) -> tuple[bool, str]:
    try:
        with pd.ExcelWriter(EXCEL_YOLU, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name="Kural_Kutuphanesi", index=False)
        return True, "Başarıyla kaydedildi."
    except PermissionError:
        return False, "Excel dosyası şu an bilgisayarınızda açık! Lütfen Excel'i kapatıp tekrar deneyin."
    except Exception as e:
        return False, f"Kayıt sırasında hata oluştu: {e}"


def yeni_kural_ekle(yeni_satir: dict, kullanici: str = "") -> tuple[bool, str]:
    """Yeni bir kuralı Excel'e ekler ve geçmişe kaydeder."""
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
        satir_verisi = {col: yeni_satir.get(col, "") for col in df.columns}
        yeni_df = pd.concat([df, pd.DataFrame([satir_verisi])], ignore_index=True)
        ok, msg = _excel_yaz(yeni_df)
        if ok:
            _gecmise_kaydet(
                "Ekleme",
                str(satir_verisi.get("Karar No", "")),
                kullanici,
                f"Yeni kural eklendi: {satir_verisi.get('Konu', '')}",
            )
            return True, f"'{satir_verisi.get('Karar No', '')}' başarıyla Excel'e eklendi!"
        return False, msg
    except Exception as e:
        return False, f"Kayıt sırasında hata oluştu: {e}"


def kural_guncelle(karar_no: str, guncel_veriler: dict, kullanici: str = "") -> tuple[bool, str]:
    """Mevcut bir kuralı günceller ve değişikliği geçmişe kaydeder."""
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
        eslesen_indeksler = df.index[df["Karar No"].astype(str).str.strip() == karar_no.strip()].tolist()
        if not eslesen_indeksler:
            return False, f"'{karar_no}' numaralı kural Excel'de bulunamadı."

        idx = eslesen_indeksler[0]
        degisen_alanlar = []
        for col, val in guncel_veriler.items():
            if col in df.columns and str(df.at[idx, col]) != str(val):
                degisen_alanlar.append(col)
                df.at[idx, col] = val

        ok, msg = _excel_yaz(df)
        if ok:
            detay = f"Güncellenen alanlar: {', '.join(degisen_alanlar)}" if degisen_alanlar else "Değişiklik yapılmadı."
            _gecmise_kaydet("Güncelleme", karar_no, kullanici, detay)
            return True, f"'{karar_no}' başarıyla güncellendi!"
        return False, msg
    except Exception as e:
        return False, f"Güncelleme sırasında hata oluştu: {e}"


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
    parsed = parse_dikkan_code(mamul_kodu)
    if "hata" in parsed:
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
    return u_prefix.startswith(k_prefix) or k_prefix.startswith(u_prefix)


def filtreyle_kurallari_bul(filtre_sorgusu: str) -> list:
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


def toplu_kod_kontrol(kod_listesi: list[str]) -> pd.DataFrame:
    """Birden fazla mamul kodunu tek seferde tarayıp özet rapor DataFrame'i üretir."""
    satirlar = []
    for ham in kod_listesi:
        kod = str(ham).strip().upper()
        if not kod or kod == "NAN":
            continue

        if ("%" in kod) or ("*" in kod):
            eslesenler = filtreyle_kurallari_bul(kod)
        else:
            eslesenler = eslesen_kurallari_bul(kod)

        engeller = [s["karar_no"] for s in eslesenler if "engel" in str(s["oncelik"]).lower() or "kritik" in str(s["oncelik"]).lower()]
        uyarilar = [s["karar_no"] for s in eslesenler if "uyarı" in str(s["oncelik"]).lower() or "uyari" in str(s["oncelik"]).lower()]

        if engeller:
            durum = "⛔ Kesin Engel"
        elif uyarilar:
            durum = "⚠️ Uyarı Var"
        elif eslesenler:
            durum = "ℹ️ Bilgi Notu"
        else:
            durum = "✅ Temiz"

        satirlar.append({
            "Mamul Kodu / Filtre": kod,
            "Kontrol Durumu": durum,
            "Toplam Kural": len(eslesenler),
            "Karar Numaraları": ", ".join(str(s["karar_no"]) for s in eslesenler),
            "Özet Uyarılar": " | ".join(f"[{s['karar_no']}] {s['konu']}" for s in eslesenler),
        })
    return pd.DataFrame(satirlar)


def dogal_dil_ara(soru: str) -> list:
    temiz = soru.lower()
    durak = {"var", "mı", "mi", "mu", "mü", "nedir", "nasıl", "için", "ile", "ve", "bir", "olan", "ilgili", "kural", "kurallar", "dikkat", "edilecek", "şey", "bana", "söyle", "göster", "hakkında"}
    kelimeler = [k for k in re.findall(r"[a-zçğıöşü0-9%]+", temiz) if len(k) > 1 and k not in durak]

    dn_eslesme = re.search(r"dn\s*(\d{2,4})", temiz)
    sorulan_dn = int(dn_eslesme.group(1)) if dn_eslesme else None

    df = kurallari_yukle()
    sonuclar = []

    for _, satir in df.iterrows():
        metin = " ".join([
            str(satir["Karar No"]),
            str(satir["Konu"]),
            str(satir["Etkilenen Kod Filtresi"]),
            str(satir["Kısa Uyarı Mesajı (Pop-up)"]),
            str(satir["İstisna Koşulu ve Aksiyonu"]),
        ]).lower()

        puan = 0
        for k in kelimeler:
            if k in metin:
                puan += 3 if k in str(satir["Konu"]).lower() or k in str(satir["Etkilenen Kod Filtresi"]).lower() else 1

        if sorulan_dn is not None:
            dn_min = int(satir["DN Min"]) if str(satir["DN Min"]).strip().isdigit() else None
            dn_max = int(satir["DN Max"]) if str(satir["DN Max"]).strip().isdigit() else None
            dn_uygun = True
            if dn_min is not None and sorulan_dn < dn_min:
                dn_uygun = False
            if dn_max is not None and sorulan_dn > dn_max:
                dn_uygun = False
            puan += 2 if dn_uygun else -3

        if puan > 0:
            sonuc = _satirdan_sozluk(satir)
            sonuc["puan"] = puan
            sonuclar.append(sonuc)

    sonuclar.sort(key=lambda x: x["puan"], reverse=True)
    return sonuclar


def mail_metninden_kural_cikar(mail_metni: str) -> dict:
    metin = mail_metni.strip()
    alt = metin.lower()

    kodlar = re.findall(r"\bD[0-9A-Z%*]{4,25}\b", metin.upper())
    filtre = ", ".join(dict.fromkeys(kodlar)) if kodlar else "D%"

    dn_min, dn_max = "", ""
    aralik = re.search(r"dn\s*(\d{2,4})\s*[-–]\s*(\d{2,4})", alt)
    uzeri = re.search(r"dn\s*(\d{2,4})\s*(?:ve\s*)?(?:üzeri|ustu|üstü|\+)", alt)
    tek = re.search(r"dn\s*(\d{2,4})", alt)
    if aralik:
        dn_min, dn_max = aralik.group(1), aralik.group(2)
    elif uzeri:
        dn_min = uzeri.group(1)
    elif tek:
        dn_min, dn_max = tek.group(1), tek.group(1)

    if any(k in alt for k in ["kesinlikle", "yasak", "engel", "açılmayacak", "üretilmeyecek", "durdur"]):
        oncelik = "Kesin Engel"
    elif any(k in alt for k in ["bilgi", "not:", "hatırlatma", "bilginize"]):
        oncelik = "Bilgi"
    else:
        oncelik = "Uyarı"

    satirlar = [s.strip() for s in metin.splitlines() if s.strip()]
    konu = satirlar[0][:100] if satirlar else "E-postadan aktarılan kural"
    konu = re.sub(r"^(konu|subject)\s*:\s*", "", konu, flags=re.IGNORECASE)

    istisna = ""
    for s in satirlar:
        if any(k in s.lower() for k in ["istisna", "hariç", "ancak", "sadece", "eğer"]):
            istisna = s
            break

    uyari = " ".join(satirlar[1:]) if len(satirlar) > 1 else metin

    return {
        "filtre": filtre,
        "dn_min": dn_min,
        "dn_max": dn_max,
        "oncelik": oncelik,
        "konu": konu,
        "uyari": uyari[:400],
        "istisna": istisna,
    }