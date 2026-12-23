import base64
import fnmatch
import json
import re
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path
import pandas as pd
from code_parser import parse_dikkan_code

try:
    import streamlit as st
except ImportError:
    st = None

EXCEL_YOLU = Path(__file__).resolve().parent.parent / "data" / "Dikkan_Urun_Kural_Kutuphanesi_CANIAS_Sablon.xlsx"

VARSAYILAN_SOZLUK = [
    {"Pozisyon": "1 - 5", "Blok Adı": "Ürün Grubu", "Kod Değeri": "D0010", "Açıklama": "Buhar Vanası (Genel Seri)", "Not": "Ana ürün ailesini tanımlar"},
    {"Pozisyon": "1 - 5", "Blok Adı": "Ürün Grubu", "Kod Değeri": "D0020", "Açıklama": "Küresel Vana", "Not": "Bronz / Çelik küresel seri"},
    {"Pozisyon": "1 - 5", "Blok Adı": "Ürün Grubu", "Kod Değeri": "D0030", "Açıklama": "Sürgülü (Gate) Vana", "Not": "API 600 / EN 1171"},
    {"Pozisyon": "6 - 8", "Blok Adı": "Tasarım / Alt Seri", "Kod Değeri": "147", "Açıklama": "Gövde / Tip Alt Kodu", "Not": "Teknik resme göre belirlenir"},
    {"Pozisyon": "9 - 13", "Blok Adı": "Malzeme / Trim", "Kod Değeri": "XTPPP", "Açıklama": "Malzeme & Sızdırmazlık Kombinasyonu", "Not": "AISI, PTFE, Bronz vb."},
    {"Pozisyon": "14 - 16", "Blok Adı": "Bağlantı / Basınç", "Kod Değeri": "184", "Açıklama": "Flanş / PN / Class Bilgisi", "Not": "Bağlantı standardı"},
    {"Pozisyon": "17 - 20", "Blok Adı": "Nominal Çap (DN)", "Kod Değeri": "0100", "Açıklama": "DN 100", "Not": "4 hane olarak sıfırla doldurulur"},
    {"Pozisyon": "21 - 25", "Blok Adı": "Özel Varyasyon", "Kod Değeri": "0000", "Açıklama": "Standart Üretim", "Not": "Aktüatör/özel talep varsa değişir"},
]


def _github_ayarlarini_al() -> tuple[str | None, str | None, str | None]:
    if st is None:
        return None, None, None
    try:
        token = st.secrets.get("GITHUB_TOKEN")
        repo = st.secrets.get("GITHUB_REPO")
        file_path = st.secrets.get("GITHUB_FILE_PATH", "data/Dikkan_Urun_Kural_Kutuphanesi_CANIAS_Sablon.xlsx")
        return token, repo, file_path
    except Exception:
        return None, None, None


def _githuba_excel_gonder(commit_mesaji: str) -> tuple[bool, str]:
    token, repo, file_path = _github_ayarlarini_al()
    if not (token and repo and file_path):
        return False, "Yerel Excel kaydedildi (GitHub Secrets tanımlı olmadığı için sadece yerel/oturum bazlı güncel)."

    api_url = f"https://api.github.com/repos/{repo}/contents/{file_path}"
    headers = {
        "Authorization": f"token {token}",
        "Accept": "application/vnd.github+json",
        "User-Agent": "Dikkan-Kural-Kutuphanesi",
    }

    try:
        req_get = urllib.request.Request(api_url, headers=headers, method="GET")
        with urllib.request.urlopen(req_get, timeout=15) as resp:
            mevcut = json.loads(resp.read().decode("utf-8"))
            sha = mevcut.get("sha")

        icerik_bytes = EXCEL_YOLU.read_bytes()
        icerik_b64 = base64.b64encode(icerik_bytes).decode("utf-8")
        payload = json.dumps({
            "message": commit_mesaji,
            "content": icerik_b64,
            "sha": sha,
        }).encode("utf-8")

        req_put = urllib.request.Request(api_url, data=payload, headers={**headers, "Content-Type": "application/json"}, method="PUT")
        with urllib.request.urlopen(req_put, timeout=20) as resp:
            if resp.status in (200, 201):
                return True, "GitHub reposundaki asıl Excel dosyasına da kalıcı olarak kaydedildi!"
            return False, f"GitHub yanıt kodu: {resp.status}"
    except urllib.error.HTTPError as e:
        return False, f"GitHub'a yazılırken HTTP hatası ({e.code}): Token yetkisini veya repo adını kontrol edin."
    except Exception as e:
        return False, f"GitHub senkronizasyon hatası: {e}"


def kod_sozlugu_yukle() -> pd.DataFrame:
    """Excel'deki 'Kod_Sozlugu' sayfasını yükler; yoksa varsayılan sözlüğü döndürür."""
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Kod_Sozlugu")
        return df.fillna("")
    except Exception:
        return pd.DataFrame(VARSAYILAN_SOZLUK)


def kod_sozlugu_ekle(yeni_kayit: dict, kullanici: str = "") -> tuple[bool, str]:
    """'Kod_Sozlugu' sayfasına yeni kod kuralı ekler, geçmişe işler ve GitHub'a gönderir."""
    try:
        df = kod_sozlugu_yukle()
        yeni_df = pd.concat([df, pd.DataFrame([yeni_kayit])], ignore_index=True)
        with pd.ExcelWriter(EXCEL_YOLU, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            yeni_df.to_excel(writer, sheet_name="Kod_Sozlugu", index=False)

        _gecmise_kaydet(
            "Sözlük Ekleme",
            str(yeni_kayit.get("Kod Değeri", "")),
            kullanici,
            f"{yeni_kayit.get('Blok Adı', '')}: {yeni_kayit.get('Açıklama', '')}",
        )
        gh_ok, gh_msg = _githuba_excel_gonder(f"Kod sozlugu guncellendi: {yeni_kayit.get('Kod Değeri', '')}")
        if gh_ok:
            return True, f"Yeni kod kuralı Excel'e eklendi ve {gh_msg}"
        return True, f"Yeni kod kuralı Excel'e eklendi! ({gh_msg})"
    except PermissionError:
        return False, "Excel dosyası şu an bilgisayarınızda açık! Lütfen kapatıp tekrar deneyin."
    except Exception as e:
        return False, f"Sözlük kaydı sırasında hata: {e}"


def tum_kurallari_yukle() -> pd.DataFrame:
    df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
    return df.fillna("")


def kurallari_yukle() -> pd.DataFrame:
    df = tum_kurallari_yukle()
    return df[df["Durum"] == "Aktif"]


def gecmisi_yukle() -> pd.DataFrame:
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Gecmis")
        return df.fillna("")
    except Exception:
        return pd.DataFrame(columns=["Tarih / Saat", "İşlem", "Karar No", "Kullanıcı", "Detay"])


def _gecmise_kaydet(islem: str, karar_no: str, kullanici: str, detay: str):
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
    try:
        df = pd.read_excel(EXCEL_YOLU, sheet_name="Kural_Kutuphanesi")
        satir_verisi = {col: yeni_satir.get(col, "") for col in df.columns}
        yeni_df = pd.concat([df, pd.DataFrame([satir_verisi])], ignore_index=True)
        ok, msg = _excel_yaz(yeni_df)
        if not ok:
            return False, msg

        karar_no = str(satir_verisi.get("Karar No", ""))
        _gecmise_kaydet("Ekleme", karar_no, kullanici, f"Yeni kural eklendi: {satir_verisi.get('Konu', '')}")
        gh_ok, gh_msg = _githuba_excel_gonder(f"Kural eklendi: {karar_no} ({kullanici or 'Streamlit UI'})")
        if gh_ok:
            return True, f"'{karar_no}' eklendi ve {gh_msg}"
        return True, f"'{karar_no}' Excel'e eklendi! ({gh_msg})"
    except Exception as e:
        return False, f"Kayıt sırasında hata oluştu: {e}"


def kural_guncelle(karar_no: str, guncel_veriler: dict, kullanici: str = "") -> tuple[bool, str]:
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
        if not ok:
            return False, msg

        detay = f"Güncellenen alanlar: {', '.join(degisen_alanlar)}" if degisen_alanlar else "Değişiklik yapılmadı."
        _gecmise_kaydet("Güncelleme", karar_no, kullanici, detay)
        gh_ok, gh_msg = _githuba_excel_gonder(f"Kural guncellendi: {karar_no} ({kullanici or 'Streamlit UI'})")
        if gh_ok:
            return True, f"'{karar_no}' güncellendi ve {gh_msg}"
        return True, f"'{karar_no}' Excel'de güncellendi! ({gh_msg})"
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
    satirlar = []
    for ham in kod_listesi:
        kod = str(ham).strip().upper()
        if not kod or kod == "NAN":
            continue

        eslesenler = filtreyle_kurallari_bul(kod) if ("%" in kod or "*" in kod) else eslesen_kurallari_bul(kod)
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


def sistem_saglik_raporu() -> dict:
    """Aktif kurallardaki eksiklikleri ve olası çakışmaları denetler."""
    df = tum_kurallari_yukle()
    aktif = df[df["Durum"] == "Aktif"].copy()

    bos_uyari = aktif[aktif["Kısa Uyarı Mesajı (Pop-up)"].astype(str).str.strip() == ""]
    bos_filtre = aktif[aktif["Etkilenen Kod Filtresi"].astype(str).str.strip() == ""]
    engel_istisnasiz = aktif[
        aktif["Öncelik / Seviye"].astype(str).str.lower().str.contains("engel|kritik")
        & (aktif["İstisna Koşulu ve Aksiyonu"].astype(str).str.strip() == "")
    ]

    tekrar_filtreler = (
        aktif.groupby(aktif["Etkilenen Kod Filtresi"].astype(str).str.strip().str.upper())
        .size()
    )
    cakisan_filtreler = tekrar_filtreler[tekrar_filtreler > 1].reset_index()
    cakisan_filtreler.columns = ["Filtre", "Kural Sayısı"]

    return {
        "toplam": len(df),
        "aktif": len(aktif),
        "pasif": len(df) - len(aktif),
        "bos_uyari": bos_uyari,
        "bos_filtre": bos_filtre,
        "engel_istisnasiz": engel_istisnasiz,
        "cakisan_filtreler": cakisan_filtreler,
    }