from fastapi import FastAPI, HTTPException
from pydantic import BaseModel
from code_parser import parse_dikkan_code
from rule_engine import eslesen_kurallari_bul, filtreyle_kurallari_bul, tum_kurallari_yukle

app = FastAPI(
    title="Dikkan Ürün Kural Kütüphanesi API",
    description="CANIAS ERP ve harici sistemler için 24+1 mamul kodu çözümleme ve kural kontrol servisi",
    version="1.0.0",
)


class KodKontrolIstegi(BaseModel):
    mamul_kodu: str


@app.get("/")
def saglik_kontrolu():
    """API'nin ayakta olduğunu doğrular."""
    return {"durum": "aktif", "servis": "Dikkan Urun Kural Kutuphanesi API"}


@app.post("/api/v1/kontrol")
def mamul_kodu_kontrol(istek: KodKontrolIstegi):
    """
    CANIAS ERP'den gönderilen tek bir mamul kodunu veya % filtreli sorguyu
    çözümler ve eşleşen aktif kuralları JSON olarak döndürür.
    """
    kod = istek.mamul_kodu.strip().upper()
    if not kod:
        raise HTTPException(status_code=400, detail="mamul_kodu alanı boş olamaz.")

    if ("%" in kod) or ("*" in kod):
        kurallar = filtreyle_kurallari_bul(kod)
        parsed = None
    else:
        parsed = parse_dikkan_code(kod)
        if "hata" in parsed:
            return {
                "mamul_kodu": kod,
                "gecerli": False,
                "hata": parsed["hata"],
                "engel_var_mi": False,
                "uyari_var_mi": False,
                "kurallar": [],
            }
        kurallar = eslesen_kurallari_bul(kod)

    engel_var = any(
        "engel" in str(k.get("oncelik", "")).lower() or "kritik" in str(k.get("oncelik", "")).lower()
        for k in kurallar
    )
    uyari_var = any(
        "uyarı" in str(k.get("oncelik", "")).lower() or "uyari" in str(k.get("oncelik", "")).lower()
        for k in kurallar
    )

    return {
        "mamul_kodu": kod,
        "gecerli": True,
        "engel_var_mi": engel_var,
        "uyari_var_mi": uyari_var,
        "toplam_kural": len(kurallar),
        "cozumleme": parsed,
        "kurallar": kurallar,
    }


@app.get("/api/v1/kurallar")
def aktif_kurallari_listele():
    """Tüm aktif kuralları JSON listesi olarak döndürür."""
    df = tum_kurallari_yukle()
    aktif = df[df["Durum"] == "Aktif"]
    return {"adet": len(aktif), "kurallar": aktif.to_dict(orient="records")}