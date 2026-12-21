def parse_dikkan_code(code: str) -> dict:
    code = code.strip().upper()
    if len(code) < 24:
        return {"hata": f"Kod en az 24 karakter olmalıdır (Girilen: {len(code)})"}

    return {
        "ham_kod": code,
        "standart": code[0],
        "figur": code[1:5],
        "malzeme": code[5:9],
        "vana_tipi": code[9],
        "basinc_flans": code[10:16],
        "dn_kod": code[16:20],
        "dn_deger": int(code[16:20]) if code[16:20].isdigit() else None,
        "ozel_kod": code[20:24],
        "ek_dijit": code[24] if len(code) >= 25 else None,
    }


if __name__ == "__main__":
    ornek_kod = "D0010147XTPPP18401000310Y"
    print("Çözümlenen Kod:", parse_dikkan_code(ornek_kod))
    