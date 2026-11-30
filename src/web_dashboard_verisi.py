"""GitHub Pages üzerindeki canlı web dashboard'ı için tek JSON veri paketini üretir.

Çıktılar:
  - docs/dashboard_data.json
  - docs/img/{06,07,12,14}*.png  (model ve SHAP grafikleri)

Çalıştırma:  python src/web_dashboard_verisi.py
"""
import json
import shutil
from datetime import datetime

import pandas as pd

import ayarlar as A


def main():
    risk = pd.read_csv(A.RISK_TABLOSU)
    shap_m = pd.read_csv(A.SHAP_MUSTERI_TABLOSU).set_index("customerID")
    metrikler = json.loads(A.MODEL_METRIKLERI.read_text(encoding="utf-8"))
    shap_ozet = json.loads(A.SHAP_OZETI.read_text(encoding="utf-8"))
    tekrar = json.loads(A.TEKRAR_OZETI.read_text(encoding="utf-8"))
    kesif = pd.read_csv(A.TABLO / "kesif_kayip_oranlari.csv", dtype={"grup": str})
    gruplar = pd.read_csv(A.TABLO / "grup_bazli_kontrol.csv", dtype={"grup": str})
    temiz = pd.read_csv(A.TEMIZ_VERI, usecols=[A.HEDEF])
    genel_kayip = float(temiz[A.HEDEF].eq("Yes").mean())

    shap_gruplar = ["Süre ve ücret", "Sözleşme", "Hizmet paketi", "Faturalandırma ve ödeme", "Demografik"]

    # Kompakt müşteri dizisi (web yükleme hızı için kısa anahtarlar)
    musteriler = []
    for _, r in risk.iterrows():
        cid = r["customerID"]
        srow = shap_m.loc[cid]
        musteriler.append({
            "id": cid,
            "p": round(float(r["churn_olasiligi"]), 5),
            "rg": r["risk_grubu"],
            "ri": r["risk_isaretleri"],
            "g": r["gender"],
            "sc": int(r["SeniorCitizen"]),
            "t": int(r["tenure"]),
            "c": r["Contract"],
            "mc": round(float(r["MonthlyCharges"]), 2),
            "is": r["InternetService"],
            "ts": r["TechSupport"],
            "tc0": bool(r["TotalCharges_dolduruldu"]),
            "ood": bool(r["egitim_araligi_disinda"]),
            "y": int(r["gercek_churn"]),
            "sh": [round(float(srow[g]), 3) for g in shap_gruplar],
        })

    paket = {
        "meta": {
            "veri_tarihi": datetime.fromtimestamp(A.HAM_VERI.stat().st_mtime).strftime("%d.%m.%Y"),
            "musteri_sayisi": len(musteriler),
            "degisken_sayisi": len(A.SAYISAL) + len(A.KATEGORIK),
            "genel_kayip_orani": round(genel_kayip, 5),
            "esik": round(float(metrikler["secilen_esik"]), 4),
            "para": A.PARA,
            "kanit_duzeyi": A.KANIT_DUZEYI,
            "ekip": A.RAPOR_HAZIRLAYAN,
            "shap_gruplar": shap_gruplar,
        },
        "ayarlar": {
            "ufuk_ay": A.UFUK_AY,
            "katki_marji": A.KATKI_MARJI,
            "butce": A.BUTCE,
            "destek_kapasitesi": A.DESTEK_KAPASITESI,
            "indirim_orani": A.INDIRIM_ORANI,
            "indirim_ay": A.INDIRIM_AY,
            "indirim_etki": A.INDIRIM_ETKI,
            "paket_alt_sinir": A.PAKET_ALT_SINIR,
            "paket_ucret_dususu": A.PAKET_UCRET_DUSUSU,
            "paket_gecis_maliyeti": A.PAKET_GECIS_MALIYETI,
            "paket_yuksek_ucret": A.PAKET_YUKSEK_UCRET,
            "paket_etki_yuksek": A.PAKET_ETKI_YUKSEK,
            "paket_etki_normal": A.PAKET_ETKI_NORMAL,
            "destek_maliyeti": A.DESTEK_MALIYETI,
            "destek_etki": A.DESTEK_ETKI,
        },
        "metrikler": metrikler,
        "tekrar": {
            "cikarilan_kayit": tekrar["cikarilan_kayit"],
            "kayit_oncesi": tekrar["kayit_oncesi"],
            "kayit_sonrasi": tekrar["kayit_sonrasi"],
        },
        "shap": {
            "grup_onemi": shap_ozet["grup_onemi"],
            "degisken_onemi": shap_ozet["degisken_onemi"],
            "bagimlilik": shap_ozet["bagimlilik"],
        },
        "kesif": kesif.to_dict(orient="records"),
        "gruplar": gruplar.to_dict(orient="records"),
        "musteriler": musteriler,
    }

    hedef = A.DOKUMAN / "dashboard_data.json"
    hedef.write_text(json.dumps(paket, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    img_dir = A.DOKUMAN / "img"
    img_dir.mkdir(parents=True, exist_ok=True)
    for dosya in (
        "06_roc_pr_egrileri.png",
        "07_kalibrasyon.png",
        "12_shap_grup_onemi.png",
        "14_shap_ornek_musteri.png",
    ):
        src = A.GRAFIK / dosya
        if src.exists():
            shutil.copy2(src, img_dir / dosya)

    print(f"Yazıldı: {hedef.relative_to(A.KOK)} ({hedef.stat().st_size / 1024:.1f} KB, {len(musteriler)} müşteri)")


if __name__ == "__main__":
    main()
