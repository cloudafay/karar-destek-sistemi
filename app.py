"""Aşama 10: Yönetici Karar Destek Ekranı (Executive Dashboard).

Yönetici için tasarlanmış dört sekmeli karar destek arayüzü:
  1. Yönetici özeti ve karar   : öneri, net fayda, bütçe dağılımı, A/B/C karşılaştırması,
                                 bütçe getiri eğrisi, duyarlılık testi ve karar kayıt formu.
  2. Müşteri listesi ve analiz : cinsiyet/yaş/risk/teklif filtreli portföy tablosu,
                                 tekil müşteri 4-teklif karşılaştırması ve canlı SHAP açıklaması.
  3. Demografi ve keşif        : cinsiyet ve 65+ yaş kırılımında kayıp oranları, canlı kampanya
                                 dağılımı, grup bazlı denge kontrolü ve temel keşifsel örüntüler.
  4. Model, SHAP ve yöntem     : model ölçütleri, ROC/PR ve kalibrasyon, SHAP grup önemi,
                                 senaryoların teknik karşılaştırması ve duyarlılık eğrisi.

Çalıştırma:  streamlit run app.py
Önce bir kez `python src/hepsini_calistir.py` çalıştırılmış olmalıdır.
"""
import json
import sys
from datetime import datetime
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

sys.path.insert(0, str(Path(__file__).parent / "src"))
import ayarlar as A
from optimizasyon import butce_ozeti, kampanya_listesi, optimize_et
from ortak import para, tr, yuzde
from senaryo_karsilastirma import BUTCE_DUZEYLERI, duyarlilik_tablosu, senaryo_tablosu
from teklif_senaryosu import teklif_tablosu
from yonetici_ozeti import ozet_metni, uyarilar

st.set_page_config(
    page_title="KDS · Yönetici Karar Ekranı",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- Tema ve Renk Sistemi -----------------------------------------------------------
# Sunum kimliğiyle uyumlu (lacivert komuta başlığı + açık arduvaz zemin + yüksek kontrast seriler).
ACIK = dict(
    zemin="#F4F6F9", yuzey="#FFFFFF", yuzey_alt="#F8FAFC",
    lacivert="#0C1B2E", lacivert_alt="#152A44", lacivert_cizgi="#274366",
    murekkep="#0C1B2E", ikincil="#4F5F75", soluk="#8A98AA", cizgi="#DCE3EC",
    vurgu="#1C5CAB", vurgu_acik="#DCE9FA", iz="#E2ECF8",
    iyi="#14855C", iyi_zemin="#E6F5EF",
    kotu="#C83A3A", kotu_zemin="#FDECEC",
    uyari="#C9561E", uyari_zemin="#FDF0E8",
    seri=["#1C5CAB", "#D95926", "#14855C"],
    risk=["#C83A3A", "#D9822B", "#1C5CAB"],
    senaryo_pasif="#9EB2C8",
)
KOYU = dict(
    zemin="#0E1520", yuzey="#151F2E", yuzey_alt="#1B283B",
    lacivert="#0A1320", lacivert_alt="#132238", lacivert_cizgi="#274366",
    murekkep="#F1F5F9", ikincil="#B6C4D6", soluk="#7C8EA6", cizgi="#24344A",
    vurgu="#4D94EB", vurgu_acik="#1A3557", iz="#1F3654",
    iyi="#2CC48D", iyi_zemin="#123228",
    kotu="#F06B6B", kotu_zemin="#3B1A1E",
    uyari="#F08A51", uyari_zemin="#3A2216",
    seri=["#4D94EB", "#EB7A47", "#2CC48D"],
    risk=["#F06B6B", "#F0A94B", "#4D94EB"],
    senaryo_pasif="#4F637D",
)
try:
    T = KOYU if st.context.theme.type == "dark" else ACIK
except Exception:
    T = ACIK

CINSIYET_AD = {"Female": "Kadın", "Male": "Erkek"}
YAS_AD = {0: "65 yaş altı", 1: "65 yaş ve üzeri", "0": "65 yaş altı", "1": "65 yaş ve üzeri"}
SOZLESME_AD = {"Month-to-month": "Aylık (taahhütsüz)", "One year": "1 yıllık", "Two year": "2 yıllık"}
DESTEK_AD = {"No": "Teknik destek yok", "Yes": "Teknik destek var", "No internet service": "İnternet yok"}
INTERNET_AD = {"Fiber optic": "Fiber", "DSL": "DSL", "No": "İnternet yok"}
SHAP_GRUPLAR = ["Süre ve ücret", "Sözleşme", "Hizmet paketi", "Faturalandırma ve ödeme", "Demografik"]

st.html(f"""<style>
.block-container {{
    padding-top: 1.4rem;
    padding-bottom: 2.5rem;
    max-width: 1380px;
}}
.kds-ust {{
    display: flex; flex-wrap: wrap; align-items: baseline; justify-content: space-between;
    gap: 10px 20px; margin-bottom: 14px;
}}
.kds-baslik {{
    font-size: 1.75rem; font-weight: 700; letter-spacing: -0.02em; color: {T['murekkep']}; margin: 0;
}}
.kds-meta {{
    font-size: 0.86rem; color: {T['ikincil']}; display: flex; flex-wrap: wrap; gap: 8px; align-items: center;
}}
.kds-hap {{
    display: inline-block; padding: 3px 10px; border-radius: 999px; font-size: 0.78rem; font-weight: 600;
    background: {T['uyari_zemin']}; color: {T['uyari']}; border: 1px solid rgba(201,86,30,0.22);
}}
.kds-hap-mavi {{
    display: inline-block; padding: 3px 10px; border-radius: 999px; font-size: 0.78rem; font-weight: 600;
    background: {T['vurgu_acik']}; color: {T['vurgu']};
}}
.kds-hero {{
    background: {T['lacivert']}; color: #F4F7FB; border-radius: 14px; padding: 20px 26px;
    border: 1px solid {T['lacivert_cizgi']}; margin-bottom: 14px;
    display: flex; flex-wrap: wrap; gap: 22px; align-items: center; justify-content: space-between;
}}
.kds-hero-sol {{ flex: 1 1 480px; }}
.kds-hero-etiket {{
    font-size: 0.85rem; font-weight: 600; color: #93BDF2; margin-bottom: 5px;
}}
.kds-hero-oneri {{
    font-size: 1.36rem; line-height: 1.36; font-weight: 600; color: #FFFFFF; margin: 0 0 8px 0;
}}
.kds-hero-not {{
    font-size: 0.88rem; color: #C2D2E6; line-height: 1.46;
}}
.kds-hero-sag {{
    background: {T['lacivert_alt']}; border: 1px solid {T['lacivert_cizgi']};
    border-radius: 12px; padding: 16px 22px; min-width: 265px;
}}
.kds-hero-deger {{
    font-size: 2.55rem; font-weight: 700; line-height: 1.1; color: #FFFFFF;
    font-variant-numeric: tabular-nums; margin: 3px 0 7px 0;
}}
.kds-hero-alt {{
    font-size: 0.88rem; color: #C2D2E6; line-height: 1.48; font-variant-numeric: tabular-nums;
}}
.kds-hero-iyi {{ color: #4BE0A8; font-weight: 600; }}
.kds-hero-kotu {{ color: #FF8E8E; font-weight: 600; }}
.kds-izgara {{
    display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
    gap: 14px; margin-bottom: 18px;
}}
.kds-izgara-3 {{
    display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
    gap: 14px; margin-bottom: 14px;
}}
.kds-kart {{
    background: {T['yuzey']}; border: 1px solid {T['cizgi']}; border-radius: 12px;
    padding: 16px 18px; color: {T['murekkep']};
}}
.kds-kart-secili {{
    border: 2px solid {T['vurgu']}; background: {T['yuzey']};
}}
.kds-etiket {{ font-size: 0.84rem; color: {T['ikincil']}; font-weight: 500; margin-bottom: 4px; }}
.kds-deger {{
    font-size: 1.82rem; font-weight: 700; line-height: 1.18; color: {T['murekkep']};
    font-variant-numeric: tabular-nums;
}}
.kds-not {{ font-size: 0.84rem; color: {T['ikincil']}; margin-top: 6px; line-height: 1.45; }}
.kds-iyi {{ color: {T['iyi']}; font-weight: 600; }}
.kds-kotu {{ color: {T['kotu']}; font-weight: 600; }}
.kds-olcer {{
    height: 7px; border-radius: 999px; background: {T['iz']}; margin-top: 10px; overflow: hidden;
}}
.kds-olcer div {{ height: 100%; background: {T['vurgu']}; border-radius: 999px; }}
.kds-serit {{
    display: flex; gap: 3px; height: 14px; border-radius: 999px; overflow: hidden; margin: 8px 0 12px 0;
}}
.kds-gosterge {{
    display: flex; flex-wrap: wrap; gap: 8px 24px; font-size: 0.90rem; color: {T['murekkep']};
    font-variant-numeric: tabular-nums;
}}
.kds-gosterge i {{
    display: inline-block; width: 10px; height: 10px; border-radius: 3px; margin-right: 7px;
}}
.kds-profil {{
    display: flex; flex-wrap: wrap; gap: 8px 10px; margin: 8px 0 14px 0;
}}
.kds-ozellik {{
    background: {T['yuzey_alt']}; border: 1px solid {T['cizgi']}; border-radius: 8px;
    padding: 6px 11px; font-size: 0.85rem; color: {T['murekkep']};
}}
.kds-ozellik b {{ color: {T['ikincil']}; font-weight: 500; margin-right: 4px; }}
.kds-bolum {{
    font-size: 1.10rem; font-weight: 700; color: {T['murekkep']}; margin: 4px 0 6px 0;
}}
.kds-tablo {{
    width: 100%; border-collapse: collapse; background: {T['yuzey']};
    border: 1px solid {T['cizgi']}; border-radius: 10px; overflow: hidden;
    font-size: 0.84rem; color: {T['murekkep']}; margin-top: 4px;
    font-variant-numeric: tabular-nums;
}}
.kds-tablo th {{
    text-align: left; padding: 8px 10px; background: {T['yuzey_alt']};
    color: {T['ikincil']}; font-weight: 600; border-bottom: 1px solid {T['cizgi']};
    white-space: nowrap;
}}
.kds-tablo td {{
    padding: 8px 10px; border-bottom: 1px solid {T['cizgi']}; vertical-align: middle; line-height: 1.35;
}}
.kds-tablo tr:last-child td {{ border-bottom: none; }}
.kds-tablo .num {{ text-align: right; white-space: nowrap; font-weight: 600; }}
.kds-tablo .vurgulu td {{ background: {T['vurgu_acik']}; font-weight: 600; }}
</style>""")


def html_tablo(basliklar, satirlar, saga=(), vurgulu_satir=None):
    """Yatay kaydırma gerektirmeyen, tam okunaklı yönetici özet tablosu."""
    th = "".join(
        f'<th class="{"num" if i in saga else ""}">{b}</th>' for i, b in enumerate(basliklar)
    )
    govde = []
    for idx, satir in enumerate(satirlar):
        sinif = ' class="vurgulu"' if vurgulu_satir is not None and idx == vurgulu_satir else ""
        td = "".join(
            f'<td class="{"num" if i in saga else ""}">{h}</td>' for i, h in enumerate(satir)
        )
        govde.append(f"<tr{sinif}>{td}</tr>")
    st.html(f'<table class="kds-tablo"><thead><tr>{th}</tr></thead><tbody>{"".join(govde)}</tbody></table>')


def para_nb(x, ondalik=0):
    """Para birimiyle sayı arasına bölünmez boşluk koyar."""
    return para(x, ondalik).replace(" ", "&nbsp;")


def kart(etiket, deger, notu="", sinif=""):
    return (
        f'<div class="kds-kart {sinif}">'
        f'<div class="kds-etiket">{etiket}</div>'
        f'<div class="kds-deger">{deger}</div>'
        f'<div class="kds-not">{notu}</div></div>'
    )


def izgara(*kartlar, sinif="kds-izgara"):
    st.html(f'<div class="{sinif}">' + "".join(kartlar) + "</div>")


def yatay_cubuk(veri, kategori, deger, etiket, vurgu=None, renk_map=None, yukseklik_satir=44):
    """Değerleri çubuk ucunda gösteren temiz yatay çubuk grafik."""
    en_buyuk = max(float(veri[deger].max()), 1.0)
    taban = alt.Chart(veri).encode(
        y=alt.Y(
            f"{kategori}:N", sort=None, title=None,
            axis=alt.Axis(labelLimit=240, labelFontSize=13, labelColor=T["murekkep"], ticks=False, domain=False),
        ),
        x=alt.X(f"{deger}:Q", axis=None, scale=alt.Scale(domain=[0, en_buyuk * 1.52])),
        tooltip=[alt.Tooltip(f"{kategori}:N", title="Kategori"), alt.Tooltip(f"{etiket}:N", title="Değer")],
    )
    if renk_map:
        renk = alt.Color(
            f"{kategori}:N",
            scale=alt.Scale(domain=list(renk_map.keys()), range=list(renk_map.values())),
            legend=None,
        )
    elif vurgu:
        renk = alt.condition(alt.datum[kategori] == vurgu, alt.value(T["vurgu"]), alt.value(T["senaryo_pasif"]))
    else:
        renk = alt.value(T["vurgu"])
    cubuk = taban.mark_bar(cornerRadiusEnd=5, size=22).encode(color=renk)
    yazi = taban.mark_text(align="left", dx=8, fontSize=13, fontWeight="bold", color=T["murekkep"]).encode(
        text=f"{etiket}:N"
    )
    return (
        (cubuk + yazi)
        .properties(height=34 + yukseklik_satir * len(veri))
        .configure_view(strokeWidth=0)
        .configure(background="transparent")
    )


def oran_cubuk_grafigi(veri, kategori, oran_sutunu, etiket_sutunu, referans, renk=None):
    """Keşifsel analiz için genel kayıp oranı referans çizgili yatay çubuk grafik."""
    en_buyuk = max(float(veri[oran_sutunu].max()), referans, 0.1)
    bar_renk = renk or T["vurgu"]
    taban = alt.Chart(veri).encode(
        y=alt.Y(
            f"{kategori}:N", sort=None, title=None,
            axis=alt.Axis(labelLimit=210, labelFontSize=12.5, labelColor=T["murekkep"], ticks=False, domain=False),
        ),
        x=alt.X(
            f"{oran_sutunu}:Q", title=None,
            scale=alt.Scale(domain=[0, min(1.0, en_buyuk * 1.38)]),
            axis=alt.Axis(format=".0%", labelColor=T["ikincil"], gridColor=T["cizgi"], domain=False, ticks=False),
        ),
        tooltip=[
            alt.Tooltip(f"{kategori}:N", title="Grup"),
            alt.Tooltip(f"{etiket_sutunu}:N", title="Kayıp oranı"),
            alt.Tooltip("musteri_sayisi:Q", title="Müşteri", format=","),
        ],
    )
    cubuk = taban.mark_bar(cornerRadiusEnd=5, size=22, color=bar_renk)
    yazi_golge = taban.mark_text(
        align="left", dx=7, fontSize=12.5, fontWeight="bold",
        color=T["zemin"], stroke=T["zemin"], strokeWidth=4,
    ).encode(text=f"{etiket_sutunu}:N")
    yazi = taban.mark_text(align="left", dx=7, fontSize=12.5, fontWeight="bold", color=T["murekkep"]).encode(
        text=f"{etiket_sutunu}:N"
    )
    ref = alt.Chart(pd.DataFrame({"r": [referans]})).mark_rule(
        strokeDash=[5, 4], color=T["uyari"], strokeWidth=1.5
    ).encode(x="r:Q")
    return (
        (ref + cubuk + yazi_golge + yazi)
        .properties(height=38 + 42 * len(veri))
        .configure_view(strokeWidth=0)
        .configure(background="transparent")
    )


# --- Veri Yükleme ve Önbellekli Hesaplar --------------------------------------------
@st.cache_data
def verileri_oku():
    risk = pd.read_csv(A.RISK_TABLOSU)
    metrikler = json.loads(A.MODEL_METRIKLERI.read_text(encoding="utf-8"))
    kesif = pd.read_csv(A.TABLO / "kesif_kayip_oranlari.csv", dtype={"grup": str}) if (A.TABLO / "kesif_kayip_oranlari.csv").exists() else None
    shap_musteri = pd.read_csv(A.SHAP_MUSTERI_TABLOSU).set_index("customerID") if A.SHAP_MUSTERI_TABLOSU.exists() else None
    shap_ozet = json.loads(A.SHAP_OZETI.read_text(encoding="utf-8")) if A.SHAP_OZETI.exists() else None
    gruplar = pd.read_csv(A.TABLO / "grup_bazli_kontrol.csv", dtype={"grup": str}) if (A.TABLO / "grup_bazli_kontrol.csv").exists() else None
    tekrar = json.loads(A.TEKRAR_OZETI.read_text(encoding="utf-8")) if A.TEKRAR_OZETI.exists() else None
    temiz_oran = None
    if A.TEMIZ_VERI.exists():
        temiz_df = pd.read_csv(A.TEMIZ_VERI, usecols=[A.HEDEF])
        temiz_oran = float(temiz_df[A.HEDEF].eq("Yes").mean())
    return risk, metrikler, kesif, shap_musteri, shap_ozet, gruplar, tekrar, temiz_oran


@st.cache_data
def hesapla(butce, destek_kapasitesi, katki_marji, etki_carpani):
    risk = pd.read_csv(A.RISK_TABLOSU)
    teklifler = teklif_tablosu(risk, etki_carpani=etki_carpani, katki_marji=katki_marji)
    secim = optimize_et(teklifler, butce, destek_kapasitesi)
    liste = kampanya_listesi(risk, teklifler, secim, etki_carpani=etki_carpani)
    return teklifler, liste, butce_ozeti(liste, butce), senaryo_tablosu(risk, teklifler, butce, destek_kapasitesi)


@st.cache_data
def butce_egrisi_hesapla(destek_kapasitesi, katki_marji, etki_carpani):
    risk = pd.read_csv(A.RISK_TABLOSU)
    teklifler = teklif_tablosu(risk, etki_carpani=etki_carpani, katki_marji=katki_marji)
    egri = pd.DataFrame(
        {b: senaryo_tablosu(risk, teklifler, b, destek_kapasitesi)["beklenen_net_fayda"] for b in BUTCE_DUZEYLERI}
    ).T.rename_axis("butce")
    return egri


if not A.RISK_TABLOSU.exists() or not A.MODEL_METRIKLERI.exists():
    st.error("Model çıktıları bulunamadı. Önce terminalde `python src/hepsini_calistir.py` komutunu çalıştırın.")
    st.stop()

risk, metrikler, kesif_df, shap_musteri_df, shap_ozet, gruplar_df, tekrar_ozet, genel_kayip = verileri_oku()
esik = metrikler["secilen_esik"]

# --- Kenar Çubuğu: Senaryo Kontrol Merkezi ------------------------------------------
BASLANGIC = {"butce": A.BUTCE, "kapasite": A.DESTEK_KAPASITESI, "marj": A.KATKI_MARJI, "etki": 1.0}
for anahtar, deger in BASLANGIC.items():
    st.session_state.setdefault(anahtar, deger)


def senaryo_uygula(butce, kapasite, marj, etki):
    st.session_state.update({"butce": butce, "kapasite": kapasite, "marj": marj, "etki": etki})


with st.sidebar:
    st.markdown("### Senaryo Kontrol Merkezi")
    st.caption("Parametreleri değiştirin; optimizasyon ve ekrandaki tüm rakamlar anında yeniden hesaplanır.")

    st.markdown("**Hızlı senaryolar**")
    b1, b2 = st.columns(2)
    b1.button("Temel plan", width="stretch", on_click=senaryo_uygula, args=(10_000, 150, 0.50, 1.0))
    b2.button("Dar bütçe (5K)", width="stretch", on_click=senaryo_uygula, args=(5_000, 100, 0.50, 1.0))
    b3, b4 = st.columns(2)
    b3.button("Geniş (20K)", width="stretch", on_click=senaryo_uygula, args=(20_000, 250, 0.50, 1.0))
    b4.button("Stres (×0,5)", width="stretch", on_click=senaryo_uygula, args=(10_000, 150, 0.50, 0.5))

    st.divider()
    butce = st.slider(f"Kampanya bütçesi ({A.PARA})", 0, 30_000, step=500, key="butce")
    destek_kapasitesi = st.slider("Teknik destek kapasitesi (müşteri)", 0, 400, step=10, key="kapasite")

    with st.expander("Gelişmiş varsayımlar", expanded=(st.session_state["etki"] != 1.0 or st.session_state["marj"] != A.KATKI_MARJI)):
        katki_marji = st.slider("Katkı marjı (gelirin kâra dönen payı)", 0.20, 0.80, step=0.05, key="marj")
        etki_carpani = st.slider(
            "Teklif etki çarpanı", 0.50, 1.50, step=0.05, key="etki",
            help="×1,00 temel varsayım, ×0,50 kötümser (yarı etki), ×1,50 iyimser senaryo.",
        )

    st.button("Başlangıç değerlerine dön", width="stretch", on_click=senaryo_uygula, args=(A.BUTCE, A.DESTEK_KAPASITESI, A.KATKI_MARJI, 1.0))
    st.divider()
    st.caption(
        "Teklif maliyetleri ve etki oranları sentetik varsayımdır; gerçek kampanya deneyi değildir. "
        "Tüm parametreler `src/ayarlar.py` dosyasında tutulur."
    )

teklifler, liste, ozet, senaryolar = hesapla(butce, destek_kapasitesi, katki_marji, etki_carpani)
onerilen = liste[liste["offer_type"] != A.TEKLIF_YOK]
bugunku, yalniz_risk, plan = senaryolar.loc[A.SENARYO_A], senaryolar.loc[A.SENARYO_B], senaryolar.loc[A.SENARYO_C]
yuksek_riskli = risk[risk["risk_grubu"] == "Yüksek"]
roi = (ozet["beklenen_net_fayda"] / ozet["harcama"]) if ozet["harcama"] > 0 else 0.0
destek_kullanilan = int(ozet["teklif_dagilimi"].get(A.DESTEK, 0))
temel_ek_katki = (plan["beklenen_ek_katki"] / etki_carpani) if etki_carpani > 0 else 0.0
basabas_temel = (plan["maliyet"] / temel_ek_katki) if temel_ek_katki > 0 else float("nan")

# --- Üst Başlık Bandı ---------------------------------------------------------------
veri_tarihi = datetime.fromtimestamp(A.HAM_VERI.stat().st_mtime).strftime("%d.%m.%Y")
etki_rozeti = f'<span class="kds-hap-mavi">Etki çarpanı: ×{tr(etki_carpani, 2)}</span>' if etki_carpani != 1.0 else ""
st.html(f"""
<div class="kds-ust">
  <h1 class="kds-baslik">Kampanya Bütçesi Karar Destek Ekranı</h1>
  <div class="kds-meta">
    <span>{tr(len(risk))} müşterilik portföy · {len(A.SAYISAL) + len(A.KATEGORIK)} model değişkeni (cinsiyet ve yaş dahil) · veri {veri_tarihi}</span>
    {etki_rozeti}
    <span class="kds-hap">Kampanya etkileri sentetik varsayım</span>
  </div>
</div>
""")

sekme_ozet, sekme_liste, sekme_demo, sekme_teknik = st.tabs([
    "Yönetici Özeti ve Karar",
    "Müşteri Listesi ve Tekil Analiz",
    "Demografi ve Keşifsel Analiz",
    "Model, SHAP ve Yöntem",
])

# ======================= 1. SEKME: YÖNETİCİ ÖZETİ VE KARAR ==========================
with sekme_ozet:
    fark = plan["beklenen_net_fayda"] - bugunku["beklenen_net_fayda"]
    kat_metni = f" ({tr(plan['beklenen_net_fayda'] / bugunku['beklenen_net_fayda'], 1)}× kat)" if bugunku["beklenen_net_fayda"] > 0 else ""
    if ozet["teklif_sunulan_musteri"]:
        oneri = (
            f"{para(butce)} bütçe ile <b>{tr(ozet['teklif_sunulan_musteri'])} müşteriye</b> en yüksek net faydayı "
            f"üreten teklif öneriliyor; kalan {tr(len(liste) - ozet['teklif_sunulan_musteri'])} müşteriye teklif verilmiyor."
        )
    else:
        oneri = "Seçili bütçe ve varsayımlarla pozitif net fayda üreten bir teklif bulunmuyor."

    fark_sinif = "kds-hero-iyi" if fark >= 0 else "kds-hero-kotu"
    fark_ok = "▲" if fark >= 0 else "▼"
    st.html(f"""
    <div class="kds-hero">
      <div class="kds-hero-sol">
        <div class="kds-hero-etiket">Önerilen kampanya planı (Senaryo C)</div>
        <p class="kds-hero-oneri">{oneri}</p>
        <div class="kds-hero-not">
          Aynı bütçeyle mevcut yöntemin (herkese tek tip indirim) beklenen net faydası <b>{para_nb(bugunku['beklenen_net_fayda'])}</b>,
          yalnızca risk sıralamasının beklenen net faydası <b>{para_nb(yalniz_risk['beklenen_net_fayda'])}</b>.
          Teklif etkileri varsayım olduğu için planın önce kontrol gruplu pilotla denenmesi önerilir.
        </div>
      </div>
      <div class="kds-hero-sag">
        <div class="kds-hero-etiket">Beklenen net fayda</div>
        <div class="kds-hero-deger">{para_nb(ozet['beklenen_net_fayda'])}</div>
        <div class="kds-hero-alt">
          <span class="{fark_sinif}">{fark_ok} {para_nb(abs(fark))}</span> mevcut yönteme göre{kat_metni}<br>
          Beklenen ek katkı: {para_nb(ozet['beklenen_ek_katki'])} · ROI: <b>{yuzde(roi, 0)}</b>
        </div>
      </div>
    </div>
    """)

    destek_doluluk = (destek_kullanilan / destek_kapasitesi) if destek_kapasitesi > 0 else 0.0
    basabas_yazi = yuzde(basabas_temel, 0) if pd.notna(basabas_temel) else "-"
    kotumser_net = 0.5 * temel_ek_katki - plan["maliyet"]
    kotumser_durum = (
        f'<span class="kds-iyi">×0,5 etkide bile {para_nb(kotumser_net)} artıda</span>'
        if kotumser_net >= 0
        else f'<span class="kds-kotu">×0,5 etkide {para_nb(kotumser_net)}</span>'
    )
    izgara(
        kart(
            "Yüksek riskli portföy",
            f"{tr(len(yuksek_riskli))} müşteri",
            f"Portföyün {yuzde(len(yuksek_riskli) / len(risk), 1)}’i (ayrılma olasılığı ≥ {tr(esik, 2)})",
        ),
        kart(
            "Önerilen harcama",
            para_nb(ozet["harcama"]),
            f"{para_nb(butce)} bütçenin {yuzde(ozet['kullanim_orani'], 0)}’ü · kalan {para_nb(ozet['kalan'])}"
            f'<div class="kds-olcer"><div style="width:{min(ozet["kullanim_orani"], 1) * 100:.1f}%"></div></div>',
        ),
        kart(
            "Kapasite ve dışarıda kalan",
            f"{tr(ozet['butce_disinda_kalan'])} müşteri",
            f"Faydalı olup sınır dışında kalan · Destek ekibi: {tr(destek_kullanilan)} / {tr(destek_kapasitesi)} ({yuzde(destek_doluluk, 0)})",
        ),
        kart(
            "Başabaş güvenlik sınırı",
            basabas_yazi,
            f"Gerçek etki varsayılanın bu düzeyine inene kadar başabaş · {kotumser_durum}",
        ),
    )

    # --- Bütçe Dağılımı & Strateji Karşılaştırması
    sol, sag = st.columns(2, gap="large")
    with sol:
        st.markdown('<div class="kds-bolum">Bütçe hangi tekliflere ayrılıyor?</div>', unsafe_allow_html=True)
        dagilim = (
            onerilen.groupby("offer_type")
            .agg(musteri=("customerID", "size"), harcama=("offer_cost", "sum"), net_fayda=("beklenen_net_fayda", "sum"))
            .reindex(A.TEKLIFLER, fill_value=0)
            .rename_axis("teklif")
            .reset_index()
            .sort_values("harcama", ascending=False)
        )
        dagilim["etiket"] = [f"{para(h)} · {tr(m)} müşteri" for h, m in zip(dagilim["harcama"], dagilim["musteri"])]
        dagilim["roi"] = [nf / h if h > 0 else 0.0 for nf, h in zip(dagilim["net_fayda"], dagilim["harcama"])]
        teklif_renk = {A.DESTEK: T["seri"][0], A.INDIRIM: T["seri"][2], A.PAKET: T["seri"][1]}
        st.altair_chart(yatay_cubuk(dagilim, "teklif", "harcama", "etiket", renk_map=teklif_renk, yukseklik_satir=38), width="stretch")
        kapsam_map = {
            A.DESTEK: f"Desteksiz internet müşterisine ücretsiz destek ({A.DESTEK_MALIYETI}&nbsp;{A.PARA})",
            A.INDIRIM: f"{A.INDIRIM_AY} ay boyunca aylık ücrette {yuzde(A.INDIRIM_ORANI, 0)} indirim",
            A.PAKET: f"Ücreti ≥ {A.PAKET_ALT_SINIR}&nbsp;{A.PARA} olanı uygun pakete geçirme",
        }
        html_tablo(
            ["Teklif", "Kapsam", "Harcama", "Net fayda", "ROI"],
            [
                (s["teklif"], kapsam_map[s["teklif"]], para_nb(s["harcama"]), para_nb(s["net_fayda"]), yuzde(s["roi"], 0))
                for _, s in dagilim.iterrows()
            ],
            saga=(2, 3, 4),
        )

    with sag:
        st.markdown('<div class="kds-bolum">Strateji karşılaştırması (A · B · C)</div>', unsafe_allow_html=True)
        adlar = {
            A.SENARYO_A: "A · Mevcut yöntem",
            A.SENARYO_B: "B · Yalnızca risk modeli",
            A.SENARYO_C: "C · Karar destek sistemi",
        }
        kiyas = pd.DataFrame({
            "yaklasim": [adlar[ad] for ad in senaryolar.index],
            "net_fayda": senaryolar["beklenen_net_fayda"].values,
        })
        kiyas["etiket"] = kiyas["net_fayda"].map(para)
        st.altair_chart(
            yatay_cubuk(kiyas, "yaklasim", "net_fayda", "etiket", vurgu="C · Karar destek sistemi", yukseklik_satir=38),
            width="stretch",
        )
        kurallar = [
            "Model yok; ilk 12 ay aylık sözleşmelilere indirim",
            "En riskli müşterilere tek tip indirim",
            "Kişiye özel teklif + bütçe/kapasite optimizasyonu",
        ]
        html_tablo(
            ["Yaklaşım", "Kural", "Müşteri", "Beklenen", "Etiket bazlı"],
            [
                (ad, kural, tr(s["teklif_sunulan_musteri"]), para_nb(s["beklenen_net_fayda"]), para_nb(s["etiket_bazli_net_fayda"]))
                for ad, kural, (_, s) in zip(kiyas["yaklasim"], kurallar, senaryolar.iterrows())
            ],
            saga=(2, 3, 4),
            vurgulu_satir=2,
        )
    st.caption(
        "Üç yaklaşım aynı bütçe ve varsayımlarla kıyaslanır. Etiket bazlı net fayda, test müşterilerinin gerçekte ayrılıp "
        "ayrılmadığı bilgisiyle hesaplanır (kampanya etkisi yine varsayımdır)."
    )

    # --- Canlı Bütçe Getiri Eğrisi
    st.markdown('<div class="kds-bolum">Bütçe büyüdükçe net fayda nasıl değişiyor?</div>', unsafe_allow_html=True)
    egri = butce_egrisi_hesapla(destek_kapasitesi, katki_marji, etki_carpani)
    egri_uzun = egri.reset_index().melt("butce", var_name="senaryo", value_name="net_fayda")
    egri_uzun["Senaryo"] = egri_uzun["senaryo"].map(adlar)
    egri_uzun["Bütçe"] = egri_uzun["butce"].map(para)
    egri_uzun["Net fayda"] = egri_uzun["net_fayda"].map(para)
    cizgi = alt.Chart(egri_uzun).mark_line(strokeWidth=2.5, point=alt.OverlayMarkDef(size=55)).encode(
        x=alt.X(
            "butce:Q", title=f"Kampanya bütçesi ({A.PARA})",
            axis=alt.Axis(values=BUTCE_DUZEYLERI, labelColor=T["ikincil"], gridColor=T["cizgi"],
                          labelExpr="replace(format(datum.value, ',.0f'), /,/g, '.')"),
        ),
        y=alt.Y(
            "net_fayda:Q", title=f"Beklenen net fayda ({A.PARA})",
            axis=alt.Axis(labelColor=T["ikincil"], gridColor=T["cizgi"],
                          labelExpr="replace(format(datum.value, ',.0f'), /,/g, '.')"),
        ),
        color=alt.Color(
            "Senaryo:N", sort=list(adlar.values()), title=None,
            scale=alt.Scale(domain=list(adlar.values()), range=[T["senaryo_pasif"], T["seri"][1], T["seri"][0]]),
            legend=alt.Legend(orient="top", labelColor=T["murekkep"]),
        ),
        tooltip=["Senaryo:N", "Bütçe:N", "Net fayda:N"],
    )
    secili_cizgi = alt.Chart(pd.DataFrame({"b": [butce], "etiket": [f"Seçili bütçe: {para(butce)}"]})).mark_rule(
        strokeDash=[5, 4], color=T["iyi"], strokeWidth=2
    ).encode(x="b:Q", tooltip=["etiket:N"])
    st.altair_chart(
        (cizgi + secili_cizgi).properties(height=280).configure_view(strokeWidth=0).configure(background="transparent"),
        width="stretch",
    )
    st.caption(
        "Yeşil kesikli çizgi sol panelden seçtiğiniz güncel bütçeyi gösterir. Eğrinin yataylaşması, belirli bir bütçeden "
        "sonra ek her doların marjinal getirisinin azaldığını ortaya koyar."
    )

    # --- Belirsizlik ve Stres Testi
    st.markdown('<div class="kds-bolum">Ne kadar emin olabiliriz? (Etki varsayımı stres testi)</div>', unsafe_allow_html=True)
    st.caption(
        "Tekliflerin gerçek elde tutma etkisi ölçülmediği için seçili plan sabit tutularak gerçek etkinin temel varsayımdan "
        "sapması test edilir."
    )

    def stres_karti(ad, aciklama, carpan, secili=False):
        net = carpan * temel_ek_katki - plan["maliyet"]
        durum = (
            '<span class="kds-iyi">✓ Plan kendini karşılar</span>'
            if net >= 0
            else '<span class="kds-kotu">✕ Plan zarar eder</span>'
        )
        return kart(ad, para(net), f"{aciklama}<br>{durum}", "kds-kart-secili" if secili else "")

    izgara(
        stres_karti("Kötümser · ×0,50", "Teklifler temel varsayımın yarısı kadar işe yararsa", 0.5, secili=(abs(etki_carpani - 0.5) < 0.01)),
        stres_karti("Beklenen · ×1,00", "Teklifler temel varsayıldığı gibi işe yararsa", 1.0, secili=(abs(etki_carpani - 1.0) < 0.01)),
        stres_karti("İyimser · ×1,50", "Teklifler temel varsayımdan %50 daha iyi işe yararsa", 1.5, secili=(abs(etki_carpani - 1.5) < 0.01)),
        sinif="kds-izgara-3",
    )

    tum_uyarilar = uyarilar(risk, ozet)
    st.warning(
        (f"Plan, teklif etkisi temel varsayımın **{basabas_yazi}** düzeyine inene kadar maliyetini karşılar. " if ozet["teklif_sunulan_musteri"] else "")
        + "Önerilen uygulama: önce kontrol gruplu küçük bir pilotla gerçek etkiyi ölçüp ardından genişletmek.\n\n"
        + "\n".join(f"- {u}" for u in tum_uyarilar[:3])
    )
    with st.expander("Tüm uyarılar ve yazılı yönetici özeti"):
        st.markdown("\n".join(f"- {u}" for u in tum_uyarilar[3:]))
        st.markdown(ozet_metni(risk, ozet, senaryolar, esik).replace("$", "\\$"))

    # --- Risk Segmentasyonu + Karar Onayı
    st.markdown('<div class="kds-bolum">Portföy risk dağılımı ve yönetici kararı</div>', unsafe_allow_html=True)
    r_sol, r_sag = st.columns([1.15, 1.0], gap="large")
    with r_sol:
        sayilar = risk["risk_grubu"].value_counts().reindex(["Yüksek", "Orta", "Düşük"], fill_value=0)
        serit = "".join(f'<div style="flex:{n}; background:{renk}"></div>' for n, renk in zip(sayilar, T["risk"]))
        gosterge = "".join(
            f'<span><i style="background:{renk}"></i><b>{grup} risk:</b> {tr(n)} ({yuzde(n / len(risk), 1)})</span>'
            for (grup, n), renk in zip(sayilar.items(), T["risk"])
        )
        st.html(
            f'<div class="kds-kart"><div class="kds-etiket">Ayrılma riski segmentleri (eşik {tr(esik, 2)})</div>'
            f'<div class="kds-serit">{serit}</div><div class="kds-gosterge">{gosterge}</div></div>'
        )
        isaretler = yuksek_riskli["risk_isaretleri"].str.split("; ").explode().value_counts().head(4)
        st.markdown(
            "Yüksek riskli müşterilerde en sık görülen işaretler: "
            + " · ".join(f"**{i}** ({yuzde(n / len(yuksek_riskli), 0)})" for i, n in isaretler.items())
            + ". *(İlişki gösterir, neden-sonuç kanıtlamaz.)*"
        )
        if A.KARAR_KAYDI.exists():
            with st.expander("Önceki yönetici kararları (kayıt defteri)"):
                st.dataframe(pd.read_csv(A.KARAR_KAYDI).iloc[::-1], hide_index=True, width="stretch")

    with r_sag:
        with st.form("karar_formu", clear_on_submit=True):
            st.markdown(
                f"**Karara konu plan:** {tr(ozet['teklif_sunulan_musteri'])} müşteri · "
                f"{para(ozet['harcama']).replace('$', chr(92) + '$')} harcama · "
                f"{para(ozet['beklenen_net_fayda']).replace('$', chr(92) + '$')} beklenen net fayda"
            )
            karar = st.radio("Kararınız", ["Onayla", "Pilot ile Başla", "Değiştir", "Reddet"], horizontal=True)
            karar_veren = st.text_input("Karar veren (Ad / Birim)")
            gerekce = st.text_area("Karar gerekçesi", height=80, placeholder="Örn. Kontrol gruplu 100 müşterilik pilot ile başlatılması uygundur.")
            gonderildi = st.form_submit_button("Kararı kaydet", type="primary", width="stretch")
        if gonderildi:
            if not gerekce.strip():
                st.error("Karar kaydedilmedi: gerekçe alanı boş bırakılamaz.")
            else:
                kayit = pd.DataFrame([{
                    "zaman": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "karar_veren": karar_veren.strip(),
                    "karar": karar,
                    "gerekce": gerekce.strip(),
                    "butce": butce,
                    "destek_kapasitesi": destek_kapasitesi,
                    "katki_marji": katki_marji,
                    "etki_carpani": etki_carpani,
                    "teklif_sunulan_musteri": ozet["teklif_sunulan_musteri"],
                    "harcama": round(ozet["harcama"], 2),
                    "beklenen_net_fayda": round(ozet["beklenen_net_fayda"], 2),
                }])
                if A.KARAR_KAYDI.exists():
                    kayit = pd.concat([pd.read_csv(A.KARAR_KAYDI), kayit], ignore_index=True)
                kayit.to_csv(A.KARAR_KAYDI, index=False, encoding="utf-8-sig")
                st.success(f"Karar kaydedildi: {karar}.")


# ======================= 2. SEKME: MÜŞTERİ LİSTESİ VE TEKİL ANALİZ ==================
with sekme_liste:
    liste_gorunum = liste.copy()
    if "gender" in liste_gorunum.columns:
        liste_gorunum["cinsiyet_ad"] = liste_gorunum["gender"].map(CINSIYET_AD).fillna("-")
    else:
        liste_gorunum["cinsiyet_ad"] = "-"
    if "SeniorCitizen" in liste_gorunum.columns:
        liste_gorunum["yas_ad"] = liste_gorunum["SeniorCitizen"].map(YAS_AD).fillna("-")
    else:
        liste_gorunum["yas_ad"] = "-"
    if "Contract" in liste_gorunum.columns:
        liste_gorunum["sozlesme_ad"] = liste_gorunum["Contract"].map(SOZLESME_AD).fillna("-")
    else:
        liste_gorunum["sozlesme_ad"] = "-"

    f1, f2, f3, f4, f5 = st.columns([1.4, 1.8, 1.3, 1.5, 1.4])
    risk_filtresi = f1.multiselect("Risk grubu", ["Yüksek", "Orta", "Düşük"], placeholder="Tümü")
    teklif_filtresi = f2.multiselect("Önerilen teklif", A.TEKLIFLER + [A.TEKLIF_YOK], placeholder="Tümü")
    cinsiyet_filtresi = f3.multiselect("Cinsiyet", ["Kadın", "Erkek"], placeholder="Tümü")
    yas_filtresi = f4.multiselect("Yaş grubu", ["65 yaş altı", "65 yaş ve üzeri"], placeholder="Tümü")
    arama = f5.text_input("Müşteri kodu ara", placeholder="Örn. 5150")

    t1, t2 = st.columns([2, 3])
    yalniz_onerilen = t1.toggle("Yalnızca teklif önerilen müşterileri göster", value=True)
    yalniz_dayanikli = t2.toggle("Yalnızca kötümser senaryoda dayanıklı teklifleri göster", value=False)

    tablo = liste_gorunum
    if yalniz_onerilen:
        tablo = tablo[tablo["offer_type"] != A.TEKLIF_YOK]
    if yalniz_dayanikli:
        tablo = tablo[tablo["dayaniklilik"] == "Dayanıklı"]
    if risk_filtresi:
        tablo = tablo[tablo["risk_grubu"].isin(risk_filtresi)]
    if teklif_filtresi:
        tablo = tablo[tablo["offer_type"].isin(teklif_filtresi)]
    if cinsiyet_filtresi:
        tablo = tablo[tablo["cinsiyet_ad"].isin(cinsiyet_filtresi)]
    if yas_filtresi:
        tablo = tablo[tablo["yas_ad"].isin(yas_filtresi)]
    if arama.strip():
        tablo = tablo[tablo["customerID"].str.contains(arama.strip(), case=False, na=False)]

    izgara(
        kart("Filtrelenen müşteri", tr(len(tablo)), f"Toplam {tr(len(liste))} müşteri içinden"),
        kart("Filtrelenen harcama", para(tablo["offer_cost"].sum()), "Seçili listedeki teklif maliyeti"),
        kart("Filtrelenen net fayda", para(tablo["beklenen_net_fayda"].sum()), "Seçili listedeki beklenen net katkı"),
    )

    para_sutunu = dict(format=f"%.0f {A.PARA}")
    gorunen = tablo.assign(churn_olasiligi=tablo["churn_olasiligi"] * 100)
    gosterilecek = [
        "customerID", "cinsiyet_ad", "yas_ad", "churn_olasiligi", "risk_grubu",
        "sozlesme_ad", "MonthlyCharges", "offer_type", "offer_cost",
        "beklenen_net_fayda", "dayaniklilik", "risk_isaretleri", "aciklama",
    ]
    gosterilecek = [s for s in gosterilecek if s in gorunen.columns]
    st.dataframe(
        gorunen[gosterilecek],
        hide_index=True,
        width="stretch",
        height=400,
        column_config={
            "customerID": "Müşteri kodu",
            "cinsiyet_ad": "Cinsiyet",
            "yas_ad": "Yaş grubu",
            "churn_olasiligi": st.column_config.ProgressColumn("Ayrılma olasılığı", min_value=0, max_value=100, format="%%%.0f"),
            "risk_grubu": "Risk",
            "sozlesme_ad": "Sözleşme",
            "MonthlyCharges": st.column_config.NumberColumn("Aylık ücret", **para_sutunu),
            "offer_type": "Önerilen teklif",
            "offer_cost": st.column_config.NumberColumn("Maliyet", **para_sutunu),
            "beklenen_net_fayda": st.column_config.NumberColumn("Beklenen net fayda", **para_sutunu),
            "dayaniklilik": st.column_config.TextColumn(
                "Belirsizlik", help="Dayanıklı: gerçek etki yarıya inse bile kendini karşılar"
            ),
            "risk_isaretleri": st.column_config.TextColumn("Risk işaretleri", width="large"),
            "aciklama": st.column_config.TextColumn("Teklif sunulmama nedeni", width="medium"),
        },
    )
    st.download_button(
        "Filtrelenmiş listeyi CSV olarak indir",
        tablo.to_csv(index=False).encode("utf-8-sig"),
        file_name="kampanya_listesi.csv",
        mime="text/csv",
    )

    # --- Tekil Müşteri Derin İnceleme + Canlı SHAP
    st.divider()
    st.markdown('<div class="kds-bolum">Tekil müşteri kararı ve SHAP açıklaması</div>', unsafe_allow_html=True)
    secim_listesi = list(tablo["customerID"]) if not tablo.empty else list(liste["customerID"])
    kimlik = st.selectbox("İncelenecek müşteri kodu", secim_listesi, help="Beklenen net faydaya göre sıralıdır")
    musteri = liste_gorunum.set_index("customerID").loc[kimlik]
    risk_satir = risk.set_index("customerID").loc[kimlik]

    st.html(f"""
    <div class="kds-profil">
      <div class="kds-ozellik"><b>Ayrılma riski:</b> {yuzde(musteri['churn_olasiligi'])} ({musteri['risk_grubu']})</div>
      <div class="kds-ozellik"><b>Cinsiyet:</b> {musteri['cinsiyet_ad']}</div>
      <div class="kds-ozellik"><b>Yaş grubu:</b> {musteri['yas_ad']}</div>
      <div class="kds-ozellik"><b>Abonelik:</b> {int(risk_satir['tenure'])} ay</div>
      <div class="kds-ozellik"><b>Sözleşme:</b> {SOZLESME_AD.get(risk_satir['Contract'], risk_satir['Contract'])}</div>
      <div class="kds-ozellik"><b>Aylık ücret:</b> {para(risk_satir['MonthlyCharges'], 2)}</div>
      <div class="kds-ozellik"><b>İnternet:</b> {INTERNET_AD.get(risk_satir['InternetService'], risk_satir['InternetService'])}</div>
      <div class="kds-ozellik"><b>Teknik destek:</b> {DESTEK_AD.get(risk_satir['TechSupport'], risk_satir['TechSupport'])}</div>
    </div>
    """)

    d_sol, d_sag = st.columns([1.2, 1.0], gap="large")
    with d_sol:
        st.markdown("**Dört teklif seçeneğinin ekonomik karşılaştırması**")
        yaz = lambda d, b: "-" if pd.isna(d) else b(d)
        secenekler = teklifler[teklifler["customerID"] == kimlik].set_index("offer_type").reindex(A.TEKLIFLER + [A.TEKLIF_YOK])
        vurgulu_idx = next((idx for idx, t in enumerate(secenekler.index) if t == musteri["offer_type"]), None)
        html_tablo(
            ["Teklif", "Durum", "Maliyet", "Ek tutma", "Beklenen katkı", "Net fayda"],
            [
                (
                    t,
                    "Uygun değil" if pd.isna(s["offer_cost"]) else ("★ Önerilen" if t == musteri["offer_type"] else "Uygun"),
                    yaz(s["offer_cost"], para_nb),
                    yaz(s["estimated_incremental_retention"], yuzde),
                    yaz(s["beklenen_ek_katki"], para_nb),
                    yaz(s["beklenen_net_fayda"], para_nb),
                )
                for t, s in secenekler.iterrows()
            ],
            saga=(2, 3, 4, 5),
            vurgulu_satir=vurgulu_idx,
        )
        if musteri["offer_type"] == A.TEKLIF_YOK and musteri["aciklama"]:
            st.info(f"Karar notu: {musteri['aciklama']}.")
        st.caption(f"Risk işaretleri: {musteri['risk_isaretleri']}. Kanıt düzeyi: {A.KANIT_DUZEYI}.")

    with d_sag:
        st.markdown("**Bu müşterinin riski nereden geliyor? (SHAP grupları)**")
        if shap_musteri_df is not None and kimlik in shap_musteri_df.index:
            s_row = shap_musteri_df.loc[kimlik]
            s_veri = pd.DataFrame({
                "Grup": SHAP_GRUPLAR,
                "SHAP": [float(s_row[g]) for g in SHAP_GRUPLAR],
            }).sort_values("SHAP", key=lambda x: x.abs(), ascending=False)
            s_veri["Yön"] = s_veri["SHAP"].apply(lambda v: "Riski artırır" if v > 0 else "Riski azaltır")
            s_veri["Etiket"] = s_veri["SHAP"].apply(lambda v: ("+" if v > 0 else "") + tr(v, 2))
            limit = max(float(s_veri["SHAP"].abs().max()) * 1.45, 0.5)
            taban = alt.Chart(s_veri).encode(
                y=alt.Y("Grup:N", sort=None, title=None,
                        axis=alt.Axis(labelLimit=180, labelFontSize=12, labelColor=T["murekkep"], ticks=False, domain=False)),
                x=alt.X("SHAP:Q", title="Log-oran katkısı (SHAP)", scale=alt.Scale(domain=[-limit, limit]),
                        axis=alt.Axis(labelColor=T["ikincil"], gridColor=T["cizgi"])),
                tooltip=["Grup:N", "Etiket:N", "Yön:N"],
            )
            cubuk = taban.mark_bar(cornerRadius=4, size=20).encode(
                color=alt.Color(
                    "Yön:N",
                    scale=alt.Scale(domain=["Riski artırır", "Riski azaltır"], range=[T["kotu"], T["vurgu"]]),
                    legend=alt.Legend(orient="top", title=None, labelColor=T["murekkep"]),
                )
            )
            sifir = alt.Chart(pd.DataFrame({"x": [0]})).mark_rule(color=T["soluk"]).encode(x="x:Q")
            st.altair_chart(
                (cubuk + sifir).properties(height=230).configure_view(strokeWidth=0).configure(background="transparent"),
                width="stretch",
            )
            st.caption("Kırmızı çubuklar ayrılma riskini artıran, mavi çubuklar azaltan faktör gruplarını gösterir (bağımlı ücret/süre değişkenleri tek gruptadır).")
        else:
            st.info("Müşteri bazlı SHAP tablosu henüz oluşturulmamış (`python src/shap_analizi.py`).")


# ======================= 3. SEKME: DEMOGRAFİ VE KEŞİFSEL ANALİZ =====================
with sekme_demo:
    st.markdown('<div class="kds-bolum">Cinsiyet ve yaş grubu analizi (model girdisi + adalet denetimi)</div>', unsafe_allow_html=True)
    st.caption(
        "Cinsiyet (`gender`) ve yaş grubu (`SeniorCitizen`) ön sunum geri bildirimi üzerine 17 model girdisi arasına "
        "eklenmiştir. Teklif uygunluğu ve optimizasyon kuralları bu iki değişkene göre ayrım yapmaz; ancak ayrılma olasılığı "
        "üzerinden dolaylı etki oluşabileceği için sonuçlar aşağıda grup bazında sürekli izlenir."
    )

    if shap_ozet is not None:
        deg_df = pd.DataFrame(shap_ozet["degisken_onemi"]).set_index("degisken")
        grp_df = pd.DataFrame(shap_ozet["grup_onemi"]).set_index("grup")
        demo_pay = float(grp_df.loc["Demografik", "lojistik_shap_pay"])
        yas_pay = float(deg_df.loc["SeniorCitizen", "lojistik_pay"])
        cins_pay = float(deg_df.loc["gender", "lojistik_pay"])
        izgara(
            kart("Model girdisi sayısı", f"{len(A.SAYISAL) + len(A.KATEGORIK)} değişken", "Cinsiyet ve 65+ yaş grubu dahil"),
            kart("Demografik SHAP payı", yuzde(demo_pay, 1), "5 değişken grubu arasında son sırada (ağaçta %0)"),
            kart("Yaş grubu (65+) ağırlığı", yuzde(yas_pay, 2), f"17 değişken içinde {int(deg_df.loc['SeniorCitizen', 'lojistik_shap_sira'])}. sırada"),
            kart("Cinsiyet ağırlığı", yuzde(cins_pay, 2), f"17 değişken içinde {int(deg_df.loc['gender', 'lojistik_shap_sira'])}. (son) sırada"),
        )

    ref_oran = genel_kayip if genel_kayip is not None else float(risk["gercek_churn"].mean())

    if kesif_df is not None and {"Cinsiyet", "Yaş grubu"}.issubset(set(kesif_df["degisken"])):
        d1, d2 = st.columns(2, gap="large")
        with d1:
            st.markdown("**Cinsiyete göre müşteri kayıp oranı (tüm veri)**")
            c_df = kesif_df[kesif_df["degisken"] == "Cinsiyet"].copy()
            c_df["Grup"] = c_df["grup"].map(CINSIYET_AD)
            c_df["Etiket"] = [f"{yuzde(o)} ({tr(n)} kişi)" for o, n in zip(c_df["kayip_orani"], c_df["musteri_sayisi"])]
            st.altair_chart(oran_cubuk_grafigi(c_df, "Grup", "kayip_orani", "Etiket", ref_oran, T["seri"][0]), width="stretch")
        with d2:
            st.markdown("**Yaş grubuna göre müşteri kayıp oranı (tüm veri)**")
            y_df = kesif_df[kesif_df["degisken"] == "Yaş grubu"].copy()
            y_df["Grup"] = y_df["grup"].map(YAS_AD)
            y_df["Etiket"] = [f"{yuzde(o)} ({tr(n)} kişi)" for o, n in zip(y_df["kayip_orani"], y_df["musteri_sayisi"])]
            st.altair_chart(oran_cubuk_grafigi(y_df, "Grup", "kayip_orani", "Etiket", ref_oran, T["seri"][1]), width="stretch")
        st.caption(f"Turuncu kesikli çizgi tüm veri setindeki genel ayrılma oranını ({yuzde(ref_oran)}) gösterir.")

    # --- Canlı Kampanya Dağılımı + Model Grup Kontrolü
    a1, a2 = st.columns(2, gap="large")
    with a1:
        st.markdown("**Seçili kampanya planının demografik dağılımı (canlı)**")
        if "gender" in liste.columns and "SeniorCitizen" in liste.columns:
            satirlar = []
            for sutun, baslik, harita in (("gender", "Cinsiyet", CINSIYET_AD), ("SeniorCitizen", "Yaş grubu", YAS_AD)):
                for deger, grp in liste.groupby(sutun):
                    teklif_alan = grp[grp["offer_type"] != A.TEKLIF_YOK]
                    satirlar.append((
                        harita.get(deger, str(deger)),
                        tr(len(grp)),
                        tr(len(teklif_alan)),
                        yuzde(len(teklif_alan) / len(grp)) if len(grp) else "%0,0",
                        para_nb(teklif_alan["offer_cost"].sum()),
                        para_nb(teklif_alan["beklenen_net_fayda"].sum()),
                    ))
            html_tablo(
                ["Grup", "Portföy", "Teklif", "Pay", "Harcama", "Net fayda"],
                satirlar,
                saga=(1, 2, 3, 4, 5),
            )
            st.caption("Sol panelden bütçeyi değiştirdikçe tekliflerin cinsiyet ve yaş gruplarına dağılımı burada canlı güncellenir.")
    with a2:
        st.markdown("**Model grup bazlı denge kontrolü (test verisi)**")
        if gruplar_df is not None:
            grup_adi = {**CINSIYET_AD, **YAS_AD}
            html_tablo(
                ["Grup", "Müşteri", "Gerçek", "Tahmin", "Yüksek risk", "Duyarlılık", "Kesinlik"],
                [
                    (
                        grup_adi.get(s["grup"], s["grup"]),
                        tr(s["musteri_sayisi"]),
                        yuzde(s["gercek_kayip_orani"]),
                        yuzde(s["ortalama_tahmin"]),
                        yuzde(s["yuksek_risk_payi"]),
                        yuzde(s["duyarlilik"]),
                        yuzde(s["kesinlik"]),
                    )
                    for _, s in gruplar_df.iterrows()
                ],
                saga=(1, 2, 3, 4, 5, 6),
            )
            st.caption("Ortalama tahmin tüm gruplarda gerçek kayıp oranına çok yakındır; model hiçbir grubun riskini sistematik olarak abartmamaktadır.")

    # --- Temel Keşifsel Örüntüler
    if kesif_df is not None:
        st.divider()
        st.markdown('<div class="kds-bolum">Diğer temel keşifsel örüntüler (7.043 müşteri)</div>', unsafe_allow_html=True)
        k1, k2 = st.columns(2, gap="large")
        with k1:
            st.markdown("**Sözleşme türüne göre kayıp oranı**")
            s_df = kesif_df[kesif_df["degisken"] == "Sözleşme türü"].copy()
            s_df["Grup"] = s_df["grup"].map(SOZLESME_AD)
            s_df["Etiket"] = [f"{yuzde(o)} ({tr(n)})" for o, n in zip(s_df["kayip_orani"], s_df["musteri_sayisi"])]
            st.altair_chart(oran_cubuk_grafigi(s_df, "Grup", "kayip_orani", "Etiket", ref_oran, T["seri"][0]), width="stretch")

            st.markdown("**Aylık ücret aralığına göre kayıp oranı ($)**")
            u_df = kesif_df[kesif_df["degisken"] == "Aylık ücret"].copy()
            u_df["Etiket"] = [f"{yuzde(o)} ({tr(n)})" for o, n in zip(u_df["kayip_orani"], u_df["musteri_sayisi"])]
            st.altair_chart(oran_cubuk_grafigi(u_df, "grup", "kayip_orani", "Etiket", ref_oran, T["seri"][2]), width="stretch")

        with k2:
            st.markdown("**Abonelik süresine göre kayıp oranı**")
            t_df = kesif_df[kesif_df["degisken"] == "Abonelik süresi"].copy()
            t_df["Etiket"] = [f"{yuzde(o)} ({tr(n)})" for o, n in zip(t_df["kayip_orani"], t_df["musteri_sayisi"])]
            st.altair_chart(oran_cubuk_grafigi(t_df, "grup", "kayip_orani", "Etiket", ref_oran, T["seri"][0]), width="stretch")

            st.markdown("**Teknik destek durumuna göre kayıp oranı**")
            ds_df = kesif_df[kesif_df["degisken"] == "Teknik destek"].copy()
            ds_df["Grup"] = ds_df["grup"].map(DESTEK_AD)
            ds_df["Etiket"] = [f"{yuzde(o)} ({tr(n)})" for o, n in zip(ds_df["kayip_orani"], ds_df["musteri_sayisi"])]
            st.altair_chart(oran_cubuk_grafigi(ds_df, "Grup", "kayip_orani", "Etiket", ref_oran, T["seri"][1]), width="stretch")
        st.caption("Bu grafikler geçmiş verideki ilişkiyi gösterir; neden-sonuç ilişkisi kanıtlamaz.")


# ======================= 4. SEKME: MODEL, SHAP VE YÖNTEM ============================
with sekme_teknik:
    st.caption("Bu sekme analistler ve teknik değerlendirme içindir; yönetici kararı ilk sekmede özetlenir.")
    st.markdown('<div class="kds-bolum">Tahmin modeli ve doğrulama</div>', unsafe_allow_html=True)
    st.markdown(
        f"Temel model: **{metrikler['temel_model']}**. Eğitim **{tr(metrikler['veri']['egitim'])}**, test **{tr(metrikler['veri']['test'])}** müşteri "
        f"(%{round((1 - A.TEST_ORANI) * 100)} / %{round(A.TEST_ORANI * 100)}). "
        + (f"Ayırmadan önce özellikleri birebir aynı olan **{tr(tekrar_ozet['cikarilan_kayit'])}** tekrar eden kayıt çıkarıldı (veri sızıntısı = 0). " if tekrar_ozet else "")
        + f"Eğitim kısmında **{A.CV_KAT} katlı iç içe çapraz doğrulama** uygulandı; test kısmına yalnızca en sonda bir kez bakıldı. "
        f"Olasılık eşiği (**{tr(esik, 2)}**), eğitim içi çapraz doğrulamada F1 skorunu en yüksek yapan değerdir."
    )

    satirlar = []
    for ad, t in metrikler["test"].items():
        secilen = t["secilen_esik"]
        cv_std = metrikler.get("capraz_dogrulama_std", {}).get(ad, {}).get("roc_auc")
        cv_metni = tr(metrikler["capraz_dogrulama"][ad]["roc_auc"], 3) + (f" ± {tr(cv_std, 3)}" if cv_std is not None else "")
        aralik = metrikler.get("test_guven_araligi", {}).get(ad, {}).get("roc_auc")
        test_metni = tr(t["roc_auc"], 3) + (f" [{tr(aralik[0], 3)}–{tr(aralik[1], 3)}]" if aralik else "")
        satirlar.append({
            "Model": ad,
            "ROC-AUC (CV ort. ± std)": cv_metni,
            "ROC-AUC (test, %95 GA)": test_metni,
            "PR-AUC (test)": tr(t["pr_auc"], 3),
            "Brier (test)": tr(t["brier"], 3),
            "Eşik": tr(secilen["esik"], 2),
            "Kesinlik": yuzde(secilen["kesinlik"]),
            "Duyarlılık": yuzde(secilen["duyarlilik"]),
            "F1": tr(secilen["f1"], 3),
        })
    st.dataframe(pd.DataFrame(satirlar), hide_index=True, width="stretch")

    g1, g2 = st.columns(2)
    for sutun, dosya in ((g1, "06_roc_pr_egrileri.png"), (g2, "07_kalibrasyon.png")):
        if (A.GRAFIK / dosya).exists():
            sutun.image(str(A.GRAFIK / dosya), width="stretch")

    if shap_ozet is not None:
        st.divider()
        st.markdown('<div class="kds-bolum">Model açıklanabilirliği (SHAP)</div>', unsafe_allow_html=True)
        bag = shap_ozet["bagimlilik"]
        st.caption(
            f"SHAP tahminleri özelliklere paylaştırır; nedensellik kanıtlamaz. Aylık ücret hizmet sütunlarından "
            f"R² = {tr(bag['aylik_ucret_r2_hizmetlerle'], 4)} ile, toplam ücret ise süre × aylık ücretten r = "
            f"{tr(bag['toplam_ucret_korelasyonu_sure_x_ucret'], 4)} korelasyonla türetilebildiği için 'Süre ve ücret' grubu birlikte yorumlanır."
        )
        s1, s2 = st.columns(2)
        for sutun, dosya in ((s1, "12_shap_grup_onemi.png"), (s2, "14_shap_ornek_musteri.png")):
            if (A.GRAFIK / dosya).exists():
                sutun.image(str(A.GRAFIK / dosya), width="stretch")

    st.divider()
    st.markdown('<div class="kds-bolum">Senaryoların teknik karşılaştırması ve duyarlılık</div>', unsafe_allow_html=True)
    st.dataframe(
        pd.DataFrame({
            "Senaryo": senaryolar.index,
            "Teklif sunulan müşteri": senaryolar["teklif_sunulan_musteri"].map(tr),
            "Maliyet": senaryolar["maliyet"].map(para),
            "Beklenen net fayda": senaryolar["beklenen_net_fayda"].map(para),
            "Etiket bazlı net fayda": senaryolar["etiket_bazli_net_fayda"].map(para),
            "Gerçekte ayrılan hedef": senaryolar["gercekte_ayrilan_hedef"].map(tr),
            "İsabet oranı": senaryolar["isabet_orani"].map(yuzde),
            "Başabaş etki çarpanı": senaryolar["basabas_etki_carpani"].map(lambda c: f"×{tr(c, 2)}"),
        }),
        hide_index=True,
        width="stretch",
    )

    duyarlilik = duyarlilik_tablosu(senaryolar).reset_index().melt("etki_carpani", var_name="senaryo", value_name="net_fayda")
    duyarlilik["Net fayda"] = duyarlilik["net_fayda"].map(para)
    duyarlilik["Etki oranı"] = duyarlilik["etki_carpani"].map(lambda c: f"×{tr(c, 2)}")
    duy_chart = (
        alt.Chart(duyarlilik)
        .mark_line(strokeWidth=2.5, point=alt.OverlayMarkDef(size=65))
        .encode(
            x=alt.X(
                "etki_carpani:Q",
                title="Gerçekleşen etki / plan varsayımı",
                axis=alt.Axis(
                    values=sorted(duyarlilik["etki_carpani"].unique()),
                    labelExpr="'×' + replace(format(datum.value, '.2f'), '.', ',')",
                    labelColor=T["ikincil"],
                    gridColor=T["cizgi"],
                ),
            ),
            y=alt.Y(
                "net_fayda:Q",
                title=f"Net fayda ({A.PARA})",
                axis=alt.Axis(
                    labelExpr="replace(format(datum.value, ',.0f'), /,/g, '.')",
                    labelColor=T["ikincil"],
                    gridColor=T["cizgi"],
                ),
            ),
            color=alt.Color(
                "senaryo:N", sort=None, title=None,
                scale=alt.Scale(range=T["seri"]),
                legend=alt.Legend(orient="top", labelColor=T["murekkep"]),
            ),
            tooltip=["senaryo:N", "Etki oranı:N", "Net fayda:N"],
        )
        .properties(height=320)
        .configure_view(strokeWidth=0)
        .configure(background="transparent")
    )
    st.altair_chart(duy_chart, width="stretch")
