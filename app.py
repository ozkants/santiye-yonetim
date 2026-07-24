# -*- coding: utf-8 -*-
"""
app.py
=======
Şantiye Yönetim ve İş Programı Hesaplama Uygulaması - Ana Arayüz (Streamlit)

Bu dosya; calculator.py (hesap motoru) ve calendar_engine.py (takvim motoru)
modüllerini bir araya getirerek kullanıcıya interaktif bir arayüz sunar:

    - Sol kenar çubuğundan başlangıç tarihi, Pazar/Cumartesi ve resmi tatil
      tercihleri ile tüm proje/ekip parametreleri değiştirilebilir.
    - Her değişiklik anında (Streamlit'in reaktif yapısı sayesinde) yeniden
      hesaplanır; ayrı bir "Hesapla" butonuna gerek yoktur.
    - Toplam çalışma günü ve projenin gerçek bitiş tarihi büyük kartlarla
      öne çıkarılır.
    - Excel'deki "İş Programı" sayfasındaki gün/hafta matrisi, kullanıcının
      seçtiği başlangıç tarihi ve takvim filtrelerine göre gerçek takvim
      tarihleriyle (DD.MM.YYYY) yeniden üretilir.
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
from typing import Dict, List, Sequence, Tuple

import pandas as pd
import plotly.express as px
import streamlit as st

from calculator import ProjeGirdileri, ProjeHesaplayici, ASAMA_SIRASI, AsamaSonucu
from calendar_engine import TakvimAyarlari, TakvimMotoru, AsamaTakvimi, hesapla_bitis_tarihi

VARSAYILAN_EXCEL_ADI = "Talha SEL-İş Programı Cetveli 1.xlsx"

# Her iş kalemi için sabit bir renk (Genel Bakış grafiği ve Gantt matrisinde
# aynı iş kalemi hep aynı renkle gösterilsin diye).
RENK_PALETI: Dict[str, str] = {
    "Kasa Hafriyatı": "#4C78A8",
    "Kaya Dolgu": "#F58518",
    "Alt Temel (2 Kat)": "#54A24B",
    "Temel (Tek Kat)": "#E45756",
    "Bitümlü Temel (3kat)": "#72B7B2",
    "Emercensi Pist Başı Beton Serimi": "#EECA3B",
    "Binder Aşınma Tabakası": "#B279A2",
}

st.set_page_config(
    page_title="Şantiye Yönetim ve İş Programı Hesaplama",
    page_icon="🏗️",
    layout="wide",
)

# PWA desteği: manifest + tema rengi + ana ekran ikonu.
# (static/ klasörü .streamlit/config.toml içinde enableStaticServing=true ile
# "app/static/..." yolundan servis edilir; bkz. README.md "PWA / APK" bölümü.)
st.markdown(
    """
    <link rel="manifest" href="app/static/manifest.json">
    <meta name="theme-color" content="#1f6feb">
    <link rel="apple-touch-icon" href="app/static/icons/icon-192.png">
    <meta name="mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-capable" content="yes">
    <meta name="apple-mobile-web-app-title" content="Şantiye Yönetim">
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# YARDIMCI FONKSİYONLAR
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner=False)
def _varsayilan_girdileri_yukle() -> ProjeGirdileri:
    """Kaynak Excel dosyası mevcutsa oradan, değilse hard-code varsayılanlardan yükler."""
    dosya_yolu = Path(__file__).parent / VARSAYILAN_EXCEL_ADI
    if dosya_yolu.exists():
        try:
            return ProjeGirdileri.excelden_yukle(dosya_yolu)
        except Exception:
            pass
    return ProjeGirdileri()


def buyuk_kart(baslik: str, deger: str, alt_yazi: str = "", renk: str = "#1f6feb") -> None:
    """Toplam gün / bitiş tarihi gibi kritik bilgileri büyük, dikkat çekici
    bir kart olarak ekrana basar."""
    st.markdown(
        f"""
        <div style="
            background: linear-gradient(135deg, {renk} 0%, {renk}99 100%);
            border-radius: 18px;
            padding: 26px 22px;
            text-align: center;
            box-shadow: 0 6px 18px rgba(0,0,0,0.18);
            margin-bottom: 12px;
        ">
            <div style="color: rgba(255,255,255,0.88); font-size: 14px; font-weight: 700;
                        letter-spacing: 1px; text-transform: uppercase;">{baslik}</div>
            <div style="color: white; font-size: 40px; font-weight: 800; margin-top: 8px;
                        line-height: 1.1;">{deger}</div>
            <div style="color: rgba(255,255,255,0.85); font-size: 13.5px; margin-top: 6px;">{alt_yazi}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def hero_bitis_banner(baslangic: date, bitis: date, toplam_gun: int, toplam_hafta: int) -> None:
    """Şantiye ekibinin tek bakışta göreceği, tam genişlikte, çok büyük ve
    net proje bitiş tarihi banner'ı."""
    gun_adlari = {
        "Monday": "Pazartesi", "Tuesday": "Salı", "Wednesday": "Çarşamba",
        "Thursday": "Perşembe", "Friday": "Cuma", "Saturday": "Cumartesi", "Sunday": "Pazar",
    }
    bitis_gunu_tr = gun_adlari.get(bitis.strftime("%A"), bitis.strftime("%A"))
    st.markdown(
        f"""
        <div style="
            background: linear-gradient(120deg, #0f2027 0%, #203a43 45%, #2c5364 100%);
            border-radius: 22px;
            padding: 34px 30px;
            text-align: center;
            box-shadow: 0 10px 28px rgba(0,0,0,0.28);
            margin-bottom: 22px;
        ">
            <div style="color:#9fd3ff; font-size:16px; font-weight:700; letter-spacing:2px; text-transform:uppercase;">
                🏁 PROJE TESLİM (BİTİŞ) TARİHİ
            </div>
            <div style="color:white; font-size:64px; font-weight:900; margin-top:10px; line-height:1;">
                {bitis.strftime('%d.%m.%Y')}
            </div>
            <div style="color:#c9e6ff; font-size:16px; margin-top:10px;">
                {bitis_gunu_tr} &nbsp;·&nbsp; Başlangıç: {baslangic.strftime('%d.%m.%Y')} &nbsp;·&nbsp;
                Toplam {toplam_gun} iş günü (≈ {toplam_hafta} hafta)
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def sidebar_girdilerini_olustur(varsayilan: ProjeGirdileri) -> Tuple[ProjeGirdileri, TakvimAyarlari, date]:
    """Sol kenar çubuğundaki tüm girdi bileşenlerini oluşturur ve güncel
    ProjeGirdileri / TakvimAyarlari / başlangıç tarihini döndürür."""

    st.sidebar.title("🏗️ Proje Ayarları")
    st.sidebar.caption("Herhangi bir değeri değiştirdiğinizde sonuçlar anında güncellenir.")

    with st.sidebar.expander("📅 Takvim Ayarları", expanded=True):
        baslangic_tarihi = st.date_input("Proje Başlangıç Tarihi", value=date.today())
        pazar_tatil = st.checkbox(
            "Pazar Günlerini Tatil Say", value=True,
            help="İşaretliyse Pazar günleri iş gününden hariç tutulur (çalışılmaz).",
        )
        cumartesi_tatil = st.checkbox(
            "Cumartesi Günlerini Tatil Say", value=False,
            help="İşaretliyse Cumartesi günleri de iş gününden hariç tutulur.",
        )
        resmi_tatil_haric = st.checkbox(
            "Resmi Tatilleri Hariç Tut", value=True,
            help="İşaretliyse Türkiye resmi ve dini bayram tatilleri iş gününden hariç tutulur.",
        )
        arife_tam_tatil = st.checkbox("Arife Günlerini Tam Tatil Say", value=False)

    ayarlar = TakvimAyarlari(
        pazar_calisilir_mi=not pazar_tatil,
        cumartesi_calisilir_mi=not cumartesi_tatil,
        resmi_tatillerde_calisilir_mi=not resmi_tatil_haric,
        arifeyi_tam_tatil_say=arife_tam_tatil,
    )

    with st.sidebar.expander("📏 Genel Proje Ölçüleri"):
        proje_uzunlugu_asfalt = st.number_input(
            "Proje Uzunluğu (m) - Asfalt", value=float(varsayilan.proje_uzunlugu_asfalt), step=10.0)
        proje_genisligi_asfalt = st.number_input(
            "Proje Genişliği (m) - Asfalt", value=float(varsayilan.proje_genisligi_asfalt), step=1.0)
        toplam_asma_sahasi = st.number_input(
            "Toplam Aşma Sahası Uzunluğu (m)", value=float(varsayilan.toplam_asma_sahasi_uzunlugu), step=10.0)
        finisher_genisligi = st.number_input(
            "Finişer Genişliği (m)", value=float(varsayilan.finisher_genisligi), step=0.5)
        proje_uzunlugu_beton = st.number_input(
            "Proje Uzunluğu (m) - Beton", value=float(varsayilan.proje_uzunlugu_beton), step=5.0)
        proje_genisligi_beton = st.number_input(
            "Proje Genişliği (m) - Beton", value=float(varsayilan.proje_genisligi_beton), step=1.0)

    with st.sidebar.expander("1️⃣ Kasa Hafriyatı Ekibi"):
        kasa_ekskavator = st.number_input("Ekskavatör (adet)", min_value=1, value=varsayilan.kasa_ekskavator_adet, step=1)
        kasa_dozer = st.number_input("Dozer (adet)", min_value=1, value=varsayilan.kasa_dozer_adet, step=1)

    with st.sidebar.expander("2️⃣ Kaya Dolgu Ekibi"):
        kaya_loder = st.number_input("Loder (adet)", min_value=1, value=varsayilan.kaya_loder_adet, step=1, key="kaya_loder")

    with st.sidebar.expander("3️⃣ Alt Temel - Temel"):
        at_finisher = st.number_input("Finişer (adet)", min_value=1, value=varsayilan.at_finisher_adet, step=1, key="at_finisher")
        alt_temel_kalinlik = st.number_input(
            "Alt Temel Serim Kalınlığı (m, tek kat)", value=float(varsayilan.alt_temel_serim_kalinligi),
            step=0.01, format="%.2f")
        alt_temel_yogunluk = st.number_input(
            "Alt Temel Malzeme Yoğunluğu (t/m³)", value=float(varsayilan.alt_temel_malzeme_yogunlugu), step=0.1)
        temel_kalinlik = st.number_input(
            "Temel Serim Kalınlığı (m)", value=float(varsayilan.temel_serim_kalinligi), step=0.01, format="%.2f")
        temel_yogunluk = st.number_input(
            "Temel Malzeme Yoğunluğu (t/m³)", value=float(varsayilan.temel_malzeme_yogunlugu), step=0.1)

    with st.sidebar.expander("4️⃣ Bitümlü Temel"):
        bt_finisher = st.number_input("Finişer (adet)", min_value=1, value=varsayilan.bt_finisher_adet, step=1, key="bt_finisher")
        bt_plent = st.number_input("Plent (adet)", min_value=1, value=varsayilan.bt_plent_adet, step=1, key="bt_plent")
        bitumlu_kalinlik = st.number_input(
            "Serim Kalınlığı (m, tek kat)", value=float(varsayilan.bitumlu_serim_kalinligi), step=0.01,
            format="%.2f", key="bitumlu_kalinlik")
        bitumlu_kapasite = st.number_input(
            "Plent Üretim Kapasitesi (t)", value=float(varsayilan.bitumlu_plent_kapasitesi), step=10.0)
        bitumlu_yogunluk = st.number_input(
            "Malzeme Yoğunluğu (t/m³)", value=float(varsayilan.bitumlu_malzeme_yogunlugu), step=0.1,
            key="bitumlu_yogunluk")

    with st.sidebar.expander("5️⃣ Beton Serimi (Emergency Pist)"):
        beton_finisher = st.number_input("Finişer (adet)", min_value=1, value=varsayilan.beton_finisher_adet, step=1, key="beton_finisher")
        beton_kalinlik = st.number_input(
            "Serim Kalınlığı (m)", value=float(varsayilan.beton_serim_kalinligi), step=0.01, format="%.2f",
            key="beton_kalinlik")
        beton_yogunluk = st.number_input(
            "Malzeme Yoğunluğu (t/m³)", value=float(varsayilan.beton_malzeme_yogunlugu), step=0.1,
            key="beton_yogunluk")
        beton_priz = st.number_input(
            "Beton Prizi Min. Bekleme Süresi (gün)", value=float(varsayilan.beton_prizi_bekleme_gun), step=1.0)

    with st.sidebar.expander("6️⃣ Binder - Aşınma Tabakası"):
        ba_finisher = st.number_input("Finişer (adet)", min_value=1, value=varsayilan.ba_finisher_adet, step=1, key="ba_finisher")
        ba_plent = st.number_input("Plent (adet)", min_value=1, value=varsayilan.ba_plent_adet, step=1, key="ba_plent")
        binder_genislik = st.number_input(
            "Proje Genişliği (m)", value=float(varsayilan.binder_proje_genisligi), step=1.0, key="binder_genislik")
        binder_kalinlik = st.number_input(
            "Serim Kalınlığı (m, Binder+Aşınma)", value=float(varsayilan.binder_serim_kalinligi), step=0.01,
            format="%.2f", key="binder_kalinlik")
        binder_kapasite = st.number_input(
            "Plent Üretim Kapasitesi (t)", value=float(varsayilan.binder_plent_kapasitesi), step=10.0,
            key="binder_kapasite")
        binder_yogunluk = st.number_input(
            "Malzeme Yoğunluğu (t/m³)", value=float(varsayilan.binder_malzeme_yogunlugu), step=0.1,
            key="binder_yogunluk")

    girdi = ProjeGirdileri(
        proje_uzunlugu_asfalt=proje_uzunlugu_asfalt,
        proje_genisligi_asfalt=proje_genisligi_asfalt,
        toplam_asma_sahasi_uzunlugu=toplam_asma_sahasi,
        finisher_genisligi=finisher_genisligi,
        proje_uzunlugu_beton=proje_uzunlugu_beton,
        proje_genisligi_beton=proje_genisligi_beton,
        kasa_ekskavator_adet=int(kasa_ekskavator),
        kasa_dozer_adet=int(kasa_dozer),
        kaya_loder_adet=int(kaya_loder),
        at_finisher_adet=int(at_finisher),
        alt_temel_serim_kalinligi=alt_temel_kalinlik,
        alt_temel_malzeme_yogunlugu=alt_temel_yogunluk,
        temel_serim_kalinligi=temel_kalinlik,
        temel_malzeme_yogunlugu=temel_yogunluk,
        bt_finisher_adet=int(bt_finisher),
        bt_plent_adet=int(bt_plent),
        bitumlu_serim_kalinligi=bitumlu_kalinlik,
        bitumlu_plent_kapasitesi=bitumlu_kapasite,
        bitumlu_malzeme_yogunlugu=bitumlu_yogunluk,
        beton_finisher_adet=int(beton_finisher),
        beton_serim_kalinligi=beton_kalinlik,
        beton_malzeme_yogunlugu=beton_yogunluk,
        beton_prizi_bekleme_gun=beton_priz,
        ba_finisher_adet=int(ba_finisher),
        ba_plent_adet=int(ba_plent),
        binder_proje_genisligi=binder_genislik,
        binder_serim_kalinligi=binder_kalinlik,
        binder_plent_kapasitesi=binder_kapasite,
        binder_malzeme_yogunlugu=binder_yogunluk,
    )

    return girdi, ayarlar, baslangic_tarihi


def gantt_grafigi_olustur(program: Sequence[AsamaTakvimi]):
    """Plotly ile modern, görsel bir Gantt (zaman çizelgesi) grafiği üretir."""
    veri = [
        {
            "İş Kalemi": a.isim,
            "Başlangıç": a.baslangic_tarihi,
            "Bitiş": a.bitis_tarihi + timedelta(days=1),  # px.timeline bitişi hariç tutar
            "Süre (Gün)": a.sure_gun,
            "Etiket": f"{a.sure_gun} gün",
        }
        for a in program
    ]
    df = pd.DataFrame(veri)
    fig = px.timeline(
        df, x_start="Başlangıç", x_end="Bitiş", y="İş Kalemi", color="İş Kalemi",
        text="Etiket", color_discrete_map=RENK_PALETI,
    )
    fig.update_yaxes(autorange="reversed", title=None)
    fig.update_xaxes(title=None, tickformat="%d.%m.%Y")
    fig.update_traces(textposition="inside", insidetextanchor="middle")
    fig.update_layout(showlegend=False, height=320, margin=dict(l=10, r=10, t=20, b=10))
    return fig


def hafta_araliklarini_olustur(baslangic: date, bitis: date) -> List[Tuple[date, date]]:
    araliklar: List[Tuple[date, date]] = []
    gun = baslangic
    while gun <= bitis:
        hafta_bitis = min(gun + timedelta(days=6), bitis)
        araliklar.append((gun, hafta_bitis))
        gun = hafta_bitis + timedelta(days=1)
    return araliklar


def _stil_uygula(satir: pd.Series, isaretci: str, off_gun_isaretci: str) -> List[str]:
    renk = RENK_PALETI.get(satir.name, "#1f6feb")
    stiller = []
    for deger in satir:
        if deger == isaretci:
            stiller.append(f"background-color:{renk}; color:{renk}; text-align:center; border-radius:3px;")
        elif deger == off_gun_isaretci:
            stiller.append("background-color:#e9ecef; color:#e9ecef; text-align:center;")
        else:
            stiller.append("background-color:#ffffff; text-align:center;")
    return stiller


def haftalik_gantt_tablosu(program: Sequence[AsamaTakvimi], baslangic: date, bitis: date):
    """Excel'deki 'İş Programı' sayfasının hafta-bazlı matrisinin, gerçek
    takvim tarihleriyle üretilmiş karşılığı."""
    araliklar = hafta_araliklarini_olustur(baslangic, bitis)
    kolonlar = [f"{b.strftime('%d.%m.%Y')} - {s.strftime('%d.%m.%Y')}" for b, s in araliklar]

    veri: Dict[str, List[str]] = {}
    for asama in program:
        calisma_gunleri = set(asama.calisilan_gunler)
        satir = []
        for hafta_bas, hafta_son in araliklar:
            gun_sayisi = (hafta_son - hafta_bas).days + 1
            aktif = any((hafta_bas + timedelta(days=i)) in calisma_gunleri for i in range(gun_sayisi))
            satir.append("●" if aktif else "")
        veri[asama.isim] = satir

    df = pd.DataFrame(veri, index=kolonlar).T
    return df.style.apply(lambda s: _stil_uygula(s, "●", "×"), axis=1)


def gunluk_gantt_tablosu(program: Sequence[AsamaTakvimi], motor: TakvimMotoru, baslangic: date, bitis: date):
    """Aynı matrisin, her sütunun tek bir takvim gününe karşılık geldiği
    (DD.MM.YY) günlük çözünürlüklü hâli."""
    gunler = []
    gun = baslangic
    while gun <= bitis:
        gunler.append(gun)
        gun += timedelta(days=1)
    kolonlar = [g.strftime("%d.%m.%Y") for g in gunler]

    veri: Dict[str, List[str]] = {}
    for asama in program:
        calisma_gunleri = set(asama.calisilan_gunler)
        satir = []
        for g in gunler:
            if g in calisma_gunleri:
                satir.append("●")
            elif not motor.is_gunu_mu(g):
                satir.append("×")
            else:
                satir.append("")
        veri[asama.isim] = satir

    df = pd.DataFrame(veri, index=kolonlar).T
    return df.style.apply(lambda s: _stil_uygula(s, "●", "×"), axis=1)


# ---------------------------------------------------------------------------
# ANA UYGULAMA
# ---------------------------------------------------------------------------

def main() -> None:
    st.title("🏗️ Şantiye Yönetim ve İş Programı Hesaplama Uygulaması")
    st.caption("Talha SEL - İş Programı Cetveli baz alınarak geliştirilmiştir · Tüm hesaplamalar gerçek zamanlı yapılır.")

    varsayilan = _varsayilan_girdileri_yukle()
    girdi, ayarlar, baslangic_tarihi = sidebar_girdilerini_olustur(varsayilan)

    hesaplayici = ProjeHesaplayici(girdi)
    asamalar: List[AsamaSonucu] = hesaplayici.program_sirasi()

    motor = TakvimMotoru(ayarlar)
    takvim_girdisi = [(a.isim, a.toplam_gun) for a in asamalar]
    program: List[AsamaTakvimi] = motor.program_olustur(baslangic_tarihi, takvim_girdisi)

    ozet = hesaplayici.proje_ozeti()
    proje_bitis = motor.proje_bitis_ozeti(program)
    gercek_baslangic = program[0].baslangic_tarihi if program else baslangic_tarihi

    # Toplam iş gününü, tek satırlık calendar_engine.hesapla_bitis_tarihi()
    # yardımcı fonksiyonuyla da bağımsız olarak hesaplayıp doğruluyoruz;
    # aşama aşama üretilen takvimle (program_olustur) birebir aynı sonucu verir.
    dogrulama_bitis = hesapla_bitis_tarihi(
        baslangic_tarihi=baslangic_tarihi,
        toplam_gun=ozet["toplam_gun"],
        exclude_sundays=not ayarlar.pazar_calisilir_mi,
        exclude_holidays=not ayarlar.resmi_tatillerde_calisilir_mi,
        exclude_saturdays=not ayarlar.cumartesi_calisilir_mi,
    )
    assert dogrulama_bitis == proje_bitis, "Takvim hesaplamaları arasında tutarsızlık tespit edildi."

    # -- BÜYÜK BİTİŞ TARİHİ BANNER'I ----------------------------------------
    if proje_bitis:
        hero_bitis_banner(gercek_baslangic, proje_bitis, ozet["toplam_gun"], ozet["toplam_hafta"])

    # -- ÖZET KARTLARI -------------------------------------------------------
    kart1, kart2, kart3 = st.columns(3)
    with kart1:
        buyuk_kart("Toplam Çalışma Günü", f"{ozet['toplam_gun']} gün", f"≈ {ozet['toplam_hafta']} hafta", "#1f6feb")
    with kart2:
        buyuk_kart("Proje Başlangıç Tarihi", gercek_baslangic.strftime("%d.%m.%Y"),
                    gercek_baslangic.strftime("%A"), "#2ca02c")
    with kart3:
        buyuk_kart("Toplam Şerit Sayısı", f"{ozet['toplam_serit_sayisi']}", "adet", "#9467bd")

    st.divider()

    sekme_genel, sekme_program, sekme_takvim, sekme_ekip = st.tabs(
        ["📊 Genel Bakış", "📋 Program Tablosu", "🗓️ Takvim Matrisi (Excel Görünümü)", "👷 Ekip ve Ara Hesaplar"]
    )

    with sekme_genel:
        st.subheader("Görsel Zaman Çizelgesi (Gantt)")
        st.plotly_chart(gantt_grafigi_olustur(program), width='stretch')

    with sekme_program:
        st.subheader("📋 İş Programı")
        tablo = pd.DataFrame(
            [
                {
                    "S/N": i + 1,
                    "İşin Adı": asama.isim,
                    "Süre (Gün)": asama.sure_gun,
                    "Süre (Hafta)": asama.hafta_sayisi,
                    "Başlangıç Tarihi": asama.baslangic_tarihi.strftime("%d.%m.%Y"),
                    "Bitiş Tarihi": asama.bitis_tarihi.strftime("%d.%m.%Y"),
                }
                for i, asama in enumerate(program)
            ]
        )
        st.dataframe(tablo, width='stretch', hide_index=True)
        st.download_button(
            "⬇️ Tabloyu CSV Olarak İndir",
            data=tablo.to_csv(index=False).encode("utf-8-sig"),
            file_name="is_programi.csv",
            mime="text/csv",
        )

    with sekme_takvim:
        st.subheader("🗓️ Takvim Matrisi")
        st.caption(
            "Excel'deki 'İş Programı' sayfasındaki hafta matrisinin, seçtiğiniz başlangıç "
            "tarihi ve takvim filtrelerine göre gerçek tarihlerle yeniden üretilmiş hâli. "
            "● = ilgili iş kaleminin çalıştığı gün/hafta, × = hafta sonu/resmi tatil (çalışılmayan gün)."
        )
        gorunum = st.radio("Görünüm Sıklığı", ["Haftalık", "Günlük"], horizontal=True)

        if proje_bitis:
            if gorunum == "Haftalık":
                st.dataframe(
                    haftalik_gantt_tablosu(program, gercek_baslangic, proje_bitis),
                    width='stretch',
                )
            else:
                toplam_takvim_gunu = (proje_bitis - gercek_baslangic).days + 1
                if toplam_takvim_gunu > 200:
                    st.info(
                        f"Proje {toplam_takvim_gunu} takvim günü sürdüğü için günlük tablo çok geniş "
                        "olacaktır; yatay kaydırma çubuğunu kullanabilir veya Haftalık görünümü tercih edebilirsiniz."
                    )
                st.dataframe(
                    gunluk_gantt_tablosu(program, motor, gercek_baslangic, proje_bitis),
                    width='stretch',
                )

    with sekme_ekip:
        st.subheader("👷 Ekip / Ekipman Detayları")
        for asama in asamalar:
            with st.expander(f"{asama.isim}  —  {asama.toplam_gun} gün  |  {asama.toplam_personel} personel"):
                ekip_tablosu = pd.DataFrame(
                    [{"Ekipman": u.ad, "Adet": u.adet, "Personel": u.personel} for u in asama.ekip]
                )
                st.dataframe(ekip_tablosu, width='stretch', hide_index=True)
                if asama.ara_hesaplar:
                    st.caption("Ara Hesaplar")
                    st.json(asama.ara_hesaplar)


if __name__ == "__main__":
    main()
