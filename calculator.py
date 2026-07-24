# -*- coding: utf-8 -*-
"""
calculator.py
==============
Şantiye Yönetim ve İş Programı Hesaplama Uygulaması - Hesaplama Motoru

Bu modül, "Talha SEL - İş Programı Cetveli 1.xlsx" dosyasındaki 3 sayfayı
(Veri-Süre / Ekip Sayısı-İş İlerlemesi / İş Programı) ve bu sayfalardaki TÜM
formülleri birebir Python'a taşır:

    - ExcelVeriOkuyucu : Excel dosyasındaki ham verileri ve formül sonuçlarını
      okuyup doğrulama/varsayılan değer kaynağı olarak kullanılabilecek
      yapılara dönüştürür.
    - ProjeGirdileri   : Kullanıcının değiştirebileceği tüm parametreleri
      (proje uzunluğu/genişliği, serim kalınlıkları, malzeme yoğunlukları,
      ekip/makine adetleri vb.) tutan dinamik girdi seti.
    - ProjeHesaplayici : Excel'deki her hücrenin formülünü, ProjeGirdileri
      içindeki güncel değerlerle yeniden hesaplayan motor.

Her hesap fonksiyonunun yanında, kaynağı olan Excel hücre adresi/sayfası
yorum olarak belirtilmiştir; böylece Excel ile Python sonuçları birebir
karşılaştırılabilir.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import openpyxl


# ---------------------------------------------------------------------------
# 0) ORTAK YARDIMCI FONKSİYONLAR
# ---------------------------------------------------------------------------

def excel_roundup(sayi: float, basamak: int = 0) -> float:
    """Excel'deki ROUNDUP() fonksiyonunun birebir karşılığı.

    ROUNDUP, sayıyı her zaman sıfırdan uzağa yuvarlar (pozitif sayılarda
    yukarı, negatiflerde aşağı). `basamak` ondalık basamak sayısıdır
    (Excel'deki tüm formüllerde 0 kullanılmıştır, yani tam sayıya yuvarlama).
    """
    if sayi is None:
        raise ValueError("excel_roundup: sayi None olamaz.")

    faktor = 10 ** basamak
    deger = sayi * faktor
    # Kayan nokta hassasiyet hatalarını (ör. 8.999999999998) telafi etmek için
    # çok küçük bir toleransla yuvarlama yapılır.
    deger = round(deger, 9)
    sonuc = math.ceil(deger) if deger >= 0 else math.floor(deger)
    return sonuc / faktor


def excel_roundup_int(sayi: float, basamak: int = 0) -> int:
    """excel_roundup() sonucunu tam sayı (int) olarak döndürür."""
    return int(excel_roundup(sayi, basamak))


# ---------------------------------------------------------------------------
# 1) EXCEL VERİ OKUYUCU
# ---------------------------------------------------------------------------

class ExcelVeriOkuyucu:
    """Kaynak Excel dosyasındaki (Veri-Süre / Ekip Sayısı-İş İlerlemesi /
    İş Programı) sayfalarını eksiksiz biçimde okur.

    Bu sınıf iki amaca hizmet eder:
        1. Uygulama arayüzünde "orijinal Excel verisi" referans olarak
           gösterilebilsin (şeffaflık / doğrulama).
        2. ProjeGirdileri.excelden_yukle() ile varsayılan parametrelerin
           doğrudan Excel dosyasından (hard-code yerine) beslenmesi
           sağlanabilsin.
    """

    SAYFA_VERI_SURE = "Veri-Süre"
    SAYFA_EKIP = "Ekip Sayısı-İş İlerlemesi"
    SAYFA_IS_PROGRAMI = "İş Programı"

    ZORUNLU_SAYFALAR = (SAYFA_VERI_SURE, SAYFA_EKIP, SAYFA_IS_PROGRAMI)

    def __init__(self, dosya_yolu: Union[str, Path]):
        self.dosya_yolu = Path(dosya_yolu)
        if not self.dosya_yolu.exists():
            raise FileNotFoundError(f"Excel dosyası bulunamadı: {self.dosya_yolu}")

        # data_only=True -> formüllerin son hesaplanmış (cache'lenmiş) değerlerini okur.
        self._wb = openpyxl.load_workbook(self.dosya_yolu, data_only=True)

        eksik = [s for s in self.ZORUNLU_SAYFALAR if s not in self._wb.sheetnames]
        if eksik:
            raise ValueError(
                "Excel dosyasında beklenen sayfalar eksik: "
                f"{eksik}. Mevcut sayfalar: {self._wb.sheetnames}"
            )

    # -- genel amaçlı ham okuma -------------------------------------------

    def sayfa_adlari(self) -> List[str]:
        return list(self._wb.sheetnames)

    def sayfa_ham_veri(self, sayfa_adi: str) -> Dict[str, Any]:
        """Bir sayfadaki tüm dolu hücreleri {koordinat: değer} olarak döndürür.
        Bu, Excel'deki 'tüm verilerin eksiksiz okunması' gereksinimini
        (yerleşim bağımsız) genel biçimde karşılar.
        """
        ws = self._wb[sayfa_adi]
        veri: Dict[str, Any] = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    veri[cell.coordinate] = cell.value
        return veri

    def tum_sayfalari_ham_oku(self) -> Dict[str, Dict[str, Any]]:
        return {sayfa: self.sayfa_ham_veri(sayfa) for sayfa in self.sayfa_adlari()}

    # -- yapılandırılmış okuma (bilinen yerleşime göre) --------------------

    def veri_sure_oku(self) -> Dict[str, Any]:
        """'Veri-Süre' sayfasındaki proje verilerini ve aşama sürelerini okur."""
        ws = self._wb[self.SAYFA_VERI_SURE]

        proje_verileri = {
            "proje_uzunlugu_asfalt": ws["C3"].value,
            "proje_genisligi_asfalt": ws["C4"].value,
            "toplam_asma_sahasi_uzunlugu": ws["C5"].value,
            "finisher_genisligi": ws["C6"].value,
            "proje_uzunlugu_beton": ws["C7"].value,
            "proje_genisligi_beton": ws["C8"].value,
            "toplam_serit_sayisi": ws["C9"].value,
        }

        asamalar = []
        satir = 3
        while ws.cell(row=satir, column=5).value is not None:  # E sütunu
            isim = ws.cell(row=satir, column=5).value
            if str(isim).strip().lower() == "toplam gün":
                break
            gun = ws.cell(row=satir, column=6).value  # F sütunu
            asamalar.append({"isim": str(isim).strip(), "gun": gun})
            satir += 1

        toplam_gun = ws["F10"].value

        return {
            "proje_verileri": proje_verileri,
            "asamalar": asamalar,
            "toplam_gun": toplam_gun,
        }

    def ekip_is_ilerlemesi_oku(self) -> Dict[str, Any]:
        """'Ekip Sayısı-İş İlerlemesi' sayfasındaki tüm ekip/makine ve ara
        hesap verilerini, sayfadaki blok başlıklarına göre gruplandırarak okur.
        """
        ws = self._wb[self.SAYFA_EKIP]

        def hucre(koord: str):
            return ws[koord].value

        return {
            "kasa_hafriyati": {
                "ekip": [
                    {"ad": hucre("B6"), "adet": hucre("C6"), "personel": hucre("D6")},
                    {"ad": hucre("B7"), "adet": hucre("C7"), "personel": hucre("D7")},
                    {"ad": hucre("B8"), "adet": hucre("C8"), "personel": hucre("D8")},
                    {"ad": hucre("B9"), "adet": hucre("C9"), "personel": hucre("D9")},
                ],
                "toplam_personel": hucre("D10"),
                "gunluk_ilerleme_m": hucre("D11"),
                "toplam_gun": hucre("D12"),
            },
            "kaya_dolgu": {
                "ekip": [
                    {"ad": hucre("B17"), "adet": hucre("C17"), "personel": hucre("D17")},
                    {"ad": hucre("B18"), "adet": hucre("C18"), "personel": hucre("D18")},
                    {"ad": hucre("B19"), "adet": hucre("C19"), "personel": hucre("D19")},
                    {"ad": hucre("B20"), "adet": hucre("C20"), "personel": hucre("D20")},
                    {"ad": hucre("B21"), "adet": hucre("C21"), "personel": hucre("D21")},
                ],
                "toplam_personel": hucre("D22"),
                "gunluk_ilerleme_m": hucre("D23"),
                "toplam_gun": hucre("D24"),
            },
            "alt_temel_temel": {
                "ekip": [
                    {"ad": hucre("B29"), "adet": hucre("C29"), "personel": hucre("D29")},
                    {"ad": hucre("B30"), "adet": hucre("C30"), "personel": hucre("D30")},
                    {"ad": hucre("B31"), "adet": hucre("C31"), "personel": hucre("D31")},
                    {"ad": hucre("B32"), "adet": hucre("C32"), "personel": hucre("D32")},
                    {"ad": hucre("B33"), "adet": hucre("C33"), "personel": hucre("D33")},
                ],
                "toplam_personel": hucre("D34"),
                "alt_temel": {
                    "serim_kalinligi": hucre("F27"),
                    "malzeme_yogunlugu": hucre("F28"),
                    "gunde_8saat_ilerleme_ton": hucre("F29"),
                    "tek_kat_gun": hucre("F30"),
                    "iki_kat_gun": hucre("F31"),
                    "asma_sahasi_gun": hucre("F32"),
                    "tek_kat_toplam_gun": hucre("F33"),
                    "iki_kat_toplam_gun": hucre("F34"),
                },
                "temel": {
                    "serim_kalinligi": hucre("H27"),
                    "malzeme_yogunlugu": hucre("H28"),
                    "gunde_8saat_ilerleme_ton": hucre("H29"),
                    "is_bitis_gun": hucre("H30"),
                    "asma_sahasi_gun": hucre("H31"),
                    "toplam_gun": hucre("H32"),
                },
            },
            "bitumlu_temel": {
                "ekip": [
                    {"ad": hucre("B39"), "adet": hucre("C39"), "personel": hucre("D39")},
                    {"ad": hucre("B40"), "adet": hucre("C40"), "personel": hucre("D40")},
                    {"ad": hucre("B41"), "adet": hucre("C41"), "personel": hucre("D41")},
                    {"ad": hucre("B42"), "adet": hucre("C42"), "personel": hucre("D42")},
                    {"ad": hucre("B43"), "adet": hucre("C43"), "personel": hucre("D43")},
                    {"ad": hucre("B44"), "adet": hucre("C44"), "personel": hucre("D44")},
                    {"ad": hucre("B45"), "adet": hucre("C45"), "personel": hucre("D45")},
                    {"ad": hucre("B46"), "adet": hucre("C46"), "personel": hucre("D46")},
                ],
                "toplam_personel": hucre("D47"),
                "serim_kalinligi": hucre("F37"),
                "plent_uretim_kapasitesi": hucre("F38"),
                "malzeme_yogunlugu": hucre("F39"),
                "toplam_serit_sayisi": hucre("F40"),
                "saatlik_ilerleme_ton": hucre("F41"),
                "gunluk_ilerleme_ton": hucre("F42"),
                "tek_kat_gun": hucre("F43"),
                "iki_kat_gun": hucre("F44"),
                "uc_kat_gun": hucre("F45"),
                "toplam_gun": hucre("F46"),
            },
            "beton_serimi": {
                "ekip": [
                    {"ad": hucre("B52"), "adet": hucre("C52"), "personel": hucre("D52")},
                    {"ad": hucre("B53"), "adet": hucre("C53"), "personel": hucre("D53")},
                    {"ad": hucre("B54"), "adet": hucre("C54"), "personel": hucre("D54")},
                    {"ad": hucre("B55"), "adet": hucre("C55"), "personel": hucre("D55")},
                    {"ad": hucre("B56"), "adet": hucre("C56"), "personel": hucre("D56")},
                    {"ad": hucre("B57"), "adet": hucre("C57"), "personel": hucre("D57")},
                    {"ad": hucre("B58"), "adet": hucre("C58"), "personel": hucre("D58")},
                ],
                "toplam_personel": hucre("D59"),
                "finisher_genisligi": hucre("F50"),
                "proje_genisligi": hucre("F51"),
                "proje_uzunlugu": hucre("F52"),
                "serim_kalinligi": hucre("F53"),
                "malzeme_yogunlugu": hucre("F54"),
                "toplam_serit_sayisi": hucre("F55"),
                "gunluk_ilerleme_m": hucre("F56"),
                "priz_bekleme_gun": hucre("F57"),
                "serim_gun": hucre("F58"),
                "toplam_gun": hucre("F59"),
            },
            "binder_asinma": {
                "ekip": [
                    {"ad": hucre("B64"), "adet": hucre("C64"), "personel": hucre("D64")},
                    {"ad": hucre("B65"), "adet": hucre("C65"), "personel": hucre("D65")},
                    {"ad": hucre("B66"), "adet": hucre("C66"), "personel": hucre("D66")},
                    {"ad": hucre("B67"), "adet": hucre("C67"), "personel": hucre("D67")},
                    {"ad": hucre("B68"), "adet": hucre("C68"), "personel": hucre("D68")},
                    {"ad": hucre("B69"), "adet": hucre("C69"), "personel": hucre("D69")},
                    {"ad": hucre("B70"), "adet": hucre("C70"), "personel": hucre("D70")},
                    {"ad": hucre("B71"), "adet": hucre("C71"), "personel": hucre("D71")},
                ],
                "toplam_personel": hucre("D72"),
                "proje_genisligi": hucre("F62"),
                "serim_kalinligi": hucre("F63"),
                "plent_uretim_kapasitesi": hucre("F64"),
                "malzeme_yogunlugu": hucre("F65"),
                "toplam_serit_sayisi": hucre("F66"),
                "saatlik_ilerleme_ton": hucre("F67"),
                "gunluk_ilerleme_ton": hucre("F68"),
                "binder_gun": hucre("F69"),
                "asinma_gun": hucre("F70"),
                "asma_sahasi_gun": hucre("F71"),
                "toplam_gun": hucre("F72"),
            },
        }

    def is_programi_oku(self) -> List[Dict[str, Any]]:
        """'İş Programı' sayfasındaki özet aşama listesini (S/N, iş adı,
        takvim günü/hafta) okur.
        """
        ws = self._wb[self.SAYFA_IS_PROGRAMI]
        sonuc = []
        satir = 5
        while ws.cell(row=satir, column=2).value is not None:  # B sütunu (S/N)
            sonuc.append({
                "sira": ws.cell(row=satir, column=2).value,
                "isim": ws.cell(row=satir, column=3).value,
                "hafta": ws.cell(row=satir, column=4).value,
            })
            satir += 1
        return sonuc

    def tum_veriyi_oku(self) -> Dict[str, Any]:
        """3 sayfadaki tüm yapılandırılmış veriyi tek seferde döndürür."""
        return {
            "dosya_yolu": str(self.dosya_yolu),
            "veri_sure": self.veri_sure_oku(),
            "ekip_is_ilerlemesi": self.ekip_is_ilerlemesi_oku(),
            "is_programi": self.is_programi_oku(),
        }


# ---------------------------------------------------------------------------
# 2) PROJE GİRDİLERİ (Kullanıcının değiştirebileceği tüm parametreler)
# ---------------------------------------------------------------------------

@dataclass
class ProjeGirdileri:
    """Excel'deki tüm giriş hücrelerinin (sarı/mavi girilebilir hücreler)
    Python karşılığı. Varsayılan değerler, kaynak Excel dosyasındaki
    mevcut değerlerle birebir aynıdır; ancak uygulama arayüzünden
    tamamen değiştirilebilir.
    """

    # ---- Genel Proje Verileri ('Veri-Süre' B3:C9) ----
    proje_uzunlugu_asfalt: float = 3000.0   # C3
    proje_genisligi_asfalt: float = 45.0    # C4
    toplam_asma_sahasi_uzunlugu: float = 640.0  # C5
    finisher_genisligi: float = 5.5         # C6
    proje_uzunlugu_beton: float = 155.0     # C7
    proje_genisligi_beton: float = 45.0     # C8

    # ---- 1) Kasa Hafriyatı Ekibi ('Ekip Sayısı-İş İlerlemesi' C6:C9) ----
    kasa_ekskavator_adet: int = 2
    kasa_dozer_adet: int = 1

    # ---- 2) Kaya Dolgu Ekibi (C17) ----
    kaya_loder_adet: int = 1

    # ---- 3) Alt Temel - Temel Ekibi (C29) + serim/yoğunluk (F27:H28) ----
    at_finisher_adet: int = 1
    alt_temel_serim_kalinligi: float = 0.18   # F27
    alt_temel_malzeme_yogunlugu: float = 1.7  # F28
    temel_serim_kalinligi: float = 0.25       # H27
    temel_malzeme_yogunlugu: float = 1.7      # H28

    # ---- 4) Bitümlü Temel Ekibi (C39) + iş ilerlemesi (F37:F39) ----
    bt_finisher_adet: int = 1
    bt_plent_adet: int = 1
    bitumlu_serim_kalinligi: float = 0.1     # F37
    bitumlu_plent_kapasitesi: float = 150.0  # F38
    bitumlu_malzeme_yogunlugu: float = 2.4   # F39

    # ---- 5) Emergency Pist Başı Beton Serimi Ekibi (C52) + F53:F57 ----
    beton_finisher_adet: int = 2
    beton_serim_kalinligi: float = 0.25      # F53
    beton_malzeme_yogunlugu: float = 1.8     # F54
    beton_prizi_bekleme_gun: float = 7.0     # F57

    # ---- 6) Binder-Aşınma Asfalt Tabakası Ekibi (C64) + F62:F65 ----
    ba_finisher_adet: int = 1
    ba_plent_adet: int = 1
    binder_proje_genisligi: float = 45.0     # F62 (Excel'de C4'ten bağımsız ayrı girilir)
    binder_serim_kalinligi: float = 0.1      # F63
    binder_plent_kapasitesi: float = 150.0   # F64
    binder_malzeme_yogunlugu: float = 2.4    # F65

    # -----------------------------------------------------------------
    @property
    def toplam_serit_sayisi(self) -> int:
        """'Veri-Süre'!C9 = ROUNDUP(C4/C6, 0)"""
        return excel_roundup_int(self.proje_genisligi_asfalt / self.finisher_genisligi)

    # -- Excel dosyasından dinamik yükleme --------------------------------
    @classmethod
    def excelden_yukle(cls, dosya_yolu: Union[str, Path]) -> "ProjeGirdileri":
        """Tüm varsayılan parametreleri doğrudan kaynak Excel dosyasından okur.

        Böylece hesaplama motoru, hard-code edilmiş sabitlere değil,
        gerçek referans dosyaya bağlı kalarak başlatılabilir.
        """
        okuyucu = ExcelVeriOkuyucu(dosya_yolu)
        vs = okuyucu.veri_sure_oku()["proje_verileri"]
        ekip = okuyucu.ekip_is_ilerlemesi_oku()

        return cls(
            proje_uzunlugu_asfalt=float(vs["proje_uzunlugu_asfalt"]),
            proje_genisligi_asfalt=float(vs["proje_genisligi_asfalt"]),
            toplam_asma_sahasi_uzunlugu=float(vs["toplam_asma_sahasi_uzunlugu"]),
            finisher_genisligi=float(vs["finisher_genisligi"]),
            proje_uzunlugu_beton=float(vs["proje_uzunlugu_beton"]),
            proje_genisligi_beton=float(vs["proje_genisligi_beton"]),

            kasa_ekskavator_adet=int(ekip["kasa_hafriyati"]["ekip"][0]["adet"]),
            kasa_dozer_adet=int(ekip["kasa_hafriyati"]["ekip"][1]["adet"]),

            kaya_loder_adet=int(ekip["kaya_dolgu"]["ekip"][0]["adet"]),

            at_finisher_adet=int(ekip["alt_temel_temel"]["ekip"][0]["adet"]),
            alt_temel_serim_kalinligi=float(ekip["alt_temel_temel"]["alt_temel"]["serim_kalinligi"]),
            alt_temel_malzeme_yogunlugu=float(ekip["alt_temel_temel"]["alt_temel"]["malzeme_yogunlugu"]),
            temel_serim_kalinligi=float(ekip["alt_temel_temel"]["temel"]["serim_kalinligi"]),
            temel_malzeme_yogunlugu=float(ekip["alt_temel_temel"]["temel"]["malzeme_yogunlugu"]),

            bt_finisher_adet=int(ekip["bitumlu_temel"]["ekip"][0]["adet"]),
            bt_plent_adet=int(ekip["bitumlu_temel"]["ekip"][7]["adet"]),
            bitumlu_serim_kalinligi=float(ekip["bitumlu_temel"]["serim_kalinligi"]),
            bitumlu_plent_kapasitesi=float(ekip["bitumlu_temel"]["plent_uretim_kapasitesi"]),
            bitumlu_malzeme_yogunlugu=float(ekip["bitumlu_temel"]["malzeme_yogunlugu"]),

            beton_finisher_adet=int(ekip["beton_serimi"]["ekip"][0]["adet"]),
            beton_serim_kalinligi=float(ekip["beton_serimi"]["serim_kalinligi"]),
            beton_malzeme_yogunlugu=float(ekip["beton_serimi"]["malzeme_yogunlugu"]),
            beton_prizi_bekleme_gun=float(ekip["beton_serimi"]["priz_bekleme_gun"]),

            ba_finisher_adet=int(ekip["binder_asinma"]["ekip"][0]["adet"]),
            ba_plent_adet=int(ekip["binder_asinma"]["ekip"][7]["adet"]),
            binder_proje_genisligi=float(ekip["binder_asinma"]["proje_genisligi"]),
            binder_serim_kalinligi=float(ekip["binder_asinma"]["serim_kalinligi"]),
            binder_plent_kapasitesi=float(ekip["binder_asinma"]["plent_uretim_kapasitesi"]),
            binder_malzeme_yogunlugu=float(ekip["binder_asinma"]["malzeme_yogunlugu"]),
        )

    def kopyala(self, **degisiklikler) -> "ProjeGirdileri":
        """Belirli alanları değiştirilmiş yeni bir ProjeGirdileri kopyası döndürür."""
        veri = asdict(self)
        veri.update(degisiklikler)
        return ProjeGirdileri(**veri)


# ---------------------------------------------------------------------------
# 3) SONUÇ YAPILARI
# ---------------------------------------------------------------------------

@dataclass
class EkipUyesi:
    """Bir iş kalemindeki tek bir makine/personel grubunu temsil eder."""
    ad: str
    adet: int
    personel: int


@dataclass
class AsamaSonucu:
    """Bir iş kaleminin (aşamanın) tam hesap sonucunu tutar."""
    isim: str
    ekip: List[EkipUyesi]
    toplam_personel: int
    ara_hesaplar: Dict[str, float]
    toplam_gun: int

    @property
    def hafta_sayisi(self) -> int:
        """Excel'deki 'İş Programı' sayfasının D sütunu: ROUNDUP(gün/7,0)."""
        return excel_roundup_int(self.toplam_gun / 7)


# ---------------------------------------------------------------------------
# 4) PROJE HESAPLAYICI (asıl hesap motoru)
# ---------------------------------------------------------------------------

# İş Programı sayfasındaki sıralama (Veri-Süre!E3:E9 ile birebir)
ASAMA_SIRASI: Tuple[str, ...] = (
    "Kasa Hafriyatı",
    "Kaya Dolgu",
    "Alt Temel (2 Kat)",
    "Temel (Tek Kat)",
    "Bitümlü Temel (3kat)",
    "Emercensi Pist Başı Beton Serimi",
    "Binder Aşınma Tabakası",
)


class ProjeHesaplayici:
    """Excel'deki tüm formülleri, ProjeGirdileri içindeki güncel parametrelerle
    yeniden hesaplayan ana motor. Her `hesapla_*` metodu, ilgili Excel
    hücresine (yorumlarda belirtilen) birebir karşılık gelir.
    """

    def __init__(self, girdi: Optional[ProjeGirdileri] = None):
        self.girdi = girdi or ProjeGirdileri()

    # ---- 1) KASA HAFRİYATI ------------------------------------------------
    def hesapla_kasa_hafriyati(self) -> AsamaSonucu:
        g = self.girdi

        ekskavator_adet = g.kasa_ekskavator_adet                      # C6
        dozer_adet = g.kasa_dozer_adet                                 # C7
        loder_adet = excel_roundup_int(ekskavator_adet / 2)            # C8 = ROUNDUP(C6/2,0)
        kamyon_adet = ekskavator_adet * 4                               # C9 = C6*4

        ekip = [
            EkipUyesi("Ekskavatör", ekskavator_adet, ekskavator_adet),  # D6=C6
            EkipUyesi("Dozer", dozer_adet, dozer_adet),                 # D7=C7
            EkipUyesi("Loder", loder_adet, loder_adet),                 # D8=C8
            EkipUyesi("Kamyon", kamyon_adet, kamyon_adet),              # D9=C9
        ]
        toplam_personel = sum(u.personel for u in ekip)                 # D10=SUM(D6:D9)

        gunluk_ilerleme_m = excel_roundup_int((toplam_personel * 75) / 12)   # D11
        toplam_gun = excel_roundup_int(g.proje_uzunlugu_asfalt / gunluk_ilerleme_m)  # D12

        return AsamaSonucu(
            isim="Kasa Hafriyatı",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={"Günlük İlerleme (m)": gunluk_ilerleme_m},
            toplam_gun=toplam_gun,
        )

    # ---- 2) KAYA DOLGU ------------------------------------------------------
    def hesapla_kaya_dolgu(self) -> AsamaSonucu:
        g = self.girdi

        loder_adet = g.kaya_loder_adet                       # C17
        kamyon_adet = loder_adet * 3                          # C18
        greyder_adet = loder_adet                             # C19
        dozer_adet = loder_adet                               # C20
        silindir_adet = loder_adet * 2                        # C21

        ekip = [
            EkipUyesi("Loder", loder_adet, loder_adet),
            EkipUyesi("Kamyon", kamyon_adet, kamyon_adet),
            EkipUyesi("Greyder", greyder_adet, greyder_adet),
            EkipUyesi("Dozer", dozer_adet, dozer_adet),
            EkipUyesi("Silindir", silindir_adet, silindir_adet),
        ]
        toplam_personel = sum(u.personel for u in ekip)         # D22

        gunluk_ilerleme_m = excel_roundup_int((toplam_personel * 75) / 8)   # D23
        toplam_gun = excel_roundup_int(g.proje_uzunlugu_asfalt / gunluk_ilerleme_m)  # D24

        return AsamaSonucu(
            isim="Kaya Dolgu",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={"Günlük İlerleme (m)": gunluk_ilerleme_m},
            toplam_gun=toplam_gun,
        )

    # ---- 3) ALT TEMEL - TEMEL ------------------------------------------------
    def hesapla_alt_temel_temel(self) -> Dict[str, Any]:
        """Alt Temel ve Temel iş kalemleri aynı ekibi paylaşır (Excel'deki
        B26:H34 bloğu). Bu yüzden tek metotta hesaplanıp, sonuçta iki ayrı
        AsamaSonucu (Alt Temel (2 Kat) ve Temel (Tek Kat)) üretilir.
        """
        g = self.girdi

        finisher_adet = g.at_finisher_adet          # C29
        kamyon_adet = finisher_adet * 6              # C30
        loder_adet = finisher_adet * 2               # C31
        sutanki_adet = finisher_adet * 3             # C32
        silindir_adet = finisher_adet * 3            # C33

        ekip = [
            EkipUyesi("Finişer", finisher_adet, finisher_adet * 4),  # D29=C29*4
            EkipUyesi("Kamyon", kamyon_adet, kamyon_adet),            # D30=C30
            EkipUyesi("Loder", loder_adet, loder_adet),               # D31=C31
            EkipUyesi("Su Tankı", sutanki_adet, sutanki_adet),        # D32=C32
            EkipUyesi("Silindir", silindir_adet, silindir_adet),      # D33=C33
        ]
        toplam_personel = sum(u.personel for u in ekip)  # D34

        uzunluk = g.proje_uzunlugu_asfalt
        genislik_finisher = g.finisher_genisligi
        serit = g.toplam_serit_sayisi
        asma_sahasi = g.toplam_asma_sahasi_uzunlugu

        # -- Alt Temel (F sütunu) --
        f27 = g.alt_temel_serim_kalinligi
        f28 = g.alt_temel_malzeme_yogunlugu
        # F29 = ROUNDUP((C3*F28*0.18*C6*0.18*D34*864)/(F27*18*4*1052),0)
        f29 = excel_roundup_int(
            (uzunluk * f28 * 0.18 * genislik_finisher * 0.18 * toplam_personel * 864)
            / (f27 * 18 * 4 * 1052)
        )
        f30 = excel_roundup_int((uzunluk / f29) * serit)          # F30
        f31 = f30 * 2                                              # F31 (iki kat)
        f32 = excel_roundup_int((f30 * asma_sahasi) / uzunluk)     # F32 (aşma sahası)
        f33 = f30 + f32                                             # F33 (tek kat toplam)
        f34 = f31 + f32                                             # F34 (iki kat toplam)

        # -- Temel (H sütunu) --
        h27 = g.temel_serim_kalinligi
        h28 = g.temel_malzeme_yogunlugu
        # H29 = ROUNDUP((C3*H28*0.18*C6*0.18*D34*624)/(H27*18*4*758),0)
        h29 = excel_roundup_int(
            (uzunluk * h28 * 0.18 * genislik_finisher * 0.18 * toplam_personel * 624)
            / (h27 * 18 * 4 * 758)
        )
        h30 = excel_roundup_int((uzunluk / h29) * serit)           # H30
        h31 = excel_roundup_int((h30 * asma_sahasi) / uzunluk)     # H31 (aşma sahası)
        h32 = h30 + h31                                             # H32 (toplam gün)

        alt_temel_sonucu = AsamaSonucu(
            isim="Alt Temel (2 Kat)",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={
                "Serim Kalınlığı (m, tek kat)": f27,
                "Malzeme Yoğunluğu (t/m3)": f28,
                "Günde 8 Saatte İlerlenebilecek Miktar (t)": f29,
                "Tek Kat İçin Gereken Süre (Gün)": f30,
                "İki Kat İçin Gereken Süre (Gün)": f31,
                "Aşma Sahası Bitiş Süresi (Gün)": f32,
                "Tek Kat İçin Toplam Gereken Gün": f33,
            },
            toplam_gun=f34,
        )

        temel_sonucu = AsamaSonucu(
            isim="Temel (Tek Kat)",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={
                "Serim Kalınlığı (m)": h27,
                "Malzeme Yoğunluğu (t/m3)": h28,
                "Günde 8 Saatte İlerlenebilecek Miktar (t)": h29,
                "İşin Bitmesi İçin Gereken Süre (Gün)": h30,
                "Aşma Sahası Bitiş Süresi (Gün)": h31,
            },
            toplam_gun=h32,
        )

        return {"alt_temel": alt_temel_sonucu, "temel": temel_sonucu}

    # ---- 4) BİTÜMLÜ TEMEL ------------------------------------------------
    def hesapla_bitumlu_temel(self) -> AsamaSonucu:
        g = self.girdi

        finisher_adet = g.bt_finisher_adet          # C39
        silindir_adet = finisher_adet * 3            # C40
        vabl_adet = finisher_adet * 4                # C41
        kamyon_adet = finisher_adet * 8               # C42
        sutanki_adet = finisher_adet                 # C43
        loder_adet = finisher_adet * 3                # C44
        bekoloder_adet = finisher_adet               # C45
        plent_adet = g.bt_plent_adet                  # C46

        ekip = [
            EkipUyesi("Finişer", finisher_adet, finisher_adet * 4),           # D39
            EkipUyesi("Silindir", silindir_adet, silindir_adet),               # D40
            EkipUyesi("Vabl", vabl_adet, vabl_adet),                           # D41
            EkipUyesi("Kamyon", kamyon_adet, kamyon_adet),                     # D42
            EkipUyesi("Su Tankı", sutanki_adet, sutanki_adet),                 # D43
            EkipUyesi("Loder", loder_adet, excel_roundup_int(loder_adet * (2 / 3))),  # D44
            EkipUyesi("Beko Loder", bekoloder_adet, bekoloder_adet),           # D45
            EkipUyesi("Plent", plent_adet, plent_adet * 4),                    # D46
        ]
        toplam_personel = sum(u.personel for u in ekip)  # D47

        uzunluk = g.proje_uzunlugu_asfalt
        genislik_finisher = g.finisher_genisligi
        f37 = g.bitumlu_serim_kalinligi
        f38 = g.bitumlu_plent_kapasitesi
        f39 = g.bitumlu_malzeme_yogunlugu

        # F40 = ROUNDUP(C4/C6,0)  (bu iş kalemi için ayrıca hesaplanan şerit sayısı)
        f40 = excel_roundup_int(g.proje_genisligi_asfalt / genislik_finisher)
        # F42 = ROUNDUP((C3*0.1)/F37,0)
        f42 = excel_roundup_int((uzunluk * 0.1) / f37)
        f41 = excel_roundup_int(f42 / 8)                       # F41
        f43 = excel_roundup_int((uzunluk / f42) * f40)         # F43 (tek kat)
        f44 = excel_roundup_int((uzunluk / f42) * f40)         # F44 (ikinci kat)
        f45 = excel_roundup_int((uzunluk / f42) * (f40 * 2))   # F45 (üçüncü kat)
        f46 = f43 + f44 + f45                                   # F46 (toplam)

        return AsamaSonucu(
            isim="Bitümlü Temel (3kat)",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={
                "Serim Kalınlığı (m, tek kat)": f37,
                "Plent Üretim Kapasitesi (t)": f38,
                "Malzeme Yoğunluğu (t/m3)": f39,
                "Toplam Şerit Sayısı": f40,
                "1 Saatte İlerlenecek Miktar (t)": f41,
                "8 Saatte İlerlenecek Miktar (t)": f42,
                "1. Kat İçin Gereken Gün": f43,
                "2. Kat İçin Gereken Gün": f44,
                "3. Kat İçin Gereken Gün": f45,
            },
            toplam_gun=f46,
        )

    # ---- 5) EMERGENCY PİST BAŞI BETON SERİMİ ---------------------------------
    def hesapla_beton_serimi(self) -> AsamaSonucu:
        g = self.girdi

        finisher_adet = g.beton_finisher_adet         # C52
        kamyon_adet = finisher_adet * 2                # C53
        loder_adet = excel_roundup_int(finisher_adet / 2)   # C54
        sutanki_adet = finisher_adet                   # C55
        bekoloder_adet = excel_roundup_int(finisher_adet / 2)  # C56
        betonsantrali_adet = 1                          # C57 (sabit girdi)
        derzkesme_adet = finisher_adet                 # C58

        ekip = [
            EkipUyesi("Finişer", finisher_adet, finisher_adet),         # D52
            EkipUyesi("Kamyon", kamyon_adet, kamyon_adet),               # D53
            EkipUyesi("Loder", loder_adet, loder_adet),                  # D54
            EkipUyesi("Su Tankı", sutanki_adet, sutanki_adet),           # D55
            EkipUyesi("Beko Loder", bekoloder_adet, bekoloder_adet),     # D56
            EkipUyesi("Beton Santrali", betonsantrali_adet, betonsantrali_adet),  # D57
            EkipUyesi("Derz Kesme", derzkesme_adet, derzkesme_adet),     # D58
        ]
        toplam_personel = sum(u.personel for u in ekip)  # D59

        f50 = g.finisher_genisligi           # 'Veri-Süre'!C6
        f51 = g.proje_genisligi_beton        # 'Veri-Süre'!C8
        f52 = g.proje_uzunlugu_beton         # 'Veri-Süre'!C7
        f53 = g.beton_serim_kalinligi
        f54 = g.beton_malzeme_yogunlugu
        f57 = g.beton_prizi_bekleme_gun

        f55 = excel_roundup_int(f51 / f50)  # F55 = ROUNDUP(F51/F50,0)
        # F56 = ROUNDUP((150*F54*0.25*F50*0.25*D59)/(F53*59),0)
        f56 = excel_roundup_int(
            (150 * f54 * 0.25 * f50 * 0.25 * toplam_personel) / (f53 * 59)
        )
        f58 = excel_roundup_int((f52 / f56) * f55)  # F58
        f59 = int(f57 + f58)                         # F59 (toplam)

        return AsamaSonucu(
            isim="Emercensi Pist Başı Beton Serimi",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={
                "Finişer Genişliği (m)": f50,
                "Proje Genişliği (m)": f51,
                "Proje Uzunluğu (m)": f52,
                "Serim Kalınlığı (m)": f53,
                "Malzeme Yoğunluğu (t/m3)": f54,
                "Toplam Şerit Sayısı": f55,
                "Günde 8 Saatte İlerlenebilecek Miktar (m)": f56,
                "Beton Prizi Min. Bekleme Süresi (Gün)": f57,
                "Beton Serimi İçin Gereken Gün": f58,
            },
            toplam_gun=f59,
        )

    # ---- 6) BİNDER - AŞINMA ASFALT TABAKASI ---------------------------------
    def hesapla_binder_asinma(self) -> AsamaSonucu:
        g = self.girdi

        finisher_adet = g.ba_finisher_adet          # C64
        silindir_adet = finisher_adet * 3            # C65
        vabl_adet = finisher_adet * 4                # C66
        kamyon_adet = finisher_adet * 8               # C67
        sutanki_adet = finisher_adet                 # C68
        loder_adet = finisher_adet * 3                # C69
        bekoloder_adet = finisher_adet               # C70
        plent_adet = g.ba_plent_adet                  # C71

        ekip = [
            EkipUyesi("Finişer", finisher_adet, finisher_adet * 4),           # D64
            EkipUyesi("Silindir", silindir_adet, silindir_adet),               # D65
            EkipUyesi("Vabl", vabl_adet, vabl_adet),                           # D66
            EkipUyesi("Kamyon", kamyon_adet, kamyon_adet),                     # D67
            EkipUyesi("Su Tankı", sutanki_adet, sutanki_adet),                 # D68
            EkipUyesi("Loder", loder_adet, excel_roundup_int(loder_adet * (2 / 3))),  # D69
            EkipUyesi("Beko Loder", bekoloder_adet, bekoloder_adet),           # D70
            EkipUyesi("Plent", plent_adet, plent_adet * 4),                    # D71
        ]
        toplam_personel = sum(u.personel for u in ekip)  # D72

        uzunluk = g.proje_uzunlugu_asfalt
        genislik_finisher = g.finisher_genisligi
        asma_sahasi = g.toplam_asma_sahasi_uzunlugu

        f62 = g.binder_proje_genisligi
        f63 = g.binder_serim_kalinligi
        f64 = g.binder_plent_kapasitesi
        f65 = g.binder_malzeme_yogunlugu

        f66 = excel_roundup_int(f62 / genislik_finisher)          # F66
        f68 = excel_roundup_int((uzunluk * 0.1) / f63)             # F68
        f67 = excel_roundup_int(f68 / 8)                            # F67
        f69 = excel_roundup_int((uzunluk / f68) * f66)              # F69 (binder)
        f70 = excel_roundup_int((uzunluk / f68) * f66)              # F70 (aşınma)
        f71 = excel_roundup_int((f69 * asma_sahasi) / uzunluk)      # F71 (aşma sahası)
        f72 = f69 + f70 + f71                                        # F72 (toplam)

        return AsamaSonucu(
            isim="Binder Aşınma Tabakası",
            ekip=ekip,
            toplam_personel=toplam_personel,
            ara_hesaplar={
                "Proje Genişliği (m)": f62,
                "Serim Kalınlığı (m, Binder+Aşınma)": f63,
                "Plent Üretim Kapasitesi (t)": f64,
                "Malzeme Yoğunluğu (t/m3)": f65,
                "Toplam Şerit Sayısı": f66,
                "1 Saatte İlerlenecek Teorik Miktar (t)": f67,
                "8 Saatte İlerlenecek Teorik Miktar (t)": f68,
                "Binder İçin Gereken Gün": f69,
                "Aşınma İçin Gereken Gün": f70,
                "Aşma Sahası İçin Gereken Gün": f71,
            },
            toplam_gun=f72,
        )

    # ---- TÜM PROGRAMIN HESAPLANMASI ---------------------------------------
    def hesapla_tum_asamalar(self) -> Dict[str, AsamaSonucu]:
        """Tüm iş kalemlerini hesaplayıp, İş Programı sayfasındaki isimlerle
        eşleşen bir sözlük olarak döndürür.
        """
        alt_temel_ve_temel = self.hesapla_alt_temel_temel()

        sonuclar: Dict[str, AsamaSonucu] = {
            "Kasa Hafriyatı": self.hesapla_kasa_hafriyati(),
            "Kaya Dolgu": self.hesapla_kaya_dolgu(),
            "Alt Temel (2 Kat)": alt_temel_ve_temel["alt_temel"],
            "Temel (Tek Kat)": alt_temel_ve_temel["temel"],
            "Bitümlü Temel (3kat)": self.hesapla_bitumlu_temel(),
            "Emercensi Pist Başı Beton Serimi": self.hesapla_beton_serimi(),
            "Binder Aşınma Tabakası": self.hesapla_binder_asinma(),
        }
        return sonuclar

    def program_sirasi(self) -> List[AsamaSonucu]:
        """ASAMA_SIRASI ile aynı sırada AsamaSonucu listesini döndürür
        (Excel'deki 'İş Programı' sayfasındaki sıralamayla birebir aynı)."""
        sonuclar = self.hesapla_tum_asamalar()
        return [sonuclar[isim] for isim in ASAMA_SIRASI]

    def takvim_girdisi_uret(self) -> List[Tuple[str, int]]:
        """calendar_engine.TakvimMotoru.program_olustur() metoduna doğrudan
        verilebilecek (isim, toplam_gun) listesini üretir."""
        return [(a.isim, a.toplam_gun) for a in self.program_sirasi()]

    def proje_toplam_gun(self) -> int:
        """Excel'deki 'Veri-Süre'!F10 = SUM(F3:G9) karşılığı."""
        return sum(a.toplam_gun for a in self.program_sirasi())

    def proje_ozeti(self) -> Dict[str, Any]:
        """Tüm projenin özet bilgilerini (toplam gün, toplam hafta, aşama
        bazlı kırılım) döndürür."""
        asamalar = self.program_sirasi()
        return {
            "toplam_gun": sum(a.toplam_gun for a in asamalar),
            "toplam_hafta": sum(a.hafta_sayisi for a in asamalar),
            "toplam_serit_sayisi": self.girdi.toplam_serit_sayisi,
            "asamalar": [
                {
                    "isim": a.isim,
                    "toplam_gun": a.toplam_gun,
                    "hafta_sayisi": a.hafta_sayisi,
                    "toplam_personel": a.toplam_personel,
                }
                for a in asamalar
            ],
        }


__all__ = [
    "excel_roundup",
    "excel_roundup_int",
    "ExcelVeriOkuyucu",
    "ProjeGirdileri",
    "EkipUyesi",
    "AsamaSonucu",
    "ProjeHesaplayici",
    "ASAMA_SIRASI",
]
