# -*- coding: utf-8 -*-
"""
calendar_engine.py
===================
Şantiye Yönetim ve İş Programı Hesaplama Uygulaması - Takvim Motoru

Bu modül; bir iş kaleminin süresini (iş günü olarak) alıp, kullanıcının
belirlediği başlangıç tarihinden itibaren gerçek takvim tarihlerine
(başlangıç / bitiş) dönüştürür.

Yönetilen kurallar:
    - Pazar günlerinin iş gününden hariç tutulması (opsiyonel)
    - Cumartesi günlerinin iş gününden hariç tutulması (opsiyonel)
    - Türkiye resmi ve dini bayram tatillerinin iş gününden hariç tutulması
      (opsiyonel, ayrıca kullanıcı tanımlı ek tatiller eklenebilir)
    - Birden çok iş kaleminin uçtan uca (bir bitince diğeri başlar) takvime
      yerleştirilerek toplam proje bitiş tarihinin hesaplanması

Not: Excel'deki "İş Programı" sayfası, iş kalemlerini üst üste değil,
art arda (sequential) sıralamaktadır. Bu motor da aynı mantığı uygular;
her aşama bir öncekinin bitişini takip eden ilk uygun iş gününde başlar.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, timedelta
from typing import Dict, Iterable, List, Optional, Sequence, Tuple


# ---------------------------------------------------------------------------
# 1) TÜRKİYE RESMİ / DİNİ TATİLLERİ
# ---------------------------------------------------------------------------

@dataclass(frozen=True)
class TatilGunu:
    """Tek bir tatil gününü temsil eder."""
    tarih: date
    aciklama: str = ""
    yarim_gun: bool = False  # True ise arife günü (öğleden sonra yarım tatil)


# Türkiye'de her yıl aynı tarihte kutlanan resmi/milli bayramlar (Ay, Gün, Açıklama)
SABIT_RESMI_TATILLER: Tuple[Tuple[int, int, str], ...] = (
    (1, 1, "Yılbaşı"),
    (4, 23, "Ulusal Egemenlik ve Çocuk Bayramı"),
    (5, 1, "Emek ve Dayanışma Günü"),
    (5, 19, "Atatürk'ü Anma, Gençlik ve Spor Bayramı"),
    (7, 15, "Demokrasi ve Milli Birlik Günü"),
    (8, 30, "Zafer Bayramı"),
    (10, 29, "Cumhuriyet Bayramı"),
)

# Cumhuriyet Bayramı arifesi (28 Ekim) resmi olarak 13:00'ten sonra yarım gün tatildir.
CUMHURIYET_BAYRAMI_ARIFESI: Tuple[int, int, str] = (10, 28, "Cumhuriyet Bayramı Arifesi")

# Dini bayramlar (Ramazan ve Kurban Bayramı) hicri takvime göre belirlendiğinden
# her yıl ~11 gün geri kayar ve sabit bir formülle hesaplanamaz. Aşağıdaki tablo,
# resmi kaynaklara (Diyanet / resmi tatil takvimleri) dayanılarak hazırlanmış
# referans tarihlerdir. Uygulama arayüzünden kullanıcı, farklı/güncel tarihleri
# "özel tatil" olarak ayrıca girip bu listeyi geçersiz kılabilir ya da tamamlayabilir.
DINI_BAYRAM_TATILLERI: Dict[int, List[TatilGunu]] = {
    2024: [
        TatilGunu(date(2024, 4, 9), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2024, 4, 10), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2024, 4, 11), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2024, 4, 12), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2024, 6, 15), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2024, 6, 16), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2024, 6, 17), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2024, 6, 18), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2024, 6, 19), "Kurban Bayramı 4. Gün"),
    ],
    2025: [
        TatilGunu(date(2025, 3, 29), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2025, 3, 30), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2025, 3, 31), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2025, 4, 1), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2025, 6, 5), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2025, 6, 6), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2025, 6, 7), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2025, 6, 8), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2025, 6, 9), "Kurban Bayramı 4. Gün"),
    ],
    2026: [
        TatilGunu(date(2026, 3, 19), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2026, 3, 20), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2026, 3, 21), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2026, 3, 22), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2026, 5, 26), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2026, 5, 27), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2026, 5, 28), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2026, 5, 29), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2026, 5, 30), "Kurban Bayramı 4. Gün"),
    ],
    2027: [
        TatilGunu(date(2027, 3, 9), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2027, 3, 10), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2027, 3, 11), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2027, 3, 12), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2027, 5, 15), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2027, 5, 16), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2027, 5, 17), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2027, 5, 18), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2027, 5, 19), "Kurban Bayramı 4. Gün"),
    ],
    2028: [
        TatilGunu(date(2028, 2, 25), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2028, 2, 26), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2028, 2, 27), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2028, 2, 28), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2028, 5, 3), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2028, 5, 4), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2028, 5, 5), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2028, 5, 6), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2028, 5, 7), "Kurban Bayramı 4. Gün"),
    ],
    2029: [
        TatilGunu(date(2029, 2, 13), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2029, 2, 14), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2029, 2, 15), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2029, 2, 16), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2029, 4, 23), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2029, 4, 24), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2029, 4, 25), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2029, 4, 26), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2029, 4, 27), "Kurban Bayramı 4. Gün"),
    ],
    2030: [
        TatilGunu(date(2030, 2, 4), "Ramazan Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2030, 2, 5), "Ramazan Bayramı 1. Gün"),
        TatilGunu(date(2030, 2, 6), "Ramazan Bayramı 2. Gün"),
        TatilGunu(date(2030, 2, 7), "Ramazan Bayramı 3. Gün"),
        TatilGunu(date(2030, 4, 13), "Kurban Bayramı Arifesi", yarim_gun=True),
        TatilGunu(date(2030, 4, 14), "Kurban Bayramı 1. Gün"),
        TatilGunu(date(2030, 4, 15), "Kurban Bayramı 2. Gün"),
        TatilGunu(date(2030, 4, 16), "Kurban Bayramı 3. Gün"),
        TatilGunu(date(2030, 4, 17), "Kurban Bayramı 4. Gün"),
    ],
}


def sabit_resmi_tatiller(yil: int) -> List[TatilGunu]:
    """Verilen yıl için sabit tarihli milli/resmi bayramları döndürür."""
    tatiller = [
        TatilGunu(date(yil, ay, gun), aciklama)
        for (ay, gun, aciklama) in SABIT_RESMI_TATILLER
    ]
    ay, gun, aciklama = CUMHURIYET_BAYRAMI_ARIFESI
    tatiller.append(TatilGunu(date(yil, ay, gun), aciklama, yarim_gun=True))
    return tatiller


def dini_resmi_tatiller(yil: int) -> List[TatilGunu]:
    """Verilen yıl için dini bayram (Ramazan/Kurban) tatillerini döndürür.

    Referans tabloda bulunmayan yıllar için boş liste döner; bu durumda
    kullanıcının ilgili tarihleri "özel tatil" olarak girmesi önerilir.
    """
    return list(DINI_BAYRAM_TATILLERI.get(yil, []))


def turkiye_resmi_tatilleri(baslangic_yili: int, bitis_yili: int) -> List[TatilGunu]:
    """[baslangic_yili, bitis_yili] aralığındaki tüm resmi/dini tatilleri döndürür."""
    tum_tatiller: List[TatilGunu] = []
    for yil in range(baslangic_yili, bitis_yili + 1):
        tum_tatiller.extend(sabit_resmi_tatiller(yil))
        tum_tatiller.extend(dini_resmi_tatiller(yil))
    return sorted(tum_tatiller, key=lambda t: t.tarih)


# ---------------------------------------------------------------------------
# 2) TAKVİM AYARLARI
# ---------------------------------------------------------------------------

@dataclass
class TakvimAyarlari:
    """Kullanıcının iş günü hesaplama tercihlerini tutar."""

    # Pazar günleri iş günü sayılsın mı? (False = Pazar hariç tutulur)
    pazar_calisilir_mi: bool = False

    # Cumartesi günleri iş günü sayılsın mı?
    cumartesi_calisilir_mi: bool = True

    # Resmi/dini tatil günlerinde çalışılsın mı?
    # False  -> tatil günleri iş gününden hariç tutulur (varsayılan / gerçekçi senaryo)
    # True   -> tatil günleri de iş günü olarak sayılır (tatiller hesaba dahil edilir)
    resmi_tatillerde_calisilir_mi: bool = False

    # Yarım gün (arife) tatillerini tam gün tatil gibi mi say?
    # True  -> arife günleri de tam gün tatil kabul edilir (daha temkinli/güvenli plan)
    # False -> arife günleri iş günü sayılır (sadece tam gün resmi tatiller hariç tutulur)
    arifeyi_tam_tatil_say: bool = False

    # Kullanıcının serbestçe ekleyip çıkarabileceği ek tatil günleri
    ozel_tatiller: List[date] = field(default_factory=list)

    # Excel/kod içindeki referans Türkiye tatil takviminin otomatik olarak
    # devreye girip girmeyeceği. False yapılırsa yalnızca ozel_tatiller kullanılır.
    turkiye_tatillerini_kullan: bool = True

    def efektif_tatil_gunleri(self, baslangic_yili: int, bitis_yili: int) -> Dict[date, TatilGunu]:
        """Ayarlara göre devreye girecek tüm tatil günlerini {tarih: TatilGunu} olarak döndürür."""
        sozluk: Dict[date, TatilGunu] = {}

        if self.turkiye_tatillerini_kullan:
            for tatil in turkiye_resmi_tatilleri(baslangic_yili, bitis_yili):
                if tatil.yarim_gun and not self.arifeyi_tam_tatil_say:
                    continue
                sozluk[tatil.tarih] = tatil

        for ozel_tarih in self.ozel_tatiller:
            sozluk[ozel_tarih] = TatilGunu(ozel_tarih, "Kullanıcı Tanımlı Tatil")

        return sozluk


# ---------------------------------------------------------------------------
# 3) TAKVİM MOTORU
# ---------------------------------------------------------------------------

@dataclass
class AsamaTakvimi:
    """Bir iş kaleminin (aşamanın) hesaplanmış takvim bilgisi."""
    isim: str
    sure_gun: int              # İş günü cinsinden süre
    hafta_sayisi: int          # ROUNDUP(sure_gun / 7, 0)
    baslangic_tarihi: date
    bitis_tarihi: date
    calisilan_gunler: List[date] = field(default_factory=list)


class TakvimMotoru:
    """Verilen ayarlara göre iş günü / takvim tarihi dönüşümlerini yürütür."""

    def __init__(self, ayarlar: Optional[TakvimAyarlari] = None):
        self.ayarlar = ayarlar or TakvimAyarlari()
        self._tatil_cache: Dict[Tuple[int, int], Dict[date, TatilGunu]] = {}

    # -- iç yardımcılar ----------------------------------------------------

    def _tatil_haritasi(self, yil: int) -> Dict[date, TatilGunu]:
        """Bir yıl ve komşu yılları kapsayan tatil haritasını (cache'li) döndürür."""
        anahtar = (yil - 1, yil + 1)
        if anahtar not in self._tatil_cache:
            self._tatil_cache[anahtar] = self.ayarlar.efektif_tatil_gunleri(yil - 1, yil + 1)
        return self._tatil_cache[anahtar]

    def _tatil_mi(self, gun: date) -> bool:
        if self.ayarlar.resmi_tatillerde_calisilir_mi:
            return False
        harita = self._tatil_haritasi(gun.year)
        return gun in harita

    # -- genel API -----------------------------------------------------

    def is_gunu_mu(self, gun: date) -> bool:
        """Verilen takvim gününün, tanımlı ayarlara göre bir iş günü olup olmadığını döndürür."""
        haftanin_gunu = gun.weekday()  # Pazartesi=0 ... Pazar=6

        if haftanin_gunu == 6 and not self.ayarlar.pazar_calisilir_mi:
            return False
        if haftanin_gunu == 5 and not self.ayarlar.cumartesi_calisilir_mi:
            return False
        if self._tatil_mi(gun):
            return False
        return True

    def sonraki_is_gunu(self, gun: date) -> date:
        """Verilen günden (dahil) itibaren ilk uygun iş gününü döndürür."""
        aday = gun
        # Sonsuz döngü riskine karşı üst sınır (3 yıl) konularak güvenli tarama yapılır.
        for _ in range(365 * 3):
            if self.is_gunu_mu(aday):
                return aday
            aday += timedelta(days=1)
        raise RuntimeError("Uygun iş günü bulunamadı (3 yıllık arama sınırı aşıldı).")

    def bitis_tarihi_hesapla(self, baslangic: date, sure_gun: int) -> Tuple[date, List[date]]:
        """Başlangıç tarihinden (dahil) itibaren `sure_gun` adet iş günü sayarak
        bitiş tarihini hesaplar. Başlangıç günü iş günü değilse otomatik olarak
        bir sonraki uygun iş gününden başlar.

        Dönüş: (bitis_tarihi, calisilan_gunler_listesi)
        """
        if sure_gun <= 0:
            raise ValueError("Süre (gün) sıfırdan büyük olmalıdır.")

        aday = self.sonraki_is_gunu(baslangic)
        calisilan_gunler: List[date] = []

        while len(calisilan_gunler) < sure_gun:
            if self.is_gunu_mu(aday):
                calisilan_gunler.append(aday)
            if len(calisilan_gunler) < sure_gun:
                aday += timedelta(days=1)

        return calisilan_gunler[-1], calisilan_gunler

    def is_gunu_sayisi(self, baslangic: date, bitis: date) -> int:
        """[baslangic, bitis] aralığındaki (iki uç dahil) toplam iş günü sayısını döndürür."""
        if bitis < baslangic:
            raise ValueError("Bitiş tarihi başlangıçtan önce olamaz.")
        gun = baslangic
        sayac = 0
        while gun <= bitis:
            if self.is_gunu_mu(gun):
                sayac += 1
            gun += timedelta(days=1)
        return sayac

    @staticmethod
    def hafta_sayisi_hesapla(sure_gun: int) -> int:
        """Excel'deki '=ROUNDUP(gün/7,0)' mantığının birebir karşılığı."""
        import math
        return int(math.ceil(sure_gun / 7))

    def program_olustur(
        self,
        baslangic_tarihi: date,
        asamalar: Sequence[Tuple[str, int]],
        ardisik_bosluk_gun: int = 0,
    ) -> List[AsamaTakvimi]:
        """Excel'deki 'İş Programı' sayfasındaki mantığı uygular: aşamalar art
        arda (sequential) sıralanır; bir aşama bitince, (varsa ardisik_bosluk_gun
        kadar ara verilerek) bir sonraki aşama başlar.

        Args:
            baslangic_tarihi: Projenin/ilk aşamanın başlayacağı tarih.
            asamalar: (isim, sure_gun) çiftlerinden oluşan sıralı liste.
            ardisik_bosluk_gun: Aşamalar arasında bırakılacak takvim günü sayısı
                (örn. beton priz beklemesi gibi ekstra bir süre zaten aşama
                süresine dahilse burada 0 bırakılmalıdır).

        Returns:
            Her aşama için başlangıç/bitiş tarihlerini içeren AsamaTakvimi listesi.
        """
        sonuc: List[AsamaTakvimi] = []
        cari_baslangic = baslangic_tarihi

        for isim, sure_gun in asamalar:
            bitis, calisilan_gunler = self.bitis_tarihi_hesapla(cari_baslangic, sure_gun)
            sonuc.append(
                AsamaTakvimi(
                    isim=isim,
                    sure_gun=sure_gun,
                    hafta_sayisi=self.hafta_sayisi_hesapla(sure_gun),
                    baslangic_tarihi=calisilan_gunler[0],
                    bitis_tarihi=bitis,
                    calisilan_gunler=calisilan_gunler,
                )
            )
            cari_baslangic = bitis + timedelta(days=1 + ardisik_bosluk_gun)

        return sonuc

    @staticmethod
    def proje_toplam_gun(asamalar: Sequence[Tuple[str, int]]) -> int:
        """Tüm aşamaların iş günü toplamını döndürür (Excel'deki F10 = SUM(F3:G9))."""
        return sum(sure for _, sure in asamalar)

    @staticmethod
    def proje_bitis_ozeti(program: Sequence[AsamaTakvimi]) -> Optional[date]:
        """Oluşturulmuş bir programın son aşamasının bitiş tarihini döndürür."""
        if not program:
            return None
        return program[-1].bitis_tarihi


# ---------------------------------------------------------------------------
# 4) BASİT / TEK-SATIRLIK KULLANIM İÇİN ÜST DÜZEY YARDIMCI FONKSİYON
# ---------------------------------------------------------------------------

def hesapla_bitis_tarihi(
    baslangic_tarihi: date,
    toplam_gun: int,
    exclude_sundays: bool = True,
    exclude_holidays: bool = True,
    exclude_saturdays: bool = False,
    ozel_tatiller: Optional[List[date]] = None,
) -> date:
    """Başlangıç tarihinden itibaren `toplam_gun` adet iş gününü, verilen
    filtrelere göre GÜN GÜN ilerleterek gerçek bitiş tarihini hesaplar.

    Bu fonksiyon, TakvimAyarlari/TakvimMotoru sınıflarını tek satırda
    kullanabilmek isteyenler için basitleştirilmiş bir arayüzdür.

    Args:
        baslangic_tarihi: Projenin başlayacağı takvim tarihi.
        toplam_gun: Toplam çalışma günü (Excel'deki 266 gün ya da
            calculator.py'den dinamik olarak üretilen toplam gün sayısı).
        exclude_sundays: True ise Pazar günleri iş gününden hariç tutulur.
        exclude_holidays: True ise Türkiye resmi/dini tatil günleri iş
            gününden hariç tutulur.
        exclude_saturdays: True ise Cumartesi günleri de iş gününden hariç
            tutulur (varsayılan olarak şantiyelerde Cumartesi çalışılır).
        ozel_tatiller: Kullanıcının ekleyebileceği ek (özel) tatil tarihleri.

    Returns:
        Hesaplanan gerçek bitiş tarihi (date).
    """
    ayarlar = TakvimAyarlari(
        pazar_calisilir_mi=not exclude_sundays,
        cumartesi_calisilir_mi=not exclude_saturdays,
        resmi_tatillerde_calisilir_mi=not exclude_holidays,
        ozel_tatiller=ozel_tatiller or [],
    )
    motor = TakvimMotoru(ayarlar)
    bitis_tarihi, _ = motor.bitis_tarihi_hesapla(baslangic_tarihi, toplam_gun)
    return bitis_tarihi


__all__ = [
    "TatilGunu",
    "TakvimAyarlari",
    "TakvimMotoru",
    "AsamaTakvimi",
    "sabit_resmi_tatiller",
    "dini_resmi_tatiller",
    "turkiye_resmi_tatilleri",
    "hesapla_bitis_tarihi",
]
