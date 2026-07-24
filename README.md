# 🏗️ Şantiye Yönetim ve İş Programı Hesaplama Uygulaması

**Talha SEL - İş Programı Cetveli** Excel dosyası baz alınarak geliştirilmiş; ekip/ekipman sayıları, serim kalınlıkları, malzeme yoğunlukları ve takvim (Pazar/Cumartesi/resmi-dini tatil) kurallarına göre bir yol/pist inşaatı projesinin **iş programını ve gerçek bitiş tarihini** otomatik hesaplayan Python / Streamlit uygulaması.

## ✨ Özellikler

- Excel'deki **tüm formüllerin** (ROUNDUP dahil) birebir Python karşılığı (`calculator.py`)
- Pazar/Cumartesi ve Türkiye resmi-dini tatillerini hesaba katan takvim motoru (`calendar_engine.py`)
- Tüm proje/ekip parametrelerinin arayüzden anlık değiştirilebilmesi
- Gerçek takvim tarihleriyle (DD.MM.YYYY) haftalık/günlük Gantt matrisi ve görsel zaman çizelgesi
- Büyük, net proje bitiş tarihi kartı
- Mobil ana ekrana eklenebilir **PWA** desteği (manifest + ikonlar hazır)

## 📁 Proje Yapısı

```
SantiyeYonetimUygulamasi/
├── app.py                              # Streamlit arayüzü (giriş noktası)
├── calculator.py                       # Excel formüllerinin Python hesap motoru
├── calendar_engine.py                  # Takvim / iş günü hesaplama motoru
├── requirements.txt                    # Python bağımlılıkları
├── .streamlit/
│   └── config.toml                     # Tema + statik dosya servisi ayarları
├── static/
│   ├── manifest.json                   # PWA manifest dosyası
│   └── icons/                          # PWA uygulama ikonları (192px / 512px)
├── Talha SEL-İş Programı Cetveli 1.xlsx  # Kaynak referans Excel dosyası
└── README.md
```

## 🚀 Yerel Olarak Çalıştırma

```bash
pip install -r requirements.txt
python -m streamlit run app.py
```

Terminalde görünen `http://localhost:8501` adresi tarayıcıda otomatik açılır.

---

## ☁️ Streamlit Cloud'a Deploy Etme

Uygulamayı internete açıp herhangi bir cihazdan (telefon dahil) erişilebilir hale getirmek için:

1. **GitHub'a yükleyin** — aşağıdaki "GitHub'a İlk Yükleme" bölümündeki adımları izleyerek bu klasörü bir GitHub deposuna (repo) push edin.
2. **[share.streamlit.io](https://share.streamlit.io)** adresine gidin ve GitHub hesabınızla giriş yapın.
3. Sağ üstten **"Create app"** (veya **"New app"**) butonuna tıklayın.
4. Açılan formda:
   - **Repository**: az önce oluşturduğunuz GitHub deposunu seçin (örn. `kullaniciadi/santiye-yonetim-uygulamasi`)
   - **Branch**: `main`
   - **Main file path**: `app.py`
5. **"Deploy!"** butonuna basın. Streamlit Cloud otomatik olarak `requirements.txt` içindeki paketleri kurup uygulamayı ayağa kaldıracaktır (birkaç dakika sürebilir).
6. Deploy tamamlandığında size şu formatta genel (public) bir adres verilecek:
   ```
   https://<uygulama-adiniz>.streamlit.app
   ```
   Bu adres, hem tarayıcıdan hem de PWABuilder'a vereceğiniz adres olacak.

> 💡 Not: Uygulama koduna dokunduğunuzda ve GitHub'a yeni bir `git push` yaptığınızda, Streamlit Cloud'daki uygulama **otomatik olarak** güncellenir.

---

## 📱 PWABuilder ile Android için .apk Oluşturma

Uygulamanız Streamlit Cloud'da yayına alındıktan sonra ([https://pwabuilder.com](https://pwabuilder.com) kullanarak) Android'e kurulabilir bir `.apk` (aslında Google Play'in de kabul ettiği `.aab`/TWA paketi) üretebilirsiniz. Bu proje, gerekli **PWA manifest** ve **ikon** dosyalarıyla (`static/manifest.json`, `static/icons/`) zaten hazır gelir.

**Adımlar:**

1. Tarayıcıda **[https://www.pwabuilder.com](https://www.pwabuilder.com)** adresine gidin.
2. Streamlit Cloud'da aldığınız uygulama adresini (`https://<uygulama-adiniz>.streamlit.app`) arama kutusuna yapıştırın ve **"Start"** butonuna basın.
3. PWABuilder, sitenizi tarayıp manifest/service-worker/HTTPS kontrollerini yapacaktır. Bu proje manifest'i hazır sunduğu için "Manifest" kartı **yeşil (✓)** görünmelidir.
   - "Service Worker" kartı muhtemelen kırmızı/sarı çıkacaktır — bu **normaldir ve Android paketini engellemez**; sadece çevrimdışı (offline) çalışma özelliğini etkiler. Şantiye yönetim uygulaması internet bağlantısı gerektirdiği için bu kritik değildir.
4. Üstteki **"Package for stores"** (veya **"Publish"**) sekmesine geçin ve **Android** kartını seçin.
5. Açılan formda:
   - **Package ID**: örn. `com.talhasel.santiyeyonetim`
   - **App name**: `Şantiye Yönetim`
   - **Display mode**: `Standalone`
   - Diğer alanları varsayılan bırakabilirsiniz (manifest'ten otomatik doldurulur).
6. **"Generate"** butonuna basın; PWABuilder birkaç saniye içinde bir `.zip` dosyası indirir.
7. İndirilen zip'i açtığınızda içinde şunları bulursunuz:
   - `app-release-signed.apk` → **doğrudan Android telefona kurulabilir** dosya (telefona kopyalayıp açmanız, "Bilinmeyen kaynaklardan yükleme" iznini vermeniz yeterli).
   - `app-release-bundle.aab` → Google Play Store'a yüklemek isterseniz kullanılacak dosya.
   - `signing.keystore` ve şifre bilgileri → **ileride Play Store'da güncelleme yayınlamak isterseniz saklamanız gereken** imzalama anahtarı (kaybederseniz uygulamayı güncelleyemezsiniz, güvenli bir yerde yedekleyin).
8. `.apk` dosyasını telefonunuza (USB, WhatsApp, Google Drive vb. ile) aktarıp açarak kurun.

### Alternatif: Kod yazmadan "Ana Ekrana Ekle" (en hızlı yöntem)

`.apk` üretmeden, sadece hızlıca telefonda test etmek isterseniz:

1. Android telefonda **Chrome** ile Streamlit uygulamanızın adresini açın.
2. Sağ üstteki **⋮ (üç nokta) menüsü → "Ana ekrana ekle" / "Uygulama yükle"** seçeneğine dokunun.
3. Uygulama, manifest sayesinde tam ekran (adres çubuğusuz) bir simge olarak ana ekrana eklenir — gerçek bir Android uygulaması gibi açılır.

---

## 🔧 GitHub'a İlk Yükleme

Aşağıdaki adımlar ve komutlar için bir sonraki bölüme (asistan mesajı) bakınız — proje klasöründe çalıştırmanız gereken `git` komutları sırasıyla listelenmiştir.

## 🛠️ Kullanılan Teknolojiler

- [Streamlit](https://streamlit.io) — arayüz
- [Pandas](https://pandas.pydata.org) — tablo/veri işleme
- [openpyxl](https://openpyxl.readthedocs.io) — Excel okuma
- [Plotly](https://plotly.com/python/) — Gantt grafiği
- [PWABuilder](https://www.pwabuilder.com) — Android `.apk` paketleme
