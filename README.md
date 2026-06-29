# X (Twitter) Scraper Analizi: `Scweet`

`Scweet`, X'in dahili GraphQL uç noktalarını taklit ederek veri çeken, tarayıcı otomasyonu ve HTTP istekleri aracılığıyla çalışan açık kaynaklı bir Python kütüphanesidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **AKTİF (Sürdürülebilir)** |
| **Son Sürüm** | v5.3 (~Haziran 2026) |
| **Geliştirici / Kaynak** | [Altimis/Scweet](https://github.com/Altimis/Scweet) |
| **Çalışma Yöntemi** | Web GraphQL İstek Taklidi & Çerez (Cookie) Kullanımı |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** (Proxy ve hesap maliyetleri hariç) |

---

## 🛠️ Çalışma Prensibi

Scweet, X platformunun web arayüzünde çalışan GraphQL istek desenlerini kopyalar.
1. **Oturum Çerezleri (`auth_token`):** X sunucularıyla güvenli haberleşmek ve oturum doğrulaması yapmak için tarayıcıdan alınan `auth_token` parametresini kullanır.
2. **Durum Yönetimi:** `scweet_state.db` adında yerel bir SQLite veritabanı oluşturarak oturum durumlarını ve tarama geçmişini otomatik olarak takip eder.
3. **Senkron ve Asenkron Modlar:** Hem senkron bloklayıcı (`get_followers`, `search`) hem de asenkron (`aget_followers`, `asearch`) metotları destekler.

---

## 🚀 Yetenekler ve Kapsam

`Scweet` aşağıdaki okuma yeteneklerine sahiptir:

- [x] **Profil Bilgileri (`get_user_info`):** Tekli veya çoklu listeler halinde hesapların bio, takipçi ve tweet sayılarını çekme.
- [x] **Takipçiler (`get_followers`):** Hedef kullanıcıların takipçilerini listeleme.
- [x] **Takip Edilenler (`get_following`):** Hedef kullanıcıların takip ettiği hesapları listeleme.
- [x] **Profil Tweetleri (`get_profile_tweets`):** Bir kullanıcının kendi zaman tünelinde paylaştığı son tweetleri çekme.
- [x] **Tweet Arama (`search`):** Gelişmiş sorgu filtreleri (tarih aralıkları, dil, etkileşim sayıları vb.) ile tweet arama.
- [x] **Excel Çıktısı (Raporlama):** Toplanan tüm bu verileri profesyonel ve düzenli bir Excel raporunda birleştirme.

❌ **Sınırları:**
- twscrape gibi gelişmiş otomatik hesap rotasyonu dahili olarak bulunmamaktadır; oturum token yönetimi manuel veya dışarıdan proxy desteğiyle yapılmalıdır.
- X'in GraphQL yapısındaki anlık güncellemelerden twscrape kadar hızlı etkilenip hata verebilir.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme

Gerekli paketleri kurmak için proje dizininde şu komutu çalıştırın:
```bash
pip install -r scweet/requirements.txt
```

### 2. Kimlik Doğrulama Çerezini Ayarlama

Scweet'in çalışabilmesi için X web uygulamasından kopyalanmış bir `auth_token` çerezine ihtiyacı vardır:
1. Tarayıcınızda `x.com` adresine gidiş yapıp giriş yapın.
2. F12 geliştirici araçlarından **Application (Uygulama)** -> **Cookies (Çerezler)** altından `auth_token` değerini kopyalayın.
3. Bu değeri terminale ortam değişkeni (env variable) olarak tanımlayabilir veya doğrudan `example.py` içerisindeki `AUTH_TOKEN` değişkenine yazabilirsiniz.

```bash
export X_AUTH_TOKEN="KOPYALANAN_AUTH_TOKEN"
```

### 3. Test Scriptini Çalıştırma

Tüm yetenekleri test edip verileri Excel'e kaydetmek için:
```bash
python scweet/example.py
```

İşlem tamamlandığında `scweet/scweet_results.xlsx` konumunda 5 sekmeli Excel raporu oluşturulacaktır:
* **Sekme 1:** `Profil Detayları`
* **Sekme 2:** `Takipçiler`
* **Sekme 3:** `Takip Edilenler`
* **Sekme 4:** `Profil Tweetleri`
* **Sekme 5:** `Tweet Arama Sonuçları`
