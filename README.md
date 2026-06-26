# X (Twitter) Scraper Analizi: `TweeterPy`

`TweeterPy`, X platformunun GraphQL API uç noktalarını taklit etmek için `curl_cffi` ve `XClientTransaction` kullanarak çalışan bir Python kütüphanesidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **ZAYIF / GECİKMELİ** |
| **Son Sürüm** | v2.0.15 (~Aralık 2025) |
| **Geliştirici / Kaynak** | [iSarabjitDhiman/TweeterPy](https://github.com/iSarabjitDhiman/TweeterPy) |
| **Çalışma Yöntemi** | Web GraphQL API İstek Taklidi & Çerez (Cookie) Kullanımı |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** |

---

## ⚠️ Kritik Tespit ve Güncel Durum (Haziran 2026)

TweeterPy, oturum başlatmak için misafir tokenına (guest token) ihtiyaç duyar. X platformunun web sayfalarındaki şablon güncellemeleri ve betik (script) değişiklikleri nedeniyle kütüphane şu hatayı üretmektedir:
```text
Exception: Couldn't find guest token
```
Bu hata, kütüphanenin X'in koruma duvarını aşamayarak misafir oturumu başlatamadığını ve bu nedenle kullanıcı/tweet sorgusu atamadığını gösterir. **TweeterPy şu an için doğrudan çalışmamaktadır**.

---

## 🛠️ Çalışma Prensibi

Oturum yönetimi için `generate_session(auth_token)` yöntemini kullanır. İstekleri tarayıcı gibi taklit etmek için `curl_cffi` (Chrome impersonation) ve imza üretimi için `XClientTransaction` kütüphanesini kullanır.

---

## 🚀 Yetenekler ve Kapsam

*   **Profil Detayları (`get_user_data`):** Kullanıcı adı üzerinden detaylı profil ve mavi tik doğrulama durumunu çekme.
*   **Takipçiler (`get_friends`):** Hedef kullanıcının takipçi listesini çekme (`follower=True`).
*   **Takip Edilenler (`get_friends`):** Hedef kullanıcının takip ettiği kişileri çekme (`following=True`).
*   **Profil Tweetleri (`get_user_tweets`):** Bir kullanıcının zaman tünelindeki tweetleri asenkron olarak sayfalama ile çekme.
*   **Tweet Arama (`search`):** Sorgu bazlı tweet araması yapabilme.
*   **Excel Çıktısı (Raporlama):** Toplanan verileri veya hata oluştuğunda hata raporunu `tweeterpy/tweeterpy_results.xlsx` dosyasına yazar.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme
```bash
pip install -r tweeterpy/requirements.txt
```

### 2. Test Scriptini Çalıştırma
```bash
python tweeterpy/example.py
```

* Çalışma esnasında X altyapısındaki değişikliklerden dolayı oluşan hata otomatik olarak yakalanır ve `tweeterpy/tweeterpy_results.xlsx` dosyasındaki ilk sekmeye **"HATA RAPORU"** olarak kaydedilir.
