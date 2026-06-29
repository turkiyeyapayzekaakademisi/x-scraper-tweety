# X (Twitter) Scraper Analizi: `tweety-ns` (Tweety)

`tweety-ns`, X'in web ön uç (frontend) HTTP GraphQL API isteklerini taklit eden, Python ile yazılmış asenkron/senkron çalışabilen popüler bir reverse-engineered API istemcisidir.

---

## 📊 Kütüphane Bilgileri ve Durum Değerlendirmesi

| Parametre | Detay / Durum |
| :--- | :--- |
| **Bakım Durumu (Maintenance)** | **ZAYIF / GECİKMELİ (Atıl)** |
| **Son Güncelleme** | v2.4.1 (15 Temmuz 2025) |
| **Geliştirici / Kaynak** | [mahrtayyab/tweety](https://github.com/mahrtayyab/tweety) |
| **Çalışma Yöntemi** | Web GraphQL API İstek Taklidi & Çerez (Cookie) Kullanımı |
| **Maliyet** | **Ücretsiz (Açık Kaynak)** |

---

## ⚠️ Kritik Tespit ve Güncel Durum (Haziran 2026)

`tweety-ns` kütüphanesi, X platformunun GraphQL arama ve kimlik doğrulama isteklerinde kullandığı **animasyon anahtarı indekslerini (animation key indices)** dinamik olarak çözen bir mekanizma kullanmaktadır. X'in yaptığı son altyapı güncellemeleri nedeniyle kütüphane şu hatayı vermektedir:
```text
Exception: Couldn't get animation key indices
```
Bu hata, kütüphanenin X'in yeni ön uç korumalarını geçemediğini gösterir. Bu nedenle **tweety-ns şu an için doğrudan çalışmamaktadır** ve güncellenmesi veya repodan en son kodların çekilmesi (main.zip upgrade) gerekmektedir. 

---

## 🛠️ Çalışma Prensibi

Oturum yönetimi için `load_cookies()` fonksiyonuna X çerezleri (örneğin: `auth_token` ve `ct0`) aktarılır. Başarılı bir doğrulama sonrasında `tweety_session.tw_session` dosyası oluşturulup çerezler burada saklanır.

---

## 🚀 Yetenekler ve Kapsam

*   **Profil Detayları (`get_user_info`):** Kullanıcı adı ile profil detaylarını çekme.
*   **Takipçiler (`get_user_followers`):** Hedef hesabın takipçi listesi.
*   **Takip Edilenler (`get_user_followings`):** Hedef hesabın takip ettiği kişiler.
*   **Profil Tweetleri (`get_tweets`):** Kullanıcı timeline listesi.
*   **Tweet Arama (`search`):** Sorgu bazlı tweet araması.
*   **Excel Çıktısı (Raporlama):** Toplanan tüm verileri veya hata oluştuğunda hata raporunu `tweety/tweety_results.xlsx` dosyasına yazar.

---

## 💻 Kurulum ve Test Rehberi

### 1. Bağımlılıkları Yükleme
```bash
pip install -r tweety/requirements.txt
```

### 2. Test Scriptini Çalıştırma
```bash
python tweety/example.py
```

* Çalışma esnasında X animasyon anahtarları değiştiği için kütüphane hata verecektir. Hata detayları yakalanarak otomatik olarak `tweety/tweety_results.xlsx` dosyasındaki ilk sekmeye **"HATA RAPORU"** olarak kaydedilmektedir.
* Kütüphane güncellendiğinde veya yamalandığında `example.py` kodunda değişiklik yapmadan doğrudan Excel çıktısı (5 sekme halinde) üretilecektir.
