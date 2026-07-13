# Stok Yönetimi ve Karar Destek Sistemi

Küçük ve orta ölçekli bir işletmenin ürün stoklarını yönetmesi **ve
stokla ilgili kararları veri temelli alması** için geliştirilmiş,
**Python** ve **SQLite** tabanlı, çok özellikli bir konsol uygulaması.

## Neden bu proje?

Yönetim Bilişim Sistemleri eğitimimde aldığım **Karar Destek Sistemleri
(KDS)** dersindeki temel teknikleri (ABC analizi, talep tahmini,
yeniden sipariş noktası, duyarlılık analizi), veritabanı yönetimi ve
raporlama becerileriyle birleştirerek, bir işletmenin stok kararlarını
nasıl veri ile destekleyebileceğini uçtan uca modelledim.

## Özellikler

**Temel işlemler**
- Ürün ekleme, listeleme, kategoriye göre filtreleme ve silme
- Stok girişi ve satış işlemleri (stok miktarı otomatik güncellenir)
- Veri bütünlüğü kontrolleri (negatif stok/fiyat engellenir, yetersiz stokla satış engellenir)

**Raporlama & Analiz**
- Kritik stok seviyesinin altına düşen ürünler için uyarı raporu
- SQL `GROUP BY` / `ORDER BY` ile en çok satan ürünler ve ciro raporu
- Tüm stok hareketlerinin (giriş/satış) tarihli kaydı

**Karar Destek Sistemi (KDS) Modülü**
- **ABC Analizi (Pareto/80-20):** ürünleri ciroya katkılarına göre A/B/C sınıflarına ayırır, hangi ürünlerin daha sıkı takip edilmesi gerektiğini gösterir
- **Talep Tahmini:** hareketli ortalama yöntemiyle 7 ve 30 günlük satış tahmini üretir
- **Yeniden Sipariş Noktası (ROP):** `ROP = Ortalama Günlük Satış × Tedarik Süresi + Güvenlik Stoğu` formülüyle "ne zaman, ne kadar sipariş verilmeli" sorusuna otomatik cevap üretir
- **Duyarlılık Analizi (What-if):** kritik stok eşiği farklı senaryolarda değiştirildiğinde kaç ürünün etkileneceğini karşılaştırmalı gösterir

**Excel & Görselleştirme**
- Ürün listesi ve stok hareketlerini biçimlendirilmiş **.xlsx** raporu olarak dışa aktarma (openpyxl)
- Kategoriye göre stok dağılımı ve günlük satış trendi için otomatik **grafik (.png)** üretimi (matplotlib)

**Güvenlik**
- Basit kullanıcı girişi; şifreler düz metin değil, **SHA-256 hash** olarak saklanır
- 3 hatalı denemede oturum kilitlenir (temel brute-force koruması)
- Kullanıcı şifresini değiştirme özelliği

## Kullanılan Teknolojiler

- **Python 3**
- **SQLite3** — ilişkisel veritabanı yönetimi (`CREATE TABLE`, `JOIN`, `GROUP BY`, `CHECK`, `FOREIGN KEY`)
- **openpyxl** — Excel raporu oluşturma
- **matplotlib** — veri görselleştirme
- **tabulate** — konsolda okunur tablo çıktısı
- **hashlib** — şifre hashleme

## Veritabanı Yapısı

- **urunler**: id, ad, kategori, fiyat, stok
- **hareketler**: id, urun_id (FK), tur (GIRIS/SATIS), miktar, tarih
- **kullanicilar**: id, kullanici_adi, sifre_hash

## Kurulum ve Çalıştırma

```bash
pip install openpyxl matplotlib tabulate
python stok_takip.py
```

İlk çalıştırmada `admin` / `admin123` kullanıcısı otomatik oluşturulur
(giriş yaptıktan sonra şifreni değiştirmen önerilir — menüde "13. Şifre
Değiştir" seçeneği var).

## Menü

```
===== STOK TAKİP SİSTEMİ =====
1. Ürün Ekle
2. Ürünleri Listele
3. Kategoriye Göre Filtrele
4. Stok Girişi Yap
5. Satış Yap
6. Ürün Sil
7. Kritik Stok Raporu
8. Satış Geçmişi (son 20 hareket)
9. En Çok Satan Ürünler
10. Excel'e Aktar (.xlsx)
11. Kategori Bazlı Stok Grafiği (.png)
12. Günlük Satış Trend Grafiği (.png)
13. Şifre Değiştir
----- Karar Destek Sistemi (KDS) -----
14. ABC Analizi (Pareto)
15. Talep Tahmini (Hareketli Ortalama)
16. Yeniden Sipariş Noktası ve Sipariş Önerisi
17. Duyarlılık Analizi (What-if)
0. Çıkış
```

## KDS Modülü Nasıl Çalışır? (Kısa Özet)

| Teknik | Mantık | Karar vericiye faydası |
|---|---|---|
| ABC Analizi | Ürünleri ciroya katkılarına göre sıralar, kümülatif %80/%95 sınırlarıyla A/B/C sınıflarına ayırır | Hangi ürünlere daha fazla stok yönetimi zamanı ayrılmalı? |
| Talep Tahmini | Geçmiş satışların ortalama günlük hızını hesaplayıp geleceğe yansıtır | Önümüzdeki dönemde ne kadar satış bekleniyor? |
| Yeniden Sipariş Noktası | Tedarik süresi ve güvenlik stoğunu hesaba katarak eşik stok seviyesi belirler | Sipariş ne zaman ve ne kadar verilmeli? |
| Duyarlılık Analizi | Farklı eşik senaryolarını karşılaştırır | Hangi kritik stok politikası daha mantıklı? |

## Geliştirme Fikirleri

- Web arayüzü eklenmesi (Flask/Django)
- Ağırlıklı hareketli ortalama veya üstel düzeltme ile daha gelişmiş tahminleme
- Ekonomik Sipariş Miktarı (EOQ) modelinin eklenmesi
- Çoklu kullanıcı yetkilendirmesi (admin / personel rolleri)

---
Gamze Uysal — Yönetim Bilişim Sistemleri, Ankara Bilim Üniversitesi