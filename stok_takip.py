"""
Stok Yönetimi ve Karar Destek Sistemi — v3
--------------------------------------------
Küçük bir işletmenin ürün stoklarını yönetmesi ve stokla ilgili
kararları veri temelli almasını sağlayan, konsol tabanlı bir uygulama.

v2'de eklenenler:
- Basit kullanıcı girişi (şifreler hashlenerek saklanır, 3 yanlış denemede kilitlenir)
- Kategoriye göre ürün filtreleme / arama
- En çok satan ürünler raporu (SQL GROUP BY + ORDER BY)
- Excel'e aktarma: ürün listesi ve satış raporu (openpyxl, biçimlendirilmiş)
- Grafik: kategori bazlı stok dağılımı ve günlük satış trendi (matplotlib, PNG)
- Konsolda tabulate ile daha okunur tablo çıktısı

v3'te eklenen Karar Destek Sistemi (KDS) modülü:
- ABC Analizi: ürünleri ciroya katkılarına göre A/B/C sınıflarına ayırır (Pareto/80-20 prensibi)
- Talep Tahmini: hareketli ortalama yöntemiyle önümüzdeki dönem satış tahmini üretir
- Yeniden Sipariş Noktası (ROP) ve sipariş miktarı önerisi: tedarik süresi ve
  güvenlik stoğu parametreleriyle "ne zaman, ne kadar sipariş verilmeli" sorusuna cevap verir
- Duyarlılık Analizi (What-if): kritik stok eşiği değiştirildiğinde kaç ürünün
  etkileneceğini karşılaştırmalı olarak gösterir — karar vericinin farklı
  senaryoları karşılaştırmasını sağlayan klasik bir KDS tekniğidir

Kullanım:
    pip install openpyxl matplotlib tabulate
    python stok_takip.py
    (ilk giriş: kullanıcı adı "admin", şifre "admin123")
"""

import sqlite3
import hashlib
import getpass
from datetime import datetime, timedelta
from collections import defaultdict

from tabulate import tabulate
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import matplotlib
matplotlib.use("Agg")  # ekran gerektirmeyen, dosyaya kaydeden mod
import matplotlib.pyplot as plt

DB_ADI = "stok.db"
KRITIK_STOK_ESIGI = 5
MAX_GIRIS_DENEME = 3


# ------------------------------------------------------------------
# Veritabanı bağlantısı ve kurulum
# ------------------------------------------------------------------
def baglanti_al():
    conn = sqlite3.connect(DB_ADI)
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def sifre_hashle(sifre: str) -> str:
    """Şifreyi düz metin olarak DEĞİL, SHA-256 hash'i olarak saklarız."""
    return hashlib.sha256(sifre.encode("utf-8")).hexdigest()


def veritabani_kur():
    conn = baglanti_al()
    cur = conn.cursor()

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS urunler (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ad TEXT NOT NULL UNIQUE,
            kategori TEXT,
            fiyat REAL NOT NULL CHECK (fiyat >= 0),
            stok INTEGER NOT NULL CHECK (stok >= 0)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS hareketler (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            urun_id INTEGER NOT NULL,
            tur TEXT NOT NULL,              -- 'GIRIS' veya 'SATIS'
            miktar INTEGER NOT NULL,
            tarih TEXT NOT NULL,
            FOREIGN KEY (urun_id) REFERENCES urunler(id)
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS kullanicilar (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kullanici_adi TEXT NOT NULL UNIQUE,
            sifre_hash TEXT NOT NULL
        )
        """
    )

    cur.execute("SELECT COUNT(*) FROM kullanicilar")
    if cur.fetchone()[0] == 0:
        cur.execute(
            "INSERT INTO kullanicilar (kullanici_adi, sifre_hash) VALUES (?, ?)",
            ("admin", sifre_hashle("admin123")),
        )
        print("İlk kurulum: varsayılan kullanıcı oluşturuldu -> admin / admin123")
        print("(Güvenlik için ilk girişten sonra şifreni değiştirmen önerilir.)")

    conn.commit()
    conn.close()


# ------------------------------------------------------------------
# Güvenlik / Giriş
# ------------------------------------------------------------------
def giris_yap():
    conn = baglanti_al()
    deneme = 0
    while deneme < MAX_GIRIS_DENEME:
        kullanici_adi = input("Kullanıcı adı: ").strip()
        sifre = getpass.getpass("Şifre: ")
        hash_ = sifre_hashle(sifre)

        cur = conn.execute(
            "SELECT id FROM kullanicilar WHERE kullanici_adi = ? AND sifre_hash = ?",
            (kullanici_adi, hash_),
        )
        if cur.fetchone():
            print(f"Hoş geldin, {kullanici_adi}!")
            conn.close()
            return True

        deneme += 1
        kalan = MAX_GIRIS_DENEME - deneme
        if kalan > 0:
            print(f"Hatalı kullanıcı adı veya şifre. Kalan deneme: {kalan}")
        else:
            print("Çok fazla hatalı deneme. Program sonlandırılıyor.")

    conn.close()
    return False


def sifre_degistir():
    conn = baglanti_al()
    kullanici_adi = input("Şifresi değişecek kullanıcı adı: ").strip()
    cur = conn.execute("SELECT id FROM kullanicilar WHERE kullanici_adi = ?", (kullanici_adi,))
    if not cur.fetchone():
        print("Hata: kullanıcı bulunamadı.")
        conn.close()
        return
    yeni_sifre = getpass.getpass("Yeni şifre: ")
    conn.execute(
        "UPDATE kullanicilar SET sifre_hash = ? WHERE kullanici_adi = ?",
        (sifre_hashle(yeni_sifre), kullanici_adi),
    )
    conn.commit()
    conn.close()
    print("Şifre güncellendi.")


# ------------------------------------------------------------------
# Ürün / stok işlemleri
# ------------------------------------------------------------------
def urun_ekle(ad, kategori, fiyat, stok):
    conn = baglanti_al()
    try:
        conn.execute(
            "INSERT INTO urunler (ad, kategori, fiyat, stok) VALUES (?, ?, ?, ?)",
            (ad, kategori, fiyat, stok),
        )
        conn.commit()
        print(f"'{ad}' başarıyla eklendi.")
    except sqlite3.IntegrityError:
        print(f"Hata: '{ad}' adlı ürün zaten kayıtlı.")
    finally:
        conn.close()


def urunleri_getir(kategori_filtresi=None):
    conn = baglanti_al()
    if kategori_filtresi:
        cur = conn.execute(
            "SELECT id, ad, kategori, fiyat, stok FROM urunler WHERE kategori LIKE ? ORDER BY ad",
            (f"%{kategori_filtresi}%",),
        )
    else:
        cur = conn.execute("SELECT id, ad, kategori, fiyat, stok FROM urunler ORDER BY ad")
    urunler = cur.fetchall()
    conn.close()
    return urunler


def urunleri_listele(kategori_filtresi=None):
    urunler = urunleri_getir(kategori_filtresi)
    if not urunler:
        print("Kayıtlı ürün bulunmuyor.")
        return

    satirlar = []
    for u in urunler:
        uyari = "⚠ KRİTİK" if u[4] < KRITIK_STOK_ESIGI else ""
        satirlar.append([u[0], u[1], u[2] or "-", f"{u[3]:.2f}", u[4], uyari])

    print(
        tabulate(
            satirlar,
            headers=["ID", "Ürün", "Kategori", "Fiyat", "Stok", "Durum"],
            tablefmt="simple",
        )
    )


def stok_hareketi_kaydet(urun_id, tur, miktar):
    conn = baglanti_al()
    conn.execute(
        "INSERT INTO hareketler (urun_id, tur, miktar, tarih) VALUES (?, ?, ?, ?)",
        (urun_id, tur, miktar, datetime.now().strftime("%Y-%m-%d %H:%M")),
    )
    conn.commit()
    conn.close()


def stok_girisi_yap(urun_id, miktar):
    conn = baglanti_al()
    cur = conn.execute("SELECT ad FROM urunler WHERE id = ?", (urun_id,))
    row = cur.fetchone()
    if not row:
        print("Hata: Bu ID'ye sahip ürün bulunamadı.")
        conn.close()
        return
    conn.execute("UPDATE urunler SET stok = stok + ? WHERE id = ?", (miktar, urun_id))
    conn.commit()
    conn.close()
    stok_hareketi_kaydet(urun_id, "GIRIS", miktar)
    print(f"'{row[0]}' için {miktar} adet stok girişi yapıldı.")


def satis_yap(urun_id, miktar):
    conn = baglanti_al()
    cur = conn.execute("SELECT ad, stok FROM urunler WHERE id = ?", (urun_id,))
    row = cur.fetchone()
    if not row:
        print("Hata: Bu ID'ye sahip ürün bulunamadı.")
        conn.close()
        return
    ad, mevcut_stok = row
    if miktar > mevcut_stok:
        print(f"Hata: Yetersiz stok. Mevcut stok: {mevcut_stok}")
        conn.close()
        return
    conn.execute("UPDATE urunler SET stok = stok - ? WHERE id = ?", (miktar, urun_id))
    conn.commit()
    conn.close()
    stok_hareketi_kaydet(urun_id, "SATIS", miktar)
    print(f"'{ad}' için {miktar} adet satış kaydedildi.")


def urun_sil(urun_id):
    conn = baglanti_al()
    cur = conn.execute("SELECT ad FROM urunler WHERE id = ?", (urun_id,))
    row = cur.fetchone()
    if not row:
        print("Hata: Bu ID'ye sahip ürün bulunamadı.")
    else:
        conn.execute("DELETE FROM hareketler WHERE urun_id = ?", (urun_id,))
        conn.execute("DELETE FROM urunler WHERE id = ?", (urun_id,))
        conn.commit()
        print(f"'{row[0]}' silindi.")
    conn.close()


# ------------------------------------------------------------------
# Raporlar
# ------------------------------------------------------------------
def kritik_stok_raporu():
    conn = baglanti_al()
    cur = conn.execute(
        "SELECT ad, stok FROM urunler WHERE stok < ? ORDER BY stok", (KRITIK_STOK_ESIGI,)
    )
    kritikler = cur.fetchall()
    conn.close()

    if not kritikler:
        print("Kritik seviyede ürün yok.")
        return
    print(f"\n⚠ Kritik Stok Uyarısı (eşik: {KRITIK_STOK_ESIGI}):")
    print(tabulate(kritikler, headers=["Ürün", "Stok"], tablefmt="simple"))


def satis_gecmisi_raporu():
    conn = baglanti_al()
    cur = conn.execute(
        """
        SELECT u.ad, h.tur, h.miktar, h.tarih
        FROM hareketler h
        JOIN urunler u ON u.id = h.urun_id
        ORDER BY h.tarih DESC
        LIMIT 20
        """
    )
    kayitlar = cur.fetchall()
    conn.close()
    if not kayitlar:
        print("Henüz hareket kaydı yok.")
        return
    print(tabulate(kayitlar, headers=["Ürün", "Tür", "Miktar", "Tarih"], tablefmt="simple"))


def en_cok_satan_urunler_raporu(limit=5):
    """SQL GROUP BY + ORDER BY ile en çok satan ürünleri getirir."""
    conn = baglanti_al()
    cur = conn.execute(
        """
        SELECT u.ad, SUM(h.miktar) AS toplam_satis, SUM(h.miktar * u.fiyat) AS toplam_ciro
        FROM hareketler h
        JOIN urunler u ON u.id = h.urun_id
        WHERE h.tur = 'SATIS'
        GROUP BY u.id
        ORDER BY toplam_satis DESC
        LIMIT ?
        """,
        (limit,),
    )
    sonuc = cur.fetchall()
    conn.close()

    if not sonuc:
        print("Henüz satış kaydı yok.")
        return
    satirlar = [[ad, adet, f"{ciro:.2f} TL"] for ad, adet, ciro in sonuc]
    print(f"\n🏆 En Çok Satan {limit} Ürün:")
    print(tabulate(satirlar, headers=["Ürün", "Toplam Satış (adet)", "Toplam Ciro"], tablefmt="simple"))


# ------------------------------------------------------------------
# Excel'e aktarma
# ------------------------------------------------------------------
def excele_aktar():
    urunler = urunleri_getir()
    conn = baglanti_al()
    cur = conn.execute(
        """
        SELECT u.ad, h.tur, h.miktar, h.tarih
        FROM hareketler h
        JOIN urunler u ON u.id = h.urun_id
        ORDER BY h.tarih DESC
        """
    )
    hareketler = cur.fetchall()
    conn.close()

    wb = openpyxl.Workbook()

    baslik_font = Font(bold=True, color="FFFFFF")
    baslik_dolgu = PatternFill(start_color="0F6E5E", end_color="0F6E5E", fill_type="solid")

    # --- Sayfa 1: Ürünler ---
    ws1 = wb.active
    ws1.title = "Ürünler"
    basliklar = ["ID", "Ürün", "Kategori", "Fiyat (TL)", "Stok", "Durum"]
    ws1.append(basliklar)
    for col in range(1, len(basliklar) + 1):
        c = ws1.cell(row=1, column=col)
        c.font = baslik_font
        c.fill = baslik_dolgu
        c.alignment = Alignment(horizontal="center")

    for u in urunler:
        durum = "KRİTİK" if u[4] < KRITIK_STOK_ESIGI else "Normal"
        ws1.append([u[0], u[1], u[2] or "-", u[3], u[4], durum])

    for i, genislik in enumerate([6, 24, 16, 12, 8, 10], start=1):
        ws1.column_dimensions[chr(64 + i)].width = genislik

    # --- Sayfa 2: Stok Hareketleri ---
    ws2 = wb.create_sheet("Stok Hareketleri")
    basliklar2 = ["Ürün", "Tür", "Miktar", "Tarih"]
    ws2.append(basliklar2)
    for col in range(1, len(basliklar2) + 1):
        c = ws2.cell(row=1, column=col)
        c.font = baslik_font
        c.fill = baslik_dolgu
        c.alignment = Alignment(horizontal="center")

    for h in hareketler:
        ws2.append(list(h))

    for i, genislik in enumerate([24, 10, 10, 18], start=1):
        ws2.column_dimensions[chr(64 + i)].width = genislik

    dosya_adi = f"stok_raporu_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    wb.save(dosya_adi)
    print(f"Rapor '{dosya_adi}' olarak kaydedildi.")


# ------------------------------------------------------------------
# Grafikler
# ------------------------------------------------------------------
def kategori_stok_grafigi():
    urunler = urunleri_getir()
    if not urunler:
        print("Grafik oluşturmak için ürün kaydı yok.")
        return

    kategori_toplam = defaultdict(int)
    for u in urunler:
        kategori_toplam[u[2] or "Diğer"] += u[4]

    kategoriler = list(kategori_toplam.keys())
    degerler = list(kategori_toplam.values())

    plt.figure(figsize=(7, 4.5))
    plt.bar(kategoriler, degerler, color="#0F6E5E")
    plt.title("Kategoriye Göre Toplam Stok Adedi")
    plt.xlabel("Kategori")
    plt.ylabel("Stok Adedi")
    plt.tight_layout()

    dosya_adi = "kategori_stok_grafigi.png"
    plt.savefig(dosya_adi)
    plt.close()
    print(f"Grafik '{dosya_adi}' olarak kaydedildi.")


def satis_trend_grafigi():
    conn = baglanti_al()
    cur = conn.execute(
        """
        SELECT substr(tarih, 1, 10) AS gun, SUM(miktar) AS toplam
        FROM hareketler
        WHERE tur = 'SATIS'
        GROUP BY gun
        ORDER BY gun
        """
    )
    veri = cur.fetchall()
    conn.close()

    if not veri:
        print("Grafik oluşturmak için satış kaydı yok.")
        return

    gunler = [row[0] for row in veri]
    toplamlar = [row[1] for row in veri]

    plt.figure(figsize=(7, 4.5))
    plt.plot(gunler, toplamlar, marker="o", color="#0F6E5E")
    plt.title("Günlük Satış Trendi")
    plt.xlabel("Tarih")
    plt.ylabel("Satılan Adet")
    plt.xticks(rotation=45, ha="right")
    plt.tight_layout()

    dosya_adi = "satis_trend_grafigi.png"
    plt.savefig(dosya_adi)
    plt.close()
    print(f"Grafik '{dosya_adi}' olarak kaydedildi.")


# ------------------------------------------------------------------
# KARAR DESTEK SİSTEMİ (KDS) MODÜLÜ
# ------------------------------------------------------------------

def abc_analizi():
    """
    Ürünleri toplam ciroya katkılarına göre A / B / C sınıflarına ayırır
    (Pareto / 80-20 prensibi):
      A sınıfı -> kümülatif cironun ilk %80'ini oluşturan ürünler (en kritik)
      B sınıfı -> kümülatif %80-95 aralığı
      C sınıfı -> kalan %95-100 aralığı (en düşük öncelik)

    Karar destek açısından: A sınıfı ürünlerde stok kontrolü ve tedarikçi
    ilişkisi çok daha sıkı takip edilmelidir; C sınıfı ürünlere ayrılan
    yönetim zamanı en aza indirilebilir.
    """
    conn = baglanti_al()
    cur = conn.execute(
        """
        SELECT u.ad, SUM(h.miktar * u.fiyat) AS ciro
        FROM hareketler h
        JOIN urunler u ON u.id = h.urun_id
        WHERE h.tur = 'SATIS'
        GROUP BY u.id
        ORDER BY ciro DESC
        """
    )
    veri = cur.fetchall()
    conn.close()

    if not veri:
        print("ABC analizi için satış kaydı bulunmuyor.")
        return

    toplam_ciro = sum(ciro for _, ciro in veri)
    if toplam_ciro <= 0:
        print("ABC analizi için yeterli ciro verisi yok.")
        return

    satirlar = []
    kumulatif = 0.0
    for ad, ciro in veri:
        kumulatif += ciro
        kumulatif_yuzde = (kumulatif / toplam_ciro) * 100
        if kumulatif_yuzde <= 80:
            sinif = "A"
        elif kumulatif_yuzde <= 95:
            sinif = "B"
        else:
            sinif = "C"
        satirlar.append([ad, f"{ciro:.2f} TL", f"%{(ciro/toplam_ciro)*100:.1f}", f"%{kumulatif_yuzde:.1f}", sinif])

    print("\n📊 ABC Analizi (Pareto — ciroya katkı)")
    print(tabulate(satirlar, headers=["Ürün", "Ciro", "Pay", "Kümülatif Pay", "Sınıf"], tablefmt="simple"))
    print("\nYorum: A sınıfı ürünler toplam cironun ~%80'ini oluşturur -> stok ve")
    print("tedarik kararlarında önceliklendirilmelidir. C sınıfı ürünlerde daha")
    print("esnek stok politikaları uygulanabilir.")


def _ortalama_gunluk_satis(urun_id):
    """Bir ürünün ilk hareketinden bugüne kadarki ortalama günlük satış hızını hesaplar."""
    conn = baglanti_al()
    cur = conn.execute(
        "SELECT MIN(tarih) FROM hareketler WHERE urun_id = ?", (urun_id,)
    )
    ilk_tarih_str = cur.fetchone()[0]
    cur = conn.execute(
        "SELECT COALESCE(SUM(miktar), 0) FROM hareketler WHERE urun_id = ? AND tur = 'SATIS'",
        (urun_id,),
    )
    toplam_satis = cur.fetchone()[0]
    conn.close()

    if not ilk_tarih_str or toplam_satis == 0:
        return 0.0

    ilk_tarih = datetime.strptime(ilk_tarih_str[:10], "%Y-%m-%d")
    gun_sayisi = max((datetime.now() - ilk_tarih).days + 1, 1)
    return toplam_satis / gun_sayisi


def talep_tahmini():
    """
    Basit Hareketli Ortalama (Moving Average) yöntemiyle ürünlerin
    önümüzdeki 7 ve 30 günlük talebini tahmin eder. KDS derslerinde
    görülen en temel tahminleme tekniklerinden biridir; ileri seviyede
    ağırlıklı hareketli ortalama veya üstel düzeltme ile geliştirilebilir.
    """
    urunler = urunleri_getir()
    if not urunler:
        print("Tahmin için ürün kaydı yok.")
        return

    satirlar = []
    for u in urunler:
        urun_id, ad = u[0], u[1]
        ortalama = _ortalama_gunluk_satis(urun_id)
        if ortalama == 0:
            continue
        satirlar.append([ad, f"{ortalama:.2f}", f"{ortalama*7:.1f}", f"{ortalama*30:.1f}"])

    if not satirlar:
        print("Tahmin üretmek için yeterli satış geçmişi yok.")
        return

    print("\n📈 Talep Tahmini (Hareketli Ortalama Yöntemi)")
    print(tabulate(satirlar, headers=["Ürün", "Ort. Günlük Satış", "7 Günlük Tahmin", "30 Günlük Tahmin"], tablefmt="simple"))


def yeniden_siparis_noktasi():
    """
    Yeniden Sipariş Noktası (ROP - Reorder Point) hesaplar ve mevcut stoğu
    bu noktayla karşılaştırarak sipariş önerisi sunar.

        ROP = (Ortalama Günlük Satış x Tedarik Süresi) + Güvenlik Stoğu

    Mevcut stok ROP'un altındaysa, stok tükenmeden yeni sipariş verilmesi
    önerilir. Bu, KDS'de kullanılan klasik envanter karar modellerinden biridir.
    """
    urunler = urunleri_getir()
    if not urunler:
        print("Ürün kaydı yok.")
        return

    try:
        tedarik_suresi = int(input("Tedarikçi teslim süresi (gün) [varsayılan 7]: ").strip() or 7)
        guvenlik_stogu = int(input("Güvenlik stoğu (adet) [varsayılan 3]: ").strip() or 3)
    except ValueError:
        print("Hata: Sayısal bir değer girmelisiniz.")
        return

    satirlar = []
    for u in urunler:
        urun_id, ad, _, _, mevcut_stok = u
        ortalama = _ortalama_gunluk_satis(urun_id)
        rop = (ortalama * tedarik_suresi) + guvenlik_stogu

        if mevcut_stok <= rop:
            onerilen_siparis = max(round(rop + guvenlik_stogu - mevcut_stok), 0)
            durum = "SİPARİŞ VER"
        else:
            onerilen_siparis = 0
            durum = "Yeterli"

        satirlar.append([ad, mevcut_stok, f"{rop:.1f}", onerilen_siparis, durum])

    print(f"\n📦 Yeniden Sipariş Noktası Analizi (Tedarik süresi: {tedarik_suresi} gün, Güvenlik stoğu: {guvenlik_stogu})")
    print(tabulate(satirlar, headers=["Ürün", "Mevcut Stok", "ROP", "Önerilen Sipariş", "Durum"], tablefmt="simple"))
    print("\nYorum: Mevcut stoğu ROP değerinin altında kalan ürünler için sipariş")
    print("verilmesi, stok tükenmesi (stockout) riskini azaltır.")


def duyarlilik_analizi():
    """
    What-if / Duyarlılık Analizi: kritik stok eşiği farklı senaryolarda
    değiştirildiğinde kaç ürünün 'kritik' sayılacağını karşılaştırır.
    Karar vericinin farklı eşik seçeneklerinin etkisini görmesini sağlar.
    """
    urunler = urunleri_getir()
    if not urunler:
        print("Analiz için ürün kaydı yok.")
        return

    stoklar = [u[4] for u in urunler]
    senaryolar = [3, 5, 8, 10, 15]

    satirlar = []
    for esik in senaryolar:
        kritik_sayisi = sum(1 for s in stoklar if s < esik)
        oran = (kritik_sayisi / len(stoklar)) * 100
        satirlar.append([esik, kritik_sayisi, f"%{oran:.1f}"])

    print(f"\n🔍 Duyarlılık Analizi — Kritik Stok Eşiği Senaryoları (toplam {len(stoklar)} ürün)")
    print(tabulate(satirlar, headers=["Eşik Değeri", "Kritik Ürün Sayısı", "Toplam İçindeki Oran"], tablefmt="simple"))
    print("\nYorum: Eşik değeri yükseldikçe daha fazla ürün 'kritik' sınıfına girer.")
    print("Bu tablo, işletmenin ne kadar temkinli bir stok politikası izlemek")
    print("istediğine karar vermesine yardımcı olur (düşük eşik = az uyarı ama")
    print("stoksuz kalma riski; yüksek eşik = daha fazla uyarı ama daha güvenli).")


# ------------------------------------------------------------------
# Menü
# ------------------------------------------------------------------
def menu():
    veritabani_kur()

    if not giris_yap():
        return

    islemler = {
        "1": "Ürün Ekle",
        "2": "Ürünleri Listele",
        "3": "Kategoriye Göre Filtrele",
        "4": "Stok Girişi Yap",
        "5": "Satış Yap",
        "6": "Ürün Sil",
        "7": "Kritik Stok Raporu",
        "8": "Satış Geçmişi (son 20 hareket)",
        "9": "En Çok Satan Ürünler",
        "10": "Excel'e Aktar (.xlsx)",
        "11": "Kategori Bazlı Stok Grafiği (.png)",
        "12": "Günlük Satış Trend Grafiği (.png)",
        "13": "Şifre Değiştir",
        "--": "----- Karar Destek Sistemi (KDS) -----",
        "14": "ABC Analizi (Pareto)",
        "15": "Talep Tahmini (Hareketli Ortalama)",
        "16": "Yeniden Sipariş Noktası ve Sipariş Önerisi",
        "17": "Duyarlılık Analizi (What-if)",
        "0": "Çıkış",
    }

    while True:
        print("\n===== STOK TAKİP SİSTEMİ =====")
        for k, v in islemler.items():
            if k == "--":
                print(v)
            else:
                print(f"{k}. {v}")

        secim = input("Seçiminiz: ").strip()

        if secim == "1":
            ad = input("Ürün adı: ").strip()
            kategori = input("Kategori: ").strip()
            try:
                fiyat = float(input("Fiyat: ").strip())
                stok = int(input("Başlangıç stok adedi: ").strip())
                urun_ekle(ad, kategori, fiyat, stok)
            except ValueError:
                print("Hata: Fiyat ve stok sayısal olmalı.")

        elif secim == "2":
            urunleri_listele()

        elif secim == "3":
            kategori = input("Aranacak kategori (parçalı yazılabilir): ").strip()
            urunleri_listele(kategori_filtresi=kategori)

        elif secim == "4":
            urunleri_listele()
            try:
                uid = int(input("Stok girişi yapılacak ürün ID: ").strip())
                miktar = int(input("Girecek miktar: ").strip())
                stok_girisi_yap(uid, miktar)
            except ValueError:
                print("Hata: ID ve miktar sayısal olmalı.")

        elif secim == "5":
            urunleri_listele()
            try:
                uid = int(input("Satışı yapılacak ürün ID: ").strip())
                miktar = int(input("Satılan miktar: ").strip())
                satis_yap(uid, miktar)
            except ValueError:
                print("Hata: ID ve miktar sayısal olmalı.")

        elif secim == "6":
            urunleri_listele()
            try:
                uid = int(input("Silinecek ürün ID: ").strip())
                urun_sil(uid)
            except ValueError:
                print("Hata: ID sayısal olmalı.")

        elif secim == "7":
            kritik_stok_raporu()

        elif secim == "8":
            satis_gecmisi_raporu()

        elif secim == "9":
            en_cok_satan_urunler_raporu()

        elif secim == "10":
            excele_aktar()

        elif secim == "11":
            kategori_stok_grafigi()

        elif secim == "12":
            satis_trend_grafigi()

        elif secim == "13":
            sifre_degistir()

        elif secim == "14":
            abc_analizi()

        elif secim == "15":
            talep_tahmini()

        elif secim == "16":
            yeniden_siparis_noktasi()

        elif secim == "17":
            duyarlilik_analizi()

        elif secim == "0":
            print("Programdan çıkılıyor...")
            break

        else:
            print("Geçersiz seçim, tekrar deneyin.")


if __name__ == "__main__":
    menu()