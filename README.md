# Excel İş Zekası, Operasyonel Analitik Portföyü

Bu depo; perakende, e-ticaret, üretim kalite kontrol,satış takibi ve donanım tedarik zinciri süreçlerini uçtan uca analiz etmek amacıyla oluşturulmuştur **dinamik Microsoft Excel ve VBA (Makro) raporlama** projelerini içerir. 

Projelerde 400 satırlık operasyonel kayıtlardan **273.900+ satırlık** yüksek hacimli veri setlerine kadar farklı ölçeklerde veri modelleme, dinamik formül mimarileri, çoklu Pivot Tablolar, Dilimleyiciler ve VBA tabanlı sayfa/görünüm tuşları eklenmiştir.

---

## Depo İçeriği ve Projeler

### 1. Elektronik Eşya Satış, Kanal ve Stok Yönetimi Dashboard'u
**Dosya:** 01_Elektronik_Satis_ve_Stok_Analizi.xlsx

Beyaz eşya, ankastre ve küçük ev aletleri kategorilerinde faaliyet gösteren Şube ve E-Ticaret satış hattı olarak. Bir işletmenin 5 yıllık (2019–2023) satış, kârlılık ve stok operasyonlarını izlemek üzere tasarlanmıştır.

* **İş Problemi ve Çözüm:** Fiziksel şubeler ile online pazaryerlerinin performansını bölge ve çeyrek bazında karşılaştırmak, gerçekleşen satışları yıllık hedefler ve depo stoklarıyla eşleştirerek stok planlamasını desteklemek.
* **Öne Çıkan Modüller:**
  * **Genel, E-Ticaret ve Bölge Dashboard'ları (dashbord, E-Ticaret, Bölgeler):** Çeyreklik ve yıllık bazda ciro, net kâr tutarı, satış adedi ve müşteri değerlendirme puanlarının dinamik takibi.
    **--GENEL DASHBOARD--**
    <img width="1895" height="792" alt="image" src="https://github.com/user-attachments/assets/6542bec4-c3b6-4aaf-b3db-798cb617159e" />
    **--E-Ticaret-Firmaları-Dashboard--**
    <img width="1883" height="788" alt="image" src="https://github.com/user-attachments/assets/7cdd4cce-3fb4-47f5-9895-e6c5552b31fd" />
    **--Bölgelere-Ait-Dashboard--**
    <img width="1895" height="796" alt="image" src="https://github.com/user-attachments/assets/5e8a5de9-5714-4f78-9d22-741131d43572" />

  * **Hedef ve Stok Kontrolü (Hedeflenen Kalan Stok):** Ürün bazında hedeflenen satış adetleri ile depo toplam stoklarının karşılaştırılması.
  * **Dinamik Ürün Kartı (Ürün Özellikler & Fotoğraflar):** Seçilen ürüne göre garanti süresi, enerji sınıfı, teknik özellikler ve ürün görselinin otomatik getirildiği etkileşimli katalog yapısı.
  * **Veri Modeli (VeriSeti & pivot):** 1.900 satırlık işlem verisi üzerinde yapılandırılmış Excel Tabloları ve Pivot özetleri.
* **Kullanılan Teknikler:** ÇOKETOPLA,ÇOKEĞERORTALAMA, ÇAPRAZARA, DÜŞEYARA,KAÇINCI, İç İçe EĞER, BİRLEŞTİR, Ad Tanımlama ve Veri Doğrulama.

---

### 2. Üretim Kalite Kontrol ve Kalitesizlik Maliyeti Raporu
**Dosya:** 02_Uretim_Kalite_Kontrol_ve_Fire_Raporu.xlsx

Üretim hattından çıkan ürünlerin sağlam/fire oranlarını izlemek, fire kaynaklı doğrudan maliyet kayıplarını hesaplamak ve şehir bazlı satış dağılımını analiz etmek için geliştirilmiş raporudur.

* **İş Problemi ve Çözüm:** Üretim adetleri içerisindeki fire oranlarını ürün ve tarih kırılımında tespit ederek operasyonel verimsizlikleri görünür kılmak ve kalitesizlik maliyetinin ciro üzerindeki etkisini ölçmek.
* **Öne Çıkan Modüller:**
  * **Yönetici Özeti (Dashboard):** Ürün grubu bazında Toplam Üretim, Toplam Fire Adedi, Fire oranı ve Kalitesizlik Maliyeti tabloları içeren grafikler.
  <img width="1737" height="744" alt="image" src="https://github.com/user-attachments/assets/0cf2b411-bd7e-44bc-9add-86955f3850ea" />
  <img width="1229" height="477" alt="image" src="https://github.com/user-attachments/assets/02f22668-cf23-4029-bbf2-e344119eb24f" />
  * **Üretim ve Finansal Veri Seti :** Ürün kodu bazında birim maliyet, satış fiyatı, net satış adedi, fire kaynaklı zarar tutarı ve ciro hesaplamalarının otomatikleştirildiği ana veri tablosu.
  * **Çok Boyutlu Çapraz Analizler (Sayfa4):** Tarih, ürün ve satış ili (İstanbul, Ankara, İzmir, Bursa, Yalova) bazında özet tablolar.
* **Kullanılan Teknikler:** Çoklu Pivot Tablolar, Pivot Grafikler, Dilimleyiciler ,Fire Oranı ve Kalitesizlik Maliyeti KPI formülleri ve EĞERTOPLA.

---

### 3. Yüksek Hacimli Satış ve Hedef Performans Dashboard'u (Makrolu)
**Dosya:** 03_Yuksek_Hacimli_Satis_ve_Hedef_Dashboard.xlsm

Satış ve kota verisi üzerinde temsilci, ürün, şehir ve satış kanalı (Online / Mağaza) kırılımlarında hedef gerçekleşme performansını ölçen iş zekası uygulamasıdır.

* **İş Problemi ve Çözüm:** Topalnan Ham verisinin manuel formüllerle Pivot özelliği ile özetlemek; günlük satış trendlerini ve en yüksek/en düşük performans gösteren ürünleri raporlamak.
* **Öne Çıkan Modüller:**
  * **Yönetici Dashboard'u (Dashboard):** 6 adet Pivot Tablo ve 10 dinamik grafik ile desteklenen hedef/gerçekleşme (Toplam Satış / Toplam Hedef) takip ekranı.
  <img width="1690" height="747" alt="image" src="https://github.com/user-attachments/assets/197e44f3-5eae-4e98-bdda-4dd3805ffc0b" />

  * **Büyük Veri Katmanı (ham):** 2019–2023 dönemini kapsayan 273.901 satırlık yapılandırılmış satış ve hedef veri tablosu.
* **Kullanılan Teknikler:** ÖZETVERİAL, VLOOKUP + IFERROR, MAX / MIN Dizi Formülleri, Dilimleyiciler  ve **VBA Makro** otomasyonu.

---

### 4. Donanım Sipariş, Finansal Durum ve Üretim İhtiyaç Yönetimi (Makrolu)
**Dosya:** 04_Donanim_Siparis_Finans_ve_Uretim_Yonetimi.xlsm

CPU, GPU, Anakart, RAM ve Depolama kategorilerinde küresel sipariş operasyonlarını, iptal edilen siparişlerin kâr/miktar etkisini ve sevk edilen ürünlerin gelir-maliyet dengesini yöneten çok modüllü Excel/VBA raporlama sistemidir.

* **İş Problemi ve Çözüm:** Sipariş durumlarına göre gelir, maliyet ve iptal kayıplarını ayrıştırmak; farklı departmanlar için özel rapor görünümleri oluşturmak.
* **Öne Çıkan Modüller:**
  * **Departman Bazlı Rapor Sayfaları (DASHBOARD, SİPARİŞ ÖZETİİ, MADDİ DURUM, ÜRETİM İHTİYAÇ):** Makrolar aracılığıyla dinamik olarak tetiklenen ve güncellenen yönetim ekranları.
    <img width="1904" height="834" alt="image" src="https://github.com/user-attachments/assets/9eecdb59-b993-4164-83e7-bf84d1a33f85" />
    <img width="1901" height="827" alt="image" src="https://github.com/user-attachments/assets/04d9f74b-bf23-4d03-8054-628aa2c4a0aa" />
    <img width="1889" height="827" alt="image" src="https://github.com/user-attachments/assets/e03e3f00-6e9a-4bc3-9c7e-328c5697dfaf" />
    <img width="1913" height="834" alt="image" src="https://github.com/user-attachments/assets/869de648-ee1e-413c-ab95-740a67be8f73" />
  * **Analitik Pivot Katmanları (DASHBOARDPİVOT, İPTALEDİLENPİVOT, maddidurump):** 16 Pivot Tablo ve 26 grafik ile kategori, satış temsilcisi ve yıl bazlı derinlemesine analizler.
* **Kullanılan Teknikler:** **VBA Makroları** ,GETPIVOTDATA, SUMIFS, Pivot Tablo ve Dilimleyiciler.

---

## Teknik Yetkinlik Özeti

| Yetkinlik Alanı | Uygulanan Araç ve Yöntemler |
| **Büyük Veri & Modelleme** |veri yönetimi, Tablo Olarak Biçimlendir , Pivot, Ad Yöneticisi, Veri Doğrulama |
| **İleri Düzey Formüller** | ÖZETVERİAL , ÇOKETOPLA ,ÇOKEĞERORTALAMA , DÜŞEYARA , KAÇINCI,EĞERHATA, İç İçe EĞER, BİRLEŞTİR, MAK / MİN Dizi Formülleri |
| **Otomasyon & Makro** | VBA modülleri ile sayfa, görünüm ve özet rapor otomasyonu |
| **Görselleştirme & Dashboard** | Yönetici Dashboard Tasarımı, Pivot Tablo & Pivot Grafik Mimarisi, Dilimleyiciler ,Dinamik Ürün ve Görsel Eşleştirme |
