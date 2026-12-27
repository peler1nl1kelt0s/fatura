# BİM Tekil e-Fatura Otomasyonu — Çözüm Rehberi

Bu rehber, **Beyzer İnşaat** firmasının **BİM Birleşik Mağazalar A.Ş.** üzerinden yaptığı mobilya satışlarında ortaya çıkan yeni fatura kurallarını **hiçbir teknik karmaşa olmadan**, tamamen sade bir dille ve gerçek faturanız üzerinden görsellerle anlatmak için hazırlanmıştır.

---

## 1. Sorun Nedir? Ne Değişti?

Bugüne kadar BİM üzerinden gelen 40–100+ sipariş için **BİM'e tek bir toplu fatura** kesiliyordu.  
Ancak BİM'in yeni kuralıyla birlikte artık şu 4 şart zorunlu hale geldi:

1. **Her Siparişe Ayrı Fatura:** Tüm faturalar yine **BİM Birleşik Mağazalar A.Ş.** adına (e-Fatura / Temel Fatura olarak) kesilecek; fakat artık toplu değil, **her 1 sipariş için 1 ayrı fatura** düzenlenecek.
2. **Sağ Üst Köşede Sipariş Bilgisi:** Faturanın sağ üst bilgi kutusunda (Fatura No ve Fatura Tarihi'nin yanında) BİM'den gelen **Sipariş Numarası** ve **Sipariş Tarihi** görünecek.
3. **Arka Plan XML Kaydı (`OrderReference`):** Faturanın arka planındaki dijital belgede (XML) BİM'in sipariş numarası ve tarihi doğru kutuya işlenecek.
4. **Alt Açıklama Alanı:** Her faturanın altındaki açıklama kutusunda o siparişe özel şu bilgiler yer alacak:
   - Müşteri Adı Soyadı ve TC Kimlik Numarası
   - İki tarafında yıldız işareti olan BİM Bölge Kodu (ör. **`*9545*`**)
   - BİM Bölge Kodu (`9545`), Mağaza Kodu (ör. `T091`) ve **Ödeme Koşulu: 60 Gün Vade**

Bu işlemleri her gün onlarca sipariş için Excel'den kopyalayıp Link programına tek tek girmek hem saatler sürer hem de tek bir rakam hatasında BİM faturayı reddeder.

---

## 2. Kuracağımız Yeni Sistem Nasıl Çalışacak?

Amacımız aradan **Excel indirme zahmetini** ve **Link programına elle veri girme işini tamamen çıkarmak**. Siparişleriniz zaten **İşteOne ERP** (`beyzer.isteerp.com`) sistemine düşüyor; yeni sistem siparişleri doğrudan oradan okuyup yine aynı sistemde tek tek, hatasız faturalandıracak.

![Eski Yöntem vs Yeni Otomatik Sistem](gorseller/01_eski_ve_yeni_surec.png)

**Bu yeni düzen size ne kazandırır?**
- **Sıfır kopyala-yapıştır:** Müşteri adı, TC, `*9545*` bölge kodu, mağaza kodu, ürün, fiyat ve KDV bilgisi siparişten otomatik çekilir.
- **İade ve iptaller sizi yormaz:** Görüşmenizde konuştuğunuz gibi, nadir oluşan iade/iptal faturalarını otomasyona karıştırmıyoruz; onları eskisi gibi kontrolünüzde elle yönetmeye devam edebilirsiniz.
- **Muhasebeciniz her şeyi tek tabloda görür:** Sistem her çalıştığında kesilen, bekleyen ve eksik bilgili tüm siparişleri tek bir **Excel özet raporu** olarak hazırlar.

---

## 3. Faturanızda Neler Değişecek? (Önce ve Sonra)

Aşağıda, ikinci videonuzda kestiğiniz gerçek **10340 no'lu Dolaplı Mutfak Adası faturanız** (solda) ile kuracağımız sistemin otomatik üreteceği **BİM uyumlu yeni fatura** (sağda) yan yana yer almaktadır:

![Mevcut Fatura vs BİM Uyumlu Yeni Fatura](gorseller/02_fatura_oncesi_sonrasi.png)

> **Kendiniz de açıp inceleyebilirsiniz:** Klasördeki [`ornek_ciktilar/01_yeni_bim_fatura_onizleme.html`](ornek_ciktilar/01_yeni_bim_fatura_onizleme.html) dosyasına çift tıklayarak yeni faturanın tam ekran canlı önizlemesini tarayıcınızda görebilirsiniz.

---

## 4. Herkesin Merak Ettiği Konu: PDF ile XML Arasındaki Fark Nedir?

Videoda konuşulan *"Bir PDF var, bir de arka planda XML var"* konusunu en sade haliyle bir **kargo kolisi** gibi düşünebilirsiniz:

![PDF ve XML Arasındaki Fark](gorseller/03_pdf_ve_xml_farki.png)

- **PDF (İnsanın Okuduğu Yüz):** Kolinin dışındaki adres etiketi gibidir. Sağ üstte **Sipariş No** ve **Sipariş Tarihi** görünmesi için İşteOne ERP'deki fatura tasarım şablonunu **yalnızca 1 kez** güncelleyeceğiz; bundan sonraki tüm faturalar bu yeni düzende çıkacak.
- **XML (BİM'in Bilgisayarının Okuduğu Yüz):** Kolinin üzerindeki barkod gibidir. BİM'in sistemi günde binlerce faturayı tek tek insan gözüyle değil, arka plandaki bu XML dosyasındaki **`OrderReference`** kutusunu okuyarak otomatik onaylar.
- **İlk Yapacağımız Kontrol:** Hiç riske girmeden, işe başladığımız ilk gün İşteOne ERP'de 1 adet deneme faturası oluşturup arka plan XML'ini indirecek ve BİM'in istediği `OrderReference` alanının %100 doğru oluştuğunu gözümüzle doğrulayacağız.

---

## 5. Sistem Nasıl Hata Yapmaz? (4 Güvenlik Kalkanı ve Test Sonucu)

Videoda özellikle vurguladığınız iki önemli endişe vardı: *"Sipariş geldikten 1–2 gün sonra iptal olabiliyor"* ve *"Excel'de bir hata olunca sistem kilitleniyor"*.

Bu iki sorunu kökten çözmek için sisteme **4 ayrı güvenlik kalkanı** ekledik ve **5 farklı gerçek senaryo** ile şimdiden test ettik:

![Güvenlik Kalkanları ve Gerçek Demo Raporu](gorseller/04_ornek_islem_sonuclari.png)

1. **İptal Bekleme Süresi (Ayarlanabilir):** Operasyon müdürünüz *"Sipariş geldikten 3 gün (veya 5 gün) sonra kesilsin"* dediğinde bunu tek bir ayar dosyasından seçiyoruz. Süresi dolmamış siparişler otomatik bekletilir, iptal olanlar elenir.
2. **Aynı Siparişte Çoklu Ürün Desteği:** Bir müşteri tek siparişte 2 farklı mobilya aldıysa (örnekteki Ayşe Yılmaz gibi), sistem bu 2 ürünü tek faturada birleştirir; yanlışlıkla ayrı ayrı kesmez.
3. **Çift Fatura Kilidi:** Program aynı gün yanlışlıkla birden fazla kez çalıştırılsa bile, daha önce fatura kesilmiş siparişe kesinlikle ikinci kez fatura kesmez.
4. **Kilitlenmeme Koruması:** 100 siparişin 1 tanesinde TC numarası eksikse (örnekteki Ali Çelik gibi) sistem durmaz; sadece o siparişi raporun kenarına *"TC eksik"* diye ayırır ve kalan 99 siparişi sorunsuz keser.
5. **Önce Taslak, Sonra Tam Otomatik:** İlk birkaç gün sistem faturaları İşteOne ERP'ye **Taslak (Kaydedilmiş)** olarak düşürür. Siz gözle kontrol edip BİM ilk faturaları sorunsuz kabul ettikten sonra, tek tıkla ya da her sabah belirlenen saatte otomatik çalışacak hale getiririz.

---

## 6. İşteOne ERP'ye Nasıl Bağlanacağız? (Sıfır Riskli 3 Plan)

Bazı ERP firmaları arka plan bağlantı anahtarı (API) için ek ücret isteyebiliyor veya bazı alanları kısıtlayabiliyor. Sizi hiçbir sürprizle karşılaştırmamak için çözümü **3 kademeli** hazırladık:

| Plan | Nasıl Çalışır? | Ne Zaman Kullanılır? |
| :--- | :--- | :--- |
| **A Planı (En İdeal)** | İşteOne ERP'nin resmi bağlantı servisi (API) üzerinden doğrudan veri okur ve fatura oluşturur. | Giz Soft API anahtarı ek maliyetsiz açıldığında (en hızlı ve yıllarca bozulmayan yol). |
| **B Planı (Sıfır Ek Maliyet)** | İşteOne ERP'nin normal internet ekranını (sizin ikinci videoda yaptığınız adımları) otomatik olarak saniyeler içinde doldurur. İstenirse Excel'den de beslenebilir. | Giz Soft API için yüksek ek ücret isterse veya bazı alanlar API'de yoksa — **müşteriye sıfır ek maliyet!** |
| **C Planı (XML Güvencesi)** | Doğrudan çalıştığınız e-Fatura özel entegratörünün sistemi üzerinden %100 BİM uyumlu XML gönderir. | İşteOne ERP'nin kendisi `OrderReference` XML etiketini hiç desteklemiyorsa devreye girer. |

Kısacası hangi senaryo çıkarsa çıksın elimizde hazır çözüm vardır; iş yarım kalmaz.

---

## 7. Panelinizde Yakaladığımız Önemli Bir Hatırlatma

İkinci videonuzu incelerken İşteOne ERP ekranınızın en üstünde iki kırmızı uyarı bandı fark ettik; canlı testlere geçerken zaman kaybetmemeniz için şimdiden paylaşmak istedik:

![İşteOne ERP Kontör ve Lisans Uyarısı](gorseller/05_isteone_kontor_uyarisi.png)

---

## 8. Başlamak İçin Gereken 5 Basit Bilgi ve Teslim Takvimi

İşe başladığımız gün hızlıca ilerleyebilmemiz için şu 5 bilgiyi paylaşmanız yeterlidir:

1. **BİM'in gönderdiği örnek fatura PDF'i ve XML kılavuzu** *(alt açıklama satırlarının harfi harfine birebir eşleşmesi için)*.
2. **İşteOne ERP'den alınan 5–10 satırlık örnek bir BİM sipariş Excel'i** *(sütun isimlerini ve fiyatların KDV dahil/hariç durumunu netleştirmek için)*.
3. **İşteOne ERP geçici/test giriş bilgileri** *(ilk 1 adet taslak faturanın XML'ini ve mevcut fatura tasarım şablonunu kontrol etmek için)*.
4. **Operasyon müdürünüzün belirleyeceği bekleme günü** *(örneğin siparişten 3 gün sonra mı, 5 gün sonra mı kesilsin?)*.
5. **Canlı gönderim öncesi e-Fatura kontörünün yenilenmesi** *(yukarıdaki `-373 kontör` uyarısı nedeniyle)*.

### Teslimat Takvimi (Toplam 4–5 İş Günü)

| Aşama | Yapılacak İş | Süre |
| :--- | :--- | :--- |
| **1. Gün** | 1 test faturası ile XML `OrderReference` kontrolü + fatura tasarım şablonunun (sağ üst Sipariş No / Tarih) güncellenmesi | 1 İş Günü |
| **2–3. Gün** | İşteOne ERP bağlantısı, iptal/bekleme filtresi, çift fatura kilidi, BİM açıklama doldurma ve toplu taslak kesim otomasyonu | 2–3 İş Günü |
| **4–5. Gün** | Gerçek BİM siparişleriyle canlı test, BİM onay teyidi, muhasebeci Excel raporu ve tek tıkla kullanım eğitimi | 1 İş Günü |

---

## 9. Bu Klasörde Neler Var?

İncelemeniz kolay olsun diye klasörü 3 sade bölüme ayırdık:

- **`README.md`** *(Şu an okuduğunuz sayfa)* — Tüm çözümün görselli ve sade özeti.
- **`ornek_ciktilar/`** — Hazırladığımız demo sistemin ürettiği gerçek örnek dosyalar:
  - [`01_yeni_bim_fatura_onizleme.html`](ornek_ciktilar/01_yeni_bim_fatura_onizleme.html) — Tarayıcıda çift tıklayıp görebileceğiniz yeni BİM faturası önizlemesi.
  - [`02_yeni_bim_fatura_xml.xml`](ornek_ciktilar/02_yeni_bim_fatura_xml.xml) — BİM'in bilgisayarının okuyacağı GİB standartlı örnek XML dosyası.
  - [`03_muhasebeci_ozet_raporu.csv`](ornek_ciktilar/03_muhasebeci_ozet_raporu.csv) — Excel'de açılabilen muhasebeci özet raporu örneği.
  - [`04_erp_aktarim_verisi.json`](ornek_ciktilar/04_erp_aktarim_verisi.json) — İşteOne ERP fatura ekranına otomatik aktarılacak alanların eşleştirme örneği.
- **`otomasyon_altyapisi/`** — Şimdiden çalışan ve test edilmiş yazılım altyapısı ile fatura şablonu yaması *(yalnızca teknik inceleme gerekirse açılabilir)*.
