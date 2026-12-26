# Hızlı Fiyat - Bilgisayar Programı

Wolvox'tan aldığınız Excel dosyasını okur, telefondan gelen yazdırma isteklerini ekranda
gösterir, siz onaylayınca 58x40 etiketi Argox OS-214 Plus'tan basar.
Wolvox'a hiçbir şey yazmaz, veritabanına bağlanmaz.

## Kurulum (EXE, Python gerekmez)
1. GitHub'da yeni bir depo açıp bu klasörün içindekileri (.github klasörü dahil) yükleyin.
2. Actions sekmesinde "EXE olustur" kendiliğinden başlar (başlamazsa Run workflow). 3-5 dakika sürer.
3. Bitince Artifacts bölümünden "HizliFiyat-exe" dosyasını indirip zip'ten çıkarın.
4. Klasörü kalıcı bir yere koyun (örn. C:\HizliFiyat). HizliFiyat.exe ve config.json yan yana kalmalı.
5. HizliFiyat.exe'ye çift tıklayın. Windows "tanınmayan uygulama" derse Ek bilgi > Yine de çalıştır
   (program imzasız olduğu için çıkar). Güvenlik duvarı sorarsa özel ağda izin verin.
6. Pencerede alttaki "Masaüstüne kısayol ekle" düğmesine basın. İkon uygulamayla aynı olur.
   İsterseniz "Windows açılışında başlat" ile bilgisayar açılınca kendiliğinden başlar.
7. Alttaki Yazıcı kutusundan Argox'u seçin (seçmezseniz Windows varsayılanı kullanılır).
   Argox sürücüsünde kağıt boyutu 58x40 mm olmalı.

## Günlük kullanım
- "Excel dosyası seç…" ile Wolvox'tan aldığınız .xls dosyasını seçin. Program dosyayı hatırlar.
  Aynı dosyayı Wolvox'tan yeniden alıp üzerine kaydederseniz program birkaç saniyede kendiliğinden
  yeniler. Yeni dosya seçmek için tekrar "Excel dosyası seç…".
- Fiyat sütunu "Satış fiyatı (KDV dahil)" olmalı. Program sütunları kendi tahmin eder, yanlışsa
  üstteki üç kutudan doğrusunu seçin. "Env.Birim Fiyatı" gibi envanter/alış fiyatlarını SEÇMEYİN,
  etikete yanlış fiyat basılır.
- Üstteki adresi ve şifreyi telefonda ⚙ ekranına girin. Telefon ve bilgisayar aynı Wi-Fi'da olmalı.
- Telefondan "Yazdır" denince istek pencerede çıkar, pencere öne gelir ve ses çalar.
  Listeden seçip "Seçilenleri yazdır" deyince basılır. İsterseniz "Onay beklemeden otomatik yazdır"
  kutusunu işaretleyin.
- Excel'i yenilediğinizde fiyatı değişen ürünler telefonda Etiket Merkezi'nde "Etiket basılmadı"
  olarak görünür. state.json dosyasını silmeyin.

## Notlar
- Barkod tekrar ediyorsa ilk satır kullanılır, boş barkodlu satırlar atlanır, "Aktif = Hayır" ürünler atlanır.
- 13 haneli (EAN-13) ve 12 haneli (UPC-A) barkodlar çizgili basılır; diğer uzunluklarda sadece numara yazılır.
- Etiketin altındaki yazıyı (ŞİRİN BEBE VE İÇ GİYİM) pencereden değiştirebilirsiniz.
