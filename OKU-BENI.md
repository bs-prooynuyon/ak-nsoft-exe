# Hızlı Fiyat - Bilgisayar Ara Programı

## EXE ile kurulum (önerilen, Python gerekmez)
1. GitHub'da yeni bir depo açıp bu klasörün içindekileri (.github klasörü dahil) yükleyin.
2. Actions sekmesinde "EXE olustur" kendiliğinden başlar (başlamazsa Run workflow). 2-4 dakika sürer.
3. Bitince Artifacts bölümünden "HizliFiyat-exe" dosyasını indirip zip'ten çıkarın.
4. Çıkan klasörü bilgisayarda bir yere koyun (örn. Masaüstü\HizliFiyat). İçinde
   HizliFiyat.exe, config.json, urunler.csv bir arada kalmalı.
5. config.json içindeki "token" değerini kendi şifrenizle değiştirin.
6. HizliFiyat.exe dosyasına çift tıklayın. Açılan siyah pencerede telefona yazılacak adres çıkar,
   pencereyi kapatmayın. Windows güvenlik duvarı sorarsa özel ağda izin verin.
   Windows "tanınmayan uygulama" uyarısı verirse Ek bilgi > Yine de çalıştır deyin
   (program imzasız olduğu için çıkar).
Aşağıdaki Python kurulumu sadece exe kullanmayacaksanız gerekir.


Telefondan gelen "şu ürünün etiketini şu kadar bas" isteğini alır, 58x40 etiketi
çizer ve Argox OS-214 Plus yazıcıdan basar. Wolvox'a hiçbir şey yazmaz,
Wolvox'un veritabanına bağlanmaz.

## Kurulum (etiketin basılacağı bilgisayar)
1. Python 3.10+ kurun (python.org). Kurarken "Add Python to PATH" kutusunu işaretleyin.
2. Komut satırına:  pip install pillow pywin32
3. Argox sürücüsünü kurun, sürücü ayarlarında kağıt boyutunu 58x40 mm yapın.
4. config.json içindeki "token" değerini kendi şifrenizle değiştirin.
   Yazıcı varsayılan değilse "printer" alanına yazıcı adını yazın
   (adları görmek için:  python etiket_servisi.py --yazicilar).
5. baslat.bat dosyasına çift tıklayın. Ekranda telefona yazılacak adres çıkar.
6. Windows güvenlik duvarı sorarsa özel ağda izin verin.
   Telefon ve bilgisayar aynı Wi-Fi'da olmalı.

## Ürün listesi
urunler.csv dosyasından okunur (örnek dosya içinde). Sütunlar:
barkod ; stok_adi ; fiyat ; aciklama
Wolvox'tan stok listesini Excel'e aktarıp CSV olarak bu adla kaydedin. Dosya
değişince program otomatik yeniler, yeniden başlatmak gerekmez.

## Deneme
- Yazıcı olmadan etiketi görmek:  python etiket_servisi.py --deneme   (deneme.png çıkar)
- config.json'da "dry_run": true yaparsanız yazıcıya göndermez, cikti klasörüne PNG kaydeder.

## Telefonun kullanacağı adresler (her istekte X-Token başlığı = config'deki token)
GET  /durum
GET  /urunler
GET  /onizle?barkod=...
POST /yazdir    {"barkod":"8680508952371","adet":3}

Not: Barkodu 13 haneli (EAN-13) olmayan ürünlerde barkod çizgisi basılmaz, sadece numara yazılır.

## Fiyat değişimi takibi
Program urunler.csv her değiştiğinde fiyatları bir önceki haliyle karşılaştırır ve state.json
dosyasına kaydeder (silmeyin). Fiyatı değişen ürün telefonda "Etiket Merkezi"nde
"Etiket basılmadı" olarak çıkar, etiketi basınca işaret kalkar.
İlk çalıştırmada mevcut tüm fiyatlar başlangıç kabul edilir.
Yani urunler.csv dosyasını Wolvox'tan yenilediğinizde fiyat farkları kendiliğinden bulunur.
