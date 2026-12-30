# Office Kurulum

Microsoft 365 Apps (ProPlus, 64 bit, Türkçe) kuran küçük bir Windows programı.

## Özellikler

Üstte iki sekme vardır: **Online kur** ve **Offline kur** (son seçilen sekme hatırlanır).

### Online kur
- Kurulacak programlar seçilir, **Kur**'a basılır
- Office dosyaları programın klasörüne kaydedilmez, doğrudan internetten kurulur (setup.exe geçici klasöre iner)

### Offline kur

**1 · Office dosyaları**
- Hazır dosyaların sürümünü ve indirme tarihini gösterir; açılışta Microsoft'taki son sürüme bakar, yeni sürüm varsa uyarır
- **İndir:** Office Deployment Tool'u (setup.exe) ve Office dosyalarını (3-4 GB) programın klasörüne indirir
- **Güncelle:** önce Microsoft'taki son sürüme bakar; dosyalar zaten güncelse hiçbir şey indirmez. Yeni sürüm varsa onu indirir, eski sürümü siler
- **Kontrol et:** dosyaların SHA-256 hash kodlarını indirme sırasında oluşturulan kayıtla karşılaştırır; bozuk ya da eksik dosyaları bulup sadece onları yeniden indirir

**2 · Kurulum** (Microsoft 365 ProPlus, 64 bit, Türkçe)
- Kurulacak programlar seçilir (varsayılan: Word, Excel, PowerPoint, Outlook)
- **Kur:** hazır dosyalardan offline kurar
- **Otomatik kur** anahtarı: açıksa İndir / Güncelle bitince kurulum kendiliğinden başlar. İndirme sürerken de açılıp kapatılabilir; karar indirme bittiği an verilir

Diğer:
- İnen dosyalar klasörde gizli kalır; aynı klasörden sonraki kurulumlar internetsiz yapılır
- Program başka dosyaların olduğu bir klasördeyse (Masaüstü, İndirilenler) indirmeden önce uyarır
- İnternetten indirilen dosyalardaki engeli kendisi kaldırır, yönetici yetkisini kendisi ister
- Beyaz / siyah tema (seçim hatırlanır)
- .NET Framework 4.x ile çalışır (Windows 10/11'de hazır gelir)

## İndirme

[Releases](../../releases) sayfasından **Office-Kurulum.zip** dosyasını indir, **boş bir klasöre** çıkar, **Office-Kurulum.exe**'yi çalıştır.

Program imzasız olduğu için Windows "Bilinmeyen yayımcı" uyarısı verebilir: **Ek bilgi → Yine de çalıştır**.

## Derleme

Exe, her güncellemede GitHub Actions ile otomatik derlenir. Elle derlemek için (Windows):

~~~
python assets\logo.py
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /target:winexe /codepage:65001 /win32icon:assets\logo.ico /win32manifest:assets\app.manifest /resource:assets\logo96.png,logo96.png /resource:assets\logo.ico,logo.ico /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll /out:Office-Kurulum.exe src\OfficeKurulum.cs
~~~

## Hazırlayan

Önsel Özden

## Güncelleme
Program açılınca yeni sürüme kendisi bakar. Yeni sürüm varsa sağ üstte mavi **Güncelle** düğmesi çıkar; basınca indirir, kendini yeniler ve yeniden açılır.
