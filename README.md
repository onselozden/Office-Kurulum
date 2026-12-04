# Office Kurulum

Microsoft 365 Apps (ProPlus, 64 bit, Türkçe) kuran küçük bir Windows programı.

## Özellikler

Program iki bölümden oluşur:

**1 · Office dosyaları**
- Hazır dosyaların sürümünü ve indirme tarihini gösterir; 45 günden eskiyse uyarır
- **İndir:** Office Deployment Tool'u (setup.exe) ve Office dosyalarını (3-4 GB) programın klasörüne indirir
- **Güncelle:** dosyaları en yeni sürüme günceller, eski sürümü siler
- **Baştan indir:** mevcut dosyaları silip yeniden indirir

**2 · Kurulum** (Microsoft 365 ProPlus, 64 bit, Türkçe)
- Kurulacak programlar seçilir (varsayılan: Word, Excel, PowerPoint, Outlook)
- **Kur:** hazır dosyalardan offline kurar
- **Güncelle ve kur:** önce dosyaları günceller, sonra kurar
- **İndir ve kur:** dosyalar yoksa indirir, sonra kurar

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
C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /target:winexe /codepage:65001 /win32icon:assets\logo.ico /win32manifest:assets\app.manifest /resource:assets\logo96.png,logo96.png /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.Core.dll /out:Office-Kurulum.exe src\OfficeKurulum.cs
~~~

## Hazırlayan

Önsel Özden
