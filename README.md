# Office Kurulum

Microsoft 365 Apps (ProPlus, 64 bit, Türkçe) kuran küçük bir Windows programı.

## Özellikler

- Kurulacak programlar seçilir (varsayılan: Word, Excel, PowerPoint, Outlook)
- Tek başına indirilince Office Deployment Tool'u (setup.exe) ve Office dosyalarını (3-4 GB) kendi klasörüne indirir, sonra **offline** kurar
- İnen dosyalar klasörde kalır; aynı klasörden sonraki kurulumlar internetsiz yapılır
- **İndir** butonu: kurulum yapmadan sadece Office dosyalarını indirir (dosyalar yoksa)
- **Güncelle** butonu: indirilmiş dosyaları en yeni sürüme günceller, eski sürümü siler
- Office dosyaları 45 günden eskiyse uyarır, hazır dosyaların sürümünü ve tarihini gösterir
- setup.exe ve Office klasörü gizlenir, kullanıcı sadece programı görür
- Program başka dosyaların olduğu bir klasördeyse (Masaüstü, İndirilenler) indirmeden önce uyarır
- İnternetten indirilen dosyalardaki engeli kendisi kaldırır
- Yönetici yetkisini kendisi ister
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
