# SlideWeb

[English](README.en.md)

SlideWeb, Windows için 64 bit masaüstü PowerPoint’e bir sekme ekler. Bir dünya haritasında ülke seçebilir, 360° fotoğrafı sürükleyerek çevirebilir veya etkileşimli bir HTML örneğini slaytın içinde çalıştırabilirsiniz.

![Türkiye seçiliyken 2024 yargı etkinliği ve diğer göstergeler](docs/detail.png)

## Haritayı tarayıcıda deneyin

Bu örnek için PowerPoint gerekmez. Depoyu **Code → Download ZIP** ile indirin, arşivi çıkarın ve SlideWeb klasöründe, Python 3 yüklü bir bilgisayarda şu komutu çalıştırın.

~~~sh
python -m http.server 8765 --bind 127.0.0.1 --directory assets/heritage
~~~

[Haritayı açın](http://127.0.0.1:8765/map.html). Ülkeye tıklayın, yılı veya göstergeyi değiştirin. Küçük ülkeleri listeden seçebilirsiniz. Sunucuyu durdurmak için terminalde Ctrl+C kullanın.

## PowerPoint eklentisini kurun

Bu depo kaynak kodunu içerir. Kurulum dosyasını oluşturmak için Windows 10 veya 11, 64 bit masaüstü PowerPoint, Office ve Extensibility .NET derlemeleri, .NET Framework 4.x derleyicisi, Python 3 ve kullanıcı hesabına kurulmuş [Inno Setup 6](https://jrsoftware.org/isinfo.php) gerekir. Inno Setup’ın Türkçe dil dosyası da kurulu olmalıdır.

1. SlideWeb klasöründe Windows PowerShell’i açın. Kaynakları ve özellikle [sertifika betiğini](desktop/certificate.ps1) inceleyin.
2. Aşağıdaki komutu çalıştırın.

~~~powershell
.\desktop\build.ps1
~~~

3. Sunumlarınızı kaydedip PowerPoint’i kapatın. Derleme tamamlanınca geçici klasördeki **Panoburg-build_x\SlideWeb-Setup.exe** dosyasını çalıştırın. Klasöre ulaşmak için Dosya Gezgini’ne **%TEMP%\Panoburg-build_x** yazabilirsiniz.
4. PowerPoint’i açın. **SlideWeb → Ekonomik Özgürlük** ile yeni bir harita slaytı ekleyin. Alternatif olarak **Web Sayfası** alanına [Heritage bağlantısını](https://economicfreedom.heritage.org/pages/dataviz) yapıştırın.

Kurulum, geçerli Windows hesabına bir COM eklentisi ve Office web eklentisi kaydeder. Yerel HTTPS sunucusu için bu bilgisayarda bir localhost sertifikası oluşturur ve geçerli hesabın güvenilen kök deposuna ekler. Kurumunuz bunu veya Office eklentilerini kısıtlayabilir. Önceki proje adı Panoburg bazı iç dosya adlarında korunmuştur.

## Sunumda kullanım

- **Ekonomik Özgürlük** ile genel puanı veya 12 göstergeden birini seçin. Yıl, gösterge ve ülke seçimi düzenleme sırasında kaydedilir. Slayt gösterisinde yaptığınız değişiklikler başlangıç seçimini değiştirmez.
- **Google Maps** ile bir harita ya da Street View bağlantısı, **YouTube** ile video bağlantısı ekleyin.
- **360° Fotoğraf** için 2:1 oranlı JPG veya PNG seçin. **HTML Dosyası** ile yalnızca güvendiğiniz, kendi kaynaklarını içeren tek dosyalık uygulamaları açın.
- **Web Sayfası** için HTTPS gerekir. Bazı siteler diğer uygulamaların içinde görüntülenmeyi engeller.

Sunumu başka bilgisayarda etkileşimli kullanmak için oraya da SlideWeb kurun. Haritanın puanları ve sınırları yerel dosyalardan gelir. Office.js ve çevrim içi hizmetler internet bağlantısı gerektirebilir. Harita verileri kendiliğinden güncellenmez.

## Lisans ve kaynaklar

SlideWeb için yazılan özgün kod [MIT lisansı](LICENSE) altında yayımlanmıştır. Pannellum’un [kendi lisansı](assets/pannellum/COPYING) geçerlidir. Heritage puanları, Natural Earth harita verileri ve diğer üçüncü taraf içerikleri kendi kullanım koşullarına tabidir.

[Veri kaynakları, üçüncü taraf bileşenleri ve testler](SOURCES.md)
