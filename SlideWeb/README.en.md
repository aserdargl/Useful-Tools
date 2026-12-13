# SlideWeb

[Türkçe](README.md)

SlideWeb adds a ribbon tab to 64-bit desktop PowerPoint for Windows. Explore an interactive map, drag a 360° panorama, or run a self-contained HTML activity during a presentation. The interface is in Turkish.

![Economic freedom scores on a world map](docs/map.png)

## Try the map without PowerPoint

Download the repository using **Code → Download ZIP**. Extract it and run the following command from the SlideWeb folder with Python 3 installed.

~~~sh
python -m http.server 8765 --bind 127.0.0.1 --directory assets/heritage
~~~

[Open the map](http://127.0.0.1:8765/map.html). Click a country or choose one from the list, then change the year or indicator. Press Ctrl+C in the terminal to stop the server.

## Build and install the PowerPoint add-in

This repository provides source code. You need Windows 10 or 11, 64-bit desktop PowerPoint, Office and Extensibility interop assemblies in the GAC, the .NET Framework 4.x compiler, Python 3 and a per-user installation of [Inno Setup 6](https://jrsoftware.org/isinfo.php) with the Turkish language file.

1. Review the source, including the [certificate script](desktop/certificate.ps1). Open Windows PowerShell in the SlideWeb folder and run the build.

~~~powershell
.\desktop\build.ps1
~~~

2. Save your presentations and close PowerPoint. Open **%TEMP%\Panoburg-build_x** in Explorer and run **SlideWeb-Setup.exe** after the build completes.
3. Start PowerPoint and select **SlideWeb → Ekonomik Özgürlük**. You can also paste the [Heritage map link](https://economicfreedom.heritage.org/pages/dataviz) into **Web Sayfası**.

The installer registers a COM add-in and an Office web add-in for your Windows account. It creates a local HTTPS certificate for localhost and trusts it in the current user's root store. Some organizations restrict certificate installation or Office add-ins. The original name Panoburg remains in internal filenames.

## Presenting

- **Ekonomik Özgürlük** lets you explore overall scores and 12 indicators. Save the presentation after selecting a country, year and indicator in edit mode. Changes during a slide show leave the saved starting selection intact.
- **Google Maps** accepts map and Street View links. **YouTube** accepts video links.
- **360° Fotoğraf** accepts 2:1 JPG and PNG panoramas. **HTML Dosyası** opens self-contained HTML files. Use only content you trust.
- **Web Sayfası** accepts HTTPS pages that permit embedding.

Install SlideWeb on each presentation computer. The map uses local, versioned data. Office.js and online services may require an internet connection.

## License and sources

Original SlideWeb code is released under the [MIT License](LICENSE). Pannellum retains [its own license](assets/pannellum/COPYING). Heritage scores, Natural Earth map data and other third-party materials remain subject to their respective terms.

[Data sources, third-party components and tests](SOURCES.md)
