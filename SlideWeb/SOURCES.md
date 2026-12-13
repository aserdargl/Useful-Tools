# SlideWeb sources and checks

## Map data

The SlideWeb map renders country outlines and numerical observations locally. It does not load the original Heritage website or its scripts. This is an independent visualization.

- **The Heritage Foundation, Index of Economic Freedom** — [interactive reference](https://economicfreedom.heritage.org/pages/dataviz) and [country scores](https://economicfreedom.heritage.org/pages/all-country-scores).
- 1995–2020 observations from the [historical CSV compilation by sergiopedrazaj](https://github.com/sergiopedrazaj/Index-of-Economic-Freedom-1995-2020).
- 2021–2023 annual spreadsheets from the [Heritage archive](https://indexdotnet.azurewebsites.net/index/download).
- Annual spreadsheets for [2024](https://static.heritage.org/index/data/2024/2024_indexofeconomicfreedom_data.xlsx), [2025](https://static.heritage.org/index/data/2025/2025_indexofeconomicfreedom_data.xlsx) and [2026](https://static.heritage.org/index/data/2026/2026_indexofeconomicfreedom_data.xlsx).
- **Natural Earth** — [1:50m Admin 0 countries](https://www.naturalearthdata.com/downloads/50m-cultural-vectors/50m-admin-0-countries-2/). The same boundaries are used for all years. They are not historical reconstructions.

The [conversion script](tools/heritage_data.py) matches names to country codes, aligns columns across editions, rounds scores to one decimal place and projects the geometry. Gray means no score. Indicators unavailable for an entire year are disabled. For regeneration, follow the input filenames at the top of the script, install pyshp, xlrd and openpyxl in a Python environment, and run the following command from SlideWeb.

~~~sh
python tools/heritage_data.py PATH_TO_INPUT_DIRECTORY
~~~

## Other components

- [Pannellum 2.5.7](https://github.com/mpetroff/pannellum) by Matthew Petroff is included with its [license](assets/pannellum/COPYING).
- Office.js loads from Microsoft. External pages, Google Maps and YouTube remain subject to their providers’ terms.
- Third-party materials, data and trademarks remain subject to their respective terms. See the [Heritage copyright notice](https://www.heritage.org/article/copyright-notice).

## Developer checks

In Windows PowerShell, from this folder, stage the DLL and templates without creating an installer. Run the command checks without opening PowerPoint.

~~~powershell
$env:PANOBURG_STAGE_ONLY = '1'
.\desktop\build.ps1
Remove-Item Env:PANOBURG_STAGE_ONLY
powershell.exe -NoProfile -File tests\commands.ps1
foreach ($case in 'absent','probe','denied','close') {
    powershell.exe -NoProfile -File tests\powerpoint-session.ps1 -Case $case
}
~~~

The browser test uses a simulated Office host, Chrome, Node.js and playwright-core. It requires port 37423 to be free and a trusted localhost certificate with a private key in the current user's Personal store. Pass its thumbprint locally. Never commit keys or certificate files. Omit the final switch to include external services.

~~~powershell
powershell.exe -NoProfile -File tests\desktop.ps1 -Thumbprint YOUR_LOCAL_THUMBPRINT -HeritageOnly
~~~
