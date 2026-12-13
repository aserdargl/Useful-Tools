(function () {
  "use strict";

  const SETTING_MODE_KEY = "ppt_web_viewer_mode"; // "url" | "html"
  const HERITAGE_URL = "https://economicfreedom.heritage.org/pages/dataviz";
  const HERITAGE_MAP = "/assets/heritage/map.html";
  const HERITAGE_STATE = "ppt_web_viewer_heritage";
  let isReading = false;
  const SETTING_URL_KEY = "ppt_web_viewer_url";
  const SETTING_HTML_CONTENT_KEY = "ppt_web_viewer_html_content";
  const SETTING_HTML_NAME_KEY = "ppt_web_viewer_html_name";
  const SETTING_ZOOM_KEY = "ppt_web_viewer_zoom";
  const SETTING_AUTOFIT_KEY = "ppt_web_viewer_autofit";
  const BASE_DESKTOP_WIDTH = 1280; // Otomatik sığdırma için referans masaüstü genişliği (px)

  // DOM Elemanları
  const setupView = document.getElementById("setup-view");
  const viewerView = document.getElementById("viewer-view");
  const urlForm = document.getElementById("url-form");
  const urlInput = document.getElementById("url-input");
  const htmlFileInput = document.getElementById("html-file-input");
  const htmlDropzone = document.getElementById("html-dropzone");
  const errorMessage = document.getElementById("error-message");
  const iframeWrapper = document.getElementById("iframe-wrapper");
  const webFrame = document.getElementById("web-frame");
  const currentUrlDisplay = document.getElementById("current-url-display");
  const toolbar = document.getElementById("toolbar");
  const showToolbarBtn = document.getElementById("show-toolbar-btn");
  const hideToolbarBtn = document.getElementById("hide-toolbar-btn");
  const changeUrlBtn = document.getElementById("change-url-btn");
  const reloadBtn = document.getElementById("reload-btn");
  const openExternalBtn = document.getElementById("open-external-btn");
  const autoFitBtn = document.getElementById("auto-fit-btn");
  const zoomInBtn = document.getElementById("zoom-in-btn");
  const zoomOutBtn = document.getElementById("zoom-out-btn");
  const zoomLabel = document.getElementById("zoom-label");
  const presetChips = document.querySelectorAll(".preset-chip");

  let currentMode = ""; // "url" veya "html"
  let currentUrl = "";
  let frameUrl = "";
  let navigation = 0;
  let currentHtmlContent = "";
  let currentHtmlName = "";
  let currentZoom = 100; // yüzde (30 - 150)
  let isAutoFit = true; // Varsayılan olarak kutu boyutu değiştikçe sayfayı orantılı ölçekle
  let isOfficeInitialized = false;
  let isSavingOfficeSettings = false;
  let pendingOfficeSave = false;

  /**
   * Office.js başlatma (veya tarayıcıda doğrudan açıldığında yedek çalışma)
   */
  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady(function (info) {
      if (info && info.host) {
        isOfficeInitialized = true;
        registerActiveViewListener();
      }
      initApp();
    });
  } else {
    document.addEventListener("DOMContentLoaded", initApp);
  }

  function initApp() {
    const tool = loadSetting("panoburg_tool");
    const tools = {
      maps: ["Google Maps", "Street View veya Google Maps paylaşım bağlantısını yapıştırın.", "maps.app.goo.gl/…"],
      web: ["Web Sayfası", "Slayta yerleştirmeye izin veren bir HTTPS adresi girin.", "example.org"],
      video: ["YouTube", "Videonun izleme veya paylaşım bağlantısını yapıştırın.", "youtu.be/…"],
      html: ["HTML Dosyası", "Tek dosyalık bir HTML uygulaması seçin veya aşağıya sürükleyin."],
      photo: ["360° Fotoğraf", "2:1 oranlı bir JPG veya PNG seçin. Görüntüyü döndürmek için sürükleyin."]
    };
    if (Object.prototype.hasOwnProperty.call(tools, tool)) {
      const [title, tip, example] = tools[tool];
      document.querySelector("h1").textContent = title;
      document.querySelector(".subtitle").textContent = tip;
      if (example) urlInput.placeholder = example;
      else {
        const card = document.querySelector(".setup-card");
        card.insertBefore(document.querySelector(".upload-section"), urlForm);
        document.querySelector(".divider-row").classList.add("hidden");
        htmlFileInput.accept = tool === "photo" ? ".jpg,.jpeg,.png" : ".html,.htm";
        document.querySelector(".upload-title").textContent = title + " seçin";
      }
    }
    bindEvents();
    setupResizeObserver();

    const savedAutoFit = loadSetting(SETTING_AUTOFIT_KEY);
    if (savedAutoFit !== null) {
      isAutoFit = savedAutoFit === "true";
    }

    const savedZoom = loadSetting(SETTING_ZOOM_KEY);
    if (savedZoom && !isNaN(Number(savedZoom))) {
      currentZoom = Math.min(150, Math.max(30, Number(savedZoom)));
    }

    const savedMode = loadSetting(SETTING_MODE_KEY);
    const savedHtmlContent = loadSetting(SETTING_HTML_CONTENT_KEY);
    const savedHtmlName = loadSetting(SETTING_HTML_NAME_KEY);
    const savedUrl = loadSetting(SETTING_URL_KEY);

    // PPTX içinde kayıtlı HTML veya URL varsa başka yerde açıldığında da otomatik olarak aç
    if ((savedMode === "html" && savedHtmlContent) || (!savedMode && savedHtmlContent)) {
      loadHtmlContent(savedHtmlContent, savedHtmlName || "sayfa.html", false);
      checkInitialActiveView();
    } else if (savedUrl || tool === "heritage") {
      navigateToUrl(savedUrl || HERITAGE_URL, false).then(checkInitialActiveView);
    } else {
      showSetupScreen();
    }
  }

  /**
   * PowerPoint'te eklenti kutusu köşelerinden tutulup büyütüldüğünde/küçültüldüğünde
   * anlık olarak içindeki sayfayı yeniden ölçeklendirir.
   */
  function setupResizeObserver() {
    if (typeof ResizeObserver !== "undefined" && iframeWrapper) {
      const observer = new ResizeObserver(function () {
        if (!viewerView.classList.contains("hidden")) {
          applyZoomStyles();
        }
      });
      observer.observe(iframeWrapper);
    }
    window.addEventListener("resize", function () {
      if (!viewerView.classList.contains("hidden")) {
        applyZoomStyles();
      }
    });
  }

  /**
   * PowerPoint Düzenleme (Edit) ve Slayt Gösterisi (Read) geçişlerini dinler.
   * Sunum başlatıldığında üst araç çubuğu otomatik gizlenir.
   */
  function registerActiveViewListener() {
    try {
      if (
        Office.context &&
        Office.context.document &&
        Office.context.document.addHandlerAsync
      ) {
        Office.context.document.addHandlerAsync(
          Office.EventType.ActiveViewChanged,
          function (args) {
            const view = args && args.activeView ? args.activeView : "";
            handleViewMode(view);
          }
        );
      }
    } catch (e) {
      console.warn("ActiveView dinleyicisi eklenemedi:", e);
    }
  }

  function checkInitialActiveView() {
    if (
      isOfficeInitialized &&
      Office.context &&
      Office.context.document &&
      Office.context.document.getActiveViewAsync
    ) {
      Office.context.document.getActiveViewAsync(function (result) {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          handleViewMode(result.value);
        }
      });
    }
  }

  function handleViewMode(viewMode) {
    // PowerPoint Slayt Gösterisi modunda ("read" / Office.ActiveView.Read) araç çubuğunu gizle
    isReading = String(viewMode).toLowerCase() === "read";
    if (isReading) {
      setToolbarVisible(false);
    } else {
      setToolbarVisible(true);
    }
  }

  /**
   * Kullanıcı etkileşimlerini bağla
   */
  function bindEvents() {
    window.addEventListener("message", event => {
      if (event.origin !== location.origin || event.source !== webFrame.contentWindow ||
          currentMode !== "url" || !frameUrl.startsWith(HERITAGE_MAP) ||
          event.data?.type !== "slideweb:heritage") return;
      const state = mapQuery(event.data);
      if (!state) return;
      frameUrl = HERITAGE_MAP + "?" + state;
      // Exploring during a show must not change the author's opening view.
      if (!isReading) saveSetting(HERITAGE_STATE, state);
    });
    urlForm.addEventListener("submit", function (e) {
      e.preventDefault();
      handleUrlSubmit(urlInput.value);
    });

    if (htmlDropzone && htmlFileInput) {
      htmlDropzone.addEventListener("click", function () {
        htmlFileInput.value = "";
        htmlFileInput.click();
      });

      htmlDropzone.addEventListener("keydown", function (e) {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          htmlFileInput.value = "";
          htmlFileInput.click();
        }
      });

      htmlFileInput.addEventListener("change", function (e) {
        const file = e.target.files && e.target.files[0];
        if (file) {
          handleHtmlFileUpload(file);
        }
      });

      htmlDropzone.addEventListener("dragover", function (e) {
        e.preventDefault();
        e.stopPropagation();
        htmlDropzone.classList.add("drag-over");
      });

      htmlDropzone.addEventListener("dragleave", function (e) {
        e.preventDefault();
        e.stopPropagation();
        htmlDropzone.classList.remove("drag-over");
      });

      htmlDropzone.addEventListener("drop", function (e) {
        e.preventDefault();
        e.stopPropagation();
        htmlDropzone.classList.remove("drag-over");
        const file =
          e.dataTransfer &&
          e.dataTransfer.files &&
          e.dataTransfer.files[0];
        if (file) {
          handleHtmlFileUpload(file);
        }
      });
    }

    presetChips.forEach(function (chip) {
      chip.addEventListener("click", function () {
        const presetUrl = chip.getAttribute("data-url");
        if (presetUrl) {
          urlInput.value = presetUrl.replace(/^https:\/\//i, "");
          handleUrlSubmit(presetUrl);
        }
      });
    });

    changeUrlBtn.addEventListener("click", function () {
      showSetupScreen(currentMode === "url" ? currentUrl : "");
    });

    reloadBtn.addEventListener("click", function () {
      if (currentMode === "html" && currentHtmlContent) {
        webFrame.srcdoc = "";
        setTimeout(function () {
          webFrame.srcdoc = currentHtmlContent;
        }, 50);
      } else if (currentUrl) {
        webFrame.removeAttribute("srcdoc");
        webFrame.src = frameUrl;
      }
    });

    openExternalBtn.addEventListener("click", function () {
      if (currentMode === "html" && currentHtmlContent) {
        const blob = new Blob([currentHtmlContent], {
          type: "text/html;charset=utf-8"
        });
        const blobUrl = URL.createObjectURL(blob);
        window.open(blobUrl, "_blank", "noopener,noreferrer");
      } else if (currentUrl) {
        window.open(currentUrl, "_blank", "noopener,noreferrer");
      }
    });

    hideToolbarBtn.addEventListener("click", function () {
      setToolbarVisible(false);
    });

    showToolbarBtn.addEventListener("click", function () {
      setToolbarVisible(true);
    });

    if (autoFitBtn) {
      autoFitBtn.addEventListener("click", function () {
        isAutoFit = !isAutoFit;
        const batch = {};
        if (!isAutoFit) {
          currentZoom = 100;
          batch[SETTING_ZOOM_KEY] = "100";
        }
        batch[SETTING_AUTOFIT_KEY] = String(isAutoFit);
        saveSettingsBatch(batch);
        applyZoomStyles();
      });
    }

    zoomInBtn.addEventListener("click", function () {
      isAutoFit = false;
      updateZoom(currentZoom + 10);
    });

    zoomOutBtn.addEventListener("click", function () {
      isAutoFit = false;
      updateZoom(currentZoom - 10);
    });
  }

  /**
   * Bilgisayardan seçilen veya sürüklenen HTML dosyasını okur ve PPTX içine kaydeder
   */
  async function importPhoto(file) {
    const request = ++navigation;
    let bitmap;
    try {
      bitmap = await createImageBitmap(file);
      if (request !== navigation) return;
      if (Math.abs(bitmap.width / bitmap.height - 2) > .08)
        throw new Error("360° fotoğrafın genişliği yüksekliğinin iki katı olmalı (ör. 4096 × 2048).");
      const canvas = document.createElement("canvas");
      let url;
      // Keep the encoded photo small enough for Office settings.
      for (const width of [4096, 3072, 2048, 1536, 1024]) {
        canvas.width = Math.min(width, bitmap.width);
        canvas.height = Math.round(canvas.width / 2);
        canvas.getContext("2d").drawImage(bitmap,0,0,canvas.width,canvas.height);
        url = canvas.toDataURL("image/jpeg", .83);
        if (url.length < 850000) break;
      }
      if (url.length >= 850000) throw new Error("Daha düşük çözünürlükte tekrar deneyin.");
      const html = '<!doctype html><html lang="tr"><meta charset="utf-8">' +
        '<link rel="stylesheet" href="/assets/pannellum/pannellum.css">' +
        '<style>html,body,#p{height:100%;margin:0}</style><div id="p"></div>' +
        '<script src="/assets/pannellum/pannellum.js"></script>' +
        '<script>pannellum.viewer("p",{type:"equirectangular",autoLoad:true,showFullscreenCtrl:false,panorama:"'+url+'"});</script></html>';
      loadHtmlContent(html, file.name, true);
    } catch(e) {
      showError(e.message || "Fotoğraf yüklenemedi.");
    } finally { if (bitmap) bitmap.close(); }
  }

  function handleHtmlFileUpload(file) {
    hideError();
    if (/\.(jpe?g|png)$/i.test(file.name)) {
      importPhoto(file);
      return;
    }

    const fileName = file.name || "sayfa.html";
    const isHtmlFile =
      /\.(html?|xhtml|svg)$/i.test(fileName) ||
      (file.type && file.type.indexOf("html") !== -1);

    if (!isHtmlFile) {
      showError("Lütfen geçerli bir .html veya .htm dosyası seçin.");
      return;
    }

    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const buffer = e.target.result;
        let htmlText = "";

        try {
          const utf8Decoder = new TextDecoder("utf-8", { fatal: true });
          htmlText = utf8Decoder.decode(buffer);
        } catch (decodeErr) {
          // UTF-8 değilse Türkçe Windows-1254 karakter setiyle çöz
          const trDecoder = new TextDecoder("windows-1254");
          htmlText = trDecoder.decode(buffer);
        }

        if (!htmlText || !htmlText.trim()) {
          showError("Seçilen HTML dosyası boş görünüyor.");
          return;
        }

        loadHtmlContent(htmlText, fileName, true);
      } catch (err) {
        showError("HTML dosyası okunurken bir hata oluştu.");
      }
    };

    reader.onerror = function () {
      showError("Dosya okunamadı. Lütfen tekrar deneyin.");
    };

    reader.readAsArrayBuffer(file);
  }

  /**
   * HTML içeriğini doğrudan iframe içinde çalıştırır ve PPTX içine gömer
   */
  function loadHtmlContent(htmlString, fileName, shouldSave) {
    ++navigation;
    urlForm.removeAttribute("aria-busy");
    currentMode = "html";
    currentHtmlContent = htmlString;
    currentHtmlName = fileName || "sayfa.html";

    webFrame.setAttribute("sandbox", "allow-scripts allow-forms allow-popups");
    webFrame.src = "about:blank";
    webFrame.srcdoc = htmlString;

    const label = "📄 " + currentHtmlName + " (PPTX İçi)";
    currentUrlDisplay.textContent = label;
    currentUrlDisplay.title =
      currentHtmlName + " — Sunum (.pptx) içine gömülü HTML sayfası";

    setupView.classList.add("hidden");
    viewerView.classList.remove("hidden");

    applyZoomStyles();

    if (shouldSave) {
      const batch = {};
      batch[SETTING_MODE_KEY] = "html";
      batch[SETTING_URL_KEY] = "";
      batch[SETTING_HTML_CONTENT_KEY] = htmlString;
      batch[SETTING_HTML_NAME_KEY] = currentHtmlName;
      saveSettingsBatch(batch);
    }
  }

  /**
   * Girilen URL'yi doğrula ve normalize et
   */
  function normalizeAndValidateUrl(rawInput) {
    let trimmed = (rawInput || "").trim();
    const markdown = trimmed.match(/^\[[^\]]*\]\((https:\/\/[^ ]+)\)$/i);
    if (markdown) trimmed = markdown[1];
    if (/^<iframe\b/i.test(trimmed)) {
      const src = trimmed.match(/\bsrc\s*=\s*["'](https:\/\/[^"']+)["']/i);
      if (!src) return {ok:false, error:"Gömme kodunda HTTPS adresi bulunamadı."};
      trimmed = src[1].replace(/&amp;/g, "&");
    }
    if (!trimmed) {
      return {
        ok: false,
        error: "Lütfen bir web adresi girin veya bilgisayarınızdan bir HTML dosyası seçin."
      };
    }

    if (/^http:\/\//i.test(trimmed)) {
      return {
        ok: false,
        error:
          "PowerPoint güvenlik politikaları nedeniyle yalnızca güvenli (https://) bağlantılar gömülebilir."
      };
    }

    let candidate = trimmed;
    if (!/^https:\/\//i.test(candidate)) {
      candidate = "https://" + candidate;
    }

    try {
      const parsed = new URL(candidate);
      if (parsed.protocol !== "https:") {
        return {
          ok: false,
          error: "Yalnızca https:// protokolü desteklenmektedir."
        };
      }
      if (!parsed.hostname || !parsed.hostname.includes(".")) {
        if (parsed.hostname !== "localhost") {
          return {
            ok: false,
            error: "Lütfen geçerli bir alan adı girin (ör. wikipedia.org)."
          };
        }
      }
      return { ok: true, url: parsed.toString() };
    } catch (err) {
      return {
        ok: false,
        error: "Geçersiz web adresi formatı. Lütfen kontrol edip tekrar deneyin."
      };
    }
  }

  function handleUrlSubmit(rawValue) {
    hideError();
    const result = normalizeAndValidateUrl(rawValue);
    if (!result.ok) {
      showError(result.error);
      return;
    }
    navigateToUrl(result.url, true);
  }

  // Resolve a share link once. Save the full Maps URL so the next presentation
  // does not need the short-link service. Keep embed conversion in one place.
  async function expandMap(url) {
    const u = new URL(url);
    if (u.hostname !== "maps.app.goo.gl") return url;
    const code = u.pathname.match(/^\/([A-Za-z0-9_-]{4,96})\/?$/);
    const error = "Kısa bağlantı açılamadı. Google Maps’te panoramayı açıp adres çubuğundaki tam bağlantıyı yapıştırın.";
    if (!code) throw new Error(error);
    try {
      const response = await fetch("/maps-link/" + code[1], {cache:"no-store"});
      if (response.status === 404) {
        // An older local server can still serve the bundled examples.
        const preset = Array.from(presetChips).find(item => item.dataset.share === code[1]);
        if (preset) return preset.dataset.url;
      }
      if (!response.ok) throw new Error();
      const full = new URL(await response.text());
      if (full.origin !== "https://www.google.com" || !full.pathname.startsWith("/maps/")) throw new Error();
      return full.href;
    } catch (_) { throw new Error(error); }
  }

  function mapQuery({year, metric, country}) {
    if (!/^\d{4}$/.test(year) || !/^(?:[0-9]|1[0-2])$/.test(metric) ||
        !/^(?:[A-Z]{3})?$/.test(country)) return "";
    return new URLSearchParams({year, metric, country}).toString();
  }

  function embedAddress(url, restore) {
    const u = new URL(url);
    if (u.origin === "https://economicfreedom.heritage.org" && /^\/pages\/dataviz\/?$/.test(u.pathname)) {
      const saved = restore && loadSetting(HERITAGE_STATE);
      const query = saved && mapQuery(Object.fromEntries(new URLSearchParams(saved)));
      return HERITAGE_MAP + (query ? "?" + query : "");
    }
    if (/^(?:(?:www|m|music)\.)?youtube\.com$|^youtu\.be$/.test(u.hostname)) {
      const id = u.hostname === "youtu.be" ? u.pathname.slice(1) :
        u.searchParams.get("v") || (u.pathname.match(/^\/(?:shorts|embed|live)\/([^/]+)/)||[])[1];
      if (!/^[\w-]{11}$/.test(id || "")) throw new Error("Tek bir YouTube videosunun bağlantısını girin.");
      const start = parseInt(u.searchParams.get("t") || u.searchParams.get("start"),10);
      return "https://www.youtube-nocookie.com/embed/" + id + (start>0 ? "?start="+start : "");
    }
    if (!/^(?:www\.|maps\.)?google\.com(?:\.tr)?$/.test(u.hostname) ||
        !/^\/maps(?:\/|$)/.test(u.pathname) || u.pathname.startsWith("/maps/embed") ||
        u.searchParams.get("output") === "embed") return url;
    const view = u.pathname.match(/@(-?[\d.]+),(-?[\d.]+),3a,([\d.]+)y,(-?[\d.]+)h,(-?[\d.]+)t/);
    const pano = u.pathname.match(/!1s([A-Za-z0-9_-]+)!2e(\d+)/);
    if (view && pano) {
      const [lat, lng, fov, heading, tilt] = view.slice(1).map(Number);
      if ([lat,lng,fov,heading,tilt].every(Number.isFinite) && Math.abs(lat)<=90 && Math.abs(lng)<=180) {
        // Google Maps Share > Embed a map uses the !6m8 panorama layout.
        const pitch = Number((tilt - 90).toFixed(6));
        // Photo spheres shared as !2e10 carry a source tag and a length-prefixed ID.
        // The public embed form uses URL-safe Base64 with dot padding.
        const id = pano[1];
        const token = pano[2] === "10" && id.length < 128
          ? btoa(String.fromCharCode(8,10,18,id.length) + id)
              .replace(/\+/g, "-").replace(/\//g, "_").replace(/=/g, ".")
          : id;
        const zoom = 0.4 + Math.log2(90 / Math.max(10,Math.min(120,fov)));
        return "https://www.google.com/maps/embed?pb=!4v" + Date.now() +
          "!6m8!1m7!1s" + token + "!2m2!1d" + lat + "!2d" + lng +
          "!3f" + heading + "!4f" + pitch + "!5f" + zoom;
      }
    }
    if (!view && !u.pathname.includes(",3a,")) {
      const point = u.pathname.match(/!3d(-?[\d.]+)!4d(-?[\d.]+)/) || u.pathname.match(/@(-?[\d.]+),(-?[\d.]+),[\d.]+z/);
      const q = u.searchParams.get("q") || u.searchParams.get("query") || (point && point.slice(1).join(","));
      if (q) return "https://www.google.com/maps?output=embed&q=" + encodeURIComponent(q);
    }
    throw new Error("Google Maps’te Paylaş → Harita yerleştirme seçeneğinden HTML kodunu kopyalayıp buraya yapıştırın.");
  }

  async function navigateToUrl(targetUrl, shouldSave) {
    const id = ++navigation;
    const checked = normalizeAndValidateUrl(targetUrl);
    try {
      if (!checked.ok) throw new Error(checked.error);
      urlForm.setAttribute("aria-busy", "true");
      targetUrl = await expandMap(checked.url);
      if (id !== navigation) return;
      frameUrl = embedAddress(targetUrl, !shouldSave);
    } catch (err) {
      if (id === navigation) {
        showSetupScreen(targetUrl);
        showError(err.message);
      }
      return;
    } finally {
      if (id === navigation) urlForm.removeAttribute("aria-busy");
    }
    currentMode = "url";
    currentUrl = targetUrl;

    webFrame.removeAttribute("sandbox");
    webFrame.removeAttribute("srcdoc");
    webFrame.src = frameUrl;
    currentUrlDisplay.textContent = frameUrl.startsWith(HERITAGE_MAP)
      ? "Ekonomik Özgürlük Endeksi · 1995–2026" : targetUrl;
    currentUrlDisplay.title = targetUrl;

    setupView.classList.add("hidden");
    viewerView.classList.remove("hidden");

    applyZoomStyles();

    if (shouldSave) {
      const batch = {};
      batch[SETTING_MODE_KEY] = "url";
      batch[SETTING_URL_KEY] = targetUrl;
      batch[HERITAGE_STATE] = "";
      batch[SETTING_HTML_CONTENT_KEY] = "";
      batch[SETTING_HTML_NAME_KEY] = "";
      saveSettingsBatch(batch);
    }
  }

  function showSetupScreen(prefillUrl) {
    viewerView.classList.add("hidden");
    setupView.classList.remove("hidden");
    hideError();

    if (prefillUrl) {
      urlInput.value = prefillUrl.replace(/^https:\/\//i, "");
    }
    urlInput.focus({preventScroll:true});
  }

  function setToolbarVisible(visible) {
    if (visible) {
      toolbar.classList.remove("hidden");
      showToolbarBtn.classList.add("hidden");
    } else {
      toolbar.classList.add("hidden");
      showToolbarBtn.classList.remove("hidden");
    }
    applyZoomStyles();
  }

  function updateZoom(newZoom) {
    currentZoom = Math.min(150, Math.max(30, newZoom));
    applyZoomStyles();
    const batch = {};
    batch[SETTING_ZOOM_KEY] = String(currentZoom);
    batch[SETTING_AUTOFIT_KEY] = "false";
    saveSettingsBatch(batch);
  }

  function applyZoomStyles() {
    let scale = currentZoom / 100;

    if (isAutoFit && iframeWrapper) {
      const containerWidth = iframeWrapper.clientWidth || window.innerWidth;
      if (containerWidth > 0 && containerWidth < BASE_DESKTOP_WIDTH) {
        scale = Math.max(0.25, containerWidth / BASE_DESKTOP_WIDTH);
      } else {
        scale = 1;
      }
      currentZoom = Math.round(scale * 100);
    }

    if (autoFitBtn) {
      autoFitBtn.classList.toggle("active", isAutoFit);
    }

    zoomLabel.textContent = Math.round(scale * 100) + "%";
    webFrame.style.transform = "scale(" + scale + ")";
    webFrame.style.width = 100 / scale + "%";
    webFrame.style.height = 100 / scale + "%";
  }

  function showError(msg) {
    errorMessage.textContent = msg;
    errorMessage.classList.remove("hidden");
  }

  function hideError() {
    errorMessage.textContent = "";
    errorMessage.classList.add("hidden");
  }

  /**
   * Birden fazla ayarı tek seferde PowerPoint .pptx dosyasının içine kaydet (Office.context.document.settings)
   */
  function saveSettingsBatch(entries) {
    const keys = Object.keys(entries);

    try {
      if (
        isOfficeInitialized &&
        Office.context &&
        Office.context.document &&
        Office.context.document.settings
      ) {
        keys.forEach(function (k) {
          Office.context.document.settings.set(k, entries[k]);
        });
        flushOfficeSettings();
      }
    } catch (e) {
      console.warn("Office settings kayıt hatası:", e);
    }

    try {
      keys.forEach(function (k) {
        if (!isOfficeInitialized) localStorage.setItem(k, entries[k]);
      });
    } catch (err) {
      // Kısıtlı iframe ortamlarında localStorage kapalı olabilir
    }
  }

  function saveSetting(key, value) {
    const batch = {};
    batch[key] = value;
    saveSettingsBatch(batch);
  }

  function flushOfficeSettings() {
    if (
      !isOfficeInitialized ||
      !Office.context ||
      !Office.context.document ||
      !Office.context.document.settings
    ) {
      return;
    }

    if (isSavingOfficeSettings) {
      pendingOfficeSave = true;
      return;
    }

    isSavingOfficeSettings = true;
    pendingOfficeSave = false;

    try {
      Office.context.document.settings.saveAsync(function (asyncResult) {
        isSavingOfficeSettings = false;
        if (asyncResult.status === Office.AsyncResultStatus.Failed) {
          window.alert("İçerik kaydedilemedi. Daha küçük bir dosya deneyin. " + asyncResult.error.message);
        }
        if (pendingOfficeSave) {
          flushOfficeSettings();
        }
      });
    } catch (e) {
      isSavingOfficeSettings = false;
      console.warn("Office settings saveAsync hatası:", e);
    }
  }

  function loadSetting(key) {
    try {
      if (
        isOfficeInitialized &&
        Office.context &&
        Office.context.document &&
        Office.context.document.settings
      ) {
        const val = Office.context.document.settings.get(key);
        if (val !== undefined && val !== null && val !== "") {
          return val;
        }
        return null;
      }
    } catch (e) {
      console.warn("Office settings okuma hatası:", e);
    }

    try {
      return localStorage.getItem(key);
    } catch (err) {
      return null;
    }
  }
})();
