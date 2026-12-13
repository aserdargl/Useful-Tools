"use strict";

const byId = id => document.getElementById(id);
const metrics = [
  "Genel puan", "Mülkiyet hakları", "Yargı etkinliği", "Kamu dürüstlüğü",
  "Vergi yükü", "Kamu harcamaları", "Mali sağlık", "İş yapma özgürlüğü",
  "Çalışma özgürlüğü", "Parasal özgürlük", "Ticaret özgürlüğü",
  "Yatırım özgürlüğü", "Finansal özgürlük"
];
const bands = [
  [80, "#147957", "Özgür · 80–100"],
  [70, "#86bc58", "Büyük ölçüde özgür · 70–79,9"],
  [60, "#efc345", "Kısmen özgür · 60–69,9"],
  [50, "#e88138", "Çoğunlukla özgür değil · 50–59,9"],
  [0, "#c8444c", "Baskı altında · 0–49,9"],
  [-1, "#cdd7e1", "Veri yok"]
];
const color = value => bands.find(([min]) => (value ?? -1) >= min)[1];
const format = value => value == null ? "Veri yok" : value.toFixed(1).replace(".", ",");
const year = byId("year"), metric = byId("metric"), country = byId("country");
const map = byId("map"), land = byId("land"), tip = byId("tip");

// Keep a visible locator over small islands and city-states when selected from the list.
function locateSelection() {
  const marker = byId("marker"), selected = land.querySelector(".selected");
  marker.setAttribute("visibility","hidden");
  if (!selected) return;
  const box = selected.getBBox();
  const matrix = land.transform.baseVal.getItem(0).matrix;
  const k = land.transform.baseVal.getItem(1).matrix.a;
  if (Math.max(box.width,box.height)*k > 85) return;
  marker.setAttribute("cx", (box.x + box.width/2)*k + matrix.e);
  marker.setAttribute("cy", (box.y + box.height/2)*k + matrix.f);
  marker.setAttribute("visibility","visible");
}

function enableNavigation() {
  const box = map.viewBox.baseVal;
  let zoom = 1, x = 0, y = 0, start, dragged = false;
  function move(k, a, b) {
    zoom = k;
    x = Math.max(box.x * (k-1), Math.min(-box.x * (k-1), a));
    y = Math.max(-(box.y + box.height) * (k-1), Math.min(-box.y * (k-1), b));
    land.setAttribute("transform", "translate(" + x + " " + y + ") scale(" + k + ")");
    locateSelection();
    byId("minus").disabled = byId("fit").disabled = k === 1;
    byId("plus").disabled = k === 16;
    tip.hidden = true;
  }
  function scale(factor, point = {x:0, y:box.y + box.height / 2}) {
    const k = Math.min(16, Math.max(1, zoom * factor));
    move(k, point.x - (point.x-x)*k/zoom, point.y - (point.y-y)*k/zoom);
  }
  const point = e => new DOMPoint(e.clientX, e.clientY).matrixTransform(map.getScreenCTM().inverse());
  byId("plus").onclick = () => scale(1.5);
  byId("minus").onclick = () => scale(1/1.5);
  byId("fit").onclick = () => move(1,0,0);
  map.onwheel = e => {
    e.preventDefault();
    scale(e.deltaY < 0 ? 1.25 : .8, point(e));
  };
  map.onpointerdown = e => {
    dragged = false;
    if (zoom > 1 && e.button === 0) start = {point:point(e), x, y, id:e.pointerId};
  };
  map.addEventListener("pointermove", e => {
    if (!start || start.id !== e.pointerId) return;
    const p = point(e), dx = p.x-start.point.x, dy = p.y-start.point.y;
    if (!dragged && Math.hypot(dx,dy) * map.getScreenCTM().a < 4) return;
    dragged = true;
    map.setPointerCapture(e.pointerId);
    move(zoom, start.x+dx, start.y+dy);
  });
  map.onpointerup = map.onpointercancel = map.onlostpointercapture = () => { start = null; };
  map.addEventListener("click", e => { if (dragged) e.stopPropagation(); }, true);
  move(1,0,0);
}

function init({countries, years}) {
  const params = new URLSearchParams(location.search);
  const available = Object.keys(years).sort().reverse();
  for (const y of available) year.add(new Option(y, y));
  metrics.forEach((name,i) => metric.add(new Option(name,i)));
  const paths = new Map();
  const codes = Object.keys(countries).sort((a,b) => countries[a][0].localeCompare(countries[b][0],"tr"));
  for (const code of codes) {
    const [name,d] = countries[code];
    if (!d) continue;
    country.add(new Option(name,code));
    const path = document.createElementNS(map.namespaceURI,"path");
    path.dataset.code = code;
    path.setAttribute("d",d);
    paths.set(code,path);
    land.append(path);
  }
  for (const [,fill,label] of bands) {
    const item = document.createElement("span"), swatch = document.createElement("i");
    swatch.style.background = fill;
    item.append(swatch,label);
    byId("legend").append(item);
  }
  if (available.includes(params.get("year"))) year.value = params.get("year");
  if (metrics[Number(params.get("metric"))]) metric.selectedIndex = Number(params.get("metric"));
  if (paths.has(params.get("country"))) country.value = params.get("country");
  const scores = code => years[year.value][code] || [];
  function render(save = true) {
    tip.hidden = true;
    const selected = country.value, index = metric.selectedIndex;
    const unavailable = metrics.map((_,i) => !Object.values(years[year.value]).some(row => row[i] != null));
    unavailable.forEach((disabled,i) => { metric.options[i].disabled = disabled; });
    if (unavailable[index]) metric.selectedIndex = 0;
    byId("prev").disabled = year.selectedIndex === available.length-1;
    byId("next").disabled = year.selectedIndex === 0;
    for (const [code,path] of paths) {
      path.setAttribute("fill",color(scores(code)[metric.selectedIndex]));
      path.classList.toggle("selected",code === selected);
    }
    locateSelection();
    document.querySelector("aside").hidden = !selected;
    if (selected) {
      const values = scores(selected);
      document.querySelector("h2").textContent = countries[selected][0];
      const total = document.createElement("b");
      total.textContent = format(values[0]);
      byId("summary").style.borderColor = color(values[0]);
      byId("summary").replaceChildren("Genel puan", total);
      const dl = document.querySelector("dl");
      dl.replaceChildren();
      metrics.slice(1).forEach((name,i) => {
        const row = document.createElement("div"), field = document.createElement("dt"), value = document.createElement("dd");
        field.textContent = name;
        value.textContent = format(values[i+1]);
        row.classList.toggle("active", i+1 === metric.selectedIndex);
        row.append(field,value);
        dl.append(row);
      });
    }
    if (save && parent !== window) parent.postMessage({
      type:"slideweb:heritage", year:year.value, metric:metric.value, country:selected
    }, location.origin);
  }
  year.onchange = metric.onchange = () => render();
  country.onchange = () => { byId("fit").click(); render(); };
  byId("prev").onclick = () => { year.selectedIndex++; render(); };
  byId("next").onclick = () => { year.selectedIndex--; render(); };
  byId("close").onclick = () => { country.value = ""; render(); country.focus(); };
  byId("reset").onclick = () => {
    year.selectedIndex = metric.selectedIndex = country.selectedIndex = 0;
    byId("fit").click();
    render();
  };
  land.onclick = e => {
    const code = e.target.dataset.code;
    if (code) {
      country.value = code === country.value ? "" : code;
      render();
    }
  };
  map.onpointermove = e => {
    const code = e.target.dataset.code;
    if (!code || e.buttons) { tip.hidden = true; return; }
    tip.textContent = countries[code][0] + " · " + format(scores(code)[metric.selectedIndex]);
    tip.hidden = false;
    const rect = map.getBoundingClientRect();
    tip.style.left = Math.min(rect.width-tip.offsetWidth-6, e.clientX-rect.left+14) + "px";
    tip.style.top = Math.max(4,e.clientY-rect.top-tip.offsetHeight-10) + "px";
  };
  map.onpointerleave = () => { tip.hidden = true; };
  enableNavigation();
  render(false);
  byId("status").hidden = true;
}

fetch("data.json").then(response => {
  if (!response.ok) throw new Error(response.status);
  return response.json();
}).then(init).catch(error => {
  console.error(error);
  byId("status").textContent = "Harita verisi açılamadı. SlideWeb kurulumunu kontrol edin.";
});
