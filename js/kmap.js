/* Карта Комрата для сайта: Leaflet + OpenStreetMap, грузится только когда нужна.
   KMap.picker(...)  — выбор точки в форме (скрытые поля lat/lng);
   KMap.ideas(el, items) — общая карта с опубликованными идеями и обращениями. */
(function () {
  var CENTER = [46.2985, 28.6560], BOUNDS = [[46.24, 28.56], [46.36, 28.76]];
  var leafletP = null;

  function load() {
    if (window.L) return Promise.resolve(window.L);
    if (leafletP) return leafletP;
    leafletP = new Promise(function (ok, fail) {
      var css = document.createElement('link');
      css.rel = 'stylesheet';
      css.href = 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.css';
      css.integrity = 'sha256-p4NxAoJBhIIN+hmNHrzRCf9tD/miZyoHS5obTRR9BMY=';
      css.crossOrigin = '';
      document.head.appendChild(css);
      var sc = document.createElement('script');
      sc.src = 'https://unpkg.com/leaflet@1.9.4/dist/leaflet.js';
      sc.integrity = 'sha256-20nQCchB9co0qIjJZRGuk2/Z9VM+kNiyxNV1lvTlZBo=';
      sc.crossOrigin = '';
      sc.onload = function () { ok(window.L); };
      sc.onerror = function () { leafletP = null; fail(); };
      document.head.appendChild(sc);
    });
    return leafletP;
  }

  function base(L, el, zoom) {
    var m = L.map(el, { center: CENTER, zoom: zoom, minZoom: 12, maxBounds: BOUNDS, maxBoundsViscosity: .8, scrollWheelZoom: false });
    m.attributionControl.setPrefix(false);
    L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', {
      maxZoom: 19, attribution: '© <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a>'
    }).addTo(m);
    return m;
  }

  function pin(L, drop, color) {
    return L.divIcon({ className: '', iconSize: [30, 40], iconAnchor: [15, 39], popupAnchor: [0, -34],
      html: '<svg class="kpin' + (drop ? ' kpin-drop' : '') + '" viewBox="0 0 30 40" width="30" height="40"><path d="M15 1C7.3 1 1 7.2 1 14.8 1 25 15 39 15 39s14-14 14-24.2C29 7.2 22.7 1 15 1z" fill="' + (color || '#d89230') + '" stroke="#012147" stroke-width="2"/><circle cx="15" cy="15" r="5.5" fill="#012147"/></svg>' });
  }

  /* o: { toggle, box, map, hint, geo, clear, lat, lng, onChange } — элементы формы */
  function picker(o) {
    var map = null, marker = null, small = o.toggle.querySelector('small');
    var HINT = 'Нажмите на карту там, где проблема.', SMALL = small ? small.textContent : '';
    function set(ll) {
      o.lat.value = ll.lat.toFixed(6); o.lng.value = ll.lng.toFixed(6);
      if (marker) marker.remove();
      marker = window.L.marker(ll, { icon: pin(window.L, true), keyboard: false }).addTo(map);
      o.hint.textContent = 'Точка поставлена ✓ Можно передвинуть: нажмите в другом месте.';
      o.clear.hidden = false;
      if (small) small.textContent = 'место отмечено ✓';
      if (o.onChange) o.onChange();
    }
    function clear() {
      o.lat.value = ''; o.lng.value = '';
      if (marker) { marker.remove(); marker = null; }
      o.hint.textContent = HINT; o.clear.hidden = true;
      if (small) small.textContent = SMALL;
    }
    o.toggle.addEventListener('click', function () {
      var open = o.box.hidden;
      o.box.hidden = !open;
      o.toggle.setAttribute('aria-expanded', String(open));
      if (!open || map) { if (map) map.invalidateSize(); return; }
      load().then(function (L) {
        map = base(L, o.map, 14);
        map.on('click', function (e) { set(e.latlng); });
      }).catch(function () { o.hint.textContent = 'Карта не загрузилась. Ничего страшного: достаточно описать место словами.'; });
    });
    o.clear.addEventListener('click', clear);
    o.geo.addEventListener('click', function () {
      if (!navigator.geolocation || !map) return;
      o.hint.textContent = 'Определяем местоположение…';
      navigator.geolocation.getCurrentPosition(function (p) {
        var ll = window.L.latLng(p.coords.latitude, p.coords.longitude);
        if (!window.L.latLngBounds(BOUNDS).contains(ll)) { o.hint.textContent = 'Похоже, вы сейчас не в Комрате. Нажмите на карту вручную.'; return; }
        map.setView(ll, 17); set(ll);
      }, function () { o.hint.textContent = 'Не удалось определить место. Нажмите на карту вручную.'; }, { enableHighAccuracy: true, timeout: 10000 });
    });
    return { clear: clear };
  }

  var ideasMap = null, layer = null;
  function ideas(el, items) {
    var pts = (items || []).filter(function (it) { return it.lat && it.lng; });
    return load().then(function (L) {
      if (!ideasMap) ideasMap = base(L, el, 13);
      if (layer) layer.remove();
      layer = L.layerGroup().addTo(ideasMap);
      var b = [];
      pts.forEach(function (it) {
        var pop = document.createElement('div'), h = document.createElement('b'), t = document.createElement('span');
        h.textContent = (it.src === 'обращение' ? 'Обращение · ' : 'Идея в бюджет · ') + (it.place || '');
        t.textContent = it.text || '';
        pop.appendChild(h); pop.appendChild(t);
        L.marker([it.lat, it.lng], { icon: pin(L, false, it.src === 'обращение' ? '#5b7db0' : '#d89230') }).bindPopup(pop).addTo(layer);
        b.push([it.lat, it.lng]);
      });
      if (b.length > 1) ideasMap.fitBounds(b, { padding: [30, 30], maxZoom: 16 });
      else if (b.length === 1) ideasMap.setView(b[0], 16);
      return pts.length;
    });
  }

  window.KMap = { load: load, picker: picker, ideas: ideas };
})();
