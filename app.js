'use strict';

const $ = id => document.getElementById(id);
const demo = {name: 'Рассвет (демо)', lat: 45.178, lon: 39.057};
let farm = demo;
let hours = [];
let interval = 0;
let activeRequest;
let dataMode = 'sample';
let importRevision = 0;
let map, marker, tiles;
let mapReady = false;
const format = (n, digits = 0) => n.toLocaleString('ru-RU', {minimumFractionDigits: digits, maximumFractionDigits: digits});
const signed = n => {
  const rounded = Math.round(n) || 0;
  return (rounded > 0 ? '+' : '') + format(rounded);
};
const isoDay = (y,m,d) => [y,String(m).padStart(2,'0'),String(d).padStart(2,'0')].join('-');
const dayLabel = new Intl.DateTimeFormat('ru-RU', {weekday:'short', day:'numeric', month:'short', timeZone:'UTC'});
const readableDay = date => dayLabel.format(new Date(date + 'T12:00:00Z'));
function readableZone(seconds) {
  if (!Number.isInteger(seconds) || Math.abs(seconds) > 86400) return 'Местное время хозяйства';
  if (!seconds) return 'Местное время хозяйства · UTC';
  const minutes = Math.round(Math.abs(seconds)/60);
  return 'Местное время хозяйства · UTC' + (seconds < 0 ? '−' : '+') +
    String(Math.floor(minutes/60)).padStart(2,'0') + ':' + String(minutes%60).padStart(2,'0');
}
const fmtCoord = (n, pos, neg) => format(Math.abs(n), 4) + '° ' + (n < 0 ? neg : pos);

function parseCoordinate(raw, max) {
  if (typeof raw !== 'number' && typeof raw !== 'string') return NaN;
  if (typeof raw === 'string') {
    raw = raw.trim().replace(',', '.');
    if (!/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(raw)) return NaN;
  }
  const value = Number(raw);
  return Number.isFinite(value) && Math.abs(value) <= max ? value : NaN;
}

function readFarm(bytes) {
  if (!window.XLSX) throw new Error('Не удалось открыть библиотеку Excel. Откройте страницу из полной папки демо.');
  const book = XLSX.read(bytes, {type: 'array', sheetRows: 100, sheets: 0});
  const sheet = book.Sheets[book.SheetNames[0]];
  if (!sheet) throw new Error('В таблице нет листа.');
  const [header, ...data] = XLSX.utils.sheet_to_json(sheet, {header: 1, defval: null, blankrows: false});
  const defaults = [
    ['хозяйство', 'название', 'название хозяйства', 'name'],
    ['широта', 'latitude', 'lat'],
    ['долгота', 'longitude', 'lon', 'lng']
  ];
  const cleaned = (header || []).map(x => String(x ?? '').trim().toLowerCase());
  const fields = defaults.map(aliases => cleaned.findIndex(key => aliases.includes(key)));
  if (fields.includes(-1)) throw new Error('В первой строке нужны столбцы «Хозяйство», «Широта», «Долгота». Скачайте пример.');
  const row = data.find(x => x.some(v => v !== null && String(v).trim() !== ''));
  if (!row) throw new Error('Под заголовками нужна хотя бы одна строка.');
  const name = String(row[fields[0]] ?? '').trim();
  const lat = parseCoordinate(row[fields[1]], 85);
  const lon = parseCoordinate(row[fields[2]], 180);
  if (!name || name.length > 100) throw new Error('Укажите название хозяйства, не длиннее 100 символов.');
  if (!Number.isFinite(lat) || !Number.isFinite(lon)) throw new Error('Нужны числовые координаты: широта от −85 до 85, долгота от −180 до 180.');
  return {name, lat, lon};
}

function mapTo({lat, lon}) {
  $('open-map').href = 'https://www.openstreetmap.org/?' + new URLSearchParams({mlat: lat, mlon: lon}) + '#map=12/' + lat + '/' + lon;
  $('coords').textContent = fmtCoord(lat, 'с. ш.', 'ю. ш.') + ' · ' + fmtCoord(lon, 'в. д.', 'з. д.');
  if (location.protocol === 'file:' || !window.L) {
    $('map-status').textContent = 'Схема · точную карту можно открыть по ссылке';
    return;
  }
  if (!map) {
    map = L.map('map-frame', {zoomControl:true, scrollWheelZoom:false, attributionControl:false});
    tiles = L.tileLayer('https://tile.openstreetmap.org/{z}/{x}/{y}.png', {maxZoom:19, noWrap:true});
    tiles.on('loading', () => {mapReady = false;});
    tiles.on('tileload', () => {
      mapReady = true;
      $('map-frame').classList.add('map-ready');
    });
    tiles.on('load', () => {
      if (!mapReady) {
        $('map-frame').classList.remove('map-ready');
        $('map-status').textContent = 'Карта недоступна · открыть точку по ссылке';
      }
    });
    tiles.addTo(map);
    marker = L.marker([lat,lon], {alt:'Точка хозяйства', title:'Точка хозяйства', icon:L.divIcon({className:'map-pin', html:'<span></span>', iconSize:[26,26], iconAnchor:[13,13]})}).addTo(map);
  }
  map.setView([lat,lon],12,{animate:false});
  marker.setLatLng([lat,lon]);
}

function exampleForecast() {
  const d = new Date();
  d.setMinutes(0,0,0);
  return Array.from({length: 72}, (_, i) => {
    const date = new Date(d.getTime() + i * 3600000);
    const clock = date.getHours();
    const day = Math.floor(i / 24);
    return {date: isoDay(date.getFullYear(),date.getMonth()+1,date.getDate()), time: date.toLocaleTimeString('ru-RU', {hour:'2-digit', minute:'2-digit'}), temp: 10 + 5*Math.cos((clock-15)*Math.PI/12) - day, wind: 2.8 + .9 * Math.sin(i / 6) + day*.25, rain: Math.round(8 + 34 * Math.max(0, Math.sin((i-3)/10)))};
  });
}

function render() {
  const current = hours[0];
  $('overview-time').textContent = current ? 'на ' + current.time : 'в ближайший час';
  $('temp').textContent = current ? signed(current.temp) + '°' : '—';
  $('wind').firstChild.textContent = current ? format(current.wind, 1) + ' ' : '— ';
  $('rain').firstChild.textContent = current ? format(current.rain) : '—';
  $('mode').textContent = {live:'Open-Meteo',sample:'Тестовые данные',loading:'Обновляем прогноз'}[dataMode];
  $('mode').classList.toggle('real', dataMode === 'live');
  $('live').firstChild.textContent = dataMode === 'live' ? 'Обновить прогноз ' : 'Получить живой прогноз ';
  const chunks = Math.ceil(hours.length / 24);
  $('days').replaceChildren(...Array.from({length: chunks}, (_, i) => {
    const button = document.createElement('button');
    button.type = 'button';
    button.textContent = ['1–24 ч.', '25–48 ч.', '49–72 ч.'][i];
    button.setAttribute('aria-pressed', String(i === interval));
    button.dataset.period = i;
    return button;
  }));
  let date = '';
  const rows = [];
  for (const h of hours.slice(interval*24, (interval+1)*24)) {
    if (h.date !== date) {
      date = h.date;
      const title = document.createElement('tr');
      title.className = 'date-row';
      const cell = document.createElement('td');
      cell.colSpan = 4;
      cell.textContent = readableDay(date);
      title.append(cell);
      rows.push(title);
    }
    const row = document.createElement('tr');
    for (const cell of [h.time, signed(h.temp) + '°', format(h.wind, 1), format(h.rain) + '%']) {
      const td = document.createElement('td'); td.textContent = cell; row.append(td);
    }
    rows.push(row);
  }
  $('forecast').replaceChildren(...rows);
}

function showSample(message) {
  dataMode = 'sample';
  interval = 0;
  hours = exampleForecast();
  $('forecast-meta').textContent = 'Пример прогноза · время вашего устройства';
  $('weather-status').textContent = message || 'Демо-данные. При запросе Open-Meteo получает только координаты.';
  $('live').disabled = false;
  render();
}

function applyFarm(newFarm, keepLive = false) {
  activeRequest?.abort();
  activeRequest = undefined;
  farm = newFarm;
  $('name').textContent = farm.name;
  mapTo(farm);
  if (keepLive) {
    hours = [];
    interval = 0;
    dataMode = 'loading';
    $('forecast-meta').textContent = 'Запрашиваем прогноз для новой точки';
    render();
    loadForecast();
  } else showSample();
}

function decodeForecast(d) {
  const {hourly:h, current:c} = d;
  if (!Array.isArray(h?.time) || typeof c?.time !== 'string') throw new Error('invalid forecast');
  const floor = c.time.slice(0,13) + ':00';
  const i = h.time.findIndex(t => t >= floor);
  const keys = ['temperature_2m','wind_speed_10m','precipitation_probability'];
  if (i < 0 || !keys.every(k => Array.isArray(h[k]))) throw new Error('invalid forecast');
  const rows = h.time.slice(i, i + 72).map((t,j) => ({
    date: t.slice(0,10), time: t.slice(11,16), temp: h.temperature_2m[i+j], wind: h.wind_speed_10m[i+j], rain: h.precipitation_probability[i+j]
  }));
  if (rows.length !== 72 || rows.some(x => !/^\d{4}-\d{2}-\d{2}$/.test(x.date) || !/^\d{2}:\d{2}$/.test(x.time) || ![x.temp,x.wind,x.rain].every(Number.isFinite))) throw new Error('incomplete forecast');
  return rows;
}

$('pick').addEventListener('click', () => $('excel').click());
$('excel').addEventListener('change', async e => {
  const rev = ++importRevision;
  const file = e.target.files[0];
  e.target.value = '';
  if (!file) return;
  const status = $('upload-status');
  try {
    if (!/\.xlsx$/i.test(file.name) || file.size > 2 * 1024 * 1024) throw new Error('Выберите .xlsx размером не более 2 МБ.');
    const bytes = await file.arrayBuffer();
    if (rev !== importRevision) return;
    applyFarm(readFarm(bytes), dataMode === 'live' || dataMode === 'loading' || Boolean(activeRequest));
    status.classList.remove('error');
    status.textContent = 'Excel загружен. Показана первая заполненная строка.';
  } catch (x) {
    if (rev !== importRevision) return;
    status.classList.add('error');
    status.textContent = x instanceof Error && /[А-Яа-яЁё]/.test(x.message) ? x.message : 'Не удалось прочитать Excel. Попробуйте файл из примера.';
  }
});
$('days').addEventListener('click', e => {
  const target = e.target.closest('button[data-period]');
  if (!target) return;
  interval = Number(target.dataset.period);
  render();
  $('days').children[interval].focus({preventScroll:true});
  $('forecast').closest('.tablebox').scrollTop = 0;
});
$('size').addEventListener('click', () => {
  const enabled = document.documentElement.classList.toggle('large');
  $('size').setAttribute('aria-pressed', String(enabled));
  $('size').setAttribute('aria-label', enabled ? 'Вернуть обычный размер шрифта' : 'Увеличить шрифт');
});
async function loadForecast() {
  activeRequest?.abort();
  const req = new AbortController();
  activeRequest = req;
  const timer = setTimeout(() => req.abort(), 9000);
  const status = $('weather-status');
  const query = new URLSearchParams({latitude:farm.lat, longitude:farm.lon, hourly:'temperature_2m,wind_speed_10m,precipitation_probability', current:'temperature_2m', timezone:'auto', wind_speed_unit:'ms', forecast_days:'4'});
  $('live').disabled = true;
  status.textContent = 'Запрашиваем почасовой прогноз…';
  try {
    const response = await fetch('https://api.open-meteo.com/v1/forecast?' + query, {signal:req.signal});
    if (!response.ok) throw new Error('forecast response');
    const data = await response.json();
    if (activeRequest !== req) return;
    hours = decodeForecast(data);
    interval = 0;
    dataMode = 'live';
    $('forecast-meta').textContent = readableZone(data.utc_offset_seconds);
    status.textContent = 'Источник: Open-Meteo. Предпросмотр для оценки прототипа.';
    render();
  } catch {
    if (activeRequest !== req) return;
    if (dataMode === 'live') status.textContent = 'Не удалось обновить прогноз. Показаны предыдущие данные этой точки.';
    else showSample('Живой прогноз для этой точки недоступен. Показаны тестовые данные.');
  } finally {
    clearTimeout(timer);
    if (activeRequest === req) {
      $('live').disabled = false;
      activeRequest = undefined;
    }
  }
}
$('live').addEventListener('click', loadForecast);
applyFarm(demo);
