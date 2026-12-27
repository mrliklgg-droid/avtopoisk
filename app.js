const app = document.querySelector('#app');
const DB_KEY = 'avtopoisk-xlsx';
let records = [];
let dbName = '';
let currentStream = null;
const DB_STORAGE_KEY = 'avtopoisk-local-db-v1';

const latinToCyr = {A:'А',B:'В',E:'Е',K:'К',M:'М',H:'Н',O:'О',P:'Р',C:'С',T:'Т',Y:'У',X:'Х'};
function normalizePlate(value='') {
  return value.toUpperCase().split('').map(ch => latinToCyr[ch] || ch).filter(ch => /[А-Я0-9]/.test(ch)).join('');
}
function prefixesFromText(text) {
  const compact = normalizePlate(text);
  const full = [...compact.matchAll(/[АВЕКМНОРСТУХ]\d{3}[АВЕКМНОРСТУХ]{2}\d{2,3}/g)].map(m=>m[0]);
  if (full.length) return full.map(value=>value.slice(0,4)).filter((v,i,a)=>a.indexOf(v)===i);
  return [...compact.matchAll(/[АВЕКМНОРСТУХ]\d{3}/g)].map(m=>m[0]).filter((v,i,a)=>a.indexOf(v)===i);
}
function phoneParts(value='') {
  return value.split(/\s+(?=(?:\+?7|8)\d)|[,;\n]+/).map(x=>x.trim()).filter(Boolean);
}
function repairPrefixCandidates(text) {
  const compact = normalizePlate(text);
  const result = new Set();
  const letterMap = {'0':'О','8':'В','6':'С','4':'А'};
  const digitMap = {'О':'0','В':'8','З':'3','Е':'3','С':'5','Т':'7','А':'4','I':'1','L':'1'};
  for (let i=0; i <= compact.length - 4; i++) {
    const raw = compact.slice(i, i + 4).split('');
    const first = /[АВЕКМНОРСТУХ]/.test(raw[0]) ? raw[0] : letterMap[raw[0]];
    if (!first) continue;
    const digits = raw.slice(1).map(ch => /\d/.test(ch) ? ch : digitMap[ch]);
    if (digits.every(Boolean)) result.add(first + digits.join(''));
  }
  return [...result];
}
function saveLocalDb() {
  try { localStorage.setItem(DB_STORAGE_KEY, JSON.stringify({dbName, records})); } catch (_) {}
}
function loadLocalDb() {
  try {
    const saved = JSON.parse(localStorage.getItem(DB_STORAGE_KEY) || 'null');
    if (saved?.records?.length) { dbName = saved.dbName || 'Сохраненная база'; records = saved.records; }
  } catch (_) {}
}

function findByPrefixes(prefixes) {
  const wanted = prefixes.map(normalizePlate).map(x=>x.slice(0,4)).filter(x=>x.length===4);
  return records.filter(r=>r.plates.some(p=>wanted.some(x=>p.startsWith(x))))
    .sort((a,b)=>firstIndex(a,wanted)-firstIndex(b,wanted));
}
function firstIndex(record,wanted) { const i=wanted.findIndex(x=>record.plates.some(p=>p.startsWith(x))); return i<0?999:i; }
function rowToRecord(row) {
  const values = Array.from({length:5}, (_,i)=>row[i] == null ? '' : String(row[i]).trim());
  const plateCell = values[2];
  return { apartment:values[0], cars:values[1], plateCell, phones:values[3], owner:values[4], plates:plateCell.split(/[\s,;]+/).map(normalizePlate).filter(Boolean) };
}
function renderHome(message='') {
  if (typeof message !== 'string') message = '';
  app.innerHTML = `<section class="screen"><h1>АвтоПоиск</h1>
    <div class="card status"><strong>${records.length ? 'База подключена' : 'База данных не подключена'}</strong>
      <small>${dbName || 'Выберите Excel-файл для поиска'}</small>${records.length?`<small>Записей: ${records.length}</small>`:''}</div>
    ${message?`<div class="notice">${message}</div>`:''}
    <button class="primary action" id="photo">📷 <span>Сфотографировать номер</span></button>
    <button class="secondary action" id="manual">⌨ <span>Ввести номер вручную</span></button>
    <div class="spacer"></div>
    <button class="text-button action" id="choose">📁 <span>${records.length?'Обновить БД':'Подключить БД'}</span></button></section>`;
  $('#photo').onclick=()=>records.length?openCamera():chooseFile();
  $('#manual').onclick=renderManual; $('#choose').onclick=chooseFile;
}
function $(selector){return document.querySelector(selector);}
async function chooseFile() {
  const input=document.createElement('input'); input.type='file'; input.accept='.xlsx,.xls'; input.onchange=async()=>{
    const file=input.files[0]; if(!file)return;
    try { const data=await file.arrayBuffer(); const wb=XLSX.read(data,{type:'array'}); const ws=wb.Sheets[wb.SheetNames[0]]; records=XLSX.utils.sheet_to_json(ws,{header:1,defval:''}).map(rowToRecord).filter(r=>Object.values(r).some(Boolean)); dbName=file.name; saveLocalDb(); renderHome(); }
    catch(e){renderHome('Не удалось прочитать Excel-файл.');}
  }; input.click();
}
function renderManual() {
  app.innerHTML=`<section class="screen"><div class="header"><button class="icon-button" id="back">‹</button><h2>Ручной поиск</h2></div>
    <div class="field"><label for="plate">Государственный номер</label><input id="plate" maxlength="12" placeholder="А123ВС777" autocomplete="off"></div>
    <div class="hint">Можно ввести полный номер. Поиск выполняется по первым четырём символам, например А123.</div>
    <button class="primary action" id="find">Найти по номеру</button><div class="spacer"></div></section>`;
  $('#back').onclick=renderHome;
  $('#find').onclick=()=>showResults([$('#plate').value]);
  $('#plate').focus();
}
function info(label,value){return value?`<div class="info"><div class="label">${label}</div><div class="value">${escapeHtml(value)}</div></div>`:'';}
function escapeHtml(v){return String(v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#039;'}[c]));}
function showResults(rawPrefixes) {
  const prefixes=[...new Set(rawPrefixes.flatMap(prefixesFromText))];
  const found=findByPrefixes(prefixes);
  if(!found.length){ renderNotFound(prefixes.join(' · ')); return; }
  app.innerHTML=`<section class="screen"><div class="header"><button class="icon-button" id="back">‹</button><h2>Результат поиска</h2><button class="icon-button" id="new">📷</button></div><h2>Автомобиль найден</h2><div class="result-list">${found.map(record=>{
    const matched=record.plates.filter(p=>prefixes.some(x=>p.startsWith(x)));
    return `<article class="result-card"><div class="plate">${escapeHtml(matched.join(' · ')||record.plateCell)}</div>${info('Квартира',record.apartment)}${info('ФИО',record.owner)}${info('Автомобили',record.cars)}${info('Номера',record.plateCell)}${phoneHtml(record.phones)}</article>`;
  }).join('')}</div><button class="text-button action" id="manual">Ввести номер вручную</button></section>`;
  $('#back').onclick=renderHome; $('#new').onclick=openCamera; $('#manual').onclick=renderManual;
}
function phoneHtml(value){ if(!value)return ''; return `<div class="info"><div class="label">Телефоны</div>${phoneParts(value).map(phone=>`<div class="phone-row"><div class="value">${escapeHtml(phone)}</div><button class="copy" data-phone="${escapeHtml(phone)}">⧉</button></div>`).join('')}</div>`; }
function renderNotFound(number){app.innerHTML=`<section class="screen"><div class="header"><button class="icon-button" id="back">‹</button><h2>Результат поиска</h2><button class="icon-button" id="new">📷</button></div><div class="empty"><h2>Автомобиль не найден</h2><p>Номер ${escapeHtml(number||'')} отсутствует в базе</p></div><button class="text-button action" id="manual">Ввести номер вручную</button></section>`; $('#back').onclick=renderHome; $('#new').onclick=openCamera; $('#manual').onclick=renderManual;}
function cameraErrorMessage(error) {
  if (!window.isSecureContext) return 'Камера доступна только по HTTPS. Откройте ссылку, начинающуюся с https://.';
  if (!navigator.mediaDevices?.getUserMedia) return 'Этот браузер не предоставляет доступ к камере. Откройте приложение в Safari или Chrome.';
  if (error?.name === 'NotAllowedError' || error?.name === 'PermissionDeniedError') return 'Доступ к камере запрещен. Разрешите камеру для этого сайта в настройках браузера и нажмите «Повторить». ';
  if (error?.name === 'NotFoundError') return 'Камера не найдена на устройстве.';
  if (error?.name === 'NotReadableError') return 'Камера занята другим приложением. Закройте его и нажмите «Повторить». ';
  return `Не удалось открыть камеру${error?.name ? ` (${error.name})` : ''}. Проверьте разрешение камеры.`;
}
function openCamera(){
  app.innerHTML=`<section class="camera"><button class="icon-button" id="close">×</button><div class="camera-hint">Поместите номер в рамку</div><div id="camera-error" class="camera-error" hidden></div><video id="video" autoplay playsinline></video><div class="camera-controls"><button id="torch">◉ Фонарик</button><button class="capture" id="capture">●</button><button id="manualCamera">Вручную</button></div></section>`;
  $('#close').onclick=closeCamera; $('#manualCamera').onclick=()=>{closeCamera();renderManual();};
  const showError = error => {
    const box=$('#camera-error');
    box.hidden=false;
    box.innerHTML=`${escapeHtml(cameraErrorMessage(error))}<br><button id="retry-camera">Повторить</button>`;
    $('#retry-camera').onclick=()=>requestCamera();
  };
  const requestCamera = () => {
    if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) { showError(); return; }
    navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'}},audio:false})
      .then(stream=>{currentStream=stream; $('#video').srcObject=stream; $('#camera-error').hidden=true;})
      .catch(showError);
  };
  $('#torch').onclick=()=>{const track=currentStream?.getVideoTracks()[0]; if(!track)return; const cap=track.getCapabilities?.(); if(cap?.torch){track.applyConstraints({advanced:[{torch:!track.__torch}]}).then(()=>track.__torch=!track.__torch);} else showError({name:'TorchUnavailable'});};
  $('#capture').onclick=capturePhoto;
  requestCamera();
}
function closeCamera(){currentStream?.getTracks().forEach(t=>t.stop()); currentStream=null;}
function makeOcrCanvases(source) {
  const attempts = [source];
  const enhanced = document.createElement('canvas'); enhanced.width=source.width; enhanced.height=source.height;
  const ec=enhanced.getContext('2d'); ec.filter='grayscale(1) contrast(1.7)'; ec.drawImage(source,0,0);
  attempts.push(enhanced);
  const crop=document.createElement('canvas');
  const sx=Math.floor(source.width*.08), sy=Math.floor(source.height*.22), sw=Math.floor(source.width*.84), sh=Math.floor(source.height*.56);
  crop.width=sw*2; crop.height=sh*2; crop.getContext('2d').drawImage(source,sx,sy,sw,sh,0,0,crop.width,crop.height);
  attempts.push(crop);
  return attempts;
}
async function capturePhoto(){
  const video=$('#video'); const canvas=document.createElement('canvas'); canvas.width=video.videoWidth; canvas.height=video.videoHeight; canvas.getContext('2d').drawImage(video,0,0);
  const overlay=document.createElement('div'); overlay.className='processing'; overlay.innerHTML='<div class="processing-box"><div class="spinner"></div>Распознаю и ищу в базе…<br><small>Проверяю несколько вариантов изображения</small></div>'; document.body.append(overlay); $('#capture').disabled=true;
  try {
    const texts=[];
    for (const image of makeOcrCanvases(canvas)) {
      const result=await Tesseract.recognize(image,'eng',{logger:()=>{}});
      texts.push(result.data.text || '');
    }
    const exactPrefixes=[...new Set(texts.flatMap(prefixesFromText))];
    const repairedPrefixes=[...new Set(texts.flatMap(repairPrefixCandidates))];
    let prefixes=exactPrefixes;
    if (!prefixes.length || !findByPrefixes(prefixes).length) prefixes=[...new Set([...exactPrefixes,...repairedPrefixes])];
    closeCamera(); overlay.remove();
    if(prefixes.length) showResults(prefixes); else renderNotFound('номер не распознан');
  } catch(e){ overlay.remove(); alert(`Не удалось распознать номер${e?.message ? `: ${e.message}` : ''}. Попробуйте еще раз.`); $('#capture').disabled=false; }
}
document.addEventListener('click',e=>{const btn=e.target.closest('[data-phone]'); if(btn){navigator.clipboard?.writeText(btn.dataset.phone); btn.textContent='✓'; setTimeout(()=>btn.textContent='⧉',900);}});
if('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js');
loadLocalDb();
renderHome();
