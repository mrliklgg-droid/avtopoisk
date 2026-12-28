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
  return [...new Set([...compact.matchAll(/[АВЕКМНОРСТУХ]\d{3}(?:[АВЕКМНОРСТУХ]{2}\d{2,3})?/g)].map(m=>m[0].slice(0,4)))];
}
function phoneParts(value='') {
  return value.split(/\s+(?=(?:\+?7|8)\d)|[,;\n]+/).map(x=>x.trim()).filter(Boolean);
}
function repairPrefixCandidates(text) {
  const compact = normalizePlate(text.toUpperCase().replace(/[IL]/g,'1').replace(/S/g,'5').replace(/Z/g,'2'));
  if(compact.length<4)return [];
  const first=compact[0];
  const letter=/[АВЕКМНОРСТУХ]/.test(first)?first:{'0':'О','8':'В'}[first];
  const digitMap={'О':'0','В':'8','З':'3','Т':'7','А':'4'};
  const digits=compact.slice(1,4).replace(/\D/g,ch=>digitMap[ch]||'?');
  if(!letter || digits.includes('?'))return [];
  return [letter+digits];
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
  return { apartment:values[0], cars:values[1], plateCell, phones:values[3], owner:values[4], plates:normalizePlate(plateCell).match(/[АВЕКМНОРСТУХ]\d{3}(?:[АВЕКМНОРСТУХ]{2}\d{2,3})?/g)||[] };
}
function plateCount(){return new Set(records.flatMap(r=>r.plates)).size}
function dbBadge(){ return records.length ? `<div class="db-badge">● База подключена · ${escapeHtml(dbName || 'сохраненная база')} · номеров: ${plateCount()}</div>` : `<div class="db-badge muted">○ База не подключена</div>`; }
let storageWarning='', offline='Подготовка к работе без сети…', updateReady=false;
function localBase(value) {
  return new Promise((resolve,reject)=>{
    const req=indexedDB.open(DB_KEY,1);
    req.onupgradeneeded=()=>req.result.createObjectStore('files');
    req.onerror=req.onblocked=()=>reject(new Error('storage'));
    req.onsuccess=()=>{
      const db=req.result;
      const tx=db.transaction('files',value?'readwrite':'readonly');
      const files=tx.objectStore('files');
      const op=value?files.put(value,'current'):files.get('current');
      tx.oncomplete=()=>resolve(op.result);
      tx.onabort=()=>reject(tx.error);
      db.close();
    };
  });
}
async function loadLocalDb(){
  try{
    let saved=await localBase();
    if(!saved){
      saved=JSON.parse(localStorage.getItem(DB_STORAGE_KEY)||'null');
      if(saved?.records?.length){
        await localBase(saved);
        localStorage.removeItem(DB_STORAGE_KEY);
      }
    }
    if(saved){
      records=saved.records.filter(r=>r.plates.some(p=>prefixesFromText(p).length));
      dbName=saved.dbName;
    }
  }catch{storageWarning='Не удалось открыть хранилище. Проверьте настройки браузера.'}
  renderHome();
}
function renderHome(message=''){
  const connected=records.length>0;
  const installed=navigator.standalone || matchMedia('(display-mode: standalone)').matches;
  app.innerHTML=`<section class="screen home">
    <div class="brand"><img src="icon-192.png" width="46" alt=""><h1>АвтоПоиск</h1></div>
    <div class="card status"><strong>${connected?'База подключена':'Подключите базу'}</strong>
    <small>${connected?escapeHtml(dbName)+' · Номеров: '+plateCount():'Выберите Excel-файл со списком машин.'}</small>
    <button class="text-button" id="choose">${connected?'Обновить базу':'Выбрать Excel'}</button></div>
    <div role="status" class="notice">${escapeHtml(typeof message==='string'&&message||storageWarning)}</div>
    <button class="primary action" id="photo"><svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M2 7h5l2-3h6l2 3h5v13H2z"/><circle cx="12" cy="13" r="4"/></svg>Сфотографировать номер</button>
    <button class="secondary action" id="manual">Ввести номер вручную</button>
    <button class="text-button action" id="gallery">Выбрать фото</button>
    <div class="spacer"></div>
    ${installed?'':`<details><summary>Как установить приложение</summary>
    <p><b>iPhone</b> · Откройте страницу в Safari, нажмите «Поделиться» → «На экран Домой». Включите «Открывать как веб-приложение», если есть такой пункт, и нажмите «Добавить».</p>
    <p><b>Android</b> · В меню Chrome выберите «Добавить на главный экран» → «Установить».</p>
    <p>Откройте приложение с иконки и подключите Excel в нём. Дождитесь отметки «Готово к работе без сети».</p></details>`}
    <button id="update" class="primary" hidden>Обновить приложение</button>
    <small id="network" role="status"></small></section>`;
  $('#choose').onclick=chooseFile;
  for(const [id,action] of Object.entries({photo:openCamera,manual:renderManual,gallery:choosePhoto})){
    $('#'+id).disabled=!connected;
    $('#'+id).onclick=action;
  }
  refreshStatus();
}
function refreshStatus(){
  if(!$('#network'))return;
  $('#network').textContent='Версия 7 · '+offline;
  $('#update').hidden=!updateReady;
  $('#update').onclick=()=>location.reload();
}
function $(selector){return document.querySelector(selector);}
function chooseFile(){
  const input=document.createElement('input');
  input.type='file'; input.accept='.xlsx,.xls';
  input.onchange=async()=>{
    const file=input.files[0]; if(!file)return;
    let next;
    try{
      const wb=XLSX.read(await file.arrayBuffer(),{type:'array'});
      next=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:''})
        .map(rowToRecord).filter(r=>r.plates.length);
      if(!next.length)throw Error();
    }catch{return renderHome('Не нашёл номера в третьем столбце первого листа. Проверьте Excel-файл.')}
    try{
      await localBase({dbName:file.name,records:next});
    }catch{return renderHome('Не удалось сохранить файл. Проверьте свободное место и разрешения сайта.')}
    records=next; dbName=file.name; storageWarning='';
    try{localStorage.removeItem(DB_STORAGE_KEY)}catch{}
    navigator.storage?.persist?.().catch(()=>{});
    renderHome();
  };
  input.click();
}
function renderManual() {
  app.innerHTML=`<section class="screen">${dbBadge()}<div class="header"><button class="icon-button" id="back">‹</button><h2>Ручной поиск</h2></div>
    <div class="field"><label for="plate">Государственный номер</label><input id="plate" maxlength="12" placeholder="А123ВС777" autocomplete="off"></div>
    <div class="hint">Можно ввести полный номер. Поиск выполняется по первым четырём символам, например А123.</div>
    <button class="primary action" id="find">Найти по номеру</button><div class="spacer"></div></section>`;
  $('#back').onclick=renderHome;
  $('#find').onclick=()=>{
    const field=$('#plate');
    if(!prefixesFromText(field.value).length){field.setCustomValidity('Введите букву и три цифры');field.reportValidity();return}
    showResults([field.value]);
  };
  $('#plate').oninput=e=>e.target.setCustomValidity('');
  $('#plate').onkeydown=e=>{if(e.key==='Enter')$('#find').click()};
  $('#plate').focus();
}
function info(label,value){return value?`<div class="info"><div class="label">${label}</div><div class="value">${escapeHtml(value)}</div></div>`:'';}
function escapeHtml(v){return String(v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#039;'}[c]));}
function showResults(rawPrefixes,repaired=[]) {
  const prefixes=[...new Set(rawPrefixes.flatMap(prefixesFromText))];
  const found=findByPrefixes(prefixes);
  if(!found.length){ renderNotFound(prefixes.join(' · ')); return; }
  app.innerHTML=`<section class="screen">${dbBadge()}<div class="header"><button class="icon-button" id="back">‹</button><h2>Результат поиска</h2><button class="icon-button" id="new">📷</button></div><h2>${found.length>1?'Найдено записей: '+found.length:'Автомобиль найден'}</h2>${repaired.length?'<div class="notice">Возможное совпадение. Проверьте номер: '+repaired.join(', ')+'</div>':''}<div class="result-list">${found.map(record=>{
    const matched=record.plates.filter(p=>prefixes.some(x=>p.startsWith(x)));
    return `<article class="result-card"><div class="plate">${escapeHtml(matched.join(' · ')||record.plateCell)}</div>${info('Квартира',record.apartment)}${info('ФИО',record.owner)}${info('Автомобили',record.cars)}${info('Номера',record.plateCell)}${phoneHtml(record.phones)}</article>`;
  }).join('')}</div><button class="text-button action" id="manual">Ввести номер вручную</button></section>`;
  $('#back').onclick=renderHome; $('#new').onclick=openCamera; $('#manual').onclick=renderManual;
}
function phoneHtml(value){ if(!value)return ''; return `<div class="info"><div class="label">Телефоны</div>${phoneParts(value).map(phone=>`<div class="phone-row"><div class="value">${escapeHtml(phone)}</div><button class="copy" data-phone="${escapeHtml(phone)}">⧉</button></div>`).join('')}</div>`; }
function renderNotFound(number){app.innerHTML=`<section class="screen">${dbBadge()}<div class="header"><button class="icon-button" id="back">‹</button><h2>Результат поиска</h2><button class="icon-button" id="new">📷</button></div><div class="empty"><h2>${number?'Нет совпадений':'Номер не распознан'}</h2><p>${number?'Проверены первые символы: '+escapeHtml(number):'Поднесите камеру ближе и совместите номер с рамкой.'}</p></div><button class="text-button action" id="manual">Ввести номер вручную</button></section>`; $('#back').onclick=renderHome; $('#new').onclick=openCamera; $('#manual').onclick=renderManual;}
function cameraErrorMessage(error) {
  if (!window.isSecureContext) return 'Камера доступна только по HTTPS. Откройте ссылку, начинающуюся с https://.';
  if (!navigator.mediaDevices?.getUserMedia) return 'Этот браузер не предоставляет доступ к камере. Откройте приложение в Safari или Chrome.';
  if (error?.name === 'NotAllowedError' || error?.name === 'PermissionDeniedError') return 'Доступ к камере запрещен. Разрешите камеру для этого сайта в настройках браузера и нажмите «Повторить». ';
  if (error?.name === 'NotFoundError') return 'Камера не найдена на устройстве.';
  if (error?.name === 'NotReadableError') return 'Камера занята другим приложением. Закройте его и нажмите «Повторить». ';
  return `Не удалось открыть камеру${error?.name ? ` (${error.name})` : ''}. Проверьте разрешение камеры.`;
}
function openCamera(){
  app.innerHTML=`<section class="camera">${dbBadge()}<button class="icon-button" id="close">×</button><div class="camera-hint">Поместите номер в рамку</div><div id="camera-error" class="camera-error" hidden></div><div class="view"><video id="video" muted autoplay playsinline></video></div><div class="camera-controls"><button id="torch">◉ Фонарик</button><button class="capture" id="capture" disabled aria-label="Снять">●</button><button id="manualCamera">Вручную</button></div></section>`;
  const video=$('#video');
  video.onloadeddata=()=>{if(video.isConnected)$('#capture').disabled=false};
  $('#close').onclick=()=>{closeCamera();renderHome()}; $('#manualCamera').onclick=()=>{closeCamera();renderManual();};
  const showError = error => {
    if(!video.isConnected)return;
    const box=$('#camera-error');
    box.hidden=false;
    box.innerHTML=`${escapeHtml(cameraErrorMessage(error))}<br><button id="retry-camera">Повторить</button>`;
    $('#retry-camera').onclick=()=>requestCamera();
  };
  const requestCamera = () => {
    if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) { showError(); return; }
    navigator.mediaDevices.getUserMedia({video:{facingMode:{ideal:'environment'},width:{ideal:1920},height:{ideal:1080}},audio:false})
      .then(stream=>{if(!video.isConnected){stream.getTracks().forEach(t=>t.stop());return}
      currentStream=stream; $('#torch').disabled=!stream.getVideoTracks()[0].getCapabilities?.().torch; $('#video').srcObject=stream; $('#camera-error').hidden=true;})
      .catch(showError);
  };
  $('#torch').onclick=()=>{const track=currentStream?.getVideoTracks()[0]; if(!track)return; const cap=track.getCapabilities?.(); if(cap?.torch){track.applyConstraints({advanced:[{torch:!track.__torch}]}).then(()=>{track.__torch=!track.__torch;$('#torch').textContent=track.__torch?'Выключить':'Фонарик'}).catch(()=>$('#torch').disabled=true);} else showError({name:'TorchUnavailable'});};
  $('#capture').onclick=capturePhoto;
  requestCamera();
}
function closeCamera(){currentStream?.getTracks().forEach(t=>t.stop()); currentStream=null;}
document.addEventListener('click',e=>{const btn=e.target.closest('[data-phone]'); if(btn){navigator.clipboard?.writeText(btn.dataset.phone); btn.textContent='✓'; setTimeout(()=>btn.textContent='⧉',900);}});
function choosePhoto(){
  const input=document.createElement('input');
  input.type='file';input.accept='image/*';
  input.onchange=async()=>{
    if(!input.files.length)return;
    const url=URL.createObjectURL(input.files[0]);
    try{
      const img=new Image(); img.src=url; await img.decode();
      await scan(img,img.naturalWidth,img.naturalHeight);
    }catch{renderHome('Не удалось открыть фото. Выберите JPEG или PNG.')}
    finally{URL.revokeObjectURL(url)}
  };
  input.click();
}
function capturePhoto(){
  const video=$('#video');
  if(!video.videoWidth || video.readyState<2)return;
  scan(video,video.videoWidth,video.videoHeight);
}
function snapshot(source,w,h){
  const c=document.createElement('canvas'), scale=Math.min(1,1920/Math.max(w,h));
  c.width=Math.round(w*scale); c.height=Math.round(h*scale);
  c.getContext('2d').drawImage(source,0,0,c.width,c.height);
  return c;
}
function focusPlate(src,ratio,contrast){
  const w=src.width*ratio,h=Math.min(src.height,w*.29);
  const c=document.createElement('canvas');
  c.width=1080;c.height=Math.round(c.width*h/w);
  const ctx=c.getContext('2d');
  ctx.drawImage(src,(src.width-w)/2,(src.height-h)/2,w,h,0,0,c.width,c.height);
  if(contrast){
    const frame=ctx.getImageData(0,0,c.width,c.height),p=frame.data;
    let sum=0;
    for(let i=0;i<p.length;i+=4)sum+=p[i]*.3+p[i+1]*.6+p[i+2]*.1;
    const avg=sum/(p.length/4);
    for(let i=0;i<p.length;i+=4)p[i]=p[i+1]=p[i+2]=128+2*(p[i]*.3+p[i+1]*.6+p[i+2]*.1-avg);
    ctx.putImageData(frame,0,0);
  }
  return c;
}
async function scan(source,w,h){
  const overlay=document.createElement('div');
  overlay.className='processing';
  overlay.innerHTML='<div class="processing-box" role="status"><div class="spinner"></div>Ищу номер в базе…<p>Запускаю распознавание</p><button>Отмена</button></div>';
  document.body.append(overlay);
  let worker, timer, stopped=false;
  const finish=()=>{
    stopped=true;clearTimeout(timer);worker?.terminate();overlay.remove();
  };
  overlay.querySelector('button').onclick=()=>{finish();renderHome()};
  try{
    const src=snapshot(source,w,h);
    closeCamera();
    const base=new URL('./',location.href).href;
    const fail=()=>{if(!stopped){finish();renderHome('Ошибка распознавания. Проверьте готовность к работе без сети или введите номер вручную.')}};
    timer=setTimeout(fail,60000);
    worker=await Tesseract.createWorker('eng',1,{
      workerPath:base+'worker.min.js',corePath:base+'tesseract-core-lstm.wasm.js',
      langPath:base.slice(0,-1),gzip:false,cacheMethod:'none',workerBlobURL:false,errorHandler:fail
    });
    if(stopped){worker.terminate();return}
    const lines=[];
    for(const [i,mode] of ['7','7','11'].entries()){
      overlay.querySelector('p').textContent='Проверяю снимок · '+(i+1)+' из 3';
      await worker.setParameters({tessedit_pageseg_mode:mode,tessedit_char_whitelist:'ABEKMHOPCTYX0123456789ISZ',user_defined_dpi:'300'});
      const image=i===2?src:focusPlate(src,i?.82:1,i===1);
      const result=await worker.recognize(image);
      if(stopped)return;
      lines.push(...result.data.text.split(/\r?\n/));
    }
    const exact=[...new Set(lines.flatMap(prefixesFromText))];
    const repaired=[...new Set(lines.filter(l=>!/^[АВЕКМНОРСТУХ]\d{3}/.test(normalizePlate(l))).flatMap(repairPrefixCandidates))]
      .filter(x=>findByPrefixes([x]).length&&!exact.includes(x));
    if(exact.length||repaired.length)showResults([...exact,...repaired],repaired);
    else renderNotFound('');
  }catch{if(!stopped)renderHome('Не удалось обработать фото. Повторите снимок или введите номер вручную.')}
  finally{finish()}
}
async function prepareOffline(){
  try{
    const sw=navigator.serviceWorker;
    
    const check=()=>{
      if(sw.controller)sw.controller.postMessage('version');
    };
    sw.addEventListener('message',e=>{
      if(!e.data?.avtopoisk)return;
      updateReady=e.data.avtopoisk!==7;
      offline=updateReady?'Доступна новая версия':'Готово к работе без сети';
      refreshStatus();
    });
    sw.addEventListener('controllerchange',check);
    const reg=await sw.register('./sw.js',{updateViaCache:'none'});
    const watch=()=>{
      const worker=reg.installing;
      worker?.addEventListener('statechange',()=>{
        if(worker.state==='redundant'&&!updateReady){offline='Не удалось загрузить обновление';refreshStatus()}
      });
    };
    reg.addEventListener('updatefound',watch);watch();
    await sw.ready;check();
    
    addEventListener('online',()=>reg.update().catch(()=>{}));
    document.addEventListener('visibilitychange',()=>{if(!document.hidden&&navigator.onLine)reg.update().catch(()=>{})});
  }catch{offline='Автономный режим недоступен';refreshStatus()}
}
window.addEventListener('pagehide',()=>{if($('#video')){closeCamera();renderHome()}});
prepareOffline();
loadLocalDb();
