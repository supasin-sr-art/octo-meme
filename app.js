const $ = (s, root=document) => root.querySelector(s);
const $$ = (s, root=document) => [...root.querySelectorAll(s)];

const state = {
  files: { master:null, issue:null, daily:null, m190:null, sm:null, blacklist:null },
  autoMail72: { file:null, valid:0, invalid:0, duplicates:0, errors:[] },
  preflight: { status:'IDLE', fingerprint:'', files:[], errors:[], warnings:[] },
  engineReady:false,
  currentRunId: localStorage.getItem('blackwolf.currentRunId') || '',
  run:null,
  summary:null,
  page:1,
  pageSize:50,
  total:0,
  polling:null,
  settings:{language:'th',theme:'light',storageDir:''}
};

const REQUIRED_FILE_FIELDS=['master','issue','daily','m190'];
const EXCEL_EXTENSIONS=['.xlsx','.xlsm','.xls'];
const AUTO_MAIL_EXTENSIONS=['.txt'];
let preflightSequence=0;
let historyCountdownTimer=null;

const pageTitles = {
  th:{prepare:'เตรียมไฟล์และรัน',approval:'ตรวจผลและดาวน์โหลด',dashboard:'แดชบอร์ดผู้บริหาร',report:'รายงานผู้บริหาร',history:'ประวัติการรัน',settings:'การตั้งค่า'},
  en:{prepare:'Prepare & Run',approval:'Approval & Download',dashboard:'Executive Dashboard',report:'Executive Report',history:'Run History',settings:'Settings'}
};

const translations = {
  th:{
    settingsTitle:'Settings & System Information',settingsSubtitle:'ตั้งค่าภาษา ธีม การจัดเก็บไฟล์ การช่วยเหลือ และตรวจสอบสถานะระบบ',refreshStatus:'รีเฟรชสถานะ',
    languageTitle:'ภาษา',languageDesc:'เลือกภาษาหลักของเมนูและหน้าการตั้งค่า',themeTitle:'ธีมขาว–ดำ',themeDesc:'สลับระหว่างโหมดสว่างและโหมดมืด',lightTheme:'ขาว',darkTheme:'ดำ',
    supportTitle:'แจ้งปัญหา',supportDesc:'เปิดกลุ่ม LINE สำหรับแจ้งปัญหาและติดตามการแก้ไข',manualTitle:'ดาวน์โหลดคู่มือ PDF',manualWaiting:'รอเพิ่มไฟล์คู่มือ BLACKWOLF_User_Manual.pdf',manualButtonWaiting:'ยังไม่มีไฟล์คู่มือ',
    storageTitle:'เลือกจัดเก็บไฟล์',storageDesc:'ผลลัพธ์แต่ละ Run จะถูกคัดลอกไปยังโฟลเดอร์ที่เลือก โดยไม่ลบไฟล์ในระบบ',currentStorage:'โฟลเดอร์ปัจจุบัน',chooseFolder:'เลือกโฟลเดอร์',openFolder:'เปิดโฟลเดอร์',useDefault:'ใช้ค่าเริ่มต้น',storageNote:'ระบบจะสร้างโฟลเดอร์ BLACKWOLF_รหัสรัน ภายในตำแหน่งที่เลือกโดยอัตโนมัติ',
    statusTitle:'สถานะระบบ',statusDesc:'ตรวจสอบ Local Engine, Excel, พื้นที่จัดเก็บ, คู่มือ และงานที่กำลังรัน',engineLabel:'Local Engine',storageLabel:'พื้นที่จัดเก็บ',manualLabel:'คู่มือ PDF',activeRunLabel:'Run ที่กำลังทำงาน',
    systemInfoTitle:'ข้อมูลระบบ',systemInfoDesc:'รายละเอียดเวอร์ชันและการประมวลผล',importantTitle:'ข้อควรทราบ',importantDesc:'ปิดไฟล์ Excel ต้นฉบับก่อนเริ่มประมวลผล',importantText1:'ห้ามปิด Microsoft Excel ระหว่างประมวลผล และควรปิดไฟล์ Master กับเช็คสถานะ ISSUE ที่เปิดค้างอยู่ก่อนกด Run',importantText2:'ระบบไม่เขียนทับไฟล์ต้นฉบับ แต่สร้างไฟล์ฉบับอัปเดตและ Backup แยกออกมา',
    resetTitle:'รีเซ็ตโปรแกรม',resetDesc:'คืนค่าภาษาและธีม ล้างประวัติ Run และไฟล์ชั่วคราวของ BLACKWOLF เท่านั้น',resetWarning:'ไม่ลบไฟล์ Excel ต้นฉบับที่อยู่ภายนอกโปรแกรม แต่ Run ที่กำลังทำงานจะถูกหยุด',resetButton:'รีเซ็ตโปรแกรม'
  },
  en:{
    settingsTitle:'Settings & System Information',settingsSubtitle:'Configure language, theme, result storage, support, and system status.',refreshStatus:'Refresh status',
    languageTitle:'Language',languageDesc:'Choose the main language for navigation and settings.',themeTitle:'Light / Dark Theme',themeDesc:'Switch between light and dark display modes.',lightTheme:'Light',darkTheme:'Dark',
    supportTitle:'Report a problem',supportDesc:'Open the LINE support group for issue reporting and follow-up.',manualTitle:'Download PDF Manual',manualWaiting:'Waiting for BLACKWOLF_User_Manual.pdf to be added.',manualButtonWaiting:'Manual not available',
    storageTitle:'Result storage',storageDesc:'Each Run result will be copied to the selected folder without deleting internal files.',currentStorage:'Current folder',chooseFolder:'Choose folder',openFolder:'Open folder',useDefault:'Use default',storageNote:'The system creates a BLACKWOLF_RunID subfolder automatically.',
    statusTitle:'System status',statusDesc:'Check the Local Engine, Excel, storage, manual, and active Runs.',engineLabel:'Local Engine',storageLabel:'Storage',manualLabel:'PDF Manual',activeRunLabel:'Active Runs',
    systemInfoTitle:'System information',systemInfoDesc:'Version and processing details.',importantTitle:'Important',importantDesc:'Close source Excel files before processing.',importantText1:'Do not close Microsoft Excel during processing. Close the Master and ISSUE workbooks before starting a Run.',importantText2:'The system does not overwrite selected source files. Updated copies and backups are created separately.',
    resetTitle:'Reset program',resetDesc:'Restore language and theme defaults, then clear BLACKWOLF Run history and temporary files.',resetWarning:'Original Excel files outside BLACKWOLF are not deleted. Active Runs will be stopped.',resetButton:'Reset program'
  }
};

function currentLang(){return state.settings.language==='en'?'en':'th'}
function tr(key){return translations[currentLang()]?.[key]||translations.th[key]||key}
function applyLanguage(language){
  state.settings.language=language==='en'?'en':'th';
  document.documentElement.lang=state.settings.language;
  document.body.dataset.language=state.settings.language;
  document.querySelectorAll('[data-i18n]').forEach(el=>{const key=el.dataset.i18n;if(translations[state.settings.language]?.[key])el.textContent=translations[state.settings.language][key]});
  const navLabels={th:{prepare:'เตรียมไฟล์และรัน',approval:'ตรวจผลและดาวน์โหลด',dashboard:'แดชบอร์ดผู้บริหาร',report:'รายงานผู้บริหาร',history:'ประวัติการรัน',settings:'การตั้งค่า'},en:{prepare:'Prepare & Run',approval:'Approval & Download',dashboard:'Executive Dashboard',report:'Executive Report',history:'Run History',settings:'Settings'}};
  $$('.nav-item').forEach(btn=>{const label=$('b',btn);if(label)label.textContent=navLabels[state.settings.language][btn.dataset.page]||label.textContent});
  const active=$('.nav-item.active')?.dataset.page||'prepare';
  $('#topTitle').textContent=pageTitles[state.settings.language][active]||active;
  $$('[data-language]').forEach(btn=>btn.classList.toggle('active',btn.dataset.language===state.settings.language));
}
function applyTheme(theme){
  state.settings.theme=theme==='dark'?'dark':'light';
  document.body.dataset.theme=state.settings.theme;
  $$('[data-theme-value]').forEach(btn=>btn.classList.toggle('active',btn.dataset.themeValue===state.settings.theme));
}


function isRunActive(){return state.run?.status==='running'||state.run?.status==='queued';}

function showToast(message, ms=2800){
  const el=$('#toast'); el.textContent=message; el.classList.add('show');
  clearTimeout(showToast.t); showToast.t=setTimeout(()=>el.classList.remove('show'),ms);
}
function fmt(n){return new Intl.NumberFormat('th-TH').format(Number(n)||0)}
function money(n){return `${new Intl.NumberFormat('th-TH',{maximumFractionDigits:2}).format(Number(n)||0)} บาท`}
function esc(v){return String(v??'').replace(/[&<>'"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;',"'":'&#39;','"':'&quot;'}[c]))}
function setStatus(text, cls=''){
  const el=$('#globalStatus'); el.textContent=text; el.className='status-chip'+(cls?' '+cls:'');
}
function setPage(name){
  $$('.page').forEach(x=>x.classList.toggle('active',x.id===`page-${name}`));
  $$('.nav-item').forEach(x=>x.classList.toggle('active',x.dataset.page===name));
  $('#topTitle').textContent=pageTitles[currentLang()][name]||name;
  if(name==='dashboard') loadDashboard();
  if(name==='approval') renderApproval();
  if(name==='report') renderReport();
  if(name==='history') loadHistory();
  if(name==='settings') loadSystemStatus();
}

async function checkHealth(){
  try{
    const res=await fetch('/api/health'); const data=await res.json();
    state.engineReady=!!data.ready;
    $('#engineDot').classList.toggle('ok',state.engineReady);
    if(state.engineReady){
      $('#engineState').textContent=`Local Engine Ready · V${data.version}`;
    }else{
      const checks=data.checks||{}; const missing=[];
      if(!checks.windows)missing.push('Windows');
      if(!checks.powershell)missing.push('Windows PowerShell');
      if(!checks.excel)missing.push('Microsoft Excel Desktop');
      $('#engineState').textContent=missing.length?`ขาด: ${missing.join(', ')}`:'Engine unavailable';
    }
  }catch(e){
    state.engineReady=false; $('#engineState').textContent='Engine unavailable';
  }
  refreshReady();
}

function bindNavigation(){
  $$('.nav-item').forEach(btn=>btn.addEventListener('click',()=>setPage(btn.dataset.page)));
  $$('.nav-go-prepare').forEach(btn=>btn.addEventListener('click',()=>setPage('prepare')));
  $('#menuToggle').addEventListener('click',()=>document.body.classList.toggle('sidebar-collapsed'));
  $('#cancelRunBtn').addEventListener('click',cancelCurrentRun);
  $('#deleteRunBtn').addEventListener('click',deleteCurrentRun);
  $('#shutdownBtn').addEventListener('click',async()=>{
    if(!confirm('ต้องการปิด BLACKWOLF Web หรือไม่?')) return;
    try{await fetch('/api/shutdown',{method:'POST'});}catch{}
    document.body.innerHTML='<div style="font-family:Tahoma;padding:50px;text-align:center"><h2>ปิดระบบแล้ว</h2><p>สามารถปิดแท็บนี้ได้</p></div>';
  });
}

function assignFile(field,file){
  state.files[field]=file||null;
  const input=$(`#${field}Input`); const slot=input?.closest('.file-slot');
  if(slot)slot.classList.toggle('selected',!!file);
  const label=$(`#${field}Name`);
  if(label)label.textContent=file?`${file.name} · ${formatBytes(file.size)}`:(slot?.classList.contains('optional')?'ยังไม่เลือก':'เลือกไฟล์');
  const removeBtn=$(`[data-remove-file="${field}"]`);
  if(removeBtn)removeBtn.classList.toggle('hidden',!file);
  invalidatePreflight();
}
function removeSelectedFile(field){
  if(isRunActive()){showToast('กรุณาหยุดการรันก่อนเอาไฟล์ออก',4500);return;}
  assignFile(field,null);
  const input=$(`#${field}Input`);if(input)input.value='';
  refreshReady();showToast(`เอา ${fieldDisplay[field]||field} ออกจากรายการแล้ว`);
}
function normalizeFilename(filename=''){
  return String(filename).normalize('NFKC').toLowerCase().trim().replace(/\s+/g,' ');
}
function compactFilename(filename=''){return normalizeFilename(filename).replace(/[\s_-]+/g,'')}
function detectField(filename){
  const n=normalizeFilename(filename);const c=compactFilename(filename);const ext=(n.match(/\.[^.]+$/)||[''])[0];
  if(ext==='.txt'){
    const aliases=['auto-mail 7.2','auto mail 7.2','automail 7.2','auto_mail_7.2','auto-mail-7.2','etl','entry'];
    if(aliases.some(a=>n.includes(a)||c.includes(compactFilename(a))))return'autoMail72';
  }
  if(n.includes('เช็คกรมธรรม์ต่างด้าวที่ยังไม่ออก')||n.includes('pending policy master')||(n.includes('foreign worker')&&n.includes('master')))return'master';
  if(n.includes('เช็คสถานะ issue')||n.includes('issue status')||n.includes('check issue')||(n.includes('issue')&&n.includes('status')))return'issue';
  if(n.includes('รายงานงานประกันแรงงานต่างด้าว')||n.includes('foreign worker report')||n.includes('daily report'))return'daily';
  if(c.includes('m190027prd008premiumbypolicy')||n.includes('m190027_prd008_premium_by_policy')||n.includes('m190 premium')||n.includes('premium by policy')||(n.includes('m190')&&n.includes('premium')))return'm190';
  if(n.includes('ข้อมูลไม่สมบูรณ์')||n.includes('incomplete')||n.includes('sm data'))return'sm';
  if(n.includes('blacklist')||n.includes('black list'))return'blacklist';
  return'';
}
const fieldDisplay={master:'Master ล่าสุด',issue:'เช็คสถานะ ISSUE',daily:'Daily Report',m190:'M190 Premium by Policy',sm:'ข้อมูลไม่สมบูรณ์ / SM',blacklist:'Blacklist',autoMail72:'Auto-Mail 7.2'};


function getFileExtension(filename=''){
  return (String(filename).match(/\.[^.]+$/)||[''])[0].toLowerCase();
}
function setAutoMail72FileLabel(file=null){
  const label=$('#autoMail72FileLabel');
  if(!label)return;
  const text=file?`${file.name} · ${formatBytes(file.size)} `:'Import Auto-Mail 7.2.txt ';
  const textNode=[...label.childNodes].find(node=>node.nodeType===Node.TEXT_NODE);
  if(textNode)textNode.textContent=text;
  else label.insertBefore(document.createTextNode(text),label.firstChild);
}
function isLikelyAutoMail72Text(text=''){
  const value=String(text||'').replace(/^\uFEFF/,'');
  if(!value.trim())return true;
  const parsed=parseAutoMail72(value);
  if(parsed.valid.length>0)return true;
  return value.split(/\r?\n/).some(raw=>{
    const line=raw.trim();
    return /^\d+\.\d+\s*:/.test(line);
  });
}

async function processBulkFiles(fileList,source='ไฟล์'){
  const files=[...fileList].filter(f=>f&&f.name);
  if(!files.length){showToast('ไม่พบไฟล์ที่นำเข้ามา');return;}
  const grouped={master:[],issue:[],daily:[],m190:[],sm:[],blacklist:[],autoMail72:[]};
  const unmatched=[];
  for(const file of files){
    let field=detectField(file.name);
    if(!field&&getFileExtension(file.name)==='.txt'){
      try{
        const text=await file.text();
        if(isLikelyAutoMail72Text(text))field='autoMail72';
      }catch{}
    }
    if(field)grouped[field].push(file);else unmatched.push(file);
  }
  const assigned=[];const replaced=[];const duplicates=[];
  for(const field of Object.keys(grouped)){
    const choices=grouped[field];if(!choices.length)continue;
    choices.sort((a,b)=>(b.lastModified-a.lastModified)||(b.size-a.size)||a.name.localeCompare(b.name,'th'));
    const chosen=choices[0];
    if(choices.length>1)duplicates.push(`${fieldDisplay[field]}: เลือก ${chosen.name} จาก ${choices.length} ไฟล์`);
    if(field==='autoMail72'){
      await assignAutoMail72File(chosen);
      if(state.autoMail72.file)assigned.push([field,chosen.name]);
      continue;
    }
    const fileExt=(chosen.name.match(/\.[^.]+$/)||[''])[0].toLowerCase();
    if(!EXCEL_EXTENSIONS.includes(fileExt)){unmatched.push(chosen);continue;}
    if(state.files[field]&&state.files[field].name!==chosen.name)replaced.push(fieldDisplay[field]);
    assignFile(field,chosen);assigned.push([field,chosen.name]);
  }
  refreshReady();renderBulkDetection({assigned,unmatched,duplicates,replaced,source,total:files.length});
  const requiredCount=['master','issue','daily','m190'].filter(k=>state.files[k]).length;
  showToast(`แยกไฟล์อัตโนมัติแล้ว ${assigned.length} ประเภท · Required ${requiredCount}/4`,4500);
}

function renderBulkDetection({assigned=[],unmatched=[],duplicates=[],replaced=[],source='',total=0}){
  const box=$('#bulkDetection');
  const rows=[];
  if(assigned.length)rows.push(`<div class="detect-group ok"><strong>✓ จำแนกสำเร็จ ${assigned.length} ประเภท</strong>${assigned.map(([f,n])=>`<span><b>${esc(fieldDisplay[f])}</b>${esc(n)}</span>`).join('')}</div>`);
  if(duplicates.length)rows.push(`<div class="detect-group warn"><strong>⚠ พบหลายไฟล์ประเภทเดียวกัน</strong>${duplicates.map(x=>`<span>${esc(x)}</span>`).join('')}<small>ระบบเลือกไฟล์ที่แก้ไขล่าสุดให้อัตโนมัติ</small></div>`);
  if(unmatched.length)rows.push(`<div class="detect-group bad"><strong>! ไม่รู้จัก ${unmatched.length} ไฟล์</strong>${unmatched.slice(0,8).map(f=>`<span>${esc(f.name)}</span>`).join('')}${unmatched.length>8?`<small>และอีก ${unmatched.length-8} ไฟล์</small>`:''}</div>`);
  if(replaced.length)rows.push(`<div class="detect-note">แทนที่ไฟล์เดิม: ${esc(replaced.join(', '))}</div>`);
  if(!rows.length){box.classList.add('hidden');box.innerHTML='';return;}
  box.innerHTML=`<div class="detect-head"><span>${esc(source)} · รับมา ${fmt(total)} ไฟล์</span><button type="button" id="closeDetectionBtn">ซ่อนผล</button></div>${rows.join('')}`;
  box.classList.remove('hidden');$('#closeDetectionBtn')?.addEventListener('click',()=>box.classList.add('hidden'));
}

function clearOptionalFiles(){
  if(isRunActive()){showToast('กรุณาหยุดการรันก่อนล้างไฟล์',4500);return;}
  ['sm','blacklist'].forEach(field=>{assignFile(field,null);const input=$(`#${field}Input`);if(input)input.value='';});
  state.autoMail72.file=null;
  $('#autoMail72FileInput').value='';$('#autoMail72Input').value='';setAutoMail72FileLabel();validateAutoMail72();refreshReady();showToast('ล้างไฟล์ Optional และ Auto-Mail 7.2 แล้ว');
}
function clearAllFiles(){
  if(isRunActive()){showToast('กรุณาหยุดการรันก่อนล้างไฟล์',4500);return;}
  Object.keys(state.files).forEach(field=>{assignFile(field,null);const input=$(`#${field}Input`);if(input)input.value='';});
  state.autoMail72.file=null;
  $('#bulkFileInput').value='';$('#folderInput').value='';$('#autoMail72FileInput').value='';$('#autoMail72Input').value='';setAutoMail72FileLabel();validateAutoMail72();
  $('#bulkDetection').classList.add('hidden');$('#bulkDetection').innerHTML='';refreshReady();showToast('ล้างไฟล์ทั้งหมดแล้ว');
}

async function assignAutoMail72File(file){
  invalidatePreflight();
  if(!file){
    state.autoMail72.file=null;
    $('#autoMail72FileInput').value='';$('#autoMail72Input').value='';setAutoMail72FileLabel();validateAutoMail72(false);return false;
  }
  const ext=getFileExtension(file.name);
  if(!AUTO_MAIL_EXTENSIONS.includes(ext)){
    state.autoMail72.file=null;$('#autoMail72FileInput').value='';setAutoMail72FileLabel();
    showToast('Auto-Mail 7.2 รองรับเฉพาะไฟล์ .txt',5000);refreshReady();return false;
  }
  let text='';
  try{text=await file.text();}
  catch{
    state.autoMail72.file=null;$('#autoMail72FileInput').value='';setAutoMail72FileLabel();
    showToast('ไม่สามารถอ่านไฟล์ Auto-Mail 7.2 ได้',5000);refreshReady();return false;
  }
  if(!isLikelyAutoMail72Text(text)){
    state.autoMail72.file=null;$('#autoMail72FileInput').value='';setAutoMail72FileLabel();
    showToast('ไฟล์นี้ไม่พบรูปแบบข้อมูล Auto-Mail 7.2 ที่รองรับ',5500);refreshReady();return false;
  }
  state.autoMail72.file=file;
  $('#autoMail72Input').value=text;validateAutoMail72(false);setAutoMail72FileLabel(file);
  return true;
}

function bindFiles(){
  Object.keys(state.files).forEach(field=>{
    const input=$(`#${field}Input`); if(!input)return;
    input.addEventListener('change',()=>{
      if(isRunActive()){input.value='';showToast('กรุณาหยุดการรันก่อนเปลี่ยนไฟล์',4500);return;}
      assignFile(field,input.files[0]||null);refreshReady();
    });
  });
  $$('.file-remove').forEach(btn=>btn.addEventListener('click',e=>{e.preventDefault();e.stopPropagation();removeSelectedFile(btn.dataset.removeFile);}));
  $('#bulkFileInput').addEventListener('change',async e=>{if(isRunActive()){e.target.value='';showToast('กรุณาหยุดการรันก่อนเปลี่ยนไฟล์',4500);return;}await processBulkFiles(e.target.files,'เลือกไฟล์ทั้งหมด');e.target.value='';});
  $('#folderInput').addEventListener('change',async e=>{if(isRunActive()){e.target.value='';showToast('กรุณาหยุดการรันก่อนเปลี่ยนไฟล์',4500);return;}await processBulkFiles(e.target.files,'เลือกทั้งโฟลเดอร์');e.target.value='';});
  $('#clearOptionalBtn').addEventListener('click',clearOptionalFiles);
  $('#clearFilesBtn').addEventListener('click',clearAllFiles);
  const zone=$('#bulkDropZone');
  zone.addEventListener('click',()=>{if(isRunActive()){showToast('กรุณาหยุดการรันก่อนเปลี่ยนไฟล์',4500);return;}$('#bulkFileInput').click();});
  zone.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();$('#bulkFileInput').click();}});
  ['dragenter','dragover'].forEach(type=>zone.addEventListener(type,e=>{e.preventDefault();e.stopPropagation();zone.classList.add('dragging');if(e.dataTransfer)e.dataTransfer.dropEffect='copy';}));
  ['dragleave','dragend'].forEach(type=>zone.addEventListener(type,e=>{e.preventDefault();e.stopPropagation();zone.classList.remove('dragging');}));
  zone.addEventListener('drop',async e=>{e.preventDefault();e.stopPropagation();zone.classList.remove('dragging');if(isRunActive()){showToast('กรุณาหยุดการรันก่อนเปลี่ยนไฟล์',4500);return;}await processBulkFiles(e.dataTransfer.files,'ลากและวาง');});
  window.addEventListener('dragover',e=>e.preventDefault());
  window.addEventListener('drop',e=>{if(!zone.contains(e.target))e.preventDefault();});
}
function formatBytes(bytes){
  if(bytes<1024)return `${bytes} B`; if(bytes<1024**2)return `${(bytes/1024).toFixed(1)} KB`; return `${(bytes/1024**2).toFixed(1)} MB`;
}

function parseAutoMail72(text){
  const valid=[], invalid=[], counts=new Map();
  String(text||'').replace(/^\uFEFF/,'').split(/\r?\n/).forEach((raw,i)=>{
    const line=raw.trim(); if(!line)return;
    const m=line.match(/^\s*(\d+)\.(\d+):([^:]+):(.+?)\s*$/);
    if(!m){invalid.push({line:i+1,text:raw,reason:'ต้องเป็น No.PropID:Policy:Group'});return;}
    const rec={no:Number(m[1]),propId:m[2],policy:m[3].trim(),group:m[4].trim()};
    if(!rec.policy||!rec.group){invalid.push({line:i+1,text:raw,reason:'Policy และ Group ห้ามว่าง'});return;}
    valid.push(rec); counts.set(rec.propId,(counts.get(rec.propId)||0)+1);
  });
  const dups=[...counts.entries()].filter(([,c])=>c>1);
  return {valid,invalid,duplicates:dups.reduce((s,[,c])=>s+c-1,0),dupIds:dups.map(([id])=>id)};
}
function validateAutoMail72(shouldInvalidate=true){
  const r=parseAutoMail72($('#autoMail72Input').value);
  state.autoMail72={...state.autoMail72,valid:r.valid.length,invalid:r.invalid.length,duplicates:r.duplicates,errors:r.invalid};
  $('#autoMail72Valid').textContent=fmt(r.valid.length);$('#autoMail72Invalid').textContent=fmt(r.invalid.length);$('#autoMail72Dup').textContent=fmt(r.duplicates);$('#autoMail72Chip').textContent=`${fmt(r.valid.length)} ROWS`;
  const ok=r.invalid.length===0&&r.duplicates===0;
  $('#autoMail72Message').textContent=r.valid.length===0?'Auto-Mail 7.2 ว่างได้':ok?'รูปแบบ Auto-Mail 7.2 ถูกต้อง':'กรุณาแก้ Auto-Mail 7.2 ก่อนรัน';
  const box=$('#autoMail72Errors');
  if(!ok){box.classList.remove('hidden');box.innerHTML=[...r.invalid.slice(0,10).map(x=>`<div>บรรทัด ${x.line}: ${esc(x.reason)} — ${esc(x.text)}</div>`),r.dupIds.length?`<div>PropID ซ้ำ: ${esc(r.dupIds.join(', '))}</div>`:''].join('');}
  else{box.classList.add('hidden');box.innerHTML='';}
  if(shouldInvalidate)invalidatePreflight();
  refreshReady(); return ok;
}
function clearAutoMail72FileAssociation(){
  state.autoMail72.file=null;
  $('#autoMail72FileInput').value='';
  setAutoMail72FileLabel();
}
function bindAutoMail72(){
  $('#autoMail72Input').addEventListener('input',()=>{clearAutoMail72FileAssociation();validateAutoMail72();});
  $('#autoMail72FileInput').addEventListener('change',async e=>{const f=e.target.files[0];if(f)await assignAutoMail72File(f);});
  $('#pasteAutoMail72Btn').addEventListener('click',async()=>{try{$('#autoMail72Input').value=await navigator.clipboard.readText();clearAutoMail72FileAssociation();validateAutoMail72();}catch{showToast('เบราว์เซอร์ไม่อนุญาต Clipboard กรุณากด Ctrl+V ในช่อง Auto-Mail 7.2');}});
  $('#clearAutoMail72Btn').addEventListener('click',()=>{clearAutoMail72FileAssociation();$('#autoMail72Input').value='';validateAutoMail72();});
}

function currentPreflightFingerprint(){
  const files=Object.entries(state.files).map(([field,file])=>[field,file?`${file.name}|${file.size}|${file.lastModified}`:'']);
  const autoMailFile=state.autoMail72.file?`${state.autoMail72.file.name}|${state.autoMail72.file.size}|${state.autoMail72.file.lastModified}`:'';
  return JSON.stringify({files,autoMailFile,autoMailText:$('#autoMail72Input')?.value||''});
}
function hasCurrentPassedPreflight(){
  return state.preflight.status==='PASSED'&&state.preflight.fingerprint===currentPreflightFingerprint();
}
function invalidatePreflight(){
  const hadResult=!['IDLE','STALE'].includes(state.preflight.status);
  preflightSequence+=1;
  state.preflight={status:hadResult?'STALE':'IDLE',fingerprint:'',files:[],errors:[],warnings:[]};
  renderPreflightResult();
}
function preflightIcon(status){return status==='PASSED'?'✓':status==='NOT_PROVIDED'?'–':'!'}
function normalizePreflightMessages(items=[]){
  return (Array.isArray(items)?items:[]).map(item=>typeof item==='string'?{message:item}:item||{});
}
function normalizePreflightFiles(files){
  if(Array.isArray(files))return files;
  if(files&&typeof files==='object')return Object.entries(files).map(([field,value])=>({...value,field:value?.field||field}));
  return [];
}
function normalizePreflightResponse(data={}){
  const canRun=Boolean(data.canRun??data.ready);
  const rawStatus=String(data.status||(canRun?'PASSED':'FAILED')).toUpperCase();
  return {
    status:canRun?'PASSED':(rawStatus==='PASSED'?'FAILED':rawStatus),
    canRun,
    files:normalizePreflightFiles(data.files),
    errors:normalizePreflightMessages(data.errors),
    warnings:normalizePreflightMessages(data.warnings),
    checkedAt:data.checkedAt||null
  };
}
function renderPreflightMessageList(items=[],kind='warning'){
  return normalizePreflightMessages(items).map(item=>`<small class="preflight-${kind}">${kind==='error'?'✕':'⚠'} ${esc(item.message||item.code||'')}</small>`).join('');
}
function renderPreflightResult(){
  const box=$('#preflightResult');if(!box)return;
  const p=state.preflight;
  if(p.status==='IDLE'){box.classList.add('hidden');box.innerHTML='';return;}
  if(p.status==='STALE'){
    box.className='preflight-result stale';
    box.innerHTML='<div class="preflight-summary"><strong>ต้องตรวจสอบไฟล์ใหม่</strong><span>ไฟล์หรือข้อมูล Auto-Mail 7.2 มีการเปลี่ยนแปลง ผล Preflight เดิมจึงถูกยกเลิก</span></div>';
    return;
  }
  if(p.status==='CHECKING'){
    box.className='preflight-result checking';
    box.innerHTML='<div class="preflight-summary"><strong>กำลังตรวจ Workbook, Sheet และ Header...</strong><span>ระบบเปิดไฟล์แบบ Read-only และไม่เริ่ม Workflow</span></div>';
    return;
  }
  const files=normalizePreflightFiles(p.files).map(file=>{
    const warnings=renderPreflightMessageList(file.warnings,'warning');
    const errors=renderPreflightMessageList(file.errors,'error');
    const details=[
      file.fileName?`ไฟล์: ${file.fileName}`:'',
      (file.selectedSheet||file.sheetName)?`Sheet: ${file.selectedSheet||file.sheetName}`:'',
      file.headerRow?`Header row: ${file.headerRow}`:'',
      file.matchedHeaders?.length?`พบ: ${file.matchedHeaders.join(', ')}`:'',
      file.missingHeaders?.length?`ขาด: ${file.missingHeaders.join(', ')}`:'',
      file.extraHeaders?.length?`เพิ่มเติม: ${file.extraHeaders.join(', ')}`:''
    ].filter(Boolean).join(' · ');
    return `<article class="preflight-file ${esc(String(file.status||'').toLowerCase())}"><b>${preflightIcon(file.status)}</b><div><strong>${esc(file.displayName||fieldDisplay[file.field]||file.field||'ไฟล์')}</strong><span>${esc(file.message||'')}</span>${details?`<em>${esc(details)}</em>`:''}${errors}${warnings}</div></article>`;
  }).join('');
  const globalErrors=renderPreflightMessageList(p.errors,'error');
  const globalWarnings=renderPreflightMessageList(p.warnings,'warning');
  const passed=p.status==='PASSED';
  box.className=`preflight-result ${passed?'passed':'failed'}`;
  box.innerHTML=`<div class="preflight-summary"><strong>${passed?'Preflight ผ่าน — พร้อม Run':'Preflight ไม่ผ่าน — ยังไม่อนุญาตให้ Run'}</strong><span>${passed?'Workbook Structure และ Header ถูกต้องตาม Workflow':'แก้รายการที่ไม่ผ่านแล้วตรวจใหม่อีกครั้ง'}</span>${globalErrors}${globalWarnings}</div><div class="preflight-file-grid">${files}</div>`;
}
function buildWorkflowForm(includeAutoMailFile=false){
  const form=new FormData();
  Object.entries(state.files).forEach(([field,file])=>{if(file)form.append(field,file,file.name)});
  const text=$('#autoMail72Input').value.trim();
  form.append('autoMail72Text',text);
  form.append('etlText',text);
  if(includeAutoMailFile&&state.autoMail72.file)form.append('autoMail72',state.autoMail72.file,state.autoMail72.file.name);
  return form;
}
async function runPreflight(){
  if(!validateAutoMail72(false))return;
  const missing=REQUIRED_FILE_FIELDS.filter(field=>!state.files[field]);
  if(missing.length){showToast(`ยังขาดไฟล์ Required: ${missing.map(field=>fieldDisplay[field]).join(', ')}`,5500);refreshReady();return;}
  if(!state.engineReady){showToast('Local Engine ยังไม่พร้อมตรวจ Preflight',4500);return;}
  const requestId=++preflightSequence;
  const requestFingerprint=currentPreflightFingerprint();
  state.preflight={status:'CHECKING',fingerprint:requestFingerprint,files:[],errors:[],warnings:[]};
  renderPreflightResult();refreshReady();setStep(3);setStatus('VALIDATING','running');
  try{
    const response=await fetch('/api/preflight',{method:'POST',body:buildWorkflowForm(true)});
    const data=await response.json();
    if(requestId!==preflightSequence)return;
    if(!response.ok||data.ok===false)throw new Error(data.error||data.message||'ตรวจ Preflight ไม่สำเร็จ');
    if(requestFingerprint!==currentPreflightFingerprint()){
      state.preflight={status:'STALE',fingerprint:'',files:[],errors:[],warnings:[]};
      renderPreflightResult();refreshReady();showToast('ชุดไฟล์ถูกเปลี่ยนระหว่างตรวจ กรุณาตรวจ Preflight ใหม่',5000);return;
    }
    const normalized=normalizePreflightResponse(data);
    state.preflight={status:normalized.status,fingerprint:normalized.canRun?requestFingerprint:'',files:normalized.files,errors:normalized.errors,warnings:normalized.warnings,checkedAt:normalized.checkedAt};
    renderPreflightResult();refreshReady();
    showToast(normalized.canRun?'Preflight ผ่าน พร้อม Run Workflow':'Preflight ไม่ผ่าน กรุณาตรวจรายการสีแดง',normalized.canRun?3500:6000);
  }catch(error){
    if(requestId!==preflightSequence)return;
    state.preflight={status:'FAILED',fingerprint:'',files:[],errors:[{code:'PREFLIGHT_REQUEST_FAILED',message:error.message}],warnings:[]};
    renderPreflightResult();refreshReady();showToast(error.message||'ตรวจ Preflight ไม่สำเร็จ',6000);
  }
}

function setCheck(key,status,detail){
  const row=$(`[data-check="${key}"]`); if(!row)return;
  row.classList.remove('ok','bad'); if(status)row.classList.add(status);
  $('small',row).textContent=detail;
}
function refreshReady(){
  const missing=REQUIRED_FILE_FIELDS.filter(k=>!state.files[k]);
  setCheck('files',missing.length?'':'ok',missing.length?`ยังขาด: ${missing.map(k=>fieldDisplay[k]||k).join(', ')}`:'ไฟล์ Required ครบ 4 รายการ');
  const autoMailOk=state.autoMail72.invalid===0&&state.autoMail72.duplicates===0;
  setCheck('autoMail72',autoMailOk?'ok':'bad',state.autoMail72.valid===0?'Auto-Mail 7.2 ว่าง — ระบบจะใช้ข้อมูลจาก M190 เท่านั้น':autoMailOk?`Auto-Mail 7.2 ผ่าน ${fmt(state.autoMail72.valid)} รายการ`:'Auto-Mail 7.2 มีบรรทัดผิดหรือ PropID ซ้ำ');
  setCheck('engine',state.engineReady?'ok':'bad',state.engineReady?'Local Engine พร้อมใช้งาน':'ไม่พบ Local Engine');
  const selectionReady=missing.length===0&&autoMailOk&&state.engineReady;
  const preflightPassed=selectionReady&&hasCurrentPassedPreflight();
  const preflightDetail=state.preflight.status==='CHECKING'?'กำลังตรวจ Workbook':preflightPassed?'Workbook, Sheet และ Header ผ่าน':state.preflight.status==='FAILED'?'Preflight ไม่ผ่าน':state.preflight.status==='STALE'?'ไฟล์เปลี่ยน — ต้องตรวจใหม่':'ยังไม่ได้ตรวจ Preflight';
  setCheck('preflight',preflightPassed?'ok':state.preflight.status==='FAILED'?'bad':'',preflightDetail);
  setCheck('ready',preflightPassed?'ok':'',preflightPassed?'พร้อม Run Workflow':'ต้องผ่าน Preflight ก่อน');
  $('#preflightBtn').disabled=!selectionReady||state.preflight.status==='CHECKING'||isRunActive();
  $('#runBtn').disabled=!preflightPassed||isRunActive();
  const terminalStatus=['completed','failed','cancelled'].includes(state.run?.status);
  if(!isRunActive()&&!terminalStatus){
    if(preflightPassed)setStatus('READY','ready');
    else if(state.preflight.status!=='CHECKING')setStatus('WAITING');
  }
}

async function startRun(){
  if(!validateAutoMail72(false))return;
  if(!hasCurrentPassedPreflight()){showToast('กรุณาตรวจ Preflight ให้ผ่านก่อน Run',5000);refreshReady();return;}
  const form=buildWorkflowForm(false);
  $('#runBtn').disabled=true; $('#cancelRunBtn').disabled=false; $('#deleteRunBtn').disabled=true; $('#progressPanel').classList.remove('hidden'); $('#logBox').textContent='';
  setStatus('RUNNING','running'); setProgress(3,'กำลังส่งไฟล์เข้า Local Engine'); setStep(4);
  try{
    const res=await fetch('/api/run',{method:'POST',body:form}); const data=await res.json();
    if(!res.ok||!data.ok)throw new Error(data.error||'เริ่ม Workflow ไม่สำเร็จ');
    state.currentRunId=data.runId; localStorage.setItem('blackwolf.currentRunId',data.runId); $('#currentRunLabel').textContent=data.runId;
    pollRun(data.runId);
  }catch(e){setStatus('FAILED','failed');setProgress(100,'เริ่ม Workflow ไม่สำเร็จ');showToast(e.message,5000);refreshReady();}
}
function setProgress(p,msg){$('#progressPercent').textContent=`${p}%`;$('#progressBar').style.width=`${p}%`;$('#progressMessage').textContent=msg;}
async function cancelCurrentRun(){
  if(!state.currentRunId)return;
  if(!confirm('ต้องการหยุดการรันนี้หรือไม่? ระบบจะปิด Excel Engine ของ Run นี้'))return;
  const btn=$('#cancelRunBtn');btn.disabled=true;
  try{
    const res=await fetch(`/api/cancel?id=${encodeURIComponent(state.currentRunId)}`,{method:'POST'});
    const data=await res.json();
    if(!res.ok||!data.ok)throw new Error(data.error||'หยุดการรันไม่สำเร็จ');
    setProgress(state.run?.progress||18,'กำลังหยุด Excel Engine');
    showToast('ส่งคำสั่งหยุดแล้ว');
  }catch(e){showToast(e.message||'หยุดการรันไม่สำเร็จ',5000);btn.disabled=false;}
}
async function deleteCurrentRun(){
  if(!state.currentRunId)return;
  if(isRunActive()){showToast('Run กำลังทำงาน กรุณากดหยุดก่อน',4500);return;}
  if(!confirm('ต้องการล้างข้อมูล Run นี้หรือไม่? ไฟล์ผลลัพธ์และประวัติของ Run นี้จะถูกลบ แต่ไฟล์ต้นฉบับในเครื่องจะไม่ถูกลบ'))return;
  const btn=$('#deleteRunBtn');btn.disabled=true;
  try{
    const res=await fetch(`/api/delete-run?id=${encodeURIComponent(state.currentRunId)}`,{method:'POST'});const data=await res.json();
    if(!res.ok||!data.ok)throw new Error(data.error||'ล้าง Run ไม่สำเร็จ');
    clearInterval(state.polling);state.currentRunId='';state.run=null;state.summary=null;localStorage.removeItem('blackwolf.currentRunId');$('#currentRunLabel').textContent='-';
    $('#progressPanel').classList.add('hidden');$('#logBox').textContent='';setProgress(0,'กำลังเตรียม...');setStatus('WAITING');refreshReady();showToast('ล้างข้อมูล Run แล้ว');
  }catch(e){showToast(e.message||'ล้าง Run ไม่สำเร็จ',5000);btn.disabled=false;}
}
function setStep(n){$$('.step').forEach((el,i)=>{el.classList.toggle('active',i+1===n);el.classList.toggle('done',i+1<n)});}
async function pollRun(id){
  clearInterval(state.polling);
  const tick=async()=>{
    try{
      const res=await fetch(`/api/status?id=${encodeURIComponent(id)}`); const run=await res.json(); state.run=run;
      setProgress(run.progress||0,run.message||'กำลังประมวลผล'); $('#logBox').textContent=(run.logs||[]).join('\n'); $('#logBox').scrollTop=$('#logBox').scrollHeight;
      if(run.status==='completed'){
        clearInterval(state.polling);$('#cancelRunBtn').disabled=true;$('#deleteRunBtn').disabled=false;setStatus('COMPLETED','ready');setStep(5);state.summary=run.summary;showToast('ประมวลผลสำเร็จ!');refreshReady();renderApproval();await loadDashboard();renderReport();
      }else if(run.status==='failed'){
        clearInterval(state.polling);$('#cancelRunBtn').disabled=true;$('#deleteRunBtn').disabled=false;setStatus('FAILED','failed');setStep(3);showToast(run.error||'ประมวลผลไม่สำเร็จ',7000);refreshReady();
      }else if(run.status==='cancelled'){
        clearInterval(state.polling);$('#cancelRunBtn').disabled=true;$('#deleteRunBtn').disabled=false;setStatus('CANCELLED','failed');setStep(3);showToast('หยุดการรันแล้ว',4500);refreshReady();
      }
    }catch(e){console.error(e)}
  };
  await tick(); state.polling=setInterval(tick,1200);
}

function downloadFile(key){
  if(!state.currentRunId){showToast('ยังไม่มีผลลัพธ์');return;}
  location.href=`/api/download?id=${encodeURIComponent(state.currentRunId)}&file=${encodeURIComponent(key)}`;
}
async function saveResultsToFolder(){
  if(!state.currentRunId){showToast('ยังไม่มีผลลัพธ์');return;}
  if(!$('#approvalCheck').checked){showToast('กรุณาติ๊กยืนยันว่าตรวจสอบ KPI แล้ว');return;}
  if(!window.showDirectoryPicker){showToast('เบราว์เซอร์นี้ยังไม่รองรับการบันทึกลงโฟลเดอร์ กรุณาใช้ปุ่มดาวน์โหลดไฟล์ด้านบน',5500);return;}
  try{
    const dir=await window.showDirectoryPicker({mode:'readwrite'});
    const files=[
      ['master','เช็คกรมธรรม์ต่างด้าวที่ยังไม่ออก V.2.5.3.xlsx'],
      ['issue','เช็คสถานะ ISSUE.xlsx'],
      ['csv','Pending_Detail.csv'],['audit','Audit_Report.txt'],['summary','summary.txt']
    ];
    for(const [key,name] of files){
      const res=await fetch(`/api/download?id=${encodeURIComponent(state.currentRunId)}&file=${encodeURIComponent(key)}`);
      if(!res.ok)throw new Error(`บันทึก ${name} ไม่สำเร็จ`);
      const handle=await dir.getFileHandle(name,{create:true});const writable=await handle.createWritable();await writable.write(await res.blob());await writable.close();
    }
    showToast('บันทึกผลลัพธ์ลงโฟลเดอร์สำเร็จ',5000);
  }catch(e){if(e?.name!=='AbortError')showToast(e.message||'บันทึกไฟล์ไม่สำเร็จ',5500);}
}
function bindDownloads(){
  document.addEventListener('click',e=>{const btn=e.target.closest('.download-btn');if(btn)downloadFile(btn.dataset.file)});
  $('#openOutputBtn').addEventListener('click',async()=>{if(!state.currentRunId)return;const r=await fetch(`/api/open-output?id=${encodeURIComponent(state.currentRunId)}`);const d=await r.json();if(d.path)showToast(`เปิดโฟลเดอร์: ${d.path}`)});
  $('#saveFolderBtn').addEventListener('click',saveResultsToFolder);
}
function renderApproval(){
  const ready=state.run?.status==='completed'||state.summary;
  $('#approvalEmpty').classList.toggle('hidden',!!ready); $('#approvalContent').classList.toggle('hidden',!ready);
  if(!ready)return;
  const s=state.summary||{};const metrics=[
    ['Daily Report',summaryNum(s,'ReportRowsAfterDateStatusFilter')],['M190 PropID',summaryNum(s,'M190PropIdRows')],
    ['Auto-Mail 7.2 PropID',getAutoMail72PropIdRows(s)],['ออกแล้ว ตัดออก',summaryNum(s,'IssuedRowsRemoved')],
    ['Pending เข้า Master',summaryNum(s,'PendingRowsWrittenToData')],['Data เข้า ISSUE',summaryNum(s,'IssueDataRowsWritten')],['Check เข้า ISSUE',summaryNum(s,'IssueCheckRowsWritten')]
  ];
  $('#approvalReconcile').innerHTML=metrics.map(([k,v])=>`<div><span>${esc(k)}</span><strong>${fmt(v)}</strong></div>`).join('');
}

async function loadCurrentRun(){
  if(!state.currentRunId)return;
  try{
    const r=await fetch(`/api/status?id=${encodeURIComponent(state.currentRunId)}`); if(!r.ok)return;
    const run=await r.json();state.run=run;state.summary=run.summary||null;$('#currentRunLabel').textContent=run.id;
    if(run.status==='running'||run.status==='queued'){setPage('prepare');$('#progressPanel').classList.remove('hidden');$('#deleteRunBtn').disabled=true;pollRun(run.id)}
    else if(run.status==='completed'){setStatus('COMPLETED','ready');$('#deleteRunBtn').disabled=false;renderApproval();loadDashboard();renderReport()}
    else if(run.status==='failed'){setStatus('FAILED','failed');$('#deleteRunBtn').disabled=false}
    else if(run.status==='cancelled'){setStatus('CANCELLED','failed');$('#deleteRunBtn').disabled=false}
  }catch{}
}

async function loadDashboard(){
  if(!state.currentRunId){showDashboardEmpty();return;}
  const q=new URLSearchParams({id:state.currentRunId,page:String(state.page),pageSize:String(state.pageSize),search:$('#searchInput')?.value||'',status:$('#statusFilter')?.value||'all'});
  try{
    const res=await fetch(`/api/result?${q}`); if(!res.ok){showDashboardEmpty();return;}
    const data=await res.json(); state.summary=data.summary||{}; state.total=data.total||0;
    $('#dashboardEmpty').classList.add('hidden');$('#dashboardContent').classList.remove('hidden');renderSummary(data.summary||{});renderRows(data.rows||[]);renderReport();
  }catch{showDashboardEmpty()}
}
function showDashboardEmpty(){$('#dashboardEmpty').classList.remove('hidden');$('#dashboardContent').classList.add('hidden')}
function summaryNum(s,k){return Number((s||{})[k]||0)}
function getAutoMail72PropIdRows(summary={}){return Number(summary.AutoMail72PropIdRows??summary.EtlPropIdRows??0)}
function renderSummary(s){
  $('#kpiPending').textContent=fmt(summaryNum(s,'PendingPolicies'));$('#kpiIncomplete').textContent=fmt(summaryNum(s,'IncompletePolicies'));$('#kpiOverdue').textContent=fmt(summaryNum(s,'OverduePolicies'));$('#kpiBlacklist').textContent=fmt(summaryNum(s,'BlacklistPolicies'));$('#kpiMenuE').textContent=fmt(summaryNum(s,'MenuEPolicies'));
  $('#sumPremium').textContent=money(summaryNum(s,'TotalPremium'));$('#sumPolicies').textContent=fmt(summaryNum(s,'TotalPolicies'));$('#sumRows').textContent=fmt(summaryNum(s,'TotalRows'));$('#sumValidation').textContent=s.ValidationStatus||'-';
  $('#sumDateRange').textContent=(s.DateStart&&s.DateEnd)?`${s.DateStart} ถึง ${s.DateEnd}`:'-';
  $('#sumReportRows').textContent=fmt(summaryNum(s,'ReportRowsAfterDateStatusFilter'));$('#sumM190').textContent=fmt(summaryNum(s,'M190PropIdRows'));$('#sumAutoMail72').textContent=fmt(getAutoMail72PropIdRows(s));$('#sumIssuedRemoved').textContent=fmt(summaryNum(s,'IssuedRowsRemoved'));$('#sumPendingWritten').textContent=fmt(summaryNum(s,'PendingRowsWrittenToData'));
  const ages=[summaryNum(s,'Age_1_7'),summaryNum(s,'Age_8_15'),summaryNum(s,'Age_16_30'),summaryNum(s,'Age_Over_30')];const max=Math.max(1,...ages);
  ages.forEach((v,i)=>{$(`#age${i+1}`).textContent=fmt(v);$(`#age${i+1}Bar`).style.width=`${Math.round(v/max*100)}%`});
}
function statusClass(status){if(status==='Blacklist')return'black';if(status==='ข้อมูลไม่สมบูรณ์')return'incomplete';if(status.includes('เมนู E'))return'menu';return'pending'}
function renderRows(rows){
  $('#resultBody').innerHTML=rows.length?rows.map(r=>`<tr><td>${esc(r.proposalId)}</td><td>${esc(r.policy)}</td><td title="${esc(r.agencyName)}">${esc(r.agencyName)}</td><td>${esc(r.alienCode)}</td><td>${esc(r.alienName)}</td><td>${money(r.totalPremium)}</td><td>${esc((r.createDate||'').slice(0,10))}</td><td><span class="status-tag ${statusClass(r.pendingStatus)}">${esc(r.pendingStatus)}</span></td><td>${fmt(r.agingDays)} วัน</td></tr>`).join(''):'<tr><td colspan="9" style="text-align:center;color:#667085;padding:28px">ไม่พบข้อมูล</td></tr>';
  const pages=Math.max(1,Math.ceil(state.total/state.pageSize));$('#tableSummary').textContent=`พบ ${fmt(state.total)} แถว`;$('#pageInfo').textContent=`หน้า ${state.page} / ${pages}`;$('#prevPage').disabled=state.page<=1;$('#nextPage').disabled=state.page>=pages;
}
function bindDashboard(){
  let timer;$('#searchInput').addEventListener('input',()=>{clearTimeout(timer);state.page=1;timer=setTimeout(loadDashboard,280)});$('#statusFilter').addEventListener('change',()=>{state.page=1;loadDashboard()});
  $('#prevPage').addEventListener('click',()=>{if(state.page>1){state.page--;loadDashboard()}});$('#nextPage').addEventListener('click',()=>{if(state.page*state.pageSize<state.total){state.page++;loadDashboard()}});$('#refreshDashboard').addEventListener('click',loadDashboard);
}

function renderReport(){
  const s=state.summary; const ready=!!s;
  $('#reportEmpty').classList.toggle('hidden',ready);$('#reportSheet').classList.toggle('hidden',!ready);if(!ready)return;
  const total=summaryNum(s,'TotalPolicies');
  const pending=summaryNum(s,'PendingPolicies'), incomplete=summaryNum(s,'IncompletePolicies'), menuE=summaryNum(s,'MenuEPolicies'), blacklist=summaryNum(s,'BlacklistPolicies');
  const overdue=summaryNum(s,'OverduePolicies');
  const urgent=overdue+incomplete+menuE+blacklist;
  const items=[['รอ Issue',pending,'ดำเนินการตามคิว'],['ข้อมูลไม่สมบูรณ์',incomplete,'ติดตามข้อมูลเพิ่ม'],['ติดปัญหาไม่เข้าในเมนู E',menuE,'เร่งตรวจสอบระบบ'],['Blacklist',blacklist,'ตรวจสอบเป็นกรณีพิเศษ']];
  const dateRange=(s.DateStart&&s.DateEnd)?`${s.DateStart} ถึง ${s.DateEnd}`:'-';
  const premium=summaryNum(s,'TotalPremium');
  $('#reportProcessed').textContent=s.ProcessedAt||'-';
  $('#reportRunId').textContent=state.currentRunId||'-';
  $('#reportDateRange').textContent=dateRange;
  $('#reportDateRangeSummary').textContent=dateRange;
  $('#reportValidation').textContent=s.ValidationStatus||'-';
  $('#reportPolicies').textContent=fmt(total);$('#reportPoliciesSummary').textContent=`${fmt(total)} กรมธรรม์`;
  $('#reportPremium').textContent=money(premium);$('#reportPremiumSummary').textContent=money(premium);
  $('#reportOverdue').textContent=fmt(overdue);$('#reportUrgent').textContent=`${fmt(urgent)} กรมธรรม์`;
  $('#reportPending').textContent=fmt(pending);$('#reportPendingCard').textContent=fmt(pending);
  $('#reportIncomplete').textContent=fmt(incomplete);$('#reportIncompleteCard').textContent=fmt(incomplete);
  $('#reportMenuE').textContent=fmt(menuE);$('#reportMenuECard').textContent=fmt(menuE);
  $('#reportBlacklist').textContent=fmt(blacklist);$('#reportBlacklistCard').textContent=fmt(blacklist);
  $('#reportDailyRows').textContent=fmt(summaryNum(s,'ReportRowsAfterDateStatusFilter'));$('#reportM190').textContent=fmt(summaryNum(s,'M190PropIdRows'));$('#reportAutoMail72').textContent=fmt(getAutoMail72PropIdRows(s));$('#reportIssuedRemoved').textContent=fmt(summaryNum(s,'IssuedRowsRemoved'));$('#reportPendingWritten').textContent=fmt(summaryNum(s,'PendingRowsWrittenToData'));$('#reportIssueDataRows').textContent=fmt(summaryNum(s,'IssueDataRowsWritten'));
  $('#reportExecutiveNote').textContent=total===0?'ไม่พบกรมธรรม์คงเหลือในรอบข้อมูลนี้':`มีกรมธรรม์คงเหลือ ${fmt(total)} รายการ มูลค่า ${money(premium)} โดยมี ${fmt(urgent)} รายการที่ควรติดตามเป็นพิเศษ และ ${fmt(overdue)} รายการมีอายุงานเกิน 7 วัน`;
  $('#reportStatusBody').innerHTML=items.map(([name,count,action])=>`<tr><td>${esc(name)}</td><td>${fmt(count)}</td><td>${total?((count/total)*100).toFixed(2):'0.00'}%</td><td>${esc(action)}</td></tr>`).join('');
  const ages=[summaryNum(s,'Age_1_7'),summaryNum(s,'Age_8_15'),summaryNum(s,'Age_16_30'),summaryNum(s,'Age_Over_30')];
  const ageMax=Math.max(1,...ages);
  ages.forEach((value,index)=>{
    const n=index+1;const pct=total?Math.round(value/total*100):0;
    $(`#reportAge${n}`).textContent=fmt(value);$(`#reportAge${n}Pct`).textContent=`${pct}%`;$(`#reportAge${n}Bar`).style.width=`${Math.round(value/ageMax*100)}%`;
  });
}

function cloneWithInlineStyles(source){
  const clone=source.cloneNode(true);
  const sourceNodes=[source,...source.querySelectorAll('*')];
  const cloneNodes=[clone,...clone.querySelectorAll('*')];
  sourceNodes.forEach((node,index)=>{
    const target=cloneNodes[index];
    if(!(node instanceof Element)||!(target instanceof Element))return;
    const style=getComputedStyle(node);
    const inline=[...style].map(name=>`${name}:${style.getPropertyValue(name)};`).join('');
    target.setAttribute('style',inline);
  });
  return clone;
}

function roundedRectPath(ctx,x,y,w,h,r=14){
  const radius=Math.max(0,Math.min(r,w/2,h/2));
  ctx.beginPath();
  ctx.moveTo(x+radius,y);
  ctx.arcTo(x+w,y,x+w,y+h,radius);
  ctx.arcTo(x+w,y+h,x,y+h,radius);
  ctx.arcTo(x,y+h,x,y,radius);
  ctx.arcTo(x,y,x+w,y,radius);
  ctx.closePath();
}

function canvasCard(ctx,x,y,w,h,fill='#ffffff',stroke='#dbe3ed',radius=16){
  roundedRectPath(ctx,x,y,w,h,radius);
  ctx.fillStyle=fill;
  ctx.fill();
  if(stroke){
    ctx.strokeStyle=stroke;
    ctx.lineWidth=1.5;
    ctx.stroke();
  }
}

function canvasText(ctx,text,x,y,{font='28px Tahoma',color='#111827',align='left',baseline='alphabetic',maxWidth}={}){
  ctx.font=font;
  ctx.fillStyle=color;
  ctx.textAlign=align;
  ctx.textBaseline=baseline;
  if(maxWidth)ctx.fillText(String(text??''),x,y,maxWidth);
  else ctx.fillText(String(text??''),x,y);
}

function formatReportDate(value){
  if(!value)return'-';
  const date=new Date(value);
  return Number.isNaN(date.getTime())?String(value):date.toLocaleString('th-TH');
}

function buildExecutiveReportCanvas(){
  const s=state.summary||{};
  const canvas=document.createElement('canvas');
  const width=1600,height=1260,scale=1.5;
  canvas.width=Math.round(width*scale);
  canvas.height=Math.round(height*scale);
  const ctx=canvas.getContext('2d');
  if(!ctx)throw new Error('ไม่สามารถสร้าง Canvas ได้');
  ctx.scale(scale,scale);
  ctx.imageSmoothingEnabled=true;
  ctx.fillStyle='#eef3f8';
  ctx.fillRect(0,0,width,height);

  const pageX=40,pageY=35,pageW=1520,pageH=1190;
  canvasCard(ctx,pageX,pageY,pageW,pageH,'#ffffff','#d7e0ec',20);

  canvasCard(ctx,70,65,225,108,'#0b254d',null,16);
  canvasCard(ctx,88,84,64,64,'#ffffff',null,12);
  canvasText(ctx,'BW',120,116,{font:'900 24px Tahoma',color:'#0b254d',align:'center',baseline:'middle'});
  canvasText(ctx,'BLACKWOLF',170,104,{font:'900 24px Tahoma',color:'#ffffff'});
  canvasText(ctx,'WORKFLOW CENTER',170,130,{font:'12px Tahoma',color:'#c7d7ee'});

  canvasText(ctx,'EXECUTIVE DAILY REPORT',760,78,{font:'900 12px Tahoma',color:'#7047d9',align:'center'});
  canvasText(ctx,'รายงานสรุปผลการตรวจสอบกรมธรรม์แรงงานต่างด้าว',760,112,{font:'900 28px Tahoma',color:'#173a76',align:'center'});
  canvasText(ctx,'Foreign Worker Policy Review',760,140,{font:'700 16px Tahoma',color:'#315792',align:'center'});

  canvasCard(ctx,1240,65,285,108,'#f8fbff','#dbe4f0',14);
  const meta=[
    ['วันที่ประมวลผล',formatReportDate(s.ProcessedAt)],
    ['ช่วงข้อมูล',(s.DateStart&&s.DateEnd)?`${s.DateStart} ถึง ${s.DateEnd}`:'-'],
    ['สถานะตรวจสอบ',s.ValidationStatus||'-']
  ];
  meta.forEach(([label,value],i)=>{
    const yy=89+i*29;
    canvasText(ctx,label,1258,yy,{font:'12px Tahoma',color:'#667085'});
    canvasText(ctx,value,1508,yy,{font:'700 12px Tahoma',color:'#111827',align:'right',maxWidth:155});
  });

  const total=summaryNum(s,'TotalPolicies');
  const pending=summaryNum(s,'PendingPolicies');
  const incomplete=summaryNum(s,'IncompletePolicies');
  const menuE=summaryNum(s,'MenuEPolicies');
  const blacklist=summaryNum(s,'BlacklistPolicies');
  const premium=summaryNum(s,'TotalPremium');
  const overdue=summaryNum(s,'OverduePolicies');

  const kpis=[
    ['✓','กรมธรรม์คงเหลือทั้งหมด',fmt(total),'กรมธรรม์','#246fd1','#f2f7ff'],
    ['!','รอ Issue',fmt(pending),'กรมธรรม์','#246fd1','#f2f7ff'],
    ['i','ข้อมูลไม่สมบูรณ์',fmt(incomplete),'กรมธรรม์','#7146c8','#f7f2ff'],
    ['E','ติดปัญหา Menu E',fmt(menuE),'กรมธรรม์','#f18414','#fff7ed'],
    ['×','Blacklist',fmt(blacklist),'กรมธรรม์','#202939','#f4f4f5'],
    ['฿','เบี้ยรวมทั้งหมด',money(premium),'มูลค่างานคงเหลือ','#7047d9','#f7f2ff']
  ];
  const gap=12,kpiY=195,kpiH=112,kpiW=(1460-gap*5)/6;
  kpis.forEach((item,i)=>{
    const x=70+i*(kpiW+gap);
    canvasCard(ctx,x,kpiY,kpiW,kpiH,item[5],'#dbe3ed',14);
    ctx.beginPath();ctx.arc(x+35,kpiY+54,23,0,Math.PI*2);ctx.fillStyle=item[4];ctx.fill();
    canvasText(ctx,item[0],x+35,kpiY+54,{font:'900 22px Tahoma',color:'#fff',align:'center',baseline:'middle'});
    canvasText(ctx,item[1],x+70,kpiY+31,{font:'700 12px Tahoma',color:'#475467',maxWidth:kpiW-82});
    canvasText(ctx,item[2],x+70,kpiY+66,{font:i===5?'900 18px Tahoma':'900 26px Tahoma',color:'#183b75',maxWidth:kpiW-82});
    canvasText(ctx,item[3],x+70,kpiY+91,{font:'10px Tahoma',color:'#98a2b3'});
  });

  canvasCard(ctx,70,330,430,310,'#f5fbf7','#dbe3ed',14);
  ctx.fillStyle='#118b3b';ctx.fillRect(70,330,430,58);
  canvasText(ctx,'EXECUTIVE SUMMARY',90,350,{font:'900 10px Tahoma',color:'#dff5e6'});
  canvasText(ctx,'สรุปภาพรวม',90,376,{font:'900 20px Tahoma',color:'#ffffff'});
  const urgent=overdue+incomplete+menuE+blacklist;
  const summaryRows=[
    ['ช่วงข้อมูล',(s.DateStart&&s.DateEnd)?`${s.DateStart} ถึง ${s.DateEnd}`:'-'],
    ['กรมธรรม์คงเหลือทั้งหมด',`${fmt(total)} กรมธรรม์`],
    ['อายุงานเกิน 7 วัน',fmt(overdue)],
    ['รายการต้องติดตามเป็นพิเศษ',`${fmt(urgent)} กรมธรรม์`]
  ];
  summaryRows.forEach(([label,value],i)=>{
    const yy=425+i*47;
    canvasText(ctx,label,92,yy,{font:'14px Tahoma',color:'#475467'});
    canvasText(ctx,value,478,yy,{font:'700 14px Tahoma',color:i>=2?'#c56713':'#111827',align:'right'});
    ctx.strokeStyle='#dcebe1';ctx.beginPath();ctx.moveTo(92,yy+16);ctx.lineTo(478,yy+16);ctx.stroke();
  });
  canvasText(ctx,'เบี้ยรวมทั้งหมด',92,614,{font:'900 17px Tahoma',color:'#118b3b'});
  canvasText(ctx,money(premium),478,614,{font:'900 21px Tahoma',color:'#118b3b',align:'right'});

  canvasCard(ctx,520,330,1005,310,'#ffffff','#dbe3ed',14);
  ctx.fillStyle='#118b3b';ctx.fillRect(520,330,1005,58);
  canvasText(ctx,'AGING DISTRIBUTION',542,350,{font:'900 10px Tahoma',color:'#dff5e6'});
  canvasText(ctx,'จำนวนวันที่ยังไม่ออกกรมธรรม์',542,376,{font:'900 20px Tahoma',color:'#ffffff'});
  const ages=[
    ['1 - 7 วัน',summaryNum(s,'Age_1_7')],
    ['8 - 15 วัน',summaryNum(s,'Age_8_15')],
    ['16 - 30 วัน',summaryNum(s,'Age_16_30')],
    ['มากกว่า 30 วัน',summaryNum(s,'Age_Over_30')]
  ];
  const maxAge=Math.max(1,...ages.map(x=>x[1]));
  ages.forEach(([label,count],i)=>{
    const yy=430+i*50;
    canvasText(ctx,label,555,yy,{font:'14px Tahoma',color:'#344054'});
    canvasText(ctx,fmt(count),830,yy,{font:'900 15px Tahoma',color:'#173a76',align:'right'});
    canvasCard(ctx,865,yy-15,520,14,'#e8edf4',null,7);
    const bw=Math.max(0,520*(count/maxAge));
    if(bw>0)canvasCard(ctx,865,yy-15,bw,14,'#7047d9',null,7);
    const pct=total?((count/total)*100).toFixed(1):'0.0';
    canvasText(ctx,`${pct}%`,1455,yy,{font:'700 13px Tahoma',color:'#667085',align:'right'});
  });

  canvasText(ctx,'STATUS OVERVIEW',70,684,{font:'900 11px Tahoma',color:'#7047d9'});
  canvasText(ctx,'สถานะงานคงเหลือ',70,713,{font:'900 22px Tahoma',color:'#173a76'});
  const statusCards=[
    ['รายการที่รอ ISSUE',pending,'#eef5ff','#175cd3'],
    ['รายการข้อมูลไม่สมบูรณ์',incomplete,'#f5effb','#6d2b86'],
    ['รายการติดปัญหา Menu E',menuE,'#fff4e8','#c56410'],
    ['รายการสถานะ Blacklist',blacklist,'#f2f2f2','#222222']
  ];
  const scW=(1455-12*3)/4,scY=735;
  statusCards.forEach(([label,count,fill,color],i)=>{
    const x=70+i*(scW+12);
    canvasCard(ctx,x,scY,scW,78,fill,color,12);
    canvasText(ctx,label,x+15,scY+30,{font:'700 13px Tahoma',color,maxWidth:scW-85});
    canvasText(ctx,fmt(count),x+scW-20,scY+49,{font:'900 25px Tahoma',color,align:'right'});
  });

  const tableX=70,tableY=835,tableW=1455,rowH=44;
  ctx.fillStyle='#0f274f';ctx.fillRect(tableX,tableY,tableW,rowH);
  const cols=[0,520,780,1030,1455];
  ['สถานะ','จำนวนกรมธรรม์','สัดส่วน','ระดับติดตาม'].forEach((t,i)=>canvasText(ctx,t,tableX+(cols[i]+cols[i+1])/2,tableY+23,{font:'700 13px Tahoma',color:'#fff',align:'center',baseline:'middle'}));
  const statusRows=[
    ['รอ Issue',pending,'ดำเนินการตามคิว'],
    ['ข้อมูลไม่สมบูรณ์',incomplete,'ติดตามข้อมูลเพิ่ม'],
    ['ติดปัญหาไม่เข้าในเมนู E',menuE,'เร่งตรวจสอบระบบ'],
    ['Blacklist',blacklist,'ตรวจสอบกรณีพิเศษ']
  ];
  statusRows.forEach(([name,count,action],i)=>{
    const y=tableY+rowH*(i+1);
    ctx.fillStyle=i%2===0?'#ffffff':'#f8fafc';ctx.fillRect(tableX,y,tableW,rowH);
    ctx.strokeStyle='#e2e8f0';ctx.strokeRect(tableX,y,tableW,rowH);
    const pct=total?((count/total)*100).toFixed(2):'0.00';
    [name,fmt(count),`${pct}%`,action].forEach((t,j)=>canvasText(ctx,t,tableX+(cols[j]+cols[j+1])/2,y+22,{font:'13px Tahoma',color:'#344054',align:'center',baseline:'middle'}));
  });

  const recY=1055;
  canvasText(ctx,'WORKFLOW RECONCILIATION',70,recY,{font:'900 11px Tahoma',color:'#7047d9'});
  canvasText(ctx,'ผลการประมวลผลรอบล่าสุด',70,recY+29,{font:'900 22px Tahoma',color:'#173a76'});
  const rec=[
    ['Daily Report',summaryNum(s,'ReportRowsAfterDateStatusFilter')],
    ['M190 PropID',summaryNum(s,'M190PropIdRows')],
    ['Auto-Mail 7.2',getAutoMail72PropIdRows(s)],
    ['ตัดรายการออกแล้ว',summaryNum(s,'IssuedRowsRemoved')],
    ['Pending เข้า Master',summaryNum(s,'PendingRowsWrittenToData')],
    ['Data เข้า ISSUE',summaryNum(s,'IssueDataRowsWritten')]
  ];
  const rw=(1455-gap*5)/6;
  rec.forEach(([label,value],i)=>{
    const x=70+i*(rw+gap);
    canvasCard(ctx,x,recY+48,rw,82,'#f8fafc','#dbe3ed',12);
    canvasText(ctx,label,x+12,recY+72,{font:'11px Tahoma',color:'#667085',maxWidth:rw-24});
    canvasText(ctx,fmt(value),x+12,recY+111,{font:'900 22px Tahoma',color:'#344054'});
  });

  canvasText(ctx,'BLACKWOLF Workflow Platform · รายงานสร้างภายในเครื่อง',70,1200,{font:'11px Tahoma',color:'#667085'});
  canvasText(ctx,`Run ID: ${state.currentRunId||'-'}`,1525,1200,{font:'11px Tahoma',color:'#667085',align:'right'});
  return canvas;
}

async function downloadCanvasPng(canvas,filename){
  const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/png',1));
  if(blob){
    const url=URL.createObjectURL(blob);
    const link=document.createElement('a');
    link.href=url;
    link.download=filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(()=>URL.revokeObjectURL(url),2000);
    return;
  }
  const link=document.createElement('a');
  link.href=canvas.toDataURL('image/png',1);
  link.download=filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
}

async function captureReportDomAsCanvas(report){
  if(document.fonts?.ready)await document.fonts.ready;
  const clone=cloneWithInlineStyles(report);
  clone.classList.remove('hidden');
  clone.style.margin='0';
  clone.style.boxShadow='none';
  clone.style.border='0';
  const rect=report.getBoundingClientRect();
  const width=Math.ceil(Math.max(report.scrollWidth,rect.width));
  const height=Math.ceil(Math.max(report.scrollHeight,rect.height));
  const wrapper=document.createElement('div');
  wrapper.setAttribute('xmlns','http://www.w3.org/1999/xhtml');
  wrapper.style.width=`${width}px`;
  wrapper.style.height=`${height}px`;
  wrapper.style.margin='0';
  wrapper.style.padding='0';
  wrapper.style.background='#eef3f8';
  wrapper.appendChild(clone);
  const serialized=new XMLSerializer().serializeToString(wrapper);
  const svg=`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}"><foreignObject x="0" y="0" width="${width}" height="${height}">${serialized}</foreignObject></svg>`;
  const blob=new Blob([svg],{type:'image/svg+xml;charset=utf-8'});
  const url=URL.createObjectURL(blob);
  try{
    const image=new Image();
    image.decoding='async';
    await new Promise((resolve,reject)=>{
      image.onload=resolve;
      image.onerror=()=>reject(new Error('เบราว์เซอร์ไม่สามารถแปลงรายงาน HTML เป็นรูปภาพได้'));
      image.src=url;
    });
    const maxPixels=24_000_000;
    const desiredScale=2;
    const safeScale=Math.min(desiredScale,Math.sqrt(maxPixels/(width*height)));
    const scale=Math.max(1,safeScale);
    const canvas=document.createElement('canvas');
    canvas.width=Math.round(width*scale);
    canvas.height=Math.round(height*scale);
    const ctx=canvas.getContext('2d');
    if(!ctx)throw new Error('ไม่สามารถสร้าง Canvas ได้');
    ctx.scale(scale,scale);
    ctx.fillStyle='#eef3f8';
    ctx.fillRect(0,0,width,height);
    ctx.drawImage(image,0,0,width,height);
    return canvas;
  }finally{
    URL.revokeObjectURL(url);
  }
}

async function saveReportAsImage(){
  const report=$('#reportSheet');
  if(!report||report.classList.contains('hidden')){
    showToast('ยังไม่มีรายงานสำหรับบันทึก',4500);
    return;
  }
  const btn=$('#saveReportImageBtn');
  btn.disabled=true;
  const oldText=btn.textContent;
  btn.textContent='กำลังสร้างรูปภาพ...';
  const filename=`BLACKWOLF_Executive_Report_${new Date().toISOString().slice(0,10)}.png`;
  try{
    let canvas;
    try{
      canvas=await captureReportDomAsCanvas(report);
    }catch(captureError){
      console.warn('DOM capture failed; using report canvas fallback.',captureError);
      canvas=buildExecutiveReportCanvas();
    }
    await downloadCanvasPng(canvas,filename);
    showToast('บันทึกรายงานเป็นรูปภาพ PNG แล้ว',4500);
  }catch(error){
    console.error(error);
    showToast(`บันทึกรูปภาพไม่สำเร็จ: ${error.message||'Unknown error'}`,6500);
  }finally{
    btn.disabled=false;
    btn.textContent=oldText;
  }
}

function bindReport(){
  $('#printReportBtn').addEventListener('click',()=>window.print());
  $('#saveReportImageBtn').addEventListener('click',saveReportAsImage);
  $('#refreshReportBtn').addEventListener('click',async()=>{await loadDashboard();renderReport();showToast('อัปเดตรายงานแล้ว');});
}

function historyStatusLabel(status){
  return ({queued:'รอรัน',running:'กำลังรัน',completed:'เสร็จสมบูรณ์',failed:'ล้มเหลว',cancelled:'ยกเลิกแล้ว'})[status]||status||'-';
}
function resetDeletedCurrentRun(id){
  if(state.currentRunId!==id)return;
  clearInterval(state.polling);state.polling=null;state.currentRunId='';state.run=null;state.summary=null;
  localStorage.removeItem('blackwolf.currentRunId');$('#currentRunLabel').textContent='-';
  $('#progressPanel').classList.add('hidden');$('#logBox').textContent='';setProgress(0,'กำลังเตรียม...');
  $('#cancelRunBtn').disabled=true;$('#deleteRunBtn').disabled=true;setStatus('WAITING');refreshReady();
}
async function cancelDeleteHistoryRun(id,status,button){
  const active=status==='running'||status==='queued';
  const message=active
    ?`ต้องการหยุดและลบ Run ${id} หรือไม่?\n\nระบบจะหยุดเฉพาะ Excel/PowerShell ของ Run นี้ และลบไฟล์ที่คัดลอกไว้ใน Run นี้เท่านั้น ไฟล์ต้นฉบับจะไม่ถูกลบ`
    :`ต้องการลบ Run ${id} หรือไม่?\n\nระบบจะลบประวัติและไฟล์ผลลัพธ์ของ Run นี้เท่านั้น ไฟล์ต้นฉบับจะไม่ถูกลบ`;
  if(!confirm(message))return;
  button.disabled=true;button.textContent=active?'กำลังหยุด...':'กำลังลบ...';
  try{
    const res=await fetch(`/api/cancel-delete-run?id=${encodeURIComponent(id)}`,{method:'POST'});const data=await res.json();
    if(!res.ok||!data.ok)throw new Error(data.error||'ลบ Run ไม่สำเร็จ');
    resetDeletedCurrentRun(id);
    showToast(data.cancelled?'หยุดและลบเฉพาะ Run นี้แล้ว':'ลบ Run นี้แล้ว',4500);
    await loadHistory();
  }catch(e){showToast(e.message||'ลบ Run ไม่สำเร็จ',5500);button.disabled=false;button.textContent=active?'หยุดและลบ':'ลบ';}
}
function formatHistoryDate(value){
  const d=new Date(value);if(Number.isNaN(d.getTime()))return'-';
  const y=d.getFullYear(),m=String(d.getMonth()+1).padStart(2,'0'),day=String(d.getDate()).padStart(2,'0');return`${y}-${m}-${day}`;
}
function formatHistoryTime(value){
  const d=new Date(value);if(Number.isNaN(d.getTime()))return'-';return d.toLocaleTimeString('th-TH',{hour:'2-digit',minute:'2-digit',second:'2-digit'});
}
function formatRetentionCountdown(seconds){
  const total=Math.max(0,Math.floor(Number(seconds)||0));if(total<=0)return'ครบกำหนดลบไฟล์';
  const days=Math.floor(total/86400),hours=Math.floor((total%86400)/3600),minutes=Math.floor((total%3600)/60);
  if(days>0)return`เหลือ ${days} วัน ${hours} ชม.`;if(hours>0)return`เหลือ ${hours} ชม. ${minutes} นาที`;return`เหลือ ${Math.max(1,minutes)} นาที`;
}
function updateHistoryCountdowns(){
  document.querySelectorAll('[data-expires-at]').forEach(el=>{const expires=new Date(el.dataset.expiresAt).getTime();const seconds=Math.max(0,Math.floor((expires-Date.now())/1000));el.textContent=formatRetentionCountdown(seconds);el.classList.toggle('expired',seconds<=0);});
}
async function loadHistory(){
  try{
    const res=await fetch('/api/history');const data=await res.json();const list=data.runs||[];
    $('#historyRetentionText').textContent=`ระบบจัดเก็บไฟล์ Run ${data.retentionDays||4} วัน พร้อมนับถอยหลังและลบอัตโนมัติเมื่อครบกำหนด โดยไม่ลบไฟล์ต้นฉบับภายนอกโปรแกรม`;
    $('#historyList').innerHTML=list.length?list.map(r=>{
      const active=r.status==='running'||r.status==='queued';
      const title=r.displayName||'เช็คกรมธรรม์ต่างด้าวที่ยังไม่ออก V.2.5.3';
      return `<div class="history-item" data-id="${esc(r.id)}"><div class="history-created"><strong>${esc(formatHistoryDate(r.startedAt))}</strong><small>${esc(formatHistoryTime(r.startedAt))}</small></div><div class="history-run-main"><strong>${esc(title)}</strong><small>${esc(r.message||'')}</small><em>Run ID: ${esc(r.id)}</em></div><b class="${esc(r.status)}">${esc(historyStatusLabel(r.status))}</b><span class="history-policy-count">${r.summary?.TotalPolicies?fmt(r.summary.TotalPolicies)+' กรมธรรม์':'-'}</span><span class="history-retention-countdown" data-expires-at="${esc(r.expiresAt||'')}">${esc(formatRetentionCountdown(r.remainingSeconds))}</span><button type="button" class="history-delete-btn ${active?'active-run':''}" data-run-id="${esc(r.id)}" data-run-status="${esc(r.status)}">${active?'หยุดและลบ':'ลบ'}</button></div>`;
    }).join(''):'<div class="empty-row">ยังไม่มีประวัติ</div>';
    $$('.history-item').forEach(el=>el.addEventListener('click',async e=>{if(e.target.closest('.history-delete-btn'))return;state.currentRunId=el.dataset.id;localStorage.setItem('blackwolf.currentRunId',state.currentRunId);await loadCurrentRun();setPage('dashboard')}));
    $$('.history-delete-btn').forEach(btn=>btn.addEventListener('click',e=>{e.stopPropagation();cancelDeleteHistoryRun(btn.dataset.runId,btn.dataset.runStatus,btn)}));
    clearInterval(historyCountdownTimer);historyCountdownTimer=setInterval(updateHistoryCountdowns,60000);updateHistoryCountdowns();
  }catch{showToast('อ่านประวัติไม่สำเร็จ')}
}

async function saveSettings(){
  try{
    const res=await fetch('/api/settings',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(state.settings)});
    const data=await res.json();
    if(!res.ok||!data.ok)throw new Error(data.error||'บันทึกการตั้งค่าไม่สำเร็จ');
    state.settings=data.settings||state.settings;
    return true;
  }catch(e){showToast(e.message||'บันทึกการตั้งค่าไม่สำเร็จ',5000);return false;}
}

async function loadSettings(){
  try{
    const res=await fetch('/api/settings');const data=await res.json();
    if(res.ok&&data.ok)state.settings={...state.settings,...data.settings};
  }catch{}
  applyLanguage(state.settings.language);
  applyTheme(state.settings.theme);
}

function statusText(ok,yesTh='พร้อมใช้งาน',noTh='ไม่พร้อมใช้งาน'){
  if(currentLang()==='en')return ok?'Ready':'Not ready';
  return ok?yesTh:noTh;
}

async function loadManualStatus(){
  try{
    const res=await fetch('/api/manual-status');const data=await res.json();
    const btn=$('#downloadManualBtn');
    if(data.available){
      btn.disabled=false;btn.innerHTML=currentLang()==='en'?'Download PDF Manual':'ดาวน์โหลดคู่มือ PDF';
      $('#manualStatusText').textContent=data.filename||'BLACKWOLF_User_Manual.pdf';
    }else{
      btn.disabled=true;btn.innerHTML=tr('manualButtonWaiting');
      $('#manualStatusText').textContent=tr('manualWaiting');
    }
  }catch{}
}

async function loadSystemStatus(){
  try{
    const res=await fetch('/api/system-status');const data=await res.json();
    if(!res.ok||!data.ok)throw new Error(data.error||'อ่านสถานะไม่สำเร็จ');
    const checks=data.checks||{};
    $('#settingsEngineStatus').textContent=statusText(!!data.engineReady);
    $('#settingsEngineStatus').className=data.engineReady?'status-ok':'status-bad';
    $('#settingsExcelStatus').textContent=statusText(!!checks.excel,'พร้อมใช้งาน','ไม่พบ Excel');
    $('#settingsExcelStatus').className=checks.excel?'status-ok':'status-bad';
    $('#settingsPowerShellStatus').textContent=statusText(!!checks.powershell,'พร้อมใช้งาน','ไม่พบ PowerShell');
    $('#settingsPowerShellStatus').className=checks.powershell?'status-ok':'status-bad';
    $('#settingsStorageStatus').textContent=statusText(!!data.storageWritable,'เขียนไฟล์ได้','เขียนไฟล์ไม่ได้');
    $('#settingsStorageStatus').className=data.storageWritable?'status-ok':'status-bad';
    $('#settingsManualStatus').textContent=data.manualAvailable?(currentLang()==='en'?'Available':'พร้อมดาวน์โหลด'):(currentLang()==='en'?'Waiting for file':'รอเพิ่มไฟล์');
    $('#settingsManualStatus').className=data.manualAvailable?'status-ok':'status-warn';
    $('#settingsActiveRuns').textContent=fmt(data.activeRuns||0);
    $('#settingsActiveRuns').className=(data.activeRuns||0)>0?'status-warn':'status-ok';
    $('#storagePathText').textContent=data.storagePath||'-';
    state.settings.storageDir=data.customStorage?(data.storagePath||''):'';
  }catch(e){showToast(e.message||'อ่านสถานะระบบไม่สำเร็จ',4500)}
  await loadManualStatus();
}

function bindSettings(){
  $$('[data-language]').forEach(btn=>btn.addEventListener('click',async()=>{
    applyLanguage(btn.dataset.language);await saveSettings();await loadSystemStatus();
  }));
  $$('[data-theme-value]').forEach(btn=>btn.addEventListener('click',async()=>{
    applyTheme(btn.dataset.themeValue);await saveSettings();
  }));
  $('#refreshSystemStatusBtn')?.addEventListener('click',loadSystemStatus);
  $('#chooseStorageBtn')?.addEventListener('click',async()=>{
    const btn=$('#chooseStorageBtn');btn.disabled=true;
    try{
      const res=await fetch('/api/select-storage',{method:'POST'});const data=await res.json();
      if(!res.ok||!data.ok)throw new Error(data.error||'เลือกโฟลเดอร์ไม่สำเร็จ');
      if(!data.cancelled){state.settings.storageDir=data.path||'';$('#storagePathText').textContent=data.path||'-';showToast('บันทึกโฟลเดอร์จัดเก็บแล้ว');}
      await loadSystemStatus();
    }catch(e){showToast(e.message||'เลือกโฟลเดอร์ไม่สำเร็จ',5000)}finally{btn.disabled=false;}
  });
  $('#openStorageBtn')?.addEventListener('click',async()=>{
    try{const res=await fetch('/api/open-storage');const data=await res.json();if(!res.ok||!data.ok)throw new Error(data.error||'เปิดโฟลเดอร์ไม่สำเร็จ');showToast(`เปิดโฟลเดอร์: ${data.path}`)}catch(e){showToast(e.message,5000)}
  });
  $('#useDefaultStorageBtn')?.addEventListener('click',async()=>{
    state.settings.storageDir='';if(await saveSettings()){showToast('กลับไปใช้พื้นที่จัดเก็บเริ่มต้นแล้ว');await loadSystemStatus();}
  });
  $('#downloadManualBtn')?.addEventListener('click',()=>{location.href='/api/manual'});
  $('#resetProgramBtn')?.addEventListener('click',async()=>{
    if(!confirm(currentLang()==='en'?'Reset BLACKWOLF settings, Run history, and temporary files? Original Excel files will not be deleted.':'ต้องการรีเซ็ตการตั้งค่า ประวัติ Run และไฟล์ชั่วคราวของ BLACKWOLF หรือไม่? ไฟล์ Excel ต้นฉบับจะไม่ถูกลบ'))return;
    if(!confirm(currentLang()==='en'?'Confirm reset. Active Runs will be stopped.':'ยืนยันอีกครั้ง: Run ที่กำลังทำงานจะถูกหยุดและลบเฉพาะข้อมูลภายใน BLACKWOLF'))return;
    const btn=$('#resetProgramBtn');btn.disabled=true;
    try{
      const res=await fetch('/api/reset',{method:'POST'});const data=await res.json();
      if(!res.ok||!data.ok)throw new Error(data.error||'รีเซ็ตไม่สำเร็จ');
      localStorage.removeItem('blackwolf.currentRunId');state.currentRunId='';state.run=null;state.summary=null;
      state.files={master:null,issue:null,daily:null,m190:null,sm:null,blacklist:null};
      state.settings={language:'th',theme:'light',storageDir:''};
      applyLanguage('th');applyTheme('light');showToast('รีเซ็ตโปรแกรมเรียบร้อยแล้ว',4000);
      setTimeout(()=>location.reload(),900);
    }catch(e){showToast(e.message||'รีเซ็ตโปรแกรมไม่สำเร็จ',5500);btn.disabled=false;}
  });
}

function bindMisc(){
  $('#preflightBtn').addEventListener('click',runPreflight);$('#runBtn').addEventListener('click',startRun);$('#refreshHistory').addEventListener('click',loadHistory);
  $('#approvalGuidePreview')?.addEventListener('click',()=>$('#approvalGuideModal').classList.remove('hidden'));
  $('#approvalGuideClose')?.addEventListener('click',()=>$('#approvalGuideModal').classList.add('hidden'));
  $('#approvalGuideModal')?.addEventListener('click',event=>{if(event.target.id==='approvalGuideModal')event.currentTarget.classList.add('hidden');});
  document.addEventListener('keydown',event=>{if(event.key==='Escape')$('#approvalGuideModal')?.classList.add('hidden');});
}

async function init(){
  bindNavigation();bindFiles();bindAutoMail72();bindDownloads();bindDashboard();bindReport();bindSettings();bindMisc();
  await loadSettings();validateAutoMail72(false);renderPreflightResult();await checkHealth();await loadCurrentRun();await loadSystemStatus();
}
init();
