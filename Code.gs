const APP = {
  NAME: 'ANB School Action Plan',
  YEAR: '2569',
  TZ: 'Asia/Bangkok',
  SHEETS: {
    Users: ['userId','email','name','role','salt','passwordHash','active','createdAt'],
    Projects: ['projectId','year','name','strategy','standard','group','owner','startDate','endDate','budgetApproved','budgetSource','objective','target','status','progress','approvalStatus','submittedAt','approvedBy','approvedAt','createdAt','updatedAt'],
    Activities: ['activityId','projectId','name','owner','startDate','endDate','status','progress','notes','updatedAt'],
    Expenses: ['expenseId','projectId','activityId','date','category','description','amount','documentNo','driveUrl','recordedBy','createdAt'],
    KPIs: ['kpiId','projectId','name','unit','target','actual','method','evidenceUrl','updatedAt'],
    Logs: ['logId','userEmail','action','entity','entityId','detail','createdAt']
  }
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP.NAME)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function setupSystem() {
  const ui = SpreadsheetApp.getUi();
  const emailAsk = ui.prompt('ตั้งค่าผู้ดูแลระบบ', 'กรอกอีเมลผู้ดูแลระบบ (Admin)', ui.ButtonSet.OK_CANCEL);
  if (emailAsk.getSelectedButton() !== ui.Button.OK) return;
  const email = emailAsk.getResponseText().trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
  const passAsk = ui.prompt('กำหนดรหัสผ่าน Admin', 'กำหนดรหัสผ่านอย่างน้อย 10 ตัวอักษร', ui.ButtonSet.OK_CANCEL);
  if (passAsk.getSelectedButton() !== ui.Button.OK) return;
  const password = passAsk.getResponseText();
  if (password.length < 10) throw new Error('รหัสผ่านต้องมีอย่างน้อย 10 ตัวอักษร');

  const ss = SpreadsheetApp.create('ฐานข้อมูล ANB School Action Plan 2569');
  PropertiesService.getScriptProperties().setProperty('DB_ID', ss.getId());
  Object.keys(APP.SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear();
    const headers = APP.SHEETS[name];
    sh.getRange(1,1,1,headers.length).setValues([headers]);
    sh.setFrozenRows(1);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#17365D').setFontColor('#FFFFFF');
    sh.autoResizeColumns(1, headers.length);
  });
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && ss.getSheets().length > Object.keys(APP.SHEETS).length) ss.deleteSheet(defaultSheet);

  const salt = Utilities.getUuid();
  const hash = hashPassword_(password, salt);
  append_('Users', [Utilities.getUuid(),email,'ผู้ดูแลระบบ','admin',salt,hash,true,new Date()]);
  seedProjects_();
  DriveApp.getFileById(ss.getId()).setDescription('ฐานข้อมูลระบบแผนปฏิบัติการ โรงเรียนอนุบาลจอมบึง');
  ui.alert('สร้างฐานข้อมูลเรียบร้อย', 'Spreadsheet: ' + ss.getUrl() + '\n\nขั้นตอนต่อไป: Deploy > New deployment > Web app', ui.ButtonSet.OK);
}

function seedProjects_() {
  const rows = [
    ['พัฒนาศักยภาพเด็กปฐมวัย ดี เก่ง มีสุข','กลยุทธ์ที่ 1, 2, 3','มาตรฐานปฐมวัย','วิชาการ','',152500,''],
    ['ยกระดับผลสัมฤทธิ์ทางการเรียน','กลยุทธ์ที่ 1, 2, 3','มาตรฐานที่ 1 และ 3','วิชาการ','',481000,''],
    ['พัฒนาเทคโนโลยี นวัตกรรมเพื่อการศึกษา และพัฒนาระบบข้อมูลสารสนเทศ','กลยุทธ์ที่ 2, 3','มาตรฐานที่ 2 และ 3','วิชาการ','',null,''],
    ['พัฒนาผู้เรียนเพียรสู่คุณธรรม','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 2 และ 3','บริหารทั่วไป','',287500,''],
    ['พัฒนาครูและบุคลากรมืออาชีพ','กลยุทธ์ที่ 3','มาตรฐานที่ 2','บริหารบุคคล','',36000,''],
    ['พัฒนาระบบการบริหารจัดการตามหลักธรรมาภิบาล','กลยุทธ์ที่ 2','มาตรฐานที่ 2','บริหารทั่วไป','',null,''],
    ['ระบบดูแลช่วยเหลือนักเรียน','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 2','บริหารทั่วไป','',null,''],
    ['อาคารสถานที่และพัฒนาสิ่งแวดล้อมภายในโรงเรียน','กลยุทธ์ที่ 2','มาตรฐานที่ 2','บริหารทั่วไป','',null,''],
    ['โรงเรียนสุขภาพดี','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 2','บริหารทั่วไป','',23910,''],
    ['สถานศึกษาสีขาวปลอดยาเสพติดและอบายมุข','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 2','บริหารทั่วไป','',null,''],
    ['วันสำคัญ','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 3','บริหารทั่วไป','',null,''],
    ['1 อำเภอ 1 โรงเรียนคุณภาพ','กลยุทธ์ที่ 2, 3','มาตรฐานที่ 1, 2 และ 3','วิชาการ','',null,''],
    ['อาหารกลางวันในโรงเรียน','กลยุทธ์ที่ 1','มาตรฐานที่ 1','บริหารทั่วไป','',168300,'เทศบาลตำบลจอมบึง']
  ];
  rows.forEach((p,i) => {
    append_('Projects', [Utilities.getUuid(),APP.YEAR,p[0],p[1],p[2],p[3],p[4],'','',p[5] || '',p[6],
      '','','ร่าง',0,'ยังไม่เสนอ','','','','',new Date()]);
  });
}

function login(email, password) {
  email = String(email || '').trim().toLowerCase();
  const users = rows_('Users');
  const u = users.find(x => x.email === email && String(x.active) !== 'false');
  if (!u || hashPassword_(String(password || ''), u.salt) !== u.passwordHash) {
    throw new Error('อีเมลหรือรหัสผ่านไม่ถูกต้อง');
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put('sess_' + token, JSON.stringify({email:u.email,name:u.name,role:u.role}), 21600);
  log_(u.email,'LOGIN','session','', 'เข้าสู่ระบบ');
  return {token, user:{email:u.email,name:u.name,role:u.role}};
}

function api(token, action, payload) {
  const user = session_(token);
  payload = payload || {};
  switch (action) {
    case 'bootstrap': return bootstrap_(user);
    case 'saveProject': requireRole_(user,['admin','director','planner']); return saveProject_(user,payload);
    case 'submitProject': return submitProject_(user,payload.projectId);
    case 'approveProject': requireRole_(user,['admin','director']); return approveProject_(user,payload.projectId,payload.decision,payload.comment);
    case 'addExpense': return addExpense_(user,payload);
    case 'saveActivity': return saveActivity_(user,payload);
    case 'saveKpi': return saveKpi_(user,payload);
    case 'exportPdf': return exportPdf_(user,payload.projectId);
    case 'exportExcel': requireRole_(user,['admin','director','planner']); return exportExcel_();
    case 'addUser': requireRole_(user,['admin']); return addUser_(payload);
    default: throw new Error('ไม่พบคำสั่ง');
  }
}

function bootstrap_(user) {
  const projects = rows_('Projects').filter(p => String(p.year) === APP.YEAR);
  const expenses = rows_('Expenses');
  const totalBudget = projects.reduce((s,p)=>s+(Number(p.budgetApproved)||0),0);
  const spent = expenses.reduce((s,e)=>s+(Number(e.amount)||0),0);
  return {
    appName:APP.NAME, year:APP.YEAR, user,
    stats:{projectCount:projects.length,totalBudget,spent,remaining:totalBudget-spent},
    projects:projects.map(p=>({...p,spent:expenses.filter(e=>e.projectId===p.projectId).reduce((s,e)=>s+(Number(e.amount)||0),0)})),
    activities:rows_('Activities'), kpis:rows_('KPIs'),
    recentExpenses:expenses.slice(-10).reverse()
  };
}

function saveProject_(user,p) {
  const sh = db_().getSheetByName('Projects');
  const all = rows_('Projects');
  const now = new Date();
  let row;
  if (p.projectId) {
    const idx = all.findIndex(x=>x.projectId===p.projectId);
    if (idx<0) throw new Error('ไม่พบโครงการ');
    const old = all[idx];
    if (user.role==='teacher' && old.owner!==user.email) throw new Error('ไม่มีสิทธิ์แก้ไขโครงการนี้');
    row = [old.projectId,APP.YEAR,p.name,p.strategy,p.standard,p.group,p.owner,p.startDate,p.endDate,
      Number(p.budgetApproved)||0,p.budgetSource,p.objective,p.target,old.status,Number(old.progress)||0,
      old.approvalStatus,old.submittedAt,old.approvedBy,old.approvedAt,old.createdAt,now];
    sh.getRange(idx+2,1,1,row.length).setValues([row]);
  } else {
    row = [Utilities.getUuid(),APP.YEAR,p.name,p.strategy,p.standard,p.group,p.owner,p.startDate,p.endDate,
      Number(p.budgetApproved)||0,p.budgetSource,p.objective,p.target,'ร่าง',0,'ยังไม่เสนอ','','','',now,now];
    append_('Projects',row);
  }
  log_(user.email,'SAVE','project',row[0],p.name);
  return {ok:true};
}

function submitProject_(user,id) {
  const sh=db_().getSheetByName('Projects'), all=rows_('Projects'), i=all.findIndex(p=>p.projectId===id);
  if(i<0) throw new Error('ไม่พบโครงการ');
  const p=all[i];
  if(user.role==='teacher' && p.owner!==user.email) throw new Error('ไม่มีสิทธิ์เสนออนุมัติ');
  sh.getRange(i+2,14).setValue('รออนุมัติ');
  sh.getRange(i+2,16).setValue('เสนอแล้ว');
  sh.getRange(i+2,17).setValue(new Date());
  log_(user.email,'SUBMIT','project',id,'เสนออนุมัติ');
  return {ok:true};
}

function approveProject_(user,id,decision,comment) {
  const sh=db_().getSheetByName('Projects'), all=rows_('Projects'), i=all.findIndex(p=>p.projectId===id);
  if(i<0) throw new Error('ไม่พบโครงการ');
  if(!['อนุมัติ','ส่งกลับแก้ไข'].includes(decision)) throw new Error('สถานะไม่ถูกต้อง');
  sh.getRange(i+2,14).setValue(decision);
  sh.getRange(i+2,16).setValue(decision);
  sh.getRange(i+2,18).setValue(user.email);
  sh.getRange(i+2,19).setValue(new Date());
  log_(user.email,'APPROVE','project',id,decision+' '+(comment||''));
  return {ok:true};
}

function addExpense_(user,p) {
  const project=rows_('Projects').find(x=>x.projectId===p.projectId);
  if(!project) throw new Error('ไม่พบโครงการ');
  if(project.approvalStatus!=='อนุมัติ') throw new Error('ต้องได้รับอนุมัติโครงการก่อนบันทึกค่าใช้จ่าย');
  const amount=Number(p.amount);
  if(!(amount>0)) throw new Error('จำนวนเงินไม่ถูกต้อง');
  const spent=rows_('Expenses').filter(x=>x.projectId===p.projectId).reduce((s,x)=>s+(Number(x.amount)||0),0);
  if(Number(project.budgetApproved)>0 && spent+amount>Number(project.budgetApproved)) throw new Error('ยอดใช้จ่ายเกินงบประมาณที่อนุมัติ');
  append_('Expenses',[Utilities.getUuid(),p.projectId,p.activityId||'',p.date||new Date(),p.category||'',p.description||'',amount,p.documentNo||'',p.driveUrl||'',user.email,new Date()]);
  log_(user.email,'ADD','expense',p.projectId,String(amount));
  return {ok:true};
}

function saveActivity_(user,p) {
  const row=[p.activityId||Utilities.getUuid(),p.projectId,p.name,p.owner||user.email,p.startDate||'',p.endDate||'',p.status||'ยังไม่เริ่ม',Number(p.progress)||0,p.notes||'',new Date()];
  append_('Activities',row);
  log_(user.email,'ADD','activity',row[0],p.name);
  return {ok:true};
}

function saveKpi_(user,p) {
  const row=[p.kpiId||Utilities.getUuid(),p.projectId,p.name,p.unit||'',p.target||'',p.actual||'',p.method||'',p.evidenceUrl||'',new Date()];
  append_('KPIs',row);
  log_(user.email,'ADD','kpi',row[0],p.name);
  return {ok:true};
}

function addUser_(p) {
  const email=String(p.email||'').trim().toLowerCase(), password=String(p.password||'');
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || password.length<10) throw new Error('กรอกอีเมลให้ถูกต้องและรหัสผ่านอย่างน้อย 10 ตัวอักษร');
  if(rows_('Users').some(u=>u.email===email)) throw new Error('มีอีเมลนี้แล้ว');
  if(!['director','planner','teacher','viewer'].includes(p.role)) throw new Error('บทบาทไม่ถูกต้อง');
  const salt=Utilities.getUuid();
  append_('Users',[Utilities.getUuid(),email,p.name||email,p.role,salt,hashPassword_(password,salt),true,new Date()]);
  return {ok:true};
}

function exportPdf_(user,projectId) {
  const p=rows_('Projects').find(x=>x.projectId===projectId);
  if(!p) throw new Error('ไม่พบโครงการ');
  const expenses=rows_('Expenses').filter(x=>x.projectId===projectId);
  const html=`<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;padding:28px;color:#1b2b40}h1{color:#17365D;font-size:22px}table{border-collapse:collapse;width:100%;margin-top:14px}td,th{border:1px solid #bbb;padding:8px;text-align:left}th{background:#eaf0f7}.muted{color:#667}</style></head><body><h1>รายงานโครงการ โรงเรียนอนุบาลจอมบึง</h1><h2>${escapeHtml_(p.name)}</h2><p>ปีการศึกษา ${APP.YEAR}</p><table>${[['กลยุทธ์',p.strategy],['กลุ่มงาน',p.group],['ผู้รับผิดชอบ',p.owner],['งบประมาณอนุมัติ',p.budgetApproved],['สถานะ',p.approvalStatus],['ความก้าวหน้า',p.progress+'%'],['วัตถุประสงค์',p.objective],['เป้าหมาย',p.target]].map(r=>`<tr><th>${escapeHtml_(r[0])}</th><td>${escapeHtml_(r[1])}</td></tr>`).join('')}</table><h3>รายการค่าใช้จ่าย</h3><table><tr><th>วันที่</th><th>รายการ</th><th>จำนวนเงิน</th><th>เอกสาร</th></tr>${expenses.map(e=>`<tr><td>${escapeHtml_(e.date)}</td><td>${escapeHtml_(e.description)}</td><td>${Number(e.amount).toLocaleString('th-TH')}</td><td>${escapeHtml_(e.documentNo)}</td></tr>`).join('')}</table></body></html>`;
  const blob=Utilities.newBlob(html,'text/html','report.html').getAs('application/pdf').setName('ANB_Project_Report.pdf');
  const file=DriveApp.createFile(blob);
  log_(user.email,'EXPORT','pdf',projectId,file.getUrl());
  return {url:file.getUrl(),name:file.getName()};
}

function exportExcel_() {
  const ss=SpreadsheetApp.openById(dbId_());
  const blob=ss.getBlob().getAs(MimeType.MICROSOFT_EXCEL).setName('ANB_Action_Plan_2569.xlsx');
  const file=DriveApp.createFile(blob);
  return {url:file.getUrl(),name:file.getName()};
}

function session_(token) {
  const raw=CacheService.getScriptCache().get('sess_'+String(token||''));
  if(!raw) throw new Error('หมดเวลาการใช้งาน กรุณาเข้าสู่ระบบใหม่');
  return JSON.parse(raw);
}
function requireRole_(u,roles){if(!roles.includes(u.role))throw new Error('ไม่มีสิทธิ์ดำเนินการนี้');}
function hashPassword_(p,s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s+'|'+p).map(b=>(b+256).toString(16).slice(-2)).join('');}
function dbId_(){const id=PropertiesService.getScriptProperties().getProperty('DB_ID');if(!id)throw new Error('ยังไม่ได้ตั้งค่าฐานข้อมูล กรุณารัน setupSystem');return id;}
function db_(){return SpreadsheetApp.openById(dbId_());}
function rows_(name){const sh=db_().getSheetByName(name),v=sh.getDataRange().getValues();if(v.length<2)return[];return v.slice(1).filter(r=>r.some(x=>x!=='')).map(r=>Object.fromEntries(APP.SHEETS[name].map((h,i)=>[h,r[i] instanceof Date?r[i].toISOString():r[i]])));}
function append_(name,row){db_().getSheetByName(name).appendRow(row);}
function log_(email,action,entity,id,detail){append_('Logs',[Utilities.getUuid(),email,action,entity,id,detail,new Date()]);}
function escapeHtml_(s){return String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
