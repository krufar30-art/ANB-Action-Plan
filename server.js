require('dotenv').config();
const express = require('express');
const helmet = require('helmet');
const cookieParser = require('cookie-parser');
const rateLimit = require('express-rate-limit');
const bcrypt = require('bcryptjs');
const jwt = require('jsonwebtoken');
const multer = require('multer');
const { google } = require('googleapis');
const ExcelJS = require('exceljs');
const PDFDocument = require('pdfkit');
const crypto = require('crypto');

const app = express();
const PORT = process.env.PORT || 10000;
const YEAR = '2569';
const SHEETS = {
  Users:['userId','email','name','role','passwordHash','active','createdAt'],
  Projects:['projectId','year','name','strategy','standard','group','owner','startDate','endDate','budgetApproved','budgetSource','objective','target','status','progress','approvalStatus','submittedAt','approvedBy','approvedAt','createdAt','updatedAt'],
  Activities:['activityId','projectId','name','owner','startDate','endDate','status','progress','notes','updatedAt'],
  Expenses:['expenseId','projectId','activityId','date','category','description','amount','documentNo','driveUrl','recordedBy','createdAt'],
  KPIs:['kpiId','projectId','name','unit','target','actual','method','evidenceUrl','updatedAt'],
  Logs:['logId','userEmail','action','entity','entityId','detail','createdAt']
};
const PROJECTS = [
 ['พัฒนาศักยภาพเด็กปฐมวัย ดี เก่ง มีสุข','กลยุทธ์ที่ 1, 2, 3','มาตรฐานปฐมวัย','วิชาการ',152500,''],
 ['ยกระดับผลสัมฤทธิ์ทางการเรียน','กลยุทธ์ที่ 1, 2, 3','มาตรฐานที่ 1 และ 3','วิชาการ',481000,''],
 ['พัฒนาเทคโนโลยี นวัตกรรมเพื่อการศึกษา และพัฒนาระบบข้อมูลสารสนเทศ','กลยุทธ์ที่ 2, 3','มาตรฐานที่ 2 และ 3','วิชาการ','',''],
 ['พัฒนาผู้เรียนเพียรสู่คุณธรรม','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 2 และ 3','บริหารทั่วไป',287500,''],
 ['พัฒนาครูและบุคลากรมืออาชีพ','กลยุทธ์ที่ 3','มาตรฐานที่ 2','บริหารบุคคล',36000,''],
 ['พัฒนาระบบการบริหารจัดการตามหลักธรรมาภิบาล','กลยุทธ์ที่ 2','มาตรฐานที่ 2','บริหารทั่วไป','',''],
 ['ระบบดูแลช่วยเหลือนักเรียน','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 2','บริหารทั่วไป','',''],
 ['อาคารสถานที่และพัฒนาสิ่งแวดล้อมภายในโรงเรียน','กลยุทธ์ที่ 2','มาตรฐานที่ 2','บริหารทั่วไป','',''],
 ['โรงเรียนสุขภาพดี','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 2','บริหารทั่วไป',23910,''],
 ['สถานศึกษาสีขาวปลอดยาเสพติดและอบายมุข','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 2','บริหารทั่วไป','',''],
 ['วันสำคัญ','กลยุทธ์ที่ 1, 2','มาตรฐานที่ 1 และ 3','บริหารทั่วไป','',''],
 ['1 อำเภอ 1 โรงเรียนคุณภาพ','กลยุทธ์ที่ 2, 3','มาตรฐานที่ 1, 2 และ 3','วิชาการ','',''],
 ['อาหารกลางวันในโรงเรียน','กลยุทธ์ที่ 1','มาตรฐานที่ 1','บริหารทั่วไป',168300,'เทศบาลตำบลจอมบึง']
];

let sheetsApi, driveApi;
function googleClients(){
  if(sheetsApi && driveApi) return;
  if(!process.env.GOOGLE_SERVICE_ACCOUNT_JSON) throw new Error('ยังไม่ได้ตั้งค่า GOOGLE_SERVICE_ACCOUNT_JSON');
  const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
  const auth = new google.auth.GoogleAuth({credentials, scopes:['https://www.googleapis.com/auth/spreadsheets','https://www.googleapis.com/auth/drive']});
  sheetsApi = google.sheets({version:'v4',auth}); driveApi = google.drive({version:'v3',auth});
}
async function getRows(tab){
  googleClients();
  const r=await sheetsApi.spreadsheets.values.get({spreadsheetId:process.env.GOOGLE_SHEET_ID,range:`${tab}!A:Z`});
  const values=r.data.values||[]; const headers=values[0]||SHEETS[tab];
  return values.slice(1).filter(row=>row.some(v=>v!=='' )).map(row=>Object.fromEntries(headers.map((h,i)=>[h,row[i]??''])));
}
async function appendRow(tab,obj){
  googleClients(); const headers=SHEETS[tab];
  await sheetsApi.spreadsheets.values.append({spreadsheetId:process.env.GOOGLE_SHEET_ID,range:`${tab}!A:Z`,valueInputOption:'USER_ENTERED',insertDataOption:'INSERT_ROWS',requestBody:{values:[headers.map(h=>obj[h]??'')]}});
}
async function ensureSheets(){
  googleClients();
  const meta=await sheetsApi.spreadsheets.get({spreadsheetId:process.env.GOOGLE_SHEET_ID});
  const existing=new Set((meta.data.sheets||[]).map(s=>s.properties.title));
  for(const [tab,headers] of Object.entries(SHEETS)){
    if(!existing.has(tab)) await sheetsApi.spreadsheets.batchUpdate({spreadsheetId:process.env.GOOGLE_SHEET_ID,requestBody:{requests:[{addSheet:{properties:{title:tab}}}]}});
    const current=await sheetsApi.spreadsheets.values.get({spreadsheetId:process.env.GOOGLE_SHEET_ID,range:`${tab}!A1:Z1`}).catch(()=>({data:{values:[]}}));
    if(!current.data.values?.length) await sheetsApi.spreadsheets.values.update({spreadsheetId:process.env.GOOGLE_SHEET_ID,range:`${tab}!A1`,valueInputOption:'RAW',requestBody:{values:[headers]}});
  }
  const projects=await getRows('Projects');
  if(!projects.length){ for(const p of PROJECTS){const now=new Date().toISOString(); await appendRow('Projects',{projectId:crypto.randomUUID(),year:YEAR,name:p[0],strategy:p[1],standard:p[2],group:p[3],budgetApproved:p[4],budgetSource:p[5],status:'ร่าง',progress:0,approvalStatus:'ยังไม่เสนอ',createdAt:now,updatedAt:now});} }
  const users=await getRows('Users');
  if(!users.length && process.env.ADMIN_EMAIL && process.env.ADMIN_PASSWORD){
    await appendRow('Users',{userId:crypto.randomUUID(),email:process.env.ADMIN_EMAIL.toLowerCase(),name:process.env.ADMIN_NAME||'ผู้ดูแลระบบ',role:'admin',passwordHash:await bcrypt.hash(process.env.ADMIN_PASSWORD,12),active:'TRUE',createdAt:new Date().toISOString()});
  }
}
function auth(req,res,next){try{const token=req.cookies.anb_token||req.headers.authorization?.replace(/^Bearer /,''); if(!token) return res.status(401).json({error:'กรุณาเข้าสู่ระบบ'}); req.user=jwt.verify(token,process.env.JWT_SECRET); next();}catch(e){return res.status(401).json({error:'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่'});}}
function roles(...allowed){return (req,res,next)=>allowed.includes(req.user.role)?next():res.status(403).json({error:'ไม่มีสิทธิ์ดำเนินการ'});}
async function log(user,action,entity,id,detail=''){await appendRow('Logs',{logId:crypto.randomUUID(),userEmail:user.email,action,entity,entityId:id,detail,createdAt:new Date().toISOString()});}
app.use(helmet({contentSecurityPolicy:false})); app.use(express.json({limit:'2mb'})); app.use(cookieParser()); app.use(express.static('public'));
app.get('/health',(req,res)=>res.json({ok:true,service:'ANB School Action Plan'}));
app.post('/api/login',rateLimit({windowMs:15*60*1000,limit:10}),async(req,res)=>{try{const email=String(req.body.email||'').trim().toLowerCase(), password=String(req.body.password||''); const users=await getRows('Users'); const u=users.find(x=>String(x.email).toLowerCase()===email && String(x.active).toLowerCase()!=='false'); if(!u||!await bcrypt.compare(password,u.passwordHash)) return res.status(401).json({error:'อีเมลหรือรหัสผ่านไม่ถูกต้อง'}); const token=jwt.sign({email:u.email,name:u.name,role:u.role},process.env.JWT_SECRET,{expiresIn:'8h'}); res.cookie('anb_token',token,{httpOnly:true,sameSite:'lax',secure:process.env.NODE_ENV==='production',maxAge:8*60*60*1000}); await log(u,'LOGIN','session',''); res.json({user:{email:u.email,name:u.name,role:u.role}});}catch(e){res.status(500).json({error:e.message});}});
app.post('/api/logout',(req,res)=>{res.clearCookie('anb_token');res.json({ok:true});});
app.get('/api/me',auth,(req,res)=>res.json({user:req.user}));
app.get('/api/bootstrap',auth,async(req,res)=>{try{const [projects,expenses,activities,kpis]=await Promise.all(['Projects','Expenses','Activities','KPIs'].map(getRows)); const ps=projects.filter(p=>String(p.year)===YEAR).map(p=>({...p,spent:expenses.filter(e=>e.projectId===p.projectId).reduce((s,e)=>s+(Number(e.amount)||0),0)})); const budget=ps.reduce((s,p)=>s+(Number(p.budgetApproved)||0),0),spent=expenses.reduce((s,e)=>s+(Number(e.amount)||0),0);res.json({appName:'ANB School Action Plan',year:YEAR,user:req.user,stats:{projectCount:ps.length,totalBudget:budget,spent,remaining:budget-spent},projects:ps,expenses:expenses.slice(-15).reverse(),activities,kpis});}catch(e){res.status(500).json({error:e.message});}});
app.post('/api/projects/:id/submit',auth,async(req,res)=>{try{const rows=await getRows('Projects');const p=rows.find(x=>x.projectId===req.params.id);if(!p)return res.status(404).json({error:'ไม่พบโครงการ'});await updateRow('Projects','projectId',p.projectId,{approvalStatus:'รอตรวจสอบ',submittedAt:new Date().toISOString(),updatedAt:new Date().toISOString()});await log(req.user,'SUBMIT','project',p.projectId);res.json({ok:true});}catch(e){res.status(500).json({error:e.message});}});
async function updateRow(tab,key,value,patch){googleClients();const r=await sheetsApi.spreadsheets.values.get({spreadsheetId:process.env.GOOGLE_SHEET_ID,range:`${tab}!A:Z`});const vals=r.data.values||[],headers=vals[0]||[];const idx=headers.indexOf(key),row=vals.findIndex((x,i)=>i>0&&x[idx]===String(value));if(row<1)throw new Error('ไม่พบข้อมูล');const old=Object.fromEntries(headers.map((h,i)=>[h,vals[row][i]??'']));const merged={...old,...patch};await sheetsApi.spreadsheets.values.update({spreadsheetId:process.env.GOOGLE_SHEET_ID,range:`${tab}!A${row+1}`,valueInputOption:'USER_ENTERED',requestBody:{values:[headers.map(h=>merged[h]??'')]}});}
app.post('/api/projects/:id/decision',auth,roles('admin','deputy','director'),async(req,res)=>{try{const {decision,comment=''}=req.body;if(!['ตรวจสอบผ่าน','อนุมัติ','ส่งกลับแก้ไข'].includes(decision))return res.status(400).json({error:'สถานะไม่ถูกต้อง'});const patch={approvalStatus:decision,updatedAt:new Date().toISOString()};if(decision==='อนุมัติ'){patch.approvedBy=req.user.email;patch.approvedAt=new Date().toISOString();}await updateRow('Projects','projectId',req.params.id,patch);await log(req.user,decision,'project',req.params.id,comment);res.json({ok:true});}catch(e){res.status(500).json({error:e.message});}});
app.post('/api/expenses',auth,async(req,res)=>{try{const b=req.body||{};if(!b.projectId||!b.description||!(Number(b.amount)>0))return res.status(400).json({error:'กรุณากรอกโครงการ รายละเอียด และจำนวนเงินให้ถูกต้อง'});const item={expenseId:crypto.randomUUID(),projectId:b.projectId,activityId:b.activityId||'',date:b.date||new Date().toISOString().slice(0,10),category:b.category||'',description:b.description,amount:Number(b.amount),documentNo:b.documentNo||'',driveUrl:b.driveUrl||'',recordedBy:req.user.email,createdAt:new Date().toISOString()};await appendRow('Expenses',item);await log(req.user,'ADD','expense',item.expenseId);res.json({ok:true,item});}catch(e){res.status(500).json({error:e.message});}});
const upload=multer({storage:multer.memoryStorage(),limits:{fileSize:10*1024*1024}});
app.post('/api/upload',auth,upload.single('file'),async(req,res)=>{try{if(!req.file)return res.status(400).json({error:'ไม่พบไฟล์'});googleClients();const f=await driveApi.files.create({requestBody:{name:`${Date.now()}_${req.file.originalname}`,parents:process.env.GOOGLE_DRIVE_FOLDER_ID?[process.env.GOOGLE_DRIVE_FOLDER_ID]:[]},media:{mimeType:req.file.mimetype,body:require('stream').Readable.from(req.file.buffer)},fields:'id,name,webViewLink'});res.json({id:f.data.id,name:f.data.name,url:f.data.webViewLink||`https://drive.google.com/file/d/${f.data.id}/view`});}catch(e){res.status(500).json({error:e.message});}});
app.get('/api/export.xlsx',auth,roles('admin','planner','deputy','director'),async(req,res)=>{try{const [projects,expenses]=await Promise.all([getRows('Projects'),getRows('Expenses')]);const wb=new ExcelJS.Workbook();for(const [name,rows] of [['โครงการ',projects],['ค่าใช้จ่าย',expenses]]){const ws=wb.addWorksheet(name);if(rows.length){ws.columns=Object.keys(rows[0]).map(k=>({header:k,key:k,width:22}));rows.forEach(r=>ws.addRow(r));}}res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');res.setHeader('Content-Disposition','attachment; filename="ANB_Action_Plan_2569.xlsx"');await wb.xlsx.write(res);res.end();}catch(e){res.status(500).json({error:e.message});}});
app.get('/api/export.pdf',auth,async(req,res)=>{try{const projects=await getRows('Projects');const doc=new PDFDocument({margin:40});res.setHeader('Content-Type','application/pdf');res.setHeader('Content-Disposition','attachment; filename="ANB_Action_Plan_2569.pdf"');doc.pipe(res);doc.fontSize(18).text('ANB School Action Plan - 2569');doc.moveDown();projects.filter(p=>p.year===YEAR).forEach((p,i)=>doc.fontSize(11).text(`${i+1}. ${p.name} | งบประมาณ ${p.budgetApproved||'-'} บาท | ${p.approvalStatus}`));doc.end();}catch(e){res.status(500).json({error:e.message});}});
app.get('*',(req,res)=>res.sendFile(require('path').join(__dirname,'public','index.html')));
app.listen(PORT,()=>{console.log(`ANB app listening on ${PORT}`); if(process.env.GOOGLE_SHEET_ID && process.env.GOOGLE_SERVICE_ACCOUNT_JSON){ensureSheets().then(()=>console.log('Google Sheets initialized')).catch(e=>console.error('Google Sheets initialization failed:',e.message));}});
