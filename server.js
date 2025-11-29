// Colriojas – App de Fichaje COMPLETA con:
// - Persistencia en data.json
// - Copias de seguridad automáticas en /backups
// - Exportar Excel
// - Empleados + Admin + Fichaje
// - Interfaz azul moderna en /


import express from "express";
import cors from "cors";
import bodyParser from "body-parser";
import ExcelJS from "exceljs";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const app = express();
app.use(cors());
app.use(bodyParser.json());

const PORT = process.env.PORT || 3001;
const ADMIN_PIN = "0000";

// -----------------------------------------------------
//   CONFIGURACIÓN DE ARCHIVOS
// -----------------------------------------------------

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const DATA_PATH = path.join(__dirname, "data.json");
const BACKUP_DIR = path.join(__dirname, "backups");

// Crear carpeta backups si no existe
if (!fs.existsSync(BACKUP_DIR)) {
  fs.mkdirSync(BACKUP_DIR);
}

// Nombre del archivo de backup
function backupFilename() {
  const now = new Date();
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const dd = String(now.getDate()).padStart(2, "0");
  const hh = String(now.getHours()).padStart(2, "0");
  const mi = String(now.getMinutes()).padStart(2, "0");
  const ss = String(now.getSeconds()).padStart(2, "0");
  return "backup-" + yyyy + "-" + mm + "-" + dd + "_" + hh + "-" + mi + "-" + ss + ".json";
}

// Guardar copia completa
function saveBackup(db) {
  const filename = path.join(BACKUP_DIR, backupFilename());
  fs.writeFileSync(filename, JSON.stringify(db, null, 2), "utf8");
  console.log("📦 Copia de seguridad creada:", filename);
}

// -----------------------------------------------------
//   CARGAR BASE DE DATOS
// -----------------------------------------------------

function loadDb() {
  try {
    const raw = fs.readFileSync(DATA_PATH, "utf8");
    const db = JSON.parse(raw);

    if (!Array.isArray(db.employees)) db.employees = [];
    if (!Array.isArray(db.shifts)) db.shifts = [];

    // asegurar admin
    if (!db.employees.some(e => e.role === "admin")) {
      db.employees.push({
        id: 1,
        full_name: "Administrador",
        pin: ADMIN_PIN,
        role: "admin",
        is_active: true
      });
    }

    return db;
  } catch (e) {
    // Si no existe o está roto, crear uno nuevo
    const db = {
      employees: [
        { id: 1, full_name: "Administrador", pin: ADMIN_PIN, role: "admin", is_active: true },
        { id: 2, full_name: "Sol Escobar", pin: "1111", role: "employee", is_active: true },
        { id: 3, full_name: "Stephanie", pin: "2222", role: "employee", is_active: true }
      ],
      shifts: []
    };
    fs.writeFileSync(DATA_PATH, JSON.stringify(db, null, 2), "utf8");
    return db;
  }
}

function saveDb(db) {
  fs.writeFileSync(DATA_PATH, JSON.stringify(db, null, 2), "utf8");
  saveBackup(db);
}

let db = loadDb();
let employees = db.employees;
let shifts = db.shifts;

// -----------------------------------------------------
//   UTILIDADES
// -----------------------------------------------------

function nextEmpId() {
  return (employees.reduce((m, e) => Math.max(m, e.id), 0) || 0) + 1;
}

function nextShiftId() {
  return (shifts.reduce((m, s) => Math.max(m, s.id), 0) || 0) + 1;
}

function nowISO() {
  const fmt = new Intl.DateTimeFormat("sv-SE", {
    timeZone: "Europe/Madrid",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
    hour12: false
  });
  const parts = fmt.formatToParts(new Date());
  const d = Object.fromEntries(parts.map(p => [p.type, p.value]));
  return d.year + "-" + d.month + "-" + d.day + "T" + d.hour + ":" + d.minute + ":" + d.second;
}

function fmtLocal(ts) {
  if (!ts) return "";
  return new Date(ts).toLocaleString("es-ES", { timeZone: "Europe/Madrid" });
}

// -----------------------------------------------------
//   LOGIN
// -----------------------------------------------------

app.post("/api/login", (req, res) => {
  const { pin } = req.body;
  const emp = employees.find(e => e.pin === String(pin) && e.is_active);
  if (!emp) return res.status(401).json({ error: "PIN incorrecto" });
  res.json(emp);
});

// -----------------------------------------------------
//   FICHAJE
// -----------------------------------------------------

app.post("/api/clock", (req, res) => {
  const { employee_id, action } = req.body;

  const emp = employees.find(e => e.id === employee_id && e.is_active);
  if (!emp) return res.status(400).json({ error: "Empleado no válido" });

  if (action === "in") {
    if (shifts.find(s => s.employee_id === employee_id && !s.end_ts)) {
      return res.status(400).json({ error: "Ya tienes una entrada abierta" });
    }

    shifts.push({
      id: nextShiftId(),
      employee_id,
      full_name: emp.full_name,
      start_ts: nowISO(),
      end_ts: null
    });

    saveDb({ employees, shifts });
    return res.json({ ok: true, message: "Entrada registrada" });
  }

  if (action === "out") {
    const open = shifts.find(s => s.employee_id === employee_id && !s.end_ts);
    if (!open) return res.status(400).json({ error: "No hay entrada abierta" });

    open.end_ts = nowISO();

    saveDb({ employees, shifts });
    return res.json({ ok: true, message: "Salida registrada" });
  }

  return res.status(400).json({ error: "Acción no válida" });
});

// -----------------------------------------------------
//   MIDDLEWARE ADMIN
// -----------------------------------------------------

function requireAdmin(req, res, next) {
  const pin = req.headers["x-admin-pin"] || req.query.admin_pin;
  if (pin !== ADMIN_PIN) return res.status(401).json({ error: "PIN admin incorrecto" });
  next();
}

// -----------------------------------------------------
//   EMPLEADOS (ADMIN)
// -----------------------------------------------------

app.get("/api/employees", requireAdmin, (req, res) => {
  res.json(employees);
});

app.post("/api/employees", requireAdmin, (req, res) => {
  const { full_name, pin } = req.body;

  if (!full_name || !pin)
    return res.json({ error: "Falta nombre o pin" });

  const emp = {
    id: nextEmpId(),
    full_name,
    pin: String(pin),
    role: "employee",
    is_active: true
  };

  employees.push(emp);
  saveDb({ employees, shifts });

  res.json(emp);
});

// -----------------------------------------------------
//   SHIFTS JSON (ADMIN)
// -----------------------------------------------------

app.get("/api/shifts", requireAdmin, (req, res) => {
  const rows = shifts.map(s => {
    let minutes = 0;
    if (s.end_ts) {
      minutes = Math.round((new Date(s.end_ts) - new Date(s.start_ts)) / 60000);
    }
    return {
      ...s,
      start_local: fmtLocal(s.start_ts),
      end_local: fmtLocal(s.end_ts),
      minutes
    };
  });

  res.json(rows);
});

// -----------------------------------------------------
//   EXPORTAR EXCEL
// -----------------------------------------------------

app.get("/api/shifts/export", requireAdmin, async (req, res) => {
  const rows = shifts.map(s => {
    let minutes = 0;
    if (s.end_ts) minutes = Math.round((new Date(s.end_ts) - new Date(s.start_ts)) / 60000);
    return {
      empleado: s.full_name,
      entrada: fmtLocal(s.start_ts),
      salida: fmtLocal(s.end_ts),
      minutos: minutes,
      horas: minutes / 60
    };
  });

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Fichajes");

  sheet.columns = [
    { header: "Empleado", key: "empleado", width: 30 },
    { header: "Entrada", key: "entrada", width: 24 },
    { header: "Salida", key: "salida", width: 24 },
    { header: "Minutos", key: "minutos", width: 12 },
    { header: "Horas", key: "horas", width: 12 }
  ];

  rows.forEach(r => sheet.addRow(r));
  sheet.getRow(1).font = { bold: true };

  res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition", "attachment; filename=fichajes_colriojas.xlsx");

  await workbook.xlsx.write(res);
  res.end();
});

// -----------------------------------------------------
//   PÁGINA WEB SIN BACKTICKS INTERNOS (CORREGIDO)
// -----------------------------------------------------

app.get("/", (req, res) => {
  res.setHeader("Content-Type", "text/html; charset=utf-8");
  res.send("<!doctype html>" +
"<html lang='es'>" +
"<head>" +
"<meta charset='utf-8'/>" +
"<title>Colriojas – Fichaje</title>" +
"<style>" +
"body{margin:0;font-family:Arial;background:#e0f2fe;color:#0f172a;padding-bottom:40px}" +
"header{background:#0ea5e9;color:#fff;padding:12px 20px;display:flex;justify-content:space-between}" +
".tabs button{border:none;padding:8px 15px;border-radius:20px;margin-left:6px;cursor:pointer}" +
".tabs .active{background:#fff;color:#0ea5e9}" +
".card{background:#fff;margin:20px auto;padding:20px;border-radius:18px;max-width:700px;box-shadow:0 8px 25px rgba(15,23,42,.08)}" +
".btn{padding:10px 15px;border:none;border-radius:10px;font-weight:bold;cursor:pointer}" +
".btn-primary{background:#0ea5e9;color:#fff}" +
".btn-green{background:#16a34a;color:#fff}" +
".btn-red{background:#dc2626;color:#fff}" +
"input{padding:10px;width:100%;border:1px solid #ccc;border-radius:10px;margin-top:5px}" +
"table{width:100%;border-collapse:collapse;margin-top:10px;font-size:14px}" +
"th,td{padding:6px;border-bottom:1px solid #ccc}" +
"th{background:#f1f5f9}" +
"</style>" +
"</head>" +

"<body>" +

"<header>" +
"<h2>Colriojas – Fichaje</h2>" +
"<div class='tabs'>" +
"<button id='tab1' class='active' onclick='tab(1)'>Kiosko</button>" +
"<button id='tab2' onclick='tab(2)'>Admin</button>" +
"</div></header>" +

"<div id='view1' class='card'>" +
"<h3>Fichaje de empleados</h3>" +
"<div id='login'><p>PIN:</p>" +
"<input id='pin'/>" +
"<button class='btn btn-primary' style='margin-top:10px' onclick='login()'>Entrar</button>" +
"<p id='msg' style='color:red'></p></div>" +

"<div id='kiosk' style='display:none'>" +
"<p>Hola <b id='empName'></b></p>" +
"<button class='btn btn-green' style='width:100%' onclick='clock(\"in\")'>Fichar ENTRADA</button>" +
"<button class='btn btn-red' style='width:100%;margin-top:10px' onclick='clock(\"out\")'>Fichar SALIDA</button>" +
"<p id='msgClock' style='margin-top:10px'></p></div></div>" +

"<div id='view2' class='card' style='display:none'>" +
"<h3>Panel Admin</h3>" +

"<div id='adminLogin'>" +
"<p>PIN admin:</p>" +
"<input id='adminPin'/>" +
"<button class='btn btn-primary' style='margin-top:10px' onclick='adminLogin()'>Entrar</button>" +
"<p id='adminMsg' style='color:red'></p></div>" +

"<div id='adminPanel' style='display:none;margin-top:20px'>" +
"<h3>Empleados</h3>" +
"<div>" +
"<input id='newName' placeholder='Nombre'/>" +
"<input id='newPIN' placeholder='PIN' style='max-width:100px'/>" +
"<button class='btn btn-primary' onclick='newEmp()'>Añadir</button></div>" +
"<p id='empMsg'></p>" +
"<div id='empList'></div>" +

"<h3 style='margin-top:20px'>Fichajes</h3>" +
"<button class='btn btn-primary' onclick='excel()'>Descargar Excel</button>" +
"<div id='shiftList' style='margin-top:10px'></div></div></div>" +

"<script>" +

// --- JS SIN BACKTICKS PARA EVITAR ERRORES ---
"let empleado=null,adminPinMem=null;" +

"function tab(n){" +
"document.getElementById('tab1').classList.toggle('active',n===1);" +
"document.getElementById('tab2').classList.toggle('active',n===2);" +
"document.getElementById('view1').style.display=n===1?'block':'none';" +
"document.getElementById('view2').style.display=n===2?'block':'none';}" +

"async function login(){" +
"const pin=document.getElementById('pin').value;" +
"const r=await fetch('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({pin})});" +
"const d=await r.json();" +
"if(!r.ok){document.getElementById('msg').textContent=d.error;return;}" +
"empleado=d;" +
"document.getElementById('login').style.display='none';" +
"document.getElementById('kiosk').style.display='block';" +
"document.getElementById('empName').textContent=d.full_name;}" +

"async function clock(action){" +
"const r=await fetch('/api/clock',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({employee_id:empleado.id,action})});" +
"const d=await r.json();" +
"document.getElementById('msgClock').textContent=d.error||d.message;}" +

"async function adminLogin(){" +
"const pin=document.getElementById('adminPin').value;" +
"const r=await fetch('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({pin})});" +
"const d=await r.json();" +
"if(!r.ok||d.role!=='admin'){document.getElementById('adminMsg').textContent='PIN admin incorrecto';return;}" +
"adminPinMem=pin;" +
"document.getElementById('adminLogin').style.display='none';" +
"document.getElementById('adminPanel').style.display='block';" +
"loadEmployees();loadShifts();}" +

"async function loadEmployees(){" +
"const r=await fetch('/api/employees',{headers:{'x-admin-pin':adminPinMem}});" +
"const data=await r.json();" +
"let html='<table><tr><th>Nombre</th><th>PIN</th><th>Rol</th></tr>';" +
"data.forEach(function(e){html+='<tr><td>'+e.full_name+'</td><td>'+e.pin+'</td><td>'+e.role+'</td></tr>';});" +
"html+='</table>';" +
"document.getElementById('empList').innerHTML=html;}" +

"async function newEmp(){" +
"const full_name=document.getElementById('newName').value;" +
"const pin=document.getElementById('newPIN').value;" +
"const r=await fetch('/api/employees',{method:'POST',headers:{'Content-Type':'application/json','x-admin-pin':adminPinMem},body:JSON.stringify({full_name,pin})});" +
"const d=await r.json();" +
"document.getElementById('empMsg').textContent=d.error||'Empleado creado';loadEmployees();}" +

"async function loadShifts(){" +
"const r=await fetch('/api/shifts',{headers:{'x-admin-pin':adminPinMem}});" +
"const data=await r.json();" +
"let html='<table><tr><th>Empleado</th><th>Entrada</th><th>Salida</th><th>Minutos</th></tr>';" +
"data.forEach(function(s){html+='<tr><td>'+s.full_name+'</td><td>'+(s.start_local||'')+'</td><td>'+(s.end_local||'')+'</td><td>'+s.minutes+'</td></tr>';});" +
"html+='</table>';" +
"document.getElementById('shiftList').innerHTML=html;}" +

"function excel(){window.open('/api/shifts/export?admin_pin='+adminPinMem,'_blank');}" +

"</script>" +

"</body></html>"
  );
});

// -----------------------------------------------------
//   INICIAR SERVIDOR
// -----------------------------------------------------

app.listen(PORT, () => {
  console.log("🚀 Backend Colriojas funcionando en http://localhost:" + PORT);
});
