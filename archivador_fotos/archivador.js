// ============================================================
//  ARCHIVADOR DE FOTOS — Agua en Red IMSS
//  Vigila Descargas, clasifica y archiva fotos de WhatsApp
// ============================================================

const chokidar  = require("chokidar");
const readline  = require("readline");
const fs        = require("fs");
const path      = require("path");
const XLSX      = require("xlsx");
const { execFileSync } = require("child_process");

// ── CONFIGURACIÓN ──────────────────────────────────────────

// Carpeta de descargas donde WhatsApp guarda las fotos
const CARPETA_DESCARGAS = path.join("C:\\", "Users", "GERENCIA", "Downloads");

// Carpeta compartida en red (servidor)
const BASE_EVIDENCIAS = process.env.EVIDENCIAS_DIR ||
  "\\\\192.168.1.50\\SERVIDOR\\Documents\\SERVIDOR\\Administracion\\2026\\04.-SERVICIO\\01.-EVIDENCIAS DE SERVICIOS\\01.- AGUA EN RED";

// Excel de control (en Escritorio)
const RUTA_EXCEL = path.join(
  "C:\\", "Users", "GERENCIA", "OneDrive", "Escritorio",
  "CONTROL DE INFORMES AGUA EN RED FER.xlsx"
);

// ── CARPETAS DE UNIDADES (nombres exactos en el servidor) ──
const UNIDADES = {
  "14":  "01.- Unidad No. 14",
  "45":  "02.- Unidad No. 45",
  "46":  "03.- Unidad No. 46",
  "89":  "04.- Unidad No. 89",
  "110": "05.- Unidad No.110",
  "180": "06.- Unidad No. 180",
  "6":   "07.- Unidad No. 06 Ocotlán",
  "06":  "07.- Unidad No. 06 Ocotlán",
  "7":   "08.- Unidad No. 07 Lagos de Moreno",
  "07":  "08.- Unidad No. 07 Lagos de Moreno",
  "9":   "09.- Unidad No. 09 Ciudad Guzman",
  "09":  "09.- Unidad No. 09 Ciudad Guzman",
  "21":  "10.- Unidad No. 21 Tepatitlán",
  "42":  "11.- Unidad No. 42 Pto Vallarta",
};

// ── CARPETAS DE MESES (nombres exactos en el servidor) ─────
const MESES = [
  "1.- ENERO",
  "2.- FEBRERO",
  "3.-MARZO",
  "4.-ABRIL",
  "5.-MAYO",
  "6.-JUNIO",
  "7.-JULIO",
  "8.-AGOSTO",
  "9.-SEPTIEMBRE",
  "10.-OCTUBRE",
  "11.-NOVIEMBRE",
  "12.-DICIEMBRE",
];

// ── ACTIVIDADES ────────────────────────────────────────────
// carpeta: nombre exacto de la carpeta en el servidor
// excel:   nombre de la columna en el Excel de control
const ACTIVIDADES = {
  "d":   { carpeta: "1.LIMPIEZA DE DISPENSADORES",       excel: "LIMPIEZA DE DISPENSADORES"   },
  "r":   { carpeta: "2. RETROLAVADO",                    excel: "RETROLAVADO"                  },
  "i":   { carpeta: "3. INSTALACION RETIRO DISPENSADORES", excel: "INSTALACIÓN DE DISPENSADOR" },
  "re":  { carpeta: "3. INSTALACION RETIRO DISPENSADORES", excel: "RETIRO DE DISPENSADORES"    },
  "clo": { carpeta: "4. CLORACION",                      excel: "CLORADO DE CISTERNA"          },
  "cl":  { carpeta: "5. MEDICION DE CLORO",              excel: "MEDICIÓN DE CLORO"            },
  "c":   { carpeta: "7.LIMPIEZA DE CISTERNA",            excel: "LAVADO DE CISTERNA"           },
  "ca":  { carpeta: "Limpieza Caseta",                   excel: "LIMPIEZA DE CASETA"           },
  "e":   { carpeta: "Extras",                            excel: "EXTRAS"                       },
  "rep": { carpeta: "Reparacion",                        excel: "EXTRAS"                       },
};

// ── ESTADO ─────────────────────────────────────────────────
const cola       = [];
let procesando   = false;
let ultimaUnidad = null;

// ── READLINE ───────────────────────────────────────────────
const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
const preguntar = (texto) => new Promise((res) => rl.question(texto, res));

// ── AYUDA ──────────────────────────────────────────────────
function mostrarAyuda() {
  console.log("\n  ┌──────┬─────────────────────────────────────┐");
  console.log("  │ Cod  │ Carpeta                             │");
  console.log("  ├──────┼─────────────────────────────────────┤");
  for (const [cod, info] of Object.entries(ACTIVIDADES)) {
    console.log(`  │ ${cod.padEnd(4)} │ ${info.carpeta.padEnd(35)} │`);
  }
  console.log("  │ s    │ Saltar esta foto                    │");
  console.log("  └──────┴─────────────────────────────────────┘\n");
}

// ── ARCHIVAR FOTO ──────────────────────────────────────────
function archivarFoto(archivoOrigen, unidad, actCod, fecha) {
  const act  = ACTIVIDADES[actCod];
  const mes  = MESES[fecha.getMonth()];
  const dir  = path.join(BASE_EVIDENCIAS, unidad, mes, act.carpeta);

  fs.mkdirSync(dir, { recursive: true });

  const pad  = (n) => String(n).padStart(2, "0");
  const base = `${fecha.getFullYear()}${pad(fecha.getMonth()+1)}${pad(fecha.getDate())}_${pad(fecha.getHours())}${pad(fecha.getMinutes())}${pad(fecha.getSeconds())}`;
  const ext  = path.extname(archivoOrigen);

  let nombre = `${base}${ext}`;
  let i = 1;
  while (fs.existsSync(path.join(dir, nombre))) {
    nombre = `${base}_${i}${ext}`;
    i++;
  }

  const destino = path.join(dir, nombre);
  fs.copyFileSync(archivoOrigen, destino, fs.constants.COPYFILE_EXCL);
  execFileSync("powershell.exe", [
    "-NoProfile", "-NonInteractive", "-Command",
    "Add-Type -AssemblyName Microsoft.VisualBasic; [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($args[0], [Microsoft.VisualBasic.FileIO.UIOption]::OnlyErrorDialogs, [Microsoft.VisualBasic.FileIO.RecycleOption]::SendToRecycleBin)",
    archivoOrigen,
  ], { stdio: "ignore" });
  return { dir, nombre };
}

// ── ACTUALIZAR EXCEL ───────────────────────────────────────
function actualizarExcel(unidad, actCod, fecha) {
  if (!fs.existsSync(RUTA_EXCEL)) {
    console.log("  ⚠️  Excel no encontrado, se omite el registro.");
    return;
  }
  try {
    const wb         = XLSX.readFile(RUTA_EXCEL);
    const nombreHoja = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"][fecha.getMonth()];
    if (!wb.SheetNames.includes(nombreHoja)) return;

    const sheet   = wb.Sheets[nombreHoja];
    const data    = XLSX.utils.sheet_to_json(sheet, { header: 1 });
    if (!data.length) return;

    const headers = data[0].map((h) => (h ? String(h).trim() : ""));
    const colU    = headers.indexOf("UNIDAD");
    const colA    = headers.indexOf(ACTIVIDADES[actCod].excel);
    if (colU === -1 || colA === -1) return;

    // Buscar por número de unidad (ej: "HGZ 14")
    // El Excel usa nombres como "HGZ 14", el servidor usa "01.- Unidad No. 14"
    // Necesitamos el nombre del Excel: derivarlo del código de unidad
    const numUnidad  = Object.keys(UNIDADES).find(k => UNIDADES[k] === unidad);
    const EXCEL_NOMBRE = {
      "14": "HGZ 14",  "45": "HGR 45",   "46": "HGR 46",  "89": "HGZ 89",
      "110": "HGR 110","180": "HGR 180",  "6": "HGZMF 06", "06": "HGZMF 06",
      "7": "HGZ 07",   "07": "HGZ 07",   "9": "HGZMF 09", "09": "HGZMF 09",
      "21": "HGZ 21",  "42": "HGZMF 42",
    };
    const nombreExcel = EXCEL_NOMBRE[numUnidad];
    if (!nombreExcel) return;

    const filaIdx = data.findIndex(
      (row, i) => i > 0 && row[colU] && String(row[colU]).trim() === nombreExcel
    );
    if (filaIdx === -1) return;

    const dia = fecha.getDate();
    const val = data[filaIdx][colA];
    let nuevo;

    if (!val || String(val).trim() === "") {
      nuevo = String(dia);
    } else {
      const dias = String(val).split(",").map((d) => d.trim());
      if (!dias.includes(String(dia))) {
        dias.push(String(dia));
        dias.sort((a, b) => Number(a) - Number(b));
        nuevo = dias.join(", ");
      } else return;
    }

    const celda = XLSX.utils.encode_cell({ r: filaIdx, c: colA });
    sheet[celda] = { t: "s", v: nuevo };
    XLSX.writeFile(wb, RUTA_EXCEL);
    console.log(`  📊 Excel actualizado → ${nombreExcel} día ${dia}`);
  } catch (e) {
    console.error(`  [Excel] Error: ${e.message}`);
  }
}

// ── PROCESAR COLA ──────────────────────────────────────────
async function procesarCola() {
  if (procesando || cola.length === 0) return;
  procesando = true;

  while (cola.length > 0) {
    const archivo = cola.shift();
    if (!fs.existsSync(archivo)) continue;

    const nombre     = path.basename(archivo);
    const fecha      = fs.statSync(archivo).mtime;
    const pendientes = cola.length;

    console.log("\n" + "─".repeat(54));
    console.log(`  📷  ${nombre}`);
    if (pendientes > 0) console.log(`       (${pendientes} foto${pendientes > 1 ? "s" : ""} más en espera)`);
    console.log("─".repeat(54));

    // Unidad
    let unidad = null;
    while (!unidad) {
      const hint  = ultimaUnidad ? ` (Enter = ${ultimaUnidad})` : " (ej: 14, 21, 45)";
      const input = (await preguntar(`  Unidad${hint}: `)).trim();

      if (input === "" && ultimaUnidad) {
        unidad = ultimaUnidad;
      } else if (input.toLowerCase() === "s") {
        console.log("  ⏭️  Foto saltada.\n");
        unidad = "SALTAR";
        break;
      } else if (UNIDADES[input]) {
        unidad = UNIDADES[input];
        ultimaUnidad = unidad;
      } else {
        console.log("  ⚠️  Número no reconocido. Intenta de nuevo o escribe 's' para saltar.");
      }
    }
    if (unidad === "SALTAR") continue;

    // Actividad
    let actCod = null;
    while (!actCod) {
      const input = (await preguntar("  Actividad (d/r/i/re/cl/clo/c/ca/e/rep  ?=ayuda  s=saltar): "))
        .trim().toLowerCase();

      if (input === "?") { mostrarAyuda(); continue; }
      if (input === "s") { console.log("  ⏭️  Foto saltada.\n"); actCod = "SALTAR"; break; }
      if (ACTIVIDADES[input]) { actCod = input; }
      else console.log("  ⚠️  Código no válido. Escribe ? para ver la lista.");
    }
    if (actCod === "SALTAR") continue;

    // Archivar
    try {
      const { nombre: destNombre } = archivarFoto(archivo, unidad, actCod, fecha);
      actualizarExcel(unidad, actCod, fecha);
      console.log(`  ✅ ${unidad} / ${ACTIVIDADES[actCod].carpeta} → ${destNombre}\n`);
    } catch (e) {
      console.error(`  ❌ Error: ${e.message}\n`);
    }
  }

  procesando = false;
  console.log("  ⏳ Esperando nuevas fotos de WhatsApp...\n");
}

// ── VIGILAR DESCARGAS ──────────────────────────────────────
const watcher = chokidar.watch(CARPETA_DESCARGAS, {
  ignored: /(^|[\/\\])\../,
  persistent: true,
  ignoreInitial: true,
  awaitWriteFinish: { stabilityThreshold: 1500, pollInterval: 200 },
});

watcher.on("add", (filePath) => {
  const nombre = path.basename(filePath).toLowerCase();
  if (!nombre.startsWith("whatsapp image")) return;

  cola.push(filePath);
  const hora = new Date().toLocaleTimeString("es-MX");
  console.log(`\n  [${hora}] 📥 Nueva foto detectada (${cola.length} en cola)`);
  procesarCola();
});

// ── INICIO ─────────────────────────────────────────────────
try {
  fs.accessSync(BASE_EVIDENCIAS, fs.constants.R_OK | fs.constants.W_OK);
} catch (e) {
  console.error("\n  ❌ No se puede acceder a la carpeta compartida:");
  console.error(`     ${BASE_EVIDENCIAS}`);
  console.error(`     Windows reportó: ${e.message}`);
  console.error("     Ábrela primero en el Explorador de archivos para iniciar sesión");
  console.error("     o configura EVIDENCIAS_DIR con una ruta accesible.\n");
  process.exit(1);
}

console.log("\n" + "═".repeat(54));
console.log("    Archivador de Fotos — Agua en Red IMSS");
console.log("═".repeat(54));
console.log(`  Vigilando:  ${CARPETA_DESCARGAS}`);
console.log(`  Destino:    ${BASE_EVIDENCIAS}`);
console.log("─".repeat(54));
console.log("  Descarga fotos desde WhatsApp y aparecerán");
console.log("  aquí automáticamente para clasificarlas.");
console.log("═".repeat(54) + "\n");
console.log("  ⏳ Esperando fotos...\n");
