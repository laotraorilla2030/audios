const ID_SHEET = "1FQi0DjEPXHdc6VYNfVsPfcta_27at2vq_K9hRdUIjO0";

function doGet(){
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("App Institucional de Asistencia");
}

function login(usuario, clave){
  const user = norm(usuario);
  const pass = norm(clave);

  if (!user || !pass) {
    return { ok: false };
  }

  const datos = getRows_("USUARIOS");
  for (let i = 1; i < datos.length; i++) {
    if (norm(datos[i][0]) === user && norm(datos[i][1]) === pass) {
      return {
        ok: true,
        usuario: user,
        nombre: norm(datos[i][2]),
        rol: norm(datos[i][3]) || "Innovaciones"
      };
    }
  }

  return { ok: false };
}

function getSecciones(){
  const detalle = getSeccionesDetallado();
  return detalle.ok ? detalle.secciones : [];
}

function getSeccionesDetallado(){
  const ss = getSpreadsheet_();
  if (!ss) {
    return {
      ok: false,
      secciones: [],
      mensaje: "No se pudo abrir el spreadsheet. Verifica ID_SHEET y permisos del script."
    };
  }

  const hoja = ss.getSheetByName("SECCIONES");
  if (!hoja) {
    return {
      ok: false,
      secciones: [],
      mensaje: "No existe la hoja SECCIONES. Crea la hoja con columnas: A=ID, B=SECCION, C=ESTADO."
    };
  }

  const datos = hoja.getDataRange().getValues() || [];
  const secciones = [];
  let activos = 0;

  for (let i = 1; i < datos.length; i++) {
    const nombre = norm(datos[i][1]);
    const estado = norm(datos[i][2]).toLowerCase();

    if (estado === "activo") {
      activos++;
      if (nombre) {
        secciones.push(nombre);
      }
    }
  }

  if (!secciones.length) {
    return {
      ok: false,
      secciones: [],
      mensaje: activos
        ? "Hay filas activas, pero faltan nombres en columna B (SECCION)."
        : "No hay secciones activas en SECCIONES. Usa estado ACTIVO en columna C."
    };
  }

  return { ok: true, secciones: secciones };
}

function getEstudiantes(seccion){
  const sec = norm(seccion);
  const datos = getRows_("ESTUDIANTES");
  const lista = [];

  for (let i = 1; i < datos.length; i++) {
    if (norm(datos[i][1]) === sec && norm(datos[i][3]).toLowerCase() === "activo") {
      lista.push({
        id: norm(datos[i][0]),
        nombre: norm(datos[i][2])
      });
    }
  }

  return lista;
}

function guardarAsistencia(fecha, seccion, lista, usuario){
  if (!fecha || !seccion || !Array.isArray(lista) || !lista.length) {
    return false;
  }

  const hoja = getSheet_("ASISTENCIA");
  if (!hoja) {
    return false;
  }

  const actor = norm(usuario) || "sistema";
  const ts = new Date().getTime();
  const sec = norm(seccion);

  const rows = lista.map((e) => ([
    ts,
    fecha,
    sec,
    norm(e.id),
    norm(e.nombre),
    norm(e.estado) || "A",
    actor
  ]));

  const startRow = hoja.getLastRow() + 1;
  hoja.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);

  return true;
}


function getResumenAsistencia(){
  const datos = getRows_("ASISTENCIA");
  const resumen = { A: 0, T: 0, F: 0, J: 0, total: 0 };

  for (let i = 1; i < datos.length; i++) {
    const estado = norm(datos[i][5]).toUpperCase();
    if (resumen.hasOwnProperty(estado)) {
      resumen[estado] += 1;
      resumen.total += 1;
    }
  }

  return resumen;
}

function getHistorialReciente(limit){
  const max = Number(limit) || 20;
  const datos = getRows_("ASISTENCIA");
  const out = [];

  for (let i = datos.length - 1; i >= 1 && out.length < max; i--) {
    out.push({
      fecha: norm(datos[i][1]),
      seccion: norm(datos[i][2]),
      estudiante: norm(datos[i][4]),
      estado: norm(datos[i][5]),
      usuario: norm(datos[i][6])
    });
  }

  return out;
}
function getReporteEstudiante(estudianteId){
  const id = norm(estudianteId);
  const datos = getRows_("ASISTENCIA");
  const resumen = { A: 0, T: 0, F: 0, J: 0, total: 0 };

  for (let i = 1; i < datos.length; i++) {
    if (norm(datos[i][3]) !== id) {
      continue;
    }

    const estado = norm(datos[i][5]).toUpperCase();
    if (resumen.hasOwnProperty(estado)) {
      resumen[estado] += 1;
      resumen.total += 1;
    }
  }

  return resumen;
}

function getRows_(sheetName){
  const hoja = getSheet_(sheetName);
  if (!hoja) {
    return [];
  }

  const range = hoja.getDataRange();
  if (!range) {
    return [];
  }

  return range.getValues() || [];
}

function getSheet_(sheetName){
  const ss = getSpreadsheet_();
  return ss ? ss.getSheetByName(sheetName) : null;
}

function getSpreadsheet_(){
  try {
    return SpreadsheetApp.openById(ID_SHEET);
  } catch (error) {
    return null;
  }
}

function norm(value){
  return String(value || "").trim();
}
