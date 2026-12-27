/**
 * Fotos de usados - AG Tecnología
 * Guarda en Google Drive las fotos que se suben desde la página de presupuestos
 * y anota los enlaces en la hoja STOCK USADOS (columnas ID y FOTOS).
 *
 * 1. Cambiá la clave de acá abajo (mínimo 8 caracteres).
 * 2. Ejecutá una vez la función fotosConfigurar.
 * 3. Implementar > Nueva implementación > Aplicación web
 *    Ejecutar como: Yo · Quién tiene acceso: Cualquier persona
 */
const FOTOS_CLAVE = 'CAMBIAR-CLAVE';

const FOTOS_HOJA_GID   = 811789166; // hoja STOCK USADOS
const FOTOS_CARPETA    = 'Fotos usados AG';
const FOTOS_MAX        = 8;         // fotos por equipo
const FOTOS_MAX_BASE64 = 6000000;   // unos 4,5 MB por foto
const FOTOS_DIAS_BORRAR = 7;        // días sin el equipo en la hoja antes de borrar sus fotos
const FOTOS_FALLOS_MAX = 10;        // claves incorrectas antes de bloquear 10 minutos

/** Se ejecuta una sola vez: crea las columnas, los códigos y la carpeta. Repetirla no duplica nada. */
function fotosConfigurar() {
  if (!fotosClaveLista_()) throw new Error('Primero cambiá FOTOS_CLAVE por una clave de 8 caracteres o más.');
  const t = fotosTabla_(true);
  fotosPonerIds_(t, 2, t.hoja.getLastRow(), false);
  fotosCarpeta_();
  const existe = n => ScriptApp.getProjectTriggers().some(x => x.getHandlerFunction() === n);
  if (!existe('fotosAlEditar')) ScriptApp.newTrigger('fotosAlEditar').forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet()).onEdit().create();
  if (!existe('fotosLimpiar')) ScriptApp.newTrigger('fotosLimpiar').timeBased().everyDays(1).atHour(4).create();
}

/**
 * Corre sola una vez por día. Manda a la papelera las fotos de equipos que llevan
 * FOTOS_DIAS_BORRAR días fuera de STOCK USADOS. La fecha en que faltó el equipo queda en la
 * descripción del archivo; si el equipo vuelve a la hoja, se borra esa marca y la foto se conserva.
 */
function fotosLimpiar() {
  fotosConBloqueo_(() => {
    const t = fotosTabla_(false);
    if (!t.filas.some(f => String(f[0]).trim())) return; // hoja vacía: puede ser un accidente, no se toca nada
    const enHoja = {};
    t.filas.forEach(f => { enHoja[f[t.cId]] = true; fotosIds_(f[t.cFotos]).forEach(id => { enHoja[id] = true; }); });
    const archivos = fotosCarpeta_().getFiles(), MARCA = 'Sin equipo desde ';
    while (archivos.hasNext()) {
      const a = archivos.next(), m = a.getName().match(/^(U\d+)_\d+\.jpg$/);
      if (!m || a.isTrashed()) continue; // solo fotos subidas desde la página
      const marca = a.getDescription() || '';
      if (enHoja[m[1]] || enHoja[a.getId()]) { if (marca) a.setDescription(''); continue; }
      const desde = Date.parse(marca.replace(MARCA, ''));
      if (isNaN(desde)) a.setDescription(MARCA + new Date().toISOString());
      else if (Date.now() - desde >= FOTOS_DIAS_BORRAR * 86400000) a.setTrashed(true);
    }
  });
}

/** Le da código a los equipos nuevos cuando se cargan en la hoja. */
function fotosAlEditar(e) {
  if (!e || !e.range || e.range.getSheet().getSheetId() !== FOTOS_HOJA_GID) return;
  fotosConBloqueo_(() => fotosPonerIds_(fotosTabla_(false), e.range.getRow(), e.range.getLastRow(), true));
}

/** Devuelve una foto en base64 para que la página la pueda copiar. Solo fotos anotadas en la hoja. */
function doGet(e) {
  return fotosResponder_(() => {
    const id = String((e && e.parameter && e.parameter.foto) || '');
    if (!id) return { listo: fotosClaveLista_() };
    const t = fotosTabla_(false);
    if (!t.filas.some(f => fotosIds_(f[t.cFotos]).indexOf(id) >= 0)) throw new Error('Foto no encontrada');
    const blob = DriveApp.getFileById(id).getBlob();
    return { mime: blob.getContentType(), datos: Utilities.base64Encode(blob.getBytes()) };
  });
}

/** Sube o quita una foto. Siempre pide la clave. */
function doPost(e) {
  return fotosResponder_(() => {
    const p = JSON.parse(e.postData.contents);
    fotosRevisarClave_(p.clave);
    return fotosConBloqueo_(() => {
      const t = fotosTabla_(false);
      const i = fotosBuscarFila_(t, p.equipo || {});
      const nFila = i + 2;
      if (!t.filas[i][t.cId]) fotosPonerIds_(t, nFila, nFila, false);
      const celda = t.hoja.getRange(nFila, t.cFotos + 1);
      let ids = fotosIds_(t.filas[i][t.cFotos]);

      if (p.accion === 'subir') {
        if (ids.length >= FOTOS_MAX) throw new Error('Máximo ' + FOTOS_MAX + ' fotos por equipo');
        const datos = String(p.datos || '');
        // Todo JPEG empieza así en base64
        if (datos.indexOf('/9j/') !== 0 || datos.length > FOTOS_MAX_BASE64) throw new Error('La foto no es válida o es muy pesada');
        const nombre = t.filas[i][t.cId] + '_' + (ids.length + 1) + '.jpg';
        const archivo = fotosCarpeta_().createFile(Utilities.newBlob(Utilities.base64Decode(datos), 'image/jpeg', nombre));
        archivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        ids = ids.concat(archivo.getId());
      } else if (p.accion === 'quitar') {
        if (ids.indexOf(p.foto) < 0) throw new Error('Esa foto no es de este equipo');
        ids = ids.filter(x => x !== p.foto);
        // Solo manda a la papelera archivos de la carpeta de fotos (un enlace pegado a mano no se borra)
        const archivo = DriveApp.getFileById(p.foto), padres = archivo.getParents(), carpeta = fotosCarpeta_().getId();
        while (padres.hasNext()) if (padres.next().getId() === carpeta) { archivo.setTrashed(true); break; }
      } else throw new Error('Acción desconocida');

      celda.setValue(ids.map(x => 'https://drive.google.com/file/d/' + x + '/view').join(' '));
      return { id: t.filas[i][t.cId], fotos: ids };
    });
  });
}

// ─── Internas ────────────────────────────────────────────────────────────────
function fotosClaveLista_() { return FOTOS_CLAVE !== 'CAMBIAR-CLAVE' && FOTOS_CLAVE.length >= 8; }

function fotosRevisarClave_(clave) {
  if (!fotosClaveLista_()) throw new Error('Falta configurar la clave en Apps Script');
  const cache = CacheService.getScriptCache(), fallos = Number(cache.get('fallos') || 0);
  if (fallos >= FOTOS_FALLOS_MAX) throw new Error('Demasiados intentos. Probá en 10 minutos');
  if (clave !== FOTOS_CLAVE) { cache.put('fallos', String(fallos + 1), 600); throw new Error('Clave incorrecta'); }
}

function fotosResponder_(fn) {
  let r;
  try { r = Object.assign({ ok: true }, fn()); } catch (err) { r = { ok: false, error: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON);
}

function fotosConBloqueo_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { lock.releaseLock(); }
}

function fotosTabla_(crear) {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheets().find(h => h.getSheetId() === FOTOS_HOJA_GID);
  if (!hoja) throw new Error('No encuentro la hoja STOCK USADOS');
  const leer = () => hoja.getRange(1, 1, Math.max(hoja.getLastRow(), 1), hoja.getLastColumn()).getDisplayValues();
  let v = leer();
  const col = n => v[0].findIndex(x => String(x).trim().toUpperCase() === n);
  if (crear) ['ID', 'FOTOS'].forEach(n => {
    if (col(n) >= 0) return;
    const c = hoja.getLastColumn() + 1;
    if (c > hoja.getMaxColumns()) hoja.insertColumnAfter(hoja.getMaxColumns());
    hoja.getRange(1, c).setValue(n);
    v = leer();
  });
  if (col('ID') < 0 || col('FOTOS') < 0) throw new Error('Falta ejecutar fotosConfigurar');
  return { hoja: hoja, filas: v.slice(1), cId: col('ID'), cFotos: col('FOTOS') };
}

/** Pone código a las filas con equipo que no lo tienen. En una fila copiada, renueva el código y no arrastra las fotos. */
function fotosPonerIds_(t, desde, hasta, revisarCopias) {
  const props = PropertiesService.getScriptProperties();
  for (let n = Math.max(desde, 2); n <= hasta; n++) {
    const f = t.filas[n - 2];
    if (!f || !String(f[0]).trim()) continue;
    const copia = revisarCopias && f[t.cId] && t.filas.filter(x => x[t.cId] === f[t.cId]).length > 1;
    if (f[t.cId] && !copia) continue;
    const usados = t.filas.map(x => Number(String(x[t.cId]).replace(/^U/, '')) || 0);
    const num = Math.max(1000, Number(props.getProperty('ultimoId') || 0), ...usados) + 1;
    props.setProperty('ultimoId', String(num));
    f[t.cId] = 'U' + num;
    t.hoja.getRange(n, t.cId + 1).setValue(f[t.cId]);
    if (copia) { f[t.cFotos] = ''; t.hoja.getRange(n, t.cFotos + 1).setValue(''); }
  }
}

/** Busca por código; si la página todavía no lo tiene, por los datos del equipo. */
function fotosBuscarFila_(t, eq) {
  const limpio = x => String(x == null ? '' : x).trim();
  const son = [];
  t.filas.forEach((f, i) => {
    const igual = eq.id ? f[t.cId] === eq.id
      : (eq.datos || []).length === 5 && [0, 1, 2, 3, 6].every((c, k) => limpio(f[c]) === limpio(eq.datos[k])) && limpio(f[0]);
    if (igual) son.push(i);
  });
  if (son.length !== 1) throw new Error(son.length ? 'Hay más de un equipo igual. Actualizá la página en unos minutos' : 'No encuentro el equipo en la planilla. Actualizá la página');
  return son[0];
}

function fotosIds_(celda) { return String(celda || '').match(/[-\w]{25,}/g) || []; }

function fotosCarpeta_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('carpeta');
  if (id) { try { const c = DriveApp.getFolderById(id); if (!c.isTrashed()) return c; } catch (_) {} }
  const nueva = DriveApp.createFolder(FOTOS_CARPETA);
  props.setProperty('carpeta', nueva.getId());
  return nueva;
}
