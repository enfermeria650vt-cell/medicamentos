// ===== EDADES AL DIA EN LOS WORD DE INDICACIONES (11-dic-2026) =====
// Corrige SOLO el número de "Edad: NN" de cada .docx de la carpeta INDICACIONES MEDICAS,
// calculado con la fecha de nacimiento que trae el mismo Word (FN / F/N / Fecha de nacimiento).
// No toca nada más del documento (edita el XML del Word directamente, sin convertirlo).
// Antes de cambiar un archivo guarda una copia en la subcarpeta _RESPALDO_EDADES.
var EDAD_FOLDER_ID = '1worGuGb8fm79t-4A_3AztA-zxymcpyZf';
var EDAD_MESES = { enero:1, febrero:2, marzo:3, abril:4, mayo:5, junio:6, julio:7, agosto:8, septiembre:9, setiembre:9, octubre:10, noviembre:11, diciembre:12 };

function edadXmlDecode_(s) {
  return String(s).replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
}
function edadTextoParrafo_(p) {
  var t = '', re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\/>/g, m;
  while ((m = re.exec(p))) t += (m[1] != null ? edadXmlDecode_(m[1]) : '\t');
  return t;
}
function edadFNac_(texto) {
  var m = texto.match(/\bF\s*\/?\s*\.?\s*N\s*\.?\s*:?\s*(\d{1,2})\s*\/\s*(\d{1,2})\s*\/\s*(\d{4})/i)
       || texto.match(/nacimiento\s*:?\s*(\d{1,2})\s*\/\s*(\d{1,2})\s*\/\s*(\d{4})/i);
  if (m) return [+m[1], +m[2], +m[3]];
  m = texto.match(/nacimiento\s*:?\s*(\d{1,2})\s*(?:de\s+)?([a-záéíóú]+)\s*(?:de\s+)?(\d{4})/i);
  if (m && EDAD_MESES[m[2].toLowerCase()]) return [+m[1], EDAD_MESES[m[2].toLowerCase()], +m[3]];
  return null;
}
function edadCalc_(fn, hoy) {
  var e = hoy.getFullYear() - fn[2];
  if (hoy.getMonth() + 1 < fn[1] || (hoy.getMonth() + 1 === fn[1] && hoy.getDate() < fn[0])) e--;
  return e;
}
// Devuelve {xml, antes, ahora, msg}. xml === null si no hay que cambiar nada.
function edadAjustarXml_(xml, hoy) {
  var paras = xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) || [];
  var textos = paras.map(edadTextoParrafo_);
  var fn = edadFNac_(textos.join('\n'));
  if (!fn) return { xml: null, msg: 'sin fecha de nacimiento en el Word' };
  var nueva = edadCalc_(fn, hoy);
  if (!(nueva > 30 && nueva < 120)) return { xml: null, msg: 'edad calculada rara: ' + nueva };
  for (var i = 0; i < textos.length; i++) {
    var m = textos[i].match(/Edad\s*:\s*(\d{1,3})/i);
    if (!m) continue;
    var actual = +m[1];
    if (actual === nueva) return { xml: null, antes: actual, ahora: nueva, msg: 'ya estaba bien (' + actual + ')' };
    var ini = m.index + m[0].length - m[1].length, fin = ini + m[1].length;
    // reemplazar los dígitos aunque Word los haya partido en varios <w:t> (ej. "8" + "4")
    var p = paras[i], re = /(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)|<w:tab\/>/g, mm, pos = 0, nuevoP = '', last = 0, puesto = false, ok = true;
    while ((mm = re.exec(p))) {
      var txt = mm[2] != null ? edadXmlDecode_(mm[2]) : '\t';
      var a0 = Math.max(ini, pos), a1 = Math.min(fin, pos + txt.length);
      if (mm[2] != null && a0 < a1) {
        if (mm[2] !== txt) { ok = false; break; }
        var t2 = txt.slice(0, a0 - pos) + (puesto ? '' : String(nueva)) + txt.slice(a1 - pos);
        puesto = true;
        nuevoP += p.slice(last, mm.index) + mm[1] + t2 + mm[3];
        last = mm.index + mm[0].length;
      }
      pos += txt.length;
    }
    nuevoP = (ok && puesto) ? nuevoP + p.slice(last) : null;
    if (!nuevoP) return { xml: null, msg: 'el número de la edad está partido en el Word, no se tocó' };
    var chk = edadTextoParrafo_(nuevoP).match(/Edad\s*:\s*(\d{1,3})/i);
    if (!chk || +chk[1] !== nueva) return { xml: null, msg: 'verificación falló, no se tocó' };
    var k = xml.indexOf(p);
    return { xml: xml.slice(0, k) + nuevoP + xml.slice(k + p.length), antes: actual, ahora: nueva, msg: actual + ' → ' + nueva };
  }
  return { xml: null, msg: 'no tiene renglón "Edad:"' };
}
function edadesWord_(aplicar) {
  var hoy = new Date(), out = [], cambiados = 0;
  var carpeta = DriveApp.getFolderById(EDAD_FOLDER_ID), it = carpeta.getFiles(), resp = null;
  while (it.hasNext()) {
    var f = it.next(), nom = f.getName();
    if (!/\.docx$/i.test(nom) || /RECETARIO/i.test(nom)) continue;
    try {
      var blobs = Utilities.unzip(f.getBlob().setContentType('application/zip')), idx = -1;
      for (var i = 0; i < blobs.length; i++) if (blobs[i].getName() === 'word/document.xml') { idx = i; break; }
      if (idx < 0) { out.push(nom + ': no se pudo leer'); continue; }
      var r = edadAjustarXml_(blobs[idx].getDataAsString('UTF-8'), hoy);
      out.push(nom + ': ' + r.msg);
      if (!r.xml || !aplicar) continue;
      if (!resp) { var rs = carpeta.getFoldersByName('_RESPALDO_EDADES'); resp = rs.hasNext() ? rs.next() : carpeta.createFolder('_RESPALDO_EDADES'); }
      f.makeCopy(nom.replace(/\.docx$/i, '') + ' (antes ' + Utilities.formatDate(hoy, 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd') + ').docx', resp);
      blobs[idx] = Utilities.newBlob(r.xml, 'application/xml', 'word/document.xml');
      var zip = Utilities.zip(blobs, nom).setContentType('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
      Drive.Files.update({}, f.getId(), zip);
      cambiados++;
    } catch (e) { out.push(nom + ': ERROR ' + e); }
  }
  var res = (aplicar ? 'APLICADO' : 'SIMULACIÓN') + ' — ' + cambiados + ' cambiados\n' + out.join('\n');
  Logger.log(res);
  return res;
}
function edadesWordSimular() { return edadesWord_(false); }
function edadesWordAplicar() { return edadesWord_(true); }
// Corre todos los días a las 4 AM: si alguien cumplió años, su Word se corrige solo.
function instalarTriggerEdades() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'edadesWordAplicar') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('edadesWordAplicar').timeBased().everyDays(1).atHour(4).create();
  Logger.log('Trigger diario de edades instalado');
}
