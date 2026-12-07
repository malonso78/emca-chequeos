const APP_TITLE = 'EMCA · Hoja de chequeo enfermero';
const FOLDER_NAME = 'EMCA - Chequeos enfermería';
const SHEET_NAME = 'Histórico de chequeos EMCA';

const SECTIONS = [
  {name:'01. Monitor Desfibrilador', items:[
    '01. Verifique el encendido',
    '02. Prueba de usuario satisfactoria',
    '03. Nivel de baterías satisfactorio',
    '04. Terapia eléctrica y monitorización',
    '05. Cables monitorización',
    '06. Cables monitorización precordial',
    '07. Electrodos Multifunción',
    '08. Palas desfibrilación adulto/pediátrica/neonat',
    '09. Fungibles electroterapia conforme a estocaje',
    '10. Sincronizar Hora Monitor/Sistema de Despacho',
    '11. Peso del Monitor Desfibrilador'
  ]},
  {name:'02. Mochila Básica EMCA',items:['01. Peso y estocaje del material sanitario']},
  {name:'03. Mochilas Avanzadas SUAP',items:['01. Peso y estocaje del material sanitario']},
  {name:'04. Respirador Portátil ambulancia',items:['01. Prueba de usuario satisfactoria','02. Autonomía de la batería']},
  {name:'06. Aislamiento Vía Aérea',items:['01. Funcionamiento laringoscopio adultos','02. Funcionamiento laringoscopio pediátrico','03. Sistemas alternativos aislamiento de vía aérea']},
  {name:'07. Respirador Manual',items:['01. Presencia balón autohinchable y accesorios']},
  {name:'08. Pulsioxímetro (opcional)',items:['01. Prueba de usuario y nivel de baterías correcto']},
  {name:'09. Nevera Ambulancia',items:[
    '01. NEVERA UVI funcionando','02. Temperatura Actual','03. Temperatura Máxima','04. Temperatura Mínima',
    '05. NEVERA 2ª UVI funcionando (opcional)','06. Temperatura Actual','07. Temperatura Máxima','08. Temperatura Mínima'
  ]},
  {name:'10. Calienta Sueros',items:['01. Verifique el encendido','02. Temperatura actual']},
  {name:'11. Glucómetro',items:['01. Verifique el encendido']},
  {name:'12. Analizadores portátiles',items:['01. Verifique el encendido','02. Tarjetas de medición','03. Incidencia de medición']},
  {name:'13. Documentación',items:['01. Registro Enfermería EMCA','02. Estocaje del vehículo','03. Estocaje de almacenes','04. Formato de control de caducidades']},
  {name:'14. Control de Estupefacientes',items:['01. Estupefacientes EMCA conforme a estocaje','02. Estupefacientes almacén conforme a estocaje','03. Control de estupefacientes']},
  {name:'15. Otros',items:['01. Reposición EMCA','02. EPIS','03. Otros / observaciones']},
  {name:'16. Tablet Historia Clínica Digital en Movilidad',items:['Tablet Historia Clínica Digital']}
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(APP_TITLE)
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}


function doPost(e) {
  try {
    const payload = JSON.parse((e && e.parameter && e.parameter.payload) || '{}');
    const result = saveCheck(payload);
    const data = JSON.stringify({type:'emca-result', ok:true, result:result});
    return HtmlService.createHtmlOutput('<!doctype html><script>parent.postMessage(' + data + ', "*");</script>')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    const data = JSON.stringify({type:'emca-result', ok:false, error:String(err.message || err)});
    return HtmlService.createHtmlOutput('<!doctype html><script>parent.postMessage(' + data + ', "*");</script>')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

function getSections() { return SECTIONS; }

function saveCheck(payload) {
  if (!payload || !payload.meta || !payload.entries) throw new Error('Faltan datos del chequeo.');
  if (!payload.meta.name || !payload.meta.center || !payload.meta.date || !payload.meta.shift || !payload.meta.unit) {
    throw new Error('Completa centro, nombre, turno, fecha y unidad.');
  }
  const folder = getOrCreateFolder_();
  const ss = getOrCreateSpreadsheet_(folder);
  const sh = ss.getSheets()[0];
  const now = new Date();
  const stamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const safeName = String(payload.meta.name).replace(/[^\p{L}\p{N}_-]/gu,'_').slice(0,40);
  const fileName = 'EMCA_' + payload.meta.date + '_' + safeName + '_' + stamp;

  const doc = DocumentApp.create(fileName);
  const body = doc.getBody();
  body.appendParagraph(APP_TITLE).setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph('PROGRAMA EN PRUEBAS · Realizado BY MALONSO ENFERMERO').setItalic(true);
  body.appendParagraph('Centro: ' + payload.meta.center + '    Unidad: ' + payload.meta.unit);
  body.appendParagraph('Nombre: ' + payload.meta.name + '    Turno: ' + payload.meta.shift);
  body.appendParagraph('Fecha de turno: ' + payload.meta.date);
  body.appendParagraph('Fecha y hora de comunicación con el CCU: ' + (payload.meta.ccu || 'No indicado'));
  body.appendParagraph(' ');
  SECTIONS.forEach(section => {
    body.appendParagraph(section.name).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    section.items.forEach((item, i) => {
      const key = section.name + '|' + item + '|' + i;
      const e = payload.entries[key] || {};
      let line = item + ' — ' + (e.status || 'Sin marcar');
      if (e.temperature) line += ' | Temperatura: ' + e.temperature + ' °C';
      if (e.resolved) line += ' | Solucionado por el DUE';
      if (e.note) line += ' | Observación: ' + e.note;
      body.appendParagraph(line);
    });
  });
  if (payload.observations) {
    body.appendParagraph('Observaciones generales').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph(payload.observations);
  }
  body.appendParagraph('Firma Enfermero').setHeading(DocumentApp.ParagraphHeading.HEADING2);
  if (payload.signature) {
    const bytes = Utilities.base64Decode(payload.signature.split(',').pop());
    body.appendImage(Utilities.newBlob(bytes, 'image/png', 'firma.png')).setWidth(220);
  } else {
    body.appendParagraph('Sin firma digital');
  }
  body.appendParagraph('La firma indica que la revisión se ha realizado y es conforme a lo registrado.');
  doc.saveAndClose();

  const docFile = DriveApp.getFileById(doc.getId());
  const pdf = docFile.getAs(MimeType.PDF).setName(fileName + '.pdf');
  const pdfFile = folder.createFile(pdf);
  docFile.setTrashed(true);

  const values = [
    now, payload.meta.date, payload.meta.center, payload.meta.unit, payload.meta.name,
    payload.meta.shift, payload.meta.ccu || '', countStatus_(payload.entries,'Fallo'),
    countStatus_(payload.entries,'Conforme'), countStatus_(payload.entries,'No aplica'),
    payload.observations || '', pdfFile.getUrl(), JSON.stringify(payload.entries)
  ];
  if (sh.getLastRow() === 0) sh.appendRow(['Fecha de registro','Fecha turno','Centro','Unidad','Enfermero/a','Turno','Comunicación CCU','Fallos','Conformes','No aplica','Observaciones','PDF','Detalle JSON']);
  sh.appendRow(values);
  return {ok:true, pdfUrl:pdfFile.getUrl(), sheetUrl:ss.getUrl(), message:'Chequeo guardado en Drive.'};
}

function countStatus_(entries, status) {
  return Object.values(entries).filter(x => x && x.status === status).length;
}

function getOrCreateFolder_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('EMCA_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch(e) {} }
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('EMCA_FOLDER_ID', folder.getId());
  return folder;
}

function getOrCreateSpreadsheet_(folder) {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('EMCA_SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch(e) {} }
  const ss = SpreadsheetApp.create(SHEET_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(folder);
  props.setProperty('EMCA_SHEET_ID', ss.getId());
  const sh = ss.getSheets()[0];
  sh.setName('Registros');
  sh.setFrozenRows(1);
  return ss;
}