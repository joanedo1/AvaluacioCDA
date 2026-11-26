/**
 * APLICATIU DE SEGUIMENT CDA
 * Backend Google Apps Script
 *
 * Full de càlcul de dades: ID indicat a SPREADSHEET_ID.
 * Estructura esperada: model Registre longitudinal CDA v5.1
 */

const SPREADSHEET_ID = '1GO4XNg0M8yJTKHC5hz1_I0N70V0k7EGUC76liTBvX2M';
const SHEET_NAMES = {
  assessments: 'Avaluacions',
  students: 'Alumnat',
  enrollments: 'Escolarització',
  teachers: 'Professorat',
  groups: 'Grups',
  subjects: 'Matèries',
  schoolYears: 'Cursos escolars',
  levels: 'Nivells',
  competencies: 'Competències',
  criteria: 'Criteris',
  scale: 'Escala avaluació',
  config: 'Configuració'
};

function doGet(e) {
  const page = e && e.parameter && e.parameter.page;
  const isConfig = page === 'config';
  const file = isConfig ? 'Configuracio' : 'Index';
  // Fem servir una URL absoluta de la implementació: els enllaços relatius
  // dins l'iframe de Google Apps Script poden obrir una pàgina en blanc.
  const template = HtmlService.createTemplateFromFile(file);
  template.webAppUrl = ScriptApp.getService().getUrl();
  return template.evaluate()
    .setTitle(isConfig ? 'Configuració del registre CDA' : 'Seguiment de la Competència Digital de l’Alumnat')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// CONFIGURACIÓ: lectura i alta de dades mestres. Les taules comencen a la fila 3.
function configurationDefinitions_() {
  return {
    students:{title:'Alumnat',sheet:'Alumnat',desc:'Identificació de l’alumnat.',auto:'AL',fields:[['code','Codi alumne'],['surname','Cognoms',1],['firstName','Nom',1],['status','Situació',1,'Actiu'],['entryYear','Curs d’incorporació']]},
    teachers:{title:'Professorat',sheet:'Professorat',desc:'Docents avaluadors.',auto:'DOC',fields:[['code','Codi docent'],['surname','Cognoms',1],['firstName','Nom',1],['email','Correu electrònic'],['status','Situació',1,'Actiu']]},
    schoolYears:{title:'Cursos escolars',sheet:'Cursos escolars',desc:'Cursos escolars disponibles.',auto:'C',fields:[['code','Codi curs'],['year','Curs escolar (ex. 2026-2027)',1],['startDate','Data inici'],['endDate','Data final']]},
    groups:{title:'Grups',sheet:'Grups',desc:'Grups vinculats a curs i nivell.',auto:'G',fields:[['code','Codi grup'],['year','Curs escolar',1],['level','Nivell',1],['name','Nom del grup',1],['status','Situació',1,'Actiu']]},
    enrollments:{title:'Escolarització',sheet:'Escolarització',desc:'Cal una fila per alumne i curs escolar. És imprescindible per registrar avaluacions.',auto:'ESC',fields:[['id','ID escolarització'],['studentCode','Codi alumne',1],['year','Curs escolar',1],['level','Nivell',1],['groupCode','Codi grup'],['status','Situació',1,'Actiu'],['startDate','Data inici'],['endDate','Data fi'],['centre','Centre']]},
    subjects:{title:'Matèries i àrees',sheet:'Matèries',desc:'Matèries o àrees vinculables a les avaluacions.',auto:'M',fields:[['code','Codi matèria'],['name','Nom de la matèria o àrea',1],['area','Àrea / àmbit'],['status','Situació',1,'Activa']]},
    levels:{title:'Nivells',sheet:'Nivells',desc:'Catàleg de nivells educatius.',auto:'N',fields:[['code','Codi nivell'],['name','Nom del nivell',1],['stage','Etapa',1]]},
    competencies:{title:'Competències',sheet:'Competències',desc:'Codis de competència (CD1, CD2...).',auto:'CD',fields:[['code','Codi competència'],['name','Nom',1],['description','Descripció'],['status','Situació',1,'Activa']]},
    criteria:{title:'Criteris d’avaluació',sheet:'Criteris',desc:'El camp Competència ha de contenir el codi corresponent (p. ex. CD1).',auto:'CR',fields:[['id','ID criteri'],['normativeCode','Codi normatiu',1],['referenceLevel','Etapa i nivell de referència',1],['competency','Competència (codi)',1],['description','Descripció del criteri',1],['version','Versió curricular'],['status','Situació',1,'Actiu']]},
    scale:{title:'Escala d’avaluació',sheet:'Escala avaluació',desc:'Valors i descriptors que apareixeran al formulari.',auto:'Q',fields:[['code','Codi'],['value','Valor',1],['descriptor','Descriptor',1],['order','Ordre',1],['status','Situació',1,'Actiu']]},
    config:{title:'Configuració general',sheet:'Configuració',desc:'Paràmetres generals del registre.',fields:[['parameter','Paràmetre',1],['value','Valor',1],['observations','Observacions']]}
  };
}
function getConfigurationData(){
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID), defs=configurationDefinitions_(), data={};
  Object.keys(defs).forEach(k=>{const d=defs[k];data[k]=readTable_(ss,d.sheet,d.fields.length).map(r=>r.map(v=>v instanceof Date?Utilities.formatDate(v,Session.getScriptTimeZone(),'yyyy-MM-dd'):str_(v)));});
  return {definitions:defs,data:data,spreadsheetUrl:ss.getUrl()};
}
function addConfigurationRecord(key,payload){
  const defs=configurationDefinitions_(),d=defs[key]; if(!d)throw new Error('Categoria desconeguda.');
  const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{
    const ss=SpreadsheetApp.openById(SPREADSHEET_ID),sh=ss.getSheetByName(d.sheet);if(!sh)throw new Error('No existeix la pestanya '+d.sheet+'.');
    const row=d.fields.map(f=>String(payload[f[0]]||'').trim());
    d.fields.forEach((f,i)=>{if(f[2]&&!row[i])throw new Error('El camp «'+f[1]+'» és obligatori.');if(!row[i]&&f[3])row[i]=f[3];});
    if(d.auto&&!row[0]){const vals=sh.getLastRow()>2?sh.getRange(3,1,sh.getLastRow()-2,1).getDisplayValues().flat():[];let n=0;vals.forEach(v=>{const m=String(v).match(new RegExp('^'+d.auto+'(\\d+)$'));if(m)n=Math.max(n,+m[1]);});row[0]=d.auto+String(n+1).padStart(3,'0');}
    if(row[0]&&readTable_(ss,d.sheet,d.fields.length).some(r=>str_(r[0]).toLowerCase()===row[0].toLowerCase()))throw new Error('Ja existeix aquest identificador: '+row[0]);
    if(key==='enrollments'){
      if(!findByCode_(ss,SHEET_NAMES.students,1,row[1],5))throw new Error('No existeix aquest alumne. Dona’l d’alta primer.');
      if(!findByCode_(ss,SHEET_NAMES.schoolYears,2,row[2],4))throw new Error('No existeix aquest curs escolar. Dona’l d’alta primer.');
    }
    if(key==='groups'&&!findByCode_(ss,SHEET_NAMES.schoolYears,2,row[1],4))throw new Error('No existeix aquest curs escolar.');
    if(key==='criteria'&&!findByCode_(ss,SHEET_NAMES.competencies,1,row[3],4))throw new Error('No existeix aquesta competència.');
    const target=Math.max(sh.getLastRow()+1,3);sh.getRange(target,1,1,row.length).setValues([row]);
    return {ok:true,id:row[0],message:'Registre afegit correctament.'};
  }finally{lock.releaseLock();}
}


/** Retorna catàlegs i registres necessaris per omplir el formulari. */
function getInitialData() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const students = readTable_(ss, SHEET_NAMES.students, 5)
    .filter(r => isActive_(r[3]))
    .map(r => ({
      code: str_(r[0]),
      name: [str_(r[1]), str_(r[2])].filter(Boolean).join(', '),
      surname: str_(r[1]),
      firstName: str_(r[2])
    }))
    .filter(x => x.code && x.name);

  const enrollments = readTable_(ss, SHEET_NAMES.enrollments, 9)
    .filter(r => r[0] && r[1] && r[2] && isActive_(r[5]))
    .map(r => ({
      id: str_(r[0]),
      studentCode: str_(r[1]),
      schoolYear: str_(r[2]),
      level: str_(r[3]),
      groupCode: str_(r[4]),
      centre: str_(r[8])
    }));

  const teachers = readTable_(ss, SHEET_NAMES.teachers, 5)
    .filter(r => r[0] && isActive_(r[4]))
    .map(r => ({
      code: str_(r[0]),
      label: [str_(r[1]), str_(r[2])].filter(Boolean).join(', '),
      email: str_(r[3])
    }));

  const subjects = readTable_(ss, SHEET_NAMES.subjects, 4)
    .filter(r => r[0] && isActive_(r[3]))
    .map(r => ({ code: str_(r[0]), label: str_(r[1]) }));

  const years = readTable_(ss, SHEET_NAMES.schoolYears, 4)
    .filter(r => r[1])
    .map(r => str_(r[1]));

  const competencies = readTable_(ss, SHEET_NAMES.competencies, 4)
    .filter(r => r[0] && isActive_(r[3]))
    .map(r => ({ code: str_(r[0]), label: str_(r[1] || r[0]) }));

  const criteria = readTable_(ss, SHEET_NAMES.criteria, 7)
    .filter(r => r[0] && isActive_(r[6]))
    .map(r => ({
      id: str_(r[0]),
      normativeCode: str_(r[1]),
      referenceLevel: str_(r[2]),
      competency: str_(r[3]),
      description: str_(r[4]),
      version: str_(r[5])
    }));

  const scale = readTable_(ss, SHEET_NAMES.scale, 5)
    .filter(r => r[1] && isActive_(r[4]))
    .sort((a, b) => Number(a[3] || 0) - Number(b[3] || 0))
    .map(r => ({ value: str_(r[1]), descriptor: str_(r[2]) }));

  const groups = readTable_(ss, SHEET_NAMES.groups, 5)
    .filter(r => r[0] && isActive_(r[4]))
    .map(r => ({ code: str_(r[0]), year: str_(r[1]), level: str_(r[2]), name: str_(r[3]) }));

  const userEmail = Session.getActiveUser().getEmail() || '';
  const matchedTeacher = teachers.find(t => t.email && t.email.toLowerCase() === userEmail.toLowerCase());

  return {
    students, enrollments, teachers, subjects, years, competencies, criteria, scale, groups,
    userEmail,
    defaultTeacherCode: matchedTeacher ? matchedTeacher.code : '',
    spreadsheetUrl: ss.getUrl(),
    warnings: buildWarnings_({students, enrollments, teachers, subjects, years, competencies, criteria, scale})
  };
}

/** Desa una avaluació nova al final de la taula Avaluacions. */
function saveAssessment(form) {
  validateForm_(form);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(SHEET_NAMES.assessments);
    if (!sh) throw new Error('No s’ha trobat la pestanya Avaluacions.');

    const student = findByCode_(ss, SHEET_NAMES.students, 1, form.studentCode, 5);
    if (!student) throw new Error('El codi d’alumne no existeix a la base de dades.');

    const enrollment = findByCode_(ss, SHEET_NAMES.enrollments, 1, form.enrollmentId, 9);
    if (!enrollment) throw new Error('No s’ha trobat el registre d’escolarització seleccionat.');
    if (str_(enrollment[1]) !== str_(form.studentCode)) {
      throw new Error('El registre d’escolarització no correspon a l’alumne seleccionat.');
    }
    if (str_(enrollment[2]) !== str_(form.schoolYear)) {
      throw new Error('El curs escolar no coincideix amb el registre d’escolarització.');
    }

    const criterion = findByCode_(ss, SHEET_NAMES.criteria, 1, form.criterionId, 7);
    if (!criterion) throw new Error('El criteri seleccionat no existeix.');
    if (str_(criterion[3]) !== str_(form.competencyCode)) {
      throw new Error('El criteri no correspon a la competència seleccionada.');
    }

    const teacher = findByCode_(ss, SHEET_NAMES.teachers, 1, form.teacherCode, 5);
    if (!teacher) throw new Error('El docent seleccionat no existeix a la base de dades.');
    const subject = findByCode_(ss, SHEET_NAMES.subjects, 1, form.subjectCode, 4);
    if (!subject) throw new Error('La matèria o àrea seleccionada no existeix.');

    const status = str_(form.status);
    const grade = status === 'Avaluat' ? str_(form.grade) : '';
    if (status === 'Avaluat' && !grade) throw new Error('Cal indicar una qualificació quan l’estat és «Avaluat».');

    const now = new Date();
    const id = 'AV-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss') +
      '-' + Utilities.getUuid().slice(0, 6).toUpperCase();
    const studentName = [str_(student[1]), str_(student[2])].filter(Boolean).join(', ');
    const date = form.assessmentDate ? new Date(form.assessmentDate + 'T12:00:00') : now;
    const email = Session.getActiveUser().getEmail() || '';

    // Column order is aligned with the Avaluacions sheet in model v5.1 (A:T).
    const row = [
      id,                              // A ID avaluació
      str_(form.studentCode),          // B Codi alumne
      studentName,                     // C Alumne (consulta)
      str_(form.enrollmentId),         // D ID escolarització
      str_(enrollment[2]),             // E Curs escolar
      str_(enrollment[3]),             // F Nivell
      str_(enrollment[4]),             // G Codi grup
      str_(form.competencyCode),       // H Codi competència
      str_(form.criterionId),          // I ID criteri
      str_(form.subjectCode),          // J Codi matèria
      str_(form.teacherCode),          // K Codi docent
      date,                            // L Data d’avaluació
      str_(form.period),               // M Període
      status,                          // N Estat d’avaluació
      grade,                           // O Qualificació
      str_(form.activity),             // P Activitat / situació d’aprenentatge
      str_(form.evidenceUrl),          // Q Enllaç a l’evidència
      str_(form.observations),         // R Observacions
      now,                             // S Data de modificació
      email                            // T Modificat per
    ];

    const targetRow = Math.max(sh.getLastRow() + 1, 3);
    sh.getRange(targetRow, 1, 1, row.length).setValues([row]);
    sh.getRange(targetRow, 12).setNumberFormat('dd/MM/yyyy');
    sh.getRange(targetRow, 19).setNumberFormat('dd/MM/yyyy HH:mm');

    return { ok: true, id, row: targetRow, studentName, message: 'Avaluació desada correctament.' };
  } finally {
    lock.releaseLock();
  }
}

/** Llista avaluacions recents d'un alumne, per comprovar el registre. */
function getRecentAssessments(studentCode) {
  if (!studentCode) return [];
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sh = ss.getSheetByName(SHEET_NAMES.assessments);
  const last = sh.getLastRow();
  if (last < 3) return [];
  const data = sh.getRange(3, 1, last - 2, 20).getValues();
  return data.filter(r => str_(r[1]) === str_(studentCode))
    .slice(-8).reverse()
    .map(r => ({
      id: str_(r[0]),
      date: r[11] instanceof Date ? Utilities.formatDate(r[11], Session.getScriptTimeZone(), 'dd/MM/yyyy') : str_(r[11]),
      competency: str_(r[7]),
      criterion: str_(r[8]),
      status: str_(r[13]),
      grade: str_(r[14]),
      subject: str_(r[9])
    }));
}

function validateForm_(f) {
  if (!f) throw new Error('No s’han rebut les dades del formulari.');
  const required = [
    ['studentCode', 'alumne'], ['enrollmentId', 'escolarització'], ['schoolYear', 'curs escolar'],
    ['competencyCode', 'competència'], ['criterionId', 'criteri'], ['subjectCode', 'matèria'],
    ['teacherCode', 'docent'], ['period', 'període'], ['status', 'estat']
  ];
  required.forEach(([key, label]) => {
    if (!str_(f[key])) throw new Error('Cal seleccionar ' + label + '.');
  });
  if (f.evidenceUrl && !/^https:\/\/\S+$/i.test(f.evidenceUrl)) {
    throw new Error('L’enllaç a l’evidència ha de començar per https://');
  }
}

function readTable_(ss, sheetName, width) {
  const sh = ss.getSheetByName(sheetName);
  if (!sh) throw new Error('No s’ha trobat la pestanya «' + sheetName + '».');
  const last = sh.getLastRow();
  if (last < 3) return [];
  return sh.getRange(3, 1, last - 2, width).getValues();
}

function findByCode_(ss, sheetName, codeColumn, code, width) {
  const rows = readTable_(ss, sheetName, width);
  const wanted = str_(code);
  return rows.find(r => str_(r[codeColumn - 1]) === wanted) || null;
}

function isActive_(value) {
  const v = str_(value).toLowerCase();
  return !v || ['actiu', 'activa', 'sí', 'si', 'true', '1'].includes(v);
}

function str_(v) {
  return v === null || v === undefined ? '' : String(v).trim();
}

function buildWarnings_(d) {
  const warnings = [];
  if (!d.students.length) warnings.push('No hi ha alumnat actiu a la pestanya Alumnat.');
  if (!d.enrollments.length) warnings.push('No hi ha registres a Escolarització. Cal crear una fila per alumne i curs abans d’introduir avaluacions.');
  if (!d.teachers.length) warnings.push('No hi ha professorat actiu a la pestanya Professorat.');
  if (!d.subjects.length) warnings.push('No hi ha matèries actives a la pestanya Matèries.');
  if (!d.years.length) warnings.push('No hi ha cursos escolars configurats.');
  if (!d.criteria.length) warnings.push('No hi ha criteris actius a la pestanya Criteris.');
  if (!d.scale.length) warnings.push('No hi ha escala de qualificació activa.');
  return warnings;
}
