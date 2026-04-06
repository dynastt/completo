/**
 * Confirma ABA — Google Apps Script Backend v4
 * FIXES:
 *   - cargaId e cd SEMPRE salvos como STRING na planilha (evita comparação Number vs String)
 *   - getOrCreateSheet cria aba automaticamente com formatação completa
 *   - Formatação bonita com cores Magalu, linhas alternadas e status coloridos
 */

const SHEET_NAME   = '[ABA] Status';
const ARCHIVE_SHEET = '[ABA] Arquivadas';

// ── Criação / busca de aba ────────────────────────────────────────────────────
function getOrCreateSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const target = name || SHEET_NAME;
  let sheet = ss.getSheetByName(target);
  if (!sheet) {
    sheet = ss.insertSheet(target);
    setupSheetHeaders(sheet);
    // Se for a aba principal, congela e configura filtro automático
    if (target === SHEET_NAME) {
      sheet.setFrozenRows(1);
      sheet.getDataRange().createFilter();
    }
  }
  return sheet;
}

function setupSheetHeaders(sheet) {
  const headers = [
    'cargaId', 'cdIntermediario', 'filial',
    'statusRecebimento', 'dataRecebimento', 'usuarioRecebimento',
    'statusEnvio', 'dataEnvio', 'usuarioEnvio',
    'criadoEm', 'dataSaida'
  ];
  const hRange = sheet.getRange(1, 1, 1, headers.length);
  hRange.setValues([headers]);

  // Azul Magalu, texto branco, negrito, tamanho 11
  hRange
    .setBackground('#0078e6')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 36);

  // Larguras de coluna otimizadas
  const widths = [90, 120, 75, 155, 155, 230, 110, 155, 230, 155, 155];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));

  // Borda no header
  hRange.setBorder(
    true, true, true, true, true, true,
    '#005bbf', SpreadsheetApp.BorderStyle.SOLID_MEDIUM
  );
}

// ── Formatação das linhas de dados ───────────────────────────────────────────
function formatDataRows(sheet) {
  const last = sheet.getLastRow();
  if (last <= 1) return;
  const numCols = 11;

  for (let i = 2; i <= last; i++) {
    const rowRange = sheet.getRange(i, 1, 1, numCols);
    // Fundo alternado
    rowRange.setBackground(i % 2 === 0 ? '#eef3ff' : '#ffffff');
    rowRange.setFontColor('#222222');
    rowRange.setFontSize(10);
    rowRange.setVerticalAlignment('middle');
    sheet.setRowHeight(i, 28);

    // Borda suave
    rowRange.setBorder(
      false, false, true, false, false, false,
      '#d0d8f0', SpreadsheetApp.BorderStyle.SOLID
    );

    // Colorir statusRecebimento (col 4)
    const recCell = sheet.getRange(i, 4);
    const recVal  = String(recCell.getValue()).trim();
    if (recVal === 'RECEBIDO') {
      recCell.setBackground('#d1fae5').setFontColor('#16a34a').setFontWeight('bold');
    } else if (recVal === 'PENDENTE') {
      recCell.setBackground('#fff7ed').setFontColor('#d97706').setFontWeight('bold');
    }

    // Colorir statusEnvio (col 7)
    const envCell = sheet.getRange(i, 7);
    const envVal  = String(envCell.getValue()).trim();
    if (envVal === 'ENVIADO') {
      envCell.setBackground('#d1fae5').setFontColor('#16a34a').setFontWeight('bold');
    } else if (envVal === 'PENDENTE') {
      envCell.setBackground('#fff7ed').setFontColor('#d97706').setFontWeight('bold');
    }
  }
}

// ── Helper: garante string limpa ─────────────────────────────────────────────
function s(v) { return String(v == null ? '' : v).trim(); }

// ── Rota principal ────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const acao = data.acao;
    if (acao === 'registrarCarga')       return resposta(registrarCarga(data));
    if (acao === 'confirmarRecebimento') return resposta(confirmarRecebimento(data));
    if (acao === 'confirmarEnvioFilial') return resposta(confirmarEnvioFilial(data));
    if (acao === 'listarStatus')         return resposta(listarStatus(data));
    if (acao === 'arquivarCarga')        return resposta(arquivarCarga(data));
    if (acao === 'listarArquivadas')     return resposta(listarArquivadas(data));
    if (acao === 'enviarEmails')         return enviarEmailsParaFiliais(data);
    return resposta({ ok: false, erro: 'Ação desconhecida: ' + acao });
  } catch (err) {
    return resposta({ ok: false, erro: err.message });
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.acao === 'pixel') {
    try { logAberturaEmail(p.carga || '', p.filial || ''); } catch(_) {}
    return ContentService.createTextOutput('').setMimeType(ContentService.MimeType.TEXT);
  }
  return resposta({ ok: true, msg: 'Confirma ABA v4 ativo' });
}

// ── registrarCarga ────────────────────────────────────────────────────────────
function registrarCarga(data) {
  console.log('registrarCarga — cargaId: ' + data.cargaId + ' | cds.length: ' + (data.cds ? data.cds.length : 'undefined'));
  if (data.cds && data.cds.length > 0) {
    console.log('Primeiro CD: ' + JSON.stringify(data.cds[0]));
  } else {
    console.log('AVISO: cds vazio! Payload: ' + JSON.stringify(data).slice(0, 500));
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(15000); } catch(e) { return { ok: false, erro: 'Servidor ocupado.' }; }

  try {
    const sheet = getOrCreateSheet();
    // FIX: cargaId SEMPRE como string para evitar comparação Number vs String
    const cargaId = s(data.cargaId);
    const agora   = new Date().toLocaleString('pt-BR');
    const dataSaida = s(data.departureDate);
    let count = 0;

    const rows = getAllRows(sheet);
    const existKeys = new Set();
    for (const r of rows) existKeys.add(s(r[0]) + '|' + s(r[1]) + '|' + s(r[2]));

    for (const cdInfo of (data.cds || [])) {
      // FIX: normaliza o número do CD como string
      const cdVal = s(cdInfo.cd !== undefined && cdInfo.cd !== null
        ? cdInfo.cd
        : (cdInfo.number || cdInfo.code || ''));
      if (!cdVal) { console.log('CD sem valor, pulando: ' + JSON.stringify(cdInfo)); continue; }

      for (const filial of (cdInfo.filiais || [])) {
        const filialVal = s(filial);
        if (!filialVal) continue;
        const key = cargaId + '|' + cdVal + '|' + filialVal;
        if (existKeys.has(key)) continue;
        existKeys.add(key);

        // FIX: appendRow com strings explícitas — evita Sheets salvar como Number
        sheet.appendRow([
          cargaId,    // string
          cdVal,      // string  ← era possível chegar como Number
          filialVal,  // string
          'PENDENTE', '', '', 'PENDENTE', '', '',
          agora, dataSaida
        ]);
        count++;
      }
    }

    if (count > 0) {
      try { formatDataRows(sheet); } catch(_) {}
    }
    console.log('registrarCarga OK — ' + count + ' linha(s) para carga ' + cargaId);
    return { ok: true, registrados: count };
  } finally {
    lock.releaseLock();
  }
}

// ── confirmarRecebimento ──────────────────────────────────────────────────────
function confirmarRecebimento(data) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch(e) { return { ok: false, erro: 'Servidor ocupado.' }; }
  
  try {
    const sheet = getOrCreateSheet();
    const rows = getAllRows(sheet);
    const agora = new Date().toLocaleString('pt-BR');
    let count = 0;

    for (let i = 0; i < rows.length; i++) {
      const cargaIdPlanilha = s(rows[i][0]);
      const cdPlanilha = s(rows[i][1]);
      const statusAtual = s(rows[i][3]); // Coluna D

      // AJUSTE: Agora aceita se estiver escrito PENDENTE ou se estiver VAZIO
      if (cargaIdPlanilha === s(data.cargaId) && cdPlanilha === s(data.cd) && (statusAtual === 'PENDENTE' || statusAtual === '')) {
        const rn = i + 2;
        sheet.getRange(rn, 4).setValue('RECEBIDO').setBackground('#d1fae5').setFontColor('#16a34a');
        sheet.getRange(rn, 5).setValue(agora);
        sheet.getRange(rn, 6).setValue(data.usuario || 'Sistema');
        count++;
      }
    }
    return { ok: true, confirmados: count };
  } finally {
    lock.releaseLock();
  }
}
    return { ok: true, confirmados: count };
  } finally {
    lock.releaseLock();
  }
}

// ── confirmarEnvioFilial ──────────────────────────────────────────────────────
function confirmarEnvioFilial(data) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch(e) { return { ok: false, erro: 'Servidor ocupado.' }; }
  try {
    const sheet = getOrCreateSheet();
    const rows  = getAllRows(sheet);
    const agora = new Date().toLocaleString('pt-BR');
    let found = false;

    for (let i = 0; i < rows.length; i++) {
      if (s(rows[i][0]) === s(data.cargaId) &&
          s(rows[i][1]) === s(data.cd) &&
          s(rows[i][2]) === s(data.filial) &&
          s(rows[i][6]) !== 'ENVIADO') {
        const rn = i + 2;
        sheet.getRange(rn, 7).setValue('ENVIADO').setBackground('#d1fae5').setFontColor('#16a34a').setFontWeight('bold');
        sheet.getRange(rn, 8).setValue(agora);
        sheet.getRange(rn, 9).setValue(data.usuario || '');
        found = true;
        break;
      }
    }
    return { ok: true, filial: data.filial, atualizado: found };
  } finally {
    lock.releaseLock();
  }
}

// ── listarStatus ──────────────────────────────────────────────────────────────
function listarStatus(data) {
  const sheet = getOrCreateSheet();
  const rows  = getAllRows(sheet);
  const results = [];

  for (const r of rows) {
    // FIX: filtra com s() garantindo comparação string vs string
    if (data.cargaId && s(r[0]) !== s(data.cargaId)) continue;
    if (data.cd      && s(r[1]) !== s(data.cd))      continue;
    results.push({
      cargaId:            s(r[0]),
      cd:                 s(r[1]),
      filial:             s(r[2]),
      statusRecebimento:  s(r[3]),
      dataRecebimento:    s(r[4]),
      usuarioRecebimento: s(r[5]),
      statusEnvio:        s(r[6]),
      dataEnvio:          s(r[7]),
      usuarioEnvio:       s(r[8]),
      criadoEm:           s(r[9]),
      dataSaida:          s(r[10])
    });
  }
  return { ok: true, dados: results };
}

// ── arquivarCarga ─────────────────────────────────────────────────────────────
function arquivarCarga(data) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch(e) { return { ok: false, erro: 'Servidor ocupado.' }; }
  try {
    const sheet   = getOrCreateSheet();
    const archive = getOrCreateSheet(ARCHIVE_SHEET);
    const rows    = getAllRows(sheet);
    const cargaId = s(data.cargaId);
    const toDelete = [];

    for (let i = 0; i < rows.length; i++) {
      if (s(rows[i][0]) === cargaId) {
        archive.appendRow(rows[i].map(v => s(v))); // arquiva como string também
        toDelete.push(i + 2);
      }
    }
    for (let i = toDelete.length - 1; i >= 0; i--) sheet.deleteRow(toDelete[i]);
    if (toDelete.length > 0) {
      try { formatDataRows(sheet); formatDataRows(archive); } catch(_) {}
    }
    return { ok: true, arquivadas: toDelete.length };
  } finally {
    lock.releaseLock();
  }
}

// ── listarArquivadas ──────────────────────────────────────────────────────────
function listarArquivadas(data) {
  const archive = getOrCreateSheet(ARCHIVE_SHEET);
  const rows    = getAllRows(archive);
  const results = [];
  for (const r of rows) {
    results.push({
      cargaId:            s(r[0]),
      cd:                 s(r[1]),
      filial:             s(r[2]),
      statusRecebimento:  s(r[3]),
      dataRecebimento:    s(r[4]),
      usuarioRecebimento: s(r[5]),
      statusEnvio:        s(r[6]),
      dataEnvio:          s(r[7]),
      usuarioEnvio:       s(r[8]),
      criadoEm:           s(r[9]),
      dataSaida:          s(r[10])
    });
  }
  return { ok: true, dados: results };
}

// ── Helpers internos ──────────────────────────────────────────────────────────
function getAllRows(sheet) {
  const last = sheet.getLastRow();
  if (last <= 1) return [];
  return sheet.getRange(2, 1, last - 1, 11).getValues();
}

function resposta(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}