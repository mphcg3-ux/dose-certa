/**
 * DOSE CERTA — versão Google (grátis, roda na nuvem do Google).
 * Este código fica dentro da planilha "Dose Certa". Cada aplicação gravada
 * pelo celular vira uma linha na aba "Aplicações".
 */
const ABA_APLIC = 'Aplicações';
const ABA_REM = 'Remédios cadastrados';
const ABA_BULAS = 'Bulas';
const CAB_APLIC = ['Data/hora', 'Brinco', 'Espécie', 'Peso (kg)', 'Medicamento', 'Princípio ativo', 'Dose', 'Via',
  'Dose calculada pelo app', 'Carência abate', 'Abate liberado em', 'Fora da bula', 'Sem bula no app', 'Indicado por',
  'Funcionário', 'Situação', 'ID', 'Foto (animal ou brinco)', 'Fazenda', 'Fotos da bula'];
const CAB_REM = ['Nome', 'Via', 'Carência abate', 'Carência leite', 'Espécies', 'Cadastrado em', 'mL por kg', 'Dose (texto)', 'Máx. mL por ponto', 'Fotos da bula'];
const CAB_BULAS = ['nome', 'fabricante', 'categoria', 'principio_ativo', 'especies', 'dose', 'dose_mL_por_kg', 'via', 'carencia_abate', 'carencia_leite', 'apresentacao', 'pagina', 'bula_pdf', 'protocolo'];

/** Abre o app quando alguém entra no link. */
// A tela é o arquivo "Tela do app (nao apagar).html" mais novo da pasta Dose Certa.
// Para atualizar a tela: coloque um arquivo novo com esse nome na pasta (o mais novo vale).
const NOME_TELA = 'Tela do app (nao apagar).html';
function arquivoTela_() {
  const it = pastaPrincipal_().getFilesByName(NOME_TELA);
  let melhor = null;
  while (it.hasNext()) { const f = it.next(); if (!f.isTrashed() && (!melhor || f.getDateCreated() > melhor.getDateCreated())) melhor = f; }
  if (!melhor) throw new Error('Não achei o arquivo ' + NOME_TELA + ' na pasta Dose Certa.');
  return melhor;
}
function doGet() {
  const cache = CacheService.getScriptCache();
  const arq = arquivoTela_(), chave = 'tela_' + arq.getId();
  let html = cache.get(chave);
  if (!html) {
    html = arq.getBlob().getDataAsString('UTF-8');
    try { cache.put(chave, html, 600); } catch (e) {}
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Dose Certa')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/**
 * App que funciona sem internet (site guardado no celular) manda as gravações para cá.
 * Corpo: {"fn": "gravar" | "anular" | "salvarRemedio" | "carregar", "args": [...]}
 */
function doPost(e) {
  const FUNCOES = { gravar: gravar, anular: anular, salvarRemedio: salvarRemedio, carregar: carregar };
  let saida;
  try {
    const p = JSON.parse(e.postData.contents);
    const f = FUNCOES[p.fn];
    if (!f) throw new Error('Função desconhecida');
    saida = { ok: true, r: f.apply(null, p.args || []) };
  } catch (err) {
    saida = { ok: false, erro: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

/** Rode uma vez pelo editor (botão Executar) para criar as abas e autorizar. */
function configurar() {
  aba_(ABA_APLIC, CAB_APLIC);
  aba_(ABA_REM, CAB_REM);
  aba_(ABA_BULAS, CAB_BULAS);
  carregarBulasDoDrive();
  pasta_('Fotos dos animais e brincos');
  pasta_('Fotos das bulas');
  Logger.log('Pronto. Agora faça Implantar > Nova implantação > App da Web.');
}

/** Rodado uma vez em 26/11/2026: manda para a lixeira a pasta antiga de fotos (vazia) que ficava fora da pasta python. */
function limparPastaAntiga() {
  const it = DriveApp.getFoldersByName('Dose Certa - Fotos dos animais');
  while (it.hasNext()) { const p = it.next(); if (!p.getFiles().hasNext()) p.setTrashed(true); }
}

/** Copia a base de bulas (arquivo bulas_veterinarias.json no Drive) para a aba "Bulas". */
const ID_JSON_BULAS = '18a2SiGR7sRsLJ43_Bmb3Qpt-ZrvJW_T_';
function carregarBulasDoDrive() {
  const lista = JSON.parse(DriveApp.getFileById(ID_JSON_BULAS).getBlob().getDataAsString('UTF-8'));
  const sh = aba_(ABA_BULAS, CAB_BULAS);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, CAB_BULAS.length).clearContent();
  const linhas = lista.map(b => CAB_BULAS.map(k => String(b[k] == null ? '' : b[k])));
  const rg = sh.getRange(2, 1, linhas.length, CAB_BULAS.length);
  rg.setNumberFormat('@').setValues(linhas);
  Logger.log(linhas.length + ' bulas copiadas.');
}

function aba_(nome, cab) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(nome);
  if (!sh) {
    sh = ss.insertSheet(nome);
    sh.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold').setBackground('#1f4a33').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
const txt_ = (v, n) => String(v == null ? '' : v).slice(0, n || 120);
const num_ = (v) => { const x = Number(v); return isFinite(x) ? x : ''; };

/** Grava uma aplicação (chamado pelo celular). */
function gravar(r) {
  if (!r || !r.brinco || !r.medicamento) throw new Error('Dados incompletos');
  // Gravação que veio da fila do celular: se já entrou (sinal caiu antes da resposta), não duplica.
  const idLocal = String(r.idLocal || '').replace(/[^a-z0-9]/gi, '').slice(0, 12);
  if (idLocal) {
    const sh0 = aba_(ABA_APLIC, CAB_APLIC), n0 = sh0.getLastRow();
    if (n0 >= 2) {
      const ini0 = Math.max(2, n0 - 999);
      const v0 = sh0.getRange(ini0, 17, n0 - ini0 + 1, 4).getValues();
      for (let i = v0.length - 1; i >= 0; i--) if (String(v0[i][0]) === idLocal) return { id: idLocal, foto: String(v0[i][1] || ''), fotosBula: String(v0[i][3] || ''), repetido: true };
    }
  }
  const id = idLocal || Utilities.getUuid().slice(0, 8);
  let foto = '', fotosBula = txt_(r.fotosBulaLinks, 1000);
  const dia = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd_HH-mm');
  if (r.fotoBase64 && String(r.fotoBase64).length < 3000000) {
    const tipo = r.identificacao ? 'animal' : 'brinco';
    const blob = Utilities.newBlob(Utilities.base64Decode(r.fotoBase64), 'image/jpeg', dia + '_' + tipo + '-' + txt_(r.brinco, 30) + '_' + id + '.jpg');
    foto = pasta_('Fotos dos animais e brincos').createFile(blob).getUrl();
  }
  if (Array.isArray(r.fotosBulaBase64) && r.fotosBulaBase64.length) {
    const pb = pasta_('Fotos das bulas');
    fotosBula = r.fotosBulaBase64.slice(0, 4).filter((b) => String(b).length < 4000000).map((b, i) =>
      pb.createFile(Utilities.newBlob(Utilities.base64Decode(b), 'image/jpeg', dia + '_bula-' + txt_(r.medicamento, 40).split('/').join('-') + '_' + (i + 1) + '.jpg')).getUrl()).join(' ');
  }
  const linha = [
    r.quando ? new Date(r.quando) : new Date(), txt_(r.brinco, 30), txt_(r.especie, 20), num_(r.peso), txt_(r.medicamento, 80),
    txt_(r.principio, 150), txt_(r.doseTexto, 40), txt_(r.via, 80), r.calculada ? 'Sim' : 'Não', txt_(r.carenciaAbate, 80),
    r.liberadoAbate ? new Date(r.liberadoAbate) : '', r.foraDaBula ? 'Sim' : 'Não', r.semBula ? 'Sim' : 'Não',
    txt_(r.indicadoPor, 60), txt_(r.por, 40), 'OK', id, foto, txt_(r.fazenda, 40), fotosBula,
  ];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { aba_(ABA_APLIC, CAB_APLIC).appendRow(linha); } finally { lock.releaseLock(); }
  return { id: id, foto: foto, fotosBula: fotosBula };
}

/** Pasta principal "Dose Certa" = a pasta onde está esta planilha. As fotos ficam em subpastas dela. */
function pastaPrincipal_() {
  const pais = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
  return pais.hasNext() ? pais.next() : DriveApp.getRootFolder();
}
function pasta_(nome) {
  const props = PropertiesService.getScriptProperties(), chave = 'PASTA_' + nome;
  const id = props.getProperty(chave);
  if (id) { try { const p = DriveApp.getFolderById(id); if (!p.isTrashed()) return p; } catch (e) {} }
  const mae = pastaPrincipal_(), it = mae.getFoldersByName(nome);
  const pasta = it.hasNext() ? it.next() : mae.createFolder(nome);
  props.setProperty(chave, pasta.getId());
  return pasta;
}

/** Marca uma aplicação como ANULADA (não apaga a linha). */
function anular(id) {
  const sh = aba_(ABA_APLIC, CAB_APLIC), n = sh.getLastRow();
  if (n < 2) return false;
  const ids = sh.getRange(2, 17, n - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) { sh.getRange(i + 2, 16).setValue('ANULADO'); return true; }
  return false;
}

/** Salva um remédio que não está na base de bulas. */
function salvarRemedio(p) {
  if (!p || !p.nome) return false;
  aba_(ABA_REM, CAB_REM).appendRow([txt_(p.nome, 60), txt_(p.via, 60), txt_(p.carAbate, 40), txt_(p.carLeite, 40), txt_(p.especies, 80), new Date(),
    num_(p.porKg) || '', txt_(p.doseTexto, 200), num_(p.maxLocal) || '', txt_(p.fotosBula, 1000)]);
  return true;
}

/** Envia ao celular as últimas aplicações e os remédios cadastrados. */
function carregar() {
  const sh = aba_(ABA_APLIC, CAB_APLIC), n = sh.getLastRow();
  const ini = Math.max(2, n - 499), aplicacoes = [];
  if (n >= 2) {
    sh.getRange(ini, 1, n - ini + 1, CAB_APLIC.length).getValues().forEach((v) => {
      if (v[15] === 'ANULADO') return;
      aplicacoes.push({
        quando: v[0] instanceof Date ? v[0].toISOString() : String(v[0]), brinco: String(v[1]), especie: v[2], peso: v[3],
        medicamento: v[4], principio: v[5], doseTexto: String(v[6]), via: v[7], calculada: v[8] === 'Sim', carenciaAbate: v[9],
        liberadoAbate: v[10] instanceof Date ? v[10].toISOString() : null, foraDaBula: v[11] === 'Sim', semBula: v[12] === 'Sim',
        indicadoPor: v[13], por: v[14], id: String(v[16]), foto: String(v[17] || ''), fazenda: String(v[18] || ''),
      });
    });
  }
  aplicacoes.reverse();
  const shr = aba_(ABA_REM, CAB_REM), m = shr.getLastRow();
  const remedios = m < 2 ? [] : shr.getRange(2, 1, m - 1, 9).getValues().filter((v) => v[0])
    .map((v) => ({ nome: String(v[0]), via: String(v[1]), carAbate: String(v[2]), carLeite: String(v[3]), especies: String(v[4]),
      porKg: Number(v[6]) || null, doseTexto: String(v[7] || ''), maxLocal: Number(v[8]) || null, lida: !!Number(v[6]) }));
  // Base de bulas: cada linha da aba "Bulas" é um remédio (pode editar ou incluir linhas à vontade)
  const shb = aba_(ABA_BULAS, CAB_BULAS), k = shb.getLastRow();
  const bulas = k < 2 ? [] : shb.getRange(2, 1, k - 1, CAB_BULAS.length).getDisplayValues().filter((v) => v[0])
    .map((v) => { const o = {}; CAB_BULAS.forEach((c, i) => (o[c] = v[i])); return o; });
  return { aplicacoes: aplicacoes, remedios: remedios, bulas: bulas };
}
