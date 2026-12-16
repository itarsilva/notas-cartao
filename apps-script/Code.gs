/**
 * Notas do Cartão Corporativo — backend (Google Apps Script)
 *
 * Faz três coisas para o app:
 *  1. Lê a foto da nota (Gemini, plano gratuito; ou OCR do Google Drive) e devolve os campos.
 *  2. Salva a foto no Drive, numa pasta por mês.
 *  3. Guarda as despesas numa planilha (a "base de dados" do app).
 *
 * Configuração: rode a função setup() uma vez (veja o LEIA-ME).
 */

const NOME_PASTA_RAIZ = 'Notas Cartão Corporativo';
const MESES = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho','Agosto','Setembro','Outubro','Novembro','Dezembro'];
const CATS = ['Transporte (Uber/99/táxi)','Alimentação','Hospedagem','Combustível','Estacionamento','Pedágio','Passagem aérea','Material/Suprimentos','Outros'];
const COLS = ['id','data','estabelecimento','cnpj','numero','categoria','pagamento','valor','descricao','lancada','foto_url','drive_id','criado','responsavel'];
const USUARIOS_INICIAIS = [['Itamar', 'Sim'], ['Samantha', 'Não'], ['Bruna', 'Não']];
const TITULOS = ['ID','Data','Estabelecimento','CNPJ','Nº nota','Categoria','Pagamento','Valor (R$)','Descrição','Lançada','Foto','Drive ID','Criado em','Responsável'];

/* ---------------- configuração ---------------- */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let pastaOk = false;
  try { if (props.getProperty('PASTA_RAIZ')) { DriveApp.getFolderById(props.getProperty('PASTA_RAIZ')); pastaOk = true; } } catch (e) {}
  if (!pastaOk) {
    const it = DriveApp.getFoldersByName(NOME_PASTA_RAIZ);
    props.setProperty('PASTA_RAIZ', (it.hasNext() ? it.next() : DriveApp.createFolder(NOME_PASTA_RAIZ)).getId());
  }
  if (!props.getProperty('SEGREDO')) props.setProperty('SEGREDO', Utilities.getUuid() + Utilities.getUuid());

  let ss;
  const sheetId = props.getProperty('PLANILHA_ID');
  if (sheetId) {
    ss = SpreadsheetApp.openById(sheetId);
  } else {
    ss = SpreadsheetApp.create('Despesas Cartão Corporativo');
    DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(props.getProperty('PASTA_RAIZ')));
    props.setProperty('PLANILHA_ID', ss.getId());
  }
  const sh = ss.getSheets()[0];
  sh.setName('Despesas');
  sh.getRange(1, 1, 1, TITULOS.length).setValues([TITULOS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('B:B').setNumberFormat('@');           // data como texto AAAA-MM-DD
  sh.getRange('D:E').setNumberFormat('@');           // CNPJ e nº da nota como texto
  sh.getRange('H:H').setNumberFormat('#,##0.00');

  if (!props.getProperty('GEMINI_API_KEY')) {
    Logger.log('Sem GEMINI_API_KEY: a leitura vai usar o OCR do Google Drive (menos preciso). Veja o LEIA-ME para ativar o Gemini gratuito.');
  }
  Logger.log('Planilha: ' + ss.getUrl());
  let us = ss.getSheetByName('Usuários');
  if (!us) {
    us = ss.insertSheet('Usuários');
    us.getRange(1, 1, 1, 3).setValues([['Nome', 'Senha', 'Admin']]).setFontWeight('bold');
    us.setFrozenRows(1);
    us.getRange('B:B').setNumberFormat('@');
    const linhas = USUARIOS_INICIAIS.map(u => [u[0], String(100000 + Math.floor(Math.random() * 900000)), u[1]]);
    us.getRange(2, 1, linhas.length, 3).setValues(linhas);
  }
  us.getRange(2, 1, Math.max(1, us.getLastRow() - 1), 3).getValues().filter(r => r[0])
    .forEach(r => Logger.log('USUÁRIO: ' + r[0] + ' | SENHA: ' + r[1] + (r[2] === 'Sim' ? ' | admin' : '')));
  Logger.log('Para incluir, remover ou trocar senhas, edite a aba "Usuários" da planilha.');
}

/* ---------------- entrada web ---------------- */

function doGet() {
  return json_({ ok: true, app: 'notas-cartao' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    if (req.acao === 'login') return json_(login_(req.usuario, req.senha));
    const u = sessao_(req.sessao);
    if (!u) return json_({ ok: false, erro: 'Sessão expirada. Entre de novo.', sessaoInvalida: true });

    switch (req.acao) {
      case 'ping':     return json_({ ok: true, nome: u.nome, admin: u.admin });
      case 'ler':      return json_({ ok: true, dados: lerNota_(req.imagem) });
      case 'listar':   return json_({ ok: true, itens: listar_(u) });
      case 'salvar':   return json_({ ok: true, item: salvar_(req.item, req.imagem, u) });
      case 'excluir':  excluir_(req.id, u); return json_({ ok: true });
      default:         return json_({ ok: false, erro: 'Ação desconhecida.' });
    }
  } catch (err) {
    return json_({ ok: false, erro: String(err && err.message || err) });
  }
}

/* ---------------- login ---------------- */

const norm_ = s => String(s || '').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');

function usuarios_() {
  const id = PropertiesService.getScriptProperties().getProperty('PLANILHA_ID');
  const sh = id && SpreadsheetApp.openById(id).getSheetByName('Usuários');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().filter(r => r[0] && r[1])
    .map(r => ({ nome: String(r[0]).trim(), senha: String(r[1]).trim(), admin: /^(sim|s|x|true)$/i.test(String(r[2]).trim()) }));
}

function assina_(u) {
  const sig = Utilities.computeHmacSha256Signature(u.nome + '|' + u.senha, PropertiesService.getScriptProperties().getProperty('SEGREDO'));
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '');
}

function login_(usuario, senha) {
  const cache = CacheService.getScriptCache(), k = 'falhas_' + norm_(usuario);
  const falhas = Number(cache.get(k) || 0);
  if (falhas >= 5) return { ok: false, erro: 'Muitas tentativas. Espere 15 minutos.' };
  const u = usuarios_().find(x => norm_(x.nome) === norm_(usuario));
  if (!u || u.senha !== String(senha || '').trim()) {
    cache.put(k, String(falhas + 1), 900);
    return { ok: false, erro: 'Usuário ou senha incorretos.' };
  }
  cache.remove(k);
  return { ok: true, sessao: u.nome + '|' + assina_(u), nome: u.nome, admin: u.admin };
}

function sessao_(s) {
  s = String(s || '');
  const i = s.lastIndexOf('|');
  if (i < 1) return null;
  const nome = s.slice(0, i), sig = s.slice(i + 1);
  const u = usuarios_().find(x => x.nome === nome);
  return u && assina_(u) === sig ? u : null;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- leitura da nota ---------------- */

const PROMPT =
  'Você lê notas fiscais e comprovantes brasileiros (NFC-e, cupom fiscal, recibo de Uber/99/táxi, ' +
  'comprovante de maquininha, nota de restaurante, hotel, posto). Leia a imagem e devolva SOMENTE um JSON:\n' +
  '{"data":"AAAA-MM-DD da compra","valor":número total pago em reais (TOTAL final, com gorjeta/taxa se houver),' +
  '"estabelecimento":"nome fantasia ou razão social","cnpj":"só dígitos ou vazio",' +
  '"numero":"número da nota/cupom/NFC-e ou ID da viagem, vazio se não houver",' +
  '"categoria":"uma de: ' + CATS.join(' | ') + '","pagamento":"Crédito, Débito, Pix ou vazio",' +
  '"descricao":"resumo curto (ex. Corrida Uber Pinheiros → Paulista)","confianca":"alta|media|baixa"}\n' +
  'Para a categoria, use o nome/razão social do estabelecimento e os itens (ex.: restaurante, padaria, lanchonete = Alimentação). Datas brasileiras vêm como DD/MM/AAAA. Campo ilegível: "" (ou 0 no valor). Não invente.';

function lerNota_(b64) {
  if (!b64) throw new Error('Imagem não recebida.');
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (key) {
    try { return lerGemini_(b64, key); }
    catch (err) { Logger.log('Gemini falhou, usando OCR do Drive: ' + err); }
  }
  return lerOcrDrive_(b64);
}

/* --- Gemini (plano gratuito do Google AI Studio) --- */

function geminiFetch_(path, key, body) {
  const opt = { muteHttpExceptions: true, headers: { 'x-goog-api-key': key } };
  if (body) { opt.method = 'post'; opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + path, opt);
  return { code: res.getResponseCode(), body: JSON.parse(res.getContentText() || '{}') };
}

// Escolhe sozinho um modelo "Flash" disponível na sua chave (os nomes mudam com o tempo).
function modeloGemini_(key, renovar) {
  const props = PropertiesService.getScriptProperties();
  const salvo = props.getProperty('MODELO_GEMINI');
  if (salvo && !renovar) return salvo;
  const r = geminiFetch_('models?pageSize=1000', key);
  if (r.code !== 200) throw new Error('Gemini: ' + ((r.body.error && r.body.error.message) || ('HTTP ' + r.code)));
  const ver = n => { const m = n.match(/gemini-(\d+(?:\.\d+)?)/); return m ? parseFloat(m[1]) : 0; };
  const cands = (r.body.models || [])
    .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
    .map(m => m.name.replace('models/', ''))
    .filter(n => /^gemini-[\d.]+-flash/.test(n) && !/(image|tts|audio|live|exp|thinking)/.test(n))
    .sort((a, b) => (/preview/.test(a) - /preview/.test(b)) || (ver(b) - ver(a)) || (/lite/.test(a) - /lite/.test(b)));
  if (!cands.length) throw new Error('Nenhum modelo Gemini Flash disponível nesta chave.');
  props.setProperty('MODELO_GEMINI', cands[0]);
  return cands[0];
}

function lerGemini_(b64, key) {
  const body = {
    contents: [{ parts: [{ inline_data: { mime_type: 'image/jpeg', data: b64 } }, { text: PROMPT }] }],
    generationConfig: { temperature: 0, responseMimeType: 'application/json' }
  };
  let modelo = modeloGemini_(key, false);
  let r = geminiFetch_('models/' + modelo + ':generateContent', key, body);
  if (r.code === 404) { modelo = modeloGemini_(key, true); r = geminiFetch_('models/' + modelo + ':generateContent', key, body); }
  if (r.code !== 200) throw new Error('Gemini: ' + ((r.body.error && r.body.error.message) || ('HTTP ' + r.code)));
  const parts = (((r.body.candidates || [])[0] || {}).content || {}).parts || [];
  const txt = parts.map(p => p.text || '').join('');
  const i = txt.indexOf('{'), j = txt.lastIndexOf('}');
  if (i < 0 || j < i) throw new Error('Resposta do Gemini sem JSON.');
  return JSON.parse(txt.slice(i, j + 1));
}

/* --- OCR do Google Drive (sem chave nenhuma; requer o serviço avançado "Drive API") --- */

function lerOcrDrive_(b64) {
  if (typeof Drive === 'undefined') throw new Error('Ative o serviço "Drive API" no Apps Script (veja o LEIA-ME) ou configure o Gemini.');
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', 'ocr-nota.jpg');
  const doc = Drive.Files.create({ name: 'ocr-nota-temp', mimeType: 'application/vnd.google-apps.document' }, blob, { ocrLanguage: 'pt' });
  let texto = '';
  try { texto = DocumentApp.openById(doc.id).getBody().getText(); }
  finally { try { Drive.Files.remove(doc.id); } catch (e) { try { DriveApp.getFileById(doc.id).setTrashed(true); } catch (e2) {} } }
  return interpretar_(texto);
}

// Extrai os campos do texto do OCR por regras simples.
function interpretar_(t) {
  const T = String(t || '');
  const up = T.toUpperCase();
  const linhas = T.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const num = s => Number(String(s).replace(/\./g, '').replace(',', '.'));
  const out = { data: '', valor: 0, estabelecimento: '', cnpj: '', numero: '', categoria: 'Outros', pagamento: '', descricao: '', confianca: 'baixa' };

  // data
  const d = T.match(/\b(\d{2})[\/.\-](\d{2})[\/.\-](\d{4}|\d{2})\b/);
  if (d) { const y = d[3].length === 2 ? '20' + d[3] : d[3]; if (+d[2] >= 1 && +d[2] <= 12 && +d[1] >= 1 && +d[1] <= 31) out.data = y + '-' + d[2] + '-' + d[1]; }

  // valor: aceita 45,90 / 45.90 / 1.234,56 / R$ 45, 90; procura na linha do TOTAL e nas 2 seguintes
  const dinheiro = /(\d{1,3}(?:[.\s]\d{3})*[,.]\s?\d{2})(?!\d)/g;
  const val = s => { s = String(s).replace(/\s/g, ''); const m = s.match(/^(.*)[.,](\d{2})$/); return m ? Number(m[1].replace(/[.,]/g, '') + '.' + m[2]) : 0; };
  const ehTotal = l => /(VALOR\s*(A\s*PAGAR|TOTAL|PAGO|COBRADO)|TOTAL|PAGAMENTO|VLR\.?\s*TOTAL)/i.test(l) && !/SUBTOTAL|TRIBUTO|IMPOSTO|DESCONTO|QTD|ITENS|APROX/i.test(l);
  for (let i = 0; i < linhas.length && !out.valor; i++) {
    if (!ehTotal(linhas[i])) continue;
    for (let k = i; k <= i + 2 && k < linhas.length; k++) {
      const m = linhas[k].match(dinheiro);
      if (m) { const x = val(m[m.length - 1]); if (x > 0) { out.valor = x; break; } }
    }
  }
  if (!out.valor) {
    const comRS = linhas.filter(l => /R\s?\$/.test(l)).join('\n');
    const pool = (comRS.match(dinheiro) || T.match(dinheiro) || []).map(val).filter(x => x > 0 && x < 100000);
    if (pool.length) out.valor = Math.max.apply(null, pool);
  }

  // CNPJ
  const c = T.match(/\b\d{2}\.?\d{3}\.?\d{3}\/?\d{4}-?\d{2}\b/); if (c) out.cnpj = c[0].replace(/\D/g, '');

  // número da nota / cupom
  const n = T.match(/(?:NFC-?E|NF-?E|CUPOM|COO|EXTRATO|N[º°O.]\s*(?:DA\s+NOTA)?|NUMERO|NÚMERO)\s*(?:N[º°O.])?\s*[:#]?\s*(\d{3,})/i);
  if (n) out.numero = n[1];

  // estabelecimento: primeira linha com texto relevante
  const ignora = /CNPJ|CPF|DANFE|DOCUMENTO|NFC|CUPOM|EXTRATO|^\d|RUA|AV\.|AVENIDA|CEP|TEL|IE:|INSCRI|PAGVENDAS|PAGSEGURO|PAGBANK|STONE|CIELO|GETNET|SUMUP|MERCADO ?PAGO|^REDE$|^TON$|SAFRAPAY|INFINITEPAY/i;
  const est = linhas.find(l => /[A-Za-zÀ-ú]{3,}/.test(l) && !ignora.test(l) && l.length <= 60);
  if (est) out.estabelecimento = est.replace(/\s{2,}/g, ' ');

  // categoria: palavras só valem no início de palavra (evita "imPOSTO" → posto);
  // ignora o rodapé fiscal; o cabeçalho (nome/razão social) pesa 3x; delivery = Alimentação
  const W = s => new RegExp('(?<![A-Z0-9À-Ü])(?:' + s + ')', 'g');
  const regras = [
    ['Transporte (Uber/99/táxi)', W('RIDE(?![A-Z])|TRIP(?![A-Z])|DRIVER|CAB(?![A-Z])|LYFT|SUBWAY TICKET|UBER|99 ?APP|99 ?POP|99 ?T[AÁ]XI|99 TECNOLOGIA|T[AÁ]XI|CABIFY|CORRIDA|MOTORISTA|PASSAGEIRO|METR[OÔ]|CPTM|BILHETE [UÚ]NICO')],
    ['Combustível', W('GAS STATION|FUEL|PETROL|GALLON|AUTO ?POSTO|POSTO DE|POSTO [A-Z]|COMBUST[IÍ]VE|GASOLINA|ETANOL|[AÁ]LCOOL HIDR|DIESEL|GNV|SHELL|IPIRANGA|PETROBRAS|BR DISTRIB|RA[IÍ]ZEN|ABASTEC')],
    ['Estacionamento', W('GARAGE|ESTACIONA|PARKING|ESTAPAR|ZONA AZUL|MULTIPARK|ALLPARK|PERMAN[EÊ]NCIA|MANOBRISTA|VALET')],
    ['Pedágio', W('TOLL(?![A-Z])|PED[AÁ]GIO|SEM PARAR|CONECTCAR|VELOE|AUTOBAN|ECOVIAS|ECORODOVIAS|ARTERIS|CONCESSION[AÁ]RIA')],
    ['Hospedagem', W('INN(?![A-Z])|LODGE|ROOM(?![A-Z])|ROOMS(?![A-Z])|NIGHTS?(?![A-Z])|STAY(?![A-Z])|SUITE|RESORT|MOTEL|HOTE(L|IS)|POUSADA|HOSPEDAGEM|HOSPEDE|IBIS|AIRBNB|DI[AÁ]RIAS?(?![A-Z])|CHECK.?IN|CHECK.?OUT|HOSTEL|MERCURE|NOVOTEL|ACCOR|BOOKING|PERNOITE')],
    ['Passagem aérea', W('AIRLINE|FLIGHT|BOARDING|BAGGAGE|AIRPORT|LATAM|GOL LINHAS|GOL TRANSPORTES|AZUL LINHAS|LINHAS A[EÉ]REAS|PASSAGEM A[EÉ]REA|BILHETE A[EÉ]REO|CART[AÃ]O DE EMBARQUE|BAGAGEM|AEROPORTO')],
    ['Alimentação', W('FOOD|MEAL|LUNCH|DINNER|BREAKFAST|BRUNCH|SNACK|DRINK|BEVERAGE|COFFEE|RESTAURANT|BAKERY|GRILL|KITCHEN|DINER(?![A-Z])|EATS(?![A-Z])|TIP(?![A-Z])|SALAD|WATER(?![A-Z])|JUICE|BEER|WINE|DESSERT|RESTAURA|LANCH|PADARIA|PANIFICADORA|CONFEITARIA|DOCERIA|PIZZ|CHURRASC|HAMBURG|BURGER|SORVET|A[CÇ]A[IÍ]|CAFETERIA|CAF[EÉ]S?(?![A-Z])|BISTR[OÔ]|COZINHA|GASTRONOM|ALIMENT|REFEI[CÇ]|MARMIT|SELF.?SERVICE|BUFFET|BAR E |BOTECO|CHOPP|CERVEJA|REFRIGERANTE|COCA|GUARAN[AÁ]|[AÁ]GUA MINERAL|SUCO|ESPRESSO|EXPRESSO|SALGADO|COXINHA|PASTEL|SANDU[IÍ]CHE|PRATO|SOBREMESA|COUVERT|TAXA DE SERVI[CÇ]O|GORJETA|PA[CÇ]OCA|MCDONALD|BOB.?S|SUBWAY|STARBUCKS|OUTBACK|MADERO|COCO BAMBU|HABIB|SPOLETO|GIRAFFAS|CHINA IN BOX|KFC|POPEYES|RAGAZZO|FRANGO ASSADO|VIENA|SUSHI|TEMAKI|CANTINA|EMP[OÓ]RIO|SUPERMERCADO|HORTIFRUTI|A[CÇ]OUGUE')],
    ['Material/Suprimentos', W('OFFICE SUPPL|SUPPLIES|STATIONERY|PRINTER|INK(?![A-Z])|PAPER(?![A-Z])|PAPELARIA|KALUNGA|MATERIA(L|IS) DE ESCRIT|SUPRIMENTO|INFORM[AÁ]TICA|TONER|CARTUCHO|PAPEL A4|CANETA|PEN ?DRIVE|LEROY|TELHA NORTE|FERRAGEN|FERRAMENT')]
  ];
  const rodape = /TRIBUTO|IMPOSTO|LEI FED|12\.741|FAZENDA|CONSULTE|CONSULTA PELA|PROTOCOLO|AUTORIZA|CHAVE DE ACESSO|CONSUMIDOR|EMITIDO POR|RESPONSABILIDADE|SEFAZ|HOMOLOGA|DOCUMENTO AUXILIAR/i;
  const corpo = linhas.filter(l => !rodape.test(l)).join(' ').toUpperCase();
  const cab = linhas.slice(0, 5).join(' ').toUpperCase() + ' ' + String(out.estabelecimento || '').toUpperCase();
  let melhor = 'Outros', pontos = 0;
  if (/(?<![A-Z0-9])(99 ?FOOD|I ?FOOD|UBER ?EATS|RAPPI|KEETA|AIQFOME|DELIVERY|DOORDASH|GRUBHUB|DELIVEROO|JUST ?EAT)/.test(up)) melhor = 'Alimentação';
  else for (const r of regras) {
    const p = (corpo.match(r[1]) || []).length + 3 * (cab.match(r[1]) || []).length;
    if (p > pontos) { pontos = p; melhor = r[0]; }
  }
  out.categoria = melhor;

  // pagamento
  if (/CR[EÉ]DITO/.test(up)) out.pagamento = 'Crédito';
  else if (/D[EÉ]BITO/.test(up)) out.pagamento = 'Débito';
  else if (/\bPIX\b/.test(up)) out.pagamento = 'Pix';

  out.confianca = out.valor && out.data && out.estabelecimento ? 'media' : 'baixa';
  return out;
}

/* ---------------- planilha ---------------- */

function aba_() {
  const id = PropertiesService.getScriptProperties().getProperty('PLANILHA_ID');
  if (!id) throw new Error('Rode setup() no script antes de usar o app.');
  const ss = SpreadsheetApp.openById(id);
  return ss.getSheetByName('Despesas') || ss.getSheets()[0];
}

function linhaParaItem_(r) {
  const o = {};
  COLS.forEach((c, i) => { o[c] = r[i]; });
  if (o.data instanceof Date) o.data = Utilities.formatDate(o.data, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  o.data = String(o.data || '');
  o.cnpj = String(o.cnpj || ''); o.numero = String(o.numero || '');
  o.valor = Number(o.valor) || 0;
  o.lancada = o.lancada === true || o.lancada === 'Sim' || o.lancada === 'TRUE';
  o.criado = Number(o.criado) || 0;
  o.responsavel = String(o.responsavel || '');
  return o;
}

function listar_(u) {
  const sh = aba_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const itens = sh.getRange(2, 1, n, COLS.length).getValues().filter(r => r[0]).map(linhaParaItem_);
  return u.admin ? itens : itens.filter(x => x.responsavel === u.nome);
}

function acharLinha_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function salvar_(item, b64, u) {
  if (!item || !item.data) throw new Error('Dados incompletos.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = aba_();
    const id = item.id || Utilities.getUuid();
    const linha = acharLinha_(sh, id);
    const antigo = linha > 0 ? linhaParaItem_(sh.getRange(linha, 1, 1, COLS.length).getValues()[0]) : {};
    if (linha > 0 && !u.admin && antigo.responsavel !== u.nome) throw new Error('Essa despesa é de outra pessoa.');

    const o = {
      id: id,
      data: String(item.data),
      estabelecimento: String(item.estabelecimento || ''),
      cnpj: String(item.cnpj || '').replace(/\D/g, ''),
      numero: String(item.numero || ''),
      categoria: CATS.indexOf(item.categoria) >= 0 ? item.categoria : 'Outros',
      pagamento: String(item.pagamento || ''),
      valor: Number(item.valor) || 0,
      descricao: String(item.descricao || ''),
      lancada: !!item.lancada,
      foto_url: antigo.foto_url || '',
      drive_id: antigo.drive_id || '',
      criado: antigo.criado || Date.now(),
      responsavel: antigo.responsavel || u.nome
    };

    if (b64) {
      const pasta = pastaDoMes_(o.data);
      const nome = o.data + ' - ' + (o.estabelecimento || 'Nota').replace(/[\\\/:*?"<>|#]/g, ' ').slice(0, 60).trim() +
                   ' - R$ ' + o.valor.toFixed(2).replace('.', ',') + '.jpg';
      const arq = pasta.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', nome));
      if (o.drive_id) { try { DriveApp.getFileById(o.drive_id).setTrashed(true); } catch (e) {} }
      o.drive_id = arq.getId();
      o.foto_url = arq.getUrl();
    }

    const valores = [COLS.map(c => c === 'lancada' ? (o.lancada ? 'Sim' : 'Não') : o[c])];
    if (linha > 0) sh.getRange(linha, 1, 1, COLS.length).setValues(valores);
    else sh.appendRow(valores[0]);
    return o;
  } finally {
    lock.releaseLock();
  }
}

function excluir_(id, u) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = aba_();
    const linha = acharLinha_(sh, id);
    if (linha > 0 && !u.admin && linhaParaItem_(sh.getRange(linha, 1, 1, COLS.length).getValues()[0]).responsavel !== u.nome) throw new Error('Essa despesa é de outra pessoa.');
    if (linha > 0) sh.deleteRow(linha); // a foto continua no Drive
  } finally {
    lock.releaseLock();
  }
}

/* ---------------- Drive ---------------- */

function pastaDoMes_(data) {
  const raiz = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('PASTA_RAIZ'));
  const m = String(data).slice(0, 7);
  const nome = m + ' - ' + MESES[Number(m.slice(5, 7)) - 1];
  const it = raiz.getFoldersByName(nome);
  return it.hasNext() ? it.next() : raiz.createFolder(nome);
}
