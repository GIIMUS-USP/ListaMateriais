/**
 * Mapa de Materiais — GIIMUS
 * Servidor (Google Apps Script) que guarda os dados e as senhas numa planilha do Google.
 *
 * Como instalar (resumo — veja o LEIAME.md):
 *  1. Crie uma planilha nova no Google Drive.
 *  2. Extensões > Apps Script. Apague o que estiver lá e cole este arquivo inteiro.
 *  3. Escolha a função "configurar" no menu de cima e clique em Executar (autorize quando pedir).
 *  4. Implantar > Nova implantação > Tipo: App da Web
 *       Executar como: Eu   |   Quem pode acessar: Qualquer pessoa
 *  5. Copie a URL que termina em /exec e cole em API_URL no index.html.
 */

// ===================== CONFIGURAÇÃO =====================
const SENHA_INICIAL = 'lab.giimus';      // senha do primeiro acesso
const CONFIRMAR_POR_EMAIL = true;        // no 1º acesso e no "esqueci a senha", envia um código para o e-mail
const SENHA_MINIMA = 8;                  // tamanho mínimo da senha nova
const DIAS_SESSAO = 7;                   // quanto tempo a pessoa fica logada
const MINUTOS_CODIGO = 15;               // validade do código enviado por e-mail
const SEGUNDOS_REENVIO = 60;             // intervalo mínimo entre dois códigos para o mesmo e-mail
const TENTATIVAS_CODIGO = 5;             // erros permitidos antes de o código ser cancelado
const NOME_SISTEMA = 'Mapa de Materiais — GIIMUS';
const SITE_URL = '';                     // opcional: endereço do site (ex.: https://giimus-usp.github.io/), vai nos e-mails
const DIAS_AVISO_VALIDADE = 30;          // avisa quando faltar este número de dias para vencer
const HORA_VERIFICACAO = 7;              // hora do dia (0–23) em que as validades são conferidas

// Usuários criados pela função configurar()
const USUARIOS_INICIAIS = [
  { email: 'ricardo.bordonal@usp.br',            admin: true, exportar: true,  editar: true },
  { email: 'adilton@usp.br',                     admin: true, exportar: true,  editar: true },
  { email: 'theozp@usp.br',                      admin: true, exportar: true,  editar: true },
  { email: 'rakauskas@usp.br',                   admin: true, exportar: false, editar: true },
  { email: 'yasmim.garcia@usp.br',               admin: true, exportar: true,  editar: true },
  { email: 'raquel.pantojo.souza@alumni.usp.br', admin: true, exportar: true,  editar: true },
  { email: 'mariana.verdan@usp.br',              admin: true, exportar: true,  editar: true },
];

// ===================== ESTRUTURA DA PLANILHA =====================
const ABA_USUARIOS = 'Usuarios';
const ABA_DADOS = 'Dados';
const ABA_MATERIAIS = 'Materiais';                 // editável: alterações são enviadas pelo menu
const ABA_MATERIAIS_ANTIGA = 'Materiais (leitura)';   // nome usado nas versões anteriores (é removida)
const ABA_EMPRESTIMOS = 'Emprestimos (leitura)';
const ABA_BICHOS = 'Bichinhos';

// ===================== BICHINHO VIRTUAL =====================
// Cada colaboração no "Ainda está aqui?" é uma refeição. Os pontos são calculados só aqui no servidor.
const PET_LIMIARES = [0, 10, 25, 45, 70, 100, 140, 190, 250, 330];   // pontos para cada uma das 10 etapas
const PET_PONTOS = { ok: 1, acabando: 3, nao_encontrado: 3 };       // "não encontrei" só vale depois que um administrador confirma
const PET_DIAS_ITEM = 30;     // cada material alimenta o bichinho de uma pessoa no máximo 1 vez nesse período
const PET_MAX_DIA = 10;       // refeições por dia, no máximo
const COLS = ['Email', 'Administrador', 'Exportar', 'Editar', 'PrecisaDefinirSenha', 'Salt', 'Hash', 'VersaoToken', 'UltimoAcesso', 'CriadoEm'];
const TAM_PEDACO = 40000;   // caracteres por célula na aba Dados

// ===================== INSTALAÇÃO =====================
function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let us = ss.getSheetByName(ABA_USUARIOS);
  if (!us) us = ss.insertSheet(ABA_USUARIOS);
  if (us.getLastRow() === 0) us.appendRow(COLS);
  const existentes = lerUsuarios_().map(u => u.email);
  USUARIOS_INICIAIS.forEach(u => {
    if (!existentes.includes(u.email)) us.appendRow(novaLinha_(u));
  });
  us.setFrozenRows(1);

  let ds = ss.getSheetByName(ABA_DADOS);
  if (!ds) {
    ds = ss.insertSheet(ABA_DADOS);
    ds.getRange(1, 1, 4, 2).setValues([['Versao', 0], ['AtualizadoEm', ''], ['AtualizadoPor', ''], ['JSON (em pedaços abaixo)', '']]);
  }
  segredo_();   // cria a chave secreta das sessões
  // atualiza as abas "(leitura)" a cada 10 minutos, fora do caminho do salvamento
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'atualizarEspelho').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('atualizarEspelho').timeBased().everyMinutes(10).create();
  // confere as validades uma vez por dia e avisa os administradores
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'verificarValidades').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('verificarValidades').timeBased().everyDays(1).atHour(HORA_VERIFICACAO).create();
  limparCache_();
  Logger.log('Pronto! Agora faça Implantar > Nova implantação > App da Web.');
}

// menu na planilha
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Mapa de Materiais')
    .addItem('Enviar alterações da aba Materiais para o site', 'enviarPlanilha')
    .addItem('Recarregar a aba Materiais a partir do site (descarta o que não foi enviado)', 'recarregarMateriais')
    .addSeparator()
    .addItem('Atualizar abas agora', 'atualizarEspelhoAgora')
    .addToUi();
}
function atualizarEspelhoAgora() { PropertiesService.getScriptProperties().setProperty('ESPELHO_PENDENTE', '1'); atualizarEspelho(); }
function atualizarEspelho() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('ESPELHO_PENDENTE') !== '1') return;
  const d = lerDadosPlanilha_();
  if (d.data) espelhar_(d.data);
  p.deleteProperty('ESPELHO_PENDENTE');
}

// ===================== ENTRADA DA API =====================
function doGet() {
  return json_({ ok: true, sistema: NOME_SISTEMA });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ error: 'Requisição inválida.' }); }
  try {
    console.log('ação: ' + req.action + (req.email ? ' (' + normEmail_(req.email) + ')' : ''));
    const fn = ACOES_[req.action];
    if (!fn) return json_({ error: 'Ação desconhecida.' });
    return json_(fn(req));
  } catch (err) {
    if (err && err.auth) return json_({ error: 'auth', message: err.message });
    console.error('erro em ' + req.action + ': ' + (err && err.stack || err));
    return json_({ error: String(err && err.message || err) });
  }
}

const ACOES_ = {
  login: req => {
    const email = normEmail_(req.email);
    const falhas = contarFalhas_(email);
    if (falhas >= 5) return { error: 'Muitas tentativas erradas. Aguarde 15 minutos e tente de novo.' };
    const u = acharUsuario_(email);
    if (!u) { registrarFalha_(email); return { error: 'E-mail ou senha incorretos.' }; }
    if (u.precisaDefinirSenha || !u.hash) {
      if (String(req.password) !== SENHA_INICIAL) { registrarFalha_(email); return { error: 'E-mail ou senha incorretos.' }; }
      limparFalhas_(email);
      if (!CONFIRMAR_POR_EMAIL) return { needSetup: true, codeSent: false };
      return Object.assign({ needSetup: true, codeSent: true }, enviarCodigo_(email, 'primeiro acesso'));
    }
    if (hash_(String(req.password), u.salt) !== u.hash) { registrarFalha_(email); return { error: 'E-mail ou senha incorretos.' }; }
    limparFalhas_(email);
    marcarAcesso_(u);
    return { ok: true, token: criarToken_(u), user: publico_(u) };
  },

  setPassword: req => {
    const t0 = Date.now();
    const email = normEmail_(req.email);
    const u = acharUsuario_(email);
    if (!u) return { error: 'Usuário não encontrado.' };
    const nova = String(req.newPassword || '');
    if (nova.length < SENHA_MINIMA) return { error: `A senha precisa ter pelo menos ${SENHA_MINIMA} caracteres.` };
    if (nova === SENHA_INICIAL) return { error: 'Escolha uma senha diferente da senha inicial.' };
    if (CONFIRMAR_POR_EMAIL) {
      const cc = conferirCodigo_(email, req.code);
      if (!cc.ok && CacheService.getScriptCache().get('definida:' + email)) {
        // a senha foi salva há pouco (ex.: a conexão caiu antes da resposta chegar)
        return { error: 'A sua senha já tinha sido salva. Entre com o seu e-mail e a senha nova.', alreadySet: true };
      }
      if (!cc.ok) {
        const msg = {
          expirado: `Este código expirou ou já foi usado (cada código vale ${MINUTOS_CODIGO} minutos). Clique em “Reenviar código” para receber um novo.`,
          errado: `Código incorreto. Confira se é o do e-mail mais recente. ${cc.restantes === 1 ? 'Resta 1 tentativa' : `Restam ${cc.restantes} tentativas`}.`,
          bloqueado: `Código digitado errado ${TENTATIVAS_CODIGO} vezes e cancelado por segurança. Clique em “Reenviar código” para receber um novo.`,
        }[cc.motivo];
        return { error: msg, codeError: cc.motivo, restantes: cc.restantes || 0 };
      }
    } else {
      // sem e-mail: só permite definir senha no primeiro acesso, com a senha inicial
      if (!(u.precisaDefinirSenha || !u.hash) || String(req.initialPassword) !== SENHA_INICIAL) return { error: 'Não autorizado.' };
    }
    console.log('setPassword: código ok em ' + (Date.now() - t0) + ' ms');
    u.salt = Utilities.getUuid();
    u.hash = hash_(nova, u.salt);
    console.log('setPassword: hash em ' + (Date.now() - t0) + ' ms');
    u.precisaDefinirSenha = false;
    u.versaoToken = (Number(u.versaoToken) || 0) + 1;   // derruba sessões antigas
    salvarUsuario_(u);
    marcarAcesso_(u);
    console.log('setPassword: gravado em ' + (Date.now() - t0) + ' ms');
    CacheService.getScriptCache().put('definida:' + email, '1', MINUTOS_CODIGO * 60);
    return { ok: true, token: criarToken_(u), user: publico_(u) };
  },

  requestReset: req => {
    const email = normEmail_(req.email);
    const u = acharUsuario_(email);
    if (!CONFIRMAR_POR_EMAIL) return { ok: true, emailEnabled: false };
    // resposta com o mesmo formato exista ou não o e-mail (não revela quem está cadastrado)
    const info = u ? enviarCodigo_(email, u.precisaDefinirSenha || !u.hash ? 'primeiro acesso' : 'troca de senha')
                   : { sent: true, replaced: false, expiresIn: MINUTOS_CODIGO * 60, wait: SEGUNDOS_REENVIO };
    return Object.assign({ ok: true, emailEnabled: true }, info);
  },

  me: req => ({ ok: true, user: publico_(autenticar_(req.token)) }),

  getData: req => {
    const u = autenticar_(req.token);
    const d = lerDados_();
    d.user = publico_(u);
    // quem só consulta (alunos) não recebe os registros de empréstimo do almoxarifado
    if (!u.editar && !u.admin && d.data) d.data = Object.assign({}, d.data, { loans: [] });
    try { d.pet = petPublico_(lerPets_()[u.email] || novoPet_(u.email)); } catch (err) { console.error(err); }
    return d;
  },

  version: req => {
    autenticar_(req.token);
    return { ok: true, version: versaoAtual_() };
  },

  saveData: req => {
    const u = autenticar_(req.token);
    if (!u.editar) return { error: 'Você não tem permissão para editar.' };
    const texto = typeof req.data === 'string' ? req.data : JSON.stringify(req.data);
    try { JSON.parse(texto); } catch (err) { return { error: 'Dados inválidos.' }; }
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const atual = versaoAtual_();
      if (req.baseVersion != null && Number(req.baseVersion) !== atual) {
        const d = lerDados_();
        d.conflict = true;
        return d;
      }
      const nova = atual + 1;
      gravarDados_(texto, nova, u.email);
      return { ok: true, version: nova };
    } finally {
      lock.releaseLock();
    }
  },

  // "Este produto ainda está aqui?" — qualquer pessoa com login pode responder
  report: req => {
    const u = autenticar_(req.token);
    const kind = String(req.kind || '');
    if (!['ok', 'acabando', 'nao_encontrado'].includes(kind)) return { error: 'Resposta inválida.' };
    const nota = String(req.note || '').slice(0, 500);
    let item, nova;
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const d = lerDados_();
      if (!d.data || !Array.isArray(d.data.items)) return { error: 'Não há materiais cadastrados.' };
      item = d.data.items.find(i => i.id === req.itemId);
      if (!item) return { error: 'Este material não existe mais. Atualize a página.' };
      const agora = Date.now();
      item.reports = (item.reports || []).concat([{ kind, by: u.email, at: agora, note: nota }]).slice(-10);
      if (kind === 'ok') { item.status = 'ok'; item.lastSeen = { by: u.email, at: agora }; }
      else { item.status = kind; item.statusBy = u.email; item.statusAt = agora; item.statusNote = nota; }
      nova = versaoAtual_() + 1;
      gravarDados_(JSON.stringify(d.data), nova, u.email);
    } finally {
      lock.releaseLock();
    }
    let pet = null;
    try { pet = kind === 'nao_encontrado' ? petPendente_(u.email, item.id) : alimentar_(u.email, kind, item.id); }
    catch (err) { console.error('bichinho: ' + err); }
    if (kind !== 'ok') {
      const titulo = kind === 'nao_encontrado' ? 'Produto não encontrado' : 'Produto acabando';
      avisarAdmins_(`${titulo}: ${item.name} (${item.loc})`,
        `${titulo}.\n\nMaterial: ${item.name}\nLocal: ${item.loc}${item.qty ? '\nQuantidade cadastrada: ' + item.qty : ''}\n` +
        `Avisado por: ${u.email}\n${nota ? 'Observação: ' + nota + '\n' : ''}\n` +
        `Quando resolver (reposição ou material encontrado), marque como resolvido em "Avisos" no site.`);
    }
    return { ok: true, version: nova, pet };
  },

  // administrador confirma (ou não) um "não encontrei": se confirmar, o bichinho de quem avisou ganha a refeição
  validarAviso: req => {
    const u = autenticar_(req.token);
    if (!u.admin && !u.editar) return { error: 'Sem permissão.' };
    const d = lerDados_();
    const item = d.data && (d.data.items || []).find(i => i.id === req.itemId);
    if (!item || !item.statusBy) return { ok: true, premiado: false };
    const quem = normEmail_(item.statusBy);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const pets = lerPets_(), p = pets[quem];
      if (!p || !p.dados.pend[item.id]) return { ok: true, premiado: false };
      delete p.dados.pend[item.id];
      if (!req.confirmado) { gravarPet_(p); return { ok: true, premiado: false }; }
      const r = alimentarPet_(p, 'nao_encontrado', item.id, Date.now());
      gravarPet_(p);
      return { ok: true, premiado: r.comeu, para: quem };
    } finally { lock.releaseLock(); }
  },

  petNome: req => {
    const u = autenticar_(req.token);
    const nome = String(req.nome || '').replace(/[<>]/g, '').trim().slice(0, 20);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const pets = lerPets_(), p = pets[u.email] || novoPet_(u.email);
      p.apelido = nome; gravarPet_(p);
      return { ok: true, pet: petPublico_(p) };
    } finally { lock.releaseLock(); }
  },

  // ---------- administração de usuários ----------
  listUsers: req => {
    exigirAdmin_(req.token);
    return { ok: true, users: lerUsuarios_().map(u => Object.assign(publico_(u), {
      aguardandoPrimeiroAcesso: u.precisaDefinirSenha || !u.hash,
      ultimoAcesso: u.ultimoAcesso ? Utilities.formatDate(new Date(u.ultimoAcesso), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm') : '',
    })) };
  },

  saveUser: req => {
    const adm = exigirAdmin_(req.token);
    const dados = req.user || {};
    const email = normEmail_(dados.email);
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { error: 'E-mail inválido.' };
    let u = acharUsuario_(email);
    if (u && u.email === adm.email && !dados.admin) return { error: 'Você não pode tirar o seu próprio acesso de administrador.' };
    if (!u) {
      abaUsuarios_().appendRow(novaLinha_({ email, admin: !!dados.admin, exportar: !!dados.exportar, editar: !!dados.editar }));
      invalidarUsuarios_();
    } else {
      u.admin = !!dados.admin; u.exportar = !!dados.exportar; u.editar = !!dados.editar;
      salvarUsuario_(u);
    }
    return { ok: true };
  },

  removeUser: req => {
    const adm = exigirAdmin_(req.token);
    const email = normEmail_(req.email);
    if (email === adm.email) return { error: 'Você não pode remover a si mesmo.' };
    const u = acharUsuario_(email);
    if (!u) return { error: 'Usuário não encontrado.' };
    if (u.admin && lerUsuarios_().filter(x => x.admin).length <= 1) return { error: 'É preciso manter pelo menos um administrador.' };
    abaUsuarios_().deleteRow(u.linha);
    invalidarUsuarios_();
    return { ok: true };
  },

  resetUser: req => {
    exigirAdmin_(req.token);
    const u = acharUsuario_(normEmail_(req.email));
    if (!u) return { error: 'Usuário não encontrado.' };
    u.precisaDefinirSenha = true; u.hash = ''; u.salt = '';
    u.versaoToken = (Number(u.versaoToken) || 0) + 1;
    salvarUsuario_(u);
    return { ok: true };
  },
};

// ===================== USUÁRIOS =====================
function abaUsuarios_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_USUARIOS);
  if (!s) throw new Error('Rode a função configurar() primeiro.');
  return s;
}
function bool_(v) { return v === true || String(v).toUpperCase() === 'TRUE' || v === 1 || v === '1'; }
function normEmail_(e) { return String(e || '').trim().toLowerCase(); }
function novaLinha_(u) {
  return [normEmail_(u.email), !!u.admin, !!u.exportar, !!u.editar, true, '', '', 0, '', new Date()];
}
function lerUsuarios_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('usuarios');
  if (c) return JSON.parse(c);
  const lista = lerUsuariosPlanilha_();
  try { cache.put('usuarios', JSON.stringify(lista), 600); } catch (err) {}
  return lista;
}
function invalidarUsuarios_() { CacheService.getScriptCache().remove('usuarios'); }
function lerUsuariosPlanilha_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_USUARIOS);
  if (!s || s.getLastRow() < 2) return [];
  const linhas = s.getRange(2, 1, s.getLastRow() - 1, COLS.length).getValues();
  return linhas.map((r, i) => ({
    linha: i + 2, email: normEmail_(r[0]), admin: bool_(r[1]), exportar: bool_(r[2]), editar: bool_(r[3]),
    precisaDefinirSenha: bool_(r[4]), salt: String(r[5] || ''), hash: String(r[6] || ''),
    versaoToken: Number(r[7]) || 0, ultimoAcesso: r[8] ? new Date(r[8]).getTime() : '', criadoEm: r[9] ? new Date(r[9]).getTime() : '',
  })).filter(u => u.email);
}
function acharUsuario_(email) { return lerUsuarios_().find(u => u.email === email) || null; }
function salvarUsuario_(u) {
  abaUsuarios_().getRange(u.linha, 1, 1, COLS.length).setValues([[
    u.email, u.admin, u.exportar, u.editar, u.precisaDefinirSenha, u.salt, u.hash, u.versaoToken,
    u.ultimoAcesso ? new Date(u.ultimoAcesso) : '', u.criadoEm ? new Date(u.criadoEm) : '',
  ]]);
  invalidarUsuarios_();
}
function marcarAcesso_(u) { abaUsuarios_().getRange(u.linha, 9).setValue(new Date()); invalidarUsuarios_(); }
function publico_(u) { return { email: u.email, admin: u.admin, exportar: u.exportar || u.admin, editar: u.editar || u.admin }; }

// ===================== SENHAS E SESSÕES =====================
function hex_(bytes) { return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join(''); }
function hash_(senha, salt) {
  // SHA-256 repetido com "sal" individual: a senha nunca fica gravada, só este resumo.
  // Calculado em JavaScript puro (rápido; não depende dos serviços do Google).
  let h = salt + ':' + senha;
  for (let i = 0; i < 1000; i++) h = sha256Hex_(h + salt);
  return h;
}
function sha256Hex_(texto) {
  const s = unescape(encodeURIComponent(texto));   // UTF-8
  const K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
  let H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
  const l = s.length, n = (((l + 8) >> 6) + 1) * 16, m = new Array(n).fill(0);
  for (let i = 0; i < l; i++) m[i >> 2] |= s.charCodeAt(i) << (24 - (i % 4) * 8);
  m[l >> 2] |= 0x80 << (24 - (l % 4) * 8);
  m[n - 1] = l * 8;
  const w = new Array(64);
  const r = (x, k) => (x >>> k) | (x << (32 - k));
  for (let j = 0; j < n; j += 16) {
    for (let i = 0; i < 64; i++) {
      if (i < 16) w[i] = m[j + i] | 0;
      else w[i] = (w[i - 16] + (r(w[i - 15], 7) ^ r(w[i - 15], 18) ^ (w[i - 15] >>> 3)) + w[i - 7] + (r(w[i - 2], 17) ^ r(w[i - 2], 19) ^ (w[i - 2] >>> 10))) | 0;
    }
    let [a, b, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const t1 = (h + (r(e, 6) ^ r(e, 11) ^ r(e, 25)) + ((e & f) ^ (~e & g)) + K[i] + w[i]) | 0;
      const t2 = ((r(a, 2) ^ r(a, 13) ^ r(a, 22)) + ((a & b) ^ (a & c) ^ (b & c))) | 0;
      h = g; g = f; f = e; e = (d + t1) | 0; d = c; c = b; b = a; a = (t1 + t2) | 0;
    }
    H = [H[0] + a, H[1] + b, H[2] + c, H[3] + d, H[4] + e, H[5] + f, H[6] + g, H[7] + h].map(x => x | 0);
  }
  return H.map(x => ('00000000' + (x >>> 0).toString(16)).slice(-8)).join('');
}

function segredo_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SEGREDO_SESSAO');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SEGREDO_SESSAO', s); }
  return s;
}
function b64_(s) { return Utilities.base64EncodeWebSafe(s, Utilities.Charset.UTF_8).replace(/=+$/, ''); }
function assinatura_(texto) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(texto, segredo_(), Utilities.Charset.UTF_8)).replace(/=+$/, '');
}
function criarToken_(u) {
  const payload = [u.email, Date.now() + DIAS_SESSAO * 864e5, u.versaoToken].join('|');
  return b64_(payload) + '.' + assinatura_(payload);
}
function autenticar_(token) {
  const erro = msg => { const e = new Error(msg); e.auth = true; return e; };
  if (!token || String(token).indexOf('.') < 0) throw erro('Faça login.');
  const [p64, sig] = String(token).split('.');
  let payload;
  try { payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(p64 + '==='.slice((p64.length + 3) % 4))).getDataAsString('UTF-8'); }
  catch (err) { throw erro('Sessão inválida.'); }
  if (assinatura_(payload) !== sig) throw erro('Sessão inválida.');
  const [email, exp, ver] = payload.split('|');
  if (Date.now() > Number(exp)) throw erro('Sua sessão expirou. Entre de novo.');
  const u = acharUsuario_(email);
  if (!u) throw erro('Seu acesso foi removido.');
  if (Number(ver) !== Number(u.versaoToken)) throw erro('Sua senha foi alterada. Entre de novo.');
  return u;
}
function exigirAdmin_(token) {
  const u = autenticar_(token);
  if (!u.admin) throw new Error('Apenas administradores podem fazer isso.');
  return u;
}

// limite de tentativas de login
function contarFalhas_(email) { return Number(CacheService.getScriptCache().get('falhas:' + email)) || 0; }
function registrarFalha_(email) { CacheService.getScriptCache().put('falhas:' + email, String(contarFalhas_(email) + 1), 900); }
function limparFalhas_(email) { CacheService.getScriptCache().remove('falhas:' + email); }

// código por e-mail
// Envia um código novo, ou avisa que um código acabou de ser enviado.
// Devolve: sent (enviou agora?), replaced (havia um código anterior que deixou de valer?),
//          expiresIn (segundos até o código atual expirar), wait (segundos até poder pedir outro)
function enviarCodigo_(email, motivo) {
  const cache = CacheService.getScriptCache(), agora = Date.now();
  const raw = cache.get('codigo:' + email);
  const anterior = raw ? JSON.parse(raw) : null;
  if (anterior && anterior.enviadoEm && agora - anterior.enviadoEm < SEGUNDOS_REENVIO * 1000) {
    return { sent: false, replaced: false,
      expiresIn: Math.max(0, Math.round((anterior.expira - agora) / 1000)),
      wait: Math.ceil((SEGUNDOS_REENVIO * 1000 - (agora - anterior.enviadoEm)) / 1000) };
  }
  const codigo = String(Math.floor(100000 + Math.random() * 900000));
  const c = { codigo, tentativas: 0, enviadoEm: agora, expira: agora + MINUTOS_CODIGO * 60000 };
  cache.put('codigo:' + email, JSON.stringify(c), MINUTOS_CODIGO * 60);
  const hora = Utilities.formatDate(new Date(c.expira), 'America/Sao_Paulo', 'HH:mm');
  MailApp.sendEmail({
    to: email,
    subject: `${NOME_SISTEMA}: código ${codigo}`,
    body: `Seu código para ${motivo} é: ${codigo}\n\nEle vale por ${MINUTOS_CODIGO} minutos (até as ${hora}).\n` +
          `Se você pedir outro código, este deixa de valer: use sempre o do e-mail mais recente.\n\n` +
          `Se você não pediu este código, ignore este e-mail.`,
  });
  return { sent: true, replaced: !!anterior, expiresIn: MINUTOS_CODIGO * 60, wait: SEGUNDOS_REENVIO };
}
function conferirCodigo_(email, codigo) {
  const cache = CacheService.getScriptCache();
  const raw = cache.get('codigo:' + email);
  if (!raw) return { ok: false, motivo: 'expirado' };
  const c = JSON.parse(raw);
  if (c.expira && Date.now() > c.expira) { cache.remove('codigo:' + email); return { ok: false, motivo: 'expirado' }; }
  if (String(codigo || '').trim() === c.codigo) { cache.remove('codigo:' + email); return { ok: true }; }
  c.tentativas++;
  if (c.tentativas >= TENTATIVAS_CODIGO) { cache.remove('codigo:' + email); return { ok: false, motivo: 'bloqueado' }; }
  cache.put('codigo:' + email, JSON.stringify(c), Math.max(1, Math.round((c.expira - Date.now()) / 1000)));
  return { ok: false, motivo: 'errado', restantes: TENTATIVAS_CODIGO - c.tentativas };
}

// ===================== DADOS =====================
function abaDados_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_DADOS);
  if (!s) throw new Error('Rode a função configurar() primeiro.');
  return s;
}
function versaoAtual_() {
  const p = PropertiesService.getScriptProperties().getProperty('VERSAO');
  if (p != null) return Number(p) || 0;
  const v = Number(abaDados_().getRange(1, 2).getValue()) || 0;
  PropertiesService.getScriptProperties().setProperty('VERSAO', String(v));
  return v;
}
const TAM_CACHE = 90000;   // caracteres por item do cache (limite do Google: 100 KB)
function guardarCache_(texto, versao) {
  const cache = CacheService.getScriptCache(), itens = {};
  let n = 0;
  for (let i = 0; i < texto.length; i += TAM_CACHE) itens['dados:' + n++] = texto.slice(i, i + TAM_CACHE);
  itens['dados:meta'] = JSON.stringify({ n, versao });
  try { cache.putAll(itens, 21600); } catch (err) { cache.remove('dados:meta'); }
}
function limparCache_() { CacheService.getScriptCache().removeAll(['dados:meta', 'usuarios']); }
function lerDados_() {
  const versao = versaoAtual_();
  const cache = CacheService.getScriptCache();
  const metaRaw = cache.get('dados:meta');
  if (metaRaw) {
    const meta = JSON.parse(metaRaw);
    if (meta.versao === versao) {
      const chaves = [];
      for (let i = 0; i < meta.n; i++) chaves.push('dados:' + i);
      const partes = meta.n ? cache.getAll(chaves) : {};
      if (chaves.every(k => partes[k] != null)) {
        const texto = chaves.map(k => partes[k]).join('');
        try { return { ok: true, version: versao, data: texto ? JSON.parse(texto) : null }; } catch (err) { /* lê da planilha */ }
      }
    }
  }
  const d = lerDadosPlanilha_();
  d.version = versao;
  if (d.texto) guardarCache_(d.texto, versao);
  delete d.texto;
  return d;
}
function lerDadosPlanilha_() {
  const ds = abaDados_();
  const versao = Number(ds.getRange(1, 2).getValue()) || 0;
  const ultima = ds.getLastRow();
  let texto = '';
  if (ultima >= 5) texto = ds.getRange(5, 1, ultima - 4, 1).getValues().map(r => r[0]).join('');
  let data = null;
  if (texto) { try { data = JSON.parse(texto); } catch (err) { data = null; } }
  return { ok: true, version: versao, data, texto };
}
function gravarDados_(texto, versao, email) {
  const ds = abaDados_();
  const pedacos = [];
  for (let i = 0; i < texto.length; i += TAM_PEDACO) pedacos.push([texto.slice(i, i + TAM_PEDACO)]);
  const ultima = ds.getLastRow();
  const linhas = Math.max(pedacos.length, ultima - 4, 1);
  const valores = [];
  for (let i = 0; i < linhas; i++) valores.push(pedacos[i] || ['']);
  ds.getRange(5, 1, linhas, 1).setValues(valores);          // uma única escrita
  ds.getRange(1, 2, 3, 1).setValues([[versao], [new Date()], [email]]);
  const p = PropertiesService.getScriptProperties();
  p.setProperties({ VERSAO: String(versao), ESPELHO_PENDENTE: '1' });
  guardarCache_(texto, versao);
}

// abas só para leitura humana (geradas a cada gravação)
// ===================== AVISOS PARA OS ADMINISTRADORES =====================
function avisarAdmins_(assunto, corpo) {
  const admins = lerUsuarios_().filter(u => u.admin).map(u => u.email);
  if (!admins.length) return;
  try {
    MailApp.sendEmail({ to: admins.join(','), subject: `${NOME_SISTEMA}: ${assunto}`,
      body: corpo + (SITE_URL ? `\n\nAbrir o site: ${SITE_URL}` : '') });
  } catch (err) { console.error('e-mail não enviado: ' + err); }
}
function diasAte_(iso) {
  const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'yyyy-MM-dd');
  return Math.round((Date.parse(iso + 'T12:00:00Z') - Date.parse(hoje + 'T12:00:00Z')) / 864e5);
}
// roda uma vez por dia (gatilho criado pelo configurar). Avisa cada material só uma vez em cada etapa
// e cada empréstimo atrasado só uma vez (de novo apenas se a data de devolução mudar).
function verificarValidades() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let venceu = [], vence = [], atrasados = [];
  try {
    const d = lerDados_();
    if (!d.data || !Array.isArray(d.data.items)) return;
    let mudou = false;
    (d.data.loans || []).forEach(l => {
      const atrasado = !l.returned && l.due && diasAte_(l.due) < 0;
      if (atrasado && l.avisoAtraso !== l.due) { atrasados.push(l); l.avisoAtraso = l.due; mudou = true; }
      else if (!atrasado && l.avisoAtraso) { delete l.avisoAtraso; mudou = true; }
    });
    d.data.items.forEach(i => {
      if (!i.validade) { if (i.avisoValidade) { delete i.avisoValidade; mudou = true; } return; }
      const dias = diasAte_(i.validade);
      const etapa = dias < 0 ? 'venceu' : dias <= DIAS_AVISO_VALIDADE ? 'vence' : '';
      if (etapa && i.avisoValidade !== etapa + ':' + i.validade) {
        (etapa === 'venceu' ? venceu : vence).push({ i, dias });
        i.avisoValidade = etapa + ':' + i.validade; mudou = true;
      } else if (!etapa && i.avisoValidade) { delete i.avisoValidade; mudou = true; }
    });
    if (mudou) gravarDados_(JSON.stringify(d.data), versaoAtual_() + 1, 'verificação automática');
  } finally {
    lock.releaseLock();
  }
  if (!venceu.length && !vence.length && !atrasados.length) return;
  const br = iso => iso.split('-').reverse().join('/');
  let corpo = '';
  if (atrasados.length) corpo += 'EMPRÉSTIMOS ATRASADOS (não devolvidos até a data prevista):\n' + atrasados.map(l =>
    `• ${l.equip}${l.qty ? ' (' + l.qty + ')' : ''} — com ${l.borrower}${l.btype === 'lab' ? ' (laboratório)' : ''}, emprestado em ${l.date ? br(l.date) : '?'}` +
    `${l.lender ? ' por ' + l.lender : ''}; devolução prevista para ${br(l.due)} (${-diasAte_(l.due)} dia(s) de atraso)`).join('\n') + '\n\n';
  if (venceu.length || vence.length) corpo += 'Materiais que precisam de compra ou troca:\n';
  if (venceu.length) corpo += '\nVENCIDOS:\n' + venceu.map(x => `• ${x.i.name} (${x.i.loc}) — venceu em ${br(x.i.validade)}`).join('\n') + '\n';
  if (vence.length) corpo += `\nVENCEM NOS PRÓXIMOS ${DIAS_AVISO_VALIDADE} DIAS:\n` + vence.map(x => `• ${x.i.name} (${x.i.loc}) — vence em ${br(x.i.validade)} (${x.dias === 0 ? 'hoje' : x.dias + ' dias'})`).join('\n') + '\n';
  const partes = [];
  if (atrasados.length) partes.push(`${atrasados.length} empréstimo(s) atrasado(s)`);
  if (venceu.length + vence.length) partes.push(`${venceu.length + vence.length} material(is) com validade para conferir`);
  avisarAdmins_(partes.join(' e '), corpo);
}

function espelhar_(db) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // a aba Materiais só é reescrita quando não há alterações dela esperando para serem enviadas
  if (!materiaisComPendencias_()) escreverMateriais_(ss, db);
  const tipo = { lab: 'Laboratório', pessoa: 'Pessoa' };
  const linhasE = (db.loans || []).map(l => [l.equip || '', l.qty || '', l.borrower || '', tipo[l.btype] || '', l.date || '', l.lender || '', l.due || '', l.returned || '', l.notes || '']);
  escreverAba_(ss, ABA_EMPRESTIMOS, ['Equipamento', 'Qtd', 'Emprestado para', 'Tipo', 'Data', 'Quem emprestou', 'Devolução prevista', 'Devolvido em', 'Observações'], linhasE);
}
function escreverAba_(ss, nome, cab, linhas) {
  let s = ss.getSheetByName(nome);
  if (!s) s = ss.insertSheet(nome);
  s.clearContents();
  s.getRange(1, 1, 1, cab.length).setValues([cab]).setFontWeight('bold');
  if (linhas.length) s.getRange(2, 1, linhas.length, cab.length).setValues(linhas);
  s.setFrozenRows(1);
}

// ===================== BICHINHOS: GUARDAR E CALCULAR =====================
const COLS_PET = ['Email', 'Apelido do bichinho', 'Pontos', 'Etapa', 'Espécie', 'Última refeição', 'Está aqui', 'Acabando', 'Não encontrei', 'Dados (não altere)'];
function abaPets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(ABA_BICHOS);
  if (!s) { s = ss.insertSheet(ABA_BICHOS); s.getRange(1, 1, 1, COLS_PET.length).setValues([COLS_PET]).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
function petEtapa_(pontos) { let e = 1; PET_LIMIARES.forEach((l, i) => { if (pontos >= l) e = i + 1; }); return e; }
function novoPet_(email) { return { row: 0, email, apelido: '', pontos: 0, especie: '', ultima: 0, ok: 0, low: 0, miss: 0, dados: { itens: {}, pend: {}, dia: '', nDia: 0 } }; }
function lerPets_() {
  const s = abaPets_(), n = s.getLastRow() - 1, out = {};
  if (n < 1) return out;
  s.getRange(2, 1, n, COLS_PET.length).getValues().forEach((r, i) => {
    const email = normEmail_(r[0]); if (!email) return;
    let dados = {}; try { dados = JSON.parse(r[9] || '{}'); } catch (err) {}
    const ult = r[5] instanceof Date ? r[5].getTime() : (Number(r[5]) || 0);
    out[email] = { row: i + 2, email, apelido: String(r[1] || ''), pontos: Number(r[2]) || 0, especie: String(r[4] || ''), ultima: ult,
      ok: Number(r[6]) || 0, low: Number(r[7]) || 0, miss: Number(r[8]) || 0,
      dados: Object.assign({ itens: {}, pend: {}, dia: '', nDia: 0 }, dados) };
  });
  return out;
}
function gravarPet_(p) {
  const s = abaPets_();
  const linha = [p.email, p.apelido, p.pontos, petEtapa_(p.pontos), p.especie, p.ultima ? new Date(p.ultima) : '', p.ok, p.low, p.miss, JSON.stringify(p.dados)];
  if (p.row) s.getRange(p.row, 1, 1, COLS_PET.length).setValues([linha]);
  else { s.appendRow(linha); p.row = s.getLastRow(); }
}
function petPublico_(p) {
  const etapa = petEtapa_(p.pontos);
  return { apelido: p.apelido, pontos: p.pontos, etapa, especie: p.especie, ultima: p.ultima, ok: p.ok, low: p.low, miss: p.miss,
    proximo: PET_LIMIARES[etapa] != null ? PET_LIMIARES[etapa] : null, pendentes: Object.keys(p.dados.pend || {}).length };
}
// aplica uma refeição respeitando os limites; não grava
function alimentarPet_(p, tipo, itemId, agora) {
  const lim = agora - PET_DIAS_ITEM * 864e5;
  Object.keys(p.dados.itens).forEach(k => { if (p.dados.itens[k] < lim) delete p.dados.itens[k]; });
  if (p.dados.itens[itemId]) return { comeu: false, motivo: 'item' };
  const dia = Utilities.formatDate(new Date(agora), 'America/Sao_Paulo', 'yyyy-MM-dd');
  if (p.dados.dia !== dia) { p.dados.dia = dia; p.dados.nDia = 0; }
  if (p.dados.nDia >= PET_MAX_DIA) return { comeu: false, motivo: 'limite' };
  const antes = petEtapa_(p.pontos), ganhou = PET_PONTOS[tipo] || 1;
  p.pontos += ganhou; p.ultima = agora; p.dados.itens[itemId] = agora; p.dados.nDia++;
  if (tipo === 'ok') p.ok++; else if (tipo === 'acabando') p.low++; else p.miss++;
  let novaEspecie = false;
  if (!p.especie && petEtapa_(p.pontos) >= 5) {
    p.especie = p.miss > p.ok && p.miss >= p.low ? 'morcego' : p.low > p.ok ? 'coruja' : 'golfinho';
    novaEspecie = true;
  }
  return { comeu: true, ganhou, subiu: petEtapa_(p.pontos) > antes, novaEspecie };
}
function alimentar_(email, tipo, itemId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const pets = lerPets_(), p = pets[email] || novoPet_(email);
    const r = alimentarPet_(p, tipo, itemId, Date.now());
    if (r.comeu) gravarPet_(p);
    return Object.assign(r, { pet: petPublico_(p) });
  } finally { lock.releaseLock(); }
}
function petPendente_(email, itemId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const pets = lerPets_(), p = pets[email] || novoPet_(email);
    p.dados.pend[itemId] = Date.now(); gravarPet_(p);
    return { comeu: false, pendente: true, pet: petPublico_(p) };
  } finally { lock.releaseLock(); }
}

// ===================== ABA "MATERIAIS" EDITÁVEL =====================
// Colunas: A ID · B Código do local · C Material · D Categoria · E Quantidade · F Validade · G Observações
//          H Situação no site (só informação) · I Excluir · J Envio (preenchido pelo sistema)
const CAB_MAT = ['ID (não altere)', 'Código do local', 'Material', 'Categoria', 'Quantidade', 'Validade', 'Observações', 'Situação no site', 'Excluir', 'Envio'];
const NCOL_MAT = CAB_MAT.length;
const PENDENTE_TXT = '✎ alterado — não enviado';
function materiaisComPendencias_() {
  if (PropertiesService.getScriptProperties().getProperty('MATERIAIS_EDITADA') === '1') return true;
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_MATERIAIS);
  if (!s || s.getLastRow() < 2) return false;
  return s.getRange(2, NCOL_MAT, s.getLastRow() - 1, 1).getValues().some(r => /^[✎⚠]/.test(String(r[0])));
}
function escreverMateriais_(ss, db) {
  const velha = ss.getSheetByName(ABA_MATERIAIS_ANTIGA);
  if (velha && ss.deleteSheet) { try { ss.deleteSheet(velha); } catch (err) {} }
  let s = ss.getSheetByName(ABA_MATERIAIS);
  if (!s) s = ss.insertSheet(ABA_MATERIAIS);
  const cats = {};
  (db.categories || []).forEach(c => { cats[c.id] = c.name; });
  const sit = { acabando: 'Acabando', nao_encontrado: 'Não encontrado' };
  const itens = (db.items || []).slice().sort((a, b) => String(a.loc).localeCompare(String(b.loc)) || String(a.name).localeCompare(String(b.name)));
  const linhas = itens.map(i => [i.id, i.loc || '', i.name || '', cats[i.cat] || '', i.qty || '', i.validade ? dataPlanilha_(i.validade) : '',
    i.notes || '', sit[i.status] || '', false, '']);
  if (s.clear) s.clear(); else s.clearContents();
  s.getRange(1, 1, 1, NCOL_MAT).setValues([CAB_MAT]).setFontWeight('bold');
  if (linhas.length) s.getRange(2, 1, linhas.length, NCOL_MAT).setValues(linhas);
  s.setFrozenRows(1);
  formatarMateriais_(s, Math.max(linhas.length + 200, 300), (db.categories || []).map(c => c.name));
}
function formatarMateriais_(s, n, nomesCat) {
  if (!s.getRange(1, 1).setBackground) return;   // (ambiente de teste)
  s.getRange(1, 1, 1, NCOL_MAT).setBackground('#e7f0fb');
  s.getRange(2, 1, n, 1).setFontColor('#9aa3af');
  s.getRange(2, 8, n, 1).setFontColor('#6b7385');
  s.getRange(2, 6, n, 1).setNumberFormat('dd/mm/yyyy');
  s.getRange(2, 9, n, 1).insertCheckboxes();
  if (nomesCat.length) s.getRange(2, 4, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(nomesCat, true).setAllowInvalid(true).build());
  s.getRange(2, 6, n, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(true).build());
  s.getRange(1, 1).setNote('Identificador do material no site. Deixe em branco nas linhas novas: o sistema preenche ao enviar.');
  s.getRange(1, 2).setNote('Ex.: 101-A1G2, 105-B1A2P1, CAP-A1P1, 105-GL1P2. O móvel e a gaveta/prateleira precisam existir na planta.');
  s.getRange(1, 6).setNote('Opcional. Formato dd/mm/aaaa.');
  s.getRange(1, 9).setNote('Marque para excluir o material do site ao enviar.');
  s.getRange(1, 10).setNote('Preenchido pelo sistema. Depois de alterar, use o menu Mapa de Materiais → Enviar alterações da aba Materiais para o site.');
  s.setColumnWidth && [[1, 90], [2, 120], [3, 220], [4, 140], [5, 90], [6, 90], [7, 220], [8, 120], [9, 60], [10, 260]].forEach(([c, w]) => s.setColumnWidth(c, w));
}
const dataPlanilha_ = iso => { const [y, m, d] = iso.split('-').map(Number); return new Date(y, m - 1, d); };
const semAcento_ = t => String(t == null ? '' : t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();

// marca as linhas alteradas à mão (gatilho simples: roda sozinho a cada edição feita por uma pessoa)
function onEdit(e) {
  try {
    const r = e && e.range;
    if (!r || r.getSheet().getName() !== ABA_MATERIAIS) return;
    const c1 = r.getColumn(), c2 = c1 + r.getNumColumns() - 1;
    if (c2 < 1 || c1 > NCOL_MAT - 1) return;                       // só a coluna "Envio" mudou
    const r1 = Math.max(2, r.getRow()), r2 = r.getRow() + r.getNumRows() - 1;
    if (r2 < 2) return;
    const s = r.getSheet(), n = r2 - r1 + 1;
    s.getRange(r1, NCOL_MAT, n, 1).setValues(Array.from({ length: n }, () => [PENDENTE_TXT])).setBackground('#fff3bf').setFontColor('#7a5a00');
    PropertiesService.getScriptProperties().setProperty('MATERIAIS_EDITADA', '1');
  } catch (err) { console.error(err); }
}

function localValido_(data, codigo) {
  const code = String(codigo || '').trim().toUpperCase();
  const m = code.match(/^([0-9A-Z]{1,6})-(A|B|GL)(\d+)(?:A(\d+))?(?:([GP])(\d+))?$/);
  if (!m) return { erro: `código de local inválido “${codigo}” (ex.: 101-A1G2)` };
  const furn = `${m[1]}-${m[2]}${m[3]}`;
  const f = (data.furniture || []).find(x => String(x.code).toUpperCase() === furn);
  if (!f) return { erro: `o móvel ${furn} não existe na planta` };
  let comps = f.comps || [], onde = furn;
  if (m[4]) {
    if (f.type !== 'B') return { erro: `${furn} não é bancada, então não tem armários (A${m[4]})` };
    const c = (f.cabs || []).find(x => x.num === Number(m[4]));
    if (!c) return { erro: `a bancada ${furn} não tem o armário A${m[4]}` };
    comps = c.comps || []; onde = furn + 'A' + m[4];
  } else if (f.type === 'B' && m[5]) return { erro: `falta o armário da bancada (ex.: ${furn}A1${m[5]}${m[6]})` };
  if (m[5] && !comps.includes(m[5] + m[6])) return { erro: `${onde} não tem ${m[5] === 'G' ? 'a gaveta' : 'a prateleira'} ${m[5]}${m[6]}` };
  return { code };
}
function validadeDe_(v, tz) {
  if (v === '' || v == null) return { iso: '' };
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? { erro: 'validade inválida' } : { iso: Utilities.formatDate(v, tz, 'yyyy-MM-dd') };
  const t = String(v).trim();
  let m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return { iso: `${m[3]}-${('0' + m[2]).slice(-2)}-${('0' + m[1]).slice(-2)}` };
  m = t.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) return { iso: t };
  return { erro: `validade “${t}” não entendida (use dd/mm/aaaa)` };
}

// menu: envia para o site só as linhas marcadas como alteradas (e as linhas novas)
function enviarPlanilha() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), s = ss.getSheetByName(ABA_MATERIAIS);
  const avisar = msg => { try { SpreadsheetApp.getUi().alert(msg); } catch (err) { Logger.log(msg); } };
  if (!s || s.getLastRow() < 2) { avisar('A aba Materiais está vazia.'); return { enviados: 0, erros: 0 }; }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let res;
  try {
    const d = lerDadosPlanilha_();
    if (!d.data) { avisar('Não foi possível ler os dados do site.'); return { enviados: 0, erros: 0 }; }
    const data = d.data;
    data.items = data.items || [];
    const tz = ss.getSpreadsheetTimeZone ? ss.getSpreadsheetTimeZone() : 'America/Sao_Paulo';
    const catPor = {};
    (data.categories || []).forEach(c => { catPor[semAcento_(c.name)] = c.id; catPor[semAcento_(c.id)] = c.id; });
    const n = s.getLastRow() - 1, linhas = s.getRange(2, 1, n, NCOL_MAT).getValues();
    const status = linhas.map(l => [l[NCOL_MAT - 1]]), cor = linhas.map(() => null), ids = linhas.map(l => [l[0]]);
    const apagar = [];
    let mudou = 0, erros = 0, novos = 0, excluidos = 0;
    const agora = Utilities.formatDate(new Date(), tz, 'dd/MM HH:mm');
    linhas.forEach((l, i) => {
      const id = String(l[0] || '').trim(), loc = String(l[1] || '').trim(), nome = String(l[2] || '').trim();
      const st = String(l[NCOL_MAT - 1] || '');
      const vazia = !id && !loc && !nome && !String(l[3] || '').trim();
      if (vazia) return;
      if (!(/^[✎⚠]/.test(st) || (!id && nome))) return;            // linha não mexida: ignora
      const erro = msg => { status[i] = ['⚠ ' + msg]; cor[i] = 'erro'; erros++; };
      const idx = id ? data.items.findIndex(x => x.id === id) : -1;
      if (id && idx < 0) return erro('ID não encontrado no site (material excluído ou linha copiada). Apague o ID para cadastrar como novo.');
      if (l[8] === true || /^(sim|x|true)$/i.test(String(l[8]).trim())) {
        if (idx >= 0) { data.items.splice(idx, 1); excluidos++; mudou++; }
        apagar.push(i + 2); return;
      }
      if (!nome) return erro('falta o nome do material');
      const lv = localValido_(data, loc);
      if (lv.erro) return erro(lv.erro);
      const cat = catPor[semAcento_(l[3])];
      if (!cat) return erro(String(l[3] || '').trim() ? `categoria “${l[3]}” não existe (escolha uma da lista)` : 'falta a categoria');
      const v = validadeDe_(l[5], tz);
      if (v.erro) return erro(v.erro);
      const campos = { name: nome, loc: lv.code, cat, qty: String(l[4] == null ? '' : l[4]).trim(), notes: String(l[6] == null ? '' : l[6]).trim() };
      if (idx >= 0) {
        const it = data.items[idx];
        if ((it.validade || '') !== v.iso) delete it.avisoValidade;
        Object.assign(it, campos);
        if (v.iso) it.validade = v.iso; else delete it.validade;
      } else {
        const novo = Object.assign({ id: Date.now().toString(36) + Math.random().toString(36).slice(2, 6) }, campos);
        if (v.iso) novo.validade = v.iso;
        data.items.push(novo); ids[i] = [novo.id]; novos++;
      }
      mudou++; status[i] = ['✓ enviado ' + agora]; cor[i] = 'ok';
    });
    if (mudou) {
      let quem = 'planilha';
      try { quem = (Session.getActiveUser().getEmail() || 'planilha') + ' (planilha)'; } catch (err) {}
      gravarDados_(JSON.stringify(data), versaoAtual_() + 1, quem);
    }
    if (!erros) {                         // tudo certo: a aba volta a espelhar o site
      PropertiesService.getScriptProperties().deleteProperty('MATERIAIS_EDITADA');
      escreverMateriais_(ss, data);
    } else {                              // há erros: mantém a aba como está, com o motivo em cada linha
      s.getRange(2, 1, n, 1).setValues(ids);
      s.getRange(2, NCOL_MAT, n, 1).setValues(status);
      if (s.getRange(2, NCOL_MAT).setBackground) cor.forEach((c, i) => {
        if (c) s.getRange(i + 2, NCOL_MAT).setBackground(c === 'ok' ? '#d3f9d8' : '#ffe3e3').setFontColor(c === 'ok' ? '#2b8a3e' : '#c92a2a');
      });
      apagar.sort((a, b) => b - a).forEach(r => s.deleteRow(r));
    }
    res = { enviados: mudou - excluidos, novos, excluidos, erros };
  } finally {
    lock.releaseLock();
  }
  const partes = [];
  if (res.enviados) partes.push(`${res.enviados} material(is) enviado(s) para o site${res.novos ? ` (${res.novos} novo(s))` : ''}`);
  if (res.excluidos) partes.push(`${res.excluidos} excluído(s)`);
  if (!partes.length && !res.erros) partes.push('Nenhuma alteração para enviar. Altere uma linha (ela fica marcada com ✎) e envie de novo.');
  if (res.erros) partes.push(`${res.erros} linha(s) com problema, marcada(s) em vermelho na coluna Envio. Corrija e envie de novo.`);
  avisar(partes.join('\n') + (res.enviados || res.excluidos ? '\n\nQuem estiver com o site aberto vê a mudança em até 30 segundos.' : ''));
  return res;
}
// menu: descarta o que não foi enviado e copia de novo os materiais do site
function recarregarMateriais() {
  try {
    const ui = SpreadsheetApp.getUi();
    if (materiaisComPendencias_() && ui.alert('Há alterações na aba Materiais que ainda não foram enviadas. Descartar e recarregar a partir do site?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  } catch (err) {}
  PropertiesService.getScriptProperties().deleteProperty('MATERIAIS_EDITADA');
  const d = lerDadosPlanilha_();
  if (d.data) escreverMateriais_(SpreadsheetApp.getActiveSpreadsheet(), d.data);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===================== DIAGNÓSTICO =====================
// Escolha "testarSenha" no menu de funções e clique em Executar. Não altera nada na planilha.
function testarSenha() {
  const t0 = Date.now();
  const u = lerUsuarios_()[0];
  Logger.log('Usuários na planilha: ' + lerUsuarios_().length + (u ? ' (primeiro: ' + u.email + ')' : ''));
  hash_('teste12345', 'sal');
  Logger.log('Senha (hash): ok em ' + (Date.now() - t0) + ' ms');
  if (u) { autenticar_(criarToken_(u)); Logger.log('Sessão: ok'); }
  CacheService.getScriptCache().put('teste', '1', 60);
  Logger.log('Cache: ' + (CacheService.getScriptCache().get('teste') === '1' ? 'ok' : 'FALHOU'));
  Logger.log('Tudo certo. Tempo total: ' + (Date.now() - t0) + ' ms');
}
