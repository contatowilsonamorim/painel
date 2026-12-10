/**
 * ATENDIMENTO · Wilson Amorim — API (Google Apps Script)
 * Clientes avulsos: orçamento, proposta, ordem de serviço, pagamento, briefing,
 * produção, entrega, registro de marca, comunicados e avisos insistentes no Telegram.
 * 100% gratuito: Planilha Google + Drive + Apps Script + Telegram.
 *
 * Instalação: veja INSTALAR.md. Depois de colar este código, rode a função "instalar" uma vez.
 */

var ABAS = {
  clientes:    ['id', 'criado', 'nome', 'empresa', 'whatsapp', 'email', 'dados', 'obs'],
  projetos:    ['id', 'token', 'clienteId', 'servicos', 'titulo', 'etapas', 'etapa', 'status', 'valor', 'proposta', 'aprovadoEm',
                'orcamento', 'registro', 'pastaId', 'entregaAte', 'entregaVista', 'lembrete30', 'criado', 'atualizado'],
  eventos:     ['id', 'quando', 'projetoId', 'tipo', 'resumo', 'visto', 'avisos', 'ultimoAviso'],
  respostas:   ['id', 'quando', 'projetoId', 'servico', 'dados', 'final'],
  pagamentos:  ['id', 'projetoId', 'descricao', 'valor', 'vencimento', 'status', 'comprovante', 'pagoEm'],
  arquivos:    ['id', 'quando', 'projetoId', 'origem', 'categoria', 'nome', 'url', 'fileId'],
  comunicados: ['id', 'criado', 'tipo', 'titulo', 'texto', 'inicio', 'fim', 'ativo']
};

/* ID da planilha "Atendimento · Base" (o script também funciona colado dentro da própria planilha). */
var PLANILHA_ID = '1FPaIbbauu00B0ZWyCQSydQoTuvBKPzfmcREH9f8rGMY';
function planilha() { try { var a = SpreadsheetApp.getActive(); if (a) return a; } catch (e) {} return SpreadsheetApp.openById(PLANILHA_ID); }

var ROTULO_EVENTO = { orcamento: 'Novo orçamento', aprovacao: 'Proposta aprovada', dados: 'Dados recebidos', briefing: 'Briefing recebido',
  comprovante: 'Comprovante enviado', assinatura: 'Procuração assinada', duvida: 'Mensagem do cliente', download: 'Arquivos baixados',
  lembrete: 'Lembrete', arquivo: 'Arquivo recebido' };

/* ===================== Entrada ===================== */

function doGet() { return saida({ ok: true, dados: 'Atendimento API no ar' }); }

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var d = JSON.parse(e.postData.contents || '{}');
    lock.waitLock(20000);
    if (d.eventType === 'FORM_RESPONSE') d = tallyParaBriefing(d);
    var r = rotear(d);
    return saida({ ok: true, dados: r === undefined ? null : r });
  } catch (err) {
    return saida({ ok: false, erro: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function saida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function rotear(d) {
  var a = String(d.acao || '');
  /* Público (sem senha) */
  if (a === 'orcamento') return orcamento(d);
  if (a.indexOf('cliente.') === 0) return acaoCliente(a.slice(8), d);
  /* Painel (com senha) */
  if (a === 'adm.ler') { papel(d.chave); return iaLer(d); }
  if (a === 'adm.pdf') { if (papel(d.chave) !== 'admin') throw new Error('Sem permissão.'); return gerarPdfHtml(achar('projetos', d.id), d); }
  if (a === 'adm.os') { if (papel(d.chave) !== 'admin') throw new Error('Sem permissão.'); return gerarOS(achar('projetos', d.id), d); }
  if (a.indexOf('adm.') === 0) return acaoAdm(a.slice(4), d, papel(d.chave));
  throw new Error('Ação desconhecida.');
}

/* ===================== Configuração ===================== */

function cfg(k, padrao) { var v = PropertiesService.getScriptProperties().getProperty(k); return v == null || v === '' ? padrao : v; }
function papel(chave) {
  chave = String(chave || '');
  if (chave && chave === cfg('ADMIN_KEY')) return 'admin';
  if (chave && chave === cfg('ADV_KEY')) return 'advogada';
  throw new Error('SENHA: senha inválida.');
}

/** Rode uma vez: cria as abas, a pasta no Drive, as senhas e os gatilhos. */
function instalar() {
  var ss = planilha();
  Object.keys(ABAS).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) { sh.appendRow(ABAS[n]); sh.setFrozenRows(1); sh.getRange(1, 1, 1, ABAS[n].length).setFontWeight('bold'); }
  });
  var p = PropertiesService.getScriptProperties();
  if (!cfg('ADMIN_KEY')) p.setProperty('ADMIN_KEY', 'wa-' + Utilities.getUuid().slice(0, 8));
  if (!cfg('ADV_KEY')) p.setProperty('ADV_KEY', 'adv-' + Utilities.getUuid().slice(0, 8));
  if (!cfg('PASTA_RAIZ_ID')) p.setProperty('PASTA_RAIZ_ID', DriveApp.createFolder('Atendimento · Clientes avulsos').getId());
  var padroes = { PIX_CHAVE: '57063967000130', PIX_NOME: 'WILSON AMORIM', PIX_CIDADE: 'SAO JOSE DOS CAMPOS', SILENCIO: '21-7',
    INTERVALO_MIN: '10', SITE: 'https://www.wilsonamorim.com.br', PAINEL: 'https://painel.wilsonamorim.com.br/atendimento/', PRAZO_DIAS: '180' };
  Object.keys(padroes).forEach(function (k) { if (!cfg(k)) p.setProperty(k, padroes[k]); });
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('insistir').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('rotinaDiaria').timeBased().atHour(8).everyDays(1).create();
  var sh1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('Página1'); if (sh1 && ss.getSheets().length > 1 && sh1.getLastRow() === 0) ss.deleteSheet(sh1);
  Logger.log('Pronto. Senha do painel: ' + cfg('ADMIN_KEY') + ' | Senha da advogada: ' + cfg('ADV_KEY'));
}

/* ===================== Planilha ===================== */

var CACHE = {};
function aba(n) { return planilha().getSheetByName(n); }
function ler(n) {
  if (CACHE[n]) return CACHE[n];
  var sh = aba(n), v = sh.getDataRange().getValues(), cab = v.shift() || ABAS[n];
  CACHE[n] = v.filter(function (l) { return l[0] !== ''; }).map(function (l, i) {
    var o = { _linha: i + 2 }; cab.forEach(function (c, j) { o[c] = l[j]; }); return o;
  });
  return CACHE[n];
}
function achar(n, id) { var l = ler(n); for (var i = 0; i < l.length; i++) if (String(l[i].id) === String(id)) return l[i]; return null; }
function gravar(n, o) {
  var cab = ABAS[n], sh = aba(n), linha = cab.map(function (c) { var v = o[c]; return v == null ? '' : (typeof v === 'object' && !(v instanceof Date) ? JSON.stringify(v) : v); });
  var ex = o.id ? achar(n, o.id) : null;
  if (!o.id) o.id = novoId();
  if (ex) { sh.getRange(ex._linha, 1, 1, cab.length).setValues([linha]); Object.keys(o).forEach(function (k) { ex[k] = o[k]; }); }
  else { linha[0] = o.id; sh.appendRow(linha); CACHE[n] = null; }
  return o;
}
function substituir(p, cat) { /* um documento gerado por tipo: apaga as versões anteriores */
  var sh = aba('arquivos'), velhos = ler('arquivos').filter(function (x) { return x.projetoId === p.id && x.categoria === cat; });
  velhos.sort(function (a, b) { return b._linha - a._linha; }).forEach(function (x) { try { if (x.fileId) DriveApp.getFileById(x.fileId).setTrashed(true); } catch (e) {} sh.deleteRow(x._linha); });
  CACHE.arquivos = null;
}
function json(v, padrao) { if (v && typeof v === 'object') return v; try { return v ? JSON.parse(v) : padrao; } catch (e) { return padrao; } }
function novoId() { return Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function agora() { return new Date(); }

/* ===================== Regras de projeto ===================== */

var FLUXO = ['orcamento', 'proposta', 'os', 'pagamento', 'briefing', 'producao', 'apresentacao', 'entrega', 'finalizado'];
var FLUXO_REGISTRO = ['proposta', 'os', 'pagamento', 'viabilidade', 'gru1', 'procuracao', 'protocolo', 'acompanhamento', 'gru2', 'certificado'];

function etapasPara(servicos) { return servicos.length === 1 && servicos[0] === 'registro' ? FLUXO_REGISTRO : FLUXO; }
function proxima(p) { var e = json(p.etapas, FLUXO), i = e.indexOf(p.etapa); return i >= 0 && i < e.length - 1 ? e[i + 1] : p.etapa; }
function ehRegistro(p) { return String(p.servicos).split(',').indexOf('registro') >= 0; }

function evento(projetoId, tipo, resumo) {
  var ev = gravar('eventos', { quando: agora(), projetoId: projetoId, tipo: tipo, resumo: resumo, visto: false, avisos: 0, ultimoAviso: '' });
  var p = achar('projetos', projetoId), c = p ? achar('clientes', p.clienteId) : null;
  telegram('🔔 *' + (ROTULO_EVENTO[tipo] || tipo) + '*\n' + (c ? (c.nome + (c.empresa ? ' · ' + c.empresa : '')) + '\n' : '') + resumo, ev.id);
  ev.avisos = 1; ev.ultimoAviso = agora(); gravar('eventos', ev);
  return ev;
}

function linkCliente(p) { return cfg('SITE', '') + '/atendimento/cliente/?c=' + p.token; }

function pasta(p, sub) {
  var raiz = DriveApp.getFolderById(cfg('PASTA_RAIZ_ID')), f;
  if (p.pastaId) { try { f = DriveApp.getFolderById(p.pastaId); } catch (e) { f = null; } }
  if (!f) {
    var c = achar('clientes', p.clienteId) || {};
    f = raiz.createFolder((c.empresa || c.nome || 'Cliente') + ' — ' + (p.titulo || p.servicos) + ' (' + Utilities.formatDate(agora(), 'America/Sao_Paulo', 'yyyy-MM') + ')');
    p.pastaId = f.getId(); gravar('projetos', p);
  }
  if (!sub) return f;
  var it = f.getFoldersByName(sub);
  return it.hasNext() ? it.next() : f.createFolder(sub);
}

function salvarArquivo(p, origem, categoria, nome, tipo, base64) {
  if (!base64) throw new Error('Arquivo vazio.');
  var bytes = Utilities.base64Decode(String(base64).replace(/^data:[^,]+,/, ''));
  if (bytes.length > 15 * 1024 * 1024) throw new Error('Arquivo maior que 15 MB. Envie um link do arquivo no campo de texto.');
  var sub = { briefing: 'Briefing', comprovante: 'Comprovantes', procuracao: 'Registro', gru: 'Registro', parecer: 'Registro',
    certificado: 'Registro', entrega: 'Entrega', dados: 'Documentos' }[categoria] || 'Outros';
  var f = pasta(p, sub).createFile(Utilities.newBlob(bytes, tipo || 'application/octet-stream', String(nome || 'arquivo').slice(0, 120)));
  return gravar('arquivos', { quando: agora(), projetoId: p.id, origem: origem, categoria: categoria, nome: f.getName(), url: f.getUrl(), fileId: f.getId() });
}

function compartilhar(fileId) {
  try { DriveApp.getFileById(fileId).setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
}

/* ===================== Público: orçamento ===================== */

function orcamento(d) {
  if (d.site) return { token: 'ok' }; /* robô */
  var nome = String(d.nome || '').trim(), zap = String(d.whatsapp || '').replace(/\D/g, '');
  if (!nome || zap.length < 10) throw new Error('Informe nome e WhatsApp com DDD.');
  var servicos = (d.servicos || []).filter(String);
  if (!servicos.length) throw new Error('Escolha pelo menos um serviço.');
  var c = null;
  ler('clientes').forEach(function (x) { if (String(x.whatsapp).replace(/\D/g, '') === zap) c = x; });
  if (!c) c = gravar('clientes', { criado: agora(), nome: nome, empresa: d.empresa || '', whatsapp: zap, email: d.email || '', dados: {} });
  var etapas = etapasPara(servicos);
  var p = gravar('projetos', { token: novoId() + novoId().slice(0, 4), clienteId: c.id, servicos: servicos.join(','), titulo: d.titulo || '',
    etapas: etapas, etapa: etapas[0], status: 'ativo', valor: '', proposta: '', orcamento: { respostas: d.respostas || [], pecas: d.pecas || [] },
    registro: {}, criado: agora(), atualizado: agora() });
  evento(p.id, 'orcamento', servicos.join(', ') + (d.empresa ? ' · ' + d.empresa : ''));
  return { token: p.token, link: linkCliente(p) };
}

/* ===================== Público: link do cliente ===================== */

function porToken(t) {
  var l = ler('projetos');
  for (var i = 0; i < l.length; i++) if (String(l[i].token) === String(t) && l[i].status !== 'excluido') return l[i];
  throw new Error('Link inválido ou expirado. Fale com a gente pelo WhatsApp.');
}

function acaoCliente(a, d) {
  var p = porToken(d.token), c = achar('clientes', p.clienteId), reg = json(p.registro, {});
  if (a === 'ver') return visaoCliente(p, c);

  if (a === 'aprovar') {
    if (p.etapa !== 'proposta') return visaoCliente(p, c);
    var pr = json(p.proposta, {});
    p.aprovadoEm = agora(); p.etapa = proxima(p); p.atualizado = agora(); gravar('projetos', p);
    gerarPagamentos(p, pr);
    evento(p.id, 'aprovacao', 'Proposta aprovada pelo link' + (pr.total ? ' · ' + brl(pr.total) : ''));
    return visaoCliente(p, c);
  }
  if (a === 'dados') {
    var dados = d.dados || {};
    c.dados = Object.assign(json(c.dados, {}), dados);
    if (dados.email) c.email = dados.email;
    gravar('clientes', c);
    if (p.etapa === 'os' || p.etapa === 'titular') { p.etapa = proxima(p); p.atualizado = agora(); gravar('projetos', p); }
    evento(p.id, 'dados', p.etapa === 'gru1' ? 'Dados do titular para a procuração' : 'Dados para a ordem de serviço');
    return visaoCliente(p, c);
  }
  if (a === 'briefing') {
    var r = null;
    ler('respostas').forEach(function (x) { if (x.projetoId === p.id && x.servico === d.servico) r = x; });
    r = gravar('respostas', { id: r && r.id, quando: agora(), projetoId: p.id, servico: d.servico, dados: d.dados || {}, final: !!d.final });
    if (d.final) {
      var faltam = String(p.servicos).split(',').filter(function (s) {
        if (s === 'registro' && !ehSoRegistro(p)) return false;
        return !ler('respostas').some(function (x) { return x.projetoId === p.id && x.servico === s && (x.final === true || x.final === 'TRUE'); });
      });
      if (!faltam.length && p.etapa === 'briefing') { p.etapa = proxima(p); p.atualizado = agora(); gravar('projetos', p); }
      evento(p.id, 'briefing', 'Briefing de ' + d.servico + (faltam.length ? ' (faltam: ' + faltam.join(', ') + ')' : ' · completo'));
    }
    return visaoCliente(p, c);
  }
  if (a === 'arquivo') {
    var cat = d.categoria || 'briefing';
    if (['briefing', 'comprovante', 'procuracao', 'dados'].indexOf(cat) < 0) cat = 'briefing';
    var arq = salvarArquivo(p, 'cliente', cat, d.nome, d.tipo, d.base64);
    if (cat === 'comprovante') {
      var pg = d.pagamentoId ? achar('pagamentos', d.pagamentoId) : null;
      if (pg) { pg.status = 'enviado'; pg.comprovante = arq.url; gravar('pagamentos', pg); }
      evento(p.id, 'comprovante', (pg ? pg.descricao + ' · ' + brl(pg.valor) : 'Comprovante') + ' · ' + arq.url);
    }
    if (cat === 'procuracao') {
      reg.procuracaoAssinada = arq.url; reg.procuracaoEm = agora(); p.registro = reg; gravar('projetos', p);
      evento(p.id, 'assinatura', 'Procuração assinada enviada · ' + arq.url);
    }
    return { url: arq.url, nome: arq.nome };
  }
  if (a === 'download') {
    p.entregaVista = agora(); gravar('projetos', p);
    evento(p.id, 'download', 'Cliente confirmou o download dos arquivos');
    marcarVistosTipo(p.id, 'download');
    return visaoCliente(p, c);
  }
  if (a === 'mensagem') {
    var t = String(d.texto || '').trim(); if (!t) throw new Error('Escreva a mensagem.');
    evento(p.id, 'duvida', t.slice(0, 500));
    return true;
  }
  throw new Error('Ação desconhecida.');
}

function ehSoRegistro(p) { return String(p.servicos) === 'registro'; }

function visaoCliente(p, c) {
  var reg = json(p.registro, {}), etapas = json(p.etapas, FLUXO), i = etapas.indexOf(p.etapa);
  var depois = function (e) { var k = etapas.indexOf(e); return k >= 0 && i >= k; };
  var resp = {};
  ler('respostas').forEach(function (x) { if (x.projetoId === p.id) resp[x.servico] = { dados: json(x.dados, {}), final: x.final === true || x.final === 'TRUE' }; });
  var pags = ler('pagamentos').filter(function (x) { return x.projetoId === p.id; }).map(function (x) {
    return { id: x.id, descricao: x.descricao, valor: Number(x.valor) || 0, vencimento: x.vencimento, status: x.status };
  });
  var arqs = ler('arquivos').filter(function (x) { return x.projetoId === p.id && x.origem !== 'cliente' && ['gru', 'parecer', 'procuracao_modelo', 'certificado', 'proposta', 'os'].indexOf(x.categoria) >= 0; })
    .map(function (x) { return { categoria: x.categoria, nome: x.nome, url: x.url }; });
  var entrega = null;
  if (p.etapa === 'entrega' || p.etapa === 'finalizado' || p.etapa === 'certificado') {
    var ate = p.entregaAte ? new Date(p.entregaAte) : null;
    if (!ate || ate > agora()) {
      entrega = { ate: ate ? ate.toISOString() : null, vista: !!p.entregaVista, arquivos: [] , pasta: '' };
      try {
        var f = pasta(p, 'Entrega'); entrega.pasta = f.getUrl();
        var it = f.getFiles();
        while (it.hasNext()) { var x = it.next(); entrega.arquivos.push({ nome: x.getName(), tamanho: x.getSize(), url: 'https://drive.google.com/uc?export=download&id=' + x.getId(), ver: x.getUrl() }); }
      } catch (e) {}
    } else entrega = { expirado: true };
  }
  return {
    cliente: { nome: c.nome, empresa: c.empresa, dados: json(c.dados, {}), whatsapp: c.whatsapp, email: c.email },
    projeto: { titulo: p.titulo, servicos: String(p.servicos).split(','), etapas: etapas, etapa: p.etapa, status: p.status, aprovadoEm: p.aprovadoEm },
    proposta: depois(etapas.indexOf('proposta') >= 0 ? 'proposta' : 'pagamento') && p.proposta ? json(p.proposta, null) : null,
    respostas: resp, pagamentos: pags, arquivos: arqs, entrega: entrega,
    registro: { classe: reg.classe || '', processo: reg.processo || '', viabilidade: reg.viabilidade || '', procuracaoAssinada: !!reg.procuracaoAssinada, notas: reg.notasCliente || '' },
    pix: { chave: cfg('PIX_CHAVE', ''), nome: cfg('PIX_NOME', ''), cidade: cfg('PIX_CIDADE', '') },
    avisos: avisosAtivos()
  };
}

function gerarPagamentos(p, pr) {
  var total = Number(pr.total) || 0; if (!total) return;
  var ja = ler('pagamentos').some(function (x) { return x.projetoId === p.id; }); if (ja) return;
  var pct = Number(pr.entradaPct); if (isNaN(pct)) pct = 50;
  if (pct >= 100) { gravar('pagamentos', { projetoId: p.id, descricao: 'Pagamento integral', valor: total, vencimento: '', status: 'pendente' }); return; }
  var ent = Math.round(total * pct) / 100;
  gravar('pagamentos', { projetoId: p.id, descricao: 'Entrada ' + pct + '%', valor: ent, vencimento: '', status: 'pendente' });
  if (pct > 0) gravar('pagamentos', { projetoId: p.id, descricao: 'Saldo ' + (100 - pct) + '% (na entrega)', valor: Math.round((total - ent) * 100) / 100, vencimento: '', status: 'pendente' });
}

function avisosAtivos() {
  var hoje = agora();
  return ler('comunicados').filter(function (x) {
    if (!(x.ativo === true || x.ativo === 'TRUE')) return false;
    var i = x.inicio ? new Date(x.inicio) : null, f = x.fim ? new Date(x.fim) : null;
    if (f) f.setHours(23, 59, 59);
    return (!i || i <= hoje) && (!f || f >= hoje);
  }).map(function (x) { return { tipo: x.tipo, titulo: x.titulo, texto: x.texto }; });
}

/* ===================== Painel ===================== */

function acaoAdm(a, d, quem) {
  var adv = quem === 'advogada';
  var permitidasAdv = ['tudo', 'visto', 'registro', 'arquivo', 'etapa'];
  if (adv && permitidasAdv.indexOf(a) < 0) throw new Error('Sem permissão.');

  if (a === 'tudo') {
    var proj = ler('projetos').filter(function (p) { return p.status !== 'excluido' && (!adv || ehRegistro(p)); });
    var ids = {}; proj.forEach(function (p) { ids[p.id] = 1; });
    var limpa = function (l) { return l.map(function (o) { var r = {}; Object.keys(o).forEach(function (k) { if (k !== '_linha') r[k] = o[k]; }); return r; }); };
    return {
      papel: quem,
      projetos: limpa(proj).map(function (p) { ['etapas', 'proposta', 'orcamento', 'registro'].forEach(function (k) { p[k] = json(p[k], null); }); return p; }),
      clientes: limpa(ler('clientes').filter(function (c) { return !adv || proj.some(function (p) { return p.clienteId === c.id; }); })).map(function (c) { c.dados = json(c.dados, {}); return c; }),
      eventos: limpa(ler('eventos').filter(function (e) { return ids[e.projetoId]; })).slice(-400),
      respostas: adv ? limpa(ler('respostas').filter(function (r) { return ids[r.projetoId] && r.servico === 'registro'; })).map(function (r) { r.dados = json(r.dados, {}); return r; })
                     : limpa(ler('respostas')).map(function (r) { r.dados = json(r.dados, {}); return r; }),
      pagamentos: adv ? [] : limpa(ler('pagamentos')),
      arquivos: limpa(ler('arquivos').filter(function (x) { return ids[x.projetoId]; })),
      comunicados: adv ? [] : limpa(ler('comunicados')),
      config: adv ? {} : { site: cfg('SITE'), pix: cfg('PIX_CHAVE'), telegram: !!cfg('TELEGRAM_TOKEN') && !!cfg('TELEGRAM_CHAT'), silencio: cfg('SILENCIO'), intervalo: cfg('INTERVALO_MIN'), prazo: cfg('PRAZO_DIAS'), ia: !!cfg('GEMINI_KEY') },
      agora: agora()
    };
  }
  if (a === 'visto') {
    (d.ids || [d.id]).forEach(function (id) { var e = achar('eventos', id); if (e) { e.visto = true; gravar('eventos', e); } });
    return true;
  }
  if (a === 'criar') {
    var cl = d.clienteId ? achar('clientes', d.clienteId) : gravar('clientes', { criado: agora(), nome: d.nome, empresa: d.empresa || '', whatsapp: String(d.whatsapp || '').replace(/\D/g, ''), email: d.email || '', dados: {} });
    var servs = (d.servicos || []).filter(String), et = etapasPara(servs);
    var np = gravar('projetos', { token: novoId() + novoId().slice(0, 4), clienteId: cl.id, servicos: servs.join(','), titulo: d.titulo || '', etapas: et,
      etapa: d.etapa || et[0], status: 'ativo', valor: d.valor || '', proposta: '', orcamento: {}, registro: {}, criado: agora(), atualizado: agora() });
    return { id: np.id, token: np.token, link: linkCliente(np) };
  }
  var p = d.id ? achar('projetos', d.id) : null;
  if (a === 'salvar') {
    if (!p) throw new Error('Projeto não encontrado.');
    ['titulo', 'valor', 'status', 'proposta', 'servicos', 'etapas'].forEach(function (k) { if (d[k] !== undefined) p[k] = d[k]; });
    if (d.proposta && d.proposta.total) p.valor = d.proposta.total;
    p.atualizado = agora(); gravar('projetos', p);
    return true;
  }
  if (a === 'etapa') {
    if (!p) throw new Error('Projeto não encontrado.');
    if (adv && !ehRegistro(p)) throw new Error('Sem permissão.');
    p.etapa = d.etapa; p.atualizado = agora();
    if (d.etapa === 'entrega' && !p.entregaAte) {
      var dias = Number(cfg('PRAZO_DIAS', 180)), ate = agora(); ate.setDate(ate.getDate() + dias);
      p.entregaAte = ate; p.lembrete30 = '';
      var fe = pasta(p, 'Entrega'); fe.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }
    if (d.etapa === 'finalizado' || d.etapa === 'certificado') p.status = d.etapa === 'finalizado' ? 'finalizado' : p.status;
    gravar('projetos', p);
    return { link: linkCliente(p), entregaAte: p.entregaAte };
  }
  if (a === 'pagamento') {
    var pg = d.pagamento || {};
    if (pg.remover) { var x = achar('pagamentos', pg.id); if (x) { aba('pagamentos').deleteRow(x._linha); CACHE.pagamentos = null; } return true; }
    if (pg.status === 'confirmado' && !pg.pagoEm) pg.pagoEm = agora();
    var salvo = gravar('pagamentos', Object.assign(achar('pagamentos', pg.id) || {}, pg));
    if (pg.status === 'confirmado') {
      var pp = achar('projetos', salvo.projetoId);
      if (pp && pp.etapa === 'pagamento' && /entrada|integral/i.test(salvo.descricao)) { pp.etapa = proxima(pp); pp.atualizado = agora(); gravar('projetos', pp); }
      marcarVistosTipo(salvo.projetoId, 'comprovante');
    }
    return true;
  }
  if (a === 'registro') {
    if (!p) throw new Error('Projeto não encontrado.');
    p.registro = Object.assign(json(p.registro, {}), d.campos || {}); p.atualizado = agora(); gravar('projetos', p);
    return true;
  }
  if (a === 'arquivo') {
    if (!p) throw new Error('Projeto não encontrado.');
    var cat = d.categoria || 'outros';
    var arq = salvarArquivo(p, adv ? 'advogada' : 'wilson', cat, d.nome, d.tipo, d.base64);
    if (['gru', 'parecer', 'certificado', 'procuracao_modelo', 'proposta', 'entrega'].indexOf(cat) >= 0) compartilhar(arq.fileId);
    if (adv) evento(p.id, 'arquivo', 'A advogada anexou: ' + arq.nome);
    return arq;
  }
  if (a === 'procuracao') {
    if (!p) throw new Error('Projeto não encontrado.');
    return gerarProcuracao(p);
  }
  if (a === 'cliente') {
    var cc = achar('clientes', d.clienteId); if (!cc) throw new Error('Cliente não encontrado.');
    ['nome', 'empresa', 'whatsapp', 'email', 'obs'].forEach(function (k) { if (d[k] !== undefined) cc[k] = d[k]; });
    if (d.dados) cc.dados = Object.assign(json(cc.dados, {}), d.dados);
    gravar('clientes', cc); return true;
  }
  if (a === 'comunicado') {
    var cm = d.comunicado || {};
    if (cm.remover) { var y = achar('comunicados', cm.id); if (y) { aba('comunicados').deleteRow(y._linha); CACHE.comunicados = null; } return true; }
    if (!cm.criado) cm.criado = agora();
    return gravar('comunicados', Object.assign(achar('comunicados', cm.id) || {}, cm));
  }
  if (a === 'excluir') { if (!p) throw new Error('Projeto não encontrado.'); p.status = 'excluido'; gravar('projetos', p); return true; }
  if (a === 'config') {
    var permit = ['TELEGRAM_TOKEN', 'TELEGRAM_CHAT', 'PIX_CHAVE', 'PIX_NOME', 'PIX_CIDADE', 'SILENCIO', 'INTERVALO_MIN', 'PROC_TEMPLATE_ID', 'PRAZO_DIAS', 'SITE', 'GEMINI_KEY'];
    var props = PropertiesService.getScriptProperties();
    Object.keys(d.valores || {}).forEach(function (k) { if (permit.indexOf(k) >= 0) props.setProperty(k, String(d.valores[k])); });
    return true;
  }
  if (a === 'telegramTeste') {
    if (!cfg('TELEGRAM_CHAT')) descobrirChat();
    telegram('✅ Avisos do *Atendimento* ligados. A cada novo pedido você recebe uma mensagem aqui, e ela se repete até você marcar como visto.', null);
    return { chat: cfg('TELEGRAM_CHAT', '') };
  }
  throw new Error('Ação desconhecida.');
}

function marcarVistosTipo(projetoId, tipo) {
  ler('eventos').forEach(function (e) { if (e.projetoId === projetoId && e.tipo === tipo && !(e.visto === true || e.visto === 'TRUE')) { e.visto = true; gravar('eventos', e); } });
}

/* ===================== Procuração (modelo da advogada) ===================== */
function gerarProcuracao(p) {
  substituir(p, 'procuracao_modelo');
  var c = achar('clientes', p.clienteId), t = json(c.dados, {}), reg = json(p.registro, {});
  var resp = null; ler('respostas').forEach(function (x) { if (x.projetoId === p.id && x.servico === 'registro') resp = json(x.dados, {}); });
  function v(x) { x = String(x || '').trim(); return x ? x.replace(/&/g, '&amp;').replace(/</g, '&lt;') : '______________________'; }
  var marca = (resp && resp.marca) || t.marca || reg.marca || '';
  var data = 'Lagoa Santa, ' + Utilities.formatDate(agora(), 'America/Sao_Paulo', "dd 'de' MMMM 'de' yyyy").replace(/January|February|March|April|May|June|July|August|September|October|November|December/, function (m) { return {January:'janeiro',February:'fevereiro',March:'março',April:'abril',May:'maio',June:'junho',July:'julho',August:'agosto',September:'setembro',October:'outubro',November:'novembro',December:'dezembro'}[m]; });
  var html = '<html><head><meta charset="utf-8"><style>@page{size:A4;margin:28mm 24mm}body{font-family:Arial,Helvetica,sans-serif;font-size:11.5pt;line-height:1.6;color:#111}h1{font-size:13pt;text-align:center;margin:0 0 26px;letter-spacing:.5px}p{text-align:justify;margin:0 0 16px}.topo{font-size:9pt;letter-spacing:2px;text-align:center;color:#555;margin-bottom:22px}.ass{margin-top:70px;text-align:center}.linha{border-top:1px solid #111;width:300px;margin:0 auto 6px}</style></head><body>' +
    '<div class="topo">ESCRITÓRIO DE ADVOCACIA</div><h1>PROCURAÇÃO PARA O REGISTRO DE MARCA</h1>' +
    '<p><b>OUTORGANTE –</b> ' + v(t.razao || c.empresa) + ', inscrita no CPF/CNPJ sob o nº ' + v(t.cnpj || t.doc) + ', com endereço em ' + v(t.endereco) + ', neste ato representada por ' + v(t.proprietario || t.responsavel || c.nome) + ', ' + v(t.estado_civil) + ', inscrito(a) no CPF sob o nº ' + v(t.cpf || t.cpf_resp) + ', e-mail ' + v(t.email || c.email) + ', telefone ' + v(t.telefone || c.whatsapp) + '.</p>' +
    '<p><b>OUTORGADA:</b> EDVÂNIA PRAÇA FERREIRA LOPES, Brasileira, Advogada, Inscrita na OAB/RJ sob o Nº 144036, Com Escritório na Rua: Carlos Dias Ribeiro, Nº 450, Bairro Várzea, CEP: 33.233-070, Lagoa Santa/MG - Onde receberão as Intimações, Notificações e outros expedientes Judiciais ou extrajudiciais.</p>' +
    '<p><b>PODERES:</b> REPRESENTAR A OUTORGANTE <b>NO PEDIDO DE REGISTRO DA MARCA - ' + v(marca) + '</b> no INPI e defender seus interesses perante A AUTARQUIA, inclusive no cumprimento de exigências. Podendo propor ações que julgar necessárias, apresentar defesas e recursos, impetrar medidas preventivas ou assecuratórias, podendo substabelecer com ou sem reservas de iguais poderes e, ainda, usar de todos os meios admitidos em direito, para o bom e fiel cumprimento do presente mandato.</p>' +
    '<p>' + data + '</p><div class="ass"><div class="linha"></div>' + v(t.proprietario || t.responsavel || c.nome) + '<br><b>OUTORGANTE</b></div></body></html>';
  var nome = 'Procuração — ' + String(t.razao || c.empresa || c.nome) + '.pdf';
  var pdf = pasta(p, 'Registro').createFile(Utilities.newBlob(html, 'text/html', 'p.html').getAs('application/pdf')).setName(nome);
  compartilhar(pdf.getId());
  return gravar('arquivos', { quando: agora(), projetoId: p.id, origem: 'wilson', categoria: 'procuracao_modelo', nome: nome, url: pdf.getUrl(), fileId: pdf.getId() });
}

/* ===================== PDF a partir de HTML montado no painel (dossiê) ===================== */
function gerarPdfHtml(p, d) {
  if (!p) throw new Error('Projeto não encontrado.');
  if (d.categoria === 'dossie') substituir(p, 'dossie');
  var html = String(d.html || '');
  if (html.indexOf('{{LOGO}}') >= 0) {
    var lg = ler('arquivos').filter(function (x) { return x.projetoId === p.id && x.categoria === 'logo' && x.fileId; }).pop(), src = '';
    if (lg) { try { var b = DriveApp.getFileById(lg.fileId).getBlob(); if (/^image\//.test(b.getContentType())) src = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); } catch (e) {} }
    html = html.split('{{LOGO}}').join(src ? '<img src="' + src + '" style="max-width:260px;max-height:140px">' : '<span style="color:#999">Logo não anexado</span>');
  }
  var nome = String(d.nome || 'Documento') + '.pdf', cat = String(d.categoria || 'outros');
  var pdf = pasta(p, 'Documentos').createFile(Utilities.newBlob(html, 'text/html', 'doc.html').getAs('application/pdf')).setName(nome);
  return gravar('arquivos', { quando: agora(), projetoId: p.id, origem: 'wilson', categoria: cat, nome: nome, url: pdf.getUrl(), fileId: pdf.getId() });
}

/* ===================== Ordem de serviço (PDF) ===================== */
function gerarOS(p, d) {
  if (!p) throw new Error('Projeto não encontrado.');
  substituir(p, 'os');
  var c = achar('clientes', p.clienteId), t = json(c.dados, {}), pr = json(p.proposta, {}), reg = json(p.registro, {});
  function v(x) { x = String(x == null ? '' : x).trim(); return x ? x.replace(/&/g, '&amp;').replace(/</g, '&lt;') : '<span style="color:#999">—</span>'; }
  var hoje = agora(), num = 'OS ' + Utilities.formatDate(hoje, 'America/Sao_Paulo', 'yyyy') + '-' + String(p.id).slice(0, 5).toUpperCase();
  var data = Utilities.formatDate(hoje, 'America/Sao_Paulo', 'dd/MM/yyyy');
  var ehReg = String(p.servicos || '').indexOf('registro') >= 0;
  var itens = (pr.itens || []).filter(function (i) { return i && (i.desc || i.valor); });
  if (!itens.length) itens = [{ desc: d.servicoTxt || 'Serviço', valor: pr.total || p.valor || '' }];
  var total = Number(pr.total || p.valor) || itens.reduce(function (a, i) { return a + (Number(i.valor) || 0); }, 0);
  var pct = Number(pr.entradaPct); if (isNaN(pct)) pct = ehReg ? 100 : 50;
  var pag = pct >= 100 ? 'Pagamento integral via PIX' : 'Entrada de ' + pct + '% (' + brl(total * pct / 100) + ') via PIX e saldo de ' + (100 - pct) + '% (' + brl(total - total * pct / 100) + ') na entrega';
  var linha = function (a, b) { return '<tr><td class="k">' + a + '</td><td>' + b + '</td></tr>'; };
  var cond = [];
  if (ehReg) {
    cond.push('O serviço compreende a pesquisa de viabilidade, o preparo e o protocolo do pedido de registro da marca no INPI e o acompanhamento do processo até a decisão final, conduzidos pela advogada parceira Dra. Edvânia Praça Ferreira Lopes (OAB/RJ 144036).');
    cond.push('As taxas oficiais do INPI (GRU) não estão incluídas neste valor e são pagas pelo contratante diretamente ao INPI, no início do pedido e na concessão do registro.');
    cond.push('A concessão do registro é decisão exclusiva do INPI. O contratante será informado de cada etapa pelo seu link de acompanhamento.');
    cond.push('Atenção a golpes: cobranças de taxas por boleto, e-mail ou carta que não venham pelo seu link de acompanhamento não são enviadas por nós.');
  }
  if (pr.prazo) cond.push('Prazo: ' + v(pr.prazo) + '.');
  if (pr.condicoes) String(pr.condicoes).split(/\n+/).forEach(function (l) { if (l.trim()) cond.push(v(l)); });
  cond.push('Esta ordem de serviço é aceita pelo contratante com a aprovação da proposta e o pagamento.');
  var html = '<html><head><meta charset="utf-8"><style>@page{size:A4;margin:20mm 18mm}body{font-family:Arial,Helvetica,sans-serif;font-size:10.5pt;color:#111;line-height:1.5}' +
    '.top{width:100%;border-bottom:2px solid #111;margin-bottom:18px}.top td{border:none;padding:0 0 10px;vertical-align:bottom}.marca{font-weight:bold;font-size:13pt}.marca small{display:block;font-weight:normal;color:#555;font-size:9pt}' +
    'h1{font-size:16pt;margin:0}.num{text-align:right;font-size:9.5pt;color:#555}h2{font-size:9pt;letter-spacing:1.5px;color:#E2551F;margin:20px 0 6px;text-transform:uppercase}' +
    'table{width:100%;border-collapse:collapse}td{padding:6px 8px;border-bottom:1px solid #e3e3e3;vertical-align:top}td.k{width:34%;color:#555}.it td{border-bottom:1px solid #e3e3e3}.it td.vl{text-align:right;white-space:nowrap}' +
    '.tot td{font-weight:bold;border-top:2px solid #111;border-bottom:none}ol{margin:4px 0 0 18px;padding:0}li{margin:0 0 6px}.rod{margin-top:28px;font-size:8.5pt;color:#777;border-top:1px solid #e3e3e3;padding-top:8px}</style></head><body>' +
    '<table class="top"><tr><td class="marca">Wilson Amorim<small>Comunicação Estratégica</small></td><td class="num"><h1>Ordem de Serviço</h1>' + num + ' · ' + data + '</td></tr></table>' +
    '<h2>Contratante</h2><table>' + linha('Razão social / nome', v(t.razao || c.empresa || c.nome)) + linha('CNPJ / CPF', v(t.cnpj || t.doc)) + linha('Endereço', v(t.endereco)) +
    linha('Responsável', v(t.responsavel || t.proprietario || c.nome)) + linha('CPF do responsável', v(t.cpf_resp || t.cpf)) + linha('E-mail', v(t.email || c.email)) + linha('WhatsApp', v(t.whatsapp || t.telefone || c.whatsapp)) + '</table>' +
    '<h2>Serviço contratado</h2><table>' + linha('Serviço', v(d.servicoTxt)) + (ehReg ? linha('Marca', v(reg.marca || t.marca)) + linha('Classe(s) no INPI', v(reg.classe)) : '') + (p.titulo ? linha('Projeto', v(p.titulo)) : '') + '</table>' +
    '<h2>Investimento</h2><table class="it">' + itens.map(function (i) { return '<tr><td>' + v(i.desc) + '</td><td class="vl">' + (i.valor ? brl(i.valor) : '') + '</td></tr>'; }).join('') +
    '<tr class="tot"><td>Total</td><td class="vl">' + brl(total) + '</td></tr></table><p style="margin:8px 0 0">' + pag + '.</p>' +
    '<h2>Condições</h2><ol>' + cond.map(function (x) { return '<li>' + x + '</li>'; }).join('') + '</ol>' +
    '<div class="rod">Wilson Amorim | Comunicação Estratégica · WhatsApp (12) 99660-2626 · wilsonamorim.com.br · @wilsonamorimbr</div></body></html>';
  var nome = 'Ordem de Serviço — ' + String(t.razao || c.empresa || c.nome) + '.pdf';
  var pdf = pasta(p, 'Documentos').createFile(Utilities.newBlob(html, 'text/html', 'os.html').getAs('application/pdf')).setName(nome);
  compartilhar(pdf.getId());
  return gravar('arquivos', { quando: agora(), projetoId: p.id, origem: 'wilson', categoria: 'os', nome: nome, url: pdf.getUrl(), fileId: pdf.getId() });
}

/* ===================== IA: ler print ou texto e preencher o cadastro (Gemini, plano grátis) ===================== */
function iaLer(d) {
  var key = cfg('GEMINI_KEY'); if (!key) throw new Error('Ligue a leitura por IA em Configurações (chave grátis do Google).');
  var campos = (d.campos || []).map(function (q) { return '- ' + q.id + ': ' + q.t; }).join('\n');
  var prompt = 'Você lê documentos brasileiros (cartão CNPJ, RG, CNH, comprovante de endereço, contrato social, conversa de WhatsApp, e-mail, assinatura) e extrai dados para um cadastro.\n' +
    'Preencha SOMENTE os campos abaixo, com o que estiver claramente no conteúdo. Não invente. Campo sem informação: "".\n' +
    'Regras: CNPJ no formato 00.000.000/0000-00; CPF 000.000.000-00; telefone com DDD; endereço completo numa linha (logradouro, número, complemento, bairro, cidade/UF, CEP); ' +
    'nomes com maiúsculas e minúsculas normais (não tudo em caixa alta), exceto siglas; razão social como no documento. "nome" e "responsavel"/"proprietario" são a pessoa; "empresa" é o nome fantasia ou, sem ele, a razão social.\n' +
    'Campos:\n' + campos + '\nResponda apenas um objeto JSON com essas chaves.';
  var partes = [{ text: prompt }];
  if (d.imagem) partes.push({ inline_data: { mime_type: d.mime || 'image/jpeg', data: d.imagem } });
  if (d.texto) partes.push({ text: 'Conteúdo:\n' + String(d.texto).slice(0, 20000) });
  var corpo = { contents: [{ role: 'user', parts: partes }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  var modelos = [cfg('GEMINI_MODELO', 'gemini-flash-latest'), 'gemini-2.5-flash', 'gemini-2.0-flash'], ultimo = '';
  for (var i = 0; i < modelos.length; i++) {
    var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + modelos[i] + ':generateContent?key=' + encodeURIComponent(key),
      { method: 'post', contentType: 'application/json', payload: JSON.stringify(corpo), muteHttpExceptions: true });
    var cod = r.getResponseCode(), j = {}; try { j = JSON.parse(r.getContentText()); } catch (e) {}
    if (cod === 200) {
      var t = (((j.candidates || [])[0] || {}).content || {}).parts || [];
      t = t.map(function (p) { return p.text || ''; }).join('').replace(/^```(json)?|```$/g, '').trim();
      var o = {}; try { o = JSON.parse(t); } catch (e) { throw new Error('A IA não conseguiu ler. Tente um print mais nítido.'); }
      var out = {}; Object.keys(o).forEach(function (k) { if (o[k] != null && String(o[k]).trim()) out[k] = String(o[k]).trim(); });
      return out;
    }
    ultimo = (j.error && j.error.message) || ('erro ' + cod);
    if (cod !== 404 && cod !== 400) break;
  }
  if (/API key not valid|API_KEY_INVALID/i.test(ultimo)) throw new Error('A chave da IA não é válida. Confira em Configurações.');
  if (/quota|RESOURCE_EXHAUSTED/i.test(ultimo)) throw new Error('Limite grátis da IA atingido por agora. Tente de novo em alguns minutos.');
  throw new Error('IA indisponível: ' + ultimo);
}

/* ===================== Telegram: avisos insistentes ===================== */

function telegram(texto, eventoId) {
  var tk = cfg('TELEGRAM_TOKEN'), chat = cfg('TELEGRAM_CHAT');
  if (!tk || !chat) return;
  var corpo = { chat_id: chat, text: texto, parse_mode: 'Markdown', disable_web_page_preview: true };
  var botoes = [[{ text: 'Abrir painel', url: cfg('PAINEL', 'https://painel.wilsonamorim.com.br/atendimento/') }]];
  if (eventoId) botoes[0].unshift({ text: '✓ Visto', callback_data: 'v:' + eventoId });
  corpo.reply_markup = { inline_keyboard: botoes };
  try {
    var url = 'https://api.telegram.org/bot' + tk + '/sendMessage';
    var r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(corpo), muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) { delete corpo.parse_mode; corpo.text = texto.replace(/[*_\x60]/g, ''); UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify(corpo), muteHttpExceptions: true }); }
  } catch (e) {}
}

function descobrirChat() {
  var tk = cfg('TELEGRAM_TOKEN'); if (!tk) throw new Error('Informe o token do robô do Telegram.');
  var r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + tk + '/getUpdates', { muteHttpExceptions: true }).getContentText());
  var ult = (r.result || []).filter(function (u) { return u.message; }).pop();
  if (!ult) throw new Error('Abra o robô no Telegram, envie "oi" para ele e tente de novo.');
  PropertiesService.getScriptProperties().setProperty('TELEGRAM_CHAT', String(ult.message.chat.id));
}

function emSilencio() {
  var s = String(cfg('SILENCIO', '21-7')).split('-'), h = Number(Utilities.formatDate(agora(), 'America/Sao_Paulo', 'H'));
  var a = Number(s[0]), b = Number(s[1]); if (isNaN(a) || isNaN(b)) return false;
  return a > b ? (h >= a || h < b) : (h >= a && h < b);
}

/** Gatilho a cada 10 min: lê os "Visto" do Telegram e repete os avisos pendentes. */
function insistir() {
  var tk = cfg('TELEGRAM_TOKEN'); if (!tk) return;
  var lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try {
    var props = PropertiesService.getScriptProperties(), off = Number(props.getProperty('TG_OFFSET') || 0);
    var r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + tk + '/getUpdates?offset=' + (off + 1), { muteHttpExceptions: true }).getContentText());
    (r.result || []).forEach(function (u) {
      off = Math.max(off, u.update_id);
      var cb = u.callback_query;
      if (cb && /^v:/.test(cb.data)) {
        var e = achar('eventos', cb.data.slice(2)); if (e) { e.visto = true; gravar('eventos', e); }
        UrlFetchApp.fetch('https://api.telegram.org/bot' + tk + '/answerCallbackQuery', { method: 'post', payload: { callback_query_id: cb.id, text: 'Marcado como visto' }, muteHttpExceptions: true });
      }
      if (u.message && /^\/vistos?/i.test(u.message.text || '')) ler('eventos').forEach(function (e) { if (!(e.visto === true || e.visto === 'TRUE')) { e.visto = true; gravar('eventos', e); } });
    });
    props.setProperty('TG_OFFSET', String(off));
    if (emSilencio()) return;
    var min = Number(cfg('INTERVALO_MIN', 10)) * 60000, t = agora().getTime();
    ler('eventos').forEach(function (e) {
      if (e.visto === true || e.visto === 'TRUE' || ['download', 'lembrete'].indexOf(e.tipo) >= 0) return;
      var ult = e.ultimoAviso ? new Date(e.ultimoAviso).getTime() : 0;
      if (t - ult < min - 30000) return;
      var p = achar('projetos', e.projetoId), c = p ? achar('clientes', p.clienteId) : null;
      var espera = Math.round((t - new Date(e.quando).getTime()) / 60000);
      telegram('⏰ *Ainda esperando resposta* (' + (espera < 60 ? espera + ' min' : Math.round(espera / 60) + ' h') + ')\n' + (ROTULO_EVENTO[e.tipo] || e.tipo) + (c ? ' · ' + c.nome : '') + '\n' + e.resumo, e.id);
      e.avisos = Number(e.avisos || 0) + 1; e.ultimoAviso = agora(); gravar('eventos', e);
    });
  } finally { lock.releaseLock(); }
}

/** Gatilho diário: lembrete 30 dias antes de os arquivos saírem do ar e encerramento do link de entrega. */
function rotinaDiaria() {
  var hoje = agora();
  ler('projetos').forEach(function (p) {
    if (!p.entregaAte || p.status === 'excluido') return;
    var ate = new Date(p.entregaAte), dias = Math.ceil((ate - hoje) / 86400000);
    if (dias <= 30 && dias > 0 && !p.lembrete30) {
      p.lembrete30 = hoje; gravar('projetos', p);
      gravar('eventos', { quando: hoje, projetoId: p.id, tipo: 'lembrete', resumo: 'Arquivos saem do ar em ' + dias + ' dias (' + Utilities.formatDate(ate, 'America/Sao_Paulo', 'dd/MM') + '). Envie o lembrete.', visto: false, avisos: 0 });
    }
    if (dias <= 0 && p.status !== 'arquivado') {
      try { pasta(p, 'Entrega').setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) {}
      p.status = 'arquivado'; gravar('projetos', p);
    }
  });
}

function brl(v) { return 'R$ ' + (Number(v) || 0).toFixed(2).replace('.', ',').replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }

/* ---------- Tally: a resposta do briefing chega aqui e entra no projeto do cliente ---------- */
var TALLY_FORMS = { vXNG0g: 'naming' };
var TALLY_MAPA = { naming: {
  'Setor de atuação': 'setor', 'O que a empresa vai oferecer?': 'oque', 'Para quem?': 'publico', 'Canal de venda': 'canal', 'Onde a empresa vai atuar?': 'alcance',
  'Quais são os diferenciais da empresa?': 'diferenciais', 'Quem são os principais concorrentes?': 'concorrentes', 'Quais estilos de nome agradam mais a você?': 'estilos',
  'Como a marca deve soar?': 'soar', 'Idioma do nome': 'idioma', 'Há nomes de empresas que você admira?': 'gosta', 'O que você não quer no nome?': 'nao_quer',
  'Gostaria de um nome ligado à família ou à tradição?': 'familia', 'Se sim ou talvez, quais referências?': 'familia_refs', 'Já pensou em algum nome?': 'ja_pensou',
  'O que a sua empresa pode oferecer ao mundo?': 'proposito', 'Observações adicionais': 'obs' } };
function tallyParaBriefing(d) {
  var dt = d.data || {}, oc = {}, bruto = {}, dados = {};
  (dt.fields || []).forEach(function (f) {
    var v = f.value, rot = String(f.label || '').trim();
    if (f.type === 'HIDDEN_FIELDS') { oc[rot] = v; return; }
    if (typeof v === 'boolean' || v === null || v === undefined || v === '') return;
    if (Array.isArray(v) && f.options) v = v.map(function (id) { var o = f.options.filter(function (x) { return x.id === id; })[0]; return o ? o.text : id; });
    if (Array.isArray(v) && f.type !== 'CHECKBOXES' && f.type !== 'MULTI_SELECT') v = v.join(', ');
    bruto[rot] = v;
  });
  var servico = oc.s || TALLY_FORMS[dt.formId] || 'naming', mapa = TALLY_MAPA[servico] || {};
  Object.keys(bruto).forEach(function (k) { dados[mapa[k] || ('x_' + k)] = bruto[k]; });
  var token = oc.c || '';
  if (!token) {
    var fone = String(bruto['Seu WhatsApp'] || '').replace(/\D/g, '').slice(-8);
    if (fone.length === 8) ler('clientes').forEach(function (c) {
      if (String(c.whatsapp || '').replace(/\D/g, '').slice(-8) !== fone) return;
      ler('projetos').forEach(function (p) { if (p.clienteId === c.id && p.status === 'ativo' && String(p.servicos).split(',').indexOf(servico) >= 0) token = p.token; });
    });
  }
  if (!token) throw new Error('Resposta do Tally sem cliente identificado.');
  return { acao: 'cliente.briefing', token: token, servico: servico, dados: dados, final: true };
}
