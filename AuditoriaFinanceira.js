/** A assinatura cobre os dados do contrato e de todas as unidades, sem incluir datas de controle. */
function assinaturaDadosContratoFinanceiro_(linhaContratoOriginal, linhasItensOriginais) {
  const linhaContrato = linhaContratoOriginal.slice();
  // Status e colunas de auditoria operacional mudam no fluxo normal, sem alterar o valor contratado.
  linhaContrato[7] = '';
  linhaContrato[10] = '';
  linhaContrato[11] = '';
  linhaContrato[12] = '';
  const linhasItens = linhasItensOriginais.slice().sort((a, b) => String(a[0]).localeCompare(String(b[0])));
  const conteudo = JSON.stringify({ contrato: linhaContrato, itens: linhasItens });
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, conteudo));
}

function assinaturaContratoFinanceiro_(id) {
  const abas = abasContratos_();
  const contrato = lerContratos_(abas.contratos).find(c => c.id === id);
  if (!contrato) throw new Error('Contrato não encontrado para conferência financeira.');
  const linhaContrato = abas.contratos.getRange(contrato.linha, 1, 1, CAB_CONTRATOS.length).getValues()[0];
  const linhasItens = abas.itens.getLastRow() < 2 ? [] :
    abas.itens.getRange(2, 1, abas.itens.getLastRow() - 1, CAB_ITENS.length).getValues()
      .filter(linha => String(linha[1]) === id);
  return assinaturaDadosContratoFinanceiro_(linhaContrato, linhasItens);
}

function linhaInicialAuditoriaContrato_(contrato, finalizadoEm, agora, assinatura) {
  const dataReferencia = finalizadoEm || contrato.finalizado || contrato.criado || agora;
  const iso = Utilities.formatDate(dataReferencia, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const encerramento = finalizadoEm || contrato.finalizado || '';
  const competencia = contrato.inicio || iso;
  const vencimento = contrato.fim || competencia;
  return ['AUD-' + contrato.id, contrato.id, proteger_(contrato.cliente), contrato.total, contrato.total,
    encerramento, validarDataFinanceira_(competencia), validarDataFinanceira_(vencimento), '', '',
    'PENDENTE', 'Revisar valor e datas antes de enviar ao balanço.', agora, agora, '', '', '', assinatura];
}

function colocarLancamentoEmAuditoria_(lancamentos, contratoId, linhaConhecida) {
  const linha = linhaConhecida || (() => {
    if (!lancamentos || lancamentos.getLastRow() < 2) return 0;
    const linhas = lancamentos.getRange(2, 1, lancamentos.getLastRow() - 1, CAB_LANCAMENTOS_FINANCEIROS.length).getValues();
    const ix = linhas.findIndex(v => String(v[0]) === 'FIN-' + contratoId &&
      String(v[1]) === 'CONTRATO' && String(v[2]) === contratoId);
    return ix < 0 ? 0 : ix + 2;
  })();
  if (!linha) return false;
  lancamentos.getRange(linha, 10).setValue('');
  lancamentos.getRange(linha, 11).setValue('EM_AUDITORIA');
  lancamentos.getRange(linha, 15).setValue(new Date());
  return true;
}

/** Registra contrato ativo/finalizado e reabre sua conferência quando seus dados mudam. */
function registrarContratoNaAuditoriaFinanceira_(id, finalizadoEm) {
  const abas = abasContratos_();
  const contrato = lerContratos_(abas.contratos).find(c => c.id === id);
  if (!contrato || !['ATIVO', 'FINALIZADO'].includes(contrato.status))
    throw new Error('Contrato ativo ou finalizado não encontrado para auditoria.');
  const { auditoria, lancamentos } = abasFinanceiro_();
  const assinatura = assinaturaContratoFinanceiro_(id);
  const audit = lerAuditoriasFinanceiras_().find(a => a.contratoId === id);
  return registrarDadosContratoNaAuditoria_(contrato, audit, assinatura, finalizadoEm, auditoria, lancamentos);
}

function registrarDadosContratoNaAuditoria_(contrato, audit, assinatura, finalizadoEm, auditoria, lancamentos, linhaLancamento) {
  const agora = new Date();
  if (!audit) {
    auditoria.getRange(auditoria.getLastRow() + 1, 1, 1, CAB_AUDITORIA_FINANCEIRA.length)
      .setValues([linhaInicialAuditoriaContrato_(contrato, finalizadoEm, agora, assinatura)]);
    return true;
  }

  if (audit.assinatura && audit.assinatura !== assinatura) {
    // Retira o lançamento anterior dos totais até a nova aprovação.
    colocarLancamentoEmAuditoria_(lancamentos, contrato.id, linhaLancamento);
    const novaLinha = linhaInicialAuditoriaContrato_(contrato, finalizadoEm, agora, assinatura);
    novaLinha[0] = audit.id;
    novaLinha[12] = audit.criado || agora;
    novaLinha[16] = audit.lancamentoId || 'FIN-' + contrato.id;
    auditoria.getRange(audit.linha, 1, 1, CAB_AUDITORIA_FINANCEIRA.length).setValues([novaLinha]);
    return true;
  }

  // Na primeira execução após a migração, registra a assinatura atual sem reabrir aprovações antigas.
  if (!audit.assinatura) auditoria.getRange(audit.linha, 18).setValue(assinatura);
  if ((finalizadoEm || contrato.finalizado) && !audit.encerramento)
    auditoria.getRange(audit.linha, 6).setValue(finalizadoEm || contrato.finalizado);
  return false;
}

/** Mantém na fila todos os contratos existentes e detecta alterações feitas diretamente na planilha. */
function sincronizarContratosFinalizadosFinanceiro_() {
  const abas = abasContratos_(), { contratos } = abas;
  const rastreados = lerContratos_(contratos).filter(c => ['ATIVO', 'FINALIZADO'].includes(c.status));
  const dadosContratos = contratos.getLastRow() > 1 ?
    contratos.getRange(2, 1, contratos.getLastRow() - 1, CAB_CONTRATOS.length).getValues() : [];
  const { auditoria, lancamentos } = abasFinanceiro_();
  const audits = new Map(lerAuditoriasFinanceiras_().map(a => [a.contratoId, a]));
  const porLancamento = new Map();
  if (lancamentos.getLastRow() > 1)
    lancamentos.getRange(2, 1, lancamentos.getLastRow() - 1, CAB_LANCAMENTOS_FINANCEIROS.length).getValues()
      .forEach((v, i) => { if (v[0]) porLancamento.set(String(v[0]), { linha: i + 2, origem: String(v[1]), origemId: String(v[2]) }); });
  const itensPorContrato = new Map();
  if (abas.itens.getLastRow() > 1)
    abas.itens.getRange(2, 1, abas.itens.getLastRow() - 1, CAB_ITENS.length).getValues()
      .forEach(v => { const id = String(v[1]); if (!itensPorContrato.has(id)) itensPorContrato.set(id, []); itensPorContrato.get(id).push(v); });
  let alterados = 0;
  rastreados.forEach(c => {
    const linha = dadosContratos[c.linha - 2];
    const assinatura = assinaturaDadosContratoFinanceiro_(linha, itensPorContrato.get(c.id) || []);
    const financeiro = porLancamento.get('FIN-' + c.id);
    const row = financeiro && financeiro.origem === 'CONTRATO' && financeiro.origemId === c.id ? financeiro.linha : 0;
    if (registrarDadosContratoNaAuditoria_(c, audits.get(c.id), assinatura, c.finalizado, auditoria, lancamentos, row)) alterados++;
  });
  return alterados;
}

function dataISOFinanceira_(valor) {
  if (valor instanceof Date && !isNaN(valor.getTime()))
    return Utilities.formatDate(valor, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const s = String(valor == null ? '' : valor).trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return '';
  try {
    const d = Utilities.parseDate(s, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') === s ? s : '';
  } catch (_e) { return ''; }
}

function validarDataFinanceira_(valor, obrigatoria = true) {
  const iso = dataISOFinanceira_(valor);
  if (!iso) {
    if (!obrigatoria && (valor == null || valor === '')) return '';
    throw new Error('Informe uma data válida no formato dia/mês/ano.');
  }
  return Utilities.parseDate(iso, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function serializarDataFinanceira_(valor) {
  return dataISOFinanceira_(valor);
}

function validarValorFinanceiro_(valor, permitirZero = true) {
  if ((typeof valor !== 'number' && typeof valor !== 'string') || String(valor).trim() === '')
    throw new Error('Informe um valor financeiro válido.');
  const texto = String(valor).trim();
  if (!/^\d+(?:[.,]\d{1,2})?$/.test(texto))
    throw new Error('O valor deve ser não negativo e ter até duas casas decimais.');
  const n = Number(texto.replace(',', '.'));
  const centavos = Math.round(n * 100);
  if (!Number.isFinite(n) || n < 0 || (!permitirZero && centavos === 0) ||
      !Number.isSafeInteger(centavos))
    throw new Error('O valor deve ser não negativo e ter até duas casas decimais.');
  return centavos / 100;
}

function validarTextoFinanceiro_(valor, rotulo, maximo, obrigatorio = false) {
  if (typeof valor !== 'string') {
    if (!obrigatorio && (valor == null || valor === '')) return '';
    throw new Error('Confira o campo ' + rotulo + '.');
  }
  const s = valor.trim();
  if ((!s && obrigatorio) || s.length > maximo || /[\u0000-\u001F\u007F]/.test(s))
    throw new Error('Confira o campo ' + rotulo + '.');
  return s;
}

function lerAuditoriasFinanceiras_() {
  const aba = abasFinanceiro_().auditoria;
  if (aba.getLastRow() < 2) return [];
  return aba.getRange(2, 1, aba.getLastRow() - 1, CAB_AUDITORIA_FINANCEIRA.length).getValues()
    .map((v, i) => ({ linha: i + 2, id: String(v[0]), contratoId: String(v[1]), cliente: String(v[2]),
      valorContrato: Number(v[3]) || 0, valorConfirmado: Number(v[4]) || 0,
      encerramento: serializarDataFinanceira_(v[5]), competencia: serializarDataFinanceira_(v[6]),
      vencimento: serializarDataFinanceira_(v[7]), recebimento: serializarDataFinanceira_(v[8]),
      forma: String(v[9] || ''), status: String(v[10] || 'PENDENTE'), observacoes: String(v[11] || ''),
      criado: v[12], atualizado: v[13], confirmado: v[14], confirmadoPor: String(v[15] || ''),
      lancamentoId: String(v[16] || ''),
      assinatura: String(v[17] || ''),
      revisao: v[13] instanceof Date ? v[13].getTime() : String(v[13] || '') }))
    .filter(a => a.id);
}

function valoresAuditoriaFinanceira_(dados, atual) {
  if (!dados || typeof dados !== 'object') throw new Error('Revise os dados financeiros do contrato.');
  const valor = validarValorFinanceiro_(dados.valorConfirmado);
  const competencia = validarDataFinanceira_(dados.competencia);
  const vencimento = validarDataFinanceira_(dados.vencimento);
  const recebimento = validarDataFinanceira_(dados.recebimento, false);
  const forma = validarTextoFinanceiro_(dados.forma || '', 'forma de pagamento', 40, false);
  if (forma && !FINANCEIRO_FORMAS.includes(forma)) throw new Error('Selecione uma forma de pagamento da lista.');
  const observacoes = validarTextoFinanceiro_(dados.observacoes || '', 'observações', 1000, false);
  const esperado = Number(dados.revisao);
  if (!Number.isFinite(esperado) || esperado !== atual.revisao)
    throw new Error('Esta auditoria foi alterada por outra pessoa. Atualize a lista antes de continuar.');
  return { valor, competencia, vencimento, recebimento, forma, observacoes };
}

function listarAuditoriasFinanceiras(filtro = 'PENDENTE') {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    sincronizarContratosFinalizadosFinanceiro_();
    return lerAuditoriasFinanceiras_().filter(a => filtro === 'TODAS' || a.status === filtro)
      .sort((a, b) => (a.status === 'PENDENTE' ? 0 : 1) - (b.status === 'PENDENTE' ? 0 : 1) ||
        String(b.encerramento).localeCompare(String(a.encerramento)) || b.contratoId.localeCompare(a.contratoId))
      .map(a => ({ id: a.id, contratoId: a.contratoId, cliente: a.cliente,
        valorContrato: a.valorContrato, valorConfirmado: a.valorConfirmado, encerramento: a.encerramento,
        competencia: a.competencia, vencimento: a.vencimento, recebimento: a.recebimento,
        forma: a.forma, status: a.status, observacoes: a.observacoes, confirmadoEm:
          a.confirmado instanceof Date ? Utilities.formatDate(a.confirmado, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : '',
        confirmadoPor: a.confirmadoPor,
        lancamentoId: a.lancamentoId,
        revisao: a.revisao }));
  } finally { lock.releaseLock(); }
}

function salvarAuditoriaFinanceira(id, dados) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    sincronizarContratosFinalizadosFinanceiro_();
    const audit = lerAuditoriasFinanceiras_().find(a => a.id === id);
    if (!audit || audit.status !== 'PENDENTE') throw new Error('Somente auditorias pendentes podem ser editadas.');
    const editado = valoresAuditoriaFinanceira_(dados, audit);
    const aba = abasFinanceiro_().auditoria;
    aba.getRange(audit.linha, 5).setValue(editado.valor);
    aba.getRange(audit.linha, 7, 1, 5).setValues([[validarDataFinanceira_(editado.competencia),
      validarDataFinanceira_(editado.vencimento), editado.recebimento ? validarDataFinanceira_(editado.recebimento) : '',
      editado.forma, 'PENDENTE']]);
    aba.getRange(audit.linha, 12).setValue(proteger_(editado.observacoes));
    aba.getRange(audit.linha, 14).setValue(new Date());
    SpreadsheetApp.flush();
    return true;
  } finally { lock.releaseLock(); }
}

function confirmarAuditoriaFinanceira(id, dados) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    sincronizarContratosFinalizadosFinanceiro_();
    const { auditoria, lancamentos } = abasFinanceiro_();
    const audit = lerAuditoriasFinanceiras_().find(a => a.id === id);
    if (!audit) throw new Error('Auditoria não encontrada.');
    if (audit.status === 'CONFIRMADO') return { id: audit.id, lancamentoId: audit.lancamentoId, repetido: true };
    if (audit.status !== 'PENDENTE') throw new Error('Esta auditoria não pode ser confirmada.');
    const editado = valoresAuditoriaFinanceira_(dados, audit);
    const novoId = 'FIN-' + audit.contratoId;
    const agora = new Date();
    let confirmadoPor = '';
    try { confirmadoPor = Session.getActiveUser().getEmail() || ''; } catch (_e) {}
    const pagamento = editado.recebimento ? 'BAIXADO' : 'PENDENTE';
    const linhaLancamento = [
      novoId, 'CONTRATO', audit.contratoId, proteger_('Locação ' + audit.contratoId + ' · ' + audit.cliente),
      'ENTRADA', 'Locação', editado.valor, validarDataFinanceira_(editado.competencia),
      validarDataFinanceira_(editado.vencimento),
      editado.recebimento ? validarDataFinanceira_(editado.recebimento) : '',
      pagamento, editado.forma, proteger_(editado.observacoes), agora, agora
    ];
    const atuais = lancamentos.getLastRow() < 2 ? [] :
      lancamentos.getRange(2, 1, lancamentos.getLastRow() - 1, CAB_LANCAMENTOS_FINANCEIROS.length).getValues();
    const encontrado = atuais.findIndex(v => String(v[0]) === novoId);
    if (encontrado >= 0) {
      const anterior = atuais[encontrado];
      if (String(anterior[1]) !== 'CONTRATO' || String(anterior[2]) !== audit.contratoId)
        throw new Error('O identificador financeiro já está associado a outro registro. Solicite revisão.');
      linhaLancamento[13] = anterior[13] || agora;
      lancamentos.getRange(encontrado + 2, 1, 1, CAB_LANCAMENTOS_FINANCEIROS.length).setValues([linhaLancamento]);
    } else {
      lancamentos.getRange(lancamentos.getLastRow() + 1, 1, 1, CAB_LANCAMENTOS_FINANCEIROS.length).setValues([linhaLancamento]);
    }
    auditoria.getRange(audit.linha, 5).setValue(editado.valor);
    auditoria.getRange(audit.linha, 7, 1, 5).setValues([[validarDataFinanceira_(editado.competencia),
      validarDataFinanceira_(editado.vencimento), editado.recebimento ? validarDataFinanceira_(editado.recebimento) : '',
      editado.forma, 'CONFIRMADO']]);
    auditoria.getRange(audit.linha, 12).setValue(proteger_(editado.observacoes));
    auditoria.getRange(audit.linha, 14, 1, 4).setValues([[agora, agora, confirmadoPor, novoId]]);
    SpreadsheetApp.flush();
    return { id: audit.id, lancamentoId: novoId, status: pagamento, confirmadoPor };
  } finally { lock.releaseLock(); }
}

