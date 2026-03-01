/**
 * Apollo Trainer - Backend Google Apps Script
 * Arquitetura SAE (Sheets as Entities) com blindagem multi-tenant.
 */

const SHEETS = {
  tab_users: ['uuid', 'created_at', 'updated_at', 'nome', 'email', 'password_hash', 'role', 'status', 'plan_level'],
  tab_alunos: ['uuid', 'created_at', 'trainer_uuid', 'user_uuid', 'nome_completo', 'data_nascimento', 'sexo', 'telefone', 'objetivo_principal', 'status_matricula'],
  tab_anamnese: ['uuid', 'aluno_uuid', 'data_referencia', 'pergunta_chave', 'resposta', 'observacoes'],
  tab_avaliacoes_mestra: ['uuid', 'aluno_uuid', 'data_avaliacao', 'pressao_arterial', 'fc_repouso', 'peso', 'altura', 'obs_gerais'],
  tab_perimetria: ['uuid', 'trainer_uuid', 'avaliacao_uuid', 'aluno_uuid', 'pescoco', 'ombro', 'peitoral', 'cintura', 'abdomen', 'quadril', 'braco_d', 'braco_e', 'antebraco_d', 'antebraco_e', 'coxa_d_prox', 'coxa_e_prox', 'panturrilha_d', 'panturrilha_e'],
  tab_treinos_mestre: ['uuid', 'created_at', 'trainer_uuid', 'aluno_uuid', 'nome_treino', 'objetivo', 'data_inicio', 'data_fim', 'status_treino'],
  tab_exercicios_detalhe: ['uuid', 'trainer_uuid', 'treino_uuid', 'ordem', 'nome_exercicio', 'series', 'repeticoes', 'descanso', 'carga_inicial', 'video_url', 'obs_tecnica'],
  tab_financeiro: ['uuid', 'aluno_uuid', 'trainer_uuid', 'valor', 'data_vencimento', 'data_pagamento', 'status_pagamento', 'metodo'],
  tab_composicao: ['uuid', 'created_at', 'trainer_uuid', 'aluno_uuid', 'data_referencia', 'peso', 'percentual_gordura', 'massa_magra', 'imc', 'observacoes'],
  tab_config: ['trainer_uuid', 'logo_url', 'cores_marca', 'whatsapp_notificacao', 'limite_alunos']
};

const DB = (() => {
  const CACHE_TTL_SECONDS = 120;

  function getSpreadsheet_() {
    return SpreadsheetApp.getActiveSpreadsheet();
  }

  function getSheet_(sheetName) {
    const sheet = getSpreadsheet_().getSheetByName(sheetName);
    if (!sheet) throw new Error(`Aba não encontrada: ${sheetName}`);
    return sheet;
  }

  function buildTableCacheKey_(sheetName) {
    return `apollo:table:${sheetName}`;
  }

  function parseTable_(raw) {
    return JSON.parse(raw || '[]');
  }

  function serializeTable_(rows) {
    return JSON.stringify(rows || []);
  }

  function validateHeaders_(sheetName, headers) {
    const expected = SHEETS[sheetName];
    if (!expected) return;
    const ok = expected.length === headers.length && expected.every((h, i) => h === headers[i]);
    if (!ok) {
      throw new Error(`Headers inválidos em ${sheetName}. Esperado: ${expected.join(', ')}`);
    }
  }

  function rowToObject_(headers, row) {
    return headers.reduce((acc, header, idx) => {
      acc[header] = row[idx] === undefined ? '' : row[idx];
      return acc;
    }, {});
  }

  function objectToRow_(headers, obj) {
    return headers.map((header) => (obj[header] !== undefined ? obj[header] : ''));
  }

  function getTable(sheetName, options) {
    const opts = options || {};
    const forceRefresh = !!opts.forceRefresh;
    const cache = CacheService.getScriptCache();
    const cacheKey = buildTableCacheKey_(sheetName);

    if (!forceRefresh) {
      const cached = cache.get(cacheKey);
      if (cached) return parseTable_(cached);
    }

    const sheet = getSheet_(sheetName);
    const values = sheet.getDataRange().getValues();
    if (!values.length) return [];

    const headers = values[0].map(String);
    validateHeaders_(sheetName, headers);
    const rows = values.slice(1)
      .filter((row) => row.some((cell) => cell !== ''))
      .map((row) => rowToObject_(headers, row));

    cache.put(cacheKey, serializeTable_(rows), CACHE_TTL_SECONDS);
    return rows;
  }

  function saveTable(sheetName, rows) {
    const sheet = getSheet_(sheetName);
    const headers = SHEETS[sheetName];
    if (!headers) throw new Error(`Entidade não mapeada: ${sheetName}`);

    const writeRows = [headers].concat((rows || []).map((r) => objectToRow_(headers, r)));
    sheet.clearContents();
    sheet.getRange(1, 1, writeRows.length, headers.length).setValues(writeRows);

    const cache = CacheService.getScriptCache();
    cache.put(buildTableCacheKey_(sheetName), serializeTable_(rows), CACHE_TTL_SECONDS);
  }

  function insertRow(sheetName, rowObj) {
    const sheet = getSheet_(sheetName);
    const headers = SHEETS[sheetName];
    if (!headers) throw new Error(`Entidade não mapeada: ${sheetName}`);

    const dataRow = objectToRow_(headers, rowObj);
    const rowIndex = sheet.getLastRow() + 1;
    sheet.getRange(rowIndex, 1, 1, headers.length).setValues([dataRow]);

    CacheService.getScriptCache().remove(buildTableCacheKey_(sheetName));
  }

  return {
    getTable,
    saveTable,
    insertRow
  };
})();

function nowIso_() {
  return new Date().toISOString();
}

function uuidV4_() {
  return Utilities.getUuid();
}

function ok_(data) {
  return { success: true, data: data || null, error: '' };
}

function fail_(error) {
  return { success: false, data: null, error: error.message || String(error) };
}

function getAuthContext_() {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    throw new Error('Não foi possível identificar o e-mail do usuário logado.');
  }

  const users = DB.getTable('tab_users');
  const user = users.find((u) => String(u.email).toLowerCase() === String(email).toLowerCase());

  if (!user) throw new Error('Usuário não cadastrado no sistema.');
  if (user.role !== 'TRAINER' && user.role !== 'MASTER') {
    throw new Error('Acesso negado. Perfil sem autorização para módulo trainer.');
  }

  return {
    email,
    role: user.role,
    trainer_uuid: user.uuid,
    user
  };
}

function assertTenantPayload_(ctx, payloadTrainerUuid) {
  if (!payloadTrainerUuid) return;
  if (String(payloadTrainerUuid) !== String(ctx.trainer_uuid)) {
    throw new Error('Falha de segurança: trainer_uuid divergente (IDOR bloqueado).');
  }
}

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Apollo Trainer')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getInitialData() {
  try {
    const ctx = getAuthContext_();
    const dashboard = getDashboardData();
    const alunos = getAlunos();
    return ok_({
      user: {
        email: ctx.email,
        role: ctx.role,
        trainer_uuid: ctx.trainer_uuid,
        nome: ctx.user.nome
      },
      dashboard: dashboard.data,
      alunos: alunos.data
    });
  } catch (error) {
    return fail_(error);
  }
}

function getDashboardData() {
  try {
    const ctx = getAuthContext_();
    const alunos = DB.getTable('tab_alunos').filter((a) => String(a.trainer_uuid) === String(ctx.trainer_uuid));

    const today = nowIso_().slice(0, 10);
    const treinosHoje = DB.getTable('tab_treinos_mestre')
      .filter((t) => alunos.some((a) => String(a.uuid) === String(t.aluno_uuid)))
      .filter((t) => !t.trainer_uuid || String(t.trainer_uuid) === String(ctx.trainer_uuid))
      .filter((t) => String(t.data_inicio || '').slice(0, 10) <= today && String(t.data_fim || '').slice(0, 10) >= today).length;

    const financeiro = DB.getTable('tab_financeiro').filter((f) => String(f.trainer_uuid) === String(ctx.trainer_uuid));
    const pendentes = financeiro.filter((f) => f.status_pagamento === 'PENDING').length;

    return ok_({
      totalAlunos: alunos.length,
      treinosHoje,
      pendentesFinanceiro: pendentes
    });
  } catch (error) {
    return fail_(error);
  }
}

function getAlunos() {
  try {
    const ctx = getAuthContext_();
    const alunos = DB.getTable('tab_alunos')
      .filter((aluno) => String(aluno.trainer_uuid) === String(ctx.trainer_uuid))
      .sort((a, b) => String(b.created_at).localeCompare(String(a.created_at)));

    return ok_(alunos);
  } catch (error) {
    return fail_(error);
  }
}

function upsertAluno(data) {
  try {
    const ctx = getAuthContext_();
    const payload = data || {};

    assertTenantPayload_(ctx, payload.trainer_uuid);

    const alunos = DB.getTable('tab_alunos', { forceRefresh: true });
    const now = nowIso_();
    const next = Object.assign({}, payload, {
      trainer_uuid: ctx.trainer_uuid,
      created_at: payload.created_at || now,
      uuid: payload.uuid || uuidV4_()
    });

    const existingIdx = alunos.findIndex((a) => String(a.uuid) === String(next.uuid));
    if (existingIdx >= 0) {
      if (String(alunos[existingIdx].trainer_uuid) !== String(ctx.trainer_uuid)) {
        throw new Error('Acesso negado para atualizar aluno de outro treinador.');
      }
      alunos[existingIdx] = Object.assign({}, alunos[existingIdx], next);
    } else {
      alunos.push(next);
    }

    DB.saveTable('tab_alunos', alunos);
    return ok_(next);
  } catch (error) {
    return fail_(error);
  }
}

function getTreinoCompleto(aluno_uuid) {
  try {
    const ctx = getAuthContext_();
    const alunos = DB.getTable('tab_alunos').filter((a) => String(a.trainer_uuid) === String(ctx.trainer_uuid));
    const aluno = alunos.find((a) => String(a.uuid) === String(aluno_uuid));
    if (!aluno) throw new Error('Aluno não encontrado no tenant logado.');

    const treinos = DB.getTable('tab_treinos_mestre')
      .filter((t) => String(t.aluno_uuid) === String(aluno_uuid))
      .filter((t) => !t.trainer_uuid || String(t.trainer_uuid) === String(ctx.trainer_uuid));
    const exercicios = DB.getTable('tab_exercicios_detalhe')
      .filter((e) => !e.trainer_uuid || String(e.trainer_uuid) === String(ctx.trainer_uuid));

    const treinoCompleto = treinos.map((treino) => ({
      treino,
      exercicios: exercicios
        .filter((e) => String(e.treino_uuid) === String(treino.uuid))
        .sort((a, b) => Number(a.ordem || 0) - Number(b.ordem || 0))
    }));

    return ok_(treinoCompleto);
  } catch (error) {
    return fail_(error);
  }
}

function duplicarTreinoAnterior(aluno_uuid, treino_uuid) {
  try {
    const ctx = getAuthContext_();
    const aluno = DB.getTable('tab_alunos').find((a) => String(a.uuid) === String(aluno_uuid));
    if (!aluno || String(aluno.trainer_uuid) !== String(ctx.trainer_uuid)) {
      throw new Error('Aluno inválido para duplicação de treino.');
    }

    const treinos = DB.getTable('tab_treinos_mestre', { forceRefresh: true });
    const origem = treinos.find((t) => String(t.uuid) === String(treino_uuid) && String(t.aluno_uuid) === String(aluno_uuid));
    if (!origem) throw new Error('Treino origem não encontrado.');

    const novoTreino = Object.assign({}, origem, {
      uuid: uuidV4_(),
      created_at: nowIso_(),
      trainer_uuid: ctx.trainer_uuid,
      status_treino: 'ATIVO'
    });
    treinos.push(novoTreino);
    DB.saveTable('tab_treinos_mestre', treinos);

    const exercicios = DB.getTable('tab_exercicios_detalhe', { forceRefresh: true });
    const copia = exercicios
      .filter((e) => String(e.treino_uuid) === String(treino_uuid))
      .map((e) => Object.assign({}, e, { uuid: uuidV4_(), trainer_uuid: ctx.trainer_uuid, treino_uuid: novoTreino.uuid }));

    if (copia.length) {
      DB.saveTable('tab_exercicios_detalhe', exercicios.concat(copia));
    }

    return ok_({ treino: novoTreino, exercicios: copia });
  } catch (error) {
    return fail_(error);
  }
}

function saveFullWorkout(workoutData) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);

    const ctx = getAuthContext_();
    const payload = workoutData || {};
    assertTenantPayload_(ctx, payload.trainer_uuid);

    if (!payload.aluno_uuid) throw new Error('aluno_uuid é obrigatório para salvar o treino completo.');
    if (!payload.nome_treino) throw new Error('nome_treino é obrigatório para salvar o treino completo.');

    const aluno = DB.getTable('tab_alunos').find((a) => String(a.uuid) === String(payload.aluno_uuid));
    if (!aluno || String(aluno.trainer_uuid) !== String(ctx.trainer_uuid)) {
      throw new Error('Aluno inválido para o tenant logado.');
    }

    const now = nowIso_();
    const treinoUuid = uuidV4_();
    const treinoMaster = {
      uuid: treinoUuid,
      created_at: now,
      trainer_uuid: ctx.trainer_uuid,
      aluno_uuid: payload.aluno_uuid,
      nome_treino: payload.nome_treino,
      objetivo: payload.objetivo || '',
      data_inicio: payload.data_inicio || now,
      data_fim: payload.data_fim || now,
      status_treino: payload.status_treino || 'ATIVO'
    };

    const currentTreinos = DB.getTable('tab_treinos_mestre', { forceRefresh: true });
    const nextTreinos = currentTreinos.concat(treinoMaster);
    DB.saveTable('tab_treinos_mestre', nextTreinos);

    try {
      const exerciseInput = Array.isArray(payload.exercises) ? payload.exercises : [];
      const exerciseRows = exerciseInput.map((exercise, index) => ({
        uuid: uuidV4_(),
        trainer_uuid: ctx.trainer_uuid,
        treino_uuid: treinoUuid,
        ordem: exercise.ordem || index + 1,
        nome_exercicio: exercise.nome_exercicio || '',
        series: exercise.series || '',
        repeticoes: exercise.repeticoes || '',
        descanso: exercise.descanso || '',
        carga_inicial: exercise.carga_inicial || '',
        video_url: exercise.video_url || '',
        obs_tecnica: exercise.obs_tecnica || ''
      }));

      const currentExercicios = DB.getTable('tab_exercicios_detalhe', { forceRefresh: true });
      DB.saveTable('tab_exercicios_detalhe', currentExercicios.concat(exerciseRows));

      return ok_({ treino: treinoMaster, exercicios: exerciseRows });
    } catch (insertError) {
      DB.saveTable('tab_treinos_mestre', currentTreinos);
      throw new Error(`Falha ao salvar exercícios. Operação revertida sem órfãos. Detalhe: ${insertError.message || insertError}`);
    }
  } catch (error) {
    return fail_(error);
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // no-op
    }
  }
}


function calculateRate_(current, previous) {
  const cur = Number(current);
  const prev = Number(previous);
  if (!isFinite(cur) || !isFinite(prev) || prev === 0) return 0;
  return Number((((cur - prev) / prev) * 100).toFixed(2));
}

function buildDateLabel_(isoValue) {
  if (!isoValue) return '-';
  const d = new Date(isoValue);
  if (isNaN(d.getTime())) return '-';
  const day = String(d.getDate()).padStart(2, '0');
  const month = String(d.getMonth() + 1).padStart(2, '0');
  return `${day}/${month}`;
}

function getEvolucaoAluno(aluno_uuid) {
  try {
    const ctx = getAuthContext_();
    if (!aluno_uuid) throw new Error('aluno_uuid é obrigatório.');

    const aluno = DB.getTable('tab_alunos').find((a) => String(a.uuid) === String(aluno_uuid));
    if (!aluno || String(aluno.trainer_uuid) !== String(ctx.trainer_uuid)) {
      throw new Error('Aluno inválido para o tenant logado.');
    }

    const composicaoRows = DB.getTable('tab_composicao')
      .filter((row) => String(row.aluno_uuid) === String(aluno_uuid))
      .filter((row) => !row.trainer_uuid || String(row.trainer_uuid) === String(ctx.trainer_uuid))
      .sort((a, b) => String(a.data_referencia || a.created_at || '').localeCompare(String(b.data_referencia || b.created_at || '')));

    const perimetriaRows = DB.getTable('tab_perimetria')
      .filter((row) => String(row.aluno_uuid) === String(aluno_uuid))
      .filter((row) => !row.trainer_uuid || String(row.trainer_uuid) === String(ctx.trainer_uuid))
      .sort((a, b) => String(a.data_referencia || '').localeCompare(String(b.data_referencia || '')));

    const labelsBase = composicaoRows.length ? composicaoRows : perimetriaRows;
    const labels = labelsBase.map((row) => buildDateLabel_(row.data_referencia || row.created_at));

    const pesoSerie = composicaoRows.map((row) => Number(row.peso || 0));
    const cinturaSerie = perimetriaRows.map((row) => Number(row.cintura || 0));

    const pesoRate = pesoSerie.length >= 2 ? calculateRate_(pesoSerie[pesoSerie.length - 1], pesoSerie[pesoSerie.length - 2]) : 0;
    const cinturaRate = cinturaSerie.length >= 2 ? calculateRate_(cinturaSerie[cinturaSerie.length - 1], cinturaSerie[cinturaSerie.length - 2]) : 0;

    return ok_({
      dataset: {
        labels,
        datasets: [
          { label: 'Peso', data: pesoSerie },
          { label: 'Cintura', data: cinturaSerie }
        ]
      },
      indicadores: {
        taxaEvolucaoPesoPct: pesoRate,
        taxaEvolucaoCinturaPct: cinturaRate
      }
    });
  } catch (error) {
    return fail_(error);
  }
}

function salvarNovaAvaliacao(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ctx = getAuthContext_();
    const req = payload || {};
    assertTenantPayload_(ctx, req.trainer_uuid);

    if (!req.aluno_uuid) throw new Error('aluno_uuid é obrigatório.');

    const aluno = DB.getTable('tab_alunos').find((a) => String(a.uuid) === String(req.aluno_uuid));
    if (!aluno || String(aluno.trainer_uuid) !== String(ctx.trainer_uuid)) {
      throw new Error('Aluno inválido para o tenant logado.');
    }

    const now = nowIso_();
    const dataRef = req.data_referencia || now;

    const composicaoRow = {
      uuid: uuidV4_(),
      created_at: now,
      trainer_uuid: ctx.trainer_uuid,
      aluno_uuid: req.aluno_uuid,
      data_referencia: dataRef,
      peso: req.composicao && req.composicao.peso || '',
      percentual_gordura: req.composicao && req.composicao.percentual_gordura || '',
      massa_magra: req.composicao && req.composicao.massa_magra || '',
      imc: req.composicao && req.composicao.imc || '',
      observacoes: req.composicao && req.composicao.observacoes || ''
    };

    const perimetriaRow = {
      uuid: uuidV4_(),
      trainer_uuid: ctx.trainer_uuid,
      avaliacao_uuid: req.avaliacao_uuid || '',
      aluno_uuid: req.aluno_uuid,
      pescoco: req.perimetria && req.perimetria.pescoco || '',
      ombro: req.perimetria && req.perimetria.ombro || '',
      peitoral: req.perimetria && req.perimetria.peitoral || '',
      cintura: req.perimetria && req.perimetria.cintura || '',
      abdomen: req.perimetria && req.perimetria.abdomen || '',
      quadril: req.perimetria && req.perimetria.quadril || '',
      braco_d: req.perimetria && req.perimetria.braco_d || '',
      braco_e: req.perimetria && req.perimetria.braco_e || '',
      antebraco_d: req.perimetria && req.perimetria.antebraco_d || '',
      antebraco_e: req.perimetria && req.perimetria.antebraco_e || '',
      coxa_d_prox: req.perimetria && req.perimetria.coxa_d_prox || '',
      coxa_e_prox: req.perimetria && req.perimetria.coxa_e_prox || '',
      panturrilha_d: req.perimetria && req.perimetria.panturrilha_d || '',
      panturrilha_e: req.perimetria && req.perimetria.panturrilha_e || '',
      data_referencia: dataRef
    };

    const composicaoRows = DB.getTable('tab_composicao', { forceRefresh: true });
    DB.saveTable('tab_composicao', composicaoRows.concat(composicaoRow));

    try {
      const perimetriaRows = DB.getTable('tab_perimetria', { forceRefresh: true });
      DB.saveTable('tab_perimetria', perimetriaRows.concat(perimetriaRow));
      return ok_({ composicao: composicaoRow, perimetria: perimetriaRow });
    } catch (innerError) {
      DB.saveTable('tab_composicao', composicaoRows);
      throw new Error(`Falha ao salvar perimetria. Avaliação revertida. Detalhe: ${innerError.message || innerError}`);
    }
  } catch (error) {
    return fail_(error);
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {
      // no-op
    }
  }
}


function processarFinanceiro(payload) {
  try {
    const ctx = getAuthContext_();
    const req = payload || {};
    assertTenantPayload_(ctx, req.trainer_uuid);

    const action = req.action || 'list';
    const rows = DB.getTable('tab_financeiro', { forceRefresh: true });

    if (action === 'list') {
      return ok_(rows.filter((r) => String(r.trainer_uuid) === String(ctx.trainer_uuid)));
    }

    if (action === 'create') {
      const row = {
        uuid: uuidV4_(),
        aluno_uuid: req.aluno_uuid || '',
        trainer_uuid: ctx.trainer_uuid,
        valor: req.valor || 0,
        data_vencimento: req.data_vencimento || nowIso_(),
        data_pagamento: req.data_pagamento || '',
        status_pagamento: req.status_pagamento || 'PENDING',
        metodo: req.metodo || 'PIX'
      };
      rows.push(row);
      DB.saveTable('tab_financeiro', rows);
      return ok_(row);
    }

    if (action === 'update') {
      const idx = rows.findIndex((r) => String(r.uuid) === String(req.uuid));
      if (idx < 0) throw new Error('Lançamento financeiro não encontrado.');
      if (String(rows[idx].trainer_uuid) !== String(ctx.trainer_uuid)) {
        throw new Error('Acesso negado ao lançamento financeiro.');
      }
      rows[idx] = Object.assign({}, rows[idx], req, { trainer_uuid: ctx.trainer_uuid });
      DB.saveTable('tab_financeiro', rows);
      return ok_(rows[idx]);
    }

    if (action === 'delete') {
      const filtered = rows.filter((r) => !(String(r.uuid) === String(req.uuid) && String(r.trainer_uuid) === String(ctx.trainer_uuid)));
      DB.saveTable('tab_financeiro', filtered);
      return ok_({ deleted: true, uuid: req.uuid });
    }

    throw new Error(`Ação inválida em processarFinanceiro: ${action}`);
  } catch (error) {
    return fail_(error);
  }
}
