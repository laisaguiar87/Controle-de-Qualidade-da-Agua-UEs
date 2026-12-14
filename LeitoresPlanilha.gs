/**
 * ============================================================================
 * LEITORES DE DADOS E REGRAS DE CONFORMIDADE — CONTROLE DE QUALIDADE SACs
 * ============================================================================
 */

function lerMetadadosLeiaMe_(ss) {
  const aba = ss.getSheetByName('Leia-me');
  const meta = {
    instituicao: 'Secretaria Municipal da Educação de Palmas — CNPJ 24.851.511/0007-70',
    responsavelTecnica: 'Dra. Laís Aguiar da Silveira Mendes — Bióloga — CRBio 087206/04-D — ART 20261000116516',
    condutaAlterado: 'Comunicar imediatamente a vigilância (VIGIAGUA/SEMUS Palmas): cvsa.svs.semus@palmas.to.gov.br e adotar as medidas corretivas e a recoleta (Plano, Seção 4.3; art. 13, XI e art. 14, XXII).',
    unidadesRaw: {}
  };
  if (!aba) return meta;

  const vals = aba.getRange('A1:G18').getValues();
  if (vals[5] && vals[5][2]) meta.instituicao = textoLimpo_(vals[5][2]);
  if (vals[6] && vals[6][2]) meta.responsavelTecnica = textoLimpo_(vals[6][2]);
  if (vals[7] && vals[7][2]) meta.condutaAlterado = textoLimpo_(vals[7][2]);

  for (let r = 10; r <= 15; r++) {
    const row = vals[r];
    if (!row) continue;
    const sigla = textoLimpo_(row[1]).toUpperCase();
    if (!sigla) continue;
    meta.unidadesRaw[sigla] = {
      nome: textoLimpo_(row[0]),
      sigla: sigla,
      sisagua: textoLimpo_(row[2]),
      populacao: parseNumero_(row[3]),
      pocosTotal: parseNumero_(row[4]) || 1,
      poco2Flag: textoLimpo_(row[5]),
      pontosTexto: textoLimpo_(row[6])
    };
  }
  return meta;
}

function lerParametrosVmp_(ss) {
  const vmp = {
    anoRef: 2027,
    turbMax: 5.0,
    turbMeta: 1.0,
    cloroMin: 0.2,
    cloroRec: 2.0,
    cloroMax: 5.0,
    phMin: 6.0,
    phMax: 9.5,
    corMax: 15.0,
    alfaMax: 0.5,
    betaMax: 1.0
  };

  const aba = ss.getSheetByName('Parâmetros VMP');
  if (!aba) return vmp;

  const lastRow = Math.min(aba.getLastRow(), 40);
  if (lastRow < 6) return vmp;

  const vals = aba.getRange(1, 1, lastRow, 5).getValues();
  const mapaChaves = {
    Ano_Ref: 'anoRef',
    Turb_Max: 'turbMax',
    Turb_Meta: 'turbMeta',
    Cloro_Min: 'cloroMin',
    Cloro_Rec: 'cloroRec',
    Cloro_Max: 'cloroMax',
    pH_Min: 'phMin',
    pH_Max: 'phMax',
    Cor_Max: 'corMax',
    Alfa_Max: 'alfaMax',
    Beta_Max: 'betaMax'
  };

  for (let i = 0; i < vals.length; i++) {
    const chave = textoLimpo_(vals[i][0]);
    const prop = mapaChaves[chave];
    if (prop) {
      const num = parseNumero_(vals[i][2]);
      if (num !== null) vmp[prop] = num;
    }
  }
  return vmp;
}

function lerUnidades_(ss, meta) {
  const abaSemestral = ss.getSheetByName('Semestral');
  const semestralAtivos = {};
  if (abaSemestral) {
    const opRow = abaSemestral.getRange('E7:L7').getValues()[0];
    const pts = ['AT', 'JB', 'MF', 'FB-P1', 'FB-P2', 'SR-P1', 'SR-P2', 'ML'];
    for (let i = 0; i < pts.length; i++) {
      semestralAtivos[pts[i]] = textoLimpo_(opRow[i]).toLowerCase() === 'sim';
    }
  }

  return CONFIG_SAC.UNIDADES_PADRAO.map(function (u) {
    const raw = meta.unidadesRaw[u.sigla];
    let poco2Ativo = u.poco2Ativo;
    if (raw && raw.pocosTotal >= 2) {
      const flag = raw.poco2Flag.toLowerCase();
      if (flag === 'sim') poco2Ativo = true;
      else if (flag === 'não' || flag === 'nao') poco2Ativo = false;
    }
    const keyP2 = u.sigla + '-P2';
    if (semestralAtivos.hasOwnProperty(keyP2)) {
      poco2Ativo = semestralAtivos[keyP2];
    }

    const pocosOperacao = u.pocosTotal >= 2 ? (poco2Ativo ? 2 : 1) : 1;
    const pocosList = pocosOperacao === 2 ? ['P1', 'P2'] : ['P1'];

    return {
      sigla: u.sigla,
      nome: raw && raw.nome ? raw.nome : u.nome,
      nomeCompleto: u.sigla + ' — ' + (raw && raw.nome ? raw.nome : u.nome),
      sisagua: raw && raw.sisagua ? raw.sisagua : u.sisagua,
      populacao: raw && raw.populacao !== null ? raw.populacao : u.populacao,
      pocosTotal: raw && raw.pocosTotal ? raw.pocosTotal : u.pocosTotal,
      poco2Ativo: poco2Ativo,
      pocosOperacao: pocosOperacao,
      pocos: pocosList,
      pontosTexto: raw && raw.pontosTexto ? raw.pontosTexto : u.pontosTexto,
      abaSemanal: u.abaSemanal,
      abaMensal: u.abaMensal
    };
  });
}

function lerAnalisesSemanais_(ss, unidades, vmp) {
  const registros = [];

  unidades.forEach(function (u) {
    const aba = ss.getSheetByName(u.abaSemanal);
    if (!aba) return;

    const doisPocosLayout = (u.sigla === 'FB' || u.sigla === 'SR');
    const numCols = doisPocosLayout ? 16 : 10;
    const lastRow = Math.min(Math.max(aba.getLastRow(), 61), 80);
    const vals = aba.getRange(10, 1, lastRow - 9, numCols).getValues();

    for (let i = 0; i < vals.length; i++) {
      const r = vals[i];
      const semanaNum = parseNumero_(r[0]);
      if (semanaNum === null) continue;

      const periodo = textoLimpo_(r[1]);
      const dataObj = parseData_(r[2]);
      const dataStr = dataObj ? formatarDataBr_(dataObj) : '';
      const mesDataIdx = dataObj ? dataObj.getMonth() : inferirMesPorPeriodo_(periodo);

      if (!doisPocosLayout) {
        const turb = parseNumero_(r[3]);
        const cloro = parseNumero_(r[4]);
        const ph = parseNumero_(r[5]);
        const resp = textoLimpo_(r[8]);
        const obs = textoLimpo_(r[9]);
        const situacaoPlanilha = textoLimpo_(r[6]);
        const foraPlanilha = textoLimpo_(r[7]);

        const aval = avaliarSemanalPoco_(dataObj, turb, cloro, ph, situacaoPlanilha, foraPlanilha, vmp);

        registros.push({
          unidade: u.sigla,
          unidadeNome: u.nome,
          poco: 'P1',
          pontoId: u.sigla,
          pocoAtivo: true,
          semana: semanaNum,
          periodo: periodo,
          dataColeta: dataStr,
          mesIdx: dataObj ? dataObj.getMonth() : null,
          mesPrevistoIdx: mesDataIdx,
          turbidez: turb,
          cloroLivre: cloro,
          ph: ph,
          status: aval.status,
          statusLabel: aval.statusLabel,
          foraPadrao: aval.foraPadrao,
          responsavel: resp,
          observacoes: obs
        });
      } else {
        const resp = textoLimpo_(r[14]);
        const obs = textoLimpo_(r[15]);

        // Poço 1
        const turb1 = parseNumero_(r[3]);
        const cloro1 = parseNumero_(r[4]);
        const ph1 = parseNumero_(r[5]);
        const aval1 = avaliarSemanalPoco_(dataObj, turb1, cloro1, ph1, textoLimpo_(r[6]), textoLimpo_(r[7]), vmp);

        registros.push({
          unidade: u.sigla,
          unidadeNome: u.nome,
          poco: 'P1',
          pontoId: u.sigla + '-P1',
          pocoAtivo: true,
          semana: semanaNum,
          periodo: periodo,
          dataColeta: dataStr,
          mesIdx: dataObj ? dataObj.getMonth() : null,
          mesPrevistoIdx: mesDataIdx,
          turbidez: turb1,
          cloroLivre: cloro1,
          ph: ph1,
          status: aval1.status,
          statusLabel: aval1.statusLabel,
          foraPadrao: aval1.foraPadrao,
          responsavel: resp,
          observacoes: obs
        });

        // Poço 2 (incluir somente se ativo ou se houver algum valor preenchido)
        const turb2 = parseNumero_(r[8]);
        const cloro2 = parseNumero_(r[9]);
        const ph2 = parseNumero_(r[10]);
        const temDadosP2 = (turb2 !== null || cloro2 !== null || ph2 !== null);

        if (u.poco2Ativo || temDadosP2) {
          const aval2 = avaliarSemanalPoco_(dataObj, turb2, cloro2, ph2, textoLimpo_(r[11]), textoLimpo_(r[12]), vmp);
          registros.push({
            unidade: u.sigla,
            unidadeNome: u.nome,
            poco: 'P2',
            pontoId: u.sigla + '-P2',
            pocoAtivo: u.poco2Ativo,
            semana: semanaNum,
            periodo: periodo,
            dataColeta: dataStr,
            mesIdx: dataObj ? dataObj.getMonth() : null,
            mesPrevistoIdx: mesDataIdx,
            turbidez: turb2,
            cloroLivre: cloro2,
            ph: ph2,
            status: aval2.status,
            statusLabel: aval2.statusLabel,
            foraPadrao: aval2.foraPadrao,
            responsavel: resp,
            observacoes: obs
          });
        }
      }
    }
  });

  return registros;
}

function avaliarSemanalPoco_(dataObj, turb, cloro, ph, situacaoPlanilha, foraPlanilha, vmp) {
  const temAlgum = (dataObj !== null || turb !== null || cloro !== null || ph !== null);
  if (!temAlgum) {
    return { status: 'PENDENTE', statusLabel: 'Pendente / Não coletado', foraPadrao: '' };
  }

  const problemas = [];
  let statusCalc = 'NORMAL';

  if (dataObj === null || turb === null || cloro === null || ph === null) {
    statusCalc = 'INCOMPLETO';
  } else {
    if (turb > vmp.turbMax) {
      statusCalc = 'ALTERADO';
      problemas.push('Turbidez > VMP (' + vmp.turbMax + ' uT)');
    } else if (turb > vmp.turbMeta) {
      if (statusCalc === 'NORMAL') statusCalc = 'ATENCAO';
      problemas.push('Turbidez > meta (' + vmp.turbMeta + ' uT)');
    }

    if (cloro < vmp.cloroMin) {
      statusCalc = 'ALTERADO';
      problemas.push('Cloro < mínimo (' + vmp.cloroMin + ' mg/L)');
    } else if (cloro > vmp.cloroMax) {
      statusCalc = 'ALTERADO';
      problemas.push('Cloro > VMP (' + vmp.cloroMax + ' mg/L)');
    } else if (cloro > vmp.cloroRec) {
      if (statusCalc === 'NORMAL') statusCalc = 'ATENCAO';
      problemas.push('Cloro > recomendado (' + vmp.cloroRec + ' mg/L)');
    }

    if (ph < vmp.phMin || ph > vmp.phMax) {
      statusCalc = 'ALTERADO';
      problemas.push('pH fora da faixa (' + vmp.phMin + '–' + vmp.phMax + ')');
    }
  }

  const statusPlan = normalizarStatus_(situacaoPlanilha);
  const statusFinal = statusPlan !== 'PENDENTE' ? statusPlan : statusCalc;
  const foraFinal = foraPlanilha || problemas.join(' / ');

  return {
    status: statusFinal,
    statusLabel: rotuloStatus_(statusFinal),
    foraPadrao: foraFinal
  };
}

function lerAnalisesMensais_(ss, unidades, vmp) {
  const registros = [];

  unidades.forEach(function (u) {
    const aba = ss.getSheetByName(u.abaMensal);
    if (!aba) return;

    const doisBlocos = (u.sigla === 'FB' || u.sigla === 'SR');
    const blocos = [{ poco: 'P1', startRow: 13, ativo: true }];
    if (doisBlocos) {
      blocos.push({ poco: 'P2', startRow: 29, ativo: u.poco2Ativo });
    }

    blocos.forEach(function (bloco) {
      const vals = aba.getRange(bloco.startRow, 1, 12, 16).getValues();
      for (let m = 0; m < vals.length; m++) {
        const r = vals[m];
        const mesNome = textoLimpo_(r[0]) || CONFIG_SAC.MESES[m];
        const dataObj = parseData_(r[1]);
        const dataStr = dataObj ? formatarDataBr_(dataObj) : '';

        const capEcoli = normalizarMicro_(textoLimpo_(r[2]));
        const corAparente = parseNumero_(r[4]);
        const ph = parseNumero_(r[5]);
        const turbidez = parseNumero_(r[6]);
        const cloroLivre = parseNumero_(r[7]);
        const colTotais = normalizarMicro_(textoLimpo_(r[8]));
        const saiEcoli = normalizarMicro_(textoLimpo_(r[9]));

        const temDadosCap = (dataObj !== null && capEcoli !== '') || capEcoli !== '';
        const temDadosSai = (corAparente !== null || ph !== null || turbidez !== null || cloroLivre !== null || colTotais !== '' || saiEcoli !== '');

        if (!bloco.ativo && !temDadosCap && !temDadosSai) {
          continue;
        }

        const sitCapPlan = normalizarStatus_(textoLimpo_(r[3]));
        const sitSaiPlan = normalizarStatus_(textoLimpo_(r[10]));
        const sitGerPlan = normalizarStatus_(textoLimpo_(r[11]));

        const avalCap = avaliarMensalCaptacao_(dataObj, capEcoli, sitCapPlan);
        const avalSai = avaliarMensalSaida_(dataObj, corAparente, ph, turbidez, cloroLivre, colTotais, saiEcoli, sitSaiPlan, vmp);
        const sitGeral = sitGerPlan !== 'PENDENTE'
          ? sitGerPlan
          : combinarPiorStatus_(avalCap.status, avalSai.status);

        const foraPadrao = textoLimpo_(r[12]) || [avalCap.problema, avalSai.problema].filter(Boolean).join(' / ');

        registros.push({
          unidade: u.sigla,
          unidadeNome: u.nome,
          poco: bloco.poco,
          pontoId: u.pocosTotal > 1 ? (u.sigla + '-' + bloco.poco) : u.sigla,
          pocoAtivo: bloco.ativo,
          mesIdx: m,
          mesNome: mesNome,
          mesCurto: CONFIG_SAC.MESES_CURTOS[m],
          dataColeta: dataStr,

          capEcoli: capEcoli || '',
          statusCaptacao: avalCap.status,
          statusCaptacaoLabel: rotuloStatus_(avalCap.status),

          corAparente: corAparente,
          ph: ph,
          turbidez: turbidez,
          cloroLivre: cloroLivre,
          coliformesTotais: colTotais || '',
          saiEcoli: saiEcoli || '',
          statusSaida: avalSai.status,
          statusSaidaLabel: rotuloStatus_(avalSai.status),

          statusGeral: sitGeral,
          statusGeralLabel: rotuloStatus_(sitGeral),
          foraPadrao: foraPadrao,
          laudo: textoLimpo_(r[13]),
          responsavel: textoLimpo_(r[14]),
          observacoes: textoLimpo_(r[15])
        });
      }
    });
  });

  return registros;
}

function avaliarMensalCaptacao_(dataObj, capEcoli, sitPlan) {
  if (!dataObj && !capEcoli) {
    return { status: 'PENDENTE', problema: '' };
  }
  let calc = 'NORMAL';
  let prob = '';
  if (!dataObj || !capEcoli) {
    calc = 'INCOMPLETO';
  } else if (capEcoli !== 'Ausente') {
    calc = 'ATENCAO';
    prob = 'Captação: E. coli presente';
  }
  const st = sitPlan !== 'PENDENTE' ? sitPlan : calc;
  return { status: st, problema: prob };
}

function avaliarMensalSaida_(dataObj, cor, ph, turb, cloro, colTotais, saiEcoli, sitPlan, vmp) {
  const temAlgum = (cor !== null || ph !== null || turb !== null || cloro !== null || colTotais !== '' || saiEcoli !== '');
  if (!dataObj && !temAlgum) {
    return { status: 'PENDENTE', problema: '' };
  }

  let calc = 'NORMAL';
  const probs = [];
  if (!dataObj || cor === null || ph === null || turb === null || cloro === null || !colTotais || !saiEcoli) {
    calc = 'INCOMPLETO';
  } else {
    if (cor > vmp.corMax) { calc = 'ALTERADO'; probs.push('Cor aparente > VMP'); }
    if (ph < vmp.phMin || ph > vmp.phMax) { calc = 'ALTERADO'; probs.push('pH fora da faixa'); }
    if (turb > vmp.turbMax) { calc = 'ALTERADO'; probs.push('Turbidez > VMP'); }
    else if (turb > vmp.turbMeta) { if (calc === 'NORMAL') calc = 'ATENCAO'; probs.push('Turbidez > meta'); }

    if (cloro < vmp.cloroMin) { calc = 'ALTERADO'; probs.push('Cloro < mínimo'); }
    else if (cloro > vmp.cloroMax) { calc = 'ALTERADO'; probs.push('Cloro > VMP'); }
    else if (cloro > vmp.cloroRec) { if (calc === 'NORMAL') calc = 'ATENCAO'; probs.push('Cloro > recomendado'); }

    if (colTotais !== 'Ausente') { calc = 'ALTERADO'; probs.push('Coliformes totais presentes'); }
    if (saiEcoli !== 'Ausente') { calc = 'ALTERADO'; probs.push('E. coli presente (saída)'); }
  }

  const st = sitPlan !== 'PENDENTE' ? sitPlan : calc;
  return { status: st, problema: probs.join(' / ') };
}

function lerAnalisesSemestrais_(ss, unidades, vmp) {
  const resultado = {
    pontos: ['AT', 'JB', 'MF', 'FB-P1', 'FB-P2', 'SR-P1', 'SR-P2', 'ML'],
    resumoPorSemestre: {
      1: { laudosLancados: 0, laudosPrevistos: 0, acimaVmp: 0, acimaTriagem: 0, pontos: {} },
      2: { laudosLancados: 0, laudosPrevistos: 0, acimaVmp: 0, acimaTriagem: 0, pontos: {} }
    },
    parametros: []
  };

  const aba = ss.getSheetByName('Semestral');
  if (!aba) return resultado;

  const lastRow = aba.getLastRow();
  if (lastRow < 14) return resultado;

  const numCols = Math.max(aba.getLastColumn(), 25);
  const vals = aba.getRange(1, 1, lastRow, numCols).getValues();

  const rowAtivo = vals[6] || [];
  const rowData = vals[7] || [];
  const rowLaudo = vals[8] || [];
  const rowVmpCount = vals[9] || [];
  const rowTriagemCount = vals[10] || [];
  const rowPctLanc = vals[11] || [];

  const offsetsSem = { 1: 4, 2: 13 };
  [1, 2].forEach(function (sem) {
    const off = offsetsSem[sem];
    const rSem = resultado.resumoPorSemestre[sem];
    resultado.pontos.forEach(function (pt, idx) {
      const col = off + idx;
      const ativo = textoLimpo_(rowAtivo[col]).toLowerCase() === 'sim';
      const dataObj = parseData_(rowData[col]);
      const dataStr = dataObj ? formatarDataBr_(dataObj) : '';
      const laudoNum = textoLimpo_(rowLaudo[col]);
      const qtdVmp = parseNumero_(rowVmpCount[col]) || 0;
      const qtdTriagem = parseNumero_(rowTriagemCount[col]) || 0;
      const pctRaw = parseNumero_(rowPctLanc[col]);

      if (ativo) {
        rSem.laudosPrevistos += 1;
        if (dataObj || laudoNum) rSem.laudosLancados += 1;
        rSem.acimaVmp += qtdVmp;
        rSem.acimaTriagem += qtdTriagem;
      }

      rSem.pontos[pt] = {
        ponto: pt,
        unidade: pt.split('-')[0],
        ativo: ativo,
        dataColeta: dataStr,
        laudo: laudoNum,
        lancado: Boolean(ativo && (dataObj || laudoNum)),
        acimaVmp: qtdVmp,
        acimaTriagem: qtdTriagem,
        pctObrigatorios: pctRaw !== null ? Math.round(pctRaw * 100) : null
      };
    });
  });

  let grupoAtual = { id: 'INORGANICAS', nome: 'Substâncias inorgânicas' };
  const contadorParam = {};

  for (let r = 12; r < vals.length; r++) {
    const row = vals[r];
    const nomeParam = textoLimpo_(row[0]);
    if (!nomeParam) continue;

    const pontoColeta = textoLimpo_(row[1]);
    const unidadeMed = textoLimpo_(row[2]);
    const vmpRaw = row[3];

    // Cabeçalho de grupo (ex.: "6.1  Substâncias inorgânicas...")
    if (/^\d+\.\d+/.test(nomeParam) && !pontoColeta && !unidadeMed) {
      grupoAtual = classificarGrupoSemestral_(nomeParam);
      continue;
    }

    const vmpNum = parseNumero_(vmpRaw);
    const vmpTexto = vmpNum !== null ? formatarNumeroBr_(vmpNum) : (textoLimpo_(vmpRaw) || '—');
    const ehObrigatorio = (parseNumero_(row[23]) === 1);
    const ehRadioTriagem = (parseNumero_(row[24]) === 1);
    const obs = textoLimpo_(row[22]);

    const valoresSem1 = {};
    const valoresSem2 = {};

    resultado.pontos.forEach(function (pt, idx) {
      const info1 = resultado.resumoPorSemestre[1].pontos[pt];
      const info2 = resultado.resumoPorSemestre[2].pontos[pt];

      valoresSem1[pt] = avaliarCelulaSemestral_(row[4 + idx], info1.ativo, vmpNum, ehRadioTriagem);
      valoresSem2[pt] = avaliarCelulaSemestral_(row[13 + idx], info2.ativo, vmpNum, ehRadioTriagem);
    });

    resultado.parametros.push({
      linha: r + 1,
      grupoId: grupoAtual.id,
      grupoNome: grupoAtual.nome,
      parametro: nomeParam,
      pontoColeta: pontoColeta,
      unidadeMedida: unidadeMed,
      vmpNum: vmpNum,
      vmpTexto: vmpTexto,
      ehObrigatorio: ehObrigatorio,
      ehRadioTriagem: ehRadioTriagem,
      situacaoSem1: textoLimpo_(row[12]),
      situacaoSem2: textoLimpo_(row[21]),
      observacoes: obs,
      sem1: valoresSem1,
      sem2: valoresSem2
    });
  }

  return resultado;
}

function avaliarCelulaSemestral_(rawVal, ativo, vmpNum, ehRadioTriagem) {
  if (!ativo) {
    return { display: 'Inativo', num: null, status: 'INATIVO' };
  }
  if (rawVal === '' || rawVal === null || rawVal === undefined) {
    return { display: 'Pendente / Não coletado', num: null, status: 'PENDENTE' };
  }
  const str = textoLimpo_(rawVal);
  if (!str) {
    return { display: 'Pendente / Não coletado', num: null, status: 'PENDENTE' };
  }

  if (str.toUpperCase() === '<LD' || str.toUpperCase() === '<LQ' || str.charAt(0) === '<') {
    return { display: str, num: null, status: vmpNum !== null ? 'NORMAL' : 'INFORMATIVO' };
  }

  const num = parseNumero_(rawVal);
  if (num === null) {
    return { display: str, num: null, status: 'VERIFICAR' };
  }

  if (vmpNum === null) {
    return { display: formatarNumeroBr_(num), num: num, status: 'INFORMATIVO' };
  }

  if (num > vmpNum) {
    return {
      display: formatarNumeroBr_(num),
      num: num,
      status: ehRadioTriagem ? 'ACIMA_TRIAGEM' : 'ACIMA_VMP'
    };
  }

  return { display: formatarNumeroBr_(num), num: num, status: 'NORMAL' };
}

function classificarGrupoSemestral_(titulo) {
  const t = titulo.toLowerCase();
  if (t.indexOf('inorgân') >= 0 || t.indexOf('inorgan') >= 0) {
    return { id: 'INORGANICAS', nome: 'Substâncias inorgânicas' };
  }
  if (t.indexOf('orgânic') >= 0 || t.indexOf('organic') >= 0) {
    return { id: 'ORGANICAS', nome: 'Substâncias orgânicas' };
  }
  if (t.indexOf('agrotóxic') >= 0 || t.indexOf('agrotoxic') >= 0) {
    return { id: 'AGROTOXICOS', nome: 'Agrotóxicos' };
  }
  if (t.indexOf('desinfec') >= 0 || t.indexOf('subprod') >= 0 || t.indexOf('secundár') >= 0) {
    return { id: 'SUBPRODUTOS', nome: 'Desinfetantes / Subprodutos' };
  }
  if (t.indexOf('radioativ') >= 0) {
    return { id: 'RADIOATIVIDADE', nome: 'Radioatividade' };
  }
  return { id: 'ORGANOLEPTICOS', nome: 'Organolépticos' };
}

/* ==================== UTILITÁRIOS DE PARSE & NORMALIZAÇÃO ==================== */

function textoLimpo_(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/\s+/g, ' ').trim();
}

function parseNumero_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isNaN(v) ? null : v;
  const s = String(v).trim();
  if (!s || s === '—' || s === '-' || s.charAt(0) === '<') return null;
  const norm = s.replace(/\s/g, '').replace(',', '.');
  if (!/^-?\d+(\.\d+)?$/.test(norm)) return null;
  const n = parseFloat(norm);
  return isNaN(n) ? null : n;
}

function parseData_(v) {
  if (!v && v !== 0) return null;
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  if (typeof v === 'number' && v > 25000) {
    // Serial Excel/Sheets fallback
    const utcDays = Math.floor(v - 25569);
    return new Date(utcDays * 86400 * 1000 + 12 * 3600 * 1000);
  }
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (m) {
    const ano = m[3].length === 2 ? 2000 + parseInt(m[3], 10) : parseInt(m[3], 10);
    return new Date(ano, parseInt(m[2], 10) - 1, parseInt(m[1], 10), 12, 0, 0);
  }
  return null;
}

function formatarDataBr_(d) {
  return Utilities.formatDate(d, CONFIG_SAC.TIMEZONE, 'dd/MM/yyyy');
}

function formatarNumeroBr_(n) {
  if (n === null || n === undefined) return '';
  return String(n).replace('.', ',');
}

function inferirMesPorPeriodo_(periodo) {
  const m = String(periodo || '').match(/(\d{1,2})\/(\d{1,2})/);
  if (m) {
    const mes = parseInt(m[2], 10) - 1;
    if (mes >= 0 && mes <= 11) return mes;
  }
  return 0;
}

function normalizarMicro_(txt) {
  if (!txt) return '';
  const low = txt.toLowerCase();
  if (low.indexOf('ausent') >= 0) return 'Ausente';
  if (low.indexOf('present') >= 0) return 'Presente';
  return txt;
}

function normalizarStatus_(txt) {
  if (!txt) return 'PENDENTE';
  const t = txt.toLowerCase();
  if (t.indexOf('alterad') >= 0 || t.indexOf('❌') >= 0) return 'ALTERADO';
  if (t.indexOf('atenç') >= 0 || t.indexOf('atenc') >= 0 || t.indexOf('triagem') >= 0 || t.indexOf('⚠') >= 0) return 'ATENCAO';
  if (t.indexOf('incomplet') >= 0 || t.indexOf('parcial') >= 0 || t.indexOf('verificar') >= 0 || t.indexOf('⏳') >= 0) return 'INCOMPLETO';
  if (t.indexOf('normal') >= 0 || t.indexOf('conform') >= 0 || t.indexOf('✅') >= 0) return 'NORMAL';
  return 'PENDENTE';
}

function rotuloStatus_(code) {
  switch (code) {
    case 'NORMAL': return 'Normal';
    case 'ATENCAO': return 'Atenção';
    case 'ALTERADO': return 'Alterado';
    case 'INCOMPLETO': return 'Incompleto';
    case 'INATIVO': return 'Desativado';
    default: return 'Pendente / Não coletado';
  }
}

function combinarPiorStatus_(s1, s2) {
  const peso = { PENDENTE: 0, NORMAL: 1, ATENCAO: 2, INCOMPLETO: 3, ALTERADO: 4 };
  if (s1 === 'PENDENTE' && s2 === 'PENDENTE') return 'PENDENTE';
  if (s1 === 'PENDENTE' || s2 === 'PENDENTE') {
    const outro = s1 === 'PENDENTE' ? s2 : s1;
    return outro === 'ALTERADO' ? 'ALTERADO' : 'INCOMPLETO';
  }
  return (peso[s1] || 0) >= (peso[s2] || 0) ? s1 : s2;
}
