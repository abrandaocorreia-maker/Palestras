/*************************************************
 * APP DE CONSULTA - PALESTRAS (Refatorado)
 *************************************************/

const ABA_TEMAS = 'Temas';
const ABA_TROCA = 'Troca de Temas';
const ABA_TEMAS_MES = 'Tema do mês';
const ABA_TEMAS_LOCAIS = 'Temas locais';
const ABA_CONGREGACOES = 'Congregações';
const ABA_CONFIG = 'Configuracoes';

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Index')
    .setTitle('Palestras')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/*************************************************
 * MESES
 *************************************************/

function obterMeses() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mesesEncontrados = {};

  const registrarData = function(valor) {
    const data = converterData(valor);
    if (data) mesesEncontrados[formatarMesValor(data)] = data;
  };

  [ABA_TEMAS_MES, 'Arranjo'].forEach(function(nomeAba) {
    const aba = ss.getSheetByName(nomeAba);
    if (!aba || aba.getLastRow() < 2) return;
    aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues().forEach(function(linha) {
      registrarData(linha[0]);
    });
  });

  const abaCongregacoes = ss.getSheetByName(ABA_CONGREGACOES);
  if (abaCongregacoes && abaCongregacoes.getLastRow() >= 2) {
    const agendas = abaCongregacoes.getRange(2, 5, abaCongregacoes.getLastRow() - 1, 1).getValues();
    const nomesMeses = ['janeiro', 'fevereiro', 'marco', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
    agendas.forEach(function(linha) {
      const valor = linha[0];
      let data = converterData(valor);
      if (!data && valor) {
        const texto = String(valor).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
        const correspondencia = texto.match(/([a-z]+)\s+(?:de\s+)?(\d{4})/);
        if (correspondencia) {
          const indiceMes = nomesMeses.indexOf(correspondencia[1]);
          if (indiceMes >= 0) data = new Date(Number(correspondencia[2]), indiceMes, 1);
        }
      }
      if (data) mesesEncontrados[formatarMesValor(data)] = data;
    });
  }

  return Object.keys(mesesEncontrados)
    .map(function(valor) {
      return { valor: valor, texto: formatarMes(mesesEncontrados[valor]) };
    })
    .sort(function(a, b) {
      return a.valor.localeCompare(b.valor);
    });
}

/*************************************************
 * CONSULTAR E SALVAR TEMAS
 *************************************************/

function consultarTemas(termo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS);
  if (!aba) throw new Error('A aba "' + ABA_TEMAS + '" não foi encontrada.');

  const ultimaLinha = aba.getLastRow();
  if (ultimaLinha < 2) return [];

  const dados = aba.getRange(2, 1, ultimaLinha - 1, 9).getValues();
  termo = String(termo || '').trim().toLowerCase();
  const resultados = [];

  dados.forEach(function(linha, indice) {
    const numero = linha[0];
    const tema = linha[1];
    const assunto = linha[2];
    const situacao = linha[8] ? String(linha[8]).trim() : '';

    if (numero === '' || numero === null) return;

    const encontrou =
      !termo ||
      String(numero).toLowerCase().includes(termo) ||
      String(tema || '').toLowerCase().includes(termo) ||
      String(assunto || '').toLowerCase().includes(termo);

    if (!encontrou) return;

    const apresentacoes = [];
    for (let c = 4; c < 8; c++) {
      const anoColuna = obterAnoColunaTemas(c);
      const data = converterDataMesAno(linha[c], anoColuna);
      if (data) {
        apresentacoes.push({
          ano: anoColuna,
          data: formatarData(data),
          dataISO: formatarDataISO(data)
        });
      }
    }
    apresentacoes.sort(function(a, b) { return b.dataISO.localeCompare(a.dataISO); });

    resultados.push({
      linha: indice + 2,
      numero: numero,
      tema: tema || '',
      assunto: assunto || '',
      situacao: situacao,
      ultimaAtualizacao: linha[3] || '',
      apresentacoes: apresentacoes
    });
  });

  resultados.sort(function(a, b) { return Number(a.numero) - Number(b.numero); });
  return resultados;
}

function salvarTema(dados) {
  if (!dados) throw new Error('Nenhum dado informado.');
  const numero = String(dados.numero || '').trim();
  const tema = String(dados.tema || '').trim();
  const assunto = String(dados.assunto || '').trim();
  const situacao = String(dados.situacao || '').trim();

  if (!numero) throw new Error('O número do tema é obrigatório.');
  if (!tema) throw new Error('O título/tema é obrigatório.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS);
  if (!aba) throw new Error('A aba "' + ABA_TEMAS + '" não foi encontrada.');

  const linhaNum = Number(dados.linha);
  if (linhaNum && linhaNum >= 2) {
    aba.getRange(linhaNum, 1, 1, 3).setValues([[numero, tema, assunto]]);
    aba.getRange(linhaNum, 9).setValue(situacao);
  } else {
    const novaLinha = aba.getLastRow() + 1;
    aba.getRange(novaLinha, 1, 1, 3).setValues([[numero, tema, assunto]]);
    aba.getRange(novaLinha, 9).setValue(situacao);
  }
  return { sucesso: true };
}

function buscarTemaPorNumero(numero) {
  if (numero === '' || numero === null || numero === undefined) {
    return { encontrado: false };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS);
  if (!aba || aba.getLastRow() < 2) return { encontrado: false };

  const dados = aba.getRange(2, 1, aba.getLastRow() - 1, 2).getValues();
  const procurado = String(numero).trim().toLowerCase();

  for (let i = 0; i < dados.length; i++) {
    if (String(dados[i][0] || '').trim().toLowerCase() === procurado) {
      return { encontrado: true, numero: dados[i][0], tema: dados[i][1] || '' };
    }
  }
  return { encontrado: false };
}

function buscarDadosTema(numero) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS);
  if (!aba || aba.getLastRow() < 2) return { tema: '', ultimaData: '', situacao: '' };

  const quantidadeColunas = Math.min(9, aba.getLastColumn());
  const cabecalhos = aba.getRange(1, 1, 1, quantidadeColunas).getValues()[0];
  const dados = aba.getRange(2, 1, aba.getLastRow() - 1, quantidadeColunas).getValues();
  const procurado = String(numero).trim().toLowerCase();
  let encontrado = null;

  for (let i = 0; i < dados.length; i++) {
    if (String(dados[i][0] || '').trim().toLowerCase() === procurado) {
      encontrado = dados[i];
      break;
    }
  }
  if (!encontrado) return { tema: '', ultimaData: '', situacao: '' };

  let ultima = null;
  for (let c = 4; c < 8; c++) {
    if (c < encontrado.length) {
      const anoColuna = extrairAno(cabecalhos[c]);
      const d = converterDataMesAno(encontrado[c], anoColuna);
      if (d && (!ultima || d.getTime() > ultima.getTime())) ultima = d;
    }
  }

  return {
    tema: encontrado[1] || '',
    ultimaData: ultima ? formatarData(ultima) : '',
    situacao: encontrado[8] ? String(encontrado[8]).trim() : ''
  };
}

/*************************************************
 * GESTÃO DE CONGREGAÇÕES
 *************************************************/

function consultarCongregacoes(termo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_CONGREGACOES);
  if (!aba || aba.getLastRow() < 2) return [];

  const dados = aba.getRange(2, 1, aba.getLastRow() - 1, 7).getValues();
  termo = String(termo || '').trim().toLowerCase();
  const resultados = [];

  dados.forEach(function(linha, indice) {
    const nome = String(linha[0] || '').trim();
    if (!nome) return;

    const endereco = String(linha[1] || '').trim();
    const localizacao = String(linha[2] || '').trim();
    const diaReuniao = String(linha[3] || '').trim();
    const agenda = String(linha[4] || '').trim();
    const orador = String(linha[5] || '').trim();
    const numeros = String(linha[6] || '').trim();

    const encontrou =
      !termo ||
      nome.toLowerCase().includes(termo) ||
      endereco.toLowerCase().includes(termo) ||
      agenda.toLowerCase().includes(termo) ||
      orador.toLowerCase().includes(termo) ||
      numeros.toLowerCase().includes(termo);

    if (!encontrou) return;

    const existente = resultados.find(function(c) { return c.nome.toLowerCase() === nome.toLowerCase(); });
    if (existente) {
      if (orador || numeros) existente.oradoresTemas.push({ orador: orador, numeros: numeros });
    } else {
      resultados.push({
        linha: indice + 2,
        nome: nome,
        endereco: endereco,
        localizacao: localizacao,
        diaReuniao: diaReuniao,
        agenda: agenda,
        oradoresTemas: (orador || numeros) ? [{ orador: orador, numeros: numeros }] : []
      });
    }
  });

  resultados.sort(function(a, b) { return a.nome.localeCompare(b.nome, 'pt-BR'); });
  return resultados;
}

function salvarCongregacao(dados) {
  if (!dados) throw new Error('Nenhum dado informado.');
  const nome = String(dados.nome || '').trim();
  const nomeOriginal = String(dados.nomeOriginal || '').trim();
  if (!nome) throw new Error('O nome da congregação é obrigatório.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let aba = ss.getSheetByName(ABA_CONGREGACOES);
  if (!aba) {
    aba = ss.insertSheet(ABA_CONGREGACOES);
    aba.appendRow(['Nome', 'Endereço', 'Localização', 'Dia da Reunião', 'Agenda', 'Orador', 'Números dos Discursos']);
  }

  const endereco = String(dados.endereco || '').trim();
  const localizacao = String(dados.localizacao || '').trim();
  const diaReuniao = String(dados.diaReuniao || '').trim();
  const agenda = String(dados.agenda || '').trim();
  const oradoresTemas = Array.isArray(dados.oradoresTemas) ? dados.oradoresTemas : [];

  // Remove linhas antigas usando nomeOriginal (se houver renomeação) ou nome
  const alvoExclusao = (nomeOriginal || (dados.linha ? nome : '')).toLowerCase();
  if (alvoExclusao && aba.getLastRow() >= 2) {
    const nomes = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
    for (let i = nomes.length - 1; i >= 0; i--) {
      const atual = String(nomes[i][0] || '').trim().toLowerCase();
      if (atual === alvoExclusao || atual === nome.toLowerCase()) {
        aba.deleteRow(i + 2);
      }
    }
  }

  const novasLinhas = oradoresTemas.length > 0
    ? oradoresTemas.map(function(ot) {
        return [nome, endereco, localizacao, diaReuniao, agenda, ot.orador || '', ot.numeros || ''];
      })
    : [[nome, endereco, localizacao, diaReuniao, agenda, '', '']];

  aba.getRange(aba.getLastRow() + 1, 1, novasLinhas.length, 7).setValues(novasLinhas);
  return { sucesso: true };
}

function excluirCongregacao(linha) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_CONGREGACOES);
  if (!aba) throw new Error('Aba de congregações não encontrada.');

  const linhaNum = Number(linha);
  if (linhaNum < 2 || linhaNum > aba.getLastRow()) throw new Error('Linha inválida.');

  const nomeCongregacao = String(aba.getRange(linhaNum, 1).getValue() || '').trim().toLowerCase();
  const nomes = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
  for (let i = nomes.length - 1; i >= 0; i--) {
    if (String(nomes[i][0] || '').trim().toLowerCase() === nomeCongregacao) {
      aba.deleteRow(i + 2);
    }
  }
  return { sucesso: true };
}

/*************************************************
 * TEMA DO MÊS (ARRANJO MENSAL)
 *************************************************/

function consultarTemasDoMes(valorMes) {
  if (!valorMes) return { recebendo: [], enviando: [] };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS_MES);
  if (!aba) throw new Error('A aba "' + ABA_TEMAS_MES + '" não foi encontrada.');

  const partes = String(valorMes).split('-');
  const ano = Number(partes[0]);
  const mes = Number(partes[1]);
  const recebendo = [];
  const enviando = [];

  if (aba.getLastRow() >= 2) {
    const dados = aba.getRange(2, 1, aba.getLastRow() - 1, 6).getValues();
    dados.forEach(function(linha, indice) {
      const data = converterData(linha[0]);
      if (!data || data.getFullYear() !== ano || (data.getMonth() + 1) !== mes) return;

      const status = String(linha[5] || '').trim().toLowerCase();
      const registro = {
        linha: indice + 2,
        data: formatarDataInput(data),
        dataISO: formatarDataISO(data),
        numero: linha[1] || '',
        tema: linha[2] || '',
        orador: linha[3] || '',
        congregacao: linha[4] || '',
        status: normalizarStatus(linha[5]),
        eLocal: false
      };

      if (status === 'recebendo') recebendo.push(registro);
      else if (status === 'enviando') enviando.push(registro);
    });
  }

  const abaLocais = obterAbaTemasLocais_();
  if (abaLocais && abaLocais.getLastRow() >= 2) {
    const colunasLocais = mapearColunasTemasLocais_(abaLocais);
    const dadosLocais = abaLocais.getRange(2, 1, abaLocais.getLastRow() - 1, abaLocais.getLastColumn()).getValues();
    dadosLocais.forEach(function(linhaLoc, idxLoc) {
      const dataLoc = converterData(linhaLoc[colunasLocais.data - 1]);
      if (!dataLoc || dataLoc.getFullYear() !== ano || (dataLoc.getMonth() + 1) !== mes) return;
      const nomeOrador = String(linhaLoc[colunasLocais.nome - 1] || '').trim();
      if (!nomeOrador) return;

      enviando.push({
        linha: idxLoc + 2,
        data: formatarDataInput(dataLoc),
        dataISO: formatarDataISO(dataLoc),
        numero: String(linhaLoc[colunasLocais.numero - 1] || '').trim(),
        tema: String(linhaLoc[colunasLocais.tema - 1] || '').trim(),
        orador: nomeOrador,
        congregacao: 'Local / Outras',
        status: 'Enviando',
        eLocal: true
      });
    });
  }

  recebendo.sort(function(a, b) { return a.dataISO.localeCompare(b.dataISO); });
  enviando.sort(function(a, b) { return a.dataISO.localeCompare(b.dataISO); });

  return { recebendo: recebendo, enviando: enviando };
}

function adicionarTemaDoMes(dados) {
  if (!dados) throw new Error('Nenhum dado foi informado.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS_MES);
  if (!aba) throw new Error('A aba "' + ABA_TEMAS_MES + '" não foi encontrada.');

  const data = converterData(dados.data);
  if (!data) throw new Error('Informe uma data válida.');
  const status = normalizarStatus(dados.status);
  if (status !== 'Recebendo' && status !== 'Enviando') throw new Error('Selecione Recebendo ou Enviando.');

  aba.appendRow([data, dados.numero || '', dados.tema || '', dados.orador || '', dados.congregacao || '', status]);
  return { sucesso: true };
}

function editarTemaDoMes(dados) {
  if (!dados || !dados.linha) throw new Error('Registro inválido para edição.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS_MES);
  if (!aba) throw new Error('A aba "' + ABA_TEMAS_MES + '" não foi encontrada.');

  const linha = Number(dados.linha);
  if (linha < 2 || linha > aba.getLastRow()) throw new Error('A linha informada não existe.');
  const data = converterData(dados.data);
  if (!data) throw new Error('Informe uma data válida.');
  const status = normalizarStatus(dados.status);
  if (status !== 'Recebendo' && status !== 'Enviando') throw new Error('Selecione Recebendo ou Enviando.');

  aba.getRange(linha, 1, 1, 6).setValues([[data, dados.numero || '', dados.tema || '', dados.orador || '', dados.congregacao || '', status]]);
  return { sucesso: true };
}

function excluirTemaDoMes(linha) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_TEMAS_MES);
  if (!aba) throw new Error('A aba "' + ABA_TEMAS_MES + '" não foi encontrada.');
  linha = Number(linha);
  if (linha < 2 || linha > aba.getLastRow()) throw new Error('A linha informada não existe.');
  aba.deleteRow(linha);
  return { sucesso: true };
}

function obterTextoWhatsAppTemaDoMes(valorMes) {
  if (!valorMes) throw new Error('Selecione um mês válido.');
  const infoLocal = obterCongregacaoLocal();
  const nomeCongregacaoLocal = infoLocal.nome || 'Vila Emil';
  const recebendo = consultarTemasDoMes(valorMes).recebendo || [];
  if (!recebendo.length) throw new Error('Não há discursos cadastrados no status "Recebendo" para este mês.');

  const congregacaoVisitante = recebendo[0].congregacao || 'Congregação Convidada';
  let texto = 'Arranjo de Oradores ' + nomeCongregacaoLocal + ' > ' + congregacaoVisitante + '\n\nTemas escolhidos:\n';
  recebendo.forEach(function(item) {
    const p = (item.data || '').split('-');
    const dataBR = p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : item.data;
    texto += '• ' + dataBR + ' — ' + item.tema + ' (' + (item.orador || 'Orador não informado') + ')\n';
  });
  return texto.trim();
}

/*************************************************
 * RESUMO E TROCA DE TEMAS
 *************************************************/

function obterResumoInicial() {
  const temas = consultarTemas('');
  const fuso = Session.getScriptTimeZone();
  const partesMes = Utilities.formatDate(new Date(), fuso, 'yyyy-MM').split('-');
  const anoAtual = Number(partesMes[0]);
  const mesAtual = Number(partesMes[1]);
  const proximoAno = mesAtual === 12 ? anoAtual + 1 : anoAtual;
  const proximoMes = mesAtual === 12 ? 1 : mesAtual + 1;
  const valorMesAtual = anoAtual + '-' + String(mesAtual).padStart(2, '0');
  const valorProximoMes = proximoAno + '-' + String(proximoMes).padStart(2, '0');

  const congregacoesMes = consultarTrocaTemasPorMes(valorMesAtual, true).map(function(i) { return i.congregacao; });
  const congregacoesProximoMes = consultarTrocaTemasPorMes(valorProximoMes, true).map(function(i) { return i.congregacao; });

  return {
    totalTemas: temas.length,
    totalMeses: obterMeses().length,
    arranjoMes: congregacoesMes.length ? congregacoesMes.join(', ') : 'Não programado',
    proximoArranjo: congregacoesProximoMes.length ? congregacoesProximoMes.join(', ') : 'Não programado'
  };
}

function consultarTrocaTemasPorMes(valorMes, apenasCongregacoes) {
  if (!valorMes) return [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaCongregacoes = ss.getSheetByName(ABA_CONGREGACOES);
  if (!abaCongregacoes || abaCongregacoes.getLastRow() < 2) return [];

  const partesMes = String(valorMes).split('-');
  const ano = Number(partesMes[0]);
  const mes = Number(partesMes[1]);
  if (!ano || !mes) return [];

  const nomeMeses = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
  const mesTextoExtenso = nomeMeses[mes - 1] + ' de ' + ano;
  const mesTextoSimples = nomeMeses[mes - 1] + ' ' + ano;
  const mesValorFiltro = ano + '-' + String(mes).padStart(2, '0');

  const normalizar = function(valor) {
    return String(valor || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  };

  const dados = abaCongregacoes.getRange(2, 1, abaCongregacoes.getLastRow() - 1, 7).getValues();
  const grupos = {};

  dados.forEach(function(linha) {
    const nome = String(linha[0] || '').trim();
    if (!nome) return;
    const agendaBruta = linha[4];
    const agendaNorm = normalizar(agendaBruta);
    let bateuAgenda =
      agendaNorm.includes(normalizar(mesTextoExtenso)) ||
      agendaNorm.includes(normalizar(mesTextoSimples)) ||
      agendaNorm.includes(mesValorFiltro);

    if (!bateuAgenda) {
      const dataAgenda = converterData(agendaBruta);
      if (dataAgenda && dataAgenda.getFullYear() === ano && (dataAgenda.getMonth() + 1) === mes) {
        bateuAgenda = true;
      }
    }
    if (!bateuAgenda) return;

    const chave = nome.toLowerCase();
    if (!grupos[chave]) {
      grupos[chave] = {
        congregacao: nome,
        endereco: String(linha[1] || '').trim(),
        localizacao: String(linha[2] || '').trim(),
        diaReuniao: String(linha[3] || '').trim(),
        agenda: String(agendaBruta || ''),
        oradores: []
      };
    }

    if (apenasCongregacoes) return;
    const orador = String(linha[5] || '').trim();
    const numerosTexto = String(linha[6] || '').trim();
    if (!orador && !numerosTexto) return;

    const numeros = numerosTexto.split(/[,;\n]+/).map(function(n) { return n.trim(); }).filter(Boolean);
    const temas = numeros.map(function(numero) {
      const info = buscarDadosTema(numero);
      return {
        numero: numero,
        tema: info.tema || 'Tema não encontrado',
        ultimaData: info.ultimaData || '',
        situacao: info.situacao || ''
      };
    });
    grupos[chave].oradores.push({ nome: orador, temas: temas });
  });

  return Object.keys(grupos)
    .sort(function(a, b) { return grupos[a].congregacao.localeCompare(grupos[b].congregacao, 'pt-BR'); })
    .map(function(chave) { return grupos[chave]; });
}

/*************************************************
 * CONGREGAÇÃO LOCAL (Configurações)
 *************************************************/

function obterCongregacaoLocal() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_CONFIG);
  if (!aba) return { nome: '', dia: '', horario: '', endereco: '' };
  const vals = aba.getRange('B1:B4').getValues();
  return {
    nome: String(vals[0][0] || '').trim(),
    dia: String(vals[1][0] || '').trim(),
    horario: String(vals[2][0] || '').trim(),
    endereco: String(vals[3][0] || '').trim()
  };
}

function salvarCongregacaoLocal(dados) {
  if (!dados) throw new Error('Dados inválidos.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const aba = ss.getSheetByName(ABA_CONFIG) || ss.insertSheet(ABA_CONFIG);
  aba.getRange('A1:B4').setValues([
    ['Nome', dados.nome || ''],
    ['Dia', dados.dia || ''],
    ['Horário', dados.horario || ''],
    ['Endereço', dados.endereco || '']
  ]);
  return { sucesso: true };
}

/*************************************************
 * CRIAR ARRANJO (Troca de Temas -> Tema do Mês)
 *************************************************/

function obterNumeroDiaSemana(nomeDia) {
  const dia = String(nomeDia || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  if (dia.includes('domingo')) return 0;
  if (dia.includes('segunda')) return 1;
  if (dia.includes('terca')) return 2;
  if (dia.includes('quarta')) return 3;
  if (dia.includes('quinta')) return 4;
  if (dia.includes('sexta')) return 5;
  if (dia.includes('sabado')) return 6;
  return 0;
}

function obterDatasReuniaoDoMes(valorMes, diaSemanaTexto) {
  const partes = String(valorMes).split('-');
  const ano = Number(partes[0]);
  const mes = Number(partes[1]) - 1;
  const diaAlvo = obterNumeroDiaSemana(diaSemanaTexto);
  const datas = [];
  const dataIteracao = new Date(ano, mes, 1);

  while (dataIteracao.getMonth() === mes) {
    if (dataIteracao.getDay() === diaAlvo) datas.push(new Date(dataIteracao));
    dataIteracao.setDate(dataIteracao.getDate() + 1);
  }
  return datas;
}

function salvarArranjoTrocaTemas(dadosArranjo) {
  if (!dadosArranjo || !dadosArranjo.valorMes || !dadosArranjo.itens || !dadosArranjo.itens.length) {
    throw new Error('Nenhum tema selecionado para criar o arranjo.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const infoLocal = obterCongregacaoLocal();
  const datasReuniao = obterDatasReuniaoDoMes(dadosArranjo.valorMes, infoLocal.dia || 'Domingo');
  if (!datasReuniao.length) {
    throw new Error('Não foi possível determinar os dias de reunião para o mês selecionado.');
  }

  let aba = ss.getSheetByName(ABA_TEMAS_MES);
  if (!aba) {
    aba = ss.insertSheet(ABA_TEMAS_MES);
    aba.appendRow(['Data', 'Número', 'Tema', 'Orador', 'Congregação', 'Status']);
  }

  const novasLinhas = dadosArranjo.itens.map(function(item, indice) {
    const dataAtribuida = datasReuniao[indice] || datasReuniao[datasReuniao.length - 1];
    return [dataAtribuida, item.numero || '', item.tema || '', item.orador || '', dadosArranjo.congregacaoVisitante || '', 'Recebendo'];
  });
  aba.getRange(aba.getLastRow() + 1, 1, novasLinhas.length, 6).setValues(novasLinhas);
  return { sucesso: true, quantidade: novasLinhas.length };
}

/*************************************************
 * ATUALIZAR REALIZAÇÃO NA ABA TEMAS
 *************************************************/

function salvarDataRealizacaoNaAbaTemas(dados) {
  if (!dados || !dados.numero || !dados.data) {
    throw new Error('Número do tema e data são obrigatórios.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaTemas = ss.getSheetByName(ABA_TEMAS);
  if (!abaTemas) throw new Error('A aba "Temas" não foi encontrada.');

  const ultimaLinha = abaTemas.getLastRow();
  if (ultimaLinha < 2) throw new Error('Nenhum tema encontrado na aba Temas.');

  const dataObjeto = converterData(dados.data);
  if (!dataObjeto || isNaN(dataObjeto.getTime())) throw new Error('Data inválida informada.');

  const anoRealizacao = dataObjeto.getFullYear();
  const ultimaColuna = Math.min(10, abaTemas.getLastColumn());
  const cabecalhos = abaTemas.getRange(1, 1, 1, ultimaColuna).getValues()[0];
  let colunaAnoIndex = -1;

  for (let c = 0; c < cabecalhos.length; c++) {
    if (String(cabecalhos[c] || '').indexOf(String(anoRealizacao)) !== -1) {
      colunaAnoIndex = c + 1;
      break;
    }
  }
  if (colunaAnoIndex === -1) {
    throw new Error('Não foi encontrada uma coluna para o ano ' + anoRealizacao + ' na aba Temas.');
  }

  const numerosTemas = abaTemas.getRange(2, 1, ultimaLinha - 1, 1).getValues();
  const numeroProcurado = String(dados.numero).trim().toLowerCase();
  let linhaEncontrada = -1;

  for (let i = 0; i < numerosTemas.length; i++) {
    if (String(numerosTemas[i][0] || '').trim().toLowerCase() === numeroProcurado) {
      linhaEncontrada = i + 2;
      break;
    }
  }
  if (linhaEncontrada === -1) {
    throw new Error('O tema número ' + dados.numero + ' não foi encontrado na aba Temas.');
  }

  abaTemas.getRange(linhaEncontrada, colunaAnoIndex).setValue(dataObjeto);
  return {
    sucesso: true,
    mensagem: 'Data ' + formatarData(dataObjeto) + ' registrada com sucesso para o Tema nº ' + dados.numero + '!'
  };
}

/*************************************************
 * ORADORES LOCAIS (TEMAS LOCAIS)
 *************************************************/

function obterAbaTemasLocais_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaExata = ss.getSheetByName(ABA_TEMAS_LOCAIS) || ss.getSheetByName('Temas Locais');
  if (abaExata) return abaExata;
  const normalizar = function(texto) {
    return String(texto || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  };
  const alvo = normalizar(ABA_TEMAS_LOCAIS);
  return ss.getSheets().find(function(aba) { return normalizar(aba.getName()) === alvo; }) || null;
}

function mapearColunasTemasLocais_(aba) {
  const ultimaColuna = Math.max(aba.getLastColumn(), 6);
  const cabecalhos = aba.getRange(1, 1, 1, ultimaColuna).getDisplayValues()[0].map(function(v) {
    return String(v || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
  });
  const localizar = function(predicado) {
    const idx = cabecalhos.findIndex(predicado);
    return idx >= 0 ? idx + 1 : 0;
  };
  let nome = localizar(function(h) { return h.includes('orador') || h === 'nome' || h.startsWith('nome '); });
  let numero = localizar(function(h) { return h.includes('numero') || h.startsWith('n do ') || h === 'n'; });
  let tema = localizar(function(h) { return h.includes('tema') && !h.includes('numero'); });
  if (!nome && cabecalhos[2] && cabecalhos[2].includes('orador')) {
    nome = 3;
    if (!numero) numero = 1;
    if (!tema) tema = 2;
  }
  return {
    nome: nome || 1,
    tema: tema || 2,
    numero: numero || 3,
    data: localizar(function(h) { return h.includes('data'); }) || 4,
    telefone: localizar(function(h) { return h.includes('telefone') || h.includes('celular'); }) || 5,
    observacao: localizar(function(h) { return h.includes('observacao') || h.includes('anotacao'); }) || 6
  };
}

function consultarTemasLocaisTelaBackend(valorMes) {
  const abaLocais = obterAbaTemasLocais_();
  const ultimaLinha = abaLocais ? abaLocais.getLastRow() : 0;
  const gruposOradores = {};
  const temasPorNumero = {};
  const temasDisponiveis = [];

  const abaTemas = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_TEMAS);
  if (abaTemas && abaTemas.getLastRow() >= 2) {
    abaTemas.getRange(2, 1, abaTemas.getLastRow() - 1, 2).getDisplayValues().forEach(function(reg) {
      const numero = String(reg[0] || '').trim();
      const tema = String(reg[1] || '').trim();
      if (numero) {
        temasPorNumero[numero.toLowerCase()] = tema;
        temasDisponiveis.push({ numero: numero, tema: tema });
      }
    });
  }

  if (ultimaLinha >= 2) {
    const colunas = mapearColunasTemasLocais_(abaLocais);
    const dados = abaLocais.getRange(2, 1, ultimaLinha - 1, abaLocais.getLastColumn()).getValues();
    dados.forEach(function(linha, idx) {
      const nome = String(linha[colunas.nome - 1] || '').trim();
      if (!nome) return;
      const chave = nome.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
      if (!gruposOradores[chave]) {
        gruposOradores[chave] = {
          linha: idx + 2,
          nome: nome,
          telefone: String(linha[colunas.telefone - 1] || '').trim(),
          observacao: String(linha[colunas.observacao - 1] || '').trim(),
          temas: []
        };
      }
      const grupo = gruposOradores[chave];
      if (!grupo.telefone) grupo.telefone = String(linha[colunas.telefone - 1] || '').trim();
      if (!grupo.observacao) grupo.observacao = String(linha[colunas.observacao - 1] || '').trim();

      const numero = String(linha[colunas.numero - 1] || '').trim();
      const temaCadastrado = String(linha[colunas.tema - 1] || '').trim();
      if (!numero && !temaCadastrado) return;
      const tema = (numero && temasPorNumero[numero.toLowerCase()]) || temaCadastrado;
      const chaveTema = numero.toLowerCase() + '|' + tema.toLowerCase();
      if (grupo.temas.some(function(i) { return i.chave === chaveTema; })) return;
      grupo.temas.push({ linha: idx + 2, numero: numero, tema: tema, chave: chaveTema });
    });
  }

  const oradores = Object.keys(gruposOradores).map(function(chave) {
    const g = gruposOradores[chave];
    g.temas.forEach(function(i) { delete i.chave; });
    return g;
  }).sort(function(a, b) { return a.nome.localeCompare(b.nome, 'pt-BR'); });

  const infoArranjo = { congregacao: 'Não definida', endereco: 'Não informado', localizacao: '', diaReuniao: '' };
  if (valorMes) {
    const programacao = consultarTrocaTemasPorMes(valorMes);
    if (programacao.length > 0) {
      infoArranjo.congregacao = programacao[0].congregacao || 'Não definida';
      infoArranjo.endereco = programacao[0].endereco || 'Endereço não informado';
      infoArranjo.localizacao = programacao[0].localizacao || '';
      infoArranjo.diaReuniao = programacao[0].diaReuniao || '';
    }
  }

  return { oradores: oradores, temasDisponiveis: temasDisponiveis, arranjo: infoArranjo };
}

function salvarListaOradoresLocaisCompletos(dadosLista) {
  if (!dadosLista || !Array.isArray(dadosLista.itens)) throw new Error('Nenhum dado informado.');
  const aba = obterAbaTemasLocais_();
  if (!aba) throw new Error('A aba "Temas Locais" não foi encontrada.');
  const colunas = mapearColunasTemasLocais_(aba);
  const ultimaColuna = Math.max(aba.getLastColumn(), 6);

  dadosLista.itens.forEach(function(item) {
    const dataObj = item.data ? converterData(item.data) : null;
    const nome = String(item.nome || '').trim();
    const numero = String(item.numero || '').trim();
    const tema = String(item.tema || '').trim();
    if (!nome && !numero && !tema) return;

    if (item.linha) {
      const lNum = Number(item.linha);
      if (lNum >= 2 && lNum <= aba.getLastRow()) {
        if (dataObj) aba.getRange(lNum, colunas.data).setValue(dataObj);
        if (nome) aba.getRange(lNum, colunas.nome).setValue(nome);
        if (numero) aba.getRange(lNum, colunas.numero).setValue(numero);
        if (tema) aba.getRange(lNum, colunas.tema).setValue(tema);
      }
    } else {
      const novaLinha = Array(ultimaColuna).fill('');
      novaLinha[colunas.nome - 1] = nome;
      novaLinha[colunas.numero - 1] = numero;
      novaLinha[colunas.tema - 1] = tema;
      if (dataObj) novaLinha[colunas.data - 1] = dataObj;
      aba.appendRow(novaLinha);
    }
  });
  return { sucesso: true };
}

function salvarOradorLocal(dados) {
  if (!dados) throw new Error('Nenhum dado informado.');
  const nome = String(dados.nome || '').trim();
  if (!nome) throw new Error('Informe o nome do orador local.');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const abaTemas = ss.getSheetByName(ABA_TEMAS);
  if (!abaTemas || abaTemas.getLastRow() < 2) throw new Error('A aba "' + ABA_TEMAS + '" não contém temas cadastrados.');

  const catalogoTemas = {};
  abaTemas.getRange(2, 1, abaTemas.getLastRow() - 1, 2).getDisplayValues().forEach(function(reg) {
    const numero = String(reg[0] || '').trim();
    if (numero) catalogoTemas[numero.toLowerCase()] = { numero: numero, tema: String(reg[1] || '').trim() };
  });

  const temasNovos = (Array.isArray(dados.temas) ? dados.temas : []).map(function(v) {
    const chave = String(v || '').trim().toLowerCase();
    if (!chave || !catalogoTemas[chave]) throw new Error('Um dos números de tema selecionados não existe na aba "' + ABA_TEMAS + '".');
    return catalogoTemas[chave];
  });
  if (!dados.linha && !temasNovos.length) throw new Error('Selecione pelo menos um tema para cadastrar o orador.');

  let aba = obterAbaTemasLocais_();
  if (!aba) {
    aba = ss.insertSheet(ABA_TEMAS_LOCAIS);
    aba.appendRow(['Nome', 'Tema Definido', 'Número do Tema', 'Data Realização', 'Telefone', 'Observação']);
  }
  const colunas = mapearColunasTemasLocais_(aba);
  const normalizarNome = function(v) { return String(v || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); };
  const normalizarNum = function(v) { return String(v || '').trim().toLowerCase(); };

  const linha = Number(dados.linha);
  if (linha && linha >= 2 && linha <= aba.getLastRow()) {
    const nomeAnterior = normalizarNome(aba.getRange(linha, colunas.nome).getValue());
    for (let atual = 2; atual <= aba.getLastRow(); atual++) {
      if (normalizarNome(aba.getRange(atual, colunas.nome).getValue()) === nomeAnterior) {
        aba.getRange(atual, colunas.nome).setValue(nome);
      }
    }
  }

  const nomeNormalizado = normalizarNome(nome);
  const numerosExistentes = {};
  if (aba.getLastRow() >= 2) {
    aba.getRange(2, 1, aba.getLastRow() - 1, aba.getLastColumn()).getValues().forEach(function(reg) {
      if (normalizarNome(reg[colunas.nome - 1]) !== nomeNormalizado) return;
      const num = normalizarNum(reg[colunas.numero - 1]);
      if (num) numerosExistentes[num] = true;
    });
  }

  const ultimaColuna = Math.max(aba.getLastColumn(), colunas.nome, colunas.tema, colunas.numero, colunas.data);
  temasNovos.forEach(function(item) {
    const chave = normalizarNum(item.numero);
    if (numerosExistentes[chave]) return;
    const novaLinha = Array(ultimaColuna).fill('');
    novaLinha[colunas.nome - 1] = nome;
    novaLinha[colunas.tema - 1] = item.tema;
    novaLinha[colunas.numero - 1] = item.numero;
    aba.appendRow(novaLinha);
    numerosExistentes[chave] = true;
  });
  return { sucesso: true };
}

function excluirOradorLocal(linha) {
  const aba = obterAbaTemasLocais_();
  const linhaNum = Number(linha);
  if (!aba) throw new Error('A aba "Temas Locais" não foi encontrada.');
  if (linhaNum < 2 || linhaNum > aba.getLastRow()) throw new Error('Cadastro de orador inválido.');

  const colunas = mapearColunasTemasLocais_(aba);
  const normalizarNome = function(v) { return String(v || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim(); };
  const nome = normalizarNome(aba.getRange(linhaNum, colunas.nome).getValue());
  for (let atual = aba.getLastRow(); atual >= 2; atual--) {
    if (normalizarNome(aba.getRange(atual, colunas.nome).getValue()) === nome) {
      aba.deleteRow(atual);
    }
  }
  return { sucesso: true };
}

/*************************************************
 * FUNÇÕES AUXILIARES
 *************************************************/

function normalizarStatus(valor) {
  const status = String(valor || '').trim().toLowerCase();
  if (status === 'recebendo') return 'Recebendo';
  if (status === 'enviando') return 'Enviando';
  return '';
}

function extrairAno(valor) {
  const m = String(valor || '').match(/(20\d{2})/);
  return m ? Number(m[1]) : null;
}

function obterAnoColunaTemas(indiceZeroBased) {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_TEMAS);
  if (!aba) return null;
  return extrairAno(aba.getRange(1, indiceZeroBased + 1).getValue());
}

function converterDataMesAno(valor, ano) {
  if (valor === '' || valor === null || valor === undefined || !ano) return null;
  let dia = null, mes = null;
  if (valor instanceof Date && !isNaN(valor.getTime())) {
    dia = valor.getDate();
    mes = valor.getMonth();
  } else if (typeof valor === 'string') {
    const p = valor.trim().match(/^(\d{1,2})[\/\-](\d{1,2})(?:[\/\-]\d{2,4})?$/);
    if (p) {
      dia = Number(p[1]);
      mes = Number(p[2]) - 1;
    } else {
      const d = converterData(valor);
      if (d) { dia = d.getDate(); mes = d.getMonth(); }
    }
  } else if (typeof valor === 'number') {
    const d = converterData(valor);
    if (d) { dia = d.getDate(); mes = d.getMonth(); }
  }
  if (dia === null || mes === null) return null;
  const data = new Date(ano, mes, dia);
  return (data.getFullYear() === Number(ano) && data.getMonth() === mes && data.getDate() === dia) ? data : null;
}

function converterData(valor) {
  if (valor instanceof Date && !isNaN(valor.getTime())) return valor;
  if (typeof valor === 'number') return new Date(Math.round((valor - 25569) * 86400 * 1000));
  if (typeof valor === 'string') {
    const texto = valor.trim();
    if (!texto) return null;
    if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(texto)) {
      const p = texto.split('-');
      return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
    }
    if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(texto)) {
      const p = texto.split('/');
      return new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0]));
    }
  }
  return null;
}

function formatarData(data) {
  const d = converterData(data);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy') : '';
}

function formatarDataISO(data) {
  const d = converterData(data);
  return d ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
}

function formatarDataInput(data) {
  return formatarDataISO(data);
}

function formatarMes(data) {
  const meses = ['Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho', 'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'];
  return meses[data.getMonth()] + ' ' + data.getFullYear();
}

function formatarMesValor(data) {
  return data.getFullYear() + '-' + String(data.getMonth() + 1).padStart(2, '0');
}
