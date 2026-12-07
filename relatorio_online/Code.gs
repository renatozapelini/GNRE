/**
 * Relatório mensal online do Emissor de Guias (GNRE).
 *
 * Cole este código em https://script.google.com (Novo projeto), troque o
 * TOKEN, publique como Aplicativo da Web (executar como: eu; acesso: qualquer
 * pessoa) e coloque a URL /exec e o mesmo token no app, em
 * SISTEMA > Relatório mensal (online).
 *
 * A primeira planilha é criada sozinha no seu Drive no primeiro acesso, com o
 * nome "Guias-ano" (ex.: Guias-2026); cada mês fica na sua própria aba (ex.: 12-2026)
 * e, quando vira o ano, nasce uma planilha nova para o ano seguinte.
 * Ela fica privada; o Web App só devolve os dados com o token. Guarda apenas:
 * id opaco, data, UF, CT-e, valor da guia, valor da mercadoria, valor do CT-e,
 * ambiente e computador.
 */

const TOKEN = 'TROQUE-ESTE-TOKEN';
const NOME_PLANILHA = 'Guias';
const ABA_LEGADA = 'guias';
const CABECALHO = ['id', 'data', 'uf', 'cte', 'valor', 'ambiente', 'computador', 'recebido_em', 'valor_mercadoria', 'valor_cte'];
const LIMITE_LOTE = 500;

function fuso_() {
  return Session.getScriptTimeZone();
}

function ano_atual_() {
  return Number(Utilities.formatDate(new Date(), fuso_(), 'yyyy'));
}

function nome_mes_(data) {
  const mes = String(data || '').slice(5, 7);
  const ano = String(data || '').slice(0, 4);
  return mes && ano ? mes + '-' + ano : '';
}

function abrir_planilha_(id) {
  if (!id) { return null; }
  try { return SpreadsheetApp.openById(id); } catch (erro) { return null; }
}

function planilha_do_ano_(props, ano) {
  const chave = 'planilha_id_' + ano;
  let livro = abrir_planilha_(props.getProperty(chave));
  if (!livro && props.getProperty('esquema_ano') !== 'sim') {
    // Adota a planilha do esquema antigo (uma só) para o ano atual.
    livro = abrir_planilha_(props.getProperty('planilha_id'));
    if (livro) { livro.rename(NOME_PLANILHA + '-' + ano); }
  }
  if (!livro) {
    livro = SpreadsheetApp.create(NOME_PLANILHA + '-' + ano);
  }
  props.setProperty(chave, livro.getId());
  return livro;
}

function planilha_() {
  const props = PropertiesService.getScriptProperties();
  const ano = ano_atual_();
  const livro = planilha_do_ano_(props, ano);
  if (props.getProperty('esquema_ano') !== 'sim') {
    migrar_abas_antigas_(livro, props);
    renomear_abas_mes_(livro);
    const legada = livro.getSheetByName(ABA_LEGADA);
    if (legada && legada.getLastRow() <= 1) {
      try { livro.deleteSheet(legada); } catch (erro) { /* fica a aba vazia */ }
    }
    props.setProperty('esquema_ano', 'sim');
  }
  return { livro: livro, ano: ano };
}

function autorizar() {
  // Executar uma vez no editor para conceder as permissões e criar a planilha.
  return planilha_().livro.getUrl();
}

function resposta_(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}

function token_ok_(recebido) {
  return String(recebido || '') === TOKEN;
}

function data_iso_(valor, fuso) {
  if (valor instanceof Date) {
    return Utilities.formatDate(valor, fuso, 'yyyy-MM-dd');
  }
  return String(valor || '').trim().slice(0, 10);
}

function aba_do_mes_(livro, mes) {
  let aba = livro.getSheetByName(mes);
  if (!aba) { aba = livro.insertSheet(mes); }
  if (aba.getMaxColumns() < CABECALHO.length) {
    aba.insertColumnsAfter(aba.getMaxColumns(), CABECALHO.length - aba.getMaxColumns());
  }
  if (aba.getLastRow() === 0) {
    aba.appendRow(CABECALHO);
    aba.setFrozenRows(1);
  } else {
    const atual = aba.getRange(1, 1, 1, CABECALHO.length).getValues()[0];
    if (String(atual[0] || '') !== CABECALHO[0]) {
      aba.getRange(1, 1, 1, CABECALHO.length).setValues([CABECALHO]);
    }
  }
  return aba;
}

function migrar_abas_antigas_(livro, props) {
  if (props.getProperty('abas_por_mes') === 'sim') { return; }
  const legada = livro.getSheetByName(ABA_LEGADA);
  if (!legada || legada.getLastRow() <= 1) {
    props.setProperty('abas_por_mes', 'sim');
    return;
  }
  const fuso = fuso_();
  const colunas = Math.max(legada.getLastColumn(), 8);
  const linhas = legada.getRange(2, 1, legada.getLastRow() - 1, colunas).getValues();
  const grupos = {};
  for (const linha of linhas) {
    const data = data_iso_(linha[1], fuso);
    const mes = nome_mes_(data);
    if (!mes) { continue; }
    (grupos[mes] = grupos[mes] || []).push([
      linha[0], data, linha[2], linha[3], linha[4],
      linha[5], linha[6], linha[7], '', '',
    ]);
  }
  for (const mes of Object.keys(grupos)) {
    const aba = aba_do_mes_(livro, mes);
    const existentes = new Set();
    if (aba.getLastRow() > 1) {
      for (const chave of aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues()) {
        existentes.add(String(chave[0]));
      }
    }
    const novas = grupos[mes].filter(function (linha) {
      return !existentes.has(String(linha[0]));
    });
    if (novas.length) {
      aba.getRange(aba.getLastRow() + 1, 1, novas.length, CABECALHO.length)
        .setValues(novas);
    }
  }
  legada.getRange(2, 1, legada.getLastRow() - 1, legada.getLastColumn()).clearContent();
  props.setProperty('abas_por_mes', 'sim');
}

function renomear_abas_mes_(livro) {
  for (const aba of livro.getSheets()) {
    const achado = aba.getName().match(/^(\d{4})-(\d{2})$/);
    if (achado) { aba.setName(achado[2] + '-' + achado[1]); }
  }
}

function limpar_homologacao_(livro) {
  // Guias de homologação não pertencem a nenhum relatório: apaga se alguma
  // tiver entrado (coluna F = ambiente '2').
  for (const aba of livro.getSheets()) {
    if (!/^\d{2}-\d{4}$/.test(aba.getName())) { continue; }
    const ultima = aba.getLastRow();
    if (ultima <= 1) { continue; }
    const valores = aba.getRange(2, 6, ultima - 1, 1).getValues();
    for (let i = valores.length - 1; i >= 0; i--) {
      if (String(valores[i][0]) === '2') { aba.deleteRow(i + 2); }
    }
  }
}

function doPost(evento) {
  const trava = LockService.getScriptLock();
  try {
    trava.waitLock(30000);
  } catch (erro) {
    return resposta_({ ok: false, erro: 'Planilha ocupada; tente de novo.' });
  }
  try {
    const corpo = JSON.parse((evento.postData && evento.postData.contents) || '{}');
    if (!token_ok_(corpo.token)) {
      return resposta_({ ok: false, erro: 'token inválido' });
    }
    const itens = Array.isArray(corpo.registros) ? corpo.registros.slice(0, LIMITE_LOTE) : [];
    planilha_();
    const props = PropertiesService.getScriptProperties();
    const agora = new Date();
    let inseridos = 0;
    let atualizados = 0;
    let ignorados = 0;
    const porAno = {};
    for (const item of itens) {
      const ambiente = String(item.ambiente || '');
      if (ambiente && ambiente !== '1') { ignorados++; continue; }
      const data = String(item.data || '').slice(0, 10);
      const ano = data.slice(0, 4);
      if (!ano) { ignorados++; continue; }
      (porAno[ano] = porAno[ano] || []).push(item);
    }
    for (const ano of Object.keys(porAno)) {
      const livro = Number(ano) === ano_atual_()
        ? planilha_().livro
        : planilha_do_ano_(props, ano);
      limpar_homologacao_(livro);
      const porMes = {};
      for (const item of porAno[ano]) {
        const mes = nome_mes_(item.data);
        (porMes[mes] = porMes[mes] || []).push(item);
      }
      for (const mes of Object.keys(porMes)) {
        const aba = aba_do_mes_(livro, mes);
        const mapa = new Map();
        if (aba.getLastRow() > 1) {
          const ids = aba.getRange(2, 1, aba.getLastRow() - 1, 1).getValues();
          for (let i = 0; i < ids.length; i++) { mapa.set(String(ids[i][0]), i + 2); }
        }
        const novas = [];
        for (const item of porMes[mes]) {
          const id = String(item.id || '').slice(0, 40);
          if (!id) { ignorados++; continue; }
          const mercadoria = Number(item.valor_mercadoria || 0);
          const valorCte = Number(item.valor_cte || 0);
          if (mapa.has(id)) {
            const linha = mapa.get(id);
            if (mercadoria > 0 || valorCte > 0) {
              aba.getRange(linha, 9, 1, 2).setValues([[mercadoria || '', valorCte || '']]);
              atualizados++;
            } else {
              ignorados++;
            }
            continue;
          }
          mapa.set(id, -1);
          novas.push([
            id,
            String(item.data || '').slice(0, 10),
            String(item.uf || ''),
            String(item.cte || ''),
            Number(item.valor || 0),
            String(item.ambiente || ''),
            String(item.computador || ''),
            agora,
            mercadoria || '',
            valorCte || '',
          ]);
        }
        if (novas.length) {
          aba.getRange(aba.getLastRow() + 1, 1, novas.length, CABECALHO.length)
            .setValues(novas);
          inseridos += novas.length;
        }
      }
    }
    return resposta_({
      ok: true,
      inseridos: inseridos,
      atualizados: atualizados,
      ignorados: ignorados,
      planilha: planilha_().livro.getUrl(),
    });
  } catch (erro) {
    return resposta_({ ok: false, erro: String(erro) });
  } finally {
    trava.releaseLock();
  }
}

function doGet(evento) {
  const parametros = evento.parameter || {};
  if (!token_ok_(parametros.token)) {
    return resposta_({ ok: false, erro: 'token inválido' });
  }
  try {
    if (parametros.acao === 'ping') {
      const { livro } = planilha_();
      limpar_homologacao_(livro);
      return resposta_({ ok: true, planilha: livro.getUrl() });
    }
    if (parametros.acao !== 'relatorio') {
      return resposta_({ ok: false, erro: 'ação desconhecida' });
    }
    const principal = planilha_();
    const props = PropertiesService.getScriptProperties();
    const de = String(parametros.de || '');
    const ate = String(parametros.ate || '');
    const ambiente = String(parametros.ambiente || '');
    const fuso = fuso_();
    const anos = [];
    if (de && ate) {
      const inicio = Number(de.slice(0, 4));
      const fim = Number(ate.slice(0, 4));
      if (inicio && fim) {
        for (let ano = inicio; ano <= fim; ano++) { anos.push(ano); }
      }
    }
    if (!anos.length) { anos.push(principal.ano); }
    const registros = [];
    for (const ano of anos) {
      const livro = ano === principal.ano
        ? principal.livro
        : abrir_planilha_(props.getProperty('planilha_id_' + ano));
      if (!livro) { continue; }
      for (const aba of livro.getSheets()) {
        if (!/^\d{2}-\d{4}$/.test(aba.getName())) { continue; }
        if (aba.getLastRow() <= 1) { continue; }
        const colunas = Math.max(aba.getMaxColumns(), CABECALHO.length);
        const linhas = aba.getRange(2, 1, aba.getLastRow() - 1, colunas).getValues();
        for (const linha of linhas) {
          const data = data_iso_(linha[1], fuso);
          if (!data) { continue; }
          if (de && data < de) { continue; }
          if (ate && data > ate) { continue; }
          if (ambiente && String(linha[5]) !== ambiente) { continue; }
          registros.push({
            id: String(linha[0]),
            data: data,
            uf: String(linha[2] || ''),
            cte: String(linha[3] || ''),
            valor: Number(linha[4] || 0),
            ambiente: String(linha[5] || ''),
            computador: String(linha[6] || ''),
            valor_mercadoria: Number(linha[8] || 0),
            valor_cte: Number(linha[9] || 0),
          });
        }
      }
    }
    return resposta_({
      ok: true,
      total: registros.length,
      planilha: principal.livro.getUrl(),
      registros: registros,
    });
  } catch (erro) {
    return resposta_({ ok: false, erro: String(erro) });
  }
}
