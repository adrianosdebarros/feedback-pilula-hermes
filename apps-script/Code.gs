/**
 * Recebe os formulários de feedback e grava uma linha por resposta.
 * Cada formulário usa uma aba com o nome dele. A linha 1 da aba define os campos aceitos.
 * Para um formulário novo: crie a aba, preencha a linha 1 e use o nome da aba no campo "formulario".
 *
 * @OnlyCurrentDoc
 */
const MAX_CARACTERES = 5000;

function doPost(e) {
  const campos = (e && e.parameters) || {};
  const valor = (nome) => (campos[nome] || []).join(', ').trim().slice(0, MAX_CARACTERES);

  // Campo invisível: só robô preenche. Finge sucesso e não grava.
  if (valor('_gotcha')) return responder({ ok: true });

  const trava = LockService.getScriptLock();
  try {
    trava.waitLock(20000);
    const aba = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(valor('formulario'));
    if (!aba) return responder({ ok: false, erro: 'formulario desconhecido' });

    const cabecalho = aba.getRange(1, 1, 1, aba.getLastColumn()).getValues()[0];
    const respostas = cabecalho.slice(1).map((nome) => valor(nome));
    if (!respostas.some(Boolean)) return responder({ ok: false, erro: 'resposta vazia' });

    aba.appendRow([new Date()].concat(respostas.map(semFormula)));
    return responder({ ok: true });
  } catch (erro) {
    console.error(erro);
    return responder({ ok: false, erro: 'falha ao gravar' });
  } finally {
    trava.releaseLock();
  }
}

// Texto que começa com = + - @ viraria fórmula na planilha.
function semFormula(texto) {
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

function responder(dados) {
  return ContentService.createTextOutput(JSON.stringify(dados))
    .setMimeType(ContentService.MimeType.JSON);
}
