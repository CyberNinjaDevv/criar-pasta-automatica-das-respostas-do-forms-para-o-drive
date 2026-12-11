const CONFIG = {
  PASTA_DESTINO_ID: '1VC15VmXahjpczgLS0wTC1Xwi2g7F6HbU',
  NOME_ARQUIVO_DADOS: 'Dados do candidato.txt',
  COLUNA_NOME: 3, // Coluna C
};

// A ordem define a linha de cada campo no arquivo de texto (coluna, rótulo).
const CAMPOS_TEXTO = [
  [2, 'Endereço de e-mail'],
  [3, 'Nome completo'],
  [4, 'Função'],
  [5, 'Região'],
  [6, 'Telefone para contato'],
  [16, 'Tipo de conta'],
  [17, 'Chave PIX'],
  [18, 'Possui dependentes menores de 21 anos'],
];

// (coluna, título do arquivo)
const CAMPOS_ANEXO = [
  [7, 'Curriculum atualizado'],
  [8, 'Documento de Identificação'],
  [9, 'CPF'],
  [10, 'Carteira do Coren'],
  [11, 'Certidão Única do Coren'],
  [12, 'Diploma'],
  [13, 'Comp de endereço'],
  [14, 'CTPS'],
  [15, 'Dados Bancários'],
  [19, 'Certidão de nascimento e CPF do dependente'],
  [20, 'Certidão de casamento'],
];

/** Acionador: Da planilha > Ao enviar formulário. */
function processarRespostaFormulario(e) {
  if (!e || !e.range) {
    throw new Error('Execute esta função pelo acionador "Ao enviar formulário".');
  }
  executar_(e.range.getSheet(), e.range.getRow(), false);
}

/** Teste manual: processa a última linha da primeira aba. */
function testarUltimaLinha() {
  const aba = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
  executar_(aba, aba.getLastRow(), true);
}

/** Rode uma vez para criar o acionador automaticamente. */
function instalarAcionador() {
  const existe = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'processarRespostaFormulario';
  });
  if (!existe) {
    ScriptApp.newTrigger('processarRespostaFormulario')
      .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
      .onFormSubmit()
      .create();
  }
}

function executar_(planilha, linha, ignorarMarcacao) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    const chave = 'processado:' + planilha.getParent().getId() + ':' + planilha.getSheetId() + ':' + linha;
    if (!ignorarMarcacao && props.getProperty(chave)) return;

    const valores = planilha.getRange(linha, 1, 1, 20).getDisplayValues()[0];
    const nome = String(valores[CONFIG.COLUNA_NOME - 1]).trim();
    if (!nome) throw new Error('Coluna C vazia na linha ' + linha + '.');

    const pasta = criarPastaCandidato_(nome);

    const texto = CAMPOS_TEXTO.map(function (c) {
      return c[1] + ': ' + String(valores[c[0] - 1]).trim();
    }).join('\n');
    pasta.createFile(CONFIG.NOME_ARQUIVO_DADOS, texto, MimeType.PLAIN_TEXT);

    CAMPOS_ANEXO.forEach(function (c) {
      salvarAnexos_(pasta, c[1], valores[c[0] - 1]);
    });

    props.setProperty(chave, new Date().toISOString());
  } finally {
    lock.releaseLock();
  }
}

function criarPastaCandidato_(nome) {
  const raiz = DriveApp.getFolderById(CONFIG.PASTA_DESTINO_ID);
  const base = limparNome_(nome);
  let nomeFinal = base;
  let n = 1;
  while (raiz.getFoldersByName(nomeFinal).hasNext()) {
    n++;
    nomeFinal = base + ' (' + n + ')';
  }
  return raiz.createFolder(nomeFinal);
}

function salvarAnexos_(pasta, titulo, valorCelula) {
  const ids = extrairIds_(valorCelula);
  ids.forEach(function (id, i) {
    try {
      const arquivo = DriveApp.getFileById(id);
      const numero = ids.length > 1 ? ' ' + (i + 1) : '';
      const nomeFinal = titulo + numero + extrairExtensao_(arquivo.getName());
      try {
        arquivo.setName(nomeFinal);
        arquivo.moveTo(pasta);
      } catch (semPermissao) {
        arquivo.makeCopy(nomeFinal, pasta); // plano B: copia se não puder mover
      }
    } catch (erro) {
      console.error('Falha em "' + titulo + '" (id ' + id + '): ' + erro);
    }
  });
}

function extrairIds_(texto) {
  const ids = [];
  const regex = /(?:[?&]id=|\/d\/)([-\w]+)/g;
  let m;
  while ((m = regex.exec(String(texto))) !== null) {
    if (ids.indexOf(m[1]) === -1) ids.push(m[1]);
  }
  return ids;
}

function extrairExtensao_(nome) {
  const i = nome.lastIndexOf('.');
  return i > 0 ? nome.substring(i) : '';
}

function limparNome_(nome) {
  return String(nome).replace(/[\\/:*?"<>|]/g, '-').trim().substring(0, 150);
}