/**
 * ============================================================================
 *  Organizador de Respostas do Google Forms -> Google Drive
 * ============================================================================
 *  Script vinculado ao Google Forms (Extensões > Apps Script).
 *  A cada nova resposta:
 *   1. Usa a pasta PASTA_RAIZ_ID (opcionalmente cria/reusa SUBPASTA_NOME
 *      dentro dela).
 *   2. Cria pasta com o nome do candidato dentro da pasta acima.
 *   3. Trata duplicidade de nomes: \"Nome\", \"Nome (2)\"...
 *   4. Gera .txt para respostas de texto/múltipla escolha.
 *   5. Copia os anexos renomeando conforme regras.
 *
 *  INSTALAÇÃO:
 *   1) Abra o Google Forms.
 *   2) Menu (⋮) > Editor de scripts.
 *   3) Cole este arquivo em \"Código.gs\" e salve.
 *   4) Ajuste PASTA_RAIZ_ID / SUBPASTA_NOME conforme necessário.
 *   5) Rode `criarGatilho` UMA VEZ para instalar o trigger (se ainda não fez).
 * ============================================================================
 */

// >>>>>>>>>>>>>>>>>>>>>>>>>>>>>> CONFIGURAÇÃO <<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<
// ID da pasta onde os candidatos serão salvos.
// Pode ser o ID de qualquer pasta do seu Drive, ou 'root' para o Meu Drive.
const PASTA_RAIZ_ID = '1wQEmyhqOS1wXVv5CZWgjqfeuBFjJeYhZ';

// Se quiser criar uma subpasta dentro de PASTA_RAIZ_ID, informe o nome aqui.
// Deixe '' (vazio) para usar PASTA_RAIZ_ID diretamente como destino.
const SUBPASTA_NOME = '';
// <<<<<<<<<<<<<<<<<<<<<<<<<<<<<< /CONFIGURAÇÃO >>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>

/**
 * Regras (título da pergunta -> tratamento).
 * `match` é comparado sem acentos, minúsculo, por substring.
 *  tipo:
 *   - 'txt'         : cria .txt com o conteúdo da resposta
 *   - 'txt_regiao'  : .txt com o texto mapeado conforme a opção
 *   - 'anexo'       : copia o(s) arquivo(s) renomeando
 */
const REGRAS = [
  { match: 'numero para contato',       tipo: 'txt',        fileName: 'Numero para contato' },
  { match: 'e-mail atualizado',         tipo: 'txt',        fileName: 'E-mail atualizado' },
  { match: 'curriculo atualizado',      tipo: 'anexo',      fileName: 'Currículo atualizado' },
  { match: 'escolha sua regiao',        tipo: 'txt_regiao', fileName: 'Escolha sua regiao' },
  { match: 'carteira identidade',       tipo: 'anexo',      fileName: 'Carteira Identidade RG - ou CNH (frente e verso)' },
  { match: 'cadastro pessoa fisica',    tipo: 'anexo',      fileName: 'Cadastro Pessoa Fisica - CPF' },
  { match: 'coren',                     tipo: 'anexo',      fileName: 'Carteira do Coren-PR regular' },
  { match: 'diploma',                   tipo: 'anexo',      fileName: 'Diploma (frente e verso)' },
  { match: 'comprovante de endereco',   tipo: 'anexo',      fileName: 'Comprovante de endereco' },
  { match: 'ctps',                      tipo: 'anexo',      fileName: 'CTPS Frente e verso (com numero do PIS)' },
  { match: 'dados bancarios',           tipo: 'anexo',      fileName: 'Dados bancarios' },
  { match: 'chave pix',                 tipo: 'txt',        fileName: 'Chave Pix' },
  { match: 'carteira de vacina',        tipo: 'anexo',      fileName: 'Carteira de vacina' },
  { match: 'cartao transporte',         tipo: 'anexo',      fileName: 'Cartao Transporte' },
  { match: 'utilizar vt',               tipo: 'txt',        fileName: 'Vai utilizar VT' },
  { match: 'certidao de casamento',     tipo: 'anexo',      fileName: 'Certidao de casamento - Uniao estavel ou divorcio' },
  { match: 'dependentes',               tipo: 'anexo',      fileName: 'Documentos dependentes' },
  { match: 'contato para recado',       tipo: 'txt',        fileName: 'Contato para recado' },
  // E-mail padrão do Forms costuma aparecer como \"E-mail\" simples. Deixamos por último
  // para não capturar antes de \"E-mail atualizado\".
  { match: 'e-mail',                    tipo: 'txt',        fileName: 'E-mail candidato' }
];

/**
 * Cria (uma única vez) o gatilho de envio do formulário.
 * Rode manualmente pela primeira vez, no editor do Apps Script.
 */
function criarGatilho() {
  const form = FormApp.getActiveForm();
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onFormSubmit') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('onFormSubmit')
    .forForm(form)
    .onFormSubmit()
    .create();
  Logger.log('Gatilho onFormSubmit criado com sucesso.');
}

/**
 * Handler principal - executado a cada envio do formulário.
 */
function onFormSubmit(e) {
  try {
    const formResponse = e.response;
    const itemResponses = formResponse.getItemResponses();
    const emailRespondente = safeGetEmail(formResponse);

    Logger.log('--- Nova resposta recebida ---');
    Logger.log('Total de itens: ' + itemResponses.length);

    // Nome do candidato (Coluna C)
    const nomeCandidato = obterNomeCandidato(itemResponses);
    if (!nomeCandidato) {
      Logger.log('ERRO: nome do candidato nao encontrado. Abortando.');
      return;
    }
    Logger.log('Nome do candidato: ' + nomeCandidato);

    // Pasta raiz -> (subpasta opcional) -> pasta do candidato
    const pastaRaiz = (PASTA_RAIZ_ID === 'root' || !PASTA_RAIZ_ID)
      ? DriveApp.getRootFolder()
      : DriveApp.getFolderById(PASTA_RAIZ_ID);
    Logger.log('Pasta raiz: ' + pastaRaiz.getName() + ' (id: ' + pastaRaiz.getId() + ')');

    const pastaBase = SUBPASTA_NOME
      ? obterOuCriarSubpasta(pastaRaiz, SUBPASTA_NOME)
      : pastaRaiz;
    if (SUBPASTA_NOME) {
      Logger.log('Subpasta: ' + pastaBase.getName());
    }

    const pastaCandidato = criarPastaUnica(pastaBase, nomeCandidato);
    Logger.log('Pasta do candidato criada: ' + pastaCandidato.getName() +
               ' (id: ' + pastaCandidato.getId() + ')');

    // E-mail padrao do Forms (Coluna B)
    if (emailRespondente) {
      criarTxtUnico(pastaCandidato, 'E-mail candidato', emailRespondente);
      Logger.log('E-mail do respondente gravado: ' + emailRespondente);
    }

    // Processa cada item
    itemResponses.forEach(itemResp => {
      const item = itemResp.getItem();
      const titulo = item.getTitle();
      let tipoItem = '';
      try { tipoItem = String(item.getType()); } catch (_) {}
      const regra = encontrarRegra(titulo);
      if (!regra) {
        Logger.log('[SEM REGRA] \"' + titulo + '\" (tipo: ' + tipoItem + ')');
        return;
      }
      Logger.log('[REGRA \"' + regra.match + '\" | ' + regra.tipo + '] item: \"' + titulo + '\" (tipo: ' + tipoItem + ')');
      processarItem(itemResp, regra, pastaCandidato);
    });

    Logger.log('--- Processamento concluido ---');
  } catch (err) {
    Logger.log('ERRO onFormSubmit: ' + err + ' | Stack: ' + err.stack);
    throw err;
  }
}

/* --------------------------------------------------------------------------
 *  Auxiliares
 * -------------------------------------------------------------------------- */

/** Remove acentos e coloca em minusculas para comparacao robusta. */
function normalize(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

function safeGetEmail(formResponse) {
  try {
    return formResponse.getRespondentEmail() || '';
  } catch (e) {
    return '';
  }
}

function obterNomeCandidato(itemResponses) {
  for (let i = 0; i < itemResponses.length; i++) {
    const titulo = normalize(itemResponses[i].getItem().getTitle());
    if (titulo.indexOf('nome completo') !== -1) {
      return String(itemResponses[i].getResponse() || '').trim();
    }
  }
  return '';
}

function encontrarRegra(tituloItem) {
  const alvo = normalize(tituloItem);
  if (alvo.indexOf('nome completo') !== -1) return null;
  for (let i = 0; i < REGRAS.length; i++) {
    if (alvo.indexOf(REGRAS[i].match) !== -1) {
      return REGRAS[i];
    }
  }
  return null;
}

function processarItem(itemResp, regra, pastaDestino) {
  const resposta = itemResp.getResponse();
  Logger.log('  resposta bruta: ' + JSON.stringify(resposta));
  if (resposta === null || resposta === '' ||
      (Array.isArray(resposta) && resposta.length === 0)) {
    Logger.log('  -> resposta vazia, ignorando.');
    return;
  }

  if (regra.tipo === 'txt') {
    criarTxtUnico(pastaDestino, regra.fileName, String(resposta));
    Logger.log('  -> txt criado: ' + regra.fileName);
    return;
  }

  if (regra.tipo === 'txt_regiao') {
    const texto = mapearRegiao(String(resposta));
    criarTxtUnico(pastaDestino, regra.fileName, texto);
    Logger.log('  -> txt regiao criado: ' + texto);
    return;
  }

  if (regra.tipo === 'anexo') {
    // Pode vir como array (varias fotos) ou string unica com IDs separados por virgula.
    let ids = [];
    if (Array.isArray(resposta)) {
      ids = resposta;
    } else if (typeof resposta === 'string' && resposta.indexOf(',') !== -1) {
      ids = resposta.split(',').map(function (s) { return s.trim(); }).filter(Boolean);
    } else {
      ids = [String(resposta).trim()].filter(Boolean);
    }
    Logger.log('  -> ' + ids.length + ' anexo(s) para copiar. IDs: ' + JSON.stringify(ids));
    ids.forEach(function (fileId) {
      copiarAnexo(fileId, pastaDestino, regra.fileName);
    });
    return;
  }
}

function mapearRegiao(opcaoEscolhida) {
  const t = normalize(opcaoEscolhida);
  if (t.indexOf('rocio') !== -1 || t.indexOf('campo largo') !== -1) {
    return 'Rocio Centro-Campo Largo - PR - (SOMENTE COBERTURAS)';
  }
  if (t.indexOf('ponta grossa') !== -1) {
    return 'Ponta Grossa - PR';
  }
  return opcaoEscolhida;
}

/** Retorna a subpasta com `nome` dentro de `pai`. Cria se nao existir. */
function obterOuCriarSubpasta(pai, nome) {
  const it = pai.getFoldersByName(nome);
  if (it.hasNext()) return it.next();
  return pai.createFolder(nome);
}

/**
 * Cria uma pasta com nome unico dentro de `paiFolder`.
 * Duplicatas viram \"Nome (2)\", \"Nome (3)\"...
 */
function criarPastaUnica(paiFolder, nomeBase) {
  let nome = nomeBase;
  let n = 2;
  while (paiFolder.getFoldersByName(nome).hasNext()) {
    nome = nomeBase + ' (' + n + ')';
    n++;
  }
  return paiFolder.createFolder(nome);
}

function criarTxtUnico(pasta, nomeBase, conteudo) {
  const nomeFinal = obterNomeUnico(pasta, nomeBase, 'txt');
  pasta.createFile(nomeFinal, conteudo || '', MimeType.PLAIN_TEXT);
}

function copiarAnexo(fileId, pastaDestino, nomeBase) {
  if (!fileId) {
    Logger.log('     ID vazio, ignorando.');
    return;
  }
  try {
    const original = DriveApp.getFileById(fileId);
    const nomeOriginal = original.getName();
    const ext = obterExtensao(nomeOriginal);
    const nomeFinal = obterNomeUnico(pastaDestino, nomeBase, ext);
    original.makeCopy(nomeFinal, pastaDestino);
    Logger.log('     COPIADO: \"' + nomeOriginal + '\" -> \"' + nomeFinal + '\"');
  } catch (err) {
    Logger.log('     FALHA ao copiar ' + fileId + ': ' + err);
  }
}

function obterNomeUnico(pasta, nomeBase, ext) {
  const extSuffix = ext ? ('.' + ext) : '';
  let candidato = nomeBase + extSuffix;
  let n = 2;
  while (pasta.getFilesByName(candidato).hasNext()) {
    candidato = nomeBase + ' (' + n + ')' + extSuffix;
    n++;
  }
  return candidato;
}

function obterExtensao(nomeArquivo) {
  const idx = nomeArquivo.lastIndexOf('.');
  if (idx < 0 || idx === nomeArquivo.length - 1) return '';
  return nomeArquivo.substring(idx + 1);
}
