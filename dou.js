/* Aba «Extração do DOU (desde 09/12/2026)». Protótipo até 10/12/2026; desde então na ferramenta.

   Recebe os atos que o Ro-DOU manda por e-mail (texto completo de cada ato no corpo),
   separa norma de ato concreto por regra fixa, propõe o cadastro do Memória SPU
   (transcrição) e as relações, e gera o .docx no padrão dos Word tratados.

   Roda dentro do Indexador: usa sb, colecaoId, usuario, esc, arg, par, TW, baixarDocx,
   mostrarAba e abrir. Os atos ficam em `entrada_dou`; só a norma aceita vai para
   `documentos`, no lote 'DOU', gravada com a sessão de quem aceitou.

   As funções de cima (até «tela») são puras e têm teste em testes/app.test.js. */

/* ---------- cabeçalho do ato ---------- */
const DOU_TIPOS = [
  ['PORTARIA CONJUNTA', 'Portaria Conjunta'], ['PORTARIA INTERMINISTERIAL', 'Portaria Interministerial'],
  ['INSTRUÇÃO NORMATIVA CONJUNTA', 'Instrução Normativa Conjunta'],
  ['INSTRUÇÃO NORMATIVA INTERMINISTERIAL', 'Instrução Normativa Interministerial'],
  ['INSTRUÇÃO NORMATIVA', 'Instrução Normativa'], ['ORIENTAÇÃO NORMATIVA', 'Orientação Normativa'],
  ['RESOLUÇÃO', 'Resolução'], ['PORTARIA', 'Portaria'], ['DECRETO-LEI', 'Decreto-Lei'],
  ['DECRETO', 'Decreto'], ['MEDIDA PROVISÓRIA', 'Medida Provisória'], ['LEI', 'Lei'],
];
// regra 4.1 do handoff da auditoria: lei, decreto, decreto-lei e MP não levam sigla, e o dia
// vai sem zero à esquerda; nos atos internos o dia leva zero
const DOU_SEM_SIGLA = ['Lei', 'Decreto', 'Decreto-Lei', 'Medida Provisória'];
const DOU_MESES = ['janeiro','fevereiro','março','abril','maio','junho','julho','agosto',
                   'setembro','outubro','novembro','dezembro'];
function douSemAcento(s){
  return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
}
function douDois(n){ return String(n).padStart(2, '0'); }

/* «PORTARIA SPU/MGI Nº 9.808, DE 1º DE DEZEMBRO DE 2026» -> partes. null se não for título. */
function douCabecalho(linha){
  const L = String(linha || '').trim(), U = L.toUpperCase();
  const t = DOU_TIPOS.find(([k]) => U.startsWith(k + ' '));
  if (!t) return null;
  const m = L.slice(t[0].length).trim().match(
    /^(?:(.+?)\s+)?N\.?\s*[º°o]\.?\s*([\d.]+)\s*,?\s*DE\s+(\d{1,2})\s*[º°]?\s+DE\s+([A-Za-zÀ-ÿ]+)\s+DE\s+(\d{4})/i);
  if (!m) return null;
  const mes = DOU_MESES.findIndex(x => douSemAcento(x) === douSemAcento(m[4]));
  if (mes < 0) return null;
  const dia = +m[3], ano = +m[5];
  const emissor = (m[1] || '').trim();
  return { tipo: t[1], sigla: /^[A-ZÀ-Ú0-9/\-]+$/.test(emissor) ? emissor : '', emissor, numero: m[2].replace(/\D/g, ''), dia, mes: mes + 1, ano,
           data: `${douDois(dia)}/${douDois(mes + 1)}/${ano}` };
}
function douMilhar(num){ return String(num).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function douTitulo(c){
  if (!c) return '';
  const semSigla = DOU_SEM_SIGLA.includes(c.tipo);
  const dia = c.dia === 1 ? '1º' : (semSigla ? String(c.dia) : douDois(c.dia));
  return `${c.tipo}${!semSigla && c.sigla ? ' ' + c.sigla : ''} nº ${douMilhar(c.numero)}, ` +
         `de ${dia} de ${DOU_MESES[c.mes - 1]} de ${c.ano}`;
}
// a mesma forma de documentos.chave_norma: tipo minúsculo | número | dígitos da assinatura
function douChave(c){ return c ? `${c.tipo.toLowerCase()}|${c.numero}|${c.data.replace(/\D/g, '')}` : ''; }
// título fora do padrão: a chave é o próprio título, para o ato não se perder nem repetir
function douChaveReserva(titulo){ return 'dou|' + douSemAcento(titulo).replace(/\s+/g, ' ').trim(); }
// padrão da pasta WORD: sem acento, sem ponto de milhar, dia sem zero (Portaria_SPU_MGI_9808_1_dezembro_2026)
function douNomeWord(c){
  if (!c) return '';
  const t = douSemAcento(c.tipo).replace(/(^|[\s-])\w/g, x => x.toUpperCase()).replace(/\s+/g, '_');
  const s = !DOU_SEM_SIGLA.includes(c.tipo) && c.sigla ? '_' + c.sigla.replace(/[\/\s]+/g, '_') : '';
  return `${t}${s}_${c.numero}_${c.dia}_${douSemAcento(DOU_MESES[c.mes - 1])}_${c.ano}.docx`;
}

/* ---------- leitura do e-mail ----------
   O corpo do e-mail do Ro-DOU, como o Gmail o mostra (innerText). Cada ato: título,
   «↗ Ver Íntegra», unidade, «DOU - Seção 1 [Extra]», relevância, «Texto Completo:», o texto,
   e por último a data da edição (dd/mm/aaaa) — que é a data de publicação, inclusive na extra.
   `links` traz o endereço de cada «Ver Íntegra», na ordem dos atos. */
function lerEmailRoDOU(texto, links){
  const linhas = String(texto || '').split(/\r?\n/);
  const atos = []; let pesquisa = null, cur = null;
  const fecha = () => {
    if (!cur) return;
    const t = cur.texto;
    while (t.length && !t[t.length - 1].trim()) t.pop();
    if (t.length && /^\d{2}\/\d{2}\/\d{4}$/.test(t[t.length - 1].trim())) cur.data_publicacao = t.pop().trim();
    cur.texto = t.map(x => x.trim()).filter(Boolean).join('\n');
    cur.meta.forEach(m => {
      if (/^DOU\s*-/.test(m)) cur.secao = m.replace(/^DOU\s*-\s*/, '');
      else if (/RELEV/i.test(m)) cur.relevancia = m;
      else if (!cur.unidade) cur.unidade = m;
    });
    delete cur.meta; delete cur.estado;
    cur.link = (links || [])[atos.length] || '';
    atos.push(cur); cur = null;
  };
  for (let i = 0; i < linhas.length; i++) {
    const l = linhas[i].trim();
    const mp = l.match(/^Pesquisa\s+(\d+)\s*[—–-]/);
    if (mp) { fecha(); pesquisa = +mp[1]; continue; }
    if (/^Esta pesquisa foi gerada automaticamente/i.test(l)) { fecha(); break; }
    let j = i + 1; while (j < linhas.length && !linhas[j].trim()) j++;
    // o título é a linha seguida de «Ver Íntegra», mesmo fora do padrão: em 11/12/2026 veio um
    // decreto como «1012_DEC_PR_13202_S1_EXTRA__002», e exigir o padrão o colava no ato anterior
    if (l && /Ver Íntegra/i.test(linhas[j] || '') && !/Ver Íntegra/i.test(l)) {
      fecha();
      cur = { pesquisa, titulo_dou: l, meta: [], texto: [], estado: 'meta', data_publicacao: '',
              secao: '', unidade: '', relevancia: '' };
      i = j; continue;
    }
    if (!cur) continue;
    if (cur.estado === 'meta') {
      if (/^Texto Completo:/i.test(l)) {
        cur.estado = 'texto';
        const resto = l.replace(/^Texto Completo:\s*/i, '');
        if (resto) cur.texto.push(resto);
      } else if (l) cur.meta.push(l);
    } else cur.texto.push(linhas[i]);
  }
  fecha();
  return atos;
}

/* ---------- partes do texto ---------- */
function douPartes(texto){
  const ps = String(texto || '').split('\n').map(x => x.trim()).filter(Boolean);
  const iPre = ps.findIndex(p => /no uso d[ae]s?\s+(suas\s+)?atribui|resolve\s*:?\s*$/i.test(p) && !/^Art\./i.test(p));
  const iArt1 = ps.findIndex(p => /^Art\.?\s*1\s*[º°o]?\b/i.test(p));
  let ementa = iPre > 0 ? ps.slice(0, iPre).join(' ') : '';
  // colegiado sem «no uso das atribuições» (Resolução CIRM nº 11, 15/12/2026): a ementa é o
  // primeiro parágrafo, curto, seguido de «A CIRM, LEVANDO EM CONTA…» ou de «CONSIDERANDO…»
  if (!ementa && ps.length > 1 && ps[0].length < 600 && !/^Art\./i.test(ps[0]) &&
      !/^(A|O|OS|AS)\s+[A-ZÁÉÍÓÚÂÊÔÃÕÇ]{2,}/.test(ps[0]) &&
      /^((A|O|OS|AS)\s+[A-ZÁÉÍÓÚÂÊÔÃÕÇ/]{2,}[\s,]|CONSIDERANDO)/.test(ps[1])) ementa = ps[0];
  const fimArts = (() => { let k = -1; ps.forEach((p, i) => { if (/^Art\.?\s*\d/i.test(p)) k = i; }); return k; })();
  // assinatura: o que vem depois do último artigo e está todo em maiúsculas (o nome de quem assina)
  const assinatura = fimArts >= 0 ? ps.slice(fimArts + 1).filter(p => p === p.toUpperCase() && /[A-Z]{3}/.test(p)) : [];
  return { paragrafos: ps, ementa, preambulo: iPre >= 0 ? ps[iPre] : '', art1: iArt1 >= 0 ? ps[iArt1] : '',
           assinatura, vigencia: ps.find(p => /entra(rá)?\s+em\s+vigor/i.test(p)) || '' };
}

/* ---------- norma × ato concreto (regra fixa, sem IA) ----------
   Lê a ementa e o art. 1º. Concreto: destina, declara de interesse ou designa — tem imóvel
   ou pessoa determinados. Norma: aprova manual, estabelece, dispõe, institui, altera,
   regulamenta, delega. Os dois sinais juntos, ou nenhum, vão para decisão humana: nada entra
   sozinho. Na pesquisa 2 (outros órgãos) o ato precisa falar do patrimônio da União. */
const DOU_CONCRETO = [
  [/^Art\.?\s*1\s*[º°o]?\s*(Autorizar|Fica(m)?\s+autorizad[ao]s?)\s+(a\s+|o\s+)?(cess[aã]o|entrega|permiss[aã]o|doa[cç][aã]o|venda|aliena[cç][aã]o|permuta|loca[cç][aã]o|transfer[eê]ncia|utiliza[cç][aã]o|concess[aã]o|ocupa[cç][aã]o|inscri[cç][aã]o|remi[cç][aã]o|revers[aã]o|rescis[aã]o|celebra[cç][aã]o\s+d[eo]\s+(contrato|termo)|aceita[cç][aã]o\s+d[ea]\s+doa|da[cç][aã]o)/i,
   'autoriza a destinação de um imóvel determinado'],
  [/^Art\.?\s*1\s*[º°o]?\s*Declarar\s+de\s+interesse/i, 'declara de interesse do serviço público um imóvel determinado'],
  [/^Art\.?\s*1\s*[º°o]?\s*(Designar|Nomear|Dispensar|Exonerar|Convocar|Substituir)\b/i, 'designa ou nomeia pessoas'],
];
const DOU_NORMA_ART1 = /^Art\.?\s*1\s*[º°o]?\s*(Aprovar\s+(o|a|os|as)\s+(Manual|Regulamento|Regimento|Guia|Norma|Instru|Pol[ií]tica|Procedimento|Modelo|Tabela|Taxonomia)|Estabelecer|Dispor|Disciplinar|Regulamentar|Instituir|Alterar\s+(a|o|as|os)\s+(Portaria|Instru|Resolu|Regulamento|Regimento|Decreto|Norma|Manual|Anexo)|Revogar|Fixar|Definir|Delegar|Subdelegar|Atualizar|Orientar)/i;
const DOU_NORMA_EMENTA = /^(Disp[oõ]e|Estabelece|Aprova\s+o\s+(Manual|Regulamento|Regimento)|Altera\s+(a|o|as|os)?\s*(Portaria|Instru|Resolu|Regulamento|Regimento|Decreto|Lei|Norma|Manual|Anexo|art)|Institui|Regulamenta|Disciplina|Delega|Subdelega|Revoga|Fixa|Define|Atualiza)/i;
function douImovelNaEmenta(e){
  return /im[oó]ve(l|is)/i.test(e) && /(situad|localizad)/i.test(e) && /(m²|metros quadrados|matr[ií]cula|RIP)/i.test(e);
}
// o imóvel determinado também aparece só no art. 1º, com endereço e cadastro (Portaria INSS
// 2.031, 16/12/2026: «imóvel situado na Travessa Dona Constança, nº 215 … sob o nº 10143-…»)
function douImovelDeterminado(t){
  return /im[oó]ve(l|is)/i.test(t) && /(situad|localizad)[oa]s?\s+(n[ao]s?|à|em)\s/i.test(t) &&
         /(m²|metros quadrados|matr[ií]cula|RIP|cadastrad[oa]|n[º°]\s*\d)/i.test(t);
}
// crédito e remanejamento de orçamento: cita «Patrimônio da União» como nome de ação orçamentária
const DOU_ORCAMENTO = /Lei Or[cç]ament[aá]ria|cr[eé]dito suplementar|natureza de despesa|[ÓO]RG[ÃA]O:\s*\d{5}/i;
function classificarAtoDOU(ato){
  const texto = String((ato && ato.texto) || '');
  // gerenciamento costeiro: interessa à coleção mesmo sem citar o patrimônio da União
  // (Resolução CIRM nº 11/2026, PNGC III; decisão do Juarez, 17/12/2026). Vai para decisão humana.
  if (ato && ato.pesquisa === 2 && !DOU_ORCAMENTO.test(texto) &&
      /Lei\s+n[º°o]\.?\s*7\.?661|Plano Nacional de Gerenciamento Costeiro|Decreto\s+n[º°o]\.?\s*5\.?300/i.test(texto)) {
    const m = texto.match(/.{0,80}(Lei\s+n[º°o]\.?\s*7\.?661|Plano Nacional de Gerenciamento Costeiro|Decreto\s+n[º°o]\.?\s*5\.?300).{0,80}/i);
    return { classe: 'decidir', motivo: 'Gerenciamento costeiro (Lei 7.661/1988, Decreto 5.300/2004): decidir se entra na coleção.',
             sinal: m ? m[0] : texto.slice(0, 200) };
  }
  if (ato && ato.pesquisa === 2 &&
      !/patrim[oô]nio da uni[aã]o|im[oó]ve(l|is) da uni[aã]o|secretaria do patrim/i.test(texto)) {
    return { classe: 'falso', motivo: 'Não trata do patrimônio da União: o termo da pesquisa só aparece citado.',
             sinal: texto.slice(0, 200) };
  }
  if (ato && ato.pesquisa === 2 && DOU_ORCAMENTO.test(texto)) {
    return { classe: 'falso', motivo: 'Ato de orçamento: cita o patrimônio da União como ação orçamentária.',
             sinal: (texto.match(DOU_ORCAMENTO) || [''])[0] };
  }
  const p = douPartes(texto), concreto = [], norma = [];
  DOU_CONCRETO.forEach(([rx, m]) => { if (rx.test(p.art1)) concreto.push(m); });
  if (douImovelNaEmenta(p.ementa)) concreto.push('a ementa descreve um imóvel com endereço e área');
  else if (douImovelDeterminado(p.art1)) concreto.push('o art. 1º trata de um imóvel determinado, com endereço e cadastro');
  if (DOU_NORMA_ART1.test(p.art1)) norma.push('o art. 1º ' + douVerbo(p.art1));
  if (DOU_NORMA_EMENTA.test(p.ementa)) norma.push('a ementa diz que o ato ' + p.ementa.split(/\s+/)[0].toLowerCase());
  const sinal = (p.art1 || p.ementa || texto).slice(0, 220);
  if (concreto.length && !norma.length) return { classe: 'concreto', motivo: 'Ato concreto: ' + concreto[0] + '.', sinal };
  if (norma.length && !concreto.length) return { classe: 'norma', motivo: 'Norma: ' + norma[0] + '.', sinal };
  if (norma.length) return { classe: 'decidir', motivo: 'Sinais dos dois lados: ' + norma[0] + '; ' + concreto[0] + '.', sinal };
  return { classe: 'decidir', motivo: 'Nenhum sinal claro na ementa nem no art. 1º.', sinal };
}
function douVerbo(art1){
  const m = String(art1).match(/^Art\.?\s*1\s*[º°o]?\s*(\S+(\s+(o|a|os|as)\s+\S+)?)/i);
  return m ? 'começa por «' + m[1] + '»' : '';
}

/* ---------- relações que o próprio texto declara ---------- */
const DOU_RX_REL = /(Revoga-se|Revogam-se|Fica(?:m)?\s+revogad[ao]s?|Revogar|Altera-se|Alterar|altera)\s+(?:a|o|as|os)?\s*(Portaria(?:\s+Conjunta|\s+Interministerial)?|Instru[cç][aã]o\s+Normativa(?:\s+Conjunta)?|Resolu[cç][aã]o|Orienta[cç][aã]o\s+Normativa|Decreto|Lei)\s+(?:(\S+)\s+)?n[º°o]\.?\s*([\d.]+)\s*,?\s*de\s+(\d{1,2})\s*[º°]?\s+de\s+([A-Za-zÀ-ÿ]+)\s+de\s+(\d{4})/gi;
function relacoesDoTextoDOU(texto){
  const out = []; let m;
  DOU_RX_REL.lastIndex = 0;
  while ((m = DOU_RX_REL.exec(String(texto || '')))) {
    const tipoRel = /revog/i.test(m[1]) ? 'revoga' : 'altera';
    const tipo = DOU_TIPOS.find(([k]) => douSemAcento(k) === douSemAcento(m[2]));
    const mes = DOU_MESES.findIndex(x => douSemAcento(x) === douSemAcento(m[6]));
    if (!tipo || mes < 0) continue;
    const sig = m[3] && !/^n[º°o]/i.test(m[3]) ? m[3] : '';
    const c = { tipo: tipo[1], sigla: sig, numero: m[4].replace(/\D/g, ''), dia: +m[5], mes: mes + 1, ano: +m[7] };
    c.data = `${douDois(c.dia)}/${douDois(c.mes)}/${c.ano}`;
    out.push({ tipo: tipoRel, alvo_titulo: douTitulo(c), alvo_chave: douChave(c), trecho: m[0] });
  }
  return out;
}

/* ---------- proposta de cadastro (transcrição) ---------- */
const DOU_3A_PESSOA = { Aprovar:'Aprova', Estabelecer:'Estabelece', Dispor:'Dispõe', Instituir:'Institui',
  Alterar:'Altera', Regulamentar:'Regulamenta', Disciplinar:'Disciplina', Delegar:'Delega',
  Subdelegar:'Subdelega', Fixar:'Fixa', Definir:'Define', Revogar:'Revoga', Atualizar:'Atualiza' };
function propostaCadastroDOU(ato){
  const c = douCabecalho(ato.titulo_dou), p = douPartes(ato.texto);
  // «RESOLUÇÃO Nº 11» sem emissor no título: a sigla vem do preâmbulo («A CIRM, …»)
  if (c && !c.sigla && !DOU_SEM_SIGLA.includes(c.tipo)) {
    const m = p.paragrafos.slice(0, 3).join('\n').match(/(^|\n)(?:A|O)\s+([A-Z]{2,10}(?:\/[A-Z]{2,10})*),/);
    if (m) c.sigla = m[2];
  }
  const pub = ato.data_publicacao || '';
  let vig = '';
  if (/entra(rá)?\s+em\s+vigor\s+na\s+data\s+de\s+sua\s+publica/i.test(p.vigencia)) vig = pub;
  else {
    const m = p.vigencia.match(/em\s+vigor\s+em\s+(\d{1,2})\s*[º°]?\s+de\s+([A-Za-zÀ-ÿ]+)\s+de\s+(\d{4})/i);
    const mes = m ? DOU_MESES.findIndex(x => douSemAcento(x) === douSemAcento(m[2])) : -1;
    if (m && mes >= 0) vig = `${douDois(m[1])}/${douDois(mes + 1)}/${m[3]}`;
  }
  // sem ementa oficial, uma PROPOSTA a partir do art. 1º — marcada, e fora do .docx
  // («não se inventa ementa»: quem decide é a equipe)
  let proposta = '';
  if (!p.ementa && p.art1) {
    const corpo = p.art1.replace(/^Art\.?\s*1\s*[º°o]?\.?\s*/i, '');
    const v = corpo.split(/\s+/)[0];
    proposta = (DOU_3A_PESSOA[v] ? DOU_3A_PESSOA[v] + corpo.slice(v.length) : corpo).replace(/\s*[;.]?\s*$/, '.');
  }
  return {
    titulo: c ? douTitulo(c) : String(ato.titulo_dou || ''), tipo_norma: c ? c.tipo : '', numero_norma: c ? c.numero : '',
    sigla: c ? c.sigla : '', data_assinatura: c ? c.data : '', data_publicacao: pub,
    ano_publicacao: pub ? +pub.slice(-4) : null, orgao_edicao: ato.unidade || '',
    ementa: p.ementa, ementa_proposta: proposta, data_inicio_vigencia: vig,
    situacao_norma: 'Vigente sem alteração', link_acesso: ato.link || '',
    informacoes_complementares: ['DOU', ato.secao, pub].filter(Boolean).join(', '),
    nome_arquivo_word: douNomeWord(c), chave: c ? douChave(c) : douChaveReserva(ato.titulo_dou),
    titulo_fora_do_padrao: !c,
  };
}

/* ---------- .docx no padrão dos Word tratados ----------
   Mesma base do compilado (par, TW, Calibri 12, A4, margens 2,5 cm): título centralizado em
   negrito, ementa oficial recuada 9 cm, preâmbulo e dispositivos com entrada de 2,5 cm,
   assinatura centralizada em negrito, nota final em vermelho. A ementa PROPOSTA não entra. */
function docxXmlDOU(ato, cad){
  const p = douPartes(ato.texto);
  const corpo = [par(String(ato.titulo_dou || cad.titulo), { jc:'center', negrito:true, after:240 })];
  if (p.ementa) corpo.push(par(p.ementa, { recuo: TW.recuoEmenta, after:240 }));
  const assin = new Set(p.assinatura);
  p.paragrafos.forEach(x => {
    if (p.ementa && p.ementa.includes(x)) return;
    corpo.push(assin.has(x) ? par(x, { jc:'center', negrito:true, after:120 }) : par(x, { entrada:true }));
  });
  corpo.push(par('Este conteúdo não substitui o publicado na versão certificada.', { cor:'FF0000', after:0 }));
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
${corpo.join('')}
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="${TW.margem}" w:right="${TW.margem}" w:bottom="${TW.margem}" w:left="${TW.margem}" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>
</w:body></w:document>`;
}

/* ===================== tela ===================== */
let douEntradas = [], douCarregado = false, douMsg = '';

async function douAbrir(){ if (!douCarregado) await douCarregar(); else douRender(); }
async function douCarregar(){
  const { data, error } = await sb.from('entrada_dou').select('*').eq('colecao_id', colecaoId)
    .order('email_data', { ascending:false }).order('titulo_dou').limit(500);
  // só o erro de leitura escreve aqui: a confirmação de quem chamou (aceitar, importar) fica
  if (error) douMsg = 'Não deu para ler os atos: ' + error.message;
  douEntradas = data || []; douCarregado = true; douRender();
}

/* A rotina chama esta função com o texto do e-mail (e os links «Ver Íntegra»). Também serve
   para colar o texto à mão. Grava em entrada_dou só o que pode servir à coleção: as normas e
   os atos que a regra não soube classificar. Concretos e falsos NÃO são gravados (decisão do
   Juarez, 10/12/2026: «subir só o que for realmente útil para a coleção»); voltam só na
   contagem, com o motivo, para o relato da rodada. O mesmo ato não entra duas vezes (chave
   única por coleção). Não toca em `documentos`. */
async function douImportar(texto, links, assunto){
  const atos = lerEmailRoDOU(texto, links);
  const mData = String(assunto || '').match(/(\d{2})\/(\d{2})\/(\d{4})/);
  const emailData = mData ? `${mData[3]}-${mData[2]}-${mData[1]}` : null;
  const linhas = [], descartados = [];
  for (const a of atos) {
    const cad = propostaCadastroDOU(a);
    if (!cad.chave) continue;
    const cls = classificarAtoDOU(a);
    if (cls.classe === 'concreto' || cls.classe === 'falso') {
      descartados.push({ titulo: cad.titulo, classe: cls.classe, motivo: cls.motivo }); continue;
    }
    const rels = cls.classe === 'concreto' || cls.classe === 'falso' ? [] : relacoesDoTextoDOU(a.texto);
    for (const r of rels) {
      const { data: alvo } = await sb.from('documentos').select('id,titulo').eq('chave_norma', r.alvo_chave).limit(1);
      if (alvo && alvo.length) { r.alvo_id = alvo[0].id; r.alvo_titulo_indexador = alvo[0].titulo; }
    }
    const { data: ja } = await sb.from('documentos').select('id').eq('chave_norma', cad.chave).limit(1);
    const situacao = ja && ja.length ? 'ja_existe' : 'nova';
    linhas.push({ colecao_id: colecaoId, email_assunto: assunto || null, email_data: emailData,
      pesquisa: a.pesquisa, titulo_dou: a.titulo_dou, unidade: a.unidade || null, secao: a.secao || null,
      link_integra: a.link || null, relevancia: a.relevancia || null, texto: a.texto, chave: cad.chave,
      classe: cls.classe, motivo: cls.motivo, sinal: cls.sinal, situacao,
      documento_id: ja && ja.length ? ja[0].id : null,
      proposta: Object.assign({}, cad, { relacoes: rels }) });
  }
  if (!linhas.length) return { lidos: atos.length, gravados: 0, descartados };
  const { data, error } = await sb.from('entrada_dou')
    .upsert(linhas, { onConflict: 'colecao_id,chave', ignoreDuplicates: true }).select('id');
  if (error) throw new Error(error.message);
  douCarregado = false;
  return { lidos: atos.length, gravados: (data || []).length, repetidos: linhas.length - (data || []).length, descartados };
}

async function douAceitar(id){
  const e = douEntradas.find(x => x.id === id); if (!e) return;
  const c = e.proposta || {};
  const agora = new Date().toISOString();
  const doc = { colecao_id: colecaoId, titulo: c.titulo, tipo_norma: c.tipo_norma, numero_norma: c.numero_norma,
    ementa: c.ementa || null, data_assinatura: c.data_assinatura, data_publicacao: c.data_publicacao,
    ano_publicacao: c.ano_publicacao, orgao_edicao: c.orgao_edicao || null, link_acesso: c.link_acesso || null,
    url: c.link_acesso || null, fonte: 'ro-dou', texto: e.titulo_dou + '\n' + e.texto,
    situacao_norma: c.situacao_norma, status: 'aguardando_esp1', lote: 'DOU',
    sugestao_ia: e.proposta_ia || null, sugestao_ia_em: e.proposta_ia ? agora : null,
    resumo_ia: e.resumo_ia || null, resumo_ia_em: e.resumo_ia ? agora : null,
    extracao_detalhe: { origem: 'ro-dou', entrada_dou_id: e.id, secao: e.secao, sigla: c.sigla,
      informacoes_complementares: c.informacoes_complementares, ementa_proposta: c.ementa_proposta || null,
      data_inicio_vigencia_proposta: c.data_inicio_vigencia || null, nome_arquivo_word: c.nome_arquivo_word } };
  const { data: novo, error } = await sb.from('documentos').insert(doc).select('id');
  // ler de volta é o que prova a gravação: bloqueio de RLS devolve sem escrever
  if (error || !(novo || []).length) { alert('A norma não foi criada.\n\n' + ((error && error.message) || 'O banco não devolveu o registro.')); return; }
  const docId = novo[0].id, falhas = [];
  for (const r of (c.relacoes || []).filter(r => r.alvo_id)) {
    const { error: er } = await sb.from('relacoes_norma').insert({ colecao_id: colecaoId, origem_id: docId,
      destino_id: r.alvo_id, tipo: r.tipo, status: 'pendente', origem_deteccao: 'dou', confianca: 0.9,
      evidencia: r.trecho });
    if (er) falhas.push(r.alvo_titulo + ': ' + er.message);
  }
  const { error: eu } = await sb.from('entrada_dou').update({ situacao: 'aceita', documento_id: docId,
    decidido_por: usuario.id, decidido_em: agora }).eq('id', e.id);
  douMsg = `<b>${esc(c.titulo)}</b> entrou no Indexador, no lote DOU.` +
    (falhas.length ? ' Relações que não gravaram: ' + esc(falhas.join('; ')) : '') +
    (eu ? ' A marca na entrada falhou: ' + esc(eu.message) : '');
  await douCarregar();
}
async function douDescartar(id){
  const motivo = prompt('Por que descartar este ato? (fica registrado)');
  if (motivo === null) return;
  await sb.from('entrada_dou').update({ situacao: 'descartada', nota: motivo || null,
    decidido_por: usuario.id, decidido_em: new Date().toISOString() }).eq('id', id);
  await douCarregar();
}
async function douReabrir(id){
  await sb.from('entrada_dou').update({ situacao: 'nova', decidido_por: usuario.id,
    decidido_em: new Date().toISOString() }).eq('id', id);
  await douCarregar();
}
async function douBaixarDocx(id){
  const e = douEntradas.find(x => x.id === id); if (!e) return;
  const ato = { titulo_dou: e.titulo_dou, texto: e.texto };
  await baixarDocx(docxXmlDOU(ato, e.proposta || {}), (e.proposta || {}).nome_arquivo_word || 'ato_dou.docx');
}
async function douColar(){
  const t = document.getElementById('douTexto').value;
  if (!t.trim()) return;
  const r = await douImportar(t, [], document.getElementById('douAssunto').value);
  douMsg = `${r.lidos} atos lidos, ${r.gravados} gravados${r.repetidos ? ', ' + r.repetidos + ' já estavam aqui' : ''}` +
    `, ${r.descartados.length} deixados de fora (concretos e falsos).`;
  await douCarregar();
}

// código da TT de Funções -> «03.06.01 Fiscalização patrimonial imobiliária», pela árvore carregada
function douNomeAssunto(c){
  const n = (typeof arvore !== 'undefined' ? arvore : []).find(x => x.codigo_tt === c);
  return n ? c + ' ' + n.termo : c;
}
const DOU_ROTULO = { nova:'a decidir', descartada:'descartado', ja_existe:'já está no Indexador', aceita:'aceita' };
function douCampoLinha(rot, v, marca){
  return `<tr><th>${esc(rot)}</th><td>${v ? esc(String(v)) : '<span class="ajuda">—</span>'}${marca ? ' <span class="badge">' + esc(marca) + '</span>' : ''}</td></tr>`;
}
function douCartao(e){
  const c = e.proposta || {}, norma = e.classe === 'norma' || e.classe === 'decidir';
  const ia = e.proposta_ia, res = e.resumo_ia;
  const rels = (c.relacoes || []).map(r => `<div>Esta norma <b>${r.tipo === 'revoga' ? 'revoga' : 'altera'}</b> ${esc(r.alvo_titulo)} —
     ${r.alvo_id ? '<span class="badge">está no Indexador</span>' : '<span class="badge" style="background:var(--bad-bg);color:var(--bad)">não está no Indexador</span>'}
     <div class="ajuda">«${esc(r.trecho)}»</div></div>`).join('');
  return `<div class="dou-cartao ${e.situacao}">
    <div class="dou-cab"><b>${esc(c.titulo || e.titulo_dou)}</b>
      <span class="dou-sit ${e.situacao}">${esc(DOU_ROTULO[e.situacao] || e.situacao)}</span>
      <span class="ajuda">${esc(e.secao || '')} · ${esc(c.data_publicacao || '')} · pesquisa ${esc(String(e.pesquisa || ''))}</span></div>
    <div class="dou-motivo ${e.classe}">${esc(e.motivo || '')}${e.nota ? ' <i>Nota: ' + esc(e.nota) + '</i>' : ''}
      <div class="ajuda">«${esc((e.sinal || '').slice(0, 220))}»</div></div>
    ${norma ? `<details ${e.situacao === 'nova' ? 'open' : ''}><summary>Campos propostos</summary>
      <table class="dou-campos">
        ${douCampoLinha('Título', c.titulo)}${douCampoLinha('Tipo de norma', c.tipo_norma)}
        ${douCampoLinha('Número', c.numero_norma)}${douCampoLinha('Data de assinatura', c.data_assinatura)}
        ${douCampoLinha('Data de publicação', c.data_publicacao)}${douCampoLinha('Ano', c.ano_publicacao)}
        ${douCampoLinha('Órgão de edição', c.orgao_edicao)}${douCampoLinha('Sigla', c.sigla)}
        ${c.ementa ? douCampoLinha('Ementa', c.ementa) : douCampoLinha('Ementa', c.ementa_proposta, 'proposta — sem ementa oficial no DOU')}
        ${douCampoLinha('Situação', c.situacao_norma, 'proposta')}${douCampoLinha('Início da vigência', c.data_inicio_vigencia, 'proposta')}
        ${douCampoLinha('Informações complementares', c.informacoes_complementares)}
        ${douCampoLinha('Link de acesso', c.link_acesso)}${douCampoLinha('Arquivo Word', c.nome_arquivo_word)}
      </table>
      ${rels ? '<div class="dou-bloco"><b>Relações que o texto declara</b>' + rels + '</div>' : ''}
      ${ia ? `<div class="dou-bloco"><b>Proposta da IA</b> — assunto ${esc((ia.assuntos || []).map(douNomeAssunto).join('; '))}${
          ia.regime_destinacao ? ' · regime ' + esc(ia.regime_destinacao) : ''} · palavras: ${
          esc((ia.palavras || []).map(p => p.termo + (p.novo ? ' (novo)' : '')).join('; '))}
          <div class="ajuda">${esc(ia.justificativa || '')}</div></div>` : ''}
      ${res && res.texto ? `<div class="dou-bloco"><b>Resumo da norma · IA</b><div>${esc(res.texto)}</div></div>` : ''}
      <details><summary>Texto completo</summary><div class="dou-texto">${esc(e.texto)}</div></details>
    </details>` : `<details><summary>Texto completo</summary><div class="dou-texto">${esc(e.texto)}</div></details>`}
    <div class="barra" style="margin-top:8px">
      ${norma ? `<button class="b sec" onclick="douBaixarDocx(${arg(e.id)})">Baixar .docx</button>` : ''}
      ${e.situacao === 'nova' && norma ? `<button class="b" onclick="douAceitar(${arg(e.id)})">Aceitar como norma</button>` : ''}
      ${e.situacao === 'nova' ? `<button class="b sec" onclick="douDescartar(${arg(e.id)})">Descartar</button>` : ''}
      ${e.situacao === 'descartada' ? `<button class="b sec" onclick="douReabrir(${arg(e.id)})">Trazer de volta</button>` : ''}
      ${e.documento_id ? `<button class="b sec" onclick="mostrarAba('indexacao'); abrir(${arg(e.documento_id)})">Abrir a ficha</button>` : ''}
    </div></div>`;
}
function douRender(){
  const el = document.getElementById('aba-dou'); if (!el) return;
  const grupo = s => douEntradas.filter(e => s.includes(e.situacao));
  const sec = (tit, lista, ajuda) => `<h3 class="blo">${tit} <span class="cnt">${lista.length}</span></h3>
    ${ajuda ? `<div class="ajuda" style="margin-bottom:8px">${ajuda}</div>` : ''}
    ${lista.length ? lista.map(douCartao).join('') : '<div class="vazio">Nada aqui.</div>'}`;
  el.innerHTML = `<div class="dou">
    <div class="ajuda" style="margin-bottom:12px">Normas trazidas pelo Ro-DOU desde 09/12/2026. Atos concretos e
      falsos positivos nem chegam aqui. A norma aceita entra na fila de indexação, no lote DOU.</div>
    ${douMsg ? `<div class="dou-msg">${douMsg}</div>` : ''}
    ${sec('Normas a decidir', grupo(['nova']), 'Confira os campos, baixe o .docx e aceite. Ato que a regra não soube classificar também aparece aqui; se não servir à coleção, descarte.')}
    ${sec('Aceitas', grupo(['aceita']))}
    ${sec('Já estavam no Indexador', grupo(['ja_existe']))}
    ${grupo(['descartada']).length ? `<div class="ajuda" style="margin-top:14px">${grupo(['descartada']).length} ato(s) descartado(s) à mão ou de rodadas anteriores não aparecem aqui.</div>` : ''}
    <details style="margin-top:16px"><summary>Trazer atos colando o texto do e-mail</summary>
      <input id="douAssunto" type="text" placeholder="assunto do e-mail (traz a data das edições)" style="width:100%;margin:8px 0">
      <textarea id="douTexto" rows="6" style="width:100%" placeholder="cole aqui o corpo do e-mail do Ro-DOU"></textarea>
      <button class="b" onclick="douColar()">Ler</button></details>
  </div>`;
}
(function douEstilo(){
  if (typeof document === 'undefined' || !document.head || !document.createElement) return;
  const s = document.createElement('style');
  s.textContent = `.dou{max-width:1100px;margin:0 auto}.dou-cartao{background:#fff;border:1px solid var(--line);border-radius:12px;padding:12px 14px;margin-bottom:10px}
  .dou-cartao.descartada{opacity:.8}.dou-cab{display:flex;gap:10px;align-items:baseline;flex-wrap:wrap}
  .dou-sit{font-size:12px;padding:1px 8px;border-radius:9px;background:#eee}.dou-sit.nova{background:#fdf1d6}.dou-sit.aceita{background:#e6f2ea}
  .dou-motivo{margin:6px 0;font-size:14px}.dou-motivo.concreto,.dou-motivo.falso{color:#8a4b14}.dou-motivo.norma{color:#2e6b45}
  .dou-campos{border-collapse:collapse;width:100%;margin:6px 0}.dou-campos th{text-align:left;font-weight:600;width:210px;vertical-align:top;padding:3px 8px 3px 0;font-size:13px}
  .dou-campos td{padding:3px 0;font-size:14px}.dou-bloco{margin:8px 0;padding:8px 10px;background:#f7f7f4;border-radius:8px}
  .dou-texto{white-space:pre-wrap;font-size:13px;max-height:320px;overflow:auto;padding:8px;background:#fafaf7}.dou-msg{margin:8px 0;padding:8px 10px;background:#e6f2ea;border-radius:8px}`;
  document.head.appendChild(s);
})();
