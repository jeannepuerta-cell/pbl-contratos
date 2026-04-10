/**
 * SERVIDOR — SISTEMA DE GERAÇÃO DE CONTRATOS PBL COMPRA
 * ======================================================
 * Instale: npm install express
 * Rode:    node servidor.js
 * Acesse:  http://localhost:3000
 */

const express = require('express');
const path    = require('path');
const fs      = require('fs');
const {
  Document, Packer, Paragraph, TextRun,
  AlignmentType, UnderlineType,
} = require('docx');

const app  = express();
const PORT = 3000;

app.use(express.json());
app.use(express.static(__dirname));

// ─── HELPERS ────────────────────────────────────────────────────────────────
const normal = (text, opts = {}) => new TextRun({ text: String(text||''), font:"Arial", size:24, ...opts });
const bold   = (text, opts = {}) => normal(text, { bold:true, ...opts });
const par    = (children, align = AlignmentType.JUSTIFIED) =>
  new Paragraph({ children, alignment:align, spacing:{after:160, line:276} });
const parRecuado = (children) =>
  new Paragraph({ children, alignment:AlignmentType.JUSTIFIED, spacing:{after:160,line:276}, indent:{left:720} });
const vazio = () => new Paragraph({ children:[normal('')], spacing:{after:120} });

function valorExtenso(n) {
  if (!n||isNaN(n)) return '';
  const un =['','um','dois','três','quatro','cinco','seis','sete','oito','nove','dez','onze','doze','treze','quatorze','quinze','dezesseis','dezessete','dezoito','dezenove'];
  const dez=['','','vinte','trinta','quarenta','cinquenta','sessenta','setenta','oitenta','noventa'];
  const cen=['','cem','duzentos','trezentos','quatrocentos','quinhentos','seiscentos','setecentos','oitocentos','novecentos'];
  function g(n){ let r=''; if(n>=100){r+=cen[Math.floor(n/100)];n%=100;if(n)r+=' e ';} if(n>=20){r+=dez[Math.floor(n/10)];n%=10;if(n)r+=' e ';} if(n>0)r+=un[n]; return r; }
  const int=Math.floor(n), cts=Math.round((n-int)*100);
  let res='';
  if(int>=1000){res+=g(Math.floor(int/1000))+' mil';const r=int%1000;if(r)res+=' e '+g(r);}
  else if(int>0)res+=g(int);
  res+=int===1?' real':' reais';
  if(cts>0)res+=' e '+g(cts)+(cts===1?' centavo':' centavos');
  return res;
}

function fmtValor(n){ return 'R$ '+Number(n).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2}); }

function getObjeto(d) {
  if(d.tipo_cessao==='sucumbencia') return {desc:'dos honorários sucumbenciais',curto:'honorários sucumbenciais',englobados:'o montante dos honorários sucumbenciais',paragrafoUnico:null};
  if(d.tipo_cessao==='honorarios')  return {desc:'dos honorários contratuais',curto:'honorários contratuais',englobados:'o montante dos honorários contratuais',paragrafoUnico:null};
  if(d.tipo_cessao==='integral')    return {desc:'dos direitos creditórios disponíveis',curto:'direitos creditórios disponíveis',englobados:'o montante de valores principais, honorários contratuais e honorários sucumbenciais',paragrafoUnico:'São objetos da presente cessão o crédito principal, os honorários contratuais e os honorários sucumbenciais.'};
  const mapa={principal:'o crédito principal',honorarios:'os honorários contratuais',sucumbencia:'os honorários sucumbenciais'};
  const lista=(d.creditos_personalizados||[]).map(c=>mapa[c]).filter(Boolean);
  const txt=lista.length>1?lista.slice(0,-1).join(', ')+' e '+lista[lista.length-1]:(lista[0]||'');
  return {desc:'dos direitos creditórios disponíveis',curto:'direitos creditórios disponíveis',englobados:txt,paragrafoUnico:lista.length>1?'São objetos da presente cessão '+txt+'.':null};
}

function blocoCedente(prefixo, d, isAdv) {
  const f = k => d[prefixo+k]||'';
  return [
    par([bold('CEDENTE: '), normal(f('nome'), {underline:{type:UnderlineType.SINGLE}})]),
    par([normal('Profissão: '+f('profissao')+'   Nacionalidade: '+f('nacionalidade')+'   Estado Civil: '+f('estado_civil')+'   Nascimento: '+f('nascimento'))]),
    isAdv
      ? par([normal('OAB/'+f('oab_uf')+': '+f('oab_numero')+'   CPF: '+f('cpf')+(f('telefone')?'   Telefone: '+f('telefone'):''))])
      : par([normal((f('rg')?'RG: '+f('rg')+'   ':'')+'CPF: '+f('cpf')+(f('telefone')?'   Telefone: '+f('telefone'):''))]),
    par([normal('Residente: '+f('endereco'))]),
    par([normal('Bairro: '+f('bairro')+'   Cidade: '+f('cidade')+'   UF: '+f('uf')+'   CEP: '+f('cep'))]),
    vazio(),
  ];
}

function montarContrato(d) {
  const obj    = getObjeto(d);
  const plural = !!d.tem_segundo_cedente;
  const cedRef = plural?'OS CEDENTES':'O CEDENTE';
  const isAdv1 = d.tipo_cessao==='sucumbencia'||d.tipo_cessao==='honorarios';
  const vFmt   = fmtValor(d.valor_fechado);
  const vExt   = valorExtenso(d.valor_fechado);

  return new Document({ sections:[{ properties:{page:{size:{width:11906,height:16838},margin:{top:1134,right:1134,bottom:1134,left:1134}}},
    children:[
      new Paragraph({children:[bold('CONTRATO DE CESSÃO DE CRÉDITO DE AÇÃO JUDICIAL')],alignment:AlignmentType.CENTER,spacing:{after:80}}),
      new Paragraph({children:[normal('Nº '+(d.nr_contrato||''))],alignment:AlignmentType.CENTER,spacing:{after:240}}),
      ...blocoCedente('c1_',d,isAdv1),
      ...(plural?blocoCedente('c2_',d,true):[]),
      par([bold('CESSIONÁRIA: '),normal('PBL - COMPRA DE CRÉDITOS JUDICIAIS LTDA'),normal(', pessoa jurídica de direito privado, CNPJ 27.192.535/0001-68, domiciliada na Av. Prefeito Osmar Cunha, 183, sala 701, Bloco A, Edifício Ceisa Center, Centro, Florianópolis/SC, CEP 88015-100, neste ato representada pelo seu sócio administrador, '),bold('PIERCARLO BLANDO'),normal(', brasileiro, divorciado, empresário, RG 2.786.902, CPF 000.064.779-92, domiciliado no mesmo endereço da pessoa jurídica.')]),
      vazio(),
      par([bold('Cláusula 1ª: '),normal('O presente contrato tem como objeto a transferência total à CESSIONÁRIA '+obj.desc+' de que '+(plural?'são titulares os CEDENTES':'é titular o CEDENTE')+', vinculados ao Processo nº '+(d.processo_numero||'')+', em tramitação na '+(d.vara||'')+' da Comarca de '+(d.comarca||'')+', que tem '+(d.autor_nome||'')+' como autor'+(plural&&d.tipo_cessao==='integral'?', o SEGUNDO CEDENTE como Procurador do Autor':'')+' e '+(d.reu_nome||'')+' como Réu, tendo a CESSIONÁRIA ciência plena de seu conteúdo.')]),
      ...(obj.paragrafoUnico?[parRecuado([bold('Parágrafo único: '),normal(obj.paragrafoUnico)])]:[]),
      vazio(),
      par([bold('Cláusula 2ª: '),normal('Os direitos creditórios disponíveis a que se refere a Cláusula 1ª correspondem ao valor total que couber '+(plural?'aos CEDENTES':'ao CEDENTE')+' no referido processo, incluídos correção monetária, juros, multas e pagamentos complementares até o arquivamento definitivo do processo, após o devido abatimento das obrigações legais.')]),
      vazio(),
      par([bold('Cláusula 3ª: '),normal(cedRef+', pelo presente instrumento, ced'+(plural?'em':'e')+' e transfer'+(plural?'em':'e')+' à CESSIONÁRIA, de forma irrevogável e irretratável, a totalidade dos direitos creditórios referentes a '+obj.curto+' disponíve'+(plural?'is':'l')+' vinculad'+(plural?'os':'o')+' ao processo a que se refere a Cláusula 1ª, nos termos referidos na Cláusula 2ª, pelo valor total de '+vFmt+' ('+vExt+'), que serão pagos por meio de transferência bancária no ato da assinatura d'+(plural?'os CEDENTES':'o CEDENTE')+' no presente contrato.')]),
      parRecuado([bold('Parágrafo primeiro: '),normal('O presente contrato somente terá validade após a comprovação do pagamento a que se refere ao caput da presente cláusula.')]),
      parRecuado([bold('Parágrafo segundo: '),normal('No valor indicado no caput do presente artigo estão englobados '+obj.englobados+', sendo que o montante será pago para a conta de titularidade d'+(plural?'o SEGUNDO CEDENTE':'o CEDENTE')+', via transferência bancária'+(d.incluir_dados_bancarios&&d.banco?', Banco '+d.banco+(d.agencia?', Ag. '+d.agencia:'')+(d.conta?', Conta '+d.conta+' ('+(d.tipo_conta||'Corrente')+')':'')+'':'')+'., que deverá fazer a prestação de contas com '+(plural?'seu cliente, ora PRIMEIRO CEDENTE.':'o advogado representante.'))]),
      ...(d.observacoes_negociacao?[vazio(),parRecuado([bold('Parágrafo terceiro — condições específicas da negociação: '),normal(d.observacoes_negociacao)])]:[]),
      vazio(),
      par([bold('Cláusula 4ª: '),normal(cedRef+', após a efetivação da transferência bancária do preço da cessão, no prazo a que se refere a Cláusula 3ª, d'+(plural?'ão':'á')+' plena, rasa, geral e irrevogável quitação do seu pagamento para nada mais repetir ou reclamar, seja a que título for, em razão desta avença, nos autos do processo indicado na Cláusula 1ª, assumindo, inclusive, suas obrigações tributárias na forma da legislação em vigor.')]),
      vazio(),
      par([bold('Cláusula 5ª: '),normal(cedRef+' declar'+(plural?'am':'a')+' que não negoci'+(plural?'aram':'ou')+' e nem negociar'+(plural?'ão':'á')+' estes direitos creditórios com terceiros, sendo atualmente legítim'+(plural?'os':'o')+' e únic'+(plural?'os':'o')+' proprietári'+(plural?'os':'o')+' dos direitos em questão, com plenos poderes para deles dispor.')]),
      vazio(),
      par([bold('Cláusula 6ª: '),normal('A CESSIONÁRIA assumirá os riscos do negócio jurídico, responsabilizando-se pela solvência do devedor.')]),
      vazio(),
      par([bold('Cláusula 7ª: '),normal('O presente contrato passa a vigorar entre as partes a partir de sua assinatura.')]),
      vazio(),
      par([bold('Cláusula 8ª: '),normal('Para dirimir quaisquer controvérsias oriundas do presente contrato, as partes elegem o foro da Comarca de Florianópolis/SC;')]),
      vazio(),
      par([normal('Por estarem assim justos e contratados, firmam o presente instrumento, em duas vias de igual teor, juntamente com 2 (duas) testemunhas.')]),
      vazio(),vazio(),
      new Paragraph({children:[normal((d.cidade_assinatura||'')+'/'+( d.uf_assinatura||'')+', '+(d.data_assinatura||'')+'.') ],alignment:AlignmentType.CENTER,spacing:{after:480}}),
      new Paragraph({children:[normal('CEDENTE: '+(d.c1_nome||'')+(isAdv1&&d.c1_oab_uf?' (OAB/'+d.c1_oab_uf+' '+d.c1_oab_numero+')':''))],alignment:AlignmentType.CENTER,spacing:{after:480}}),
      ...(plural?[new Paragraph({children:[normal('CEDENTE: '+(d.c2_nome||'')+(d.c2_oab_uf?' (OAB/'+d.c2_oab_uf+' '+d.c2_oab_numero+')':''))],alignment:AlignmentType.CENTER,spacing:{after:480}})]:[]),
      new Paragraph({children:[normal('Representante legal da Cessionária')],alignment:AlignmentType.CENTER,spacing:{after:80}}),
      new Paragraph({children:[normal('Piercarlo Blando')],alignment:AlignmentType.CENTER,spacing:{after:640}}),
      par([bold('Testemunhas')]),
      vazio(),
      par([normal('Assinatura: ___________________________________   Assinatura: ___________________________________')]),
      par([normal('Nome: ___________________________________         Nome: ___________________________________')]),
      par([normal('CPF: ___________________________________           CPF: ___________________________________')]),
    ]
  }]});
}

// ─── ROTA DE GERAÇÃO ────────────────────────────────────────────────────────
app.post('/gerar', async (req, res) => {
  try {
    const dados = req.body;
    const doc   = montarContrato(dados);
    const buf   = await Packer.toBuffer(doc);
    const nome  = 'contrato_'+( dados.nr_contrato||'novo')+'_'+(dados.c1_nome||'cedente').split(' ')[0]+'.docx';
    res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition','attachment; filename="'+nome+'"');
    res.send(buf);
  } catch(e) {
    console.error(e);
    res.status(500).json({erro: e.message});
  }
});

app.listen(PORT, () => console.log('Sistema PBL rodando em http://localhost:'+PORT));
