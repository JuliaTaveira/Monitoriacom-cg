const express = require('express');
const multer = require('multer');
const XLSX = require('xlsx');
const fetch = require('node-fetch');
const path = require('path');
const fs = require('fs');

const app = express();
const upload = multer({ dest: 'uploads/' });

app.use(express.json());
app.use(express.static('public'));

// Processo comercial completo para o prompt da IA
const PROCESSO_COMERCIAL = `
PROCESSO COMERCIAL CHINA GATE — CRITÉRIOS DE MONITORIA

PONTUAÇÃO: começa em 100 pontos. Deduções:
- Investimento não obtido antes da proposta: -15
- Produto não obtido antes da proposta: -15
- Conversão da oportunidade no SF fora da data correta: -15
- Atividades não abertas no SF: -15
- Proposta de serviço incorreta: -10
- Desqualificação incorreta no SF (só não venda): -10
- Motivo para importar não perguntado: -5
- Empresa não perguntada: -5
- Forma de pagamento não confirmada (se chegou nessa etapa): -5
- Link de pagamento não enviado (se chegou nessa etapa): -5
- Mensagem padrão de fechamento não enviada (só venda): -5

TEMPO DE PRIMEIRA RESPOSTA (do 1º contato até 1ª resposta do consultor):
- Até 5 min: sem dedução
- 5-10 min: -10 (Baixo)
- 10min-1h: -15 (Médio)
- 1h-5h: -20 (Alto)
- Acima 5h: -25 (Grave)

TEMPO ENTRE MENSAGENS (ao longo da conversa):
- Até 15 min: sem dedução
- 15-30 min: -10 (Baixo)
- 30min-2h: -15 (Médio)
- 2h-5h: -20 (Alto)
- Acima 5h: -25 (Grave)
- Aplica somente o pior caso encontrado

CONTATO FORA DOS CANAIS OFICIAIS:
- Trecho pequeno fora: -10 (Baixo)
- Parte relevante fora: -15 (Médio)
- Etapas críticas parcialmente fora: -20 (Alto)
- Maior parte ou etapas críticas fora: -25 (Grave)

CLASSIFICAÇÃO FINAL:
- 75-100: Excelente
- 60-74: Regular
- Abaixo de 60: Abaixo do padrão

PROPOSTAS DISPONÍVEIS:
- Importação Digital Premium: lead com produto definido, conduz processo ativamente
- Importação Digital Black: lead quer terceirizar busca e negociação com fornecedores
- Pesquisa de Fornecedor: lead sem fornecedor definido na China

REGRAS IMPORTANTES:
- Se o lead informou produto/investimento espontaneamente antes da proposta, não deduz ponto
- Conversão da oportunidade deve ser na data em que o lead respondeu qualificação e demonstrou interesse, NÃO na data do pagamento
- Horário comercial: seg-sex 08h-12h e 13h-18h (não penalizar mensagens fora desse horário)
`;

// Prompt para análise de cada atendimento
function buildPrompt(conversa, semanas, avaliador) {
  return `Você é um avaliador especialista de monitoria comercial da China Gate Importações.

${PROCESSO_COMERCIAL}

Analise o histórico de atendimento abaixo e responda SOMENTE com um objeto JSON válido, sem explicações antes ou depois, sem markdown, sem blocos de código.

HISTÓRICO DO ATENDIMENTO:
${conversa}

Retorne exatamente este JSON preenchido (use null para campos desconhecidos):
{
  "semanas": "${semanas || ''}",
  "ticket": "código MS-XXXXX se identificável",
  "nome_cliente": "nome do cliente",
  "telefone": "telefone se identificável",
  "email": "email se identificável",
  "nome_consultor": "nome do consultor identificado na conversa",
  "nome_avaliador": "${avaliador || ''}",
  "inicio_atendimento": "DD/MM/AAAA",
  "encerramento_atendimento": "DD/MM/AAAA",
  "possui_ligacao": "Sim ou Não",
  "possui_nc_ligacao": "Sim ou Não ou null",
  "nc_observadas_ligacao": "descrição ou null",
  "descricao_ligacao": "descrição ou null",
  "nota": 0,
  "avaliacao_qualitativa": "texto completo da avaliação qualitativa descrevendo pontos de atenção identificados",
  "venda_realizada": "Sim ou Não",
  "proposta_servico": "Importação Digital Premium ou Importação Digital Black ou Pesquisa de Fornecedor",
  "qualificacao_correta": "Sim ou Não",
  "perguntou_investimento": "Sim ou Não",
  "perguntou_produto": "Sim ou Não",
  "perguntou_empresa": "Sim ou Não",
  "perguntou_motivo": "Sim ou Não",
  "cliente_possui_empresa": "Sim ou Não",
  "nicho_empresa": "nicho ou null",
  "valor_investimento": "valor informado ou null",
  "produto_importar": "produto(s) informado(s) ou null",
  "proposta_correta": "Sim ou Não",
  "qual_proposta_correta": "nome da proposta correta ou null",
  "forma_pagamento_confirmada": "Sim ou Não ou N/A",
  "link_pagamento_enviado": "Sim ou Não ou N/A",
  "msg_fechamento_enviada": "Sim ou Não ou N/A",
  "conversao_data_correta": "Sim ou Não",
  "data_deveria_conversao": "DD/MM/AAAA ou null",
  "data_realizou_conversao": "DD/MM/AAAA ou null",
  "infos_basicas_sf": "Sim ou Não",
  "qual_info_faltando": "campo faltando ou null",
  "atividades_abertas_sf": "Sim ou Não",
  "link_salesforce": "URL se identificável ou null",
  "desqualificacao_correta_sf": "Sim ou Não ou N/A",
  "motivo_real_desqualificacao": "motivo real ou null",
  "preenchido_desqualificacao": "o que foi preenchido ou null",
  "quando_parou_responder": "etapa em que o lead parou ou null",
  "tempo_primeira_resposta_consta": "Consta ou Não consta",
  "tempo_primeira_resposta_impacto": "Baixo Impacto ou Impacto Médio ou Impacto Alto ou Grave ou null",
  "tempo_resposta_consta": "Consta ou Não consta",
  "tempo_resposta_impacto": "Baixo Impacto ou Impacto Médio ou Impacto Alto ou Grave ou null",
  "falha_tom_consta": "Consta ou Não consta",
  "duvidas_nao_esclarecidas_consta": "Consta ou Não consta",
  "contato_fora_canal_consta": "Consta ou Não consta",
  "contato_fora_canal_impacto": "Baixo Impacto ou Impacto Médio ou Impacto Alto ou Grave ou null",
  "deducoes_detalhadas": {
    "investimento_nao_obtido": 0,
    "produto_nao_obtido": 0,
    "conversao_data_errada": 0,
    "atividades_nao_abertas": 0,
    "proposta_incorreta": 0,
    "desqualificacao_incorreta": 0,
    "motivo_importar_nao_perguntado": 0,
    "empresa_nao_perguntada": 0,
    "forma_pagamento_nao_confirmada": 0,
    "link_nao_enviado": 0,
    "msg_fechamento_nao_enviada": 0,
    "tempo_primeira_resposta": 0,
    "tempo_entre_mensagens": 0,
    "contato_fora_canal": 0
  }
}`;
}

// Chama a API da Anthropic
async function analisarAtendimento(conversa, semanas, avaliador) {
  const apiKey = process.env.ANTHROPIC_API_KEY;
  if (!apiKey) throw new Error('ANTHROPIC_API_KEY não configurada nos Secrets');

  const response = await fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01'
    },
    body: JSON.stringify({
      model: 'claude-sonnet-4-20250514',
      max_tokens: 4000,
      messages: [{ role: 'user', content: buildPrompt(conversa, semanas, avaliador) }]
    })
  });

  if (!response.ok) {
    const err = await response.text();
    throw new Error(`Erro na API Anthropic: ${response.status} — ${err}`);
  }

  const data = await response.json();
  const text = data.content[0].text.trim();

  try {
    return JSON.parse(text);
  } catch {
    // Tenta extrair JSON se vier com texto extra
    const match = text.match(/\{[\s\S]*\}/);
    if (match) return JSON.parse(match[0]);
    throw new Error('Resposta da IA não é um JSON válido: ' + text.substring(0, 200));
  }
}

// Gera o xlsx de resultado
function gerarXlsx(resultados) {
  const wb = XLSX.utils.book_new();

  // Aba principal com todos os campos
  const headers = [
    'SEMANAS', 'TICKET', 'NOME DO CLIENTE', 'TELEFONE', 'E-MAIL',
    'CONSULTOR', 'AVALIADOR', 'INÍCIO', 'ENCERRAMENTO',
    'VENDA REALIZADA', 'NOTA', 'CLASSIFICAÇÃO',
    'PROPOSTA ENVIADA', 'PROPOSTA CORRETA?', 'QUAL PROPOSTA CORRETA',
    'QUALIFICAÇÃO CORRETA?',
    'PERGUNTOU INVESTIMENTO?', 'PERGUNTOU PRODUTO?',
    'PERGUNTOU EMPRESA?', 'PERGUNTOU MOTIVO?',
    'CLIENTE POSSUI EMPRESA?', 'NICHO', 'VALOR INVESTIMENTO', 'PRODUTO',
    'FORMA PAGAMENTO CONFIRMADA?', 'LINK PAGAMENTO ENVIADO?', 'MSG FECHAMENTO?',
    'CONVERSÃO DATA CORRETA?', 'DATA DEVERIA CONVERTER', 'DATA CONVERTEU',
    'INFOS SF PREENCHIDAS?', 'INFO FALTANDO', 'ATIVIDADES ABERTAS SF?',
    'LIGAÇÃO?', 'NC LIGAÇÃO?', 'DESC LIGAÇÃO',
    'T. PRIMEIRA RESPOSTA', 'T. PRIMEIRA RESPOSTA IMPACTO',
    'T. ENTRE MENSAGENS', 'T. ENTRE MENSAGENS IMPACTO',
    'FALHA TOM?', 'DÚVIDAS NÃO ESCLARECIDAS?',
    'FORA DO CANAL?', 'FORA DO CANAL IMPACTO',
    'DESQUALIF. SF CORRETA?', 'MOTIVO REAL DESQUALIF.', 'PREENCHIDO DESQUALIF.',
    'QUANDO PAROU RESPONDER',
    'AVALIAÇÃO QUALITATIVA',
    'LINK SALESFORCE',
    'DED. INVESTIMENTO', 'DED. PRODUTO', 'DED. CONVERSÃO', 'DED. ATIVIDADES SF',
    'DED. PROPOSTA', 'DED. DESQUALIF.', 'DED. MOTIVO', 'DED. EMPRESA',
    'DED. FORMA PGTO', 'DED. LINK', 'DED. MSG FECHAMENTO',
    'DED. T. PRIMEIRA RESPOSTA', 'DED. T. MENSAGENS', 'DED. CANAL'
  ];

  const rows = [headers];

  for (const r of resultados) {
    const classificacao = r.nota >= 75 ? 'Excelente' : r.nota >= 60 ? 'Regular' : 'Abaixo do padrão';
    const d = r.deducoes_detalhadas || {};
    rows.push([
      r.semanas, r.ticket, r.nome_cliente, r.telefone, r.email,
      r.nome_consultor, r.nome_avaliador, r.inicio_atendimento, r.encerramento_atendimento,
      r.venda_realizada, r.nota, classificacao,
      r.proposta_servico, r.proposta_correta, r.qual_proposta_correta,
      r.qualificacao_correta,
      r.perguntou_investimento, r.perguntou_produto,
      r.perguntou_empresa, r.perguntou_motivo,
      r.cliente_possui_empresa, r.nicho_empresa, r.valor_investimento, r.produto_importar,
      r.forma_pagamento_confirmada, r.link_pagamento_enviado, r.msg_fechamento_enviada,
      r.conversao_data_correta, r.data_deveria_conversao, r.data_realizou_conversao,
      r.infos_basicas_sf, r.qual_info_faltando, r.atividades_abertas_sf,
      r.possui_ligacao, r.possui_nc_ligacao, r.descricao_ligacao,
      r.tempo_primeira_resposta_consta, r.tempo_primeira_resposta_impacto,
      r.tempo_resposta_consta, r.tempo_resposta_impacto,
      r.falha_tom_consta, r.duvidas_nao_esclarecidas_consta,
      r.contato_fora_canal_consta, r.contato_fora_canal_impacto,
      r.desqualificacao_correta_sf, r.motivo_real_desqualificacao, r.preenchido_desqualificacao,
      r.quando_parou_responder,
      r.avaliacao_qualitativa,
      r.link_salesforce,
      d.investimento_nao_obtido, d.produto_nao_obtido, d.conversao_data_errada, d.atividades_nao_abertas,
      d.proposta_incorreta, d.desqualificacao_incorreta, d.motivo_importar_nao_perguntado, d.empresa_nao_perguntada,
      d.forma_pagamento_nao_confirmada, d.link_nao_enviado, d.msg_fechamento_nao_enviada,
      d.tempo_primeira_resposta, d.tempo_entre_mensagens, d.contato_fora_canal
    ]);
  }

  const ws = XLSX.utils.aoa_to_sheet(rows);

  // Largura das colunas
  ws['!cols'] = headers.map((h, i) => {
    if (i === 48) return { wch: 80 }; // avaliação qualitativa
    if (h.startsWith('DED.')) return { wch: 18 };
    if (h.length > 25) return { wch: 30 };
    return { wch: Math.max(h.length + 2, 15) };
  });

  XLSX.utils.book_append_sheet(wb, ws, 'Monitorias');

  // Aba resumo por consultor
  const porConsultor = {};
  for (const r of resultados) {
    const c = r.nome_consultor || 'Desconhecido';
    if (!porConsultor[c]) porConsultor[c] = { notas: [], vendas: 0, total: 0 };
    porConsultor[c].notas.push(r.nota);
    porConsultor[c].total++;
    if (r.venda_realizada === 'Sim') porConsultor[c].vendas++;
  }

  const resumoHeaders = ['CONSULTOR', 'QTD ATENDIMENTOS', 'NOTA MÉDIA', 'TAXA CONVERSÃO', 'CLASSIFICAÇÃO'];
  const resumoRows = [resumoHeaders];
  for (const [cons, dados] of Object.entries(porConsultor)) {
    const media = Math.round(dados.notas.reduce((a, b) => a + b, 0) / dados.notas.length);
    const taxa = Math.round((dados.vendas / dados.total) * 100) + '%';
    const classif = media >= 75 ? 'Excelente' : media >= 60 ? 'Regular' : 'Abaixo do padrão';
    resumoRows.push([cons, dados.total, media, taxa, classif]);
  }

  const wsResumo = XLSX.utils.aoa_to_sheet(resumoRows);
  wsResumo['!cols'] = [{ wch: 25 }, { wch: 20 }, { wch: 15 }, { wch: 18 }, { wch: 20 }];
  XLSX.utils.book_append_sheet(wb, wsResumo, 'Resumo por Consultor');

  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
}

// Rota: processar planilha de entrada
app.post('/api/processar', upload.single('planilha'), async (req, res) => {
  if (!req.file) return res.status(400).json({ erro: 'Nenhum arquivo enviado' });

  try {
    const wb = XLSX.readFile(req.file.path);
    const ws = wb.Sheets[wb.SheetNames[0]];
    const dados = XLSX.utils.sheet_to_json(ws, { defval: '' });

    if (dados.length === 0) {
      return res.status(400).json({ erro: 'Planilha vazia ou sem dados reconhecíveis' });
    }

    const semanas = req.body.semanas || '';
    const avaliador = req.body.avaliador || '';
    const total = dados.length;
    const resultados = [];
    const erros = [];

    // Processa em lote (sequencial para não sobrecarregar a API)
    for (let i = 0; i < dados.length; i++) {
      const linha = dados[i];
      // Monta o texto da conversa a partir de todos os campos da linha
      const conversa = Object.entries(linha)
        .filter(([, v]) => v !== '' && v !== null && v !== undefined)
        .map(([k, v]) => `${k}: ${v}`)
        .join('\n');

      try {
        const resultado = await analisarAtendimento(conversa, semanas, avaliador);
        resultados.push(resultado);
      } catch (err) {
        erros.push({ linha: i + 1, erro: err.message });
        resultados.push({
          semanas, nome_consultor: linha['NOME DO CONSULTOR'] || linha['Consultor'] || '',
          nome_cliente: linha['NOME DO CLIENTE'] || linha['Cliente'] || `Linha ${i + 1}`,
          nota: 0, avaliacao_qualitativa: `ERRO AO PROCESSAR: ${err.message}`,
          venda_realizada: 'N/A', deducoes_detalhadas: {}
        });
      }

      // Envia progresso via headers (simples)
      console.log(`Processado ${i + 1}/${total}`);
    }

    // Limpa arquivo temporário
    fs.unlinkSync(req.file.path);

    const xlsxBuffer = gerarXlsx(resultados);

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="monitoria_processada_${Date.now()}.xlsx"`);
    res.setHeader('X-Total-Processados', total);
    res.setHeader('X-Erros', erros.length);
    res.send(xlsxBuffer);

  } catch (err) {
    if (req.file && fs.existsSync(req.file.path)) fs.unlinkSync(req.file.path);
    res.status(500).json({ erro: err.message });
  }
});

// Rota: analisar texto único (conversa colada manualmente)
app.post('/api/analisar-texto', async (req, res) => {
  const { conversa, semanas, avaliador } = req.body;
  if (!conversa) return res.status(400).json({ erro: 'Texto da conversa não enviado' });

  try {
    const resultado = await analisarAtendimento(conversa, semanas, avaliador);
    res.json(resultado);
  } catch (err) {
    res.status(500).json({ erro: err.message });
  }
});

// Rota: verificar se API key está configurada
app.get('/api/status', (req, res) => {
  const ok = !!process.env.ANTHROPIC_API_KEY;
  res.json({ api_configurada: ok, versao: '1.0.0' });
});

// Rota: exportar resultado individual como xlsx
app.post('/api/exportar-individual', (req, res) => {
  const resultado = req.body;
  if (!resultado) return res.status(400).json({ erro: 'Nenhum dado enviado' });
  try {
    const buffer = gerarXlsx([resultado]);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="monitoria_${resultado.ticket || 'resultado'}.xlsx"`);
    res.send(buffer);
  } catch (err) {
    res.status(500).json({ erro: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Monitoria CG rodando na porta ${PORT}`));
