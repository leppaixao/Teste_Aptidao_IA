// ─── SETUP ────────────────────────────────────────────────────────────────────
// StackBlitz: stackblitz.com → New Project → React → substituir src/App.jsx
// Local:  npm create vite@latest meu-pdi -- --template react
//         cd meu-pdi && npm install && npm install xlsx
//         Substituir src/App.jsx por este arquivo → npm run dev
// ─────────────────────────────────────────────────────────────────────────────
import { useState, useRef } from "react";
import * as XLSX from "xlsx";

// ── Design tokens ─────────────────────────────────────────────────────────────
const T = {
  navy:"#0D2137",navy2:"#0A1628",ink:"#1A2744",slate:"#2D3F66",
  mid:"#4A6090",sky:"#6B9BD2",frost:"#B8D4F0",fog:"#E8F0FB",
  white:"#FFFFFF",gold:"#F9A825",amber:"#F5C842",
  teal:"#00796B",ltteal:"#E0F2F1",blue:"#1565C0",ltblue:"#E3F2FD",
  orange:"#E65100",ltorang:"#FFF3E0",purple:"#4A148C",ltpurp:"#F3E5F5",
  pink:"#E91E63",pinklt:"#FCE4EC",green:"#2E7D32",ltgreen:"#E8F5E9",
  red:"#C62828",coral:"#F07850",gray:"#37474F",lgray:"#F5F7FA",
  stripe:"#EBF0FA",border:"#D0DCF0",input:"#FFFDE7",marco:"#FFF9C4",
  sage:"#4A9B6F",devbg:"#E8EAF6",databg:"#E0F2F1",
  secbg:"#FBE9E7",cloudbg:"#E3F2FD",mgmtbg:"#F3E5F5",crebg:"#FCE4EC",
  violet:"#7B5EA7",rose:"#E8476A",
};

const DIMENSIONS = {
  SIS:{label:"Sistemas & Lógica",   icon:"⚙️",color:T.sky},
  CRI:{label:"Criatividade Visual", icon:"🎨",color:T.rose},
  DAD:{label:"Dados & Análise",     icon:"📊",color:T.teal},
  HUM:{label:"Pessoas & Linguagem", icon:"💬",color:T.violet},
  EST:{label:"Estratégia & Negócio",icon:"🎯",color:T.gold},
  SEC:{label:"Segurança & Ética",   icon:"🛡️",color:T.coral},
};

const IA_AREAS = [
  {id:"pm",  title:"AI Product Management",             icon:"🎯",color:T.gold,
   desc:"Liderança de produtos e projetos com IA, roadmap, visão estratégica e stakeholders.",
   roles:["AI Product Manager","AI Project Manager","Agile Coach IA","AI Scrum Master"],
   tools:["Jira","ClickUp","LangChain","Notion","Power BI"],
   dims:{EST:5,HUM:5,SIS:3,DAD:3,CRI:2,SEC:2},trilha:"A"},
  {id:"arq", title:"Arquitetura de Soluções com IA",    icon:"🏗️",color:T.violet,
   desc:"Design de sistemas inteligentes, integração de agentes, arquitetura cloud e corporativa.",
   roles:["AI Solution Architect","Enterprise AI Architect","Cloud AI Engineer"],
   tools:["AWS","Azure","LangGraph","BPMN","Docker","Terraform"],
   dims:{SIS:5,EST:4,DAD:3,SEC:3,HUM:2,CRI:2},trilha:"A"},
  {id:"cri", title:"IA Criativa & Generativa",          icon:"🎨",color:T.rose,
   desc:"Geração de imagem, vídeo, áudio e conteúdo criativo com modelos generativos.",
   roles:["AI Artist","Prompt Engineer Criativo","Content Creator IA","Visual AI Director"],
   tools:["Midjourney","Stable Diffusion","RunwayML","ElevenLabs","ComfyUI"],
   dims:{CRI:5,HUM:4,EST:3,SIS:2,DAD:1,SEC:1},trilha:"B"},
  {id:"nlp", title:"NLP & IA Conversacional",           icon:"💬",color:"#9B6DD4",
   desc:"Agentes conversacionais, RAG, chatbots, análise de sentimento e modelos de linguagem.",
   roles:["NLP Engineer","Conversational AI Designer","RAG Specialist","Prompt Engineer"],
   tools:["LangChain","OpenAI API","Hugging Face","Rasa","LlamaIndex"],
   dims:{HUM:5,SIS:4,DAD:3,CRI:3,EST:3,SEC:2},trilha:"A"},
  {id:"dat", title:"Data Science & IA Analítica",       icon:"📊",color:T.teal,
   desc:"Modelos preditivos, análise de dados, visualização e inteligência de negócio.",
   roles:["Data Scientist","BI com IA","Analytics Engineer","AI Analyst"],
   tools:["Python","scikit-learn","Power BI","SQL","TensorFlow"],
   dims:{DAD:5,SIS:4,EST:3,HUM:2,CRI:2,SEC:2},trilha:"A"},
  {id:"eth", title:"Governança, Ética & Segurança em IA",icon:"🛡️",color:T.coral,
   desc:"Compliance de IA, LGPD, auditoria de modelos, mitigação de vieses e AI safety.",
   roles:["AI Ethics Officer","AI Compliance","AI Auditor","AI Safety Researcher"],
   tools:["ISO 27001","OWASP","AI Act","LGPD","Explainability tools"],
   dims:{SEC:5,HUM:4,EST:4,DAD:3,SIS:3,CRI:1},trilha:"A"},
  {id:"eng", title:"Engenharia de IA & MLOps",          icon:"⚙️",color:T.sky,
   desc:"Deploy de modelos, pipelines de dados, infraestrutura de ML em produção.",
   roles:["ML Engineer","MLOps Engineer","Data Engineer","AI Infrastructure"],
   tools:["Python","Docker","Kubernetes","Airflow","MLflow"],
   dims:{SIS:5,DAD:4,EST:2,CRI:1,HUM:1,SEC:3},trilha:"A"},
];

const TESTS = [
  {id:"holland",name:"Perfil de Interesses Vocacionais",
   subtitle:"Baseado na teoria RIASEC de John Holland (1959) — validado em +50 países",
   icon:"🧭",color:T.teal,duration:"4 min",
   questions:[
     {q:"Prefiro trabalhar com sistemas e máquinas a trabalhar com pessoas.",dims:{SIS:2,HUM:-1}},
     {q:"Sinto satisfação ao criar algo visualmente impactante do zero.",dims:{CRI:2}},
     {q:"Gosto de analisar grandes volumes de dados para encontrar padrões.",dims:{DAD:2}},
     {q:"Me energizo em conversas profundas sobre problemas humanos e sociais.",dims:{HUM:2,SEC:1}},
     {q:"Prefiro definir estratégias e planos de longo prazo a executar tarefas rotineiras.",dims:{EST:2}},
     {q:"Me preocupo profundamente com as consequências éticas das tecnologias.",dims:{SEC:2,HUM:1}},
     {q:"Tenho facilidade em aprender novas ferramentas técnicas e linguagens.",dims:{SIS:2,DAD:1}},
     {q:"Experimentos criativos me motivam mais do que processos padronizados.",dims:{CRI:2,EST:-1}},
     {q:"Sinto prazer em transformar dados confusos em insights claros.",dims:{DAD:2,CRI:1}},
     {q:"Tenho facilidade em explicar conceitos complexos para pessoas não técnicas.",dims:{HUM:2,EST:1}},
     {q:"Me atrai construir sistemas que funcionem de forma autônoma e confiável.",dims:{SIS:2,SEC:1}},
     {q:"Governança e compliance me parecem áreas relevantes e estimulantes.",dims:{SEC:2,EST:1}},
   ]},
  {id:"gardner",name:"Inteligências Múltiplas Aplicadas à IA",
   subtitle:"Adaptado da teoria de Howard Gardner (1983) — Harvard Project Zero",
   icon:"🧠",color:T.violet,duration:"5 min",
   questions:[
     {q:"Penso naturalmente em fluxos, sequências e algoritmos para resolver problemas.",dims:{SIS:2,DAD:1}},
     {q:"Tenho boa memória visual — consigo imaginar layouts e composições com facilidade.",dims:{CRI:2}},
     {q:"Aprendo melhor lendo e escrevendo do que vendo imagens ou ouvindo explicações.",dims:{HUM:2,DAD:1}},
     {q:"Consigo detectar rapidamente quando um resultado numérico ou modelo parece errado.",dims:{DAD:2,SIS:1}},
     {q:"Tenho habilidade para perceber como as pessoas se sentem e adaptar minha comunicação.",dims:{HUM:2,EST:1}},
     {q:"Reflito muito sobre meus próprios valores, motivações e propósito profissional.",dims:{SEC:2,HUM:1}},
     {q:"Consigo aprender rapidamente novas ferramentas e linguagens de programação.",dims:{SIS:2}},
     {q:"Me expresso melhor em formatos visuais (mapas, diagramas, storyboards) do que em textos.",dims:{CRI:2,SIS:1}},
     {q:"Tenho facilidade em identificar oportunidades de negócio em novas tecnologias.",dims:{EST:2,HUM:1}},
     {q:"Sinto-me motivado a questionar regras e padrões que parecem injustos ou imprecisos.",dims:{SEC:2,CRI:1}},
   ]},
  {id:"bigfive",name:"Traços de Personalidade para IA",
   subtitle:"Baseado no modelo Big Five (Costa & McCrae, 1992) — NEO Personality Inventory",
   icon:"🔬",color:T.sky,duration:"4 min",
   questions:[
     {q:"Prefiro projetos com muito espaço para experimentação a processos bem definidos.",dims:{CRI:2,SIS:-1}},
     {q:"Sou detalhista e me incomoda quando dados ou processos têm inconsistências.",dims:{DAD:2,SEC:1}},
     {q:"Gosto de trabalhar com muitas pessoas e projetos ao mesmo tempo.",dims:{HUM:2,EST:1}},
     {q:"Fico à vontade com ambiguidade — consigo tomar decisões com informações incompletas.",dims:{EST:2,CRI:1}},
     {q:"Tenho curiosidade intensa sobre como sistemas complexos funcionam por dentro.",dims:{SIS:2,DAD:1}},
     {q:"Sou naturalmente questionador sobre autoridade, normas e status quo.",dims:{SEC:1,CRI:1}},
     {q:"Prefiro construir soluções sólidas e duradouras a criar protótipos rápidos e imperfeitos.",dims:{SIS:1,SEC:1,CRI:-1}},
     {q:"Tenho facilidade em motivar e influenciar outras pessoas em torno de uma causa.",dims:{HUM:2,EST:2}},
     {q:"Sinto prazer genuíno em aprender algo completamente novo, mesmo sem aplicação imediata.",dims:{DAD:1,CRI:1,SIS:1}},
     {q:"Me preocupo com o impacto social das decisões que tomo profissionalmente.",dims:{SEC:2,HUM:1}},
   ]},
  {id:"cognitive",name:"Estilos Cognitivos & Processamento",
   subtitle:"Baseado em Riding & Cheema (1991) e Kolb (1984)",
   icon:"⚡",color:T.gold,duration:"4 min",
   questions:[
     {q:"Processo informações mais rapidamente vendo exemplos concretos do que lendo definições abstratas.",dims:{CRI:1,DAD:1}},
     {q:"Prefiro trabalhar de forma linear, passo a passo, a explorar múltiplos caminhos simultaneamente.",dims:{SIS:2,DAD:1}},
     {q:"Quando enfrento um problema novo, começo imaginando o resultado ideal antes de pensar no processo.",dims:{CRI:2,EST:1}},
     {q:"Aprendo mais fazendo do que lendo — preciso praticar para fixar o conhecimento.",dims:{SIS:1,CRI:1}},
     {q:"Consigo manter muitas variáveis e conexões em mente ao mesmo tempo sem me perder.",dims:{DAD:2,SIS:1}},
     {q:"Tendo a tomar decisões rápidas baseadas em intuição e experiência anterior.",dims:{EST:2,CRI:1}},
     {q:"Prefiro revisar e refinar meu trabalho várias vezes a entregar rápido e imperfeito.",dims:{SEC:1,DAD:1}},
     {q:"Me sinto mais produtivo trabalhando em problemas onde a solução não é óbvia.",dims:{CRI:2,SIS:1}},
     {q:"Gosto de criar estruturas, frameworks e classificações para organizar o conhecimento.",dims:{SIS:2,EST:1}},
     {q:"Consigo imaginar cenários futuros e planejar para múltiplas possibilidades.",dims:{EST:2,DAD:1}},
   ]},
  {id:"flow",name:"Mapa de Flow Profissional",
   subtitle:"Baseado na teoria de Flow de Csikszentmihalyi (1990) e pesquisa de engajamento Gallup",
   icon:"🌊",color:T.sage,duration:"3 min",
   questions:[
     {q:"Perco a noção do tempo quando estou programando ou configurando sistemas técnicos.",dims:{SIS:3}},
     {q:"Perco a noção do tempo quando estou criando algo visualmente — arte, design, vídeo.",dims:{CRI:3}},
     {q:"Perco a noção do tempo quando estou analisando dados e encontrando padrões ocultos.",dims:{DAD:3}},
     {q:"Perco a noção do tempo quando estou em conversas profundas ou ajudando pessoas.",dims:{HUM:3}},
     {q:"Perco a noção do tempo quando estou planejando estratégias e estruturando projetos.",dims:{EST:3}},
     {q:"Perco a noção do tempo quando estou investigando riscos, vulnerabilidades ou questões éticas.",dims:{SEC:3}},
     {q:"Me sinto mais realizado quando resolvo problemas técnicos complexos de forma elegante.",dims:{SIS:2,DAD:1}},
     {q:"Me sinto mais realizado quando vejo que minha criação gerou emoção ou impacto em alguém.",dims:{CRI:2,HUM:1}},
     {q:"Me sinto mais realizado quando uma decisão minha gera resultado mensurável de negócio.",dims:{EST:2,DAD:1}},
   ]},
  {id:"skills",name:"Inventário de Habilidades Práticas",
   subtitle:"Baseado no modelo T-shaped (Brown & Duguid) e CHA (Conhecimentos, Habilidades, Atitudes)",
   icon:"🛠️",color:T.coral,duration:"4 min",
   questions:[
     {q:"Tenho experiência prática com pelo menos uma linguagem de programação.",dims:{SIS:3,DAD:1}},
     {q:"Já criei conteúdo visual, audiovisual ou criativo para publicação profissional.",dims:{CRI:3}},
     {q:"Já trabalhei com planilhas, SQL ou ferramentas de análise de dados profissionalmente.",dims:{DAD:3}},
     {q:"Tenho experiência facilitando reuniões, workshops ou treinamentos para grupos.",dims:{HUM:3,EST:1}},
     {q:"Já gerenciei projetos com orçamento, cronograma e múltiplos stakeholders.",dims:{EST:3,HUM:1}},
     {q:"Tenho familiaridade com conceitos de segurança da informação, LGPD ou auditoria.",dims:{SEC:3}},
     {q:"Já usei ferramentas de IA generativa profissionalmente (não apenas como curiosidade).",dims:{CRI:2,SIS:1}},
     {q:"Tenho capacidade de ler e interpretar artigos técnicos em inglês com facilidade.",dims:{DAD:1,SIS:1}},
     {q:"Já participei de processos de tomada de decisão estratégica em organizações.",dims:{EST:3,SEC:1}},
     {q:"Tenho habilidade reconhecida de comunicação escrita — relatórios, artigos ou apresentações.",dims:{HUM:2,EST:1}},
   ]},
  {id:"values",name:"Valores & Motivações Profissionais",
   subtitle:"Baseado nas âncoras de carreira de Schein (1978) e teoria da autodeterminação de Deci & Ryan",
   icon:"🧭",color:"#5B8DB8",duration:"3 min",
   questions:[
     {q:"O que mais me motiva é construir coisas que funcionam de forma confiável e escalável.",dims:{SIS:2,EST:1}},
     {q:"O que mais me motiva é criar obras que expressam minha visão e tocam as pessoas.",dims:{CRI:3}},
     {q:"O que mais me motiva é descobrir verdades ocultas nos dados e compartilhá-las.",dims:{DAD:2,HUM:1}},
     {q:"O que mais me motiva é ajudar pessoas a resolver problemas reais em suas vidas.",dims:{HUM:3}},
     {q:"O que mais me motiva é construir negócios e gerar impacto econômico mensurável.",dims:{EST:3}},
     {q:"O que mais me motiva é garantir que a tecnologia seja usada de forma justa e responsável.",dims:{SEC:3,HUM:1}},
     {q:"Prefiro trabalho individual de alta concentração a colaboração constante em equipe.",dims:{SIS:1,DAD:1,HUM:-1}},
     {q:"A remuneração financeira é meu principal critério para escolher uma carreira em IA.",dims:{EST:2}},
     {q:"Quero ser reconhecido como autoridade e referência em minha área de especialização.",dims:{EST:1,HUM:1,CRI:1}},
   ]},
];

// ── Export XLSX ───────────────────────────────────────────────────────────────
function buildXLSX(scores, rankedAreas, completedTests, totalMax) {
  const wb = XLSX.utils.book_new();
  const now = new Date().toLocaleDateString("pt-BR");
  const maxScore = Math.max(...Object.values(scores), 1);

  const primary = rankedAreas[0];
  const primaryScore = Object.entries(primary.dims)
    .reduce((acc, [d, w]) => acc + (scores[d] || 0) * w, 0);
  const matchPct = Math.round((primaryScore / totalMax) * 100);

  const sortedDims = Object.entries(scores).sort(([,a],[,b]) => b-a);
  const topDimId  = sortedDims[0]?.[0];
  const secDimId  = sortedDims[1]?.[0];
  const topLabel  = DIMENSIONS[topDimId]?.label || "";
  const secLabel  = DIMENSIONS[secDimId]?.label || "";

  // ── Sheet 1: Resumo do Diagnóstico ───────────────────────────────────────
  const s1 = [];
  s1.push(["PDI — DIAGNÓSTICO DE APTIDÕES PARA IA", "", "", ""]);
  s1.push(["Gerado automaticamente pelo App de Testes de Aptidão", "", "", ""]);
  s1.push([]);
  s1.push(["1. DADOS DO DIAGNÓSTICO"]);
  s1.push(["Data da Avaliação", now]);
  s1.push(["Testes Realizados", `${completedTests.length} de ${TESTS.length}`]);
  s1.push(["Perfil Comportamental Detectado", `${topLabel} + ${secLabel}`]);
  s1.push(["Área Primária Recomendada", primary.title]);
  s1.push(["Compatibilidade Primária", `${matchPct}%`]);
  s1.push([]);
  s1.push(["2. DIMENSÕES DE APTIDÃO"]);
  s1.push(["Dimensão", "Ícone", "Score Bruto", "Score (%)", "Nível"]);
  Object.entries(DIMENSIONS).forEach(([id, dim]) => {
    const raw = Math.round(scores[id] || 0);
    const pct = Math.round((raw / maxScore) * 100);
    const lvl = pct >= 80 ? "Muito Alto" : pct >= 60 ? "Alto" : pct >= 40 ? "Médio" : pct >= 20 ? "Baixo" : "Muito Baixo";
    s1.push([dim.label, dim.icon, raw, `${pct}%`, lvl]);
  });
  s1.push([]);
  s1.push(["3. RANKING DE COMPATIBILIDADE POR ÁREA DE IA"]);
  s1.push(["Posição", "Área de IA", "Compatibilidade (%)", "Trilha PDI", "Cargos Recomendados", "Ferramentas Prioritárias"]);
  rankedAreas.forEach((area, i) => {
    const sc = Object.entries(area.dims).reduce((acc,[d,w]) => acc+(scores[d]||0)*w, 0);
    const p = Math.round((sc / totalMax) * 100);
    s1.push([`${i+1}º`, area.title, `${p}%`, area.trilha === "B" ? "Trilha B" : "Trilha A",
             area.roles.join(", "), area.tools.join(", ")]);
  });
  s1.push([]);
  s1.push(["4. ANÁLISE QUALITATIVA"]);
  s1.push(["Dimensão Dominante", topLabel]);
  s1.push(["2ª Dimensão", secLabel]);
  s1.push(["Perfil T-shaped Detectado", `${primary.title} com transição em ${rankedAreas[1]?.title} e ${rankedAreas[2]?.title}`]);
  s1.push(["Área de Flow Profissional", primary.title]);
  s1.push(["Recomendação Prioritária (6 meses)", `Priorizar projetos práticos em ${primary.title}. Ferramentas: ${primary.tools.slice(0,3).join(", ")}.`]);
  s1.push([]);
  s1.push(["5. VÍNCULO COM COMPETÊNCIAS (Aba 2 do PDI)"]);
  s1.push(["Dimensão Dominante → Competências a priorizar"]);
  const compMap = {
    SIS: "COMP-01, COMP-06, COMP-07, COMP-09",
    CRI: "COMP-20, COMP-21, COMP-22, COMP-15",
    DAD: "COMP-02, COMP-05, COMP-10, COMP-18",
    HUM: "COMP-08, COMP-16, COMP-23",
    EST: "COMP-12, COMP-13, COMP-14, COMP-17",
    SEC: "COMP-08, COMP-17, COMP-19, COMP-24",
  };
  sortedDims.slice(0,3).forEach(([id]) => {
    s1.push([DIMENSIONS[id]?.label, compMap[id] || ""]);
  });

  const ws1 = XLSX.utils.aoa_to_sheet(s1);
  ws1["!cols"] = [{wch:34},{wch:26},{wch:14},{wch:14},{wch:36},{wch:34}];
  XLSX.utils.book_append_sheet(wb, ws1, "Diagnóstico de Aptidões");

  // ── Sheet 2: Aba 2 — Gaps atualizados ────────────────────────────────────
  const s2 = [];
  s2.push(["GAPS DE COMPETÊNCIA — ATUALIZAÇÃO RECOMENDADA PELO DIAGNÓSTICO"]);
  s2.push(["ID", "Competência", "Nível Atual Sugerido", "Ajuste pelo Diagnóstico", "Prioridade", "Ação Imediata"]);

  const compSuggestions = [
    {id:"COMP-01",name:"Engenharia de Prompt Avançada",
     base:scores.SIS > scores.DAD ? 3:2,
     adj:"Score em SIS sugere capacidade técnica acima do declarado",
     prio:"Alta",acao:"Completar curso LangChain Academy + RAG Fundamentals"},
    {id:"COMP-12",name:"Gestão Ágil — Scrum com IA",
     base:scores.EST > 20 ? 4:3,
     adj:"Score alto em EST indica aptidão natural para liderança ágil",
     prio:"Alta",acao:"Iniciar preparação PMI-ACP — PMI Learning Platform"},
    {id:"COMP-13",name:"Product Leadership & Roadmap",
     base:scores.EST > 20 && scores.HUM > 15 ? 3:2,
     adj:"Combinação EST+HUM aponta potencial de PM acima do declarado",
     prio:"Alta",acao:"Cursar AI Product Manager — Reforge ou Product Management 3.0"},
    {id:"COMP-20",name:"Direção Criativa com IA",
     base:scores.CRI > 15 ? 3:2,
     adj:"Score em CRI indica aptidão criativa — avaliar após Projeto Criativo 1",
     prio:scores.CRI > 15 ? "Alta":"Média",acao:"Publicar primeiros 20 assets no Instagram com estilo consistente"},
    {id:"COMP-21",name:"Geração de Imagem Avançada",
     base:scores.CRI > 15 ? 2:1,
     adj:"Trilha B — foco em Midjourney V6+ e ComfyUI",
     prio:scores.CRI > 12 ? "Alta":"Média",acao:"Completar 20 assets com estilo coeso até Mês 4"},
    {id:"COMP-22",name:"Geração de Vídeo com IA",
     base:scores.CRI > 15 ? 2:1,
     adj:"Trilha B — foco em RunwayML Gen-3 e Kling",
     prio:scores.CRI > 12 ? "Alta":"Média",acao:"Publicar 3 vídeos criativos curtos no TikTok/Reels até Mês 6"},
    {id:"COMP-17",name:"Certificação PMI-ACP",
     base:0,
     adj:scores.EST > 18 ? "Score EST confirma prioridade alta — retorno direto no mercado":"Desenvolver gradualmente",
     prio:scores.EST > 18 ? "Alta":"Média",acao:"Inscrever no programa PMI Learning — planejar exame para Mês 19"},
    {id:"COMP-08",name:"Cibersegurança & LGPD",
     base:scores.SEC < 15 ? 1:2,
     adj:scores.SEC < 15 ? "Score SEC menor — desenvolver progressivamente com checklists":"Score SEC adequado",
     prio:"Média",acao:"Aplicar checklist LGPD no Projeto 3 (BPMN + IA)"},
  ];
  compSuggestions.forEach(c => {
    s2.push([c.id, c.name, c.base, c.adj, c.prio, c.acao]);
  });

  const ws2 = XLSX.utils.aoa_to_sheet(s2);
  ws2["!cols"] = [{wch:12},{wch:34},{wch:18},{wch:44},{wch:10},{wch:48}];
  XLSX.utils.book_append_sheet(wb, ws2, "Gaps Atualizados");

  // ── Sheet 3: Cronograma — ajustes sugeridos ───────────────────────────────
  const s3 = [];
  s3.push(["CRONOGRAMA — AJUSTES SUGERIDOS PELO DIAGNÓSTICO"]);
  s3.push(["Esta aba sugere ajustes no cronograma 5W2H (Aba 3 da planilha PDI) com base no perfil de aptidões."]);
  s3.push([]);
  s3.push(["Mês","Trilha","Ajuste Sugerido pelo Diagnóstico","Competência Vinculada","Prioridade","Observação"]);

  const cronAdjusts = [
    [1,"A",`Iniciar com Engenharia de Prompt — aptidão ${topLabel} confirma esta prioridade`,"COMP-01","Manter","Nenhum ajuste necessário"],
    [2,"A","RAG + Agente de IA — validado pelo diagnóstico como área de alto potencial","COMP-02, COMP-03","Manter","Nenhum ajuste necessário"],
    [4,"B",scores.CRI > 12
      ? "Trilha B validada pelo diagnóstico — score CRI confirma aptidão criativa"
      : "Trilha B — mesmo com CRI menor, experimentação é recomendada","COMP-20, COMP-21",
     scores.CRI > 12 ? "Prioridade Alta":"Prioridade Média",
     scores.CRI > 12 ? "Manter conforme planejado":"Considerar reduzir carga criativa no Mês 4"],
    [5,"A","BPMN + Agente IA — alinhado com perfil SIS e EST","COMP-09","Manter","Nenhum ajuste"],
    [12,"A+B","Marco 1 Ano — perfil confirma capacidade de entrega simultânea A+B","COMP-13, COMP-17","Crítico","Revisar portfólio com base nos resultados reais dos primeiros 12 meses"],
    [19,"A","PMI-ACP — diagnóstico confirma alta aptidão EST — priorizar certificação","COMP-17","Alta","Antecipar inscrição se score EST > 20"],
  ];
  cronAdjusts.forEach(row => s3.push(row));

  const ws3 = XLSX.utils.aoa_to_sheet(s3);
  ws3["!cols"] = [{wch:6},{wch:8},{wch:52},{wch:22},{wch:14},{wch:42}];
  XLSX.utils.book_append_sheet(wb, ws3, "Cronograma Ajustado");

  return wb;
}

// ── Componentes ───────────────────────────────────────────────────────────────
const RadarChart = ({ scores, size=220 }) => {
  const dims = Object.keys(DIMENSIONS);
  const n = dims.length;
  const cx = size/2, cy = size/2, r = size*0.38;
  const max = Math.max(...Object.values(scores), 1);
  const pts = dims.map((_,i) => {
    const a = (i*2*Math.PI)/n - Math.PI/2;
    return {x: cx+r*Math.cos(a), y: cy+r*Math.sin(a)};
  });
  const scorePts = dims.map((d,i) => {
    const ratio = Math.min((scores[d]||0)/(max*1.1),1);
    const a = (i*2*Math.PI)/n - Math.PI/2;
    return {x: cx+r*ratio*Math.cos(a), y: cy+r*ratio*Math.sin(a)};
  });
  return (
    <svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
      {[0.25,0.5,0.75,1].map(lvl => (
        <polygon key={lvl}
          points={pts.map((_,i) => {
            const a=(i*2*Math.PI)/n-Math.PI/2;
            return `${cx+r*lvl*Math.cos(a)},${cy+r*lvl*Math.sin(a)}`;
          }).join(" ")}
          fill="none" stroke={T.border} strokeWidth="0.8"/>
      ))}
      {pts.map((p,i) => <line key={i} x1={cx} y1={cy} x2={p.x} y2={p.y} stroke={T.border} strokeWidth="0.8"/>)}
      <polygon points={scorePts.map(p=>`${p.x},${p.y}`).join(" ")}
        fill={T.sky+"55"} stroke={T.sky} strokeWidth="2"/>
      {scorePts.map((p,i) => (
        <circle key={i} cx={p.x} cy={p.y} r="4"
          fill={DIMENSIONS[dims[i]].color} stroke={T.white} strokeWidth="1.5"/>
      ))}
      {pts.map((p,i) => {
        const a=(i*2*Math.PI)/n-Math.PI/2;
        return <text key={i}
          x={cx+(r+20)*Math.cos(a)} y={cy+(r+20)*Math.sin(a)}
          textAnchor="middle" dominantBaseline="middle" fontSize="13" fill={T.ink}>
          {DIMENSIONS[dims[i]].icon}
        </text>;
      })}
    </svg>
  );
};

const Bar = ({label,value,max,color}) => (
  <div style={{marginBottom:8}}>
    <div style={{display:"flex",justifyContent:"space-between",fontSize:11,color:T.mid,marginBottom:3}}>
      <span>{label}</span>
      <span style={{fontWeight:700,color}}>{Math.round((value/max)*100)}%</span>
    </div>
    <div style={{height:7,background:T.border,borderRadius:99}}>
      <div style={{height:"100%",borderRadius:99,
        width:`${Math.min((value/max)*100,100)}%`,
        background:`linear-gradient(90deg,${color}aa,${color})`,
        transition:"width 0.8s ease"}}/>
    </div>
  </div>
);

const Chip = ({c,children}) => (
  <span style={{display:"inline-block",padding:"3px 9px",borderRadius:99,
    background:c+"22",color:c,fontSize:10,fontWeight:600,
    border:`1px solid ${c}44`,marginRight:4,marginBottom:4}}>{children}</span>
);

const ScaleBtn = ({value,selected,onClick,color}) => (
  <button onClick={()=>onClick(value)} style={{
    width:44,height:44,borderRadius:"50%",border:"2px solid",
    borderColor:selected?color:T.border,
    background:selected?color:T.white,
    color:selected?T.white:T.mid,
    fontWeight:700,fontSize:15,cursor:"pointer",
    transition:"all 0.18s ease",
    transform:selected?"scale(1.1)":"scale(1)",
    boxShadow:selected?`0 4px 16px ${color}55`:"none",
  }}>{value}</button>
);

// ── Export Button Component ───────────────────────────────────────────────────
function ExportButton({ scores, rankedAreas, completedTests, totalMax }) {
  const [status, setStatus] = useState("idle"); // idle | exporting | done | error

  const handleExport = async () => {
    setStatus("exporting");
    try {
      await new Promise(r => setTimeout(r, 400));
      const wb = buildXLSX(scores, rankedAreas, completedTests, totalMax);
      XLSX.writeFile(wb, "PDI_Aptidoes_Export.xlsx");
      setStatus("done");
      setTimeout(() => setStatus("idle"), 3500);
    } catch(e) {
      setStatus("error");
      setTimeout(() => setStatus("idle"), 3000);
    }
  };

  const states = {
    idle:      { label:"📥 Exportar para Planilha PDI v4", bg:`linear-gradient(135deg,${T.green},${T.teal})`, c:T.white },
    exporting: { label:"⏳ Gerando arquivo...",             bg:T.border,                                        c:T.mid   },
    done:      { label:"✅ Download iniciado!",             bg:`linear-gradient(135deg,${T.green},#1B5E20)`,    c:T.white },
    error:     { label:"❌ Erro — tente novamente",         bg:T.rose,                                          c:T.white },
  };
  const st = states[status];

  return (
    <div>
      <button onClick={handleExport} disabled={status==="exporting"} style={{
        width:"100%",padding:"15px 20px",
        background:st.bg,color:st.c,
        border:"none",borderRadius:14,
        fontSize:14,fontWeight:800,cursor:status==="exporting"?"default":"pointer",
        transition:"all 0.2s ease",
        boxShadow:status==="idle"?`0 6px 24px ${T.green}55`:"none",
      }}>
        {st.label}
      </button>
      {status==="done" && (
        <div style={{
          marginTop:10,padding:"12px 14px",
          background:T.green+"18",border:`1px solid ${T.green}44`,
          borderRadius:12,fontSize:11,color:T.green,lineHeight:1.6,
        }}>
          <strong>Arquivo gerado: PDI_Aptidoes_Export.xlsx</strong><br/>
          Contém 3 abas prontas para importar na planilha PDI_Luís_Eduardo_v4.xlsx:<br/>
          • <b>Diagnóstico de Aptidões</b> — resultado completo dos 7 testes<br/>
          • <b>Gaps Atualizados</b> — ajustes sugeridos para a Aba 2 (Competências)<br/>
          • <b>Cronograma Ajustado</b> — ajustes sugeridos para a Aba 3 (5W2H)
        </div>
      )}
      <p style={{fontSize:10,color:T.mid,textAlign:"center",marginTop:8,lineHeight:1.5}}>
        Gera um arquivo .xlsx com 3 abas prontas para mesclar na planilha PDI v4.<br/>
        Copie as abas geradas para o arquivo PDI_Luís_Eduardo_v4.xlsx.
      </p>
    </div>
  );
}

// ── App ───────────────────────────────────────────────────────────────────────

const DIMS = {
  SIS:{label:"Sistemas & Lógica",   icon:"⚙️", color:T.sky},
  CRI:{label:"Criatividade Visual", icon:"🎨", color:T.pink},
  DAD:{label:"Dados & Análise",     icon:"📊", color:T.teal},
  HUM:{label:"Pessoas & Linguagem", icon:"💬", color:T.purple},
  EST:{label:"Estratégia & Negócio",icon:"🎯", color:T.gold},
  SEC:{label:"Segurança & Ética",   icon:"🛡️", color:T.coral},
};

const TI_AREAS = [
  {id:"pm",  title:"AI Product Management",icon:"🎯",color:T.gold,
   desc:"Liderança de produtos e projetos com IA, roadmap e stakeholders.",
   roles:["AI Product Manager","AI Project Manager","Agile Coach IA"],
   tools:["Jira","ClickUp","LangChain","Notion","Power BI"],
   dims:{EST:5,HUM:5,SIS:3,DAD:3,CRI:2,SEC:2},trilha:"A"},
  {id:"arq", title:"Arquitetura de Soluções com IA",icon:"🏗️",color:T.purple,
   desc:"Design de sistemas inteligentes, agentes e cloud corporativa.",
   roles:["AI Solution Architect","Enterprise AI Architect","Cloud AI Engineer"],
   tools:["AWS","Azure","LangGraph","BPMN","Docker","Terraform"],
   dims:{SIS:5,EST:4,DAD:3,SEC:3,HUM:2,CRI:2},trilha:"A"},
  {id:"cri", title:"IA Criativa & Generativa",icon:"🎨",color:T.pink,
   desc:"Geração de imagem, vídeo, áudio e conteúdo criativo com IA.",
   roles:["AI Artist","Prompt Engineer Criativo","Visual AI Director"],
   tools:["Midjourney","Stable Diffusion","RunwayML","ElevenLabs","ComfyUI"],
   dims:{CRI:5,HUM:4,EST:3,SIS:2,DAD:1,SEC:1},trilha:"B"},
  {id:"nlp", title:"NLP & IA Conversacional",icon:"💬",color:"#9B6DD4",
   desc:"Agentes, RAG, chatbots, análise de sentimento e LLMs.",
   roles:["NLP Engineer","RAG Specialist","Conversational AI Designer"],
   tools:["LangChain","OpenAI API","Hugging Face","Rasa","LlamaIndex"],
   dims:{HUM:5,SIS:4,DAD:3,CRI:3,EST:3,SEC:2},trilha:"A"},
  {id:"dat", title:"Data Science & IA Analítica",icon:"📊",color:T.teal,
   desc:"Modelos preditivos, análise, visualização e BI com IA.",
   roles:["Data Scientist","Analytics Engineer","AI Analyst"],
   tools:["Python","scikit-learn","Power BI","SQL","TensorFlow"],
   dims:{DAD:5,SIS:4,EST:3,HUM:2,CRI:2,SEC:2},trilha:"A"},
  {id:"eth", title:"Governança, Ética & Segurança em IA",icon:"🛡️",color:T.coral,
   desc:"Compliance, LGPD, auditoria de modelos e AI safety.",
   roles:["AI Ethics Officer","AI Compliance","AI Auditor"],
   tools:["ISO 27001","OWASP","AI Act","LGPD"],
   dims:{SEC:5,HUM:4,EST:4,DAD:3,SIS:3,CRI:1},trilha:"A"},
  {id:"eng", title:"Engenharia de IA & MLOps",icon:"⚙️",color:T.sky,
   desc:"Deploy de modelos, pipelines de dados, infra de ML em produção.",
   roles:["ML Engineer","MLOps Engineer","Data Engineer"],
   tools:["Python","Docker","Kubernetes","Airflow","MLflow"],
   dims:{SIS:5,DAD:4,EST:2,CRI:1,HUM:1,SEC:3},trilha:"A"},
];

function rankAreas(scores){
  return [...TI_AREAS].sort((a,b)=>{
    const sa=Object.entries(a.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0);
    const sb=Object.entries(b.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0);
    return sb-sa;
  });
}


const FORM_FIELDS = [
  {id:"nome",        label:"Nome completo",                       type:"text",     placeholder:"Ex: Maria Oliveira", required:true},
  {id:"cargoAtual",  label:"Cargo atual",                         type:"text",     placeholder:"Ex: Analista de Projetos"},
  {id:"cargoAlvo",   label:"Cargo-alvo em IA",                    type:"text",     placeholder:"Ex: AI Product Manager"},
  {id:"graduacao",   label:"Graduação em andamento (opcional)",    type:"text",     placeholder:"Ex: Inteligência Artificial"},
  {id:"cargaHoraria",label:"Horas/semana disponíveis para estudo", type:"select",
   options:["Até 5h/semana","5–10h/semana","10–15h/semana","15–20h/semana","Mais de 20h/semana"]},
  {id:"mentores",    label:"Tem mentores ou rede de apoio profissional?", type:"select",
   options:["Sim — tenho mentor técnico","Sim — tenho mentor de negócios","Tenho ambos","Ainda não tenho mentores"]},
  {id:"proposito",   label:"Propósito / Valores profissionais",    type:"textarea",
   placeholder:"O que te motiva? Que impacto quer gerar com IA? (2–4 frases)"},
  {id:"trilhaB",     label:"Atividade paralela criativa — Trilha B (auto-preenchido se CRI ≥ 12)", type:"text",
   placeholder:"Ex: Criador de concept art com IA"},
];

function toARGB(h){return "FF"+h.replace("#","");}
const XS_OLD={
  hdr:(bg,sz=11,bold=true,c="FFFFFF")=>({
    font:{name:"Arial",sz,bold,color:{rgb:toARGB(c)}},
    fill:{patternType:"solid",fgColor:{rgb:toARGB(bg)}},
    alignment:{horizontal:"center",vertical:"center",wrapText:true},
    border:{top:{style:"thin",color:{rgb:"BDBDBD"}},bottom:{style:"thin",color:{rgb:"BDBDBD"}},left:{style:"thin",color:{rgb:"BDBDBD"}},right:{style:"thin",color:{rgb:"BDBDBD"}}},
  }),
  cell:(bg,c="1A2744",bold=false,sz=9,align="left")=>({
    font:{name:"Arial",sz,bold,color:{rgb:toARGB(c)}},
    fill:{patternType:"solid",fgColor:{rgb:toARGB(bg)}},
    alignment:{horizontal:align,vertical:"center",wrapText:true},
    border:{top:{style:"thin",color:{rgb:"BDBDBD"}},bottom:{style:"thin",color:{rgb:"BDBDBD"}},left:{style:"thin",color:{rgb:"BDBDBD"}},right:{style:"thin",color:{rgb:"BDBDBD"}}},
  }),
};
function xc(v,s){const c=typeof v==="number"?{v,t:"n"}:{v:v??""};if(s)c.s=s;return c;}
function addWS(wb,name,aoa,cols,merges=[],rowHts=[]){
  const ws=XLSX.utils.aoa_to_sheet(aoa.map(r=>r.map(c=>c&&typeof c==="object"&&"v"in c?c:xc(c))));
  if(cols)ws["!cols"]=cols.map(w=>({wch:w}));
  if(merges.length)ws["!merges"]=merges;
  if(rowHts.length)ws["!rows"]=rowHts.map(h=>h?{hpt:h}:undefined);
  wb.SheetNames.push(name);wb.Sheets[name]=ws;
}
const isCriativo=s=>(s.CRI||0)>=12;

function buildFullPDI(profile,scores,ranked,aiAnalysis){
  const wb={SheetNames:[],Sheets:{}};
  const now=new Date().toLocaleDateString("pt-BR");
  const maxS=Math.max(...Object.values(scores),1);
  const primary=ranked[0];
  const totalMax=Math.max(...ranked.map(a=>Object.entries(a.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0)),1);
  const pScore=Object.entries(primary.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0);
  const matchPct=Math.round((pScore/totalMax)*100);
  const sortedD=Object.entries(scores).sort(([,a],[,b])=>b-a);
  const topL=DIMS[sortedD[0]?.[0]]?.label||"";
  const secL=DIMS[sortedD[1]?.[0]]?.label||"";
  const hasB=isCriativo(scores);
  const nome=profile.nome||"Usuario";
  const fname=`PDI_${nome.replace(/\s+/g,"_")}_v4.xlsx`;

  // ── ABA 1: Dashboard ──────────────────────────────────────────────────────
  {const r=[],s=XS;
  r.push([xc(`PDI — PLANO DE DESENVOLVIMENTO INDIVIDUAL | 24 MESES`,s.hdr(T.navy,15)),...Array(5).fill(xc("",s.hdr(T.navy)))]);
  r.push([xc(`AI PM · Arquitetura · Branding · Conteúdo${hasB?" · IA Criativa para Mídias Sociais":""}`,s.hdr(T.navy,9,false,T.gold)),...Array(5).fill(xc("",s.hdr(T.navy)))]);
  r.push(Array(6).fill(xc("")));
  r.push([xc("1.  PERFIL & DIAGNÓSTICO",s.hdr(T.blue)),...Array(5).fill(xc("",s.hdr(T.blue)))]);
  [["Nome Completo",nome],["Cargo Atual",profile.cargoAtual||"—"],["Cargo-Alvo Principal (Trilha A)",profile.cargoAlvo||"—"],
   ["Atividade Paralela (Trilha B)",hasB?profile.trilhaB||"Criador de IA Generativa Criativa para Mídias Sociais":"Não aplicável — score criativo < 12 pts"],
   ["Perfil Comportamental Detectado",topL+" (dominante) · "+secL+" (secundário)"],
   ["Especialização Principal em TI",primary.title],["Graduação em Andamento",profile.graduacao||"—"],
   ["Horas/Semana para Estudo",profile.cargaHoraria||"—"],["Rede de Mentoria",profile.mentores||"—"],
   ["Duração do PDI","24 Meses | Marco Trilha A: Mês 12"+(hasB?" | Marco Trilha B: Mês 8":"")+" | Conclusão: Mês 24"],
   ["Propósito / Valores",profile.proposito||"—"],["Data do Diagnóstico",now],
   ["Análise do Currículo via IA",aiAnalysis?"✅ Realizada":"⬜ Não realizada"],
   ["Score Criativo (CRI)",`${scores.CRI||0} pts — ${hasB?"✅ Trilha B ativada":"⬜ Trilha B não gerada (limiar: 12 pts)"}`],
  ].forEach(([l,v],i)=>{r.push([xc(l,s.cell(i%2===0?T.stripe:T.lgray,T.gray,true)),xc(v,s.cell(i%2===0?T.input:T.white,T.ink,false,9)),...Array(4).fill(xc("",s.cell(i%2===0?T.input:T.white)))]);});
  r.push(Array(6).fill(xc("")));
  r.push([xc("2.  KPIs GLOBAIS (vinculados às Abas 3 e 4)",s.hdr(T.teal)),...Array(5).fill(xc("",s.hdr(T.teal)))]);
  r.push(["KPI","Referência / Lógica","Valor Calculado","Meta","Status Auto","Tend."].map(h=>xc(h,s.hdr(T.gray,8))));
  [["% Conclusão do PDI","Aba 3 col. N","0,0%","100% ao Mês 24","⚠️ Não iniciado","📈"],
   ["Gaps Mapeados vs. Fechados","Aba 2 col. H","0 de 24","24 de 24","","📊"],
   ["Projetos Trilha A Concluídos","Aba 4 — projetos 1–12","0 de 12","12 de 12","","📁"],
   hasB?["Projetos Trilha B Concluídos","Aba 4 — projetos criativos 1–4","0 de 4","4 de 4","","🎨"]:["Projetos Trilha B","Trilha B não gerada neste perfil","—","—","ℹ️","—"],
   ["Orçamento Previsto (R$)","Soma col. J Aba 3","R$ 5.600","R$ 10.000","","💰"],
   ["Orçamento Realizado (R$)","Soma col. K Aba 3","R$ 0","—","","💰"],
   ["Taxa Metas SMART (%)","Concluído / Total — Aba 3","0%","≥ 80%","","🎯"],
  ].forEach((row,i)=>r.push(row.map((v,ci)=>xc(v,ci===0?s.cell(i%2===0?T.ltblue:T.ltblue,T.blue,true,9):ci===2?s.cell(T.ltblue,T.blue,true,9,"center"):s.cell(i%2===0?T.lgray:T.white,T.ink,false,8,"center")))));
  r.push(Array(6).fill(xc("")));
  r.push([xc("3.  RESUMO DE STATUS POR MACRO-ÁREA (5 Pilares)",s.hdr(T.orange)),...Array(5).fill(xc("",s.hdr(T.orange)))]);
  r.push(["Macro-Área / Pilar","Progresso Esperado","Progresso Real (%)","Status Auto","Indicador de Sucesso","Responsável"].map(h=>xc(h,s.hdr(T.gray,8))));
  [["1. Gestão de Projetos & IA (Trilha A)","PMI-ACP · ferramentas IA · ≥ 2 clientes","0%","⚠️ Em risco","1º contrato até Mês 10","Auto-monitorado"],
   ["2. Arquitetura de Soluções & Cloud (Trilha A)","AWS Cloud Practitioner · ≥ 1 arquitetura PME","0%","⚠️ Em risco","Arquitetura no Bimestre 5","Auto-monitorado"],
   ["3. Branding & Inbound com IA (Trilha A)","≥ 3 cases de branding · framework vendível","0%","⚠️ Em risco","1 case + 1 cliente até Mês 8","Auto-monitorado"],
   ["4. Conteúdo & Social Management (Trilha A)","Pipeline automatizado · ≥ 1.000 seguidores","0%","⚠️ Em risco","200 seguidores até Mês 6","Auto-monitorado"],
   [hasB?"5. IA Criativa para Mídias Sociais (Trilha B)":"5. Trilha B — Não aplicável neste perfil",hasB?"Portfólio criativo com ≥ 4 projetos · renda recorrente":"Score criativo < 12 pts",hasB?"0%":"N/A","⚠️ Em risco",hasB?"1º projeto criativo até Mês 4":"—","Auto-monitorado"],
  ].forEach((row,i)=>r.push(row.map((v,ci)=>xc(v,ci===0?s.cell(i===4&&hasB?T.pinklt:i%2===0?T.lgray:T.white,T.ink,true,9):ci===2?s.cell(T.ltblue,T.blue,true,9,"center"):s.cell(i===4&&hasB?T.pinklt:i%2===0?T.lgray:T.white,T.ink,false,9)))));
  r.push(Array(6).fill(xc("")));
  r.push([xc("4.  GOVERNANÇA & REDE DE SUPORTE",s.hdr(T.purple)),...Array(5).fill(xc("",s.hdr(T.purple)))]);
  r.push(["Papel / Mentor","Nome / Organização","Última Revisão","Próxima Revisão","Feedbacks","Ajustes de Rota"].map(h=>xc(h,s.hdr(T.gray,8))));
  [["Gestor / Patrocinador","[Preencher]","[Data]","[Data]","[Resumo]","[Ajuste]"],
   ["Mentor Técnico — IA, MLOps & Cloud","[Preencher]","[Data]","[Data]","[Resumo]","[Ajuste]"],
   ["Mentor Negócios / Branding","[Preencher]","[Data]","[Data]","[Resumo]","[Ajuste]"],
   ["Especialista Ciberseg. / LGPD","[Preencher]","[Data]","[Data]","[Resumo]","[Ajuste]"],
   hasB?["Referência Criativa / IA Generativa","[Preencher]","[Data]","[Data]","[Resumo]","[Ajuste]"]:["Referência Criativa","Não aplicável — Trilha B não gerada","—","—","—","—"],
   ["Peer Learning / Comunidade TI+IA","[Discord/LinkedIn/X]","[Data]","[Data]","[Resumo]","[Ajuste]"],
  ].forEach((row,i)=>r.push(row.map((v,ci)=>xc(v,ci===0?s.cell(i%2===0?T.lgray:T.white,T.gray,true,9):ci>=2?s.cell(T.input,T.ink,false,9):s.cell(i%2===0?T.lgray:T.white,T.ink,false,9)))));
  addWS(wb,"Dashboard & Resumo",r,[28,30,16,16,18,22],[{s:{r:0,c:0},e:{r:0,c:5}},{s:{r:1,c:0},e:{r:1,c:5}}],[48,22,12,...Array(60).fill(26)]);}

  // ── ABA 2: Gaps ───────────────────────────────────────────────────────────
  {const r=[],s=XS;
  r.push([xc("MAPEAMENTO DE CARREIRA & GAPS DE COMPETÊNCIA | 24 Competências | 5 Pilares",s.hdr(T.navy,13)),...Array(9).fill(xc("",s.hdr(T.navy)))]);
  r.push(["ID","Especialização","Categoria","Competência","Nível Exigido","Nível Atual","Gap","Prioridade","Análise Comportamental","Fator de Propósito"].map(h=>xc(h,s.hdr(T.navy,8))));
  const tiC={"Gestão de TI":T.mgmtbg,"Data Science & IA":T.databg,"Cibersegurança":T.secbg,"Cloud / DevOps":T.cloudbg,"Desenvolvimento":T.devbg,"IA Criativa & Social":T.crebg};
  const comps=[
    ["COMP-01","Gestão de TI","Hard Skill","Engenharia de Prompt Avançada (Chain-of-Thought, Few-Shot, ReAct, Structured Output)",5,2,"Executor: alta capacidade de implementação; adaptar tutoriais hands-on","Prompt engineering → entregar valor com IA sem depender de time técnico"],
    ["COMP-02","Data Science & IA","Hard Skill","RAG — Retrieval Augmented Generation (LangChain, LlamaIndex, ChromaDB, Pinecone)",5,1,"Executor: aprende fazendo — RAG como ferramenta de entrega de valor ao cliente","RAG = consultoria que responde perguntas reais com dados do cliente"],
    ["COMP-03","Data Science & IA","Hard Skill","Agentes de IA e Orquestração (LangGraph, AutoGen, CrewAI, Composio)",4,1,"Executor: foco em outputs concretos; evitar over-engineering de fluxos","Agentes = escala de entrega sem crescimento linear de equipe"],
    ["COMP-04","Data Science & IA","Hard Skill","MLOps & AI Safety: pipelines de deploy, monitoramento de modelos e ética em IA",4,1,"Analista latente: MLOps exige rigor — estruturar em checklists auditáveis","MLOps + AI Safety = confiança corporativa e projetos de maior ticket"],
    ["COMP-05","Data Science & IA","Hard Skill","ML Engineering & Data Pipelines (Python, scikit-learn, pandas, DuckDB, Airflow)",4,1,"Executor: Python como ferramenta de produção — projetos práticos aceleram","Data pipelines = soluções escaláveis e vendáveis como produto ou serviço"],
    ["COMP-06","Cloud / DevOps","Hard Skill","Arquitetura Cloud — AWS / Azure (Solution Architect, Serverless, Containers)",5,1,"Executor: cloud como blueprint de ação; foco em arquitetura de solução completa","Cloud = base para criar e hospedar soluções SaaS com margem alta"],
    ["COMP-07","Cloud / DevOps","Ferramenta/Tech","CI/CD & DevOps (GitHub Actions, Docker, Kubernetes, Terraform, IaC)",3,1,"Planejador latente: CI/CD exige disciplina de processo — zona de crescimento saudável","CI/CD = entrega contínua de valor — reduz time-to-market de novos produtos"],
    ["COMP-08","Cibersegurança","Hard Skill","Cibersegurança, Governança de IA & LGPD (OWASP, ISO 27001, AI Act compliance)",4,1,"Analista: segurança exige rigor e atenção a detalhes — montar frameworks de checklist","LGPD/segurança = confiança do cliente em projetos corporativos de alto valor"],
    ["COMP-09","Gestão de TI","Hard Skill","BPMN 2.0 + Integração de Agentes IA (Camunda, Make, n8n, Process Mining)",5,2,"Planejador interno: BPMN alinha com o perfil estruturado e orientado a processo","BPMN + IA = diferencial competitivo único no mercado de consultoria"],
    ["COMP-10","Gestão de TI","Hard Skill","Power BI Preditivo — DAX avançado + integração Python/sklearn + Copilot",4,2,"Executor: dashboards de resultado energizam; evitar análise paralítica","Dados preditivos = autoridade para posicionar-se como arquiteto de soluções"],
    ["COMP-11","Gestão de TI","Ferramenta/Tech","Automação e Integração: Make, Zapier, n8n, APIs REST/GraphQL, Webhooks",5,2,"Executor: automação é alavanca natural do perfil — zona de alto engajamento","Automação = liberdade de tempo para focar em estratégia e escalagem"],
    ["COMP-12","Gestão de TI","Soft Skill","Gestão Ágil — Scrum com IA, SAFe, OKRs, Servant Leadership, Agile Coaching",5,3,"Executor + liderança: ponto forte natural; expandir para servant leadership","Liderança ágil = capacidade de conduzir times e multiplicar impacto"],
    ["COMP-13","Gestão de TI","Soft Skill","Product Leadership & Roadmap — AI Product Manager, Vision, Strategy, GTM",5,2,"Executor: PM como extensão direta da gestão de projetos com visão de negócio","Product leadership = criar e escalar produtos digitais com visão de CEO de produto"],
    ["COMP-14","Gestão de TI","Hard Skill","Growth Marketing & Inbound com IA (SEO semântico, Funil, Automação de Leads)",4,2,"Comunicador latente: crescimento digital ativa motivação de impacto e escala","Growth = escalar receita com menor custo de aquisição via inbound e automação"],
    ["COMP-15","Desenvolvimento","Ferramenta/Tech","IA Generativa para Branding (Midjourney, Stable Diffusion, Firefly, DALL-E 3)",4,2,"Criativo em expansão: IA para design é zona de descoberta e experimentação","Branding com IA = serviço de alto valor com baixo custo de produção"],
    ["COMP-16","Gestão de TI","Soft Skill","Storytelling Executivo e Comunicação de Dados para clientes e investidores",4,3,"Comunicador em desenvolvimento: praticar apresentações semanais","Storytelling = converter dados e entregas em contratos — a competência que fecha vendas"],
    ["COMP-17","Gestão de TI","Certificação","Certificação PMI-ACP ou AgilePM / Scrum Master",5,0,"Executor: certificação como meta tangível — planejar data do exame com antecedência","PMI-ACP = credencial que abre portas em grandes empresas e projetos internacionais"],
    ["COMP-18","Cloud / DevOps","Certificação","AWS Cloud Practitioner ou Azure Fundamentals",4,0,"Executor: cloud como infra para entregar projetos — foco prático e imediato","AWS/Azure = requisito do mercado corporativo e base para hospedar soluções próprias"],
    ["COMP-19","Gestão de TI","Idioma","Inglês Técnico para IA & Negócios — leitura fluente + comunicação oral profissional",4,3,"Analista: progressão constante via consumo diário de conteúdo técnico em inglês","Inglês técnico = acesso a conteúdo premium, comunidade global e mercado internacional"],
    ["COMP-20","IA Criativa & Social","Hard Skill","Direção Criativa com IA: concept art, worldbuilding, narrativa visual e identidade estética",5,hasB?2:1,"Criativo: alta energia visual — zona de flow genuíno para expressão","Direção criativa = expressão de identidade única e construção de marca criativa forte"],
    ["COMP-21","IA Criativa & Social","Ferramenta/Tech","Geração de Imagem Avançada: Midjourney V6+, Stable Diffusion XL, ComfyUI, ControlNet, LoRA",5,hasB?1:1,"Criativo-técnico: domínio de imagem IA = diferencial único no mercado criativo","Imagem IA = assets de alto impacto visual para marcas, editoriais e licenciamento"],
    ["COMP-22","IA Criativa & Social","Ferramenta/Tech","Geração de Vídeo com IA: RunwayML Gen-3, Kling, Sora, Pika, CapCut AI, Adobe Firefly Video",5,hasB?1:1,"Criativo-técnico: vídeo com IA é o formato de maior alcance e monetização nas mídias sociais","Vídeo IA = formato de maior engajamento e monetização nas mídias sociais"],
    ["COMP-23","IA Criativa & Social","Hard Skill","Estratégia de Conteúdo Criativo para Mídias Sociais (Instagram, TikTok, YouTube Shorts, Pinterest)",5,hasB?2:1,"Comunicador criativo: estratégia de conteúdo alinha propósito com audiência e receita","Estratégia de conteúdo = audiência fiel que gera receita recorrente e passiva"],
    ["COMP-24","IA Criativa & Social","Ferramenta/Tech","Monetização de Conteúdo Criativo IA (licenciamento, prints, NFTs, Patreon, stock AI art)",4,hasB?1:1,"Executor: monetização criativa como modelo de negócio — abordagem analítica","Monetização criativa = múltiplas fontes de renda com baixo custo"],
  ];
  comps.forEach((row,i)=>{
    const bg=tiC[row[1]]||T.lgray,alt=i%2===0?T.lgray:T.white,isCri=row[1]==="IA Criativa & Social";
    const gap=row[4]-row[5],prio=gap>=3?"🔴 Alta/Imediata":gap===2?"🟡 Média":gap<=1?"🟢 Baixa":"✅ Fechado";
    r.push([xc(row[0],s.cell(bg,isCri?T.pink:T.blue,true,9,"center")),xc(row[1],s.cell(bg,T.ink,true,9)),xc(row[2],s.cell(alt,T.ink,false,9)),xc(row[3],s.cell(alt,T.ink,true,9)),xc(row[4],s.cell(T.ltblue,T.navy,true,10,"center")),xc(row[5],s.cell(T.input,row[5]>=3?T.green:T.red,true,10,"center")),xc(gap,s.cell(alt,T.ink,true,10,"center")),xc(prio,s.cell(alt,T.ink,true,9,"center")),xc(row[6],s.cell(alt,T.gray,false,9)),xc(row[7],s.cell(alt,T.ink,false,9))]);
  });
  addWS(wb,"Gaps de Competência",r,[9,18,16,32,13,13,10,18,30,30],[{s:{r:0,c:0},e:{r:0,c:9}}],[40,20,...Array(28).fill(52)]);}

  // ── ABA 3: Cronograma (abbreviated for space) ─────────────────────────────
  {const r=[],s=XS;
  r.push([xc(`CRONOGRAMA 5W2H & METAS SMART | 24 MESES | TRILHA A${hasB?" + TRILHA B":""}`,s.hdr(T.navy,12)),...Array(15).fill(xc("",s.hdr(T.navy)))]);
  r.push(["Mês","Fase do PDI","Comp. (Aba 2)","Área TI","O Quê / Ação (What)","Por Quê / Objetivo","Meta SMART & Critério de Aceite","Prazo","Onde / Plataforma","Custo Prev. R$","Custo Real R$","Portfólio Vinculado","Trilha","Status","PDCA & Lições Aprendidas","Evidência / Link"].map(h=>xc(h,s.hdr(T.navy,8))));
  const fBg={"Fase 1":T.ltblue,"Fase 2":T.ltgreen,"Fase 3":T.ltorang,"Fase 4":T.ltpurp,"MARCO":T.marco};
  const tiC2={"IA/Dados":T.databg,"Cloud":T.cloudbg,"Segurança":T.secbg,"Gestão":T.mgmtbg,"Dev":T.devbg,"IA Criativa":T.crebg};
  const cronRows=[
    [1,"Fase 1: Fundamentos","COMP-01,COMP-02","IA/Dados","Fundamentos de IA/LLMs e Engenharia de Prompt básica–intermediária. Configurar ambiente (Python, VS Code, GitHub, OpenAI API).","Estabelecer base técnica sólida para todos os projetos futuros com IA.","≥ 2 cursos introdutórios concluídos + ≥ 10 prompts documentados no GitHub. Repositório público.","Mês 1","DeepLearning.AI, Coursera, GitHub",0,0,"Início: Projeto 1","A","Não Iniciado"],
    [2,"Fase 1: Fundamentos","COMP-02,COMP-03","IA/Dados","Implementar RAG básico com LangChain. Criar 1º agente de IA funcional. Publicar Projeto 1.","Validar capacidade técnica de construção de agentes RAG e publicar primeira entrega.","Agente RAG com ≥ 3 docs. Projeto 1 publicado GitHub + LinkedIn. Precisão ≥ 80%.","Mês 2","LangChain Academy, DeepLearning.AI",200,0,"Entrega: Projeto 1","A","Não Iniciado"],
    [3,"Fase 1: Fundamentos","COMP-11,COMP-09","Gestão","Dominar Make (Integromat) e BPMN 2.0 básico. Criar primeiro fluxo de automação funcional com ≥ 3 etapas.","Construir capacidade de automação de processos — diferencial para consultoria Trilha A.","≥ 1 automação Make com ≥ 3 passos integrados. Diagrama BPMN criado e publicado.","Mês 3","Make Academy, Udemy BPMN, n8n.io",150,0,"Em andamento: Projeto 2","A","Não Iniciado"],
    [4,"Fase 1: Fundamentos","COMP-20,COMP-21","IA Criativa",hasB?"TRILHA B — Iniciar domínio de direção criativa com IA. Dominar Midjourney V6+ e Stable Diffusion XL. Criar primeiros 20 assets originais.":"(Trilha B não aplicável) Continuar automação com BPMN e Make avançado.",hasB?"Estabelecer identidade visual e estilo próprio no uso criativo de IA.":"Dominar BPMN 2.0 e Camunda para diferencial de consultoria.",hasB?"≥ 20 assets publicados com estilo consistente. Conta criativa ativa no Instagram/X.":"Diagrama BPMN de processo real. ≥ 1 automação Camunda funcional.","Mês 4",hasB?"Midjourney, Civitai, ComfyUI, YouTube":"Camunda, n8n, BPMN.io",100,0,hasB?"Início: Projeto Criativo 1":"Em andamento: Projeto 2",hasB?"B":"A","Não Iniciado"],
    [5,"Fase 2: Processos & Arq.","COMP-09,COMP-03","Gestão","Modelar processo operacional com BPMN 2.0 no Camunda. Integrar agente IA em ponto de decisão. Concluir Projeto 2.","Demonstrar capacidade de automação inteligente de processos — diferencial único na consultoria.","Diagrama BPMN publicado. Agente com acerto ≥ 85%. Projeto 2 entregue e publicado.","Mês 5","Camunda Platform 8, LangGraph, BPMN.io",200,0,"Entrega: Projeto 2","A","Não Iniciado"],
    [6,"Fase 2: Processos & Arq.","COMP-22,COMP-23","IA Criativa",hasB?"TRILHA B — Dominar geração de vídeo com IA (RunwayML Gen-3, Kling, Pika). Criar estratégia de conteúdo criativo.":"(Trilha B não aplicável) Iniciar sistema de identidade visual e branding com IA generativa.",hasB?"Construir capacidade de produção de vídeo criativo com IA para mídias sociais.":"Construir serviço de branding com IA como oferta de consultoria.",hasB?"≥ 5 vídeos criativos publicados. Plano de conteúdo 30 dias documentado. ≥ 200 seguidores.":"Brand book digital criado. ≥ 20 assets gerados. ≥ 1 proposta comercial enviada.","Mês 6",hasB?"RunwayML, Kling AI, Pika, CapCut AI":"Midjourney, Firefly, Canva AI, Figma",150,0,hasB?"Em andamento: Projeto Criativo 1":"Início: Projeto 3","A+B","Não Iniciado"],
    [7,"Fase 2: Processos & Arq.","COMP-15,COMP-14","IA/Dados","Criar sistema de identidade visual com IA generativa. Desenvolver guia de brand automatizado.","Construir serviço de branding com IA vendível como entrega de portfólio e receita.","Brand book digital completo. ≥ 20 assets gerados. ≥ 1 proposta comercial enviada.","Mês 7","Midjourney, Firefly, Canva AI, Figma, Make",150,0,"Início: Projeto 3","A","Não Iniciado"],
    [8,"Fase 2: Processos & Arq.","COMP-23,COMP-24","IA Criativa",hasB?"TRILHA B — Estruturar estratégia multicanal criativa (Instagram + TikTok + Pinterest). Publicar Projeto Criativo 1 e iniciar monetização.":"(Trilha B não aplicável) Dominar Power BI preditivo e data pipelines básicos.",hasB?"Lançar primeiro projeto criativo e explorar primeiras fontes de renda criativa.":"Construir capacidade de análise preditiva com pipelines de dados.",hasB?"Projeto Criativo 1 publicado. ≥ 500 seguidores. Primeira receita criativa.":"Dashboard Power BI com ≥ 3 KPIs preditivos. Case publicado.","Mês 8",hasB?"Instagram, TikTok, Pinterest, Gumroad":"Microsoft Learn, SQLBI, Python + Power BI",100,0,hasB?"Entrega: P.Criativo 1 | Início: P.Criativo 2":"Início: Projeto 4",hasB?"B":"A","Não Iniciado"],
    [9,"Fase 2: Processos & Arq.","COMP-05,COMP-10","IA/Dados","Construir dashboard KPIs preditivos com relatórios automáticos (Power BI + Python). Fechar 1º contrato.","Validar proposta de valor no mercado real e demonstrar capacidade analítica executiva.","Dashboard Power BI publicado. Relatório PDF automático. ≥ 1 contrato de consultoria assinado.","Mês 9","Microsoft Learn, SQLBI, Python, WeasyPrint",300,0,"Em andamento: Projeto 4","A","Não Iniciado"],
    [10,"Fase 2: Processos & Arq.","COMP-06,COMP-18","Cloud","Iniciar AWS Cloud Practitioner. Estudar arquitetura de soluções corporativas (TOGAF lite). Concluir Projetos 3 e 4.","Preparar base técnica de arquitetura cloud para o projeto-síntese de 1 ano.","Projetos 3 e 4 entregues. AWS Cloud Practitioner em andamento. Esboço de arquitetura de 1 solução.","Mês 10","AWS Training, TOGAF Open Group, A Cloud Guru",400,0,"Entrega: P3 e P4 | Início: P5","A","Não Iniciado"],
    [11,"Fase 2: Processos & Arq.","COMP-21,COMP-22","IA Criativa",hasB?"TRILHA B — Aprofundar técnicas avançadas: ControlNet, LoRA fine-tuning, compositing de vídeo IA. Expandir para 2ª plataforma.":"(Trilha B não aplicável) Integrar aprendizados Fases 1–2. Plataforma PME em desenvolvimento.",hasB?"Diferenciar estilo criativo e ampliar alcance para nova audiência qualificada.":"Consolidar competências e preparar entrega do marco de 1 ano.",hasB?"≥ 10 assets com técnicas avançadas publicados. ≥ 1 LoRA treinado. ≥ 1.000 seguidores.":"Portfólio P1–P4 revisado. Deck profissional criado. ≥ 2 reuniões comerciais.","Mês 11",hasB?"ComfyUI, Civitai, A1111, YouTube Shorts":"Figma, Draw.io, Storytelling",200,0,hasB?"Em andamento: Projeto Criativo 2":"Em andamento: Projeto 5",hasB?"B":"A","Não Iniciado"],
    [12,"MARCO: 1 ANO","COMP-06,COMP-13,COMP-17","Gestão","Entregar Projeto 5 (Plataforma PME — Marco 1 Ano Trilha A). Checkpoint completo do PDI. Apresentar portfólio para ≥ 3 prospects.","Validar 12 meses de desenvolvimento no mercado real e consolidar posicionamento em ambas as trilhas.","Projeto 5 entregue. ≥ 1 cliente ativo Trilha A. Portfólio de 5 projetos publicados."+(hasB?" ≥ 1.000 seguidores Trilha B.":""),"Mês 12","Revisão PDI, LinkedIn, eventos tech"+(hasB?", Instagram":""),200,0,"Entrega: P5 ⭐ MARCO 1 ANO","A+B","Não Iniciado"],
    [13,"Fase 3: Especialização","COMP-13,COMP-14","Gestão","Criar gerador automático de propostas comerciais. Padronizar documentação de projetos com IA.","Aumentar taxa de conversão com propostas profissionais automatizadas.","Template de proposta gerada em < 15 min. ≥ 3 propostas enviadas. Taxa de resposta ≥ 40%.","Mês 13","GPT-4o, Google Docs API, PandaDoc, HubSpot",200,0,"Início: Projeto 6","A","Não Iniciado"],
    [14,"Fase 3: Especialização","COMP-24,COMP-20","IA Criativa",hasB?"TRILHA B — Estruturar modelo de monetização criativa escalável: Gumroad, licenciamento, stock IA, pacotes para marcas.":"(Trilha B não aplicável) Desenvolver agente de atendimento e captação de leads multicanal.",hasB?"Construir fonte de renda passiva e recorrente a partir do portfólio criativo de IA.":"Automatizar geração e qualificação de leads para escalar receita de consultoria.",hasB?"≥ 3 produtos criativos à venda. Receita criativa acumulada ≥ R$ 500. Projeto Criativo 2 entregue.":"Agente em ≥ 2 canais. ≥ 10 leads qualificados capturados. Projeto 6 entregue.","Mês 14",hasB?"Gumroad, Shutterstock AI, Adobe Stock, Artstation":"ManyChat, HubSpot AI, LangChain, Calendly",150,0,hasB?"Entrega: P.Criativo 2 | Início: P.Criativo 3":"Entrega: P6 | Início: P7",hasB?"B":"A","Não Iniciado"],
    [15,"Fase 3: Especialização","COMP-03,COMP-11","IA/Dados","Desenvolver agente de atendimento e captação de leads multicanal. Integrar CRM com IA.","Automatizar geração e qualificação de leads para escalar receita de consultoria.","Agente em ≥ 2 canais. ≥ 10 leads qualificados capturados. Projeto 6 entregue.","Mês 15","ManyChat, HubSpot AI, LangChain, Calendly",200,0,"Entrega: P6 | Início: P7","A","Não Iniciado"],
    [16,"Fase 3: Especialização","COMP-15,COMP-14","IA/Dados","Concluir Projeto 7 (Branding Escalável). Criar estratégia de posicionamento de marca pessoal integrada.","Unificar identidade profissional e fechar 2º cliente ativo.","Projeto 7 entregue. Estratégia de posicionamento documentada. ≥ 2 clientes. MRR ≥ R$ 3.000.","Mês 16","Coursera Brand Strategy, SEMrush, Figma",300,0,"Entrega: P7 | Início: P8","A","Não Iniciado"],
    [17,"Fase 3: Especialização","COMP-22,COMP-23","IA Criativa",hasB?"TRILHA B — Produzir série criativa temática de alto impacto (8–12 peças) e lançar como coleção coesa.":"(Trilha B não aplicável) Implementar estratégia omnichannel com IA e growth hacking.",hasB?"Construir reconhecimento de estilo único e escalar audiência qualificada para monetização.":"Escalar audiência qualificada e receita de consultoria com menor custo de aquisição.",hasB?"Série criativa lançada. ≥ 2.000 seguidores. ≥ 1 colaboração. Receita criativa ≥ R$ 1.000.":"Estratégia omnichannel mapeada. MRR consultoria ≥ R$ 5.000. ≥ 1.000 seguidores.","Mês 17",hasB?"RunwayML, Kling, Midjourney, Behance":"Rock Content, Meta Ads, Google Ads",200,0,hasB?"Em andamento: Projeto Criativo 3":"Em andamento: Projeto 9",hasB?"B":"A","Não Iniciado"],
    [18,"Fase 3: Especialização","COMP-08,COMP-12","Segurança","Estudar LGPD aplicada a IA e governança de dados em projetos corporativos. Estruturar SOPs.","Dominar compliance de IA para fechar contratos corporativos de maior ticket.","Checklist LGPD/AI governance criado. SOPs de ≥ 3 processos documentados.","Mês 18","LGPD para IA — cursos, SAFe Agile, ClickUp",200,0,"Início: Projeto 8","A","Não Iniciado"],
    [19,"Fase 4: Escala & Autoridade","COMP-12,COMP-17","Gestão","Central operacional de projetos funcionando. Preparar certificação PMI-ACP. Criar pacotes recorrentes.","Profissionalizar gestão de múltiplos clientes e obter credencial de alto valor de mercado.","PMI-ACP inscrito. ≥ 1 pacote recorrente vendido. Projeto 8 entregue. MRR ≥ R$ 5.000.","Mês 19","PMI.org, ClickUp Advanced, Jira, Atlassian",700,0,"Entrega: P8 | Início: P9","A","Não Iniciado"],
    [20,"Fase 4: Escala & Autoridade","COMP-24,COMP-20","IA Criativa",hasB?"TRILHA B — Lançar infoproduto criativo (preset pack, curso IA criativa, template bundle). Funil de vendas automatizado.":"(Trilha B não aplicável) Concluir Projeto 9. Funil de vendas automatizado Trilha A.",hasB?"Criar produto digital escalável com receita passiva consistente.":"Lançar primeiro produto digital ou serviço empacotado na Trilha A.",hasB?"Projeto Criativo 3 entregue. Infoproduto lançado. ≥ 20 vendas. Receita criativa total ≥ R$ 3.000.":"Produto Trilha A lançado. ≥ 10 contratos. Projeto 9 entregue. MRR Trilha A ≥ R$ 7.000.","Mês 20",hasB?"Gumroad, Hotmart, RD Station, Meta Ads":"Hotmart, ActiveCampaign, MemberKit, Meta Ads",300,0,hasB?"Entrega: P.Criativo 3 | Início: P.Criativo 4":"Entrega: P9 | Início: P10",hasB?"B":"A","Não Iniciado"],
    [21,"Fase 4: Escala & Autoridade","COMP-13,COMP-16","Gestão","Concluir Projeto 9. Estruturar funil de vendas automatizado Trilha A.","Lançar primeiro produto digital ou serviço empacotado na Trilha A com receita escalável.","Produto Trilha A lançado. ≥ 10 vendas ou contratos. Projeto 9 entregue. MRR Trilha A ≥ R$ 7.000.","Mês 21","Hotmart, ActiveCampaign, MemberKit, Meta Ads",500,0,"Entrega: P9 | Início: P10","A","Não Iniciado"],
    [22,"Fase 4: Escala & Autoridade","COMP-06,COMP-04","Cloud","Documentar transformação digital de cliente real. Preparar apresentação executiva e white paper.","Construir case corporativo de alto impacto para fechar contratos de maior ticket.","Case corporativo 70% documentado. White paper esboçado. Projeto 10 em desenvolvimento.","Mês 22","MIT xPRO, Enterprise Architecture Coursera",500,0,"Início: Projeto 10","A","Não Iniciado"],
    [23,"Fase 4: Escala & Autoridade","COMP-16,COMP-13","Gestão","Projeto 10 em finalização. Publicar artigos técnicos e criativos. Palestra ou workshop realizado.","Consolidar autoridade pública em ambas as trilhas e gerar oportunidades inbound.","≥ 1 palestra/workshop. ≥ 2 artigos publicados externamente. MRR total (A+B) ≥ R$ 8.000.","Mês 23","LinkedIn, Medium, eventos tech"+(hasB?", YouTube":""),200,0,"Em finalização: P10"+(hasB?" | P.Criativo 4":""),"A+B","Não Iniciado"],
    [24,"MARCO FINAL: 24 MESES","COMP-17,COMP-06,COMP-24","Gestão","Entregar Projeto 10"+(hasB?" e Projeto Criativo 4":"")+". Publicar portfólio integral. Roadmap 2027.","Consolidar 24 meses de transformação profissional e inaugurar nova fase de carreira.","P10 entregue."+(hasB?" P.Criativo 4 entregue. 16 projetos publicados.":"12 projetos publicados.")+" ≥ 3 clientes. MRR ≥ R$ 10.000. Certificação obtida.","Mês 24","Revisão geral, LinkedIn, planejamento estratégico",200,0,"Entrega: P10"+(hasB?" + P.Criativo 4":"")+" ⭐ MARCO FINAL","A+B","Não Iniciado"],
  ];
  cronRows.forEach(row=>{
    const isM=row[1].includes("MARCO"),fk=isM?"MARCO":row[1].split(":")[0].trim();
    const bg=fBg[fk]||T.white,tri=row[12],tiBg=tiC2[row[3]]||T.lgray;
    const rowBg=tri==="B"?T.pinklt:tri==="A+B"&&isM?T.marco:bg;
    r.push([xc(row[0],s.cell(rowBg,tri==="B"?T.pink:isM?T.navy:T.blue,true,10,"center")),xc(row[1],s.cell(rowBg,T.ink,false,9)),xc(row[2],s.cell(rowBg,T.ink,false,9)),xc(row[3],s.cell(tri==="B"?T.pink:tiC2[row[3]]||T.lgray,T.ink,true,9,"center")),xc(row[4],s.cell(rowBg,T.ink,false,9)),xc(row[5],s.cell(rowBg,T.ink,false,9)),xc(row[6],s.cell(rowBg,T.ink,false,9)),xc(row[7],s.cell(rowBg,T.ink,false,9,"center")),xc(row[8],s.cell(rowBg,T.ink,false,9)),xc(row[9],s.cell(T.lgray,T.ink,false,10,"center")),xc(row[10],s.cell(T.input,T.green,false,10,"center")),xc(row[11],s.cell(rowBg,T.ink,false,9)),xc(row[12],s.cell(tri==="B"?T.pinklt:T.ltblue,tri==="B"?T.pink:T.sky,true,9,"center")),xc(row[13],s.cell(T.input,T.ink,false,9,"center")),xc("[Registrar obstáculos e ações corretivas]",s.cell(T.input,T.mid,false,8)),xc("[Link certificado / repositório]",s.cell(T.input,T.mid,false,8))]);
  });
  r.push([xc("TOTAL ORÇAMENTO T&D (24 MESES — TRILHA A"+(hasB?"+B":"")+")",s.hdr(T.navy,9)),...Array(8).fill(xc("",s.hdr(T.navy))),xc("R$ 5.600",s.hdr(T.navy,9)),xc("R$ 0",{...s.hdr(T.navy,9),font:{...s.hdr(T.navy,9).font,color:{rgb:toARGB(T.gold)}}}),...Array(5).fill(xc("",s.hdr(T.navy)))]);
  addWS(wb,"Cronograma 5W2H",r,[7,22,14,14,30,26,26,13,20,11,11,20,14,14,22,22],[{s:{r:0,c:0},e:{r:0,c:15}}],[40,22,...Array(26).fill(72)]);}

  // ── ABA 4: Portfólio ──────────────────────────────────────────────────────
  {const r=[],s=XS,totalP=12+(hasB?4:0);
  r.push([xc(`PORTFÓLIO DE PROJETOS | 12 TRILHA A${hasB?" + 4 TRILHA B (IA CRIATIVA) | 16 TOTAL":""}`,s.hdr(T.navy,12)),...Array(8).fill(xc("",s.hdr(T.navy)))]);
  r.push(["Bimestre","Mês Início/Fim","Título do Projeto","Foco / Área TI","Escopo & Problema de Negócio","Stack Tecnológica","Entregáveis Práticos","Critério de Sucesso SMART","Status de Execução"].map(h=>xc(h,s.hdr(T.navy,8))));
  r.push([xc("TRILHA A — GESTÃO DE PROJETOS · ARQUITETURA · BRANDING · CONTEÚDO AUTOMATIZADO",s.hdr(T.blue,9)),...Array(8).fill(xc("",s.hdr(T.blue)))]);
  const bgsA=["E3F2FD","E8F5E9","F3E5F5","E3F2FD","FFF9C4","E3F2FD","FCE4EC","F3E5F5","E3F2FD","E0F7FA","FFF9C4","EDE7F6"];
  [["Bimestre 1","Meses 1–2","Assistente Virtual de Gestão de Cronograma e Riscos","Gestão de IA (IA/Dados)","Agente RAG que responde sobre status, riscos e prazos com base em documentos carregados e gera relatório automático.","LangChain/LangGraph · OpenAI GPT-4o · ChromaDB/Pinecone · Python+FastAPI · Streamlit · GitHub","Agente RAG funcional (≥3 docs) · Interface web · Relatório automático · Documentação · Vídeo demo 3min","Precisão ≥80% · Relatório em <30seg · GitHub+LinkedIn publicados · ≥10 engajamentos"],
   ["Bimestre 2","Meses 3–5","Automação de Processo Operacional com BPMN + Agente IA","Gestão de IA (Cloud/DevOps · BPMN)","BPMN 2.0 no Camunda com agente IA em pontos de decisão e alertas automáticos via Slack/email.","Camunda Platform 8 · Make/n8n · OpenAI GPT-4o · BPMN.io · Slack API/Gmail API · Docker","Diagrama BPMN publicado · Processo ponta a ponta automatizado · Agente em ≥1 decisão · Relatório de tempo","Tempo manual reduzido ≥40% · Agente com acerto ≥85% · Doc aprovada · Case publicado"],
   ["Bimestre 3","Meses 7–8","Sistema de Branding & Guia Visual Automatizado com IA Generativa","Branding com IA (IA Generativa · Design)","Sistema que gera paletas, assets e brand book completo a partir de briefing textual.","Midjourney/Stable Diffusion · Adobe Firefly/Canva AI · GPT-4o · Make · Figma · Google Slides API","Brand book digital (PDF+Figma) · ≥20 assets visuais · Templates ≥3 formatos · Guia de tom de voz","Brand book aprovado por ≥2 profissionais · Assets em publicações reais · Case com antes/depois"],
   ["Bimestre 4","Meses 9–10","Dashboard de KPIs com Análise Preditiva e Relatórios Automáticos","Gestão de IA (IA/Dados · Power BI · MLOps)","Dashboard Power BI com modelos preditivos, relatórios PDF automáticos e alertas inteligentes.","Power BI+DAX · Python scikit-learn · GPT-4o (narrativa) · Make/Zapier · Jira API · ReportLab","Dashboard publicado · Modelo preditivo ≥75% acurácia · PDF automático mensal · Alertas configurados","Dashboard com dados reais · Relatório sem intervenção manual · Alertas em ≥3 cenários"],
   ["Bimestre 5 ⭐","Meses 10–12","Arquiteto de Solução: Plataforma Integrada de Gestão & Marketing para PMEs","Arquitetura Cloud & Soluções (Cloud/DevOps · IA/Dados · Gestão)","Arquitetura e MVP de plataforma PME que unifica gestão de projetos, CRM, conteúdo, KPIs e branding.","AWS/Azure · LangChain (agentes) · Power BI Embedded · HubSpot/Pipedrive API · Make · Figma (UX) · Draw.io · Docker","Doc. de Arquitetura (≥20 págs) · Diagrama cloud · Protótipo Figma · Módulo IA funcional (MVP) · Apresentação executiva","Arquitetura validada por arquiteto/CTO externo · Demo para ≥2 prospects · ≥1 proposta comercial · MARCO: 5 projetos"],
   ["Bimestre 6","Meses 13–15","Gerador Inteligente de Propostas Comerciais e Documentação","Gestão de IA (Dev & Sistemas · Automação)","Sistema que gera propostas e SoW a partir de briefing com templates por setor e CRM integrado.","GPT-4o · Typeform/Tally · Make · Google Docs API · HubSpot CRM · DocuSign/PandaDoc","Sistema de proposta funcionando · ≥10 propostas geradas · Template SoW automatizado · Relatório de conversão","Proposta em <15 min · Taxa de aprovação ≥30% · ≥5 contratos fechados · Case com métricas"],
   ["Bimestre 7","Meses 15–16","Agente de Atendimento e Captação de Leads em Redes Sociais","Conteúdo & Social Media (IA/Dados · Automação · Segurança)","Agente multicanal (Instagram, LinkedIn, WhatsApp) com qualificação, agendamento e LGPD compliance.","ManyChat Pro · LinkedIn Sales Nav. API · GPT-4o · Calendly API · HubSpot CRM · Make · LGPD layer","Agente em ≥3 canais · Qualificação configurada · CRM integrado · Dashboard de leads · ≥50 leads","Qualificação ≥40% · Resposta <2 min · ≥10 reuniões agendadas · ROI documentado"],
   ["Bimestre 8","Meses 16–17","Plano de Branding e Posicionamento Digital Escalável com IA","Branding com IA (IA Generativa · Growth)","Framework de branding com auditoria IA, plano de conteúdo 90 dias, omnichannel e KPIs de marca.","SEMrush/Ahrefs · Brandwatch/Mention · GPT-4o · Canva AI · Buffer/Hootsuite · Power BI","Relatório de auditoria (≥20 págs) · Estratégia de posicionamento · Plano 90 dias · Dashboard KPIs · Framework replicável","Framework em ≥1 cliente · Seguidores +20% em 90 dias · ≥2 cases publicados · Framework vendido"],
   ["Bimestre 9","Meses 18–19","Central Operacional de Projetos para Squads Ágeis","Gestão de IA (Gestão de TI · Cloud · DevOps)","Workspace completo com OKRs, sprints automáticos, relatórios por IA e onboarding automatizado.","ClickUp/Notion · Jira+IA · GPT-4o · Slack bots · Make · Miro · GitHub Actions","Workspace documentado · ≥5 SOPs criados · Dashboard OKRs · Manual de onboarding · ≥1 sprint documentado","Squad usando por ≥1 mês · Velocidade +25% · Satisfação ≥8/10 · Central vendida para ≥1 cliente"],
   ["Bimestre 10","Meses 20–21","Lançamento de Solução Digital ou Infoproduto Gerido por IA","Conteúdo & Social Media (Dev & Sistemas · IA Generativa)","Produto digital com funil automatizado e onboarding por IA.","Hotmart/Kiwify · GPT-4o (conteúdo+copy) · ActiveCampaign/RD Station · Meta Ads · MemberKit · Make","Produto lançado e à venda · Funil automatizado · ≥20 clientes pagantes · Suporte automatizado","Receita ≥R$ 5.000 no bimestre · NPS ≥8/10 · Conclusão ≥60% · Produto escalável documentado"],
   ["Bimestre 11","Meses 22–23","Estudo de Caso: Transformação Digital & Implementação de IA Corporativa","Arquitetura Cloud & Soluções (IA/Dados · Cloud · MLOps · Segurança)","Documentação de transformação digital real: AS-IS → TO-BE, agentes IA, MLOps, LGPD, resultados mensuráveis.","Stack completa 24 meses · LangChain/LangGraph · Power BI · AWS/Azure · Make/Camunda · Docker+CI/CD · Figma+GPT-4o","Case completo (≥30 págs) · Deck executivo (20 slides) · White paper (≥10 págs) · Vídeo de apresentação","Case apresentado a ≥3 decision-makers · ≥1 proposta gerada · White paper publicado externamente"],
   ["Bimestre 12 ⭐","Meses 23–24","Consolidação Final: Portfólio Executivo, Roadmap e Posicionamento de Mercado","Gestão de TI · Arquitetura (Todas as especializações)","Revisão total de portfólio Trilha A, apresentação executiva completa e roadmap para os próximos 2 anos.","Todas as ferramentas do PDI · Figma (pitch deck) · LinkedIn Premium · GPT-4o (white paper) · Canva AI","Portfólio Trilha A revisado e publicado · Pitch deck profissional · Roadmap 2027 documentado · Proposta de serviços","12 projetos Trilha A publicados · ≥3 clientes ativos · MRR Trilha A ≥R$ 10.000 · Certificação PMI-ACP · MARCO FINAL"],
  ].forEach((p,i)=>{
    const isM=p[0].includes("⭐"),bg="#"+(isM?"FFF9C4":bgsA[i]);
    r.push([...p.map((v,ci)=>xc(v,s.cell(bg,ci===0&&isM?T.navy:T.ink,ci<2||isM,9,ci<2?"center":"left"))),xc("Não Iniciado",s.cell(T.input,T.ink,false,9,"center"))]);
  });
  if(hasB){
    r.push([xc("TRILHA B — IA CRIATIVA & SOCIAL: MÍDIAS SOCIAIS, CONTEÚDO CRIATIVO E MONETIZAÇÃO",s.hdr(T.pink,9)),...Array(8).fill(xc("",s.hdr(T.pink)))]);
    [["Projeto Criativo 1","Meses 4–8","Portfólio Visual Inaugural — Série de ≥ 30 Assets com Estilo Coeso","IA Criativa & Social (Direção Criativa · Imagem IA)","Criar série de ≥30 peças com estilo visual coeso (concept art, retrato cinemático ou worldbuilding) e publicar nas plataformas-foco.","Midjourney V6+ · Stable Diffusion XL · ComfyUI+ControlNet · Adobe Firefly · Canva AI · Instagram/Artstation","≥30 assets com estilo coeso · Conta nas plataformas-foco ativa · Post de lançamento de série · Primeiros produtos à venda","≥500 seguidores ao fim · ≥1 produto criativo vendido · Identidade visual de perfil consistente"],
     ["Projeto Criativo 2","Meses 11–14","Série de Vídeo Criativo com IA — Narrativa Visual em Movimento","IA Criativa & Social (Vídeo IA · Social Media)","Série de ≥8 vídeos criativos de 15–60 segundos para TikTok, Instagram Reels e YouTube Shorts usando IA generativa.","RunwayML Gen-3 · Kling AI · Pika 2.0 · CapCut AI · ElevenLabs (narração) · DaVinci Resolve · TikTok/Reels","≥8 vídeos criativos publicados · Série temática coesa · BTS documentados · Tutorial de processo · Produtos vinculados","≥1.000 seguidores totais · ≥1 vídeo com >5.000 views · Receita criativa ≥R$ 1.000 · ≥1 colaboração"],
     ["Projeto Criativo 3","Meses 17–20","Lançamento de Infoproduto Criativo — Preset Pack, Curso ou Template Bundle","IA Criativa & Social (Monetização · Produto Digital)","Criar e lançar produto digital criativo (pack de prompts, preset Midjourney, mini-curso ou template bundle) com funil automatizado.","Gumroad/Hotmart · GPT-4o (copy de venda) · Canva AI (materiais) · ActiveCampaign · Meta Ads · Make · Discord","Produto digital criativo lançado · Página de vendas publicada · Funil de e-mail automatizado · ≥20 vendas","Receita criativa ≥R$ 3.000 no lançamento · NPS de compradores ≥8/10 · ≥2.000 seguidores totais"],
     ["Projeto Criativo 4 ⭐","Meses 20–24","Portfólio Criativo Final & Posicionamento como Criador de IA Generativa","IA Criativa & Social (Todas as especializações criativas)","Revisão e publicação do portfólio criativo completo, nicho de posicionamento e roadmap criativo para 2027.","Portfólio de todos os projetos B · Behance/Artstation · Linktree/Bio link · GPT-4o (bio e manifesto) · Figma · LinkedIn+Instagram+TikTok","Portfólio criativo completo e publicado · Bio criativa e manifesto de nicho · Roadmap criativo 2027 · ≥4 produtos à venda","4 projetos criativos publicados · ≥3.000 seguidores totais · Receita criativa recorrente ≥R$ 2.000/mês · MARCO FINAL TRILHA B"],
    ].forEach((p,i)=>{
      const isM=p[0].includes("⭐"),bg=isM?T.marco:T.pinklt;
      r.push([...p.map((v,ci)=>xc(v,s.cell(bg,ci===0?T.pink:T.ink,ci<2||isM,9,ci<2?"center":"left"))),xc("Não Iniciado",s.cell(T.input,T.ink,false,9,"center"))]);
    });
  }
  r.push([xc(`0 de ${totalP} projetos concluídos | Taxa: 0%`,s.hdr(T.teal,10)),...Array(7).fill(xc("",s.hdr(T.teal))),xc("0%",{...s.hdr(T.teal,11),font:{...s.hdr(T.teal,11).font,color:{rgb:toARGB(T.gold)}}})]);
  addWS(wb,"Portfólio de Projetos",r,[13,14,28,22,40,32,34,34,18],[{s:{r:0,c:0},e:{r:0,c:8}}],[40,22,22,...Array(20).fill(110)]);}

  // ── ABA 5: Diagnóstico ────────────────────────────────────────────────────
  {const r=[],s=XS;
  r.push([xc("DIAGNÓSTICO DE APTIDÕES PARA IA | Resultado do App de Testes — "+now,s.hdr(T.navy2,13)),...Array(7).fill(xc("",s.hdr(T.navy2)))]);
  r.push([xc("Base científica: Holland (RIASEC) · Gardner · Big Five · Kolb · Csikszentmihalyi · Schein · CHA",s.hdr(T.navy2,8,false,T.gold)),...Array(7).fill(xc("",s.hdr(T.navy2)))]);
  r.push(Array(8).fill(xc("")));
  r.push([xc("1.  DADOS DO DIAGNÓSTICO",s.hdr(T.pink,10)),...Array(7).fill(xc("",s.hdr(T.pink)))]);
  [["Data da Avaliação",now],["Testes Realizados","7 de 7 — bateria completa"],["Nome do Avaliado",nome],
   ["Perfil Comportamental Detectado",topL+" (dominante) · "+secL+" (secundário)"],
   ["Área Primária Recomendada",primary.title+" — "+matchPct+"% de compatibilidade"],
   ["Trilha B Ativada",hasB?"✅ Sim — score CRI = "+scores.CRI+" pts (≥ 12)":"⬜ Não — score CRI = "+(scores.CRI||0)+" pts (< 12 pts)"],
   ["Score Total da Bateria (soma bruta)",Object.values(scores).reduce((a,b)=>a+b,0)+" pts"],
   ["Análise IA do Currículo",aiAnalysis?"✅ Realizada e integrada":"⬜ Não realizada"],
  ].forEach((row,i)=>{
    r.push([xc(row[0],s.cell(i%2===0?T.stripe:T.lgray,T.gray,true,9)),xc(row[1],s.cell(i%2===0?T.input:T.white,T.ink,false,9)),...Array(6).fill(xc("",s.cell(i%2===0?T.input:T.white)))]);
  });
  r.push(Array(8).fill(xc("")));
  r.push([xc("2.  DIMENSÕES DE APTIDÃO",s.hdr(T.teal,10)),...Array(7).fill(xc("",s.hdr(T.teal)))]);
  r.push(["Dimensão","Ícone","Score Bruto","Score (%)","Nível","Pontos Fortes","Desenvolvimento Sugerido","Vínculo COMP"].map(h=>xc(h,s.hdr(T.teal,8))));
  const dDev={SIS:"Aprofundar LangGraph, Docker, CI/CD e arquitetura cloud",CRI:"Avançar em ComfyUI, ControlNet, LoRA e vídeo IA",DAD:"Aprofundar scikit-learn, SQL avançado e Power BI preditivo",HUM:"Desenvolver storytelling de dados e NLP aplicado",EST:"Aprofundar Product Leadership e gestão de portfólio",SEC:"Estudar LGPD avançada, ISO 27001 e AI Act europeu"};
  const dStr={SIS:"Raciocínio algorítmico, depuração, arquitetura",CRI:"Direção criativa, composição visual, identidade estética",DAD:"Reconhecimento de padrões, pensamento estatístico",HUM:"Empatia, facilitação, comunicação técnica acessível",EST:"Visão sistêmica, roadmap, priorização, OKRs",SEC:"Pensamento crítico sobre riscos, compliance, AI safety"};
  const dComp={SIS:"COMP-01, COMP-06, COMP-07, COMP-09",CRI:"COMP-20, COMP-21, COMP-22, COMP-15",DAD:"COMP-02, COMP-05, COMP-10, COMP-18",HUM:"COMP-08, COMP-16, COMP-23",EST:"COMP-12, COMP-13, COMP-14, COMP-17",SEC:"COMP-08, COMP-17, COMP-19, COMP-24"};
  const dColors={SIS:T.sky,CRI:T.pink,DAD:T.teal,HUM:T.purple,EST:T.gold,SEC:T.coral};
  Object.entries(DIMS).forEach(([id,dim],i)=>{
    const raw=Math.round(scores[id]||0),pct=Math.round((raw/maxS)*100);
    const lvl=pct>=80?"Muito Alto":pct>=60?"Alto":pct>=40?"Médio":pct>=20?"Baixo":"Muito Baixo";
    const alt=i%2===0?T.lgray:T.white;
    r.push([xc(dim.label,s.cell(dColors[id]+"33",T.ink,true,9)),xc(dim.icon,s.cell(dColors[id]+"33",T.ink,false,10,"center")),xc(raw,s.cell(T.ltblue,T.blue,true,10,"center")),xc(pct+"%",s.cell(T.ltblue,T.blue,true,10,"center")),xc(lvl,s.cell(alt,T.ink,false,9,"center")),xc(dStr[id],s.cell(alt,T.ink,false,9)),xc(dDev[id],s.cell(alt,T.ink,false,9)),xc(dComp[id],s.cell(T.ltblue,T.blue,false,9))]);
  });
  r.push(Array(8).fill(xc("")));
  r.push([xc("3.  RANKING DE COMPATIBILIDADE POR ÁREA DE IA",s.hdr(T.orange,10)),...Array(7).fill(xc("",s.hdr(T.orange)))]);
  r.push(["Posição","Área de IA","Compatibilidade (%)","Trilha PDI","Cargos Recomendados","Ferramentas Prioritárias","Vínculo Projetos Aba 4","Observações"].map(h=>xc(h,s.hdr(T.orange,8))));
  const rankBgs=["FFF9C4","E3F2FD","FCE4EC","F3E5F5","E0F2F1","FBE9E7","E8EAF6"];
  ranked.forEach((area,i)=>{
    const sc2=Object.entries(area.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0),p=Math.round((sc2/totalMax)*100);
    const bg="#"+(rankBgs[i]||"F5F7FA");
    r.push([xc(`${i+1}º`,s.cell(bg,T.ink,true,10,"center")),xc(area.title,s.cell(bg,T.ink,true,9)),xc(p+"%",s.cell(T.ltblue,T.blue,true,10,"center")),xc(area.trilha==="B"?"Trilha B":"Trilha A",s.cell(area.trilha==="B"?T.pinklt:T.ltblue,area.trilha==="B"?T.pink:T.sky,true,9,"center")),xc(area.roles.join(", "),s.cell(bg,T.ink,false,9)),xc(area.tools.join(", "),s.cell(bg,T.ink,false,9)),xc(i===0?"Projetos 5,6,9 (A)":i===1?"Projetos 4,5,11 (A)":i===2&&hasB?"Projetos Criativos 1–4 (B)":"Projetos 1,4 (A)",s.cell(bg,T.ink,false,9)),xc("",s.cell(T.input,T.ink,false,9))]);
  });
  r.push(Array(8).fill(xc("")));
  r.push([xc("4.  ANÁLISE QUALITATIVA DO PERFIL",s.hdr(T.purple,10)),...Array(7).fill(xc("",s.hdr(T.purple)))]);
  [["Dimensão Dominante",topL],["2ª Dimensão",secL],
   ["Perfil T-shaped Detectado",primary.title+" com transição em "+ranked[1]?.title+" e "+ranked[2]?.title],
   ["Área de Flow Profissional",primary.title],
   ["Âncora de Carreira Principal",scores.EST>=20?"Empreendedorismo / Desafio Puro":scores.HUM>=18?"Dedicação a uma Causa":scores.CRI>=15?"Criatividade Pura":"Segurança / Competência Técnica"],
   ["Estilo Cognitivo Predominante",scores.SIS>scores.CRI?"Analítico-sistemático":"Visual-imagístico"],
   ["Score Criativo (Trilha B)",hasB?"✅ "+scores.CRI+" pts — Trilha B gerada e integrada":"⬜ "+(scores.CRI||0)+" pts — abaixo do limiar de 12 pts"],
   ["Recomendação de Desenvolvimento Prioritário","Priorizar projetos práticos em "+primary.title+" nos próximos 6 meses. Ferramentas: "+primary.tools.slice(0,3).join(", ")+"."],
   ["Análise do Currículo via IA",aiAnalysis||"Não realizada — fazer upload do currículo para análise automática"],
  ].forEach((row,i)=>{
    r.push([xc(row[0],s.cell(i%2===0?T.stripe:T.lgray,T.gray,true,9)),xc(row[1],s.cell(i%2===0?T.input:T.white,T.ink,false,9)),...Array(6).fill(xc("",s.cell(i%2===0?T.input:T.white)))]);
  });
  r.push(Array(8).fill(xc("")));
  r.push([xc("Gerado automaticamente pelo App de Testes de Aptidão para IA. Campos em fundo amarelo são editáveis. Última atualização: "+now,s.cell(T.lgray,T.gray,false,8,"center")),...Array(7).fill(xc("",s.cell(T.lgray)))]);
  addWS(wb,"Diagnóstico de Aptidões",r,[22,10,14,14,26,28,30,24],[{s:{r:0,c:0},e:{r:0,c:7}},{s:{r:1,c:0},e:{r:1,c:7}}],[42,20,12,...Array(60).fill(28)]);}

  XLSX.writeFile(wb,fname);
  return fname;
}
export default function App(){
  const [screen,   setScreen]   = useState("welcome");
  const [profile,  setProfile]  = useState({});
  const [cvText,   setCvText]   = useState("");
  const [aiAnal,   setAiAnal]   = useState("");
  const [aiLoad,   setAiLoad]   = useState(false);
  const [activeTest,setActTest] = useState(null);
  const [currentQ, setCurrentQ] = useState(0);
  const [answers,  setAnswers]  = useState({});
  const [scores,   setScores]   = useState({SIS:0,CRI:0,DAD:0,HUM:0,EST:0,SEC:0});
  const [completed,setCompleted]= useState([]);
  const [curAns,   setCurAns]   = useState(null);
  const [fading,   setFading]   = useState(false);
  const [exStatus, setExStatus] = useState("idle");
  const [exName,   setExName]   = useState("");
  const [formErr,  setFormErr]  = useState({});
  const topRef = useRef(null);
  const fileRef= useRef(null);

  const ranked   = rankAreas(scores);
  const totalMax = Math.max(...ranked.map(a=>Object.entries(a.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0)),1);
  const maxScore = Math.max(...Object.values(scores),1);
  const prog     = Math.round((completed.length/TESTS.length)*100);
  const hasB     = isCriativo(scores);
  const st = ()=>topRef.current?.scrollIntoView({behavior:"smooth"});

  function computeScores(ans){
    const s={SIS:0,CRI:0,DAD:0,HUM:0,EST:0,SEC:0};
    TESTS.forEach(t=>t.qs.forEach((q,qi)=>{
      const v=ans[`${t.id}_${qi}`];
      if(v!=null) Object.entries(q.d).forEach(([d,w])=>{s[d]=(s[d]||0)+v*w;});
    }));
    return s;
  }

  const handleCV = async(file)=>{
    if(!file)return;
    setAiLoad(true);
    const reader=new FileReader();
    reader.onload=async(e)=>{
      const text=e.target.result;
      setCvText(text.slice(0,6000));
      try{
        const resp=await fetch("https://api.anthropic.com/v1/messages",{
          method:"POST",headers:{"Content-Type":"application/json"},
          body:JSON.stringify({model:"claude-sonnet-4-6",max_tokens:1000,
            messages:[{role:"user",content:`Analise o currículo abaixo e retorne APENAS um JSON (sem markdown):
{"cargoAtual":"cargo mais recente","cargoAlvo":"cargo-alvo inferido em IA","graduacao":"graduação em andamento ou mais recente","proposito":"propósito profissional em 2 frases","competenciasDetectadas":["até 5 competências técnicas"],"observacoes":"observação de até 2 frases"}
Currículo:\n${text.slice(0,4000)}`}]})});
        const data=await resp.json();
        const raw=data.content?.[0]?.text||"{}";
        const parsed=JSON.parse(raw.replace(/```json|```/g,"").trim());
        setProfile(p=>({...p,
          cargoAtual:p.cargoAtual||parsed.cargoAtual||"",
          cargoAlvo:p.cargoAlvo||parsed.cargoAlvo||"",
          graduacao:p.graduacao||parsed.graduacao||"",
          proposito:p.proposito||parsed.proposito||"",
        }));
        setAiAnal(`Competências detectadas: ${(parsed.competenciasDetectadas||[]).join(", ")}. ${parsed.observacoes||""}`);
      }catch{setAiAnal("Análise parcial — preencha os campos manualmente.");}
      setAiLoad(false);
    };
    reader.readAsText(file);
  };

  const handleNext=()=>{
    if(curAns===null)return;
    const key=`${activeTest.id}_${currentQ}`;
    const newA={...answers,[key]:curAns};
    setAnswers(newA); setFading(true);
    setTimeout(()=>{
      if(currentQ<activeTest.qs.length-1){
        setCurrentQ(currentQ+1); setCurAns(null); setFading(false);
      } else {
        const nc=[...completed,activeTest.id]; setCompleted(nc);
        const ns=computeScores(newA); setScores(ns);
        setActTest(null); setCurrentQ(0); setCurAns(null); setFading(false);
        setScreen(nc.length===TESTS.length?"results":"tests");
      }
    },200);
    st();
  };

  const handleExport=async()=>{
    setExStatus("exporting");
    try{
      await new Promise(r=>setTimeout(r,500));
      const rk=rankAreas(scores);
      const fname=buildFullPDI(profile,scores,rk,aiAnal);
      setExName(fname); setExStatus("done");
    }catch(e){console.error(e);setExStatus("error");}
    setTimeout(()=>setExStatus(s=>s==="error"?"idle":s),4000);
  };

  const validateForm=()=>{
    const e={}; if(!profile.nome?.trim())e.nome="Nome é obrigatório";
    setFormErr(e); return Object.keys(e).length===0;
  };

  const css=`
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&family=Space+Grotesk:wght@500;700;800&display=swap');
    *{box-sizing:border-box;margin:0;padding:0;}
    body{font-family:'Inter',sans-serif;background:${T.fog};color:${T.ink};}
    button,input,select,textarea{font-family:'Inter',sans-serif;}
    ::-webkit-scrollbar{width:4px;}::-webkit-scrollbar-track{background:${T.fog};}::-webkit-scrollbar-thumb{background:${T.frost};border-radius:99px;}
    @keyframes fadeUp{from{opacity:0;transform:translateY(14px)}to{opacity:1;transform:translateY(0)}}
    @keyframes pulse{0%,100%{transform:scale(1)}50%{transform:scale(1.03)}}
    @keyframes spin{to{transform:rotate(360deg)}}
    .fu{animation:fadeUp .38s ease both;}.ch{transition:transform .18s,box-shadow .18s;}.ch:hover{transform:translateY(-2px);box-shadow:0 8px 26px rgba(10,22,40,.1);}
    input:focus,select:focus,textarea:focus{border-color:${T.sky}!important;box-shadow:0 0 0 3px ${T.sky}22;}
  `;

  const NavBar=({title,step,total,onBack})=>(
    <div style={{background:T.white,borderBottom:`1px solid ${T.border}`,padding:"11px 20px",position:"sticky",top:0,zIndex:20}}>
      <div style={{maxWidth:680,margin:"0 auto",display:"flex",alignItems:"center",justifyContent:"space-between"}}>
        {onBack?<button onClick={onBack} style={{background:"none",border:"none",color:T.mid,fontSize:12,cursor:"pointer",padding:"4px 8px",borderRadius:8}}>← Voltar</button>:<div style={{width:60}}/>}
        <div style={{textAlign:"center"}}><div style={{fontSize:12,fontWeight:700,color:T.ink}}>{title}</div>{total&&<div style={{fontSize:10,color:T.mid}}>Etapa {step} de {total}</div>}</div>
        <div style={{width:60,textAlign:"right",fontSize:10,color:T.mid}}>{step&&total&&`${Math.round((step/total)*100)}%`}</div>
      </div>
      {step&&total&&<div style={{maxWidth:680,margin:"5px auto 0"}}><div style={{height:3,background:T.border,borderRadius:99}}><div style={{height:"100%",borderRadius:99,background:T.blue,width:`${Math.round((step/total)*100)}%`,transition:"width .4s ease"}}/></div></div>}
    </div>
  );

  // ── WELCOME ────────────────────────────────────────────────────────────────
  if(screen==="welcome") return(<><style>{css}</style>
    <div style={{minHeight:"100vh",background:T.fog}}><div ref={topRef}/>
      <div style={{background:`linear-gradient(140deg,${T.navy2} 0%,${T.ink} 55%,${T.slate} 100%)`,padding:"56px 24px 48px",textAlign:"center",position:"relative",overflow:"hidden"}}>
        {[{s:300,x:"-70px",y:"-55px",c:T.sky},{s:180,x:"66%",y:"-35px",c:T.purple},{s:150,x:"24%",y:140,c:T.teal}].map((b,i)=><div key={i} style={{position:"absolute",width:b.s,height:b.s,borderRadius:"50%",background:b.c+"15",left:b.x,top:b.y,pointerEvents:"none"}}/>)}
        <div className="fu" style={{position:"relative",maxWidth:600,margin:"0 auto"}}>
          <div style={{fontSize:50,marginBottom:12}}>🧬</div>
          <h1 style={{fontFamily:"'Space Grotesk',sans-serif",fontSize:"clamp(21px,5vw,34px)",fontWeight:800,color:T.white,lineHeight:1.2,marginBottom:12}}>
            Bateria de Aptidões para<br/><span style={{color:T.amber}}>Inteligência Artificial</span>
          </h1>
          <p style={{color:T.frost,fontSize:13,lineHeight:1.7,marginBottom:26,maxWidth:500,margin:"0 auto 26px"}}>
            7 testes científicos — Holland, Gardner, Big Five, Kolb, Csikszentmihalyi, Schein e CHA — para mapear suas aptidões e gerar automaticamente um <b style={{color:T.amber}}>PDI Excel personalizado</b> com seu nome, no padrão visual PDI v4.
          </p>
          <div style={{display:"flex",flexWrap:"wrap",gap:8,justifyContent:"center",marginBottom:28}}>
            {["📋 Perfil completo","📤 Currículo lido por IA","🧠 7 testes científicos","📊 Radar de aptidões","📥 PDI_[SeuNome]_v4.xlsx"].map(f=><div key={f} style={{background:"rgba(255,255,255,.12)",borderRadius:99,padding:"5px 13px",fontSize:11,fontWeight:600,color:T.frost}}>{f}</div>)}
          </div>
          <button onClick={()=>{setScreen("form");st();}} style={{background:`linear-gradient(135deg,${T.gold},${T.amber})`,color:T.navy,border:"none",borderRadius:14,padding:"14px 34px",fontSize:14,fontWeight:800,cursor:"pointer",boxShadow:`0 8px 26px ${T.gold}55`,animation:"pulse 2.5s infinite"}}>Começar Avaliação →</button>
          <p style={{color:T.frost+"88",fontSize:10,marginTop:12}}>~25 minutos · Exportado como PDI_[SeuNome]_v4.xlsx com 5 abas no padrão PDI v4</p>
        </div>
      </div>
      <div style={{maxWidth:680,margin:"24px auto",padding:"0 20px"}}>
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fit,minmax(155px,1fr))",gap:10}}>
          {[{i:"📋",t:"1. Preencha o perfil",d:"Cargo, objetivos, propósito e upload do currículo"},{i:"🧠",t:"2. Faça os 7 testes",d:"Bateria científica de aptidões para IA (~20 min)"},{i:"📊",t:"3. Veja seu mapa",d:"Radar de dimensões e ranking de áreas de IA"},{i:"📥",t:"4. Exporte o PDI",d:"Planilha com seu nome, 5 abas, padrão visual PDI v4"}].map((s,i)=>(
            <div key={i} className="ch" style={{background:T.white,borderRadius:13,padding:"16px",border:`1px solid ${T.border}`,animation:`fadeUp .4s ease ${i*.07}s both`}}>
              <div style={{fontSize:24,marginBottom:7}}>{s.i}</div>
              <div style={{fontWeight:700,fontSize:12,color:T.ink,marginBottom:3}}>{s.t}</div>
              <div style={{fontSize:11,color:T.mid,lineHeight:1.5}}>{s.d}</div>
            </div>))}
        </div>
        <div style={{height:30}}/>
      </div>
    </div>
  </>);

  // ── FORM ────────────────────────────────────────────────────────────────────
  if(screen==="form") return(<><style>{css}</style>
    <div style={{minHeight:"100vh",background:T.fog}}><div ref={topRef}/>
      <NavBar title="Perfil & Diagnóstico" step={1} total={3} onBack={()=>setScreen("welcome")}/>
      <div style={{maxWidth:640,margin:"0 auto",padding:"26px 20px"}}>
        <div className="fu" style={{marginBottom:20}}>
          <h2 style={{fontFamily:"'Space Grotesk',sans-serif",fontSize:20,fontWeight:800,color:T.ink,marginBottom:5}}>Vamos conhecer seu perfil</h2>
          <p style={{fontSize:12,color:T.mid,lineHeight:1.6}}>Estas informações personalizam o PDI exportado com o <b>seu nome no arquivo</b>. Campos obrigatórios marcados com *.</p>
        </div>
        {FORM_FIELDS.map((field,i)=>(
          <div key={field.id} className="fu" style={{marginBottom:14,animation:`fadeUp .32s ease ${i*.04}s both`}}>
            <label style={{fontSize:12,fontWeight:700,color:T.gray,display:"block",marginBottom:5}}>
              {field.label}{field.required&&<span style={{color:T.red}}> *</span>}
            </label>
            {field.type==="textarea"?
              <textarea rows={3} placeholder={field.placeholder} value={profile[field.id]||""} onChange={e=>setProfile(p=>({...p,[field.id]:e.target.value}))} style={{width:"100%",padding:"9px 13px",borderRadius:10,border:`1.5px solid ${formErr[field.id]?T.red:T.border}`,fontSize:12,color:T.ink,background:T.input,resize:"vertical",lineHeight:1.5}}/>:
              field.type==="select"?
              <select value={profile[field.id]||""} onChange={e=>setProfile(p=>({...p,[field.id]:e.target.value}))} style={{width:"100%",padding:"9px 13px",borderRadius:10,border:`1.5px solid ${T.border}`,fontSize:12,color:T.ink,background:T.input}}>
                <option value="">Selecione...</option>{field.options.map(o=><option key={o} value={o}>{o}</option>)}
              </select>:
              <input type="text" placeholder={field.placeholder} value={profile[field.id]||""} onChange={e=>setProfile(p=>({...p,[field.id]:e.target.value}))} style={{width:"100%",padding:"9px 13px",borderRadius:10,border:`1.5px solid ${formErr[field.id]?T.red:T.border}`,fontSize:12,color:T.ink,background:T.input}}/>
            }
            {formErr[field.id]&&<div style={{fontSize:10,color:T.red,marginTop:3}}>{formErr[field.id]}</div>}
          </div>
        ))}
        <button onClick={()=>{if(validateForm()){setScreen("upload");st();}}} style={{width:"100%",padding:"13px",marginTop:6,background:`linear-gradient(135deg,${T.blue},${T.navy})`,color:T.white,border:"none",borderRadius:12,fontSize:13,fontWeight:800,cursor:"pointer",boxShadow:`0 6px 18px ${T.blue}44`}}>Continuar → Upload do Currículo</button>
        <div style={{height:40}}/>
      </div>
    </div>
  </>);

  // ── UPLOAD ──────────────────────────────────────────────────────────────────
  if(screen==="upload") return(<><style>{css}</style>
    <div style={{minHeight:"100vh",background:T.fog}}><div ref={topRef}/>
      <NavBar title="Upload do Currículo" step={2} total={3} onBack={()=>setScreen("form")}/>
      <div style={{maxWidth:640,margin:"0 auto",padding:"26px 20px"}}>
        <div className="fu" style={{marginBottom:20}}>
          <h2 style={{fontFamily:"'Space Grotesk',sans-serif",fontSize:20,fontWeight:800,color:T.ink,marginBottom:5}}>Envie seu currículo <span style={{fontSize:13,fontWeight:500,color:T.mid}}>(opcional)</span></h2>
          <p style={{fontSize:12,color:T.mid,lineHeight:1.6}}>A IA lê seu currículo e preenche automaticamente campos do perfil e sugere ajustes nos níveis de competência (Aba 2 do PDI).</p>
        </div>
        <div onClick={()=>fileRef.current?.click()} style={{border:`2px dashed ${aiLoad?T.gold:cvText?T.green:T.border}`,borderRadius:16,padding:"34px 22px",textAlign:"center",cursor:"pointer",background:cvText?T.ltgreen:aiLoad?T.marco:T.white,transition:"all .2s ease",marginBottom:18}}>
          <input ref={fileRef} type="file" accept=".txt,.pdf,.doc,.docx" style={{display:"none"}} onChange={e=>handleCV(e.target.files?.[0])}/>
          {aiLoad?(<><div style={{fontSize:30,marginBottom:7,animation:"spin 1s linear infinite",display:"inline-block"}}>⏳</div><div style={{fontWeight:700,color:T.gold,fontSize:12}}>IA analisando seu currículo...</div><div style={{fontSize:11,color:T.mid,marginTop:3}}>Extraindo competências e preenchendo o perfil</div></>):
           cvText?(<><div style={{fontSize:30,marginBottom:7}}>✅</div><div style={{fontWeight:700,color:T.green,fontSize:12}}>Currículo analisado com sucesso!</div><div style={{fontSize:11,color:T.mid,marginTop:3,lineHeight:1.5}}>{aiAnal}</div><div style={{fontSize:10,color:T.mid,marginTop:7,cursor:"pointer",textDecoration:"underline"}} onClick={e=>{e.stopPropagation();setCvText("");setAiAnal("");}}>Remover e enviar outro arquivo</div></>):
           (<><div style={{fontSize:34,marginBottom:9}}>📄</div><div style={{fontWeight:700,color:T.ink,fontSize:12,marginBottom:3}}>Clique para fazer upload do currículo</div><div style={{fontSize:11,color:T.mid}}>Formatos aceitos: .txt, .pdf, .doc, .docx</div><div style={{fontSize:10,color:T.mid,marginTop:5}}>O conteúdo é processado localmente e enviado à IA apenas para análise</div></>)}
        </div>
        {aiAnal&&<div style={{background:T.ltgreen,border:`1px solid ${T.green}44`,borderRadius:11,padding:"11px 15px",marginBottom:14,fontSize:11,color:T.green,lineHeight:1.6}}><strong>📊 Análise da IA:</strong> {aiAnal}</div>}
        <div style={{background:T.white,borderRadius:11,padding:"13px 15px",border:`1px solid ${T.border}`,marginBottom:18,fontSize:11,color:T.mid,lineHeight:1.6}}><strong style={{color:T.ink}}>🔒 Privacidade:</strong> Seu currículo é lido apenas para extração de informações de carreira e não é armazenado permanentemente.</div>
        <button onClick={()=>{setScreen("tests");st();}} style={{width:"100%",padding:"13px",background:`linear-gradient(135deg,${T.teal},#00695C)`,color:T.white,border:"none",borderRadius:12,fontSize:13,fontWeight:800,cursor:"pointer",boxShadow:`0 6px 18px ${T.teal}44`}}>{cvText?"Continuar para os Testes →":"Pular e Ir para os Testes →"}</button>
        <div style={{height:40}}/>
      </div>
    </div>
  </>);

  // ── TESTS HUB ───────────────────────────────────────────────────────────────
  if(screen==="tests"&&!activeTest) return(<><style>{css}</style>
    <div style={{minHeight:"100vh",background:T.fog}}><div ref={topRef}/>
      <NavBar title="Bateria de Testes" step={3} total={3} onBack={()=>setScreen("upload")}/>
      <div style={{maxWidth:680,margin:"0 auto",padding:"22px 20px"}}>
        <div className="fu" style={{marginBottom:18}}>
          <h2 style={{fontFamily:"'Space Grotesk',sans-serif",fontSize:17,fontWeight:800,color:T.ink,marginBottom:4}}>Olá, {profile.nome?.split(" ")[0]||"visitante"}! 👋</h2>
          <p style={{fontSize:12,color:T.mid}}>{completed.length===0?"Realize os 7 testes abaixo para mapear suas aptidões.":completed.length<TESTS.length?`${completed.length} de ${TESTS.length} testes concluídos — continue!`:"Bateria completa! Veja seus resultados e exporte o PDI."}</p>
          {completed.length>0&&<div style={{background:T.white,borderRadius:11,padding:"11px 15px",border:`1px solid ${T.border}`,marginTop:10}}><div style={{display:"flex",justifyContent:"space-between",fontSize:10,color:T.mid,marginBottom:5}}><span>Progresso</span><span style={{color:T.blue,fontWeight:700}}>{completed.length}/{TESTS.length}</span></div><div style={{height:5,background:T.border,borderRadius:99}}><div style={{height:"100%",borderRadius:99,background:T.blue,width:`${prog}%`,transition:"width .5s ease"}}/></div></div>}
        </div>
        {completed.length===TESTS.length&&<button onClick={()=>setScreen("results")} style={{width:"100%",padding:"13px",marginBottom:14,background:`linear-gradient(135deg,${T.gold},${T.amber})`,color:T.navy,border:"none",borderRadius:12,fontSize:13,fontWeight:800,cursor:"pointer",boxShadow:`0 6px 18px ${T.gold}55`,animation:"pulse 2s infinite"}}>Ver Resultados e Exportar PDI →</button>}
        {TESTS.map((test,i)=>{
          const done=completed.includes(test.id);
          return(<div key={test.id} className="ch" style={{background:T.white,borderRadius:13,marginBottom:9,border:`1.5px solid ${done?test.color+"55":T.border}`,padding:"15px 17px",boxShadow:done?`0 3px 14px ${test.color}18`:"none",animation:`fadeUp .32s ease ${i*.05}s both`}}>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",gap:10}}>
              <div style={{flex:1}}>
                <div style={{display:"flex",alignItems:"center",gap:8,marginBottom:4}}>
                  <span style={{width:33,height:33,borderRadius:8,background:test.color+"1A",display:"flex",alignItems:"center",justifyContent:"center",fontSize:15,flexShrink:0}}>{test.icon}</span>
                  <div><div style={{fontWeight:700,fontSize:12,color:T.ink}}>{test.name}</div><div style={{fontSize:9,color:T.mid}}>{test.sub}</div></div>
                </div>
                <div style={{display:"flex",gap:9,paddingLeft:41}}><span style={{fontSize:10,color:T.mid}}>⏱ {test.dur}</span><span style={{fontSize:10,color:T.mid}}>· {test.qs.length} questões</span>{done&&<span style={{fontSize:10,color:test.color,fontWeight:700}}>· ✓ Concluído</span>}</div>
              </div>
              <button onClick={()=>{setActTest(test);setCurrentQ(0);setCurAns(null);st();}} style={{flexShrink:0,background:done?test.color+"1A":`linear-gradient(135deg,${test.color},${test.color}cc)`,color:done?test.color:T.white,border:done?`1.5px solid ${test.color}33`:"none",borderRadius:9,padding:"7px 13px",fontSize:10,fontWeight:700,cursor:"pointer"}}>{done?"Refazer":"Iniciar"}</button>
            </div>
          </div>);
        })}
        <div style={{marginTop:14,padding:"11px 14px",background:T.white,borderRadius:10,border:`1px solid ${T.border}`,fontSize:10,color:T.mid,lineHeight:1.6}}>
          <strong style={{color:T.ink}}>📚 Base científica:</strong> Holland (1959) · Gardner (1983) · Costa & McCrae (1992) · Kolb (1984) · Csikszentmihalyi (1990) · Schein (1978) · Riding & Cheema (1991). Resultados são orientações de desenvolvimento, não substituem avaliação clínica.
        </div>
        <div style={{height:40}}/>
      </div>
    </div>
  </>);

  // ── ACTIVE TEST ─────────────────────────────────────────────────────────────
  if(screen==="tests"&&activeTest){
    const q=activeTest.qs[currentQ];
    return(<><style>{css}</style>
      <div style={{minHeight:"100vh",background:T.fog}}><div ref={topRef}/>
        <div style={{background:T.white,borderBottom:`1px solid ${T.border}`,padding:"10px 18px",position:"sticky",top:0,zIndex:10}}>
          <div style={{maxWidth:560,margin:"0 auto"}}>
            <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",marginBottom:7}}>
              <button onClick={()=>{setActTest(null);setCurAns(null);setCurrentQ(0);}} style={{background:"none",border:"none",color:T.mid,fontSize:11,cursor:"pointer"}}>← Sair</button>
              <span style={{fontSize:10,fontWeight:700,color:activeTest.color}}>{activeTest.icon} {activeTest.name}</span>
              <span style={{fontSize:10,color:T.mid}}>{currentQ+1}/{activeTest.qs.length}</span>
            </div>
            <div style={{height:4,background:T.border,borderRadius:99}}><div style={{height:"100%",borderRadius:99,background:activeTest.color,width:`${(currentQ/activeTest.qs.length)*100}%`,transition:"width .35s ease"}}/></div>
          </div>
        </div>
        <div style={{maxWidth:560,margin:"0 auto",padding:"24px 18px"}}>
          <div style={{background:T.white,borderRadius:18,border:`1px solid ${T.border}`,padding:"24px 20px",boxShadow:"0 4px 18px rgba(10,22,40,.06)",opacity:fading?0:1,transition:"opacity .2s ease"}}>
            <div style={{display:"inline-flex",alignItems:"center",gap:4,background:activeTest.color+"18",borderRadius:99,padding:"3px 10px",fontSize:9,fontWeight:700,color:activeTest.color,marginBottom:15}}>{activeTest.icon} Questão {currentQ+1}</div>
            <p style={{fontSize:"clamp(13px,3vw,16px)",fontWeight:600,color:T.ink,lineHeight:1.6,marginBottom:24}}>"{q.q}"</p>
            <div style={{display:"flex",justifyContent:"space-between",fontSize:9,color:T.mid,marginBottom:8}}><span>Discordo totalmente</span><span>Concordo totalmente</span></div>
            <div style={{display:"flex",gap:8,justifyContent:"center",marginBottom:12}}>
              {[1,2,3,4,5].map(v=>(
                <button key={v} onClick={()=>setCurAns(v)} style={{width:41,height:41,borderRadius:"50%",border:"2px solid",borderColor:curAns===v?activeTest.color:T.border,background:curAns===v?activeTest.color:T.white,color:curAns===v?T.white:T.mid,fontWeight:700,fontSize:13,cursor:"pointer",transition:"all .15s ease",transform:curAns===v?"scale(1.1)":"scale(1)",boxShadow:curAns===v?`0 4px 12px ${activeTest.color}55`:"none"}}>{v}</button>
              ))}
            </div>
            <div style={{display:"flex",justifyContent:"space-between",fontSize:9,color:T.mid,marginBottom:20}}><span>Não me descreve</span><span>Neutro</span><span>Me descreve bem</span></div>
            <button onClick={handleNext} disabled={curAns===null} style={{width:"100%",padding:"12px",background:curAns!==null?`linear-gradient(135deg,${activeTest.color},${activeTest.color}bb)`:T.border,color:curAns!==null?T.white:T.mid,border:"none",borderRadius:11,fontSize:13,fontWeight:700,cursor:curAns!==null?"pointer":"default",transition:"all .18s ease",boxShadow:curAns!==null?`0 5px 15px ${activeTest.color}44`:"none"}}>{currentQ===activeTest.qs.length-1?"✓ Concluir Teste":"Próxima →"}</button>
          </div>
          <div style={{marginTop:13,padding:"8px 13px",background:T.white+"bb",borderRadius:9,border:`1px solid ${T.border}`,fontSize:9,color:T.mid,textAlign:"center"}}>{activeTest.sub}</div>
        </div>
      </div>
    </>);
  }

  // ── RESULTS ─────────────────────────────────────────────────────────────────
  if(screen==="results"){
    const primary=ranked[0];
    const pScore=Object.entries(primary.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0);
    const matchPct=Math.round((pScore/totalMax)*100);
    const sortedD=Object.entries(scores).sort(([,a],[,b])=>b-a);
    const topL=DIMS[sortedD[0]?.[0]]?.label||"";
    const secL=DIMS[sortedD[1]?.[0]]?.label||"";
    const exStates={
      idle:{label:`📥 Exportar PDI_${(profile.nome||"Usuario").replace(/\s+/g,"_")}_v4.xlsx`,bg:`linear-gradient(135deg,${T.green},#1B5E20)`,c:T.white},
      exporting:{label:"⏳ Gerando arquivo personalizado...",bg:T.border,c:T.mid},
      done:{label:`✅ Download iniciado! ${exName}`,bg:`linear-gradient(135deg,${T.green},#1B5E20)`,c:T.white},
      error:{label:"❌ Erro — tente novamente",bg:T.red,c:T.white},
    };
    const est=exStates[exStatus];

    // Radar component (inline)
    const RadarChart=({size=190})=>{
      const dims=Object.keys(DIMS),n=dims.length,cx=size/2,cy=size/2,r=size*0.37;
      const mx=Math.max(...Object.values(scores),1);
      const pts=dims.map((_,i)=>{const a=(i*2*Math.PI)/n-Math.PI/2;return{x:cx+r*Math.cos(a),y:cy+r*Math.sin(a)};});
      const sp=dims.map((d,i)=>{const rt=Math.min((scores[d]||0)/(mx*1.1),1),a=(i*2*Math.PI)/n-Math.PI/2;return{x:cx+r*rt*Math.cos(a),y:cy+r*rt*Math.sin(a)};});
      return(<svg width={size} height={size} viewBox={`0 0 ${size} ${size}`}>
        {[.25,.5,.75,1].map(l=><polygon key={l} points={pts.map((_,i)=>{const a=(i*2*Math.PI)/n-Math.PI/2;return`${cx+r*l*Math.cos(a)},${cy+r*l*Math.sin(a)}`;}).join(" ")} fill="none" stroke={T.border} strokeWidth=".8"/>)}
        {pts.map((p,i)=><line key={i} x1={cx} y1={cy} x2={p.x} y2={p.y} stroke={T.border} strokeWidth=".8"/>)}
        <polygon points={sp.map(p=>`${p.x},${p.y}`).join(" ")} fill={T.sky+"44"} stroke={T.sky} strokeWidth="2"/>
        {sp.map((p,i)=><circle key={i} cx={p.x} cy={p.y} r="4" fill={DIMS[dims[i]].color} stroke={T.white} strokeWidth="1.5"/>)}
        {pts.map((p,i)=>{const a=(i*2*Math.PI)/n-Math.PI/2;return<text key={i} x={cx+(r+18)*Math.cos(a)} y={cy+(r+18)*Math.sin(a)} textAnchor="middle" dominantBaseline="middle" fontSize="12">{DIMS[dims[i]].icon}</text>;})}
      </svg>);
    };

    return(<><style>{css}</style>
      <div style={{minHeight:"100vh",background:T.fog}}><div ref={topRef}/>
        <div style={{background:`linear-gradient(140deg,${T.navy2},${T.ink})`,padding:"36px 22px 48px",textAlign:"center",position:"relative",overflow:"hidden"}}>
          {[T.sky,T.purple,T.teal].map((c,i)=><div key={i} style={{position:"absolute",width:[240,170,140][i],height:[240,170,140][i],borderRadius:"50%",background:c+"15",left:["-40px","60%","24%"][i],top:["-22px","-32px","95px"][i],pointerEvents:"none"}}/>)}
          <div className="fu" style={{position:"relative"}}>
            <div style={{fontSize:34,marginBottom:7}}>{primary.icon}</div>
            <div style={{display:"inline-block",background:primary.color+"2A",border:`1px solid ${primary.color}44`,borderRadius:99,padding:"3px 12px",fontSize:9,fontWeight:700,color:primary.color,marginBottom:8,textTransform:"uppercase",letterSpacing:1}}>Área de maior aptidão — {matchPct}% de compatibilidade</div>
            <h1 style={{fontFamily:"'Space Grotesk',sans-serif",fontSize:"clamp(16px,4vw,25px)",fontWeight:800,color:T.white,marginBottom:6}}>{profile.nome?.split(" ")[0]||"Seu"} perfil: {primary.title}</h1>
            <p style={{color:T.frost,fontSize:11,maxWidth:420,margin:"0 auto 10px",lineHeight:1.6}}>{primary.desc}</p>
            {hasB&&<div style={{display:"inline-block",background:T.pink+"22",border:`1px solid ${T.pink}44`,borderRadius:99,padding:"3px 13px",fontSize:10,fontWeight:700,color:T.pink}}>🎨 Trilha B ativada — IA Criativa para Mídias Sociais</div>}
          </div>
        </div>
        <div style={{maxWidth:700,margin:"0 auto",padding:"20px 18px"}}>
          {/* Export CTA */}
          <div style={{background:T.white,borderRadius:15,border:`2px solid ${T.green}44`,padding:"17px 19px",marginBottom:16,boxShadow:`0 5px 22px ${T.green}18`}}>
            <div style={{fontSize:12,fontWeight:800,color:T.ink,marginBottom:3}}>📥 Exportar PDI Completo Personalizado para {profile.nome||"você"}</div>
            <p style={{fontSize:11,color:T.mid,lineHeight:1.6,marginBottom:12}}>
              Gera <code style={{background:T.fog,padding:"1px 5px",borderRadius:4,fontSize:10}}>PDI_{(profile.nome||"Usuario").replace(/\s+/g,"_")}_v4.xlsx</code> com <strong>5 abas completas</strong> no padrão visual PDI v4 (cores, fontes, bordas idênticas): Dashboard, Gaps (24 competências), Cronograma 5W2H (Trilha A{hasB?"+B":""}), Portfólio ({hasB?"16":"12"} projetos) e Diagnóstico de Aptidões — tudo personalizado com seus dados.
              {!hasB&&<span style={{color:T.mid}}> <em>Trilha B não incluída — score CRI {scores.CRI||0} pts &lt; 12 pts.</em></span>}
            </p>
            <button onClick={handleExport} disabled={exStatus==="exporting"} style={{width:"100%",padding:"13px 18px",background:est.bg,color:est.c,border:"none",borderRadius:11,fontSize:13,fontWeight:800,cursor:exStatus==="exporting"?"default":"pointer",transition:"all .2s ease",boxShadow:exStatus==="idle"?`0 6px 20px ${T.green}44`:"none"}}>{est.label}</button>
            {exStatus==="done"&&<div style={{marginTop:9,padding:"10px 13px",background:T.ltgreen,border:`1px solid ${T.green}33`,borderRadius:9,fontSize:10,color:T.green,lineHeight:1.6}}>✅ Arquivo com 5 abas gerado no padrão visual PDI v4. Abra direto no Excel ou Google Sheets.{hasB?" Trilha B incluída (score CRI ≥ 12 pts).":" Trilha B não incluída (score CRI < 12 pts)."}</div>}
          </div>
          {/* Radar */}
          <div style={{display:"grid",gridTemplateColumns:"auto 1fr",gap:16,alignItems:"center",background:T.white,borderRadius:15,border:`1px solid ${T.border}`,padding:"19px",marginBottom:14,boxShadow:"0 4px 18px rgba(10,22,40,.05)"}}>
            <RadarChart/>
            <div>
              <div style={{fontSize:10,fontWeight:700,color:T.mid,textTransform:"uppercase",letterSpacing:1,marginBottom:10}}>6 Dimensões de Aptidão</div>
              {Object.entries(DIMS).map(([id,dim])=>{
                const v=scores[id]||0,pct=Math.round((v/maxScore)*100);
                return(<div key={id} style={{marginBottom:7}}>
                  <div style={{display:"flex",justifyContent:"space-between",fontSize:10,color:T.mid,marginBottom:2}}><span>{dim.icon} {dim.label}</span><span style={{fontWeight:700,color:dim.color}}>{pct}%</span></div>
                  <div style={{height:5,background:T.border,borderRadius:99}}><div style={{height:"100%",borderRadius:99,background:`linear-gradient(90deg,${dim.color}88,${dim.color})`,width:`${pct}%`,transition:"width .8s ease"}}/></div>
                </div>);
              })}
            </div>
          </div>
          {/* Rankings */}
          <div style={{marginBottom:14}}>
            <div style={{fontSize:10,fontWeight:700,color:T.mid,textTransform:"uppercase",letterSpacing:1,marginBottom:10}}>Compatibilidade com áreas de IA</div>
            {ranked.map((area,i)=>{
              const sc2=Object.entries(area.dims).reduce((acc,[d,w])=>acc+(scores[d]||0)*w,0),pct=Math.round((sc2/totalMax)*100),isPrimary=i===0;
              return(<div key={area.id} className="ch" style={{background:T.white,borderRadius:12,border:`1.5px solid ${isPrimary?area.color:T.border}`,padding:"12px 14px",marginBottom:7,boxShadow:isPrimary?`0 4px 15px ${area.color}18`:"none",animation:`fadeUp .32s ease ${i*.05}s both`}}>
                <div style={{display:"flex",alignItems:"center",gap:9,marginBottom:isPrimary?9:0}}>
                  <div style={{width:35,height:35,borderRadius:9,background:area.color+"1A",display:"flex",alignItems:"center",justifyContent:"center",fontSize:16,flexShrink:0}}>{area.icon}</div>
                  <div style={{flex:1}}>
                    <div style={{display:"flex",alignItems:"center",justifyContent:"space-between",gap:5}}>
                      <span style={{fontWeight:700,fontSize:12,color:T.ink}}>{area.title}</span>
                      <div style={{display:"flex",alignItems:"center",gap:5}}>
                        <span style={{fontSize:9,background:area.trilha==="B"?T.pinklt:T.ltblue,color:area.trilha==="B"?T.pink:T.sky,padding:"1px 6px",borderRadius:99,fontWeight:700}}>Trilha {area.trilha}</span>
                        <span style={{fontWeight:800,fontSize:15,color:area.color}}>{pct}%</span>
                      </div>
                    </div>
                    <div style={{height:4,background:T.border,borderRadius:99,marginTop:4}}><div style={{height:"100%",borderRadius:99,background:`linear-gradient(90deg,${area.color}88,${area.color})`,width:`${pct}%`,transition:"width 1s ease"}}/></div>
                  </div>
                </div>
                {isPrimary&&<div style={{paddingLeft:44}}>
                  <div style={{fontSize:9,color:T.mid,marginBottom:4}}>Cargos:</div>
                  <div style={{display:"flex",flexWrap:"wrap",gap:3,marginBottom:6}}>{area.roles.map(r=><span key={r} style={{fontSize:9,fontWeight:600,background:area.color+"1A",color:area.color,padding:"2px 7px",borderRadius:99,border:`1px solid ${area.color}33`}}>{r}</span>)}</div>
                  <div style={{fontSize:9,color:T.mid,marginBottom:4}}>Ferramentas:</div>
                  <div style={{display:"flex",flexWrap:"wrap",gap:3}}>{area.tools.map(t=><span key={t} style={{fontSize:9,background:T.lgray,color:T.mid,padding:"2px 7px",borderRadius:99}}>{t}</span>)}</div>
                </div>}
              </div>);
            })}
          </div>
          {/* Insights */}
          <div style={{background:T.white,borderRadius:15,border:`1px solid ${T.border}`,padding:"19px",marginBottom:14,boxShadow:"0 4px 18px rgba(10,22,40,.05)"}}>
            <div style={{fontSize:12,fontWeight:800,color:T.ink,marginBottom:12}}>🔍 Análise do Perfil</div>
            {[{icon:"⭐",t:"Dimensão dominante",d:`Maior aptidão em <b>${topL}</b>, com forte presença em <b>${secL}</b>. Perfil raro e valioso no mercado de IA.`},
              {icon:"🎯",t:"Área primária",d:`<b>${primary.title}</b> é onde a combinação das suas dimensões gera maior potencial de performance e flow profissional.`},
              {icon:"🔁",t:"Perfil T-shaped",d:`Top-3: ${ranked.slice(0,3).map(a=>a.title.split(" ")[0]).join(", ")} — perfil T-shaped, o mais buscado em IA em 2025.`},
              ...(hasB?[{icon:"🎨",t:"Trilha B ativada",d:`Score criativo (${scores.CRI} pts ≥ 12) confirma aptidão para <b>IA Criativa para Mídias Sociais</b>. Trilha B incluída no PDI exportado.`}]:[{icon:"ℹ️",t:"Trilha B não gerada",d:`Score criativo (${scores.CRI||0} pts) abaixo de 12 pts. PDI gerado apenas com Trilha A. Refaça o teste de Flow para recalibrar.`}]),
              {icon:"🚀",t:"Próximos passos",d:`Priorize projetos práticos em <b>${primary.title}</b> nos próximos 6 meses. Ferramentas: <b>${primary.tools.slice(0,3).join(", ")}</b>.`},
            ].map((ins,i,arr)=>(
              <div key={i} style={{display:"flex",gap:9,marginBottom:12,paddingBottom:12,borderBottom:i<arr.length-1?`1px solid ${T.border}`:"none"}}>
                <span style={{fontSize:17,flexShrink:0}}>{ins.icon}</span>
                <div><div style={{fontWeight:700,fontSize:11,color:T.ink,marginBottom:2}}>{ins.t}</div><div style={{fontSize:10,color:T.mid,lineHeight:1.6}} dangerouslySetInnerHTML={{__html:ins.d}}/></div>
              </div>
            ))}
          </div>
          {/* Refs */}
          <div style={{background:T.navy,borderRadius:12,padding:"15px 17px",marginBottom:14}}>
            <div style={{fontSize:10,fontWeight:700,color:T.frost,marginBottom:8}}>📚 Referências Científicas</div>
            {["Holland, J.L. (1959). A theory of vocational choice. Journal of Counseling Psychology.","Gardner, H. (1983). Frames of Mind: The Theory of Multiple Intelligences. Basic Books.","Costa, P.T. & McCrae, R.R. (1992). NEO Personality Inventory-Revised. PAR.","Kolb, D.A. (1984). Experiential Learning. Prentice-Hall.","Csikszentmihalyi, M. (1990). Flow: The Psychology of Optimal Experience. Harper & Row.","Schein, E.H. (1978). Career Dynamics: Matching Individual and Organizational Needs. A-W.","Riding, R. & Cheema, I. (1991). Cognitive styles — an overview. Educational Psychology."].map((ref,i)=><div key={i} style={{fontSize:8.5,color:T.sky,lineHeight:1.5,marginBottom:3,paddingLeft:7,borderLeft:`2px solid ${T.sky}33`}}>{ref}</div>)}
          </div>
          <div style={{display:"flex",gap:9,flexWrap:"wrap",marginBottom:8}}>
            <button onClick={()=>{setScreen("tests");setCompleted([]);setAnswers({});setScores({SIS:0,CRI:0,DAD:0,HUM:0,EST:0,SEC:0});}} style={{flex:1,minWidth:120,padding:"11px",background:T.white,color:T.ink,border:`1.5px solid ${T.border}`,borderRadius:10,fontSize:11,fontWeight:700,cursor:"pointer"}}>↺ Refazer Testes</button>
            <button onClick={()=>setScreen("form")} style={{flex:1,minWidth:120,padding:"11px",background:T.navy,color:T.white,border:"none",borderRadius:10,fontSize:11,fontWeight:700,cursor:"pointer"}}>✏️ Editar Perfil</button>
          </div>
          <div style={{height:44}}/>
        </div>
      </div>
    </>);
  }
  return null;
}
