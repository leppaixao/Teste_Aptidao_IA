# 🧬 PDI IA — Bateria de Aptidões para Inteligência Artificial

**App de testes científicos para mapear aptidões em IA e gerar automaticamente um PDI Excel personalizado.**

## 🚀 Como rodar

### StackBlitz (zero instalação)
1. Acesse [stackblitz.com](https://stackblitz.com) → **New Project → React**
2. Substitua `src/App.jsx` pelo conteúdo de `App.jsx`
3. No terminal do StackBlitz: `npm install xlsx`
4. O app abre automaticamente

### Local
```bash
npm create vite@latest meu-pdi -- --template react
cd meu-pdi
npm install
npm install xlsx
# Substitua src/App.jsx pelo arquivo App.jsx deste repositório
npm run dev
```
Acesse `http://localhost:5173`

## 📋 O que o app faz

| Etapa | Descrição |
|-------|-----------|
| 📋 Perfil | Coleta nome, cargo, objetivos e propósito |
| 📤 Currículo | IA lê o currículo e preenche o perfil automaticamente |
| 🧠 7 Testes | Bateria científica de aptidões para IA (~20 minutos) |
| 📊 Resultados | Radar de dimensões + ranking de áreas de IA |
| 📥 Exportação | Gera `PDI_[SeuNome]_v4.xlsx` com 5 abas completas |

## 🔬 Frameworks científicos utilizados

- **Holland (1959)** — Teoria RIASEC de interesses vocacionais
- **Gardner (1983)** — Inteligências Múltiplas (Harvard Project Zero)
- **Costa & McCrae (1992)** — Big Five / NEO Personality Inventory
- **Kolb (1984)** — Estilos de Aprendizagem Experiencial
- **Csikszentmihalyi (1990)** — Teoria do Flow
- **Schein (1978)** — Âncoras de Carreira
- **Riding & Cheema (1991)** — Estilos Cognitivos

## 📊 6 Dimensões de Aptidão mapeadas

| Dimensão | Ícone | Áreas de IA relacionadas |
|----------|-------|--------------------------|
| Sistemas & Lógica | ⚙️ | Engenharia de IA, MLOps, Arquitetura |
| Criatividade Visual | 🎨 | IA Generativa, Trilha B Criativa |
| Dados & Análise | 📊 | Data Science, BI com IA |
| Pessoas & Linguagem | 💬 | NLP, IA Conversacional, AI PM |
| Estratégia & Negócio | 🎯 | AI Product Management |
| Segurança & Ética | 🛡️ | Governança, LGPD, AI Safety |

## 📁 Arquivos

- `App.jsx` — Aplicativo React completo (1.200+ linhas)
- `PDI_Luis_Eduardo_v4_dark.xlsx` — Planilha PDI v4 com tema dark futurista (5 abas)

## 📥 PDI Exportado

A planilha gerada pelo app contém **5 abas** no padrão PDI v4:
1. **Dashboard & Resumo** — KPIs, perfil, macro-áreas, governança
2. **Gaps de Competência** — 24 competências com gap automático
3. **Cronograma 5W2H** — 24 meses, Trilha A + Trilha B (condicional)
4. **Portfólio de Projetos** — 12 projetos Trilha A + 4 Trilha B (se CRI ≥ 12)
5. **Diagnóstico de Aptidões** — Resultado completo dos 7 testes

> **Trilha B (IA Criativa para Mídias Sociais)** é ativada automaticamente quando o score de Criatividade (CRI) ≥ 12 pontos.

---
*Desenvolvido por Luís Eduardo Paixão — PDI de 24 meses em IA*
