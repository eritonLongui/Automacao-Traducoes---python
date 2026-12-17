# TASK_STATE.md — Migração para Decisions API (`gemini-decision-2`) e Ajustes de Fluxo

> **Regra de trabalho:** Implementar **uma etapa por vez**, validar e marcar como `[x]` neste arquivo antes de avançar para a próxima.

---

## 1. Contexto Técnico e Decisões Acordadas

1. **Decisions API (`gemini-decision-2`)**:
   - `gemini-decision-2` não é um modelo generativo de texto/JSON (`generate_content`); ele usa `client.decisions.create(model="gemini-decision-2", input=..., questions=...)` na versão `v1beta` (`http_options={"api_version": "v1beta"}`), com **Zero Output Tokens** (~120–170 ms) retornando respostas tipadas (`noul`, `choice`, `score`) e `confidence`.
   - O `google-genai` atualmente instalado no ambiente ainda não possui `client.decisions`; será atualizado e registrado em `requirements.txt`.
2. **Sem pasta `concluidos/` neste momento**:
   - Não mover `PR` e `CNN` para `concluidos/` por enquanto, para evitar confusão com os próximos fluxos.
   - Apenas sinalizar quais documentos possuem divergência (mantendo o sufixo ` _revisar.docx` e/ou marca-texto amarelo quando aplicável).
3. **Economia de chamadas na Conferência de Dados**:
   - `gemini-decision-2` faz a triagem rápida (`noul` por parágrafo) indicando **se** e **em quais parágrafos** há divergência entre o PDF original e o `.docx`.
   - Para documentos que passam pela formatação (`CN`/`CC`/`CO`/outros), se houver parágrafo(s) sinalizado(s) pelo `gemini-decision-2`, **embutir no próprio prompt da chamada de formatação** a instrução para retornar também o trecho literal divergente (evitando uma chamada extra separada).
4. **Ordem de Fallback e Limite de Ciclos**:
   - Ordem de fallback para modelos generativos/pensamento:
     `gemini-3.5-flash-lite` > `gemini-4-hydrogen` > `gemini-3.1-flash-lite`
   - Em `_analisar_rodada()`, usar `max_tentativas_por_modelo=1` dentro de `chamar_gemini_com_retry()` para pular imediatamente para o próximo modelo em caso de `503 UNAVAILABLE`.
   - Limite de ciclos para `REFAZER_PONTUAL` mantido em **2** (`MAX_CICLOS_REVISAO = 2`).

---

## 2. Etapas de Implementação (Checklist Incremental)

### Etapa 1 — Atualização do `google-genai`, `requirements.txt` e Teste do `gemini-decision-2`
- **Status:** `[ ]` Pendente
- **Arquivos:** `requirements.txt` (e `requirements-dev.txt` se aplicável), `formatacao_config.py`
- **O que fazer:**
  - Atualizar `google-genai` via `pip install --upgrade google-genai` e atualizar a versão em `requirements.txt`.
  - Adicionar `GEMINI_DECISION_MODEL = "gemini-decision-2"` em `formatacao_config.py`.
  - Validar com um comando rápido em Python que `client.decisions.create(model="gemini-decision-2", ...)` funciona na API.

### Etapa 2 — Migração de `conferencia_dados_ia.py` para `gemini-decision-2` (Triagem)
- **Status:** `[ ]` Pendente
- **Arquivos:** `conferencia_dados_ia.py`, `formatacao_ia.py`, `formatacao_config.py`
- **O que fazer:**
  - Alterar `conferir_dados_original_vs_traducao()` para usar `client.decisions.create(model="gemini-decision-2", ...)` com perguntas `noul` por parágrafo (`p_{id}`), retornando `aprovado` e a lista de `paragrafos_divergentes` (IDs).
  - Em `formatacao_ia.py`: permitir que `analisar_documento()` receba opcionalmente `paragrafos_divergentes` (e o PDF/contexto quando houver) para embutir no prompt da própria chamada de formatação a extração dos trechos divergentes para marca-texto amarelo, evitando chamada extra.

### Etapa 3 — Migração de `revisar_formatacao_decision()` e Ordem de Fallbacks
- **Status:** `[ ]` Pendente
- **Arquivos:** `formatacao_ia.py`, `formatar_certidoes.py`
- **O que fazer:**
  - Migrar `revisar_formatacao_decision()` para `client.decisions.create(model="gemini-decision-2", ...)` usando `choice` (`APROVAR`, `REFAZER_PONTUAL`, `SINALIZAR_REVISAO`) + `noul` por parágrafo (`p_{id}`).
  - Atualizar a ordem de fallback em `corrigir_pontual_thinking()` e demais chamadas generativas para: `gemini-3.5-flash-lite` > `gemini-4-hydrogen` > `gemini-3.1-flash-lite`.
  - Ajustar `_analisar_rodada()` para `max_tentativas_por_modelo=1`.
  - Em `formatar_certidoes.py`: remover o envio de `PR`/`CNN` aprovados para `concluidos/` (mantendo na pasta da família, apenas sinalizando divergências quando houver) e manter `MAX_CICLOS_REVISAO = 2`.
