# TASK_STATE.md — Estado e Roteiro de Implementação

> **Propósito:** Manter o contexto técnico completo, as decisões de arquitetura acordadas e o progresso passo a passo da refatoração do pipeline de traduções.  
> **Regra de trabalho:** Implementar **uma etapa por vez**, validar/testar e marcar como `[x]` neste arquivo antes de avançar para a próxima.

---

## 1. Contexto Técnico e Decisões Acordadas

### 1.1. Modelos Gemini (`google.genai`)
Manter os modelos atualmente configurados no repositório (`formatacao_config.py` e `nomear_certidoes_ocr.py`), usando **Structured Outputs** (`response_mime_type="application/json"` + `response_schema` com Pydantic) em todas as chamadas estruturadas:
- `GEMINI_FLASH_LITE_MODEL = "gemini-3.5-flash-lite"`
- `GEMINI_FLASH_MODEL = "gemini-4-hydrogen"` (usado também como modelo de decisão/pensamento ou conforme fallback/papel definido)
- `GEMINI_3_FLASH_MODEL = "gemini-3.1-flash-lite"`
- `MODELO_FLUXO_2_ARQUIVO_UNICO = "gemini-3.5-flash"` (em `nomear_certidoes_ocr.py`)
- `GEMINI_TEMPERATURE = 0`

### 1.2. Padrões do Repositório (`AGENTS.md`)
- **Automação Word COM (`win32com.client`)**: Sempre usar blocos `try...finally` garantindo `doc.Close(...)` e `word.Quit()` para evitar processos `WINWORD.EXE` órfãos.
- **Arquivos ocultos**: Todo novo `.py` criado deve receber `attrib +h <arquivo.py>` e todo runner para o usuário final deve ter um `.bat` correspondente na raiz (visível), compatibilizado com `setup.bat`.
- **Não-destrutividade**: Não excluir arquivos de `./saida` automaticamente sem confirmação; limpezas automáticas restringem-se a temporários de `./entrada` / `./divididos` após sucesso.

### 1.3. Regras de Negócio Definidas pelo Usuário
1. **Pastas de Originais na Entrada**:
   - Subpastas chamadas `TRADUCAO_ANALISE_processual` e/ou `originais` (comparação case-insensitive) dentro de `./entrada/<Familia>/` devem ser **ignoradas** pelo `solicitar_mauri.py` (não enviar ao Mauri, não excluir).
   - Os PDFs dessas subpastas serão consolidados em um único PDF via `PyMuPDF` (`fitz`), processados pelo fluxo de `nomear_certidoes_ocr.py` (Fluxo 2) e os PDFs individuais resultantes serão movidos para `./divididos/<Familia>/` com o mesmo padrão de nome dos `.docx` para permitir pareamento.
2. **Expansão de `nomear_certidoes_ocr.py` para `PR` e `CNN`**:
   - Além de `CN`, `CC` e `CO`, reconhecer também:
     - **`CNN`**: prefixo `CNN`, nome em MAIÚSCULAS da pessoa pesquisada (e suas variações, se houver no documento).
     - **`PR`** (Procuração): prefixo `PR`, nome em MAIÚSCULAS do requerente ou requerentes — podendo ser um requerente maior, um maior e seu(s) filho(a)(s), ou somente o requerente menor.
3. **Novo script `formatar_cnn.py` (e `.bat`)**:
   - Executado após a nomeação/divisão (antes ou junto da etapa de formatação).
   - Regra: abrir os arquivos `CNN ... .docx` e deixar em **negrito** o nome (e variações, se aplicável) de quem está sendo pesquisado, conforme o nome presente no nome do documento.
4. **Conferência de Dados (Original PDF ↔ Tradução DOCX) + Marca-Texto Amarelo**:
   - Comparar o PDF original com o `.docx` traduzido usando o modelo Decision para detectar divergências de dados (CPF, RG, datas, locais, grafia de nomes próprios, dados perdidos ou inventados).
   - Se um `.docx` não tiver PDF original correspondente (ou vice-versa): registrar aviso em log/relatório, pular a conferência de dados daquele arquivo e seguir normalmente.
   - Se houver divergência de dados: aplicar **marca-texto amarelo** no Word via COM (`rng.HighlightColorIndex = 7`, equivalente a `wdYellow`) nos trechos divergentes.
   - **Crítico**: `resetar_formatacao_range()` e `aplicar_segmentos()` / `aplicar_formatacoes_gerais()` **não devem apagar** `HighlightColorIndex`.
5. **Fluxo Condicional para `PR` e `CNN`**:
   - `PR` e `CNN` **não** passam pela formatação tipográfica padrão (`formatar_certidoes.py` continua pulando `ROLE_STYLES`), mas `CNN` passa pelo `formatar_cnn.py` e ambos (`PR` e `CNN`) passam pela **conferência de dados** no início do fluxo.
   - Se `PR` ou `CNN` passarem na conferência com todas as informações corretas → mover para `./saida/<Familia>/concluidos/` (sem acento) e **não incluir** o PDF original deles no PDF consolidado de originais da saída.
   - Se `PR` ou `CNN` tiverem divergência de dados → aplicar marca-texto amarelo, manter em `./saida/<Familia>/` (com sufixo ` _revisar` se sinalizado) e **incluir** o PDF original no PDF consolidado de originais.
6. **Novo Fluxo de Formatação (`formatacao_ia.py` + `formatar_certidoes.py`)**:
   - **Fim da dupla execução**: remover `rodada 2` e `interseccionar_resultados()`. Fazer apenas **1 execução** com Structured Outputs (`response_schema`).
   - **Ciclo de Revisão Pós-Aplicação (Decision ↔ Thinking)**:
     - Após aplicar as formatações no Word, extrair texto + metadados de estilo do Word COM e enviar ao **Decision**.
     - O Decision decide entre:
       1. `APROVAR`: tudo conforme as regras → salva normalmente em `./saida/<Familia>/`.
       2. `REFAZER_PONTUAL`: aciona modelo de pensamento (**Thinking**) apenas com os parágrafos problemáticos + diagnóstico, aplica somente os ajustes pontuais no Word e volta ao Decision.
       3. `SINALIZAR_REVISAO`: salva o arquivo com sufixo ` _revisar` (ex.: `CN JOAO _revisar.docx`).
     - **Anti-loop**: limite máximo de ciclos (`MAX_CICLOS_REVISAO = 2`) e detecção de repetição de sugestões; ao atingir o limite, força `SINALIZAR_REVISAO`.
7. **Sufixo ` _revisar` em `numerar_traducoes.py`**:
   - `discover_documents()` em `numerar_traducoes.py` deve **ignorar** arquivos `.docx` cujo `stem` termine com ` _revisar` (ou `_revisar`), impedindo registro na planilha e numeração de documentos pendentes de revisão humana.
8. **Estrutura Final de `./saida/<Familia>/`**:
   - Arquivos `.docx` formatados (os com pendência de revisão/divergência com sufixo ` _revisar`).
   - Subpasta `concluidos/` contendo `PR` e `CNN` aprovados na conferência de dados.
   - 1 PDF único consolidado: `ORIGINAIS <Nome da Familia>.pdf`, contendo os originais da família **exceto** os originais de `PR` e `CNN` que foram para `concluidos/`.

---

## 2. Arquitetura do Pipeline Alvo

```text
./entrada/<Familia>/
  ├── (PDFs fora de originais / TRADUCAO_ANALISE_processual) ──► solicitar_mauri.py (envia e exclui)
  ├── (.docx traduzidos) ──────────────────────────────────────► movidos para ./divididos/<Familia>/
  └── originais/ ou TRADUCAO_ANALISE_processual/ (*.pdf)
        └─► Junta em PDF único ─► nomear_certidoes_ocr.py (CN, CC, CO, CNN, PR) ─► ./divididos/<Familia>/

./divididos/<Familia>/ (contém .docx + .pdf originais com nomes pareados)
  ├── 1. formatar_cnn.py: aplica negrito no nome pesquisado em arquivos CNN*.docx
  ├── 2. Conferência de Dados (Decision): compara PDF original ↔ .docx
  │     ├── Divergência encontrada ─► marca-texto amarelo (wdYellow=7) + sinalização
  │     └── PR / CNN sem divergência ─► ./saida/<Familia>/concluidos/ (exclui original do PDF final)
  ├── 3. Formatação (CN/CC/CO/outros): 1 execução (Schema) ─► Word COM (preservando amarelo)
  ├── 4. Revisão de Formatação (Decision ↔ Thinking, máx 2 ciclos):
  │     ├── APROVAR ─► ./saida/<Familia>/<Nome>.docx
  │     └── SINALIZAR_REVISAO ─► ./saida/<Familia>/<Nome> _revisar.docx
  └── 5. Consolidação de Originais ─► ./saida/<Familia>/ORIGINAIS <Familia>.pdf

numerar_traducoes.py:
  └── Varre ./saida (incluindo concluidos/), mas IGNORA arquivos terminados em " _revisar.docx"
```

---

## 3. Etapas de Implementação (Checklist Incremental)

> Marcar `[x]` conforme cada etapa for implementada e testada.

### Etapa 1 — Structured Outputs (Schemas Pydantic) e Remoção da Dupla Execução
- **Status:** `[x]` Concluída
- **Arquivos:** `formatacao_config.py`, `formatacao_ia.py`, `nomear_certidoes_ocr.py`
- **O que fazer:**
  - Criar modelos Pydantic para extração de segmentos (`SegmentoSchema`, `AnaliseDocumentoSchema` com validação de roles) e usar `response_mime_type="application/json"` + `response_schema` no `google.genai`.
  - Remover a segunda rodada e `interseccionar_resultados()` em `formatacao_ia.py`, mantendo 1 única passagem.
  - Adicionar `response_schema` também em `nomear_certidoes_ocr.py` (Fluxo 1 e Fluxo 2), expandindo os tipos/prefixos para incluir `CNN` (com variações de nome) e `PR` (requerente maior, maior+filhos ou menor, tudo em maiúsculas).
- **Critério de aceite:** `formatacao_ia.py` executa 1 chamada retornando JSON validado por Schema; `nomear_certidoes_ocr.py` reconhece `CN`, `CC`, `CO`, `CNN` e `PR` via Schema.

### Etapa 2 — Isolamento de Originais no `solicitar_mauri.py` e Consolidação/Nomeação para `./divididos`
- **Status:** `[x]` Concluída
- **Arquivos:** `solicitar_mauri.py`, `nomear_certidoes_ocr.py` (ou novo módulo auxiliar de orquestração de originais)
- **O que fazer:**
  - Atualizar `discover_mauri_tasks()` em `solicitar_mauri.py` para ignorar PDFs dentro de subpastas `TRADUCAO_ANALISE_processual` e `originais` (case-insensitive).
  - Criar função que consolida os PDFs dessas subpastas em 1 único PDF (`fitz`), chama o Fluxo 2 do `nomear_certidoes_ocr.py`, fatia/nomeia os documentos e move os PDFs nomeados para `./divididos/<Familia>/`.
  - Criar utilitário de pareamento `PDF ↔ DOCX` (match exato normalizado + fallback por similaridade) registrando avisos quando não houver par.
- **Critério de aceite:** PDFs em `originais/` e `TRADUCAO_ANALISE_processual/` não são enviados ao Mauri, são nomeados individualmente e chegam em `./divididos/<Familia>/` ao lado dos `.docx`.

### Etapa 3 — Criação do `formatar_cnn.py` e Runner `.bat`
- **Status:** `[x]` Concluída
- **Arquivos:** `formatar_cnn.py` (novo, oculto com `attrib +h`), `executar formatar_cnn.bat` (novo, visível), `setup.bat`
- **O que fazer:**
  - Implementar `formatar_cnn.py` utilizando Word COM (`formatacao_leitor_word.py` / `formatacao_aplicador.py`) para localizar arquivos `CNN ... .docx` em `./divididos` (ou pasta informada), extrair o(s) nome(s) pesquisado(s) a partir do nome do arquivo e aplicar negrito em todas as ocorrências no corpo do documento.
  - Garantir `try...finally` com `doc.Close` e `word.Quit()`.
  - Criar `executar formatar_cnn.bat` e atualizar `setup.bat` se necessário.
- **Critério de aceite:** Arquivos `CNN *.docx` recebem negrito no nome pesquisado sem corromper cabeçalho/rodapé/estrutura.

### Etapa 4 — Marca-Texto Amarelo no Word e Conferência de Dados (Original PDF ↔ Tradução DOCX)
- **Status:** `[x]` Concluída
- **Arquivos:** `formatacao_aplicador.py`, `formatacao_config.py`, novo módulo `conferencia_dados_ia.py` (oculto com `attrib +h`)
- **O que fazer:**
  - Adicionar `aplicar_destaque_amarelo(doc, trechos, corpo_range=None)` em `formatacao_aplicador.py` usando `HighlightColorIndex = 7` (`wdYellow`).
  - Verificar e garantir que `resetar_formatacao_range()` não altera `HighlightColorIndex`.
  - Implementar `conferencia_dados_ia.py` usando Gemini Decision com Schema estruturado para comparar PDF original (texto ou imagens de páginas) vs `.docx` traduzido (CPF, datas, locais, nomes, omissões/invenções).
  - Aplicar marca-texto amarelo nos trechos divergentes encontrados no `.docx`.
  - Implementar a triagem de `PR` e `CNN`: aprovados sem divergências são marcados para ir direto para `./saida/<Familia>/concluidos/` e excluídos do PDF consolidado de originais.
- **Critério de aceite:** Divergências simuladas/reais entre PDF e DOCX são destacadas em amarelo no Word; `PR`/`CNN` sem erros vão para `concluidos/`.

### Etapa 5 — Ciclo de Revisão de Formatação (`Decision ↔ Thinking`) com Anti-Loop
- **Status:** `[x]` Concluída
- **Arquivos:** `formatacao_leitor_word.py`, `formatacao_ia.py`, `formatacao_aplicador.py`, `formatar_certidoes.py`
- **O que fazer:**
  - Estender `formatacao_leitor_word.py` para extrair parágrafos junto com resumo da formatação aplicada (trechos em negrito, maiúsculas, Title Case) para inspeção do Decision.
  - Implementar chamada do **Decision** pós-aplicação com Schema (`APROVAR` | `REFAZER_PONTUAL` | `SINALIZAR_REVISAO`).
  - Implementar chamada do **Thinking** para correções pontuais quando o Decision retornar `REFAZER_PONTUAL`, aplicando apenas os segmentos corrigidos sem resetar o documento (preservando inclusive o marca-texto amarelo).
  - Adicionar trava anti-loop (`MAX_CICLOS_REVISAO = 2` e detecção de repetição).
  - Quando finalizar com `SINALIZAR_REVISAO` (ou divergência de dados pendente), salvar o arquivo com sufixo ` _revisar.docx` em `./saida/<Familia>/`.
- **Critério de aceite:** O loop executa correção pontual quando necessário, respeita o limite máximo de ciclos e gera ` _revisar.docx` apenas quando há pendência real.

### Etapa 6 — Consolidação de Saída, Filtro em `numerar_traducoes.py` e Atualização do `executar fluxo completo.bat`
- **Status:** `[x]` Concluída
- **Arquivos:** `formatar_certidoes.py`, `numerar_traducoes.py`, `executar fluxo completo.bat`, `setup.bat`
- **O que fazer:**
  - Gerar `./saida/<Familia>/ORIGINAIS <Nome da Familia>.pdf` reunindo os originais da família, excluindo os de `PR`/`CNN` movidos para `concluidos/`.
  - Atualizar `discover_documents()` em `numerar_traducoes.py` para ignorar arquivos terminados em ` _revisar.docx`.
  - Integrar todas as etapas na ordem correta dentro de `executar fluxo completo.bat` (e atualizar `AGENTS.md` / `setup.bat` ao final).
- **Critério de aceite:** Fluxo completo roda ponta a ponta produzindo `./saida/<Familia>/` com `.docx`, `concluidos/`, `ORIGINAIS <Familia>.pdf` e `numerar_traducoes.py` ignorando arquivos ` _revisar.docx`.
