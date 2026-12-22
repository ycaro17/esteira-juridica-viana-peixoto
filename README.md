# Esteira Jurídica Automatizada — Viana Peixoto

Automação jurídica em Python + Playwright + Microsoft Edge (CDP) + Google Gemini (Vertex AI) para acompanhamento processual em massa nos tribunais brasileiros (**PJe**, **e-SAJ**, **eproc**, **PROJUDI**, **Acessa.ai** e **Portal TJSE**), atualização automática dos Relatórios Jurídicos em Word (`.docx`) e geração de Relatório Único interativo (`.html` e `.xlsx`).

---

## 1. Arquitetura do Projeto

| Arquivo | Responsabilidade |
|---|---|
| `viana.py` | Interface gráfica principal (`CustomTkinter`), controle de threads, contadores em tempo real, botões de execução/pausa/parada segura e preferências da UI (`config_ui.json`). |
| `automacao.py` | Motor central da esteira (`RJ` e `FL`): leitura de planilhas/Diário, localização e espelhamento de Words na rede, checkpoint semanal (7 dias), integração com **Whom/Doc9**, controle de fila por sistema/UF e gravação padronizada nos `.docx`. |
| `pje.py` | Extrator dedicado para PJe (1º e 2º Grau): navegação direta, tratamento de modais/certificados, leitura de timeline, download de PDFs e fallback visual via painel lateral. |
| `esaj.py` | Extrator dedicado para e-SAJ (1º e 2º Grau): Pasta Digital, detecção automática de sessão expirada (`Identifique-se`), download em lote/árvore de documentos e leitura de folhas. |
| `eproc.py` | Extrator dedicado para eproc (1º e 2º Grau), incluindo fluxo HTML nativo para **EPROC MG** (`#tblEventos`) e fallback CSS para variações de layout. |
| `projudi.py` | Extrator dedicado para PROJUDI (1º e 2º Grau). |
| `acessai.py` | Integração com o portal **Acessa.ai** (PROJUDI GO), com triagem de eventos na timeline e extração/OCR de documentos. |
| `tjse_portal.py` | Fluxo dedicado para o Portal do Advogado do TJSE. |
| `agro.py` | Esteira dedicada para o módulo **AGRO** (planilha de controle, coleta nos portais e geração/atualização de relatórios). |
| `extrato_gestao.py` | Módulo **EXTRATO / Relatório Único**: consolida **`RJ e FL`** (janela de 7 dias com tudo o que o robô gravou) e **`RJ principal`** (planilha da Gestão com janela de 3 dias), gerando `RELATORIO_UNICO_RJ_FL.html`, `RELATORIO_UNICO_RJ_FL.xlsx` (2 abas) e rascunho no Outlook. |
| `integracao_google.py` | Cliente **Vertex AI / Gemini (`gemini-3.5-flash-lite`)** para triagem de pertinência jurídica, resumo padronizado de peças/decisões, OCR/leitura visual de scans e correção automática de datas futuras no Word. |
| `filtro_movimentacoes.py` | Regras de corte por data/ID e validação de datas no futuro. |
| `relatorio_erros_central.py` | Consolidador centralizado de pendências ativas (`RELATORIO_ERROS_CENTRALIZADO.html` e `.txt`), removendo automaticamente processos já concluídos (inclusive em outro sistema da mesma UF). |
| `gravador_receitas.py` | Execução e gravação assistida de receitas XPath (`receitas_tribunais.json`, `receitas_esaj_coringa.json`). |
| `captcha_compartilhado.py` / `solver_captcha_tencent.py` | Detecção de Cloudflare/CAPTCHA e resolução/pausa assistida para intervenção humana. |
| `resumidor_local.py` | Motor local de fallback para resumo de movimentações quando a API Gemini está desativada. |

---

## 2. Pré-requisitos e Instalação

1. **Python 3.11+** (Windows) e **Microsoft Edge** instalado.
2. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   playwright install
   ```
3. **Credencial Google Cloud (Vertex AI / Gemini)**:
   - Coloque o arquivo JSON da Service Account na raiz do projeto com o nome esperado em `integracao_google.py` (`credenciais_google.json` ou o arquivo configurado em `ARQUIVO_CREDENCIAIS_PADRAO`).
   - *Obs.: arquivos de credenciais são ignorados pelo `.gitignore` e nunca devem ser enviados ao repositório.*
4. **Microsoft Edge em Modo Depuração (porta `9222`) + Extensão Whom/Doc9**:
   - Utilize o botão **"Abrir Edge (Porta 9222)"** dentro da própria interface do `viana.py`, com a extensão **Whom/Doc9** autenticada.

---

## 3. Como Executar

```bash
python viana.py
```

### Módulos Disponíveis
- **`RJ` (Recuperação Judicial)** e **`FL` (Falência)**:
  - Carregam os clientes do Diário/rede, identificam processos principais e consultam os tribunais agrupados por sistema/UF.
  - Aplicam triagem na timeline antes de abrir/baixar PDFs (evitando leituras e custos desnecessários de API).
  - Atualizam os arquivos `.docx` preservando formatação, espelham na pasta organizada e salvam automaticamente as gravações para o Relatório Único.
- **`AGRO`**:
  - Executa a esteira específica do fluxo Agro conforme planilha configurada.
- **`EXTRATO` (Relatório Único — `RJ e FL` & `RJ principal`)**:
  - Gera um arquivo único interativo em HTML (`RELATORIO_UNICO_RJ_FL.html`) e Excel com 2 abas (`RELATORIO_UNICO_RJ_FL.xlsx`):
    - **Aba `RJ e FL`**: processos principais (excluindo ações autônomas/recursos) com todas as movimentações pertinentes gravadas pelo robô nos últimos **7 dias**.
    - **Aba `RJ principal`**: processos da planilha da Gestão (pulando encerrados e sinalizando arquivados), reutilizando automaticamente os dados já coletados da esteira `RJ e FL` com recorte de **3 dias** pela data do ato.

---

## 4. Modos de Execução e Resiliência

- **Iniciar do Zero**: inicia a fila completa do módulo selecionado.
- **Continuar Checkpoint**: pula processos já concluídos e erros já enfileirados nos últimos 7 dias, permitindo finalizar a esteira no mesmo dia.
- **Reprocessar Erros / Indisponíveis**: executa apenas os itens pendentes/com falha no checkpoint (ignorando sistemas alternativos quando o processo já foi concluído em outro sistema do mesmo estado).
- **Relatório Centralizado de Erros**: gera `relatorios_erros/RELATORIO_ERROS_CENTRALIZADO.html` com agrupamento por tribunal, tipo de erro e evidências (`.txt` e `.png`).
- **Parada Segura**:
  - 1º clique em **Parar**: solicita interrupção segura ao fim do processo atual.
  - 2º clique em **Parar**: fecha as abas judiciais travadas via CDP mantendo a janela principal do Edge Depuração e o painel do Whom abertos.

---

## 5. Segurança e Arquivos Ignorados

O `.gitignore` está configurado para bloquear o envio de:
- Credenciais Google Cloud (`controladoria-teste-*.json`, `credenciais_google.json`, `.env`, chaves/certificados);
- Dados e documentos de clientes (`.docx`, `.xlsx`, `.pdf`, `PDFs/`, `word_teste/`);
- Logs, prints, checkpoints, caches locais e perfis de navegador.
