# Esteira Jurídica Automatizada — Viana Peixoto

Sistema completo de automação jurídica desenvolvido em Python para acompanhamento processual em massa nos tribunais brasileiros (**PJe**, **e-SAJ**, **eproc**, **PROJUDI**, **Acessa.ai** e **Portal TJSE**), triagem e resumo inteligente via **Google Gemini (Vertex AI)**, atualização padronizada dos Relatórios Jurídicos em Word (`.docx`) e consolidação de **Relatório Único** interativo (`.html` e `.xlsx`).

---

## Sumário

1. [Arquitetura e Módulos](#1-arquitetura-e-módulos)
2. [Cobertura de Tribunais por Estado (UF)](#2-cobertura-de-tribunais-por-estado-uf)
3. [Instalação e Pré-requisitos](#3-instalação-e-pré-requisitos)
4. [Manual Completo de Operação (Interface)](#4-manual-completo-de-operação-interface)
5. [Regras de Negócio, Triagem e IA](#5-regras-de-negócio-triagem-e-ia)
6. [Relatório Único e Extrato Gestão](#6-relatório-único-e-extrato-gestão)
7. [Logs, Checkpoint e Relatório Centralizado de Erros](#7-logs-checkpoint-e-relatório-centralizado-de-erros)
8. [Solução de Problemas Comuns](#8-solução-de-problemas-comuns)
9. [Como Subir e Atualizar no GitHub](#9-como-subir-e-atualizar-no-github)

---

## 1. Arquitetura e Módulos

| Arquivo | Função |
|---|---|
| `viana.py` | Interface gráfica (`CustomTkinter`), barra lateral, contadores ao vivo (`Progresso`, `Sucessos`, `Erros`, `IA Gemini`, `Pastas Pendentes`), logs em tempo real, botões de execução/pausa/parada e persistência em `config_ui.json`. |
| `automacao.py` | Orquestrador da esteira (`RJ` e `FL`): leitura de Diário/planilhas, localização e espelhamento de `.docx` na rede, checkpoint semanal (7 dias), integração com a extensão **Whom/Doc9**, agrupamento por sistema/UF e gravação no Word. |
| `pje.py` | Extrator dedicado para **PJe** (1º e 2º Grau): navegação direta, tratamento de modais/certificados, leitura de timeline, download de PDFs, fallback via painel lateral e relogin automático em expiração de SSO. |
| `esaj.py` | Extrator dedicado para **e-SAJ** (1º e 2º Grau): Pasta Digital, detecção automática de sessão não autenticada (`Identifique-se`), download/leitura de folhas e captura de não localizado. |
| `eproc.py` | Extrator dedicado para **eproc** (1º e 2º Grau): inclui fluxo HTML dedicado para **EPROC MG** (`#numNrProcesso`, `#sbmConsultar`, `#tblEventos`) e fallback CSS para variações de layout. |
| `projudi.py` | Extrator dedicado para **PROJUDI** (1º e 2º Grau). |
| `acessai.py` | Integração com **Acessa.ai** (**PROJUDI GO**), com filtragem por ID na timeline e leitura/OCR de documentos. |
| `tjse_portal.py` | Fluxo dedicado para o **Portal do Advogado TJSE**. |
| `agro.py` | Esteira dedicada para o módulo **AGRO**, com configuração própria (`agro_config.json`) e revisão assistida. |
| `extrato_gestao.py` | Gerador do **Relatório Único / Extrato** (`RJ e FL` e `RJ principal`) em `.html` interativo e `.xlsx` com 2 abas, cache consolidado (`extrato_consolidado_cache.json`) e rascunho automático no Outlook. |
| `integracao_google.py` | Cliente **Vertex AI / Gemini (`gemini-3.5-flash-lite`)** para triagem de pertinência jurídica, resumo padronizado de peças, leitura visual/OCR de scans e correção automática de datas futuras no Word. |
| `filtro_movimentacoes.py` | Regras de corte por data/ID e validação de datas futuras. |
| `relatorio_erros_central.py` | Consolidador centralizado de pendências (`RELATORIO_ERROS_CENTRALIZADO.html` e `.txt`), eliminando automaticamente processos já concluídos (inclusive em outro sistema da mesma UF). |
| `gravador_receitas.py` | Executor e gravador assistido de receitas XPath (`receitas_tribunais.json`, `receitas_esaj_coringa.json`). |
| `captcha_compartilhado.py` / `solver_captcha_tencent.py` | Detecção de Cloudflare/CAPTCHA e pausa/resolução assistida. |
| `resumidor_local.py` | Fallback local baseado em regras quando a API Gemini está desativada ou indisponível. |

---

## 2. Cobertura de Tribunais por Estado (UF)

- **PJe**: `RO`, `AP`, `RJ`, `RN`, `DF`, `MA`, `MT`, `PA`, `PB`, `PE`, `PI`, `ES`, `BA`, `CE` (e `MG` 1ºG).
- **e-SAJ**: `SP`, `AC`, `MS`, `SC`, `AL`, `AM`, `CE`.
- **eproc**: `TO`, `MG` (fluxo HTML nativo 1º e 2ºG), `RS`, `SE`, `SP`, `AL` (1ºG), `AC`, `SC`.
- **PROJUDI**: `PR`, `AM`, `GO` (via Acessa.ai), `RR`.
- **Portal TJSE**: `SE`.

Estados com mais de um sistema configurado (`SISTEMAS_POR_UF`):
- `CE`: `ESAJ`, `PJE`
- `SP`: `EPROC`, `ESAJ`
- `AM`: `PROJUDI`, `ESAJ`
- `AL`, `AC`, `SC`: `ESAJ`, `EPROC`
- `MG`: `PJE`, `EPROC`
- `SE`: `EPROC`, `TJSE`

---

## 3. Instalação e Pré-requisitos

### 3.1. Softwares necessários (Windows)
1. **Python 3.11+** (recomendado 3.12 ou 3.13).
2. **Microsoft Edge** instalado e **extensão Whom/Doc9** autenticada com o certificado digital.
3. **Microsoft Outlook Desktop** (opcional, necessário apenas se marcar a opção de abrir rascunho de e-mail com o Extrato anexado).
4. Acesso de leitura/escrita às pastas de rede configuradas para os Relatórios Jurídicos (`.docx`).

### 3.2. Instalação das dependências
```bash
pip install -r requirements.txt
playwright install
```

### 3.3. Credencial Google Cloud (Vertex AI / Gemini)
1. Obtenha o JSON da Service Account com permissão `Vertex AI User` no projeto Google Cloud.
2. Salve na raiz do projeto como `credenciais_google.json` (ou com o nome configurado em `ARQUIVO_CREDENCIAIS_PADRAO` em `integracao_google.py`).
3. **Segurança**: o `.gitignore` bloqueia automaticamente o envio de arquivos de credencial para o GitHub.

---

## 4. Manual Completo de Operação (Interface)

Inicie a aplicação com:
```bash
python viana.py
```

### 4.1. Passo inicial obrigatório (Navegador)
1. Clique em **"Abrir Edge (Porta 9222)"** no canto inferior esquerdo da interface.
2. Confirme que a extensão **Whom/Doc9** está logada e com o certificado selecionado.
3. Para **PROJUDI GO**, certifique-se de que o login no **Acessa.ai** esteja ativo quando solicitado.

### 4.2. Painel "1. Módulo, Diário e Sistemas"
- **Módulo**:
  - **`RJ`**: Recuperação Judicial.
  - **`FL`**: Falência (incluindo processos convolados em falência).
  - **`AGRO`**: Esteira específica do módulo Agro.
  - **`EXTRATO`**: Geração manual do Relatório Único (`RJ e FL` e `RJ principal`).
- **Aba do Diário / Todas as abas**: escolhe a aba do Diário ou processa todas as abas ativas.
- **Sistemas**: permite filtrar `PJE`, `PROJUDI`, `EPROC`, `ESAJ`.
- **Estado**: `TODOS` ou uma UF específica (útil para testes pontuais).
- **Agrupar por sistema**: ordena a fila por sistema e UF para reaproveitar sessões abertas e reduzir logins no Whom.

### 4.3. Painel "2. Modo de Execução e IA"
- **Iniciar do Zero**: processa toda a fila do módulo escolhido.
- **Continuar Checkpoint**: pula processos já concluídos e erros já registrados nos últimos 7 dias (ideal para retomar uma execução interrompida no mesmo dia).
- **Reprocessar indisponíveis**: reexecuta apenas itens pendentes/com erro no checkpoint.
- **Apagar Hoje e Recomeçar**: limpa o checkpoint do dia atual e reinicia.
- **1ª Vez Hoje (Ignorar Words)**: força consulta ignorando cortes anteriores do Word.
- **Ambiente Teste**: salva saídas em pastas `(TESTE)` e `word_teste/`, sem alterar os arquivos oficiais da rede.
- **Modo 1x1**: consulta apenas 1 processo por estado (para validação rápida de portais).
- **Forçar instáveis**: tenta consultar mesmo quando o Whom sinaliza bolinha amarela/vermelha.
- **Usar IA Gemini**: ativa triagem, resumo inteligente, OCR visual de PDFs escaneados e correção automática de datas futuras.
- **Cloudflare (Pausar / Pular)**: define se o robô pausa aguardando resolução manual ou pula o processo quando encontrar proteção Cloudflare.
- **Somente pasta nova**: limita a escrita às pastas organizadas no novo padrão.

### 4.4. Botões de Controle
- **Iniciar Esteira**: inicia o módulo selecionado.
- **Pausar / Retomar (2FA / Captcha)**: pausa para intervenção humana (2FA, CAPTCHA) e retoma do mesmo ponto.
- **Reprocessar Erros**: inicia diretamente a fila apenas com os erros pendentes do checkpoint.
- **Parar**:
  - **1º clique**: solicita parada segura após concluir o processo atual.
  - **2º clique**: interrompe imediatamente e fecha apenas as abas judiciais travadas via CDP, mantendo a janela principal do Edge Depuração e o painel do Whom abertos.

### 4.5. Menu Lateral
- **Execução da Esteira**: tela principal de operação e log ao vivo.
- **Relatórios e Words**: acesso rápido aos relatórios gerados e documentos.
- **Validador de Cobertura**: verifica cobertura de processos e sistemas.
- **Pastas Mapeadas**: gerencia os vínculos salvos em `pastas_clientes_mapeadas.json`.
- **Receitas (XPaths)**: gerenciamento das receitas gravadas por tribunal.

---

## 5. Regras de Negócio, Triagem e IA

1. **Triagem na timeline antes de abrir/baixar**:
   - Movimentações fora da lista de pertinência (ex.: juntadas burocráticas, guias, procurações, certidões de rotina) são ignoradas direto na timeline sem abrir documento nem gastar chamadas de API.
2. **Corte por ID e Data**:
   - Nunca relê IDs anteriores ou iguais ao último ID já registrado no Word.
   - Quando não há movimentação nova pertinente, grava a linha `DD/MM/AAAA – Sem manifestações pertinentes; <SISTEMA> ID(<ULTIMO_ID_TIMELINE>) - <GRAU>` usando sempre o **último ID da timeline**.
3. **Correção automática de data futura no Word**:
   - Caso algum Word tenha uma data digitada no futuro (ex.: `11/08/2028`), o robô consulta a IA Gemini (com fallback local) para identificar a data correta, atualiza o `.docx` e prossegue sem travar o processo.
4. **Reautenticação automática**:
   - **PJe**: detecta tela de login/SSO por grau (`1º` e `2º`) e reautentica via Whom.
   - **e-SAJ**: detecta `Identifique-se` no cabeçalho e reabre a sessão via Whom.
   - **eproc**: trata `externo_controlador.php` como tela intermediária durante o login por certificado e nunca navega em `controlador.php` sem `&hash=` assinado.
   - **Whom/Doc9**: faz até 3 tentativas automáticas com re-seleção na busca quando há `Falha na Autenticação` ou falha na abertura da aba, além de distinguir corretamente o spinner `"Aguarde enquanto conectamos"` de falhas reais.

---

## 6. Relatório Único e Extrato Gestão

Ao final das esteiras **RJ** e **FL** (em segundo plano, sem travar os botões da interface) — ou manualmente pelo módulo **EXTRATO** — é gerado o **Relatório Único** em `relatorios_execucao/`:

- `RELATORIO_UNICO_RJ_FL.html` (cópia fixa atualizada + cópia datada `extrato_gestao_RJ_FL_<data>.html`)
- `RELATORIO_UNICO_RJ_FL.xlsx` (cópia fixa com 2 abas + cópia datada `relatorio_unico_RJ_FL_<data>.xlsx`)

### Regras das 2 abas
1. **Aba `RJ e FL`**:
   - Inclui apenas os processos principais (**Recuperação Judicial** e **Falência**), filtrando automaticamente ações autônomas, recursos, agravos, execuções, embargos e incidentes.
   - Janela de **7 dias**: mostra **todas** as movimentações pertinentes gravadas pelo robô no Word (`extrato_gravacoes_esteira.json` + fallback nos relatórios/Words), independentemente de a data do ato ser antiga.
2. **Aba `RJ principal` (Gestão)**:
   - Lê a planilha da Gestão (`.xlsx`), pula processos **Encerrados** e destaca **Arquivados** para avaliação de cadastro.
   - Reaproveita automaticamente os dados já coletados na aba `RJ e FL` comparando pelo número do processo (sem reabrir Words ou portais sem necessidade).
   - Aplica o filtro de **3 dias** pela data do ato.
3. **Cache consolidado (`extrato_consolidado_cache.json`)**:
   - Preserva os dados da outra aba caso você execute apenas uma delas, garantindo que o arquivo final saia sempre completo com as duas abas.

---

## 7. Logs, Checkpoint e Relatório Centralizado de Erros

- **`relatorios_execucao/`**: resumos diários em `.txt` e `.xlsx` de cada execução + Relatório Único (`RELATORIO_UNICO_RJ_FL.html` / `.xlsx`).
- **`relatorios_erros/`**:
  - `LOG_ERROS_<MODULO>_<DATA>.txt`: ranking por tipo e tribunal da execução.
  - `RELATORIO_ERROS_CENTRALIZADO.html` e `.txt`: consolida todas as pendências ativas dos últimos 7 dias, removendo automaticamente processos já concluídos (inclusive quando concluídos em outro sistema da mesma UF).
  - Subpastas por categoria (`01_nao_encontrado`, `02_seletor_ou_xpath`, `04_autenticacao_ou_whom`, `05_extracao_ou_pdf`, `06_rede_ou_word`) com evidências `.txt` e prints `.png` (inclusive `_1G.png` e `_2G.png`).
- **`checkpoints/`**: registro semanal de processos `CONCLUIDO` e `INDISPONIVEL`. Processos já `CONCLUIDO` em um sistema da mesma UF não são reprocessados como erro no sistema alternativo.

---

## 8. Solução de Problemas Comuns

- **Erro de permissão no Word (`[WORD BLOQUEADO]`)**: outro usuário está com o `.docx` aberto na rede (`\\pandora\...`). Feche o arquivo na estação que o mantém aberto e reprocessa.
- **Bolinha Amarela/Vermelha no Whom**: instabilidade ou indisponibilidade do próprio tribunal/Whom; fica salvo no checkpoint para reprocessamento posterior.
- **Data futura no Word**: corrigida automaticamente via IA Gemini; se o arquivo estiver bloqueado na rede, o robô usa a data corrigida em memória para não perder movimentações.
- **Edge fechou ou desconectou da porta `9222`**: clique em **"Abrir Edge (Porta 9222)"** na interface e faça login no Whom antes de retomar.

---

## 9. Como Subir e Atualizar no GitHub

O repositório local já está inicializado na branch `main` com `.gitignore` protegendo credenciais e dados de clientes.

### 9.1. Primeiro envio (criar repositório no GitHub)
1. Acesse [github.com/new](https://github.com/new) e crie um repositório (ex.: `esteira-juridica-viana-peixoto`).
   - **Importante**: marque como **Private (Privado)** e **não** marque "Add a README file" nem ".gitignore" (pois já existem localmente).
2. Copie a URL do repositório (ex.: `https://github.com/SEU-USUARIO/esteira-juridica-viana-peixoto.git`).
3. No terminal, dentro da pasta do projeto, execute:
   ```bash
   git remote add origin https://github.com/SEU-USUARIO/esteira-juridica-viana-peixoto.git
   git push -u origin main
   ```

### 9.2. Atualizações futuras (rotina do dia a dia)
Sempre que houver novas alterações no código:
```bash
git status
git add .
git commit -m "feat: descreva aqui a melhoria ou correcao"
git push
```
*(Antes de dar `git commit`, confira sempre no `git status` se não há nenhum arquivo `.json` de credencial ou `.docx`/`.xlsx` listado.)*
