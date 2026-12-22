
13. ATUALIZAÇÕES RECENTES (04/12/2026)

13.1 Extrato RJ/FL a partir da Execução de Hoje
- O botão "Gerar extrato RJ/FL (movimentações)" agora lê os relatórios de execução de hoje (relatorio_RJ_YYYY.MM.DD_*.txt e relatorio_FL_YYYY.MM.DD_*.txt) em vez do Diário.
- Extrai: clientes, processos, pastas, erros detalhados e resumo de erros por tribunal/UF/grau.
- Localiza o Word na rede de cada cliente e extrai movimentações ignorando "sem movimentação pertinente" (inclui variações com typos: "sem manifestações pertinetes", "sem movimentações processuais", etc.).
- Gera consolidado salvo como: extrato_rj_fl_execucao_YYYY.MM.DD_HH.MM.SS.txt

13.2 Correção PJE: Tabela Vazia = Não Encontrado
- No pje.py, adicionada verificação no _aguardar_resultados_pje: quando o loop expira sem resultado nem mensagem, verifica se a tabela de resultados existe e está vazia (0 linhas ou 1 linha com "nenhum/não encontrado/vazio/sem resultado").
- Se vazia → retorna NAO_ENCONTRADO_CONFIRMADA em vez de LOOP_EXPIRADO/erro.
- Evita falsos positivos: processos que realmente não existem naquele tribunal entram em "não encontrados" (relatórios_nao_encontrados) e não geram erro.

13.3 Correção Whom: TJMG 2º Grau
- No automacao.py (_obter_parametros_acesso_whom): corrigido nome do tribunal no Whom para TJMG 2º Grau.
- Antes: "TJMG PJe - 2º Grau" (não encontrava)
- Agora: "TJMG Pje Recursal - 2º Grau" (nome real no Whom) com fallbacks para nomes antigos.
- Resolve os 6 erros de "Falha ao abrir TJMG PJe - 2º Grau no Whom".

13.4 Filtro "Sem Movimentação Pertinente" Expandido
- Lista _MARCADORES_SEM_MOVIMENTACAO em automacao.py expandida para capturar variações com typos comuns:
  - SEMMANIFESTACOESPERTINENTES
  - SEMMOVIMENTACOESPERTINENTES
  - SEMMANIFESTACAOPERTINENTE
  - SEMMOVIMENTACAOPERTINENTE
  - SEMMOVIMENTACOESPERTINETES (typo: pertinetes)
  - SEMMOVIMENTACOESPROCESSUAIS (variação: processuais)

13.5 Download de documentos do PJe para a pasta PDFs
- O fluxo de leitura do PJe deixou de depender de um XPath fixo. Agora reconhece:
  - <a id="detalheDocumento:download" title="Download do documento">
  - <a id="detalheDocumento:j_id..." title="Download do documento">
  - <input id="navbar:downloadProcesso" value="Download">
  - ícone "Abrir documento em outra aba/página" (i.abrir-documento-nova-aba)
- Ao clicar, captura a nova aba, download direto, link oculto do AJAX (linkDownloadOculto) ou URL blob.
- PDFs são salvos em PDFs/ como PJE_{UF}{grau}G_{ID}_{timestamp}.pdf.
- Documentos em HTML são convertidos em PDF antes de salvar.
- Se o navegador bloquear o pop-up, o href assinado do link oculto ainda é usado quando existir.
  Para os controles que abrem nova aba via window.open, permita pop-ups para o domínio do PJe.
- Testado no PJe CE (1º grau): documento salvo em PDFs/ e texto extraído para a triagem.


13.6 Leitura do PDF baixado, triagem e resumo do Word
- Depois de baixar o PDF do documento, o texto é extraído com pypdf.
- O texto COMPLETO fica em mov["texto_documento"] e é usado na busca das
  palavras pertinentes (PJe e gravação do Word), sem perder nenhuma palavra-chave.
- O RESUMO CURTO fica em mov["conteudo_painel"] e é o que vai para a linha do Word,
  na mesma regra já usada pelo painel lateral (resumir_texto_documento_pje).
- Correção: o filtro de cabeçalho tinha a alternativa "CE" isolada, que apagava
  linhas iniciadas por CERTIDÃO/CERTIFICO (inclusive a certidão de decurso de prazo).
  Agora só remove o token "CE" isolado.
- Também são descartados títulos escritos letra por letra ("C E R T I D Ã O"),
  linhas de PROCESSO:/UNIDADE: e o cabeçalho de partes, para o resumo começar no
  trecho útil (ex.: "CERTIFICO, em face das prerrogativas ... que decorreu o prazo").
- O botão navbar:downloadProcesso (Download dos autos completos) NÃO é usado por
  documento: ele baixa o processo inteiro, demoraria minutos por movimentação e
  contaminaria o resumo do Word. Se algum tribunal só tiver esse botão, o fluxo
  continua lendo o documento pelo painel lateral.


13.7 Correcao: aba do visualizador de PDF (visto em MA/PI/CE)
- Em varios tribunais o clique abre o visualizador interno do navegador. Imprimir essa
  aba gerava um PDF com "Desenhar / Perguntar ao Copilot" (interface), nao o documento.
- Agora o fluxo:
  1. captura a resposta de rede com content-type application/pdf (XHR/fetch do proprio PJe);
  2. extrai a URL real do visualizador (parametro file=blob:/http) e baixa o blob nos
     frames da origem do PJe (o blob pertence a pagina, nao a extensao do visualizador);
  3. so usa Page.printToPDF quando a aba NAO e o visualizador.
- Texto com cara de interface do visualizador e rejeitado: nada e salvo e o fluxo cai
  para a leitura do painel lateral, sem contaminar o resumo do Word.
- PDFs invalidos gerados antes da correcao foram removidos da pasta PDFs.


13.8 Correcoes do lote: TJPA (confirm), timeline extensa e CAPTCHA da BA
- TJPA (a#detalheDocumento:j_id479): o onclick chama
  confirm('Confirma o download do documento?') antes do A4J.AJAX.Submit.
  O Playwright descarta dialogos por padrao (confirm retorna false), o que
  cancelava o AJAX e o clique em linkDownloadOculto. Agora o fluxo registra um
  handler que aceita o dialogo antes do clique e o remove no final. O numero de
  dialogos aceitos vai em resultado["dialogos_aceitos"].
- Timeline muito extensa: a busca do link da movimentacao varria todos os <a>
  chamando innerText (forca reflow em cada no) e o fallback global varria
  a, button, input, i, span, img em toda a pagina. Agora:
    * o link e filtrado primeiro por textContent (barato);
    * o fallback global consulta apenas controles com id/title/aria-label de
      download/imprimir ou i.abrir-documento-nova-aba;
    * o link oculto e lido apenas em #linkDownloadOculto / a[id*="linkDownload"],
      com polling de 350ms.
  Benchmark com 2.000 cards: marcacao em ~0,03s (antes travava).
- CAPTCHA PJe/BA: o solver Tencent automatico nao resolve o desafio de forma
  confiavel. A constante CAPTCHA_BA_MODO_AUTOMATICO = False desliga o caminho
  silencioso; a automacao volta a pausar, exibir o popup
  "Intervencao humana necessaria" e aguardar o operador resolver no Edge e
  clicar em "Retomar automacao". A BA (junto com SE e RR) continua no fim da
  fila (UFS_EXECUTAR_AO_FINAL), para o operador resolver os desafios em bloco.


13.9 Modulo AGRO no e-SAJ: coleta dos campos 10, 11 e 12 e leitura dos PDFs
- Antes o AGRO no e-SAJ apenas consultava o processo; os campos ficavam vazios
  porque a extracao usava IDs que nao existem nesse layout.
- Agora a coleta usa os XPaths do layout real (esaj.XPATHS_ESAJ_AGRO):
    * CLIQUE em /html/body/div[1]/div[3]/div/div[1]/a/span[1] (Dados do processo)
      e COLETA 11 (valor da causa) em
      /html/body/div[1]/div[3]/div/div[2]/div/div[4]/div;
    * COLETA 12 (ultima atividade/status) em
      /html/body/div[2]/table[3]/tbody[1]/tr[1]/td[3]/span;
    * CLIQUE em /html/body/div[1]/div[2]/div/div[2]/div[1]/div/span (Partes)
      e COLETA 10 (polo passivo) lendo todas as linhas de
      /html/body/div[2]/table[2]/tbody (tr[2], tr[3], ...), sem limite fixo.
- Fallbacks antigos (#valorAcaoProcesso, #tablePartesPrincipais) continuam valendo
  para layouts diferentes.
- PDFs: clica em Visualizar autos (/html/body/div[1]/div[1]/div/div/div[2]/a[1]),
  sobe a lista ate o topo, le a peticao inicial pelo nome e, se nao achar, o
  primeiro documento da arvore
  (/html/body/div[1]/div[1]/div[3]/div[2]/ul/li[1]/ul/li/a). O CTR/garantia e
  procurado pelo nome. O texto combinado vai para o mesmo interpretador do PJe
  (_interpretar_documentos_agro_cb: regex + IA Gemini), portanto devedor,
  avalista, garantia e avaliacao seguem a mesma regra do PJe.


13.10 AGRO/e-SAJ: polo passivo e CTR (scan)
- A tabela do campo 10 traz o polo ATIVO nas linhas de cima e o PASSIVO
  abaixo. A leitura agora:
    * usa o papel da primeira coluna (Reqte/Requerente/Autor x
      Reqdo/Requerido/Executado/Reu/Devedor) para separar os polos;
    * reconhece o marcador "Polo passivo" e coleta as linhas seguintes;
    * se a tabela nao tiver papeis nem marcadores, ignora a primeira linha
      (polo ativo) e coleta as demais como polo passivo.
  O polo ativo nao entra mais no campo 10.
- CTR: e o ultimo documento lido (peticao inicial primeiro). Como costuma ser
  um scan (sem texto pesquisavel), o clique no CTR ja marca a leitura como
  feita; se houver PDF ele e salvo em CTR_<cliente>_<digitos>.pdf; se nao
  houver bytes, e tirado um print (PNG) da tela para avaliacao manual do
  valor da penhora. O texto, quando existir, segue para o mesmo interpretador
  do PJe.
