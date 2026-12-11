# Portal de Gestão Orçamentária e Fiscal — Prefeitura de Maringá

Painel independente (não oficial) com a execução orçamentária e os indicadores fiscais de Maringá/PR.
Site: https://caio-yamamoto.github.io/portal-fiscal-maringa/ (GitHub Pages, publicado pelo workflow
`.github/workflows/publicar.yml` a cada push em `dados/`, `src/`, `scripts/`).

Responda sempre em português do Brasil. O usuário é contador público (orçamento da Prefeitura).

## Abas e fontes de dados

| Aba | Fonte | Recorte |
|---|---|---|
| Receita | Elotech: "Receita Realizada por Fonte" (mensal, xlsx) + Previsão Orçamentária do ano + Anexo 2 (quadro da receita por natureza, só para nomes) | Prefeitura, sem a Maringá Previdência |
| Despesa | Elotech: "Balancete da Despesa" ANALÍTICO de 01/01 até o fim de cada mês (xlsx); cada mês = acumulado do mês − acumulado do anterior. O reservado é posição (estoque). | Prefeitura |
| Receita: Excesso de arrecadação | receita acima + Elotech "Demonstrativo de Crédito Adicional" (tipo de recurso: excesso de arrecadação, de 01/01 até o fim do mês, xlsx em `relatorios_locais/creditos/`) → `scripts/extrair_creditos.py` → `dados/creditos.json` (decretos com fonte, natureza e valor da receita usada como recurso; o portal considera os lançados até o mês escolhido). Emitido pelo robô (`robo_portal.emitir_creditos`, só o mês vigente) como `credito_adicional_excesso_AAAA-MM.xlsx`; uma falha só gera aviso. Projeção do ano (decisão do usuário, conservadora): realizado até o último mês fechado + meses restantes do ano anterior, só nas receitas com a mesma fonte e natureza nos dois anos. | Prefeitura |
| Receita × Despesa | receita e despesa acima, por fonte de recursos | Prefeitura |
| Saldo de superávit | Planilha "Saldo por fonte AAAA.xls" da Diretoria de Orçamento (rede; caminho em `robo/saldo_fonte.txt`, fora do GitHub), aba "Saldo Fonte": colunas A (ID), B (GR), C (fonte TCE), D, O (saldo em 31/12, confere com o SIM-AM), P (RAP cancelados), Q (suplementado), R (em andamento), S (saldo a suplementar). Colunas P, Q, R e a posição (S2) são gravadas pelo robô saldo_fonte (`Desktop\Python\Relatorio - Saldo Fonte`, separado). `scripts/extrair_superavit.py` (xlrd) → `dados/superavit.json`; confere O, P, Q com a linha TOTAL; ajuste manual na fórmula de S vira o campo "ajuste"; "alterada" = data/hora em que a planilha foi salva (o portal mostra "Posição em … · planilha alterada em …", porque o diretor às vezes lança "em andamento" à mão; o saldo_fonte sobrescreve a coluna R quando roda). O `atualizar_portal.py` lê a planilha a cada execução (falha só gera aviso). Na virada do ano a planilha nova só fica pronta no fim de janeiro/fevereiro: até lá o portal mostra a última posição; depois, trocar o nome no `saldo_fonte.txt`. O usuário autorizou publicar todas as colunas, inclusive "em andamento". | Prefeitura |
| Dívida consolidada | Siconfi: RGF Anexos 2 e 4 | Município |
| Metas fiscais | Siconfi: RREO Anexo 6 | Município, sem RPPS |
| Limites legais | Siconfi: RGF Anexos 1 e 6, RREO Anexo 14 | Poder Executivo |

Regras de fonte de recursos (já implementadas nos scripts/portal):
- Superávit (exercícios anteriores): 4 dígitos começando com 2 → equivale à 1xxx; 5 dígitos começando com 1 ou 2 usam o 1º dígito; demais, o 2º dígito.
- Exceções: 99999 = Reserva de Contingência; 4101 e 4102 são recursos do exercício das fontes 1101 e 1102 ("… – Educação Integral"); no Receita × Despesa somam-se a 1101/1102.

## Estrutura

- `src/portal.html`, `src/base.css` — o portal (HTML/CSS/JS num arquivo só). Receita e despesa entram compactadas (gzip + base64) e o navegador descompacta: o arquivo final fica ~1,3 MB.
- `scripts/` — leitores (`ler_*.py`, `extrair_*.py`, `lim_load.py`) e montagem (`montar.py`, `atualizar.sh`).
- `dados/*.json` — dados extraídos (públicos, os mesmos do portal).
- `robo/` — robô que emite os relatórios no Elotech e atualiza o portal (ver abaixo).
- `relatorios_locais/` — planilhas originais do Elotech, só no computador do usuário (no `.gitignore`; o repositório é público).

Montar localmente: `bash scripts/atualizar.sh` (gera `site/index.html`). No Windows, sem bash:
`python scripts/montar.py src/portal.html src/base.css dados/receita.json site/index.html dados/despesa.json`
(o atualizar.sh também envolve o resultado num documento HTML completo, necessário no GitHub Pages).

## Robô (`robo/`) — testado no computador do usuário em 16/10/2026

- `robo/robo_portal.py`: reaproveita a navegação e o login do robô do Power BI do usuário
  (`robo/automacao_relatorios_bi.py`, cópia do original em `Desktop\Python\Automacao_Relatorio_BI`, que NÃO vai
  para o GitHub e NÃO deve ser alterada — correções para o portal vão no `robo_portal.py`). O download pelo painel
  de Notificações é próprio do `robo_portal.py` (`baixar_para`). Abre o Chrome com perfil persistente; o login é
  MANUAL (Cloudflare "Confirme que é humano" — não tentar contornar). Emite, para o mês vigente e o anterior:
  receita realizada por fonte (mês), balancete analítico (01/01 até o fim do mês) e balancete simplificado (mês),
  os dois balancetes com "Emitir Desdobramento" marcado. Salva em `relatorios_locais/`.
- Siconfi: `robo/atualizar_portal.py` roda `scripts/siconfi_api.py dados --revisar`, que lê o RGF e o RREO pela API de
  dados abertos (apidatalake.tesouro.gov.br; a consulta de declarações em .xls tem hCaptcha — não contornar) e
  acrescenta/atualiza os períodos do exercício atual e do anterior em divida/limites/metas.json, com as mesmas
  conferências dos extratores. Validado em 19/10/2026: valores idênticos aos das planilhas em todos os períodos de
  2025 e 2026. A API não traz notas explicativas (períodos novos ficam sem elas). Linhas usadas: `scripts/campos_siconfi.py`.
- Diferença no mês vigente só em liquidado/pago, em horário de expediente, costuma ser lançamento feito entre a
  emissão do analítico e a do simplificado (o mês está aberto); rodar fora do expediente ou usar `--forcar`.
- `robo/atualizar_portal.py`: roda `extrair_receita.py` e `extrair_despesa.py`, confere empenhado/liquidado/pago de
  cada mês com o simplificado (tolerância R$ 1) e, se bater, faz commit e push só de `dados/receita.json` e
  `dados/despesa.json`. Se não bater, não envia e explica (causa usual: lançamento retroativo no mês anterior →
  reemitir o analítico do mês anterior).
- `robo/robo_unificado.py` NÃO emite o simplificado do portal nem faz essa conferência (deixava a atualização
  lenta): emite só o analítico e envia direto (`atualizar_portal.main(conferencia=False)`). O usuário confere
  depois os PDFs emitidos com o Power BI e o portal. O simplificado do Power BI continua sendo emitido.
- Backup: no fim do `robo_unificado.py`, `atualizar_portal.backup_rede()` copia `relatorios_locais/` com o robocopy (/E /XO, sem apagar nada) para a pasta da rede indicada em `robo/backup_rede.txt` (só no computador do usuário; fora do GitHub por ser caminho interno). Falha só gera aviso. Criado em 11/12/2026.
- Pontos a verificar no primeiro teste: seletores do Elotech (vêm do robô do BI e funcionam lá); nomes dos
  arquivos; troca de exercício em janeiro (o mês anterior é de outro ano e hoje fica de fora); tempo do
  `extrair_despesa.py` na primeira execução (lê todos os balancetes; depois usa cache em `cache_desp/`).

## Layout

- Layout de sistema (11/12/2026): menu lateral fixo e recolhível (ícones; botão "Recolher menu", estado em localStorage `pfc-menu`); barra do topo (`header.pbar`, fixa) com título da aba, exercício, "Acumulado até" e botão "Filtros", que abre um painel (`#fpanel`) com os filtros da aba (receita, despesa, rxd) e mostra quantos estão ativos e "Filtrado por: …". Último commit antes desse layout: `a1ac16e`.
- Tabelas longas (`.tablebox.rolagem` e `.tablebox.pag`) em páginas, sem barra de rolagem própria: "Linhas por página" 10/25/50/100/Todas (localStorage `pfc-pag`), padrão 25; abrir/recolher na árvore mantém a página; filtro/busca volta à 1ª. Aplicado em 11/12/2026.
- Menu lateral (`aside.side`, azul-marinho) com período, abas, filtros da aba aberta (movidos para `#sidef` pelo JS) e, no pé, Power BI e tema; aplicado em 30/10/2026. Paleta definida no bloco "Menu lateral e paleta de sistema" do `src/portal.html`. Último commit antes do menu lateral: `cb8040b`.
- Cada aba tem sub-abas (`nav.subtabs` + `data-sub` nas `.sec`; o resumo e os filtros ficam fixos acima). Aplicado em
  29/10/2026. Para voltar ao layout anterior (tudo numa página só), o último commit sem sub-abas é `e0cbe79`
  (o servidor não aceita tags): restaurar `src/portal.html` desse commit e reaplicar as alterações feitas depois.

## Conferências que devem continuar valendo

- Despesa: totais mensais do analítico = balancete simplificado do mês (empenhado, liquidado, pago, dotação atualizada).
- Saldo a empenhar = dotação atualizada − empenhado − reservado.
- Receita: soma das linhas por fonte = total da fonte no relatório.
