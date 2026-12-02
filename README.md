# Validador de mix | Lojas novas

Dashboard de página única (HTML, sem servidor e sem dependências externas) que compara o mix de SKUs de uma **loja nova** com o de uma **loja base**, e mostra os itens ativos em poucas lojas.

Esta versão é publicada **sem dados**. A base é carregada no seu navegador e não é enviada a nenhum servidor.

## Como usar

1. Abra o `index.html` no navegador (ou a página do GitHub Pages, se estiver ativada).
2. Clique em **Atualizar base** e escolha a planilha (`.xlsx`, `.csv` ou `.txt`, até 80 MB).
3. Digite o número da **Loja nova** e da **Loja base**.

A base importada fica guardada no navegador de quem importou.

## Abas

- **Visão geral:** KPIs, mix por categoria e sazonalidade (loja nova x loja base), divergências por categoria e mix das lojas do cluster.
- **Itens divergentes:** itens a ativar e a desativar na loja nova.
- **Itens perdidos:** itens ativos em poucas lojas, com filtro de quantidade de lojas, por Negócio (cluster `SM` = Varejo, `AT` = Atacado) e por Loja. Clicar num item mostra em quais lojas ele está ativo.

## Formato da planilha

- Linha 1: cluster de cada loja (o sufixo `_N` é ignorado).
- Linha 2: cabeçalhos e, a partir da coluna após `SAZONALIDADE`, o número de cada loja.
- Colunas obrigatórias: `Departamento`, `Categoria`, `Subcategoria`, `COD_PRODUTO`, `DSC_PRODUTO`, `SAZONALIDADE`.
- Dados a partir da linha 3. Status `1` = ativo; qualquer outro valor (`-`, `0`, vazio) = inativo.

## Desenvolvimento

O código está em `src/` (`app.js`, `style.css`, `shell_body.html`). O `build.py` junta tudo no `index.html`, com Content Security Policy por hash.

```bash
python build.py                                   # versão vazia
python build.py --quant quant.xlsx --nao-alim nao_alimentar.xlsx   # embute a base (não publique este arquivo)
```

Não suba planilhas nem um `index.html` com dados para um repositório público.
