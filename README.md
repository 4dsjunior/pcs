# PCS 2026 — Consulta do Plano de Cargos e Salários

Protótipo da página de consulta do Plano de Cargos e Salários: busca por cargo, escolha da
tabela salarial (opção) e visualização dos níveis I a V.

- `index.html` — página de consulta (arquivo único, sem dependências). Abre com **dados de exemplo
  fictícios**. Para ver os dados reais, use o botão "Carregar dados reais" e escolha o `dados_pcs.json`
  gerado localmente.
- `pcs_xlsx_para_json.py` — converte a planilha Excel em `dados_pcs.json` e gera os relatórios de
  inconsistências (`relatorio_problemas.csv`, `duplicatas.csv`).

## Gerar os dados (local)

```powershell
pip install openpyxl
python pcs_xlsx_para_json.py --autoteste
python pcs_xlsx_para_json.py "PCS.xlsx" --saida saida
```

> Os arquivos de dados (`.xlsx`, `.csv`, `.json` e a pasta `saida/`) estão no `.gitignore` e **não
> devem ser enviados ao repositório**.
