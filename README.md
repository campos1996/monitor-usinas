# Monitor de Usinas de Açúcar e Etanol

App em Streamlit para monitorar e comparar indicadores de crédito e operação de usinas sucroenergéticas.

## Estrutura

```
monitor-usinas/
├── app.py                      # aplicativo Streamlit
├── requirements.txt            # bibliotecas usadas
├── .streamlit/config.toml      # tema visual
└── data/
    └── Base_Dados_Usinas.xlsx  # base de dados (abas Dados e Cadastro)
```

## Como atualizar os dados

1. Abra `data/Base_Dados_Usinas.xlsx` no Excel e preencha (instruções na aba **Instruções**).
2. No GitHub, entre na pasta `data`, clique em **Add file → Upload files** e envie o arquivo com **o mesmo nome**.
3. Clique em **Commit changes**. O app no Streamlit atualiza sozinho em cerca de 1 minuto.

> Não renomeie abas nem cabeçalhos da planilha: o app lê os dados por eles.

## Telas do app

| Aba | Conteúdo |
|---|---|
| Comparativo | Quadro de todos os indicadores por usina (como na planilha original), com variação opcional vs safra anterior, e gráfico de barras de qualquer indicador |
| Crédito | Mapa Alavancagem × Liquidez com limites ajustáveis, rankings e Endividamento × EBITDA |
| Operacional | ATR × TCH, mix de produção, capacidade × moagem, produção e produtividade por t de cana |
| Evolução | Séries históricas por safra |
| Ficha da Usina | Indicadores-chave com variação, perfil e histórico completo |
| Base de Dados | Dados brutos, download em CSV e checagens de qualidade |

## Rodar localmente (opcional)

```bash
pip install -r requirements.txt
streamlit run app.py
```
