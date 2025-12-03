# wppbotdashboard

Um dashboard simples em Streamlit para explorar o histórico de conversas do bot de WhatsApp presente no arquivo `DadosBot.xlsx`.
Além dos gráficos interativos, o repositório gera uma planilha enriquecida com uma aba por lead (uma linha por número) e um funil de avanço por etapa.

## Funcionalidades
- KPIs rápidos: mensagens totais, recebidas/enviadas e número de leads únicos.
- Filtros por intervalo de datas, direção da mensagem (entrada/saída) e tipo de mensagem.
- Gráficos de volume diário, distribuição por direção e tipos de mensagem.
- Tabela das etapas mais frequentes e lista das mensagens mais recentes.
- Tabela de leads (uma linha por número) com etapa mais avançada, contagem de mensagens e indicativo se respondeu.
- Funil por etapa e botão para baixar um Excel pronto para marketing/vendas com abas "Leads resumidos", "Funil" e "KPIs".

## Como executar
1. Crie e ative um ambiente virtual de sua preferência (recomendado).
2. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   ```
3. Inicie o dashboard:
   ```bash
   streamlit run app.py
   ```
4. Abra o link exibido pelo Streamlit no navegador para interagir com os gráficos e filtros.

## Gerar a planilha enriquecida direto no terminal

Se preferir, você pode gerar o Excel com as abas resumidas fora do Streamlit:

```bash
python generate_enriched_workbook.py
```

O comando cria `DadosBot_enriquecido.xlsx` na raiz com as abas:
- **Mensagens:** os dados originais.
- **Leads resumidos:** uma linha por lead com etapa mais avançada e contagens de mensagens.
- **Funil:** quantos leads chegaram em cada etapa e taxas de conversão.
- **KPIs:** indicadores rápidos (nº de leads, taxa de resposta e mediana de mensagens por lead).

## Dados
O arquivo `DadosBot.xlsx` deve permanecer na raiz do repositório. O app já faz a leitura e o pré-processamento das colunas com as mensagens e etapas do bot.
