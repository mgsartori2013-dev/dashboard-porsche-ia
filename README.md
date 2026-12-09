# Dashboard de Vendas Porsche com Agentes de IA

Projeto do desafio **"Criando uma Dashboard da Porsche com Agentes de IA"**, da Aceleração
**AI Reports com Excel, GPT Agents e Claude Code** (Santander / DIO).

🔗 **Dashboard publicada:** https://mgsartori2013-dev.github.io/dashboard-porsche-ia/

## O desafio

Partir de uma planilha com **100 vendas de carros Porsche** cheia de problemas
(datas em vários formatos, preços como `$121k` ou `68.900 dollars`, anos escritos por
extenso, quilometragem em milhas e em km, estados com nome ou sigla, status com erro de
digitação) e transformar isso em **respostas de negócio**, numa dashboard interativa
publicada na web.

## Do dado bruto às respostas

| Etapa | O que foi feito | Arquivo |
|---|---|---|
| 1. Dado bruto | Planilha original com 100 vendas e 12 colunas | `data/porsche_database.xlsx` |
| 2. Regras | Mapa das colunas e regras de higienização, usado como instrução para o agente de IA | `schema.md` |
| 3. Agente de limpeza | Script Python que aplica as regras e cria uma coluna "Sanitized" ao lado de cada coluna de origem | `sanitize_porsche.py` |
| 4. Dado limpo | Planilha tratada (21 colunas) e os mesmos dados em JSON para a dashboard | `data/porsche_database_sanitized.xlsx`, `data/porsche_sales_clean.json` |
| 5. Dashboard | Página HTML interativa com filtros, indicadores e gráficos | `index.html` |

### Exemplos de limpeza

| Campo | Valor bruto | Valor limpo |
|---|---|---|
| Data | `03/14/2024`, `2024.07.11`, `2024-02-30` | `2024-03-14`, `2024-07-11`, `INVALID` |
| Ano do modelo | `twenty twenty four`, `20-23` | `2024`, `2023` |
| Preço | `$121k`, `USD 112.750`, `68.900 dollars` | `121000.00`, `112750.00`, `68900.00` |
| Quilometragem | `KM 18,900`, `zero miles` | `11744` (milhas), `0` |
| Estado | `california`, `ma`, `New York` | `CA`, `MA`, `NY` |
| Status | `delivered!!!`, `DELIVERD` | `Delivered` |

**Verificações de qualidade:** nenhuma coluna original foi removida, cada coluna limpa
aparece logo depois da original, nenhum campo limpo ficou em branco. Datas que não existem
no calendário (como 30 de fevereiro ou 31 de abril) foram marcadas como `INVALID` em vez de
"corrigidas" por chute: são 24 das 100 vendas. Elas continuam valendo para os indicadores de
receita, modelo, estado e pagamento; só ficam de fora do gráfico por trimestre.

## Perguntas de negócio respondidas

Com todas as vendas (sem filtros):

1. **Qual linha da Porsche traz mais receita?** A linha **911**: US$ 4,27 milhões, 33% do total, em 23 vendas.
2. **Qual linha tem o carro mais caro em média?** O **911** (ticket médio de cerca de US$ 185,8 mil). O **Macan** tem o menor (cerca de US$ 78,7 mil).
3. **Qual modelo mais faturou?** O **911 Dakar** (cerca de US$ 811 mil em 3 vendas).
4. **Onde estão os clientes?** **Califórnia** (16 vendas) e **Texas** (14) lideram.
5. **Como os clientes pagam?** A forma mais usada é a **transferência bancária (wire)**, em 26% das vendas.
6. **Quantos carros ainda não chegaram ao cliente?** **52%** das vendas seguem em andamento (pendentes, em trânsito, aguardando entrega etc.); 7 foram canceladas e 41% já foram entregues.
7. **Como as vendas se distribuem no tempo?** O gráfico por trimestre mostra a receita das 76 vendas com data válida.

Os filtros da dashboard (família, ano do modelo, estado, forma de pagamento e status)
recalculam todos os indicadores, gráficos e respostas.

## Como reproduzir

```bash
pip install openpyxl
python sanitize_porsche.py      # gera a planilha limpa e o JSON
python build_dashboard.py       # gera o index.html com os dados
```

Abra o `index.html` no navegador, ou publique pelo **GitHub Pages** (Settings → Pages →
Deploy from a branch → `main` / root).

## Ferramentas

Excel · Python (openpyxl) · Chart.js · GitHub Pages · Agentes de IA (ChatGPT / Claude) para
gerar e revisar as regras de limpeza, o script e a dashboard.

## Autor

**Marcos Giovani Sartori**: Técnico em Eletrotécnica (SENAI MS, Projeto Sucuriú), Paranaíba (MS).
[LinkedIn](https://www.linkedin.com/in/marcosgsartori/)

> Os dados de vendas são fictícios e foram fornecidos pela DIO para fins de estudo.
