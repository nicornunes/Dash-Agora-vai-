# Controle de Contas Pessoais

Planilha (`Controle-de-Contas.xlsx`) para acompanhar contas a pagar e a receber do mês,
comparar previsto x realizado e controlar o orçamento por categoria.

## Abas

| Aba | Para que serve |
|---|---|
| **Dashboard** | Escolha o ano e o mês de referência (células amarelas). Mostra os indicadores do mês, as 5 maiores despesas e três gráficos (receitas x despesas, saldo acumulado, despesas por categoria). |
| **Lançamentos** | A única aba de digitação: uma linha por conta. Colunas `Ano`, `Mês` e `Situação` são calculadas automaticamente. |
| **Resumo Mensal** | Os 12 meses do ano escolhido: previsto, realizado, pendências, vencidos e saldo acumulado. |
| **Categorias** | Matriz categoria x mês, com orçamento mensal, total do ano, diferença e % consumido. |
| **Listas** | Opções das listas suspensas (tipos, categorias, formas de pagamento, recorrência, status). |
| **Instruções** | Guia de uso, legenda de cores e regras de cálculo. |

## Como usar

1. No **Dashboard**, defina `Ano de referência` e `Mês de referência` (1 a 12).
2. Apague as linhas marcadas com `EXEMPLO` na aba **Lançamentos**.
3. Lance cada conta com vencimento, descrição, tipo, categoria e `Valor Previsto`.
4. Ao quitar, mude o `Status` para `Pago` e preencha `Valor Pago/Recebido` e `Data do Pagamento`.
5. Em **Categorias**, preencha o `Orçamento Mensal` das categorias que quiser acompanhar
   (deixe `0` para desativar o alerta).

## Convenções

- **Fundo amarelo / texto azul**: célula sua, para preencher.
- **Texto verde**: valor trazido de outra aba — não edite.
- **Texto preto**: fórmula automática — não edite.
- Linhas ficam **vermelhas** quando a conta está vencida, **laranja** quando vence em até
  7 dias e **verdes** quando já foi paga.
- Todo lançamento é contabilizado no mês da **data de vencimento**, não na data do pagamento.
- As fórmulas auxiliares cobrem lançamentos até a linha **601** (600 lançamentos). Para
  ampliar, copie a última linha das colunas `Ano`, `Mês` e `Situação` para baixo e ajuste os
  intervalos usados nas abas de resumo.
