# Como usar

No terminal:

```powershell
cd C:\Users\UsuarioNovo\Desktop\automacao\relatorio-lotes
```
Sem `--lote`, os dois comandos pegam o lote do dia na escala de Baixa Tensão.
O número é o mesmo. O que muda é a aba.

O horizontal lê só a aba Roteiros, o mês que já passou. O lote 2 de dezembro vira a foto do lote 2 de novembro. Essa automação não mexe na Base atual.

O vertical lê as duas abas: Historico Livros é o mês anterior, Base atual é o mês de hoje.

## Dashboard horizontal

Um lote:

```
python Automacao-Dashboard-Roteiros-horizontal\gerar_relatorios.py
```

O lote novo do mês de hoje entra só na aba Base atual. A aba Roteiros continua com o mês anterior, no mesmo número de lote.

Se o leiturista do livro for um supervisor da lista em `supervisores.py`, esse livro sai do ranking e entra o próximo, até fechar os 15.

## Comparativo vertical
```
python Automacao-Comparativo-Mensal-vertical\gerar_comparativo.py
```

A coluna da direita é o mês de hoje. A da esquerda é sempre o mês anterior. Em dezembro de 2026, a imagem compara novembro/2026 com dezembro/2026.

A aba **Base atual** é o mês de hoje, inteira. A aba **Historico Livros** é o mês anterior, fechado por livro. O ranking sai do histórico.

## Quando vira o mês

O Excel de trabalho fica só com dois meses: o atual na Base atual e o anterior no Historico Livros.

1. Copie os dois arquivos `Dashboard_Comparativo_Efetividade_Corrigido.xlsx` para uma pasta de histórico, fora destas pastas da automação. Esse arquivo é o backup e não é mais usado pelo robô.
2. Passe o mês que acabou para a aba Historico Livros.
3. Deixe na Base atual só o mês novo.

