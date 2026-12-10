# Business Automation
Projeto demonstrativo de automação de vendas em Python. Dados fictícios.

## Instalação (Windows)
Instale Python 3.10+ com a opção Add Python to PATH. Abra o terminal na pasta extraída.

```powershell
py -m pip install -r requirements.txt
py app.py
```
Na janela, selecione vendas.csv e uma pasta de saída. Alternativamente:

```powershell
py app.py --entrada vendas.csv --saida resultados
```

## Entrada
CSV separado por vírgulas ou XLSX, primeira aba, com cabeçalhos data, produto, quantidade, preco_unitario, custo_unitario. Datas ISO AAAA-MM-DD, números decimais com ponto no CSV. Quantidades inteiras não negativas.

## Saída
relatorio.xlsx (Resumo, Mensal, Produtos, Vendas), faturamento.png e produtos.png. Arquivos de mesmo nome na pasta escolhida serão substituídos.

Lucro bruto = faturamento menos custo dos produtos; não inclui impostos, despesas fixas ou frete. Não é sistema contábil. Interface local, sem banco de dados.

## Testes
`py -m unittest -v` executa testes de cálculo e validação. A interface gráfica deve ser testada localmente.
