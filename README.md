# Canaverde Materiais de Construção — Sistema PDV

Sistema de ponto de venda (PDV) desenvolvido como Trabalho de Conclusão de Curso (TCC), voltado para lojas de materiais de construção. Permite controlar produtos e estoque, realizar vendas com diferentes formas de pagamento e acompanhar clientes que compram fiado.

## Funcionalidades

- **PDV / Caixa:** busca de produtos por código de barras ou nome (sem diferenciar maiúsculas e acentos), quantidade decimal, carrinho com soma de itens repetidos, desconto em R$ ou % e validação de estoque.
- **Formas de pagamento:** Dinheiro, Pix (com exibição de QR Code), Cartão Débito, Cartão Crédito parcelado (com coeficientes configuráveis) e Fiado (com cliente cadastrado e data de vencimento).
- **Produtos & Estoque:** cadastro e atualização de produtos, com baixa automática de estoque a cada venda.
- **Dashboard:** gráficos de faturamento por forma de pagamento e de vendas dos últimos 7 dias, desenhados na própria tela.
- **Histórico de Vendas:** listagem das vendas realizadas, faturamento total, botão para gerar planilha de vendas (Excel `.xlsx` formatado se o `openpyxl` estiver instalado; senão CSV que abre no Excel brasileiro) e botão para imprimir a notinha de uma venda selecionada.
- **Clientes / Fiado:** cadastro de clientes para vendas a prazo.
- **Taxas de Cartão:** coeficientes de parcelamento editáveis (criar, alterar e excluir faixas de 1x a 24x), aplicados na hora no PDV.
- **Cupom / notinha:** pré-visualização formatada ao finalizar a venda, com botão de imprimir (impressora térmica no Windows, via `win32print`) e arquivo `.txt` salvo em `cupons/`.
- **Identidade visual:** cabeçalho com a logo oficial da empresa (`logo.png`) e paleta verde da marca; sem a imagem, o sistema usa uma logo desenhada de reserva.

## Tecnologias

- Python 3
- Tkinter / ttk (interface gráfica)
- SQLite (banco de dados local)

## Como executar

1. Instale o Python 3.
2. (Opcional, para exibir a logo e o QR Code Pix) instale o Pillow: `pip install pillow`
3. (Opcional, para a planilha sair em Excel `.xlsx` formatado) instale o openpyxl: `pip install openpyxl` — sem ele, a planilha sai em CSV.
4. (Opcional, no Windows, para impressão) instale o pywin32: `pip install pywin32`
5. Mantenha a `logo.png` (logo oficial da empresa) na mesma pasta do programa, e coloque a imagem do QR Code Pix como `qrplus-pix.jpg` também nessa pasta.
6. Execute:

```bash
python loja_melhorado.py
```

O banco de dados `deposito_canaverde.db` é criado automaticamente na primeira execução.
