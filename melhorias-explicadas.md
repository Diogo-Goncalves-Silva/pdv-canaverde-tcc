# O que foi melhorado no código — explicação simples

O sistema continua o mesmo (mesmas abas, mesmo banco, mesmo jeito de usar).
As melhorias foram por dentro, para ele ficar mais seguro e completo.
Se perguntarem na apresentação, é só explicar com estas frases.

## 1. Não vende o que não tem em estoque
Antes, dava para vender 999 sacos de cimento mesmo tendo só 10.
Agora o sistema confere o estoque ao adicionar no carrinho e de novo ao
finalizar a venda. Se passar do estoque, ele avisa e bloqueia.

## 2. Venda gravada "tudo ou nada" (transação)
Antes, se desse erro no meio de salvar a venda, podia ficar venda gravada
sem itens, ou estoque baixado sem venda. Agora tudo é gravado numa
transação: ou salva tudo junto, ou não salva nada (rollback).

## 3. Atualizar produto sem apagar dados
Antes era usado `INSERT OR REPLACE`, que apaga a linha e cria outra:
mudava o id do produto e apagava campos como preço de custo e unidade.
Agora usa `ON CONFLICT(codigo_barras) DO UPDATE`, que atualiza só os
campos da tela e mantém o resto.

## 4. Dinheiro no formato brasileiro
Os valores agora aparecem como **R$ 1.234,56** (ponto no milhar, vírgula
nos centavos), em vez de R$ 1234.56.

## 5. Parcelamento no cartão de crédito
A tabela de taxas já existia, mas não era usada na venda. Agora, ao escolher
"Cartão Crédito", dá para selecionar as parcelas (1x até 12x) e o sistema
aplica o coeficiente da operadora ao total, mostra o valor de cada parcela
e registra tudo na venda (ex.: "Cartão Crédito 3x").

## 6. Pix com QR Code
Ao finalizar uma venda no Pix, o sistema mostra a imagem `qrplus-pix.jpg`
que fica na pasta do programa e pede a confirmação do recebimento.
Se a imagem não existir, ele mostra uma mensagem amigável com o total —
não trava nem dá erro.

## 7. Desconto no caixa
Novo campo de desconto no PDV, em reais ou em porcentagem. O desconto
nunca passa do valor da compra e fica registrado na venda.

## 8. Busca sem acento e sem caixa alta
Buscar "cimento", "CIMENTO" ou "cîmento" encontra o mesmo produto.
Isso ajuda porque nem sempre a gente digita o nome certinho no caixa.

## 9. Cupom em arquivo de texto
Cada venda gera um cupom simples em `cupons/cupom_venda_N.txt`.
Se houver impressora no Windows (biblioteca `win32print`), ele tenta
imprimir; se não houver, o sistema abre e funciona normalmente —
a impressão é opcional e nunca quebra o programa.

## 10. Código organizado e comentado
Funções separadas para banco de dados e interface, comentários e
docstrings em português explicando cada parte. Isso facilita a manutenção
e também a sua explicação na defesa do TCC.

## 11. Planilha de vendas para o Excel
Na aba Histórico tem o botão **"📊 Gerar planilha de vendas"**. Ele exporta
todas as vendas (data, pagamento, parcelas, subtotal, desconto, total,
cliente fiado e vencimento) para uma planilha: se a biblioteca `openpyxl`
estiver instalada, sai um Excel `.xlsx` formatado, com cabeçalho verde e
valores em R$; se não estiver, sai um CSV que também abre no Excel
brasileiro (separador ponto e vírgula e acentos corretos). No fim, o
sistema mostra onde salvou e oferece abrir a pasta.

## 12. Dashboard com gráficos
Nova aba **📈 Dashboard**, com dois gráficos de barras desenhados na
própria tela (sem precisar instalar nada): faturamento por forma de
pagamento e vendas dos últimos 7 dias, com valores em R$ em cima de cada
barra. Os gráficos atualizam sozinhos ao abrir a aba.

## 13. Logo oficial e visual da empresa
O topo do sistema agora mostra a **logo oficial da Canaverde**
(`logo.png`, que fica na mesma pasta do programa) sobre o verde escuro da
marca, e os botões e tabelas seguem a mesma paleta verde. Se a imagem não
estiver na pasta, o sistema desenha uma logo reserva e abre normalmente.

## 14. Taxas de cartão editáveis de verdade
A aba de taxas deixou de ser só de leitura: dá para **editar o coeficiente**
de uma faixa, **adicionar** uma faixa nova (ex.: 7x) e **excluir** uma
faixa, com validação (parcelas de 1 a 24, coeficiente a partir de 1).
Ao salvar, o PDV já passa a usar os valores novos, sem reiniciar.

## 15. Botão de imprimir a notinha
Ao finalizar a venda, abre a **pré-visualização da notinha** formatada
(empresa, itens, quantidades, desconto, total, pagamento/parcelas e, no
fiado, cliente e vencimento), com botão **"🖨 Imprimir notinha"**. No
Histórico também dá para selecionar uma venda (ou dar dois cliques nela)
e imprimir a notinha dela de novo. Se houver impressora, imprime direto;
se não houver, salva o arquivo e abre a pasta, sem travar.

## 16. Trabalho futuro: nota fiscal (NFC-e)

A notinha que o sistema imprime hoje é um **cupom interno**, sem valor
fiscal. Para gerar **nota fiscal de verdade** numa loja de varejo, o
caminho é a **NFC-e** (Nota Fiscal de Consumidor Eletrônica). Se
perguntarem na defesa, dá para explicar assim:

> "A emissão de NFC-e ficou como trabalho futuro porque ela não depende
> só do sistema: a empresa precisa de CNPJ ativo, Inscrição Estadual e
> credenciamento na SEFAZ do estado, que fornece o CSC (Código de
> Segurança do Contribuinte). Também é necessário um certificado
> digital e-CNPJ (modelo A1 ou A3) para assinar cada nota. O sistema
> montaria o XML da NFC-e no layout oficial, assinaria com o
> certificado e enviaria para o webservice da SEFAZ, que autoriza ou
> rejeita a nota; só depois da autorização é impresso o DANFE NFC-e,
> aquela notinha com QR Code. Além disso, cada produto precisaria de
> cadastro fiscal (NCM, CFOP, CST/CSOSN do ICMS e alíquotas), definido
> com o contador conforme o regime tributário da empresa, e os XMLs
> autorizados devem ser guardados por 5 anos. Em São Paulo, a NFC-e
> substituiu o SAT. Na prática, a evolução natural é integrar o sistema
> a uma API de emissão, que cuida da comunicação com a SEFAZ."

Isso mostra que você entende o assunto sem prometer o que não dá para
homologar num TCC.

---

### O que NÃO foi mexido (de propósito)
- As telas e abas continuam iguais.
- O banco continua sendo o mesmo arquivo `deposito_canaverde.db`
  (só ganhou duas colunas novas na tabela de vendas: parcelas e
  valor da parcela — bancos antigos são atualizados sozinhos).
- Não foi inventada emissão de nota fiscal (NFC-e/SAT): isso exige
  homologação e certificado digital, e ficou fora do escopo, como
  previsto nos requisitos.
