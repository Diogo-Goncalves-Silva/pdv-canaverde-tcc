# Roteiro do vídeo do TCC — PDV Canaverde Materiais de Construção

Vídeo de **até 5 minutos** demonstrando a aplicação funcionando.
A ideia é gravar a tela do computador enquanto você narra. Abaixo está a
minutagem de cada bloco, o que clicar e o texto pronto para ler (pode
adaptar com suas palavras, sem pressa).

---

## Antes de gravar: prepare os dados de exemplo

Cadastre estes dados **antes** de apertar o "gravar", para o vídeo fluir
sem digitação longa. Jeito rápido: rode
`python preparar_dados_exemplo.py` na pasta do sistema — ele cadastra
os 5 produtos e o cliente de uma vez (pode rodar de novo sem duplicar).
A Argamassa (7891006) fica de fora de propósito: é o produto que você
cadastra ao vivo no bloco 0:30–1:15.

**Produtos (aba 📦 Produtos & Estoque):**

| Cód. Barras | Nome | Categoria | Preço Venda | Estoque |
|---|---|---|---|---|
| 7891001 | Cimento CP-II 50kg | Cimento | 38,90 | 100 |
| 7891002 | Areia Lavada m³ | Agregados | 120,00 | 15 |
| 7891003 | Tijolo Baiano (milheiro) | Alvenaria | 850,00 | 20 |
| 7891004 | Tinta Acrílica Branca 18L | Pintura | 289,90 | 12 |
| 7891005 | Vergalhão CA-50 10mm | Ferro | 54,90 | 200 |

**Cliente (aba 👥 Clientes / Fiado):**

| Nome | Telefone | Documento |
|---|---|---|
| José da Silva | (11) 99999-0000 | 123.456.789-00 |

**Checklist rápido:**

- [ ] Deixe a `logo.png` (logo oficial) na mesma pasta do programa, para
      ela aparecer no cabeçalho verde do sistema.
- [ ] Deixe a imagem `qrplus-pix.jpg` na mesma pasta do `loja_melhorado.py`
      (para o QR Code aparecer na venda Pix). Se não tiver, o sistema
      mostra uma mensagem amigável — também serve para o vídeo.
- [ ] Abra o sistema e deixe na aba 🛒 PDV / Caixa.
- [ ] Feche programas que possam apitar/notificar durante a gravação.
- [ ] Faça uma gravação de teste de 30 segundos e ouça o áudio.
- [ ] Deixe este roteiro aberto no celular ou impresso ao lado.

---

## Roteiro minutado

### 0:00 – 0:30 · Abertura

**Na tela:** o sistema aberto na aba PDV, parado, mostrando o cabeçalho
verde com a logo oficial da Canaverde. Não clique em nada ainda.

**Narração:**
> "Olá! Eu sou o Diogo e vou apresentar o meu TCC: um sistema de ponto
> de venda, um PDV, desenvolvido para a Canaverde Materiais de
> Construção. Ele foi feito em Python, com a biblioteca Tkinter para a
> interface e o banco de dados SQLite. O sistema controla vendas,
> estoque, clientes de fiado e taxas de cartão. Vou demonstrar o
> funcionamento dele na prática."

### 0:30 – 1:15 · Cadastro de produto

**Na tela:** clique na aba **📦 Produtos & Estoque**. Preencha o formulário
com um produto novo (ex.: código `7891006`, nome `Argamassa AC-II 20kg`,
categoria `Argamassa`, preço `24,90`, estoque `60`) e clique em
**Salvar Produto**. Mostre a mensagem de sucesso e o produto na tabela.

**Narração:**
> "Começando pelo cadastro de produtos. Aqui eu informo o código de
> barras, o nome, a categoria, o preço de venda e a quantidade em
> estoque. Ao salvar, o produto já aparece na lista abaixo. Se eu salvar
> de novo com o mesmo código de barras, o sistema atualiza o produto
> existente em vez de duplicar o cadastro."

### 1:15 – 2:30 · Venda no PDV (dinheiro, com desconto)

**Na tela:** volte para a aba **🛒 PDV / Caixa**. No campo de busca, digite
`cimento` (sem acento, minúsculo mesmo) e aperte **Enter**. Depois busque
`7891004` (tinta) com quantidade `2`. Mostre o total atualizando. No campo
**Desconto**, digite `10` e escolha `%`. Deixe o pagamento em **Dinheiro**
e clique em **Finalizar Venda**. Mostre a pré-visualização da notinha que
abre, clique em **🖨 Imprimir notinha** (ou só mostre o botão e feche,
se não tiver impressora aí) e feche a janela.

**Narração:**
> "Agora a venda no caixa. Eu posso buscar o produto pelo código de
> barras ou pelo nome — a busca não diferencia maiúsculas nem acentos,
> então digitar 'cimento' encontra o produto. Adiciono os itens, o total
> é calculado automaticamente e eu posso aplicar um desconto, em reais
> ou em porcentagem. Ao finalizar, a venda é gravada no banco de dados,
> o estoque é baixado automaticamente e abre a notinha da venda, pronta
> para imprimir. Se eu tentar vender mais do que tem em estoque, o
> sistema avisa e bloqueia a venda."

*(Opcional, se sobrar tempo: tente adicionar uma quantidade maior que o
estoque para mostrar o aviso de estoque insuficiente.)*

### 2:30 – 3:15 · Venda no Pix e no cartão parcelado

**Na tela:** adicione 1 item qualquer. Escolha **Pix** no pagamento e
clique em **Finalizar Venda** — mostre a janela com o QR Code, feche e
confirme o recebimento. Em seguida, adicione o tijolo (código `7891003`),
escolha **Cartão Crédito**, selecione **3x** nas parcelas, mostre o total
com o coeficiente aplicado e finalize.

**Narração:**
> "O sistema aceita várias formas de pagamento. No Pix, ele exibe o
> QR Code da loja para o cliente pagar e pede a confirmação do
> recebimento. No cartão de crédito, eu seleciono o número de parcelas
> e o sistema aplica o coeficiente da operadora, que fica cadastrado na
> aba de taxas. O valor de cada parcela aparece na tela e fica registrado
> junto com a venda."

### 3:15 – 4:00 · Venda fiado

**Na tela:** adicione 2 sacos de cimento. Escolha **Fiado**, clique em
**Finalizar Venda**, selecione o cliente **José da Silva**, informe uma
data de vencimento (ex.: daqui a 30 dias) e confirme.

**Narração:**
> "Como é comum em loja de materiais de construção, o sistema também
> controla o fiado. Na venda a prazo, é obrigatório selecionar um cliente
> cadastrado e informar a data de vencimento. Os clientes são cadastrados
> na aba Clientes e Fiado, com nome, telefone e documento."

### 4:00 – 4:40 · Histórico, planilha, dashboard e taxas editáveis

**Na tela:** clique na aba **🧾 Histórico de Vendas** e mostre as vendas
que você acabou de fazer, com o faturamento total embaixo. Clique em
**📊 Gerar planilha de vendas**, mostre a mensagem com o caminho do arquivo
e clique em **Não** para não abrir a pasta (ou abra e mostre a planilha
rapidamente, se der tempo). Depois abra a aba **📈 Dashboard** e mostre os
dois gráficos. Por fim, abra a aba **💳 Taxas de Cartão**, clique numa faixa
(ex.: 3x), altere o coeficiente para `1,07`, clique em **💾 Salvar taxa** e
mostre a mensagem de sucesso (depois volte para `1,06` fora da gravação,
se quiser manter o padrão).

**Narração:**
> "Todas as vendas ficam registradas no histórico, e com um clique eu
> gero a planilha de vendas para abrir no Excel, com data, pagamento,
> parcelas, desconto e total. Na aba Dashboard, o sistema mostra os
> gráficos de faturamento por forma de pagamento e das vendas dos
> últimos sete dias. E as taxas de cartão são editáveis: se a operadora
> mudar o coeficiente, eu altero aqui e o caixa já passa a usar o valor
> novo, sem precisar mexer no código."

### 4:40 – 5:00 · Encerramento

**Na tela:** volte para a aba PDV (logo e cabeçalho verde aparecendo) e
pare de clicar.

**Narração:**
> "Então esse é o sistema: um PDV completo e simples de usar, pensado
> para a realidade de uma loja de materiais de construção. Obrigado pela
> atenção!"

---

## Dicas de gravação

- **Grave em blocos, se preferir.** Nada obriga a ser uma tomada só:
  grave cada bloco separado e junte depois (no CapCut, Clipchamp ou
  editor do celular). Se errar um bloco, regrava só ele.
- **Fale devagar e perto do microfone.** Narração calma passa segurança
  e facilita cortar pausas depois.
- **Mouse devagar.** Mova o cursor sem pressa e pare um segundo sobre o
  botão antes de clicar, para quem assiste acompanhar.
- **Janela maximizada** e fonte do sistema como está: a tela fica legível
  mesmo em vídeo reduzido.
- **Cronometre o ensaio.** Faça uma passagem completa lendo a narração;
  se passar de 5 minutos, corte primeiro o trecho opcional do estoque e
  encurte a abertura.
- **Som do ambiente:** feche a janela, desligue TV e ventilador perto do
  microfone, se der.

## Plano B, se algo travar na gravação

- **O sistema deu erro ou fechou:** não tente consertar ao vivo. Pare a
  gravação, reabra o sistema (os dados ficam salvos no banco SQLite) e
  regrave só aquele bloco.
- **Produto não encontrado na busca:** confira se o produto de exemplo foi
  cadastrado antes. Tenha os códigos da tabela acima anotados ao lado.
- **QR Code do Pix não apareceu:** sem problema — o sistema mostra a
  mensagem com o total. Narre por cima: "aqui o sistema exibe o QR Code
  da loja" e confirme o recebimento.
- **Estoque zerado de tanto testar:** volte na aba de produtos e salve o
  produto de novo com estoque alto (mesmo código de barras atualiza).
- **Áudio ruim no teste:** grave a narração separada no celular, num
  quarto fechado, e junte com o vídeo da tela no editor.
- **Passou de 5 minutos:** acelere levemente trechos sem fala no editor
  ou corte o bloco do fiado para a versão curta — mas tente manter, ele é
  um diferencial do sistema.
