"""
Canaverde Materiais de Construção - Sistema PDV (versão melhorada).

Aplicação desktop em Python/Tkinter com banco SQLite local.
Funcionalidades: PDV/caixa, produtos e estoque, histórico de vendas,
clientes/fiado e taxas de cartão de crédito.

Melhorias desta versão (sem mudar o comportamento básico):
- Validação de estoque ao adicionar ao carrinho e ao finalizar a venda.
- Transação segura na venda (rollback em caso de erro).
- Atualização de produto sem apagar campos nem trocar o id.
- Valores formatados em real brasileiro (R$ 1.234,56).
- Parcelamento no cartão de crédito usando a tabela taxas_cartao.
- Pix exibindo a imagem qrplus-pix.jpg, se ela existir na pasta.
- Desconto opcional no PDV, em reais ou em porcentagem.
- Busca de produto sem diferenciar maiúsculas e acentos.
- Cupom simples salvo em arquivo .txt (impressão opcional via win32print).
- Planilha de vendas em CSV/XLSX, dashboard com gráficos, logo da empresa,
  taxas de cartão editáveis e botão de imprimir a notinha com pré-visualização.

Uso: python loja_melhorado.py
"""

import csv
import os
import sqlite3
import subprocess
import sys
import unicodedata
from contextlib import contextmanager
from datetime import date, datetime, timedelta

import tkinter as tk
from tkinter import messagebox, ttk

try:
    import win32print  # opcional, só existe no Windows
except ImportError:
    win32print = None

BANCO = "deposito_canaverde.db"
IMAGEM_PIX = "qrplus-pix.jpg"
LOGO = "logo.png"
PASTA_CUPONS = "cupons"
PASTA_PLANILHAS = "planilhas"

# Paleta combinando com a logo oficial (verde escuro + verde-claro).
VERDE_ESCURO = "#0B5D3B"
VERDE = "#12805C"
VERDE_CLARO = "#7AC74F"
VERDE_FUNDO = "#E8F5E9"
VERMELHO = "#C62828"
AZUL = "#1565C0"
CINZA_FUNDO = "#ECEFF1"
CORES_GRAFICO = ["#0B5D3B", "#7AC74F", "#F9A825", "#1565C0",
                 "#6A1B9A", "#C62828", "#00838F", "#4E342E"]


# ---------------------------------------------------------------------------
# Funções utilitárias (testáveis sem interface)
# ---------------------------------------------------------------------------

def formatar_moeda(valor):
    """Formata um número como moeda brasileira: 1234.5 -> 'R$ 1.234,50'."""
    texto = f"{valor:,.2f}"  # 1,234.50
    texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def normalizar_texto(texto):
    """Remove acentos e baixa as letras, para busca sem diferenciar acento."""
    if not texto:
        return ""
    sem_acento = unicodedata.normalize("NFKD", str(texto))
    sem_acento = "".join(c for c in sem_acento if not unicodedata.combining(c))
    return sem_acento.lower().strip()


def calcular_desconto(subtotal, desconto, tipo):
    """Retorna o valor do desconto em reais. tipo: 'R$' ou '%'."""
    if desconto <= 0:
        return 0.0
    if tipo == "%":
        valor = subtotal * desconto / 100.0
    else:
        valor = desconto
    return min(valor, subtotal)  # desconto nunca passa do subtotal


def aplicar_parcelamento(total, coeficiente):
    """Aplica o coeficiente da operadora ao total da venda no crédito."""
    return round(total * coeficiente, 2)


@contextmanager
def conectar(banco=BANCO):
    """Abre a conexão com o SQLite e garante o fechamento no fim."""
    conn = sqlite3.connect(banco)
    try:
        yield conn
    finally:
        conn.close()


class EstoqueInsuficiente(Exception):
    """Erro levantado quando a venda pede mais do que há em estoque."""


# ---------------------------------------------------------------------------
# Banco de dados
# ---------------------------------------------------------------------------

def inicializar_bd(banco=BANCO):
    """Cria as tabelas (se não existirem) e as taxas iniciais de cartão."""
    with conectar(banco) as conn:
        cur = conn.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS produtos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo_barras TEXT UNIQUE,
                nome TEXT NOT NULL,
                categoria TEXT,
                preco_custo REAL,
                preco_venda REAL,
                estoque REAL,
                unidade TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS clientes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nome TEXT NOT NULL,
                telefone TEXT,
                documento TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS vendas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                data_hora TEXT,
                forma_pagamento TEXT,
                subtotal REAL,
                desconto REAL,
                total_final REAL,
                cliente_fiado TEXT,
                data_vencimento TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS itens_venda (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                venda_id INTEGER,
                produto_id INTEGER,
                quantidade REAL,
                preco_unitario REAL,
                subtotal REAL,
                FOREIGN KEY(venda_id) REFERENCES vendas(id),
                FOREIGN KEY(produto_id) REFERENCES produtos(id)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS taxas_cartao (
                parcelas INTEGER PRIMARY KEY,
                coeficiente REAL
            )
        """)

        # Colunas novas de parcelamento (bancos antigos não as têm).
        colunas = [linha[1] for linha in cur.execute("PRAGMA table_info(vendas)")]
        if "parcelas" not in colunas:
            cur.execute("ALTER TABLE vendas ADD COLUMN parcelas INTEGER")
        if "valor_parcela" not in colunas:
            cur.execute("ALTER TABLE vendas ADD COLUMN valor_parcela REAL")

        cur.execute("SELECT COUNT(*) FROM taxas_cartao")
        if cur.fetchone()[0] == 0:
            taxas_iniciais = [
                (1, 1.02), (2, 1.04), (3, 1.06), (4, 1.08),
                (5, 1.10), (6, 1.12), (10, 1.18), (12, 1.22),
            ]
            cur.executemany(
                "INSERT OR REPLACE INTO taxas_cartao (parcelas, coeficiente)"
                " VALUES (?, ?)",
                taxas_iniciais,
            )
        conn.commit()


def salvar_produto_bd(banco, codigo_barras, nome, categoria, preco_venda, estoque):
    """Insere ou atualiza um produto pelo código de barras.

    Usa ON CONFLICT ... DO UPDATE para não trocar o id do produto e
    não apagar campos que a tela não informa (preço de custo, unidade).
    """
    codigo = (codigo_barras or "").strip() or None  # vazio vira NULL
    with conectar(banco) as conn:
        conn.execute(
            """
            INSERT INTO produtos (codigo_barras, nome, categoria, preco_venda, estoque)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(codigo_barras) DO UPDATE SET
                nome = excluded.nome,
                categoria = excluded.categoria,
                preco_venda = excluded.preco_venda,
                estoque = excluded.estoque
            """,
            (codigo, nome, categoria, preco_venda, estoque),
        )
        conn.commit()


def buscar_produtos(banco, busca):
    """Busca por código de barras exato ou por nome, sem acento/caixa."""
    with conectar(banco) as conn:
        cur = conn.cursor()
        cur.execute(
            "SELECT id, nome, preco_venda, estoque FROM produtos"
            " WHERE codigo_barras = ?",
            (busca,),
        )
        exato = cur.fetchone()
        if exato:
            return [exato]
        cur.execute("SELECT id, nome, preco_venda, estoque FROM produtos")
        termo = normalizar_texto(busca)
        return [p for p in cur.fetchall() if termo in normalizar_texto(p[1])]


def registrar_venda(banco, carrinho, forma_pagamento, desconto=0.0,
                    cliente_fiado=None, data_vencimento=None,
                    parcelas=None, valor_parcela=None):
    """Grava a venda, os itens e a baixa de estoque numa transação só.

    Se qualquer passo falhar (inclusive estoque insuficiente), nada é
    gravado: a transação sofre rollback e o erro é relançado.
    Retorna o id da venda criada.
    """
    subtotal = sum(item["subtotal"] for item in carrinho)
    total_final = round(subtotal - desconto, 2)
    if parcelas and valor_parcela:
        total_final = round(parcelas * valor_parcela, 2)
    data_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with conectar(banco) as conn:
        try:
            cur = conn.cursor()
            cur.execute("BEGIN IMMEDIATE")

            # Confere o estoque atual antes de gravar qualquer coisa.
            for item in carrinho:
                cur.execute(
                    "SELECT nome, estoque FROM produtos WHERE id = ?",
                    (item["id"],),
                )
                linha = cur.fetchone()
                if linha is None:
                    raise EstoqueInsuficiente(
                        f"Produto '{item['nome']}' não existe mais no cadastro."
                    )
                nome, estoque = linha
                if item["qtd"] > (estoque or 0):
                    raise EstoqueInsuficiente(
                        f"Estoque insuficiente de '{nome}': "
                        f"disponível {estoque:g}, pedido {item['qtd']:g}."
                    )

            cur.execute(
                """
                INSERT INTO vendas (data_hora, forma_pagamento, subtotal,
                                    desconto, total_final, cliente_fiado,
                                    data_vencimento, parcelas, valor_parcela)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (data_hora, forma_pagamento, subtotal, desconto, total_final,
                 cliente_fiado, data_vencimento, parcelas, valor_parcela),
            )
            venda_id = cur.lastrowid

            for item in carrinho:
                cur.execute(
                    """
                    INSERT INTO itens_venda (venda_id, produto_id, quantidade,
                                             preco_unitario, subtotal)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (venda_id, item["id"], item["qtd"],
                     item["preco"], item["subtotal"]),
                )
                cur.execute(
                    "UPDATE produtos SET estoque = estoque - ? WHERE id = ?",
                    (item["qtd"], item["id"]),
                )
            conn.commit()
            return venda_id
        except Exception:
            conn.rollback()
            raise


def gerar_cupom_txt(venda_id, carrinho, forma_pagamento, desconto, total_final,
                    parcelas=None, valor_parcela=None, pasta=PASTA_CUPONS):
    """Gera um cupom simples em arquivo .txt e retorna o caminho dele."""
    os.makedirs(pasta, exist_ok=True)
    linhas = [
        "CANAVERDE MATERIAIS DE CONSTRUÇÃO",
        f"Cupom da venda nº {venda_id}",
        datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "-" * 40,
    ]
    for item in carrinho:
        linhas.append(
            f"{item['qtd']:g} x {item['nome']}  {formatar_moeda(item['subtotal'])}"
        )
    linhas.append("-" * 40)
    if desconto:
        linhas.append(f"Desconto: {formatar_moeda(desconto)}")
    linhas.append(f"TOTAL: {formatar_moeda(total_final)}")
    linhas.append(f"Pagamento: {forma_pagamento}")
    if parcelas and valor_parcela:
        linhas.append(f"{parcelas}x de {formatar_moeda(valor_parcela)}")
    linhas.append("Obrigado pela preferência!")
    caminho = os.path.join(pasta, f"cupom_venda_{venda_id}.txt")
    with open(caminho, "w", encoding="utf-8") as arquivo:
        arquivo.write("\n".join(linhas) + "\n")
    return caminho


def imprimir_cupom(texto):
    """Tenta imprimir na impressora padrão (Windows). Nunca levanta erro."""
    if win32print is None:
        return False
    try:
        impressora = win32print.GetDefaultPrinter()
        handle = win32print.OpenPrinter(impressora)
        try:
            win32print.StartDocPrinter(handle, 1, ("Cupom Canaverde", None, "RAW"))
            win32print.StartPagePrinter(handle)
            win32print.WritePrinter(handle, texto.encode("cp850", "replace"))
            win32print.EndPagePrinter(handle)
            win32print.EndDocPrinter(handle)
        finally:
            win32print.ClosePrinter(handle)
        return True
    except Exception:
        return False


# ---------------------------------------------------------------------------
# Planilha, dashboard, taxas e cupom (lógica testável sem interface)
# ---------------------------------------------------------------------------

COLUNAS_PLANILHA = ["ID", "Data/Hora", "Forma de Pagamento", "Parcelas",
                    "Valor da Parcela", "Subtotal", "Desconto", "Total",
                    "Cliente Fiado", "Vencimento"]


def listar_vendas(banco=BANCO):
    """Retorna todas as vendas como lista de dicionários, da mais nova p/ antiga."""
    with conectar(banco) as conn:
        linhas = conn.execute(
            "SELECT id, data_hora, forma_pagamento, parcelas, valor_parcela,"
            " subtotal, desconto, total_final, cliente_fiado, data_vencimento"
            " FROM vendas ORDER BY id DESC").fetchall()
    chaves = ["id", "data_hora", "forma_pagamento", "parcelas",
              "valor_parcela", "subtotal", "desconto", "total_final",
              "cliente_fiado", "data_vencimento"]
    return [dict(zip(chaves, linha)) for linha in linhas]


def _linha_planilha(venda):
    """Monta a linha da planilha; valores numéricos ficam numéricos."""
    def num(v):
        return round(v, 2) if isinstance(v, (int, float)) else (v or "")
    return [venda["id"], venda["data_hora"] or "",
            venda["forma_pagamento"] or "",
            venda["parcelas"] or "", num(venda["valor_parcela"]),
            num(venda["subtotal"]), num(venda["desconto"] or 0),
            num(venda["total_final"]), venda["cliente_fiado"] or "",
            venda["data_vencimento"] or ""]


def exportar_vendas_csv(banco=BANCO, caminho=None):
    """Exporta as vendas para CSV (separador ; e utf-8-sig p/ Excel BR)."""
    if caminho is None:
        os.makedirs(PASTA_PLANILHAS, exist_ok=True)
        caminho = os.path.join(
            PASTA_PLANILHAS,
            f"vendas_{datetime.now():%Y-%m-%d_%H-%M-%S}.csv")
    vendas = listar_vendas(banco)
    with open(caminho, "w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.writer(arquivo, delimiter=";")
        escritor.writerow(COLUNAS_PLANILHA)
        for venda in vendas:
            linha = _linha_planilha(venda)
            # No CSV, número vai com vírgula decimal para o Excel brasileiro.
            linha = [str(v).replace(".", ",") if isinstance(v, float) else v
                     for v in linha]
            escritor.writerow(linha)
    return caminho


def exportar_vendas_xlsx(banco=BANCO, caminho=None):
    """Exporta para XLSX formatado. Exige openpyxl; retorna None sem ele."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        return None
    if caminho is None:
        os.makedirs(PASTA_PLANILHAS, exist_ok=True)
        caminho = os.path.join(
            PASTA_PLANILHAS,
            f"vendas_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx")
    wb = Workbook()
    planilha = wb.active
    planilha.title = "Vendas"
    planilha.append(COLUNAS_PLANILHA)
    cabecalho_fill = PatternFill("solid", fgColor="0B5D3B")
    for celula in planilha[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = cabecalho_fill
    for venda in listar_vendas(banco):
        planilha.append(_linha_planilha(venda))
    for coluna in (5, 6, 7, 8):  # colunas de dinheiro
        for celula in planilha.iter_cols(min_col=coluna, max_col=coluna,
                                         min_row=2):
            for c in celula:
                if isinstance(c.value, (int, float)):
                    c.number_format = 'R$ #,##0.00'
    larguras = [6, 20, 22, 10, 16, 14, 12, 14, 22, 14]
    for i, largura in enumerate(larguras, start=1):
        planilha.column_dimensions[get_column_letter(i)].width = largura
    planilha.freeze_panes = "A2"
    planilha.auto_filter.ref = planilha.dimensions
    wb.save(caminho)
    return caminho


def gerar_planilha_vendas(banco=BANCO):
    """Gera XLSX se o openpyxl existir; senão CSV. Retorna (caminho, formato)."""
    caminho = exportar_vendas_xlsx(banco)
    if caminho:
        return caminho, "Excel (.xlsx)"
    return exportar_vendas_csv(banco), "CSV (abre no Excel)"


def abrir_pasta(caminho):
    """Abre a pasta do arquivo no explorador do sistema. Nunca levanta erro."""
    pasta = os.path.dirname(os.path.abspath(caminho)) or "."
    try:
        if sys.platform.startswith("win"):
            os.startfile(pasta)  # noqa: S606 - abrir pasta no Windows
        elif sys.platform == "darwin":
            subprocess.Popen(["open", pasta])
        else:
            subprocess.Popen(["xdg-open", pasta])
        return True
    except Exception:
        return False


def _pagamento_base(forma):
    """'Cartão Crédito 3x' -> 'Cartão Crédito' (agrupa no gráfico)."""
    forma = (forma or "Outro").strip()
    partes = forma.rsplit(" ", 1)
    if len(partes) == 2 and partes[1].endswith("x") and partes[1][:-1].isdigit():
        return partes[0]
    return forma


def faturamento_por_pagamento(banco=BANCO):
    """Lista (forma de pagamento, total) somando as vendas, maior primeiro."""
    totais = {}
    for venda in listar_vendas(banco):
        base = _pagamento_base(venda["forma_pagamento"])
        totais[base] = totais.get(base, 0.0) + (venda["total_final"] or 0)
    return sorted(totais.items(), key=lambda item: item[1], reverse=True)


def vendas_ultimos_7_dias(banco=BANCO, hoje=None):
    """Lista de 7 itens (rótulo dd/mm, total do dia), do mais antigo ao hoje."""
    hoje = hoje or date.today()
    dias = [hoje - timedelta(days=i) for i in range(6, -1, -1)]
    totais = {dia: 0.0 for dia in dias}
    for venda in listar_vendas(banco):
        try:
            dia = datetime.strptime(
                (venda["data_hora"] or "")[:10], "%Y-%m-%d").date()
        except ValueError:
            continue
        if dia in totais:
            totais[dia] += venda["total_final"] or 0
    return [(dia.strftime("%d/%m"), totais[dia]) for dia in dias]


def listar_taxas(banco=BANCO):
    """Lista (parcelas, coeficiente) ordenada por parcelas."""
    with conectar(banco) as conn:
        return conn.execute(
            "SELECT parcelas, coeficiente FROM taxas_cartao"
            " ORDER BY parcelas").fetchall()


def salvar_taxa(banco, parcelas, coeficiente):
    """Cria ou atualiza uma faixa de taxa, com validação. Retorna a faixa."""
    try:
        parcelas = int(parcelas)
        coeficiente = float(str(coeficiente).replace(",", "."))
    except (TypeError, ValueError):
        raise ValueError("Parcelas e coeficiente precisam ser números.")
    if not 1 <= parcelas <= 24:
        raise ValueError("O número de parcelas deve estar entre 1 e 24.")
    if coeficiente < 1:
        raise ValueError("O coeficiente deve ser maior ou igual a 1 "
                         "(ex.: 1,06 para 6% de taxa).")
    with conectar(banco) as conn:
        conn.execute(
            "INSERT INTO taxas_cartao (parcelas, coeficiente) VALUES (?, ?)"
            " ON CONFLICT(parcelas) DO UPDATE SET"
            " coeficiente = excluded.coeficiente",
            (parcelas, coeficiente))
        conn.commit()
    return parcelas, coeficiente


def excluir_taxa(banco, parcelas):
    """Remove uma faixa de taxa. Retorna True se algo foi excluído."""
    with conectar(banco) as conn:
        cursor = conn.execute(
            "DELETE FROM taxas_cartao WHERE parcelas = ?", (int(parcelas),))
        conn.commit()
        return cursor.rowcount > 0


def montar_texto_cupom(venda, itens):
    """Monta o texto formatado da notinha a partir da venda e dos itens."""
    largura = 42
    linhas = [
        "CANAVERDE".center(largura),
        "MATERIAIS DE CONSTRUÇÃO".center(largura),
        "=" * largura,
        f"Venda nº {venda['id']}",
    ]
    try:
        quando = datetime.strptime(venda["data_hora"], "%Y-%m-%d %H:%M:%S")
        linhas.append(quando.strftime("%d/%m/%Y %H:%M:%S"))
    except (ValueError, TypeError):
        linhas.append(venda.get("data_hora") or "")
    linhas.append("-" * largura)
    for item in itens:
        linhas.append(item["nome"][:largura])
        esquerda = (f"  {item['quantidade']:g} x "
                    f"{formatar_moeda(item['preco_unitario'])}")
        direita = formatar_moeda(item["subtotal"])
        linhas.append(esquerda + direita.rjust(largura - len(esquerda)))
    linhas.append("-" * largura)
    if venda.get("subtotal") is not None:
        linhas.append(f"Subtotal: {formatar_moeda(venda['subtotal'])}")
    if venda.get("desconto"):
        linhas.append(f"Desconto: -{formatar_moeda(venda['desconto'])}")
    linhas.append(f"TOTAL: {formatar_moeda(venda['total_final'] or 0)}")
    linhas.append(f"Pagamento: {venda['forma_pagamento'] or '-'}")
    if venda.get("parcelas") and venda.get("valor_parcela"):
        linhas.append(f"  {venda['parcelas']}x de "
                      f"{formatar_moeda(venda['valor_parcela'])}")
    if venda.get("cliente_fiado"):
        linhas.append(f"Cliente: {venda['cliente_fiado']}")
    if venda.get("data_vencimento"):
        linhas.append(f"Vencimento: {venda['data_vencimento']}")
    linhas += ["=" * largura, "Obrigado pela preferência!".center(largura)]
    return "\n".join(linhas) + "\n"


def buscar_venda_completa(banco, venda_id):
    """Retorna (venda_dict, itens) ou (None, []) se a venda não existir."""
    with conectar(banco) as conn:
        linha = conn.execute(
            "SELECT id, data_hora, forma_pagamento, parcelas, valor_parcela,"
            " subtotal, desconto, total_final, cliente_fiado, data_vencimento"
            " FROM vendas WHERE id = ?", (venda_id,)).fetchone()
        if linha is None:
            return None, []
        chaves = ["id", "data_hora", "forma_pagamento", "parcelas",
                  "valor_parcela", "subtotal", "desconto", "total_final",
                  "cliente_fiado", "data_vencimento"]
        venda = dict(zip(chaves, linha))
        itens_linhas = conn.execute(
            "SELECT COALESCE(p.nome, 'Produto removido'), i.quantidade,"
            " i.preco_unitario, i.subtotal FROM itens_venda i"
            " LEFT JOIN produtos p ON p.id = i.produto_id"
            " WHERE i.venda_id = ? ORDER BY i.id", (venda_id,)).fetchall()
    itens = [{"nome": n, "quantidade": q, "preco_unitario": pu, "subtotal": st}
             for n, q, pu, st in itens_linhas]
    return venda, itens


def gerar_cupom_venda(banco, venda_id, pasta=PASTA_CUPONS):
    """Gera a notinha .txt de uma venda já gravada. Retorna (caminho, texto)."""
    venda, itens = buscar_venda_completa(banco, venda_id)
    if venda is None:
        raise ValueError(f"Venda nº {venda_id} não encontrada.")
    texto = montar_texto_cupom(venda, itens)
    os.makedirs(pasta, exist_ok=True)
    caminho = os.path.join(pasta, f"cupom_venda_{venda_id}.txt")
    with open(caminho, "w", encoding="utf-8") as arquivo:
        arquivo.write(texto)
    return caminho, texto


# ---------------------------------------------------------------------------
# Interface gráfica
# ---------------------------------------------------------------------------

class CanaverdeApp:
    """Janela principal do sistema, com uma aba para cada módulo."""

    def __init__(self, root):
        self.root = root
        self.root.title("Canaverde Materiais de Construção - Sistema PDV")
        # Abre maximizado para aproveitar a tela inteira (inclusive em
        # monitores de alta resolução, onde 1100x760 ficaria pequeno).
        largura = self.root.winfo_screenwidth()
        altura = self.root.winfo_screenheight()
        self.root.geometry(f"{largura}x{altura}+0+0")
        try:
            self.root.state("zoomed")  # Windows: janela maximizada
        except tk.TclError:
            pass
        self.root.minsize(980, 640)
        self.cart = []
        self._logo_imagem = None  # segura a referência da imagem da logo

        self._configurar_estilos()
        self._montar_cabecalho()

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        self.aba_dashboard = ttk.Frame(self.notebook)
        self.aba_pdv = ttk.Frame(self.notebook)
        self.aba_produtos = ttk.Frame(self.notebook)
        self.aba_vendas = ttk.Frame(self.notebook)
        self.aba_fiado = ttk.Frame(self.notebook)
        self.aba_taxas = ttk.Frame(self.notebook)

        self.notebook.add(self.aba_dashboard, text="📈 Dashboard")
        self.notebook.add(self.aba_pdv, text="🛒 PDV / Caixa")
        self.notebook.add(self.aba_produtos, text="📦 Produtos & Estoque")
        self.notebook.add(self.aba_vendas, text="🧾 Histórico de Vendas")
        self.notebook.add(self.aba_fiado, text="👥 Clientes / Fiado")
        self.notebook.add(self.aba_taxas, text="💳 Taxas de Cartão")

        self.setup_dashboard()
        self.setup_pdv()
        self.setup_produtos()
        self.setup_vendas()
        self.setup_fiado()
        self.setup_taxas()
        self.notebook.bind("<<NotebookTabChanged>>", self._ao_trocar_aba)
        self.notebook.select(self.aba_pdv)

    def _configurar_estilos(self):
        estilo = ttk.Style()
        try:
            estilo.theme_use("clam")
        except tk.TclError:
            pass
        estilo.configure("Treeview", rowheight=24, font=("Arial", 10))
        estilo.configure("Treeview.Heading", font=("Arial", 10, "bold"),
                         background=VERDE_ESCURO, foreground="white")
        estilo.map("Treeview.Heading",
                   background=[("active", VERDE)])
        estilo.configure("TNotebook.Tab", font=("Arial", 10, "bold"),
                         padding=(10, 6))

    def _montar_cabecalho(self):
        """Cabeçalho verde com a logo oficial (logo.png) ou desenho reserva."""
        cabecalho = tk.Frame(self.root, bg=VERDE_ESCURO, height=84)
        cabecalho.pack(fill=tk.X)
        cabecalho.pack_propagate(False)

        imagem = self._carregar_logo(altura=72)
        if imagem is not None:
            self._logo_imagem = imagem
            tk.Label(cabecalho, image=imagem, bg=VERDE_ESCURO).pack(
                side=tk.LEFT, padx=(12, 4), pady=6)
        else:
            self._desenhar_logo_reserva(cabecalho)

        textos = tk.Frame(cabecalho, bg=VERDE_ESCURO)
        textos.pack(side=tk.LEFT, padx=8)
        tk.Label(textos, text="CANAVERDE", font=("Arial", 20, "bold"),
                 fg="white", bg=VERDE_ESCURO).pack(anchor="w")
        tk.Label(textos, text="MATERIAIS DE CONSTRUÇÃO  •  Sistema PDV",
                 font=("Arial", 10, "bold"), fg=VERDE_CLARO,
                 bg=VERDE_ESCURO).pack(anchor="w")
        tk.Label(cabecalho, text="🛒 Caixa  •  📦 Estoque  •  📈 Dashboard",
                 font=("Arial", 10), fg="white", bg=VERDE_ESCURO).pack(
                     side=tk.RIGHT, padx=16)

    def _carregar_logo(self, altura=72):
        """Carrega logo.png redimensionada; None se não existir/não abrir."""
        if not os.path.exists(LOGO):
            return None
        try:
            from PIL import Image, ImageChops, ImageTk
            imagem = Image.open(LOGO).convert("RGBA")
            fundo = Image.new("RGBA", imagem.size, imagem.getpixel((0, 0)))
            caixa = ImageChops.difference(imagem, fundo).getbbox()
            if caixa:
                margem = 20
                caixa = (max(0, caixa[0] - margem), max(0, caixa[1] - margem),
                         min(imagem.width, caixa[2] + margem),
                         min(imagem.height, caixa[3] + margem))
                imagem = imagem.crop(caixa)
            proporcao = altura / imagem.height
            largura = max(1, int(imagem.width * proporcao))
            imagem = imagem.resize((largura, altura))
            return ImageTk.PhotoImage(imagem)
        except Exception:
            pass
        try:  # sem Pillow: o Tkinter lê PNG nativamente e reduz por inteiro
            imagem = tk.PhotoImage(file=LOGO)
            fator = max(1, imagem.height() // altura)
            return imagem.subsample(fator, fator)
        except Exception:
            return None

    def _desenhar_logo_reserva(self, pai):
        """Logo desenhada em Canvas (casinha + tijolos) se faltar logo.png."""
        canvas = tk.Canvas(pai, width=76, height=72, bg=VERDE_ESCURO,
                           highlightthickness=0)
        canvas.pack(side=tk.LEFT, padx=(12, 4), pady=6)
        canvas.create_polygon(8, 34, 38, 10, 68, 34, fill=VERDE_CLARO,
                              outline="")
        canvas.create_rectangle(16, 34, 60, 64, fill="white", outline="")
        for y in (42, 52):
            canvas.create_line(16, y, 60, y, fill=VERDE_ESCURO, width=2)
        for x in (30, 46):
            canvas.create_line(x, 34, x, 42, fill=VERDE_ESCURO, width=2)
            canvas.create_line(x - 7, 42, x - 7, 52, fill=VERDE_ESCURO,
                               width=2)
        canvas.create_rectangle(33, 52, 43, 64, fill=VERDE_ESCURO, outline="")

    def _ao_trocar_aba(self, event=None):
        """Atualiza dashboard/histórico/taxas sempre que a aba é aberta."""
        atual = self.notebook.select()
        if atual == str(self.aba_dashboard):
            self.desenhar_dashboard()
        elif atual == str(self.aba_vendas):
            self.atualizar_aba_vendas()
        elif atual == str(self.aba_taxas):
            self.atualizar_aba_taxas()

    @staticmethod
    def _zebrar(tree):
        """Alterna a cor das linhas da tabela para facilitar a leitura."""
        tree.tag_configure("par", background="white")
        tree.tag_configure("impar", background=VERDE_FUNDO)
        for indice, item in enumerate(tree.get_children()):
            tree.item(item, tags=("par" if indice % 2 == 0 else "impar",))

    @staticmethod
    def _larguras(tree, larguras):
        """Define a largura de cada coluna (senão o Tkinter corta a última)."""
        for coluna, largura in larguras.items():
            tree.column(coluna, width=largura, minwidth=50,
                        stretch=(largura >= 300))

    # -- Dashboard ------------------------------------------------------------

    def setup_dashboard(self):
        f = tk.Frame(self.aba_dashboard, padx=14, pady=12, bg="white")
        f.pack(fill=tk.BOTH, expand=True)
        topo = tk.Frame(f, bg="white")
        topo.pack(fill=tk.X)
        tk.Label(topo, text="📈 Dashboard de Vendas",
                 font=("Arial", 16, "bold"), fg=VERDE_ESCURO,
                 bg="white").pack(side=tk.LEFT)
        tk.Button(topo, text="🔄 Atualizar gráficos", bg=VERDE, fg="white",
                  font=("Arial", 10, "bold"),
                  command=self.desenhar_dashboard).pack(side=tk.RIGHT)
        self.lbl_dashboard_resumo = tk.Label(
            f, text="", font=("Arial", 11), fg="#37474F", bg="white")
        self.lbl_dashboard_resumo.pack(anchor="w", pady=(4, 8))
        self.canvas_dashboard = tk.Canvas(f, bg="white",
                                          highlightthickness=1,
                                          highlightbackground="#CFD8DC")
        self.canvas_dashboard.pack(fill=tk.BOTH, expand=True)
        self.canvas_dashboard.bind(
            "<Configure>", lambda e: self.desenhar_dashboard())

    def desenhar_dashboard(self):
        """Desenha os dois gráficos de barras em Canvas (sem matplotlib)."""
        if not hasattr(self, "canvas_dashboard"):
            return
        canvas = self.canvas_dashboard
        largura = max(canvas.winfo_width(), 600)
        altura = max(canvas.winfo_height(), 360)
        canvas.delete("all")

        por_pagamento = faturamento_por_pagamento(BANCO)
        ultimos_dias = vendas_ultimos_7_dias(BANCO)
        total = sum(v for _, v in por_pagamento)
        self.lbl_dashboard_resumo.config(
            text=f"Faturamento total registrado: {formatar_moeda(total)}"
                 f"   •   Últimos 7 dias: "
                 f"{formatar_moeda(sum(v for _, v in ultimos_dias))}")

        metade = largura // 2
        self._grafico_barras(
            canvas, 24, 16, metade - 36, altura - 40,
            "Faturamento por forma de pagamento", por_pagamento)
        self._grafico_barras(
            canvas, metade + 12, 16, largura - metade - 36, altura - 40,
            "Vendas dos últimos 7 dias", ultimos_dias)

    @staticmethod
    def _grafico_barras(canvas, x0, y0, largura, altura, titulo, dados):
        canvas.create_text(x0 + largura / 2, y0 + 10, text=titulo,
                           font=("Arial", 12, "bold"), fill=VERDE_ESCURO)
        topo, base = y0 + 44, y0 + altura - 52
        esquerda, direita = x0 + 72, x0 + largura - 8
        canvas.create_line(esquerda, base, direita, base, fill="#90A4AE")
        canvas.create_line(esquerda, topo, esquerda, base, fill="#90A4AE")
        if not dados or max(v for _, v in dados) <= 0:
            canvas.create_text(x0 + largura / 2, (topo + base) / 2,
                               text="Ainda não há vendas registradas.",
                               font=("Arial", 11), fill="#78909C")
            return
        maximo = max(v for _, v in dados)
        # Linhas de grade com valores do eixo Y.
        for fracao in (0.25, 0.5, 0.75, 1.0):
            y = base - (base - topo) * fracao
            canvas.create_line(esquerda, y, direita, y, fill="#ECEFF1")
            canvas.create_text(esquerda - 6, y, anchor="e",
                               text=formatar_moeda(maximo * fracao),
                               font=("Arial", 7), fill="#90A4AE")
        passo = (direita - esquerda) / len(dados)
        largura_barra = min(64, passo * 0.62)
        for i, (rotulo, valor) in enumerate(dados):
            centro = esquerda + passo * i + passo / 2
            altura_barra = (base - topo) * (valor / maximo) if maximo else 0
            cor = CORES_GRAFICO[i % len(CORES_GRAFICO)]
            canvas.create_rectangle(
                centro - largura_barra / 2, base - altura_barra,
                centro + largura_barra / 2, base, fill=cor, outline="")
            canvas.create_text(centro, base - altura_barra - 10,
                               text=formatar_moeda(valor),
                               font=("Arial", 8, "bold"), fill="#263238")
            canvas.create_text(centro, base + 14, text=str(rotulo),
                               font=("Arial", 8), fill="#37474F",
                               width=max(52, passo - 4))

    # -- PDV / Caixa ---------------------------------------------------------

    def setup_pdv(self):
        f_top = tk.Frame(self.aba_pdv, padx=10, pady=10)
        f_top.pack(fill=tk.X)

        tk.Label(f_top, text="Código / Produto:",
                 font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=5)
        self.ent_busca_pdv = tk.Entry(f_top, font=("Arial", 12), width=30)
        self.ent_busca_pdv.pack(side=tk.LEFT, padx=5)
        self.ent_busca_pdv.focus()
        self.ent_busca_pdv.bind("<Return>", self.adicionar_ao_carrinho_por_codigo)

        tk.Label(f_top, text="Qtd:", font=("Arial", 10, "bold")).pack(
            side=tk.LEFT, padx=5)
        self.ent_qtd_pdv = tk.Entry(f_top, font=("Arial", 12), width=6)
        self.ent_qtd_pdv.insert(0, "1")
        self.ent_qtd_pdv.pack(side=tk.LEFT, padx=5)

        tk.Button(f_top, text="➕ Adicionar", bg=VERDE, fg="white",
                  font=("Arial", 10, "bold"),
                  command=self.adicionar_ao_carrinho_por_codigo).pack(
                      side=tk.LEFT, padx=5)

        f_mid = tk.Frame(self.aba_pdv, padx=10)
        f_mid.pack(fill=tk.BOTH, expand=True)

        self.tree_pdv = ttk.Treeview(
            f_mid, columns=("ID", "Produto", "Qtd", "Unitário", "Subtotal"),
            show="headings")
        for coluna, titulo in [("ID", "ID"), ("Produto", "Nome do Produto"),
                               ("Qtd", "Qtd"), ("Unitário", "Preço Unit."),
                               ("Subtotal", "Subtotal")]:
            self.tree_pdv.heading(coluna, text=titulo)
        self._larguras(self.tree_pdv, {"ID": 60, "Produto": 380, "Qtd": 80,
                                       "Unitário": 140, "Subtotal": 140})
        self.tree_pdv.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        tk.Button(f_mid, text="🗑 Remover Item", bg=VERMELHO, fg="white",
                  font=("Arial", 10),
                  command=self.remover_item_carrinho).pack(
                      side=tk.RIGHT, anchor="n", padx=5)

        f_bottom = tk.Frame(self.aba_pdv, padx=10, pady=10, bg=VERDE_FUNDO)
        f_bottom.pack(fill=tk.X)

        self.lbl_total_pdv = tk.Label(
            f_bottom, text="TOTAL: R$ 0,00",
            font=("Arial", 18, "bold"), fg=VERDE_ESCURO, bg=VERDE_FUNDO)
        self.lbl_total_pdv.pack(side=tk.LEFT, padx=10)

        tk.Label(f_bottom, text="Desconto:", font=("Arial", 10, "bold"),
                 bg=VERDE_FUNDO).pack(side=tk.LEFT, padx=5)
        self.ent_desconto = tk.Entry(f_bottom, font=("Arial", 11), width=7)
        self.ent_desconto.insert(0, "0")
        self.ent_desconto.pack(side=tk.LEFT, padx=2)
        self.ent_desconto.bind("<KeyRelease>", lambda e: self.atualizar_total())
        self.tipo_desconto_var = tk.StringVar(value="R$")
        ttk.Combobox(f_bottom, textvariable=self.tipo_desconto_var,
                     values=["R$", "%"], state="readonly", width=4).pack(
                         side=tk.LEFT, padx=2)

        tk.Label(f_bottom, text="Pagamento:", font=("Arial", 10, "bold"),
                 bg=VERDE_FUNDO).pack(side=tk.LEFT, padx=5)
        self.forma_pag_var = tk.StringVar(value="Dinheiro")
        cb_pag = ttk.Combobox(
            f_bottom, textvariable=self.forma_pag_var,
            values=["Dinheiro", "Pix", "Cartão Débito",
                    "Cartão Crédito", "Fiado"],
            state="readonly", width=15)
        cb_pag.pack(side=tk.LEFT, padx=5)
        cb_pag.bind("<<ComboboxSelected>>", lambda e: self.atualizar_total())

        tk.Label(f_bottom, text="Parcelas:", font=("Arial", 10, "bold"),
                 bg=VERDE_FUNDO).pack(side=tk.LEFT, padx=5)
        self.parcelas_var = tk.StringVar(value="1x")
        self.cb_parcelas = ttk.Combobox(
            f_bottom, textvariable=self.parcelas_var,
            values=self._opcoes_parcelas(), state="readonly", width=6)
        self.cb_parcelas.pack(side=tk.LEFT, padx=5)
        self.cb_parcelas.bind("<<ComboboxSelected>>",
                              lambda e: self.atualizar_total())

        tk.Button(f_bottom, text="✅ Finalizar Venda", bg=AZUL, fg="white",
                  font=("Arial", 12, "bold"),
                  command=self.finalizar_venda).pack(side=tk.RIGHT, padx=5)

    def _opcoes_parcelas(self):
        """Lê as parcelas disponíveis da tabela de taxas."""
        with conectar() as conn:
            linhas = conn.execute(
                "SELECT parcelas FROM taxas_cartao ORDER BY parcelas").fetchall()
        return [f"{p[0]}x" for p in linhas] or ["1x"]

    def _coeficiente(self, parcelas):
        with conectar() as conn:
            linha = conn.execute(
                "SELECT coeficiente FROM taxas_cartao WHERE parcelas = ?",
                (parcelas,)).fetchone()
        return linha[0] if linha else 1.0

    def _totais(self):
        """Calcula subtotal, desconto e total conforme a forma de pagamento."""
        subtotal = sum(item["subtotal"] for item in self.cart)
        try:
            desconto_digitado = float(
                self.ent_desconto.get().strip().replace(",", ".") or 0)
        except ValueError:
            desconto_digitado = 0.0
        desconto = calcular_desconto(
            subtotal, desconto_digitado, self.tipo_desconto_var.get())
        total = subtotal - desconto
        parcelas = valor_parcela = None
        if self.forma_pag_var.get() == "Cartão Crédito" and total > 0:
            parcelas = int(self.parcelas_var.get().replace("x", ""))
            total = aplicar_parcelamento(total, self._coeficiente(parcelas))
            valor_parcela = round(total / parcelas, 2)
        return subtotal, desconto, total, parcelas, valor_parcela

    def atualizar_total(self):
        _, _, total, parcelas, valor_parcela = self._totais()
        texto = f"TOTAL: {formatar_moeda(total)}"
        if parcelas and parcelas > 1:
            texto += f"  ({parcelas}x de {formatar_moeda(valor_parcela)})"
        self.lbl_total_pdv.config(text=texto)

    def adicionar_ao_carrinho_por_codigo(self, event=None):
        busca = self.ent_busca_pdv.get().strip()
        try:
            qtd = float(self.ent_qtd_pdv.get().strip().replace(",", "."))
            if qtd <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror(
                "Erro", "Quantidade inválida! Digite um número maior que zero.")
            self.ent_qtd_pdv.delete(0, tk.END)
            self.ent_qtd_pdv.insert(0, "1")
            return
        if not busca:
            return

        resultados = buscar_produtos(BANCO, busca)
        if not resultados:
            messagebox.showwarning(
                "Aviso", "Produto não encontrado! Verifique o código ou nome.")
            return
        if len(resultados) > 1:
            self.abrir_seletor_produtos(resultados, qtd)
            return
        self.inserir_item_lista(resultados[0], qtd)

    def inserir_item_lista(self, prod, qtd):
        p_id, nome, preco, estoque = prod
        ja_no_carrinho = sum(i["qtd"] for i in self.cart if i["id"] == p_id)
        if ja_no_carrinho + qtd > (estoque or 0):
            messagebox.showwarning(
                "Estoque insuficiente",
                f"'{nome}' tem {estoque:g} em estoque e você tentou vender "
                f"{ja_no_carrinho + qtd:g}. Ajuste a quantidade.")
            return

        for item in self.cart:
            if item["id"] == p_id:
                item["qtd"] += qtd
                item["subtotal"] = item["qtd"] * item["preco"]
                break
        else:
            self.cart.append({"id": p_id, "nome": nome, "qtd": qtd,
                              "preco": preco, "subtotal": preco * qtd})

        self.atualizar_tabela_carrinho()
        self.ent_busca_pdv.delete(0, tk.END)
        self.ent_qtd_pdv.delete(0, tk.END)
        self.ent_qtd_pdv.insert(0, "1")
        self.ent_busca_pdv.focus()

    def abrir_seletor_produtos(self, resultados, qtd):
        top = tk.Toplevel(self.root)
        top.title("Selecione o Produto")
        top.geometry("420x250")
        tk.Label(top, text="Mais de um produto encontrado. Selecione:",
                 font=("Arial", 10, "bold")).pack(pady=5)
        listbox = tk.Listbox(top, font=("Arial", 10), width=52, height=8)
        listbox.pack(pady=5)
        for r in resultados:
            listbox.insert(
                tk.END,
                f"ID: {r[0]} | {r[1]} - {formatar_moeda(r[2])} (Est: {r[3]:g})")

        def confirmar():
            sel = listbox.curselection()
            if sel:
                produto = resultados[sel[0]]
                top.destroy()
                self.inserir_item_lista(produto, qtd)

        tk.Button(top, text="Confirmar Seleção", bg=VERDE, fg="white",
                  command=confirmar).pack(pady=5)

    def atualizar_tabela_carrinho(self):
        for i in self.tree_pdv.get_children():
            self.tree_pdv.delete(i)
        for item in self.cart:
            self.tree_pdv.insert("", tk.END, values=(
                item["id"], item["nome"], f"{item['qtd']:g}",
                formatar_moeda(item["preco"]),
                formatar_moeda(item["subtotal"])))
        self._zebrar(self.tree_pdv)
        self.atualizar_total()

    def remover_item_carrinho(self):
        selected = self.tree_pdv.selection()
        if not selected:
            return
        del self.cart[self.tree_pdv.index(selected[0])]
        self.atualizar_tabela_carrinho()

    def mostrar_qr_pix(self, total):
        """Mostra o QR Code Pix da imagem local, se ela existir."""
        if not os.path.exists(IMAGEM_PIX):
            messagebox.showinfo(
                "Pix",
                f"Total no Pix: {formatar_moeda(total)}\n\n"
                f"A imagem do QR Code ({IMAGEM_PIX}) não foi encontrada "
                "na pasta do sistema. Mostre o QR Code da loja ao cliente "
                "e confirme o recebimento para continuar.")
            return
        try:
            from PIL import Image, ImageTk
            imagem = Image.open(IMAGEM_PIX)
            imagem.thumbnail((320, 320))
            foto = ImageTk.PhotoImage(imagem)
        except Exception:
            messagebox.showinfo(
                "Pix",
                f"Total no Pix: {formatar_moeda(total)}\n\n"
                f"A imagem {IMAGEM_PIX} existe, mas não pôde ser exibida "
                "(instale o Pillow: pip install pillow). "
                "Mostre o QR Code ao cliente e confirme o recebimento.")
            return
        top = tk.Toplevel(self.root)
        top.title("Pagamento via Pix")
        tk.Label(top, text=f"Total: {formatar_moeda(total)}",
                 font=("Arial", 14, "bold")).pack(pady=10)
        rotulo = tk.Label(top, image=foto)
        rotulo.image = foto  # segura a referência para a imagem não sumir
        rotulo.pack(padx=10, pady=10)
        tk.Button(top, text="Fechar", command=top.destroy).pack(pady=10)
        self.root.wait_window(top)

    def finalizar_venda(self):
        if not self.cart:
            messagebox.showwarning("Aviso", "O carrinho está vazio!")
            return

        forma_pag = self.forma_pag_var.get()
        _, desconto, total, parcelas, valor_parcela = self._totais()
        cliente_fiado = data_vencimento = None

        if forma_pag == "Fiado":
            cliente_fiado, data_vencimento = self._pedir_cliente_fiado()
            if not cliente_fiado:
                return
        elif forma_pag == "Pix":
            self.mostrar_qr_pix(total)
            if not messagebox.askyesno(
                    "Pix", "O pagamento via Pix foi recebido?"):
                return

        forma_registrada = forma_pag
        if forma_pag == "Cartão Crédito" and parcelas:
            forma_registrada = f"Cartão Crédito {parcelas}x"

        try:
            venda_id = registrar_venda(
                BANCO, self.cart, forma_registrada, desconto=desconto,
                cliente_fiado=cliente_fiado,
                data_vencimento=data_vencimento,
                parcelas=parcelas, valor_parcela=valor_parcela)
        except EstoqueInsuficiente as erro:
            messagebox.showwarning("Estoque insuficiente", str(erro))
            return
        except Exception as erro:
            messagebox.showerror(
                "Erro de Banco de Dados", f"Erro ao salvar venda: {erro}")
            return

        # Notinha gerada e mostrada com botão de imprimir.
        caminho, _ = gerar_cupom_venda(BANCO, venda_id)
        self.mostrar_cupom(venda_id, caminho)
        self.cart = []
        self.ent_desconto.delete(0, tk.END)
        self.ent_desconto.insert(0, "0")
        self.atualizar_tabela_carrinho()
        self.atualizar_aba_produtos()
        self.atualizar_aba_vendas()

    def _pedir_cliente_fiado(self):
        """Janela para escolher o cliente do fiado e o vencimento."""
        with conectar() as conn:
            clientes = conn.execute(
                "SELECT nome FROM clientes ORDER BY nome").fetchall()
        nomes = [c[0] for c in clientes]
        if not nomes:
            messagebox.showerror(
                "Erro", "Nenhum cliente cadastrado para vendas fiado!")
            return None, None

        resultado = {}
        top = tk.Toplevel(self.root)
        top.title("Selecionar Cliente Fiado")
        top.geometry("300x200")
        tk.Label(top, text="Cliente:", font=("Arial", 10)).pack(pady=5)
        cb_cli = ttk.Combobox(top, values=nomes, state="readonly", width=25)
        cb_cli.pack(pady=5)
        tk.Label(top, text="Data de Vencimento (DD/MM/AAAA):",
                 font=("Arial", 10)).pack(pady=5)
        ent_venc = tk.Entry(top, width=20)
        ent_venc.pack(pady=5)

        def confirmar():
            if not cb_cli.get():
                messagebox.showwarning("Aviso", "Selecione o cliente.")
                return
            resultado["cliente"] = cb_cli.get()
            resultado["vencimento"] = ent_venc.get().strip() or None
            top.destroy()

        tk.Button(top, text="Confirmar", bg=VERDE, fg="white",
                  command=confirmar).pack(pady=10)
        self.root.wait_window(top)
        return resultado.get("cliente"), resultado.get("vencimento")

    # -- Produtos & Estoque ---------------------------------------------------

    def setup_produtos(self):
        f = tk.Frame(self.aba_produtos, padx=10, pady=10)
        f.pack(fill=tk.BOTH, expand=True)
        f_form = tk.LabelFrame(f, text="Gerenciar Produtos", padx=10, pady=10)
        f_form.pack(fill=tk.X, pady=5)

        campos = [("Cód. Barras:", 0, 0, 15), ("Nome:", 0, 2, 25),
                  ("Categoria:", 0, 4, 15), ("Preço Venda (R$):", 1, 0, 10),
                  ("Estoque:", 1, 2, 10)]
        entradas = []
        for rotulo, linha, coluna, largura in campos:
            tk.Label(f_form, text=rotulo).grid(
                row=linha, column=coluna, sticky="w")
            entrada = tk.Entry(f_form, width=largura)
            entrada.grid(row=linha, column=coluna + 1, padx=5, pady=2)
            entradas.append(entrada)
        (self.p_cod, self.p_nome, self.p_cat,
         self.p_preco, self.p_est) = entradas

        tk.Button(f_form, text="💾 Salvar Produto", bg=VERDE, fg="white",
                  command=self.salvar_produto).grid(
                      row=1, column=5, padx=5, pady=2)

        self.tree_prod = ttk.Treeview(
            f, columns=("ID", "Código", "Nome", "Categoria", "Preço", "Estoque"),
            show="headings")
        for coluna in ("ID", "Código", "Nome", "Categoria", "Preço", "Estoque"):
            self.tree_prod.heading(coluna, text=coluna)
        self._larguras(self.tree_prod, {"ID": 60, "Código": 140, "Nome": 380,
                                        "Categoria": 180, "Preço": 130,
                                        "Estoque": 110})
        self.tree_prod.pack(fill=tk.BOTH, expand=True, pady=5)
        self.atualizar_aba_produtos()

    def salvar_produto(self):
        try:
            preco = float(self.p_preco.get().strip().replace(",", "."))
            estoque = float(self.p_est.get().strip().replace(",", "."))
        except ValueError:
            messagebox.showerror(
                "Erro", "Verifique se Preço e Estoque são numéricos válidos.")
            return
        nome = self.p_nome.get().strip()
        if not nome:
            messagebox.showwarning("Aviso", "O nome do produto é obrigatório.")
            return

        salvar_produto_bd(BANCO, self.p_cod.get(), nome,
                          self.p_cat.get().strip(), preco, estoque)
        messagebox.showinfo("Sucesso", "Produto salvo com sucesso!")
        for entrada in (self.p_cod, self.p_nome, self.p_cat,
                        self.p_preco, self.p_est):
            entrada.delete(0, tk.END)
        self.atualizar_aba_produtos()

    def atualizar_aba_produtos(self):
        if not hasattr(self, "tree_prod"):
            return
        for i in self.tree_prod.get_children():
            self.tree_prod.delete(i)
        with conectar() as conn:
            linhas = conn.execute(
                "SELECT id, codigo_barras, nome, categoria, preco_venda, estoque"
                " FROM produtos ORDER BY nome").fetchall()
        for r in linhas:
            self.tree_prod.insert("", tk.END, values=(
                r[0], r[1] or "-", r[2], r[3] or "-",
                formatar_moeda(r[4] or 0), f"{(r[5] or 0):g}"))
        self._zebrar(self.tree_prod)

    # -- Histórico de Vendas --------------------------------------------------

    def setup_vendas(self):
        f = tk.Frame(self.aba_vendas, padx=10, pady=10)
        f.pack(fill=tk.BOTH, expand=True)
        self.tree_vendas = ttk.Treeview(
            f, columns=("ID", "Data/Hora", "Pagamento", "Total",
                        "Cliente Fiado", "Vencimento"), show="headings")
        for coluna in ("ID", "Data/Hora", "Pagamento", "Total",
                       "Cliente Fiado", "Vencimento"):
            self.tree_vendas.heading(coluna, text=coluna)
        self._larguras(self.tree_vendas, {"ID": 60, "Data/Hora": 180,
                                          "Pagamento": 200, "Total": 140,
                                          "Cliente Fiado": 300,
                                          "Vencimento": 140})
        self.tree_vendas.pack(fill=tk.BOTH, expand=True, pady=5)
        self.lbl_fat = tk.Label(
            f, text="Faturamento Total (Vendas): R$ 0,00",
            font=("Arial", 12, "bold"))
        self.lbl_fat.pack(anchor="w", pady=5)
        botoes = tk.Frame(f)
        botoes.pack(fill=tk.X, pady=6)
        tk.Button(botoes, text="📊 Gerar planilha de vendas", bg=VERDE,
                  fg="white", font=("Arial", 11, "bold"),
                  command=self.gerar_planilha).pack(side=tk.LEFT, padx=4)
        tk.Button(botoes, text="🖨 Imprimir notinha", bg=AZUL, fg="white",
                  font=("Arial", 11, "bold"),
                  command=self.imprimir_notinha_selecionada).pack(
                      side=tk.LEFT, padx=4)
        tk.Button(botoes, text="🔄 Atualizar", bg="#607D8B", fg="white",
                  font=("Arial", 11, "bold"),
                  command=self.atualizar_aba_vendas).pack(side=tk.LEFT, padx=4)
        tk.Label(botoes, text="Selecione uma venda (ou dê dois cliques nela)"
                              " para imprimir a notinha.",
                 font=("Arial", 9), fg="#607D8B").pack(side=tk.LEFT, padx=8)
        self.tree_vendas.bind(
            "<Double-1>", lambda e: self.imprimir_notinha_selecionada())
        self.atualizar_aba_vendas()

    def gerar_planilha(self):
        try:
            caminho, formato = gerar_planilha_vendas(BANCO)
        except Exception as erro:
            messagebox.showerror("Planilha", f"Erro ao gerar planilha: {erro}")
            return
        caminho_abs = os.path.abspath(caminho)
        if messagebox.askyesno(
                "Planilha gerada",
                f"Planilha de vendas gerada em {formato}:\n{caminho_abs}\n\n"
                "Quer abrir a pasta onde ela foi salva?"):
            abrir_pasta(caminho_abs)

    def imprimir_notinha_selecionada(self):
        selecionada = self.tree_vendas.selection()
        if not selecionada:
            messagebox.showwarning(
                "Imprimir notinha",
                "Selecione uma venda no histórico para imprimir a notinha.")
            return
        venda_id = self.tree_vendas.item(selecionada[0], "values")[0]
        caminho, _ = gerar_cupom_venda(BANCO, int(venda_id))
        self.mostrar_cupom(int(venda_id), caminho)

    def mostrar_cupom(self, venda_id, caminho):
        """Pré-visualização da notinha, com botões de imprimir e abrir."""
        with open(caminho, encoding="utf-8") as arquivo:
            texto = arquivo.read()
        top = tk.Toplevel(self.root)
        top.title(f"🧾 Notinha da venda nº {venda_id}")
        top.geometry("420x560")
        area = tk.Text(top, font=("Consolas", 11), wrap="none",
                       bg="#FFFDE7", padx=12, pady=12)
        area.insert("1.0", texto)
        area.config(state="disabled")
        area.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        def imprimir():
            if imprimir_cupom(texto):
                messagebox.showinfo("Imprimir notinha",
                                    "Notinha enviada para a impressora!")
            else:
                messagebox.showinfo(
                    "Imprimir notinha",
                    "Nenhuma impressora disponível aqui. A notinha foi salva"
                    f" em:\n{os.path.abspath(caminho)}\n\n"
                    "Vou abrir o arquivo para você imprimir pelo Bloco de"
                    " Notas (Ctrl+P), se quiser.")
                abrir_pasta(caminho)

        botoes = tk.Frame(top)
        botoes.pack(fill=tk.X, padx=10, pady=(0, 10))
        tk.Button(botoes, text="🖨 Imprimir notinha", bg=VERDE, fg="white",
                  font=("Arial", 11, "bold"), command=imprimir).pack(
                      side=tk.LEFT, padx=4)
        tk.Button(botoes, text="📁 Abrir pasta", bg="#607D8B", fg="white",
                  font=("Arial", 11, "bold"),
                  command=lambda: abrir_pasta(caminho)).pack(
                      side=tk.LEFT, padx=4)
        tk.Button(botoes, text="Fechar", font=("Arial", 11),
                  command=top.destroy).pack(side=tk.RIGHT, padx=4)

    def atualizar_aba_vendas(self):
        if not hasattr(self, "tree_vendas"):
            return
        for i in self.tree_vendas.get_children():
            self.tree_vendas.delete(i)
        with conectar() as conn:
            linhas = conn.execute(
                "SELECT id, data_hora, forma_pagamento, total_final,"
                " cliente_fiado, data_vencimento FROM vendas"
                " ORDER BY id DESC").fetchall()
        total_geral = 0
        for r in linhas:
            self.tree_vendas.insert("", tk.END, values=(
                r[0], r[1], r[2], formatar_moeda(r[3] or 0),
                r[4] or "-", r[5] or "-"))
            if not (r[2] or "").startswith("Fiado"):
                total_geral += r[3] or 0
        self._zebrar(self.tree_vendas)
        self.lbl_fat.config(
            text=f"Faturamento Total (Vendas): {formatar_moeda(total_geral)}")

    # -- Clientes / Fiado ------------------------------------------------------

    def setup_fiado(self):
        f = tk.Frame(self.aba_fiado, padx=10, pady=10)
        f.pack(fill=tk.BOTH, expand=True)
        tk.Label(f, text="Controle de Clientes e Crediário (Fiado)",
                 font=("Arial", 12, "bold"), fg=VERMELHO).pack(
                     anchor="w", pady=5)
        f_cad = tk.Frame(f)
        f_cad.pack(fill=tk.X, pady=5)
        tk.Label(f_cad, text="Nome:").pack(side=tk.LEFT)
        self.cli_nome = tk.Entry(f_cad, width=20)
        self.cli_nome.pack(side=tk.LEFT, padx=5)
        tk.Label(f_cad, text="Telefone:").pack(side=tk.LEFT)
        self.cli_tel = tk.Entry(f_cad, width=15)
        self.cli_tel.pack(side=tk.LEFT, padx=5)
        tk.Label(f_cad, text="Documento:").pack(side=tk.LEFT)
        self.cli_doc = tk.Entry(f_cad, width=15)
        self.cli_doc.pack(side=tk.LEFT, padx=5)
        tk.Button(f_cad, text="➕ Cadastrar Cliente", bg=VERDE, fg="white",
                  command=self.cadastrar_cliente).pack(side=tk.LEFT, padx=10)

        self.tree_fiado = ttk.Treeview(
            f, columns=("ID", "Nome", "Telefone", "Documento"), show="headings")
        for coluna in ("ID", "Nome", "Telefone", "Documento"):
            self.tree_fiado.heading(coluna, text=coluna)
        self._larguras(self.tree_fiado, {"ID": 60, "Nome": 380,
                                         "Telefone": 200, "Documento": 220})
        self.tree_fiado.pack(fill=tk.BOTH, expand=True, pady=5)
        self.atualizar_aba_fiado()

    def cadastrar_cliente(self):
        nome = self.cli_nome.get().strip()
        if not nome:
            messagebox.showwarning("Aviso", "O nome do cliente é obrigatório.")
            return
        with conectar() as conn:
            conn.execute(
                "INSERT INTO clientes (nome, telefone, documento)"
                " VALUES (?, ?, ?)",
                (nome, self.cli_tel.get().strip(), self.cli_doc.get().strip()))
            conn.commit()
        messagebox.showinfo("Sucesso", "Cliente cadastrado com sucesso!")
        for entrada in (self.cli_nome, self.cli_tel, self.cli_doc):
            entrada.delete(0, tk.END)
        self.atualizar_aba_fiado()

    def atualizar_aba_fiado(self):
        if not hasattr(self, "tree_fiado"):
            return
        for i in self.tree_fiado.get_children():
            self.tree_fiado.delete(i)
        with conectar() as conn:
            linhas = conn.execute(
                "SELECT id, nome, telefone, documento FROM clientes"
                " ORDER BY nome ASC").fetchall()
        for r in linhas:
            self.tree_fiado.insert("", tk.END, values=r)
        self._zebrar(self.tree_fiado)

    # -- Taxas de Cartão --------------------------------------------------------

    def setup_taxas(self):
        f = tk.Frame(self.aba_taxas, padx=15, pady=15)
        f.pack(fill=tk.BOTH, expand=True)
        tk.Label(f, text="💳 Taxas de Cartão — editar coeficientes",
                 font=("Arial", 13, "bold"), fg=VERDE_ESCURO).pack(
                     anchor="w", pady=5)
        tk.Label(
            f, text="Selecione uma faixa para editar, ou digite parcelas e"
                    " coeficiente novos e clique em Salvar. O PDV passa a"
                    " usar os valores atualizados na hora.",
            font=("Arial", 9), fg="#607D8B").pack(anchor="w", pady=(0, 8))

        formulario = tk.LabelFrame(f, text="Faixa de parcelamento",
                                   padx=10, pady=10)
        formulario.pack(fill=tk.X, pady=5)
        tk.Label(formulario, text="Parcelas (1 a 24):").pack(side=tk.LEFT)
        self.taxa_parcelas = tk.Entry(formulario, width=8,
                                      font=("Arial", 11))
        self.taxa_parcelas.pack(side=tk.LEFT, padx=5)
        tk.Label(formulario, text="Coeficiente (ex.: 1,06):").pack(
            side=tk.LEFT, padx=(10, 0))
        self.taxa_coeficiente = tk.Entry(formulario, width=10,
                                         font=("Arial", 11))
        self.taxa_coeficiente.pack(side=tk.LEFT, padx=5)
        tk.Button(formulario, text="💾 Salvar taxa", bg=VERDE, fg="white",
                  font=("Arial", 10, "bold"),
                  command=self.salvar_taxa_tela).pack(side=tk.LEFT, padx=8)
        tk.Button(formulario, text="🗑 Excluir faixa selecionada",
                  bg=VERMELHO, fg="white", font=("Arial", 10, "bold"),
                  command=self.excluir_taxa_tela).pack(side=tk.LEFT, padx=4)

        self.tree_taxas = ttk.Treeview(
            f, columns=("Parcelas", "Coeficiente", "Taxa"),
            show="headings")
        self.tree_taxas.heading("Parcelas", text="Qtd Parcelas")
        self.tree_taxas.heading("Coeficiente",
                                text="Coeficiente Multiplicador")
        self.tree_taxas.heading("Taxa", text="Taxa aproximada")
        self._larguras(self.tree_taxas, {"Parcelas": 220, "Coeficiente": 380,
                                         "Taxa": 260})
        self.tree_taxas.pack(fill=tk.BOTH, expand=True, pady=5)
        self.tree_taxas.bind("<<TreeviewSelect>>", self._taxa_selecionada)
        self.atualizar_aba_taxas()

    def atualizar_aba_taxas(self):
        if not hasattr(self, "tree_taxas"):
            return
        for i in self.tree_taxas.get_children():
            self.tree_taxas.delete(i)
        for parcelas, coeficiente in listar_taxas(BANCO):
            self.tree_taxas.insert("", tk.END, values=(
                f"{parcelas}x", f"{coeficiente:.4f}".replace(".", ","),
                f"{(coeficiente - 1) * 100:.1f}%".replace(".", ",")))
        self._zebrar(self.tree_taxas)

    def _taxa_selecionada(self, event=None):
        selecionada = self.tree_taxas.selection()
        if not selecionada:
            return
        valores = self.tree_taxas.item(selecionada[0], "values")
        self.taxa_parcelas.delete(0, tk.END)
        self.taxa_parcelas.insert(0, str(valores[0]).replace("x", ""))
        self.taxa_coeficiente.delete(0, tk.END)
        self.taxa_coeficiente.insert(0, str(valores[1]))

    def _atualizar_opcoes_parcelas_pdv(self):
        """Recarrega as parcelas do PDV depois de editar as taxas."""
        atual = self.parcelas_var.get()
        opcoes = self._opcoes_parcelas()
        self.cb_parcelas.config(values=opcoes)
        self.parcelas_var.set(atual if atual in opcoes else opcoes[0])
        self.atualizar_total()

    def salvar_taxa_tela(self):
        try:
            parcelas, coeficiente = salvar_taxa(
                BANCO, self.taxa_parcelas.get().strip(),
                self.taxa_coeficiente.get().strip())
        except ValueError as erro:
            messagebox.showerror("Taxa inválida", str(erro))
            return
        self.atualizar_aba_taxas()
        self._atualizar_opcoes_parcelas_pdv()
        messagebox.showinfo(
            "Sucesso",
            f"Taxa de {parcelas}x salva com coeficiente "
            f"{coeficiente:.4f}. O PDV já está usando o valor novo.")

    def excluir_taxa_tela(self):
        selecionada = self.tree_taxas.selection()
        parcelas_texto = self.taxa_parcelas.get().strip()
        if selecionada:
            parcelas_texto = str(
                self.tree_taxas.item(selecionada[0], "values")[0]
            ).replace("x", "")
        if not parcelas_texto.isdigit():
            messagebox.showwarning(
                "Excluir taxa", "Selecione uma faixa para excluir.")
            return
        if not messagebox.askyesno(
                "Excluir taxa",
                f"Excluir a faixa de {parcelas_texto}x das taxas de cartão?"):
            return
        if excluir_taxa(BANCO, int(parcelas_texto)):
            self.atualizar_aba_taxas()
            self._atualizar_opcoes_parcelas_pdv()
            messagebox.showinfo("Sucesso", "Faixa de taxa excluída.")


if __name__ == "__main__":
    inicializar_bd()
    root = tk.Tk()
    app = CanaverdeApp(root)
    root.mainloop()
