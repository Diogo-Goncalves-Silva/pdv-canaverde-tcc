"""Prepara os dados de exemplo para a gravação do vídeo do TCC.

Uso (na mesma pasta do loja_melhorado.py):
    python preparar_dados_exemplo.py

Cadastra os 5 produtos e o cliente do roteiro do vídeo de uma vez,
sem precisar digitar um por um. Pode rodar mais de uma vez: os
produtos são atualizados pelo código de barras (não duplicam) e o
cliente só é criado se ainda não existir.

O produto Argamassa (7891006) NÃO é cadastrado aqui de propósito:
ele é o que você cadastra ao vivo no vídeo, no bloco 0:30-1:15.
"""

import sqlite3

from loja_melhorado import BANCO, inicializar_bd, salvar_produto_bd

PRODUTOS = [
    # código, nome, categoria, preço de venda, estoque
    ("7891001", "Cimento CP-II 50kg", "Cimento", 38.90, 100),
    ("7891002", "Areia Lavada m³", "Agregados", 120.00, 15),
    ("7891003", "Tijolo Baiano (milheiro)", "Alvenaria", 850.00, 20),
    ("7891004", "Tinta Acrílica Branca 18L", "Pintura", 289.90, 12),
    ("7891005", "Vergalhão CA-50 10mm", "Ferro", 54.90, 200),
]

CLIENTE = ("José da Silva", "(11) 99999-0000", "123.456.789-00")


def main():
    inicializar_bd(BANCO)

    for codigo, nome, categoria, preco, estoque in PRODUTOS:
        salvar_produto_bd(BANCO, codigo, nome, categoria, preco, estoque)
        print(f"Produto pronto: {codigo} - {nome}")

    conn = sqlite3.connect(BANCO)
    try:
        existe = conn.execute(
            "SELECT COUNT(*) FROM clientes WHERE nome = ?", (CLIENTE[0],)
        ).fetchone()[0]
        if existe:
            print(f"Cliente já existia: {CLIENTE[0]}")
        else:
            conn.execute(
                "INSERT INTO clientes (nome, telefone, documento)"
                " VALUES (?, ?, ?)",
                CLIENTE,
            )
            conn.commit()
            print(f"Cliente cadastrado: {CLIENTE[0]}")
    finally:
        conn.close()

    print()
    print("Pronto! Agora é só abrir o sistema:")
    print("    python loja_melhorado.py")
    print("Lembrete: deixe a logo.png e a qrplus-pix.jpg na mesma pasta.")


if __name__ == "__main__":
    main()
