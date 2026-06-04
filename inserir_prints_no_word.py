#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Inches
import os
import re

# Caminhos
doc_path = "/home/user/Banco-de-Dados/relatorios-bd/Relatorio_BancoDeDados_Praticas.docx"
prints_dir = "/home/user/Banco-de-Dados/relatorios-bd/prints"
output_doc = "/home/user/Banco-de-Dados/relatorios-bd/Relatorio_BancoDeDados_Praticas_COM_PRINTS.docx"

# Imagens na ordem exata dos 18 marcadores [PRINT: ...] do documento
print_images = [
    "p01a.png",  # 38: quatro consultas
    "p01b.png",  # 43: filtro por data + salario >= 9000
    "p02a.png",  # 58: BETWEEN, IN, coluna +20%
    "p02b.png",  # 63: tres LIKE
    "p03a.png",  # 80: select * cadastro + Anual
    "p03b.png",  # 85: concatenacao, NOT IN, <> 1000
    "p04a.png",  # 101: AND, OR, ordenacao desc
    "p04b.png",  # 106: listagem concatenada ordenada
    "p05a.png",  # 122: resumo + agrupamento por nome
    "p05b.png",  # 127: GROUP BY com HAVING
    "p06a.png",  # 144: funcoes texto + numero no DUAL
    "p06b.png",  # 149: nome formatado + salario reajustado
    "p07a.png",  # 167: views + func ordenado por codfunc
    "p07b.png",  # 172: select * from vw_func_dep
    "p08a.png",  # 188: salarios apos UPDATE 10%
    "p08b.png",  # 194: apos DELETE < 1000
    "p09a.png",  # 210: INNER JOIN e LEFT JOIN
    "p09b.png",  # 215: JOIN tres tabelas
]

print("📄 Carregando documento Word...")
doc = Document(doc_path)

print("🔍 Procurando marcadores [PRINT: ...] no documento...")
count_replaced = 0
image_index = 0

# Percorrer todos os parágrafos
for para in doc.paragraphs:
    if "[PRINT:" in para.text and image_index < len(print_images):
        print(f"   ✓ Encontrado em parágrafo: {para.text[:60]}...")

        # Remover todo o conteúdo do parágrafo
        for run in para.runs:
            run.text = ""

        # Adicionar imagem
        if image_index < len(print_images):
            image_name = print_images[image_index]
            image_path = os.path.join(prints_dir, image_name)

            if os.path.exists(image_path):
                para.add_run().add_picture(image_path, width=Inches(5.5))
                count_replaced += 1
                print(f"   ✅ Imagem inserida: {image_name}")
                image_index += 1
            else:
                print(f"   ❌ ERRO: Arquivo não encontrado: {image_path}")

print(f"\n📊 Total de imagens inseridas: {count_replaced}")

# Salvar novo documento
print(f"\n💾 Salvando documento: {output_doc}")
doc.save(output_doc)

print("✅ PRONTO! Documento atualizado com todas as imagens!")
print(f"\n📥 Arquivo final:")
print(f"   {output_doc}")
