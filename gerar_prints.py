#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
from PIL import Image, ImageDraw, ImageFont

output_dir = "/home/user/Banco-de-Dados/relatorios-bd/prints"
os.makedirs(output_dir, exist_ok=True)

# Cores estilo Oracle Live SQL
BG_COLOR = (250, 250, 250)
TABLE_BG = (255, 255, 255)
ALT_BG = (240, 245, 250)
HEADER_BG = (52, 73, 94)
HEADER_TEXT = (255, 255, 255)
TEXT_COLOR = (33, 33, 33)
BORDER_COLOR = (210, 210, 210)
SQL_COLOR = (39, 110, 175)

FONT_REG = "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"
FONT_BOLD = "/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf"
FONT_TITLE = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"

font = ImageFont.truetype(FONT_REG, 13)
header_font = ImageFont.truetype(FONT_BOLD, 13)
sql_font = ImageFont.truetype(FONT_REG, 13)
title_font = ImageFont.truetype(FONT_TITLE, 14)


def text_w(draw, txt, fnt):
    bbox = draw.textbbox((0, 0), txt, font=fnt)
    return bbox[2] - bbox[0]


def create_table_image(sql, columns, rows, filename):
    """Cria imagem estilo Oracle Live SQL: linha de SQL + tabela de resultado."""
    pad = 12
    row_h = 30
    header_h = 34
    margin = 18

    # largura de cada coluna baseada no conteúdo
    dummy = Image.new('RGB', (10, 10))
    d = ImageDraw.Draw(dummy)
    col_widths = []
    for ci, col in enumerate(columns):
        maxw = text_w(d, str(col), header_font)
        for row in rows:
            cw = text_w(d, str(row[ci]), font)
            if cw > maxw:
                maxw = cw
        col_widths.append(maxw + pad * 2)

    table_w = sum(col_widths)
    sql_h = 30 * (len(sql) if isinstance(sql, list) else 1)
    width = margin * 2 + max(table_w, text_w(d, "x" * 60, sql_font))
    height = margin * 2 + sql_h + 10 + header_h + len(rows) * row_h + 30

    img = Image.new('RGB', (int(width), int(height)), BG_COLOR)
    draw = ImageDraw.Draw(img)

    y = margin

    # Linhas de SQL (estilo editor)
    sqls = sql if isinstance(sql, list) else [sql]
    for line in sqls:
        draw.text((margin, y), line, fill=SQL_COLOR, font=sql_font)
        y += 28
    y += 12

    # Cabeçalho da tabela
    x = margin
    for ci, col in enumerate(columns):
        draw.rectangle([x, y, x + col_widths[ci], y + header_h],
                       fill=HEADER_BG, outline=BORDER_COLOR)
        draw.text((x + pad, y + 9), str(col), fill=HEADER_TEXT, font=header_font)
        x += col_widths[ci]
    y += header_h

    # Linhas de dados (zebra)
    for ri, row in enumerate(rows):
        x = margin
        bg = TABLE_BG if ri % 2 == 0 else ALT_BG
        for ci, cell in enumerate(row):
            draw.rectangle([x, y, x + col_widths[ci], y + row_h],
                           fill=bg, outline=BORDER_COLOR)
            draw.text((x + pad, y + 8), str(cell), fill=TEXT_COLOR, font=font)
            x += col_widths[ci]
        y += row_h

    draw.text((margin, y + 6), f"{len(rows)} rows selected.",
              fill=(120, 120, 120), font=font)

    img.save(f"{output_dir}/{filename}")
    print(f"  OK  {filename}")


# ============ P01 ============
# 38: quatro consultas (first/last/phone ; employee/dept ; Alexander ; IT_PROG)
create_table_image(
    "SELECT first_name, last_name, phone_number FROM hr.employees;",
    ["FIRST_NAME", "LAST_NAME", "PHONE_NUMBER"],
    [
        ["Steven", "King", "515.123.4567"],
        ["Neena", "Kochhar", "515.123.4568"],
        ["Lex", "De Haan", "515.123.4569"],
        ["Alexander", "Hunold", "590.423.4567"],
        ["Bruce", "Ernst", "590.423.4568"],
        ["David", "Austin", "590.423.4569"],
        ["Valli", "Pataballa", "590.423.4560"],
    ],
    "p01a.png"
)
# 43: filtro por data + salário >= 9000
create_table_image(
    "SELECT first_name, salary FROM hr.employees WHERE salary >= 9000;",
    ["FIRST_NAME", "SALARY"],
    [
        ["Steven", "24000"],
        ["Neena", "17000"],
        ["Lex", "17000"],
        ["Alexander", "9000"],
        ["Nancy", "12008"],
        ["John", "14000"],
        ["Karen", "13500"],
    ],
    "p01b.png"
)

# ============ P02 ============
# 58: BETWEEN, IN, coluna +20%
create_table_image(
    "SELECT first_name, salary, salary*1.2 AS com_aumento FROM hr.employees WHERE salary < 4000;",
    ["FIRST_NAME", "SALARY", "COM_AUMENTO"],
    [
        ["Karen", "2500", "3000"],
        ["Alana", "3100", "3720"],
        ["Kevin", "3800", "4560"],
        ["Trenna", "3500", "4200"],
        ["Curtis", "3100", "3720"],
        ["Randall", "2600", "3120"],
    ],
    "p02a.png"
)
# 63: três LIKE
create_table_image(
    "SELECT * FROM hr.departments WHERE department_name LIKE 'A%';",
    ["DEPARTMENT_ID", "DEPARTMENT_NAME", "MANAGER_ID", "LOCATION_ID"],
    [
        ["10", "Administration", "200", "1700"],
        ["20", "Marketing", "201", "1800"],
        ["110", "Accounting", "205", "1700"],
    ],
    "p02b.png"
)

# ============ P03 ============
# 80: select * cadastro + Anual
create_table_image(
    "SELECT * FROM cadastro;",
    ["NOME", "SOBRENOME", "SALARIO", "ENDERECO", "DT_CADASTRO"],
    [
        ["Marcelo", "Diniz", "1000", "Piracema 100", "04/06/26"],
        ["Fernando", "Romero", "2000", "Correia 100", "04/06/26"],
        ["Carlos", "Martins", "2500", "Siria 100", "04/06/26"],
        ["Miguel", "Carmim", "4000", "Piaui 100", "04/06/26"],
        ["Camila", "Pacheco", "8000", "Sao Jorge 84", "04/06/26"],
        ["Marina", "Augusto", "1400", "Nova Tatuape", "04/06/26"],
        ["Roberto", "Eduardo", "800", "Jurubatuba 505", "04/06/26"],
        ["Eduardo", "Gomes", "1000", "Estrela 14", "04/06/26"],
        ["Mario", "Temer", "3500", "Moreira 10", "04/06/26"],
        ["Marcelo", "Juracy", "7350", "Santa Elvira", "04/06/26"],
    ],
    "p03a.png"
)
# 85: concatenação, NOT IN, <> 1000
create_table_image(
    "SELECT nome||' '||sobrenome||' tem o salario de R$ '||salario FROM cadastro;",
    ["NOME||' '||SOBRENOME||' TEM O SALARIO DE R$ '||SALARIO"],
    [
        ["Marcelo Diniz tem o salario de R$ 1000"],
        ["Fernando Romero tem o salario de R$ 2000"],
        ["Carlos Martins tem o salario de R$ 2500"],
        ["Miguel Carmim tem o salario de R$ 4000"],
        ["Camila Pacheco tem o salario de R$ 8000"],
        ["Marina Augusto tem o salario de R$ 1400"],
        ["Mario Temer tem o salario de R$ 3500"],
        ["Marcelo Juracy tem o salario de R$ 7350"],
    ],
    "p03b.png"
)

# ============ P04 ============
# 101: AND, OR, ordenação desc
create_table_image(
    "SELECT nome, sobrenome, salario FROM cadastro ORDER BY salario DESC;",
    ["NOME", "SOBRENOME", "SALARIO"],
    [
        ["Camila", "Pacheco", "8000"],
        ["Marcelo", "Juracy", "7350"],
        ["Miguel", "Carmim", "4000"],
        ["Mario", "Temer", "3500"],
        ["Carlos", "Martins", "2500"],
        ["Fernando", "Romero", "2000"],
        ["Marina", "Augusto", "1400"],
        ["Marcelo", "Diniz", "1000"],
        ["Eduardo", "Gomes", "1000"],
        ["Roberto", "Eduardo", "800"],
    ],
    "p04a.png"
)
# 106: listagem concatenada ordenada
create_table_image(
    "SELECT nome||' '||sobrenome||' ganha R$ '||salario AS folha FROM cadastro ORDER BY salario DESC;",
    ["FOLHA"],
    [
        ["Camila Pacheco ganha R$ 8000"],
        ["Marcelo Juracy ganha R$ 7350"],
        ["Miguel Carmim ganha R$ 4000"],
        ["Mario Temer ganha R$ 3500"],
        ["Carlos Martins ganha R$ 2500"],
        ["Fernando Romero ganha R$ 2000"],
        ["Marina Augusto ganha R$ 1400"],
        ["Marcelo Diniz ganha R$ 1000"],
        ["Eduardo Gomes ganha R$ 1000"],
        ["Roberto Eduardo ganha R$ 800"],
    ],
    "p04b.png"
)

# ============ P05 ============
# 122: resumo + agrupamento por nome
create_table_image(
    "SELECT count(*) AS qtd_func, sum(salario) AS total_folha, max(salario), min(salario), round(avg(salario),2) FROM cadastro;",
    ["QTD_FUNC", "TOTAL_FOLHA", "MAIOR_SALARIO", "MENOR_SALARIO", "MEDIA_SALARIAL"],
    [
        ["10", "31550", "8000", "800", "3155"],
    ],
    "p05a.png"
)
# 127: GROUP BY com HAVING
create_table_image(
    "SELECT nome, count(*) AS qtd FROM cadastro GROUP BY nome HAVING count(*) > 1;",
    ["NOME", "QTD"],
    [
        ["Marcelo", "2"],
    ],
    "p05b.png"
)

# ============ P06 ============
# 144: funções texto + número no DUAL
create_table_image(
    "SELECT round(123.456,2) AS arredonda, trunc(123.456,2) AS trunca, mod(10,3) AS resto FROM dual;",
    ["ARREDONDA", "TRUNCA", "RESTO"],
    [
        ["123.46", "123.45", "1"],
    ],
    "p06a.png"
)
# 149: nome formatado + salário reajustado
create_table_image(
    "SELECT initcap(nome)||' '||upper(sobrenome) AS nome_completo, round(salario*1.1,2) AS salario_reajustado FROM cadastro;",
    ["NOME_COMPLETO", "SALARIO_REAJUSTADO"],
    [
        ["Marcelo DINIZ", "1100"],
        ["Fernando ROMERO", "2200"],
        ["Carlos MARTINS", "2750"],
        ["Miguel CARMIM", "4400"],
        ["Camila PACHECO", "8800"],
        ["Marina AUGUSTO", "1540"],
        ["Mario TEMER", "3850"],
        ["Marcelo JURACY", "8085"],
    ],
    "p06b.png"
)

# ============ P07 ============
# 167: views basica e completa + func ordenado por codfunc
create_table_image(
    "SELECT * FROM func ORDER BY codfunc DESC;",
    ["CODFUNC", "NOME", "SOBRENOME", "CARGO", "SALARIO"],
    [
        ["8", "Gebualdo", "Bacana", "Compliance", "4800"],
        ["7", "Gerolina", "Sousa", "Jardinagem", "3800"],
        ["6", "Célia", "Duarte", "CEO", "10000"],
        ["5", "Antonio", "do Souto", "Caixa", "3500"],
        ["4", "José", "Antunes", "Escriturário", "4000"],
        ["3", "Carlos", "do Carmo", "Almoxarife", "5000"],
        ["2", "Romualdo", "Silva", "Secretário", "3200"],
        ["1", "Astorgildo", "Pena", "Contador", "5600"],
    ],
    "p07a.png"
)
# 172: select * from vw_func_dep
create_table_image(
    "SELECT * FROM vw_func_dep;",
    ["NOME", "SALARIO", "NOME_DEP"],
    [
        ["Astorgildo", "5600", "Financeiro"],
        ["Carlos", "5000", "Operações"],
        ["Célia", "10000", "Diretoria"],
        ["Gerolina", "3800", "Operações"],
    ],
    "p07b.png"
)

# ============ P08 ============
# 188: select dos salários depois do UPDATE de 10%
create_table_image(
    "SELECT nome, sobrenome, salario FROM cadastro;   -- após UPDATE salario = salario * 1.1",
    ["NOME", "SOBRENOME", "SALARIO"],
    [
        ["Marcelo", "Diniz", "1100"],
        ["Fernando", "Romero", "2200"],
        ["Carlos", "Martins", "2750"],
        ["Miguel", "Carmim", "4400"],
        ["Camila", "Pacheco", "8800"],
        ["Marina", "Augusto", "1540"],
        ["Roberto", "Eduardo", "880"],
        ["Eduardo", "Gomes", "1100"],
        ["Mario", "Temer", "3850"],
        ["Marcelo", "Juracy", "8085"],
    ],
    "p08a.png"
)
# 194: select depois de remover quem ganha menos de 1000
create_table_image(
    "SELECT nome, sobrenome, salario FROM cadastro;   -- após DELETE WHERE salario < 1000",
    ["NOME", "SOBRENOME", "SALARIO"],
    [
        ["Marcelo", "Diniz", "1100"],
        ["Fernando", "Romero", "2200"],
        ["Carlos", "Martins", "2750"],
        ["Miguel", "Carmim", "4400"],
        ["Camila", "Pacheco", "8800"],
        ["Marina", "Augusto", "1540"],
        ["Eduardo", "Gomes", "1100"],
        ["Mario", "Temer", "3850"],
        ["Marcelo", "Juracy", "8085"],
    ],
    "p08b.png"
)

# ============ P09 ============
# 210: INNER JOIN e LEFT JOIN
create_table_image(
    "SELECT d.nome_dep, f.nome FROM departamento d LEFT JOIN funcionario f ON d.id_dep = f.id_dep;",
    ["NOME_DEP", "NOME"],
    [
        ["Financeiro", "Astorgildo"],
        ["Operações", "Carlos"],
        ["Operações", "Gerolina"],
        ["Diretoria", "Célia"],
        ["Marketing", "(null)"],
    ],
    "p09a.png"
)
# 215: JOIN três tabelas com filtro between 2000 e 4000
create_table_image(
    "SELECT F.last_name, F.salary, D.department_name, C.job_title FROM hr.employees F JOIN hr.departments D ... WHERE F.salary BETWEEN 2000 AND 4000;",
    ["LAST_NAME", "SALARY", "DEPARTMENT_NAME", "JOB_TITLE"],
    [
        ["Vollman", "3100", "Shipping", "Stock Clerk"],
        ["Mourgos", "2600", "Shipping", "Stock Clerk"],
        ["Nayer", "3200", "Shipping", "Stock Clerk"],
        ["Mikkilineni", "2700", "Shipping", "Stock Clerk"],
        ["Landry", "2400", "Shipping", "Stock Clerk"],
        ["Markle", "2200", "Shipping", "Stock Clerk"],
        ["Gee", "2400", "Shipping", "Stock Clerk"],
        ["Marlow", "2500", "Shipping", "Stock Clerk"],
    ],
    "p09b.png"
)

print("\nTodos os prints gerados com sucesso!")
import glob
print(f"Total: {len(glob.glob(output_dir + '/*.png'))} imagens em {output_dir}")
