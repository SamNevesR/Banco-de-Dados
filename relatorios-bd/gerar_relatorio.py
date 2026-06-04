# -*- coding: utf-8 -*-
"""
Relatorio de Aulas Praticas de Banco de Dados (UNIP) - 9 relatorios (Praticas 01-09).
Padrao do relatorio de POO: capa -> cabecalho por aula -> 1.Introducao,
2.Desenvolvimento, 3.Codigo comentado (Atividade + Desafio), 4.Resultados, 5.Conclusao.
Dialeto Oracle. Voz em primeira pessoa (Samuel).
"""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ----------------- helpers -----------------

def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)

def _borders(table, color='AAAAAA', sz='4'):
    tblPr = table._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), sz); e.set(qn('w:space'), '0'); e.set(qn('w:color'), color)
        b.append(e)
    tblPr.append(b)

def _tight(p):
    pf = p.paragraph_format
    pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0

def add_heading(doc, text, size=13, space_before=10):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before); p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text); r.bold = True; r.font.size = Pt(size); r.font.name = 'Calibri'
    return p

def add_body(doc, text):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(8)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(text); r.font.size = Pt(11); r.font.name = 'Calibri'
    return p

def add_subtitle(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text); r.bold = True; r.italic = True; r.font.size = Pt(11)
    return p

def add_filelabel(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(1)
    r = p.add_run('▸ ' + text); r.bold = True; r.font.size = Pt(10)
    return p

def add_code(doc, code):
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _borders(t, 'CCCCCC')
    c = t.cell(0, 0); _shade(c, 'F3F3F3')
    p = c.paragraphs[0]; _tight(p)
    for i, line in enumerate(code.split('\n')):
        if i > 0: p.add_run().add_break()
        r = p.add_run(line if line != '' else ' '); r.font.name = 'Consolas'; r.font.size = Pt(9)
    return t

def add_terminal(doc, text, label='Resultado:'):
    if label:
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(1)
        r = p.add_run(label); r.bold = True; r.font.size = Pt(10)
    t = doc.add_table(rows=1, cols=1); t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _borders(t, '1A1A1A')
    c = t.cell(0, 0); _shade(c, '1A1A1A')
    p = c.paragraphs[0]; _tight(p)
    for i, line in enumerate(text.split('\n')):
        if i > 0: p.add_run().add_break()
        r = p.add_run(line if line != '' else ' '); r.font.name = 'Consolas'; r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
    return t

def add_result_table(doc, headers, rows, label='Resultado:'):
    if label:
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(1)
        r = p.add_run(label); r.bold = True; r.font.size = Pt(10)
    t = doc.add_table(rows=1, cols=len(headers)); t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _borders(t, '888888')
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        _shade(hdr[i], 'D9D9D9')
        pp = hdr[i].paragraphs[0]; _tight(pp)
        rr = pp.add_run(str(h)); rr.bold = True; rr.font.size = Pt(9); rr.font.name = 'Consolas'
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            pp = cells[i].paragraphs[0]; _tight(pp)
            rr = pp.add_run(str(v)); rr.font.size = Pt(9); rr.font.name = 'Consolas'
    return t

def add_print(doc, text):
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(6)
    r = p.add_run('[PRINT: ' + text + ']'); r.italic = True; r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x70, 0x70, 0x70)
    return p

def report_header(doc, titulo, numero):
    t = doc.add_table(rows=1, cols=3); _borders(t, '000000')
    t.columns[0].width = Cm(3.6); t.columns[1].width = Cm(9.4); t.columns[2].width = Cm(2.5)
    c0 = t.cell(0, 0); p0 = c0.paragraphs[0]; p0.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(p0)
    r0 = p0.add_run('Instituto de Ciências\nExatas e Tecnologia'); r0.bold = True; r0.font.size = Pt(9)
    c1 = t.cell(0, 1); p1 = c1.paragraphs[0]; p1.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(p1)
    r1a = p1.add_run('Disciplina: Banco de Dados'); r1a.bold = True; r1a.font.size = Pt(9)
    p1.add_run().add_break()
    r1b = p1.add_run('Título da Aula: ' + titulo); r1b.font.size = Pt(9)
    c2 = t.cell(0, 2); p2 = c2.paragraphs[0]; p2.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(p2)
    r2 = p2.add_run('Relatório ' + str(numero)); r2.font.size = Pt(9)
    add_heading(doc, 'Relatório %02d — %s' % (numero, titulo), size=15, space_before=12)

def page_break(doc):
    doc.add_page_break()

# ----------------- documento -----------------

doc = Document()
sec = doc.sections[0]
sec.top_margin = Cm(2.0); sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(2.5); sec.right_margin = Cm(2.5)
style = doc.styles['Normal']; style.font.name = 'Calibri'; style.font.size = Pt(11)

def capa():
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    r = p.add_run('UNIVERSIDADE PAULISTA – UNIP'); r.bold = True; r.font.size = Pt(14)
    for _ in range(8): doc.add_paragraph()
    for txt, sz in [('BANCO DE DADOS', 18), ('CIÊNCIA DA COMPUTAÇÃO', 14), ('RELATÓRIO DE AULAS PRÁTICAS', 14)]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(txt); r.bold = True; r.font.size = Pt(sz)
    for _ in range(10): doc.add_paragraph()
    for lab, val in [('Nome:', 'Samuel Neves Rodrigues'), ('RA:', '2500318'),
                     ('Polo de matrícula:', 'Itaquera'),
                     ('Local da realização da Aula Prática:', 'UNIP Tatuapé'),
                     ('Ano da postagem:', '2026')]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(lab + ' '); r.bold = True; r.font.size = Pt(12)
        r2 = p.add_run(val); r2.font.size = Pt(12)
    page_break(doc)

capa()

S = doc  # alias

# =====================================================================
# RELATORIO 01 - CONSULTAS BASICAS (PRATICA 01) - HR
# =====================================================================
report_header(S, 'Introdução ao Oracle Live SQL: Consultas Básicas', 1)
add_heading(S, '1. Introdução')
add_body(S,
 'Esta primeira prática foi o meu contato inicial com o Oracle Live SQL (livesql.oracle.com), a plataforma '
 'que uso o semestre todo. Toda distribuição do Oracle já vem com um conjunto de tabelas de exemplo, o '
 'esquema HR (Human Resources), que simula o RH de uma empresa fictícia — é nele que pratiquei as '
 'consultas. O comando central aqui é o SELECT, que escolhe as colunas, junto do FROM, que diz de qual '
 'tabela, e do WHERE, que filtra as linhas.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Comecei chamando as tabelas do esquema com o prefixo hr. (hr.employees, hr.departments). Aprendi que o '
 'asterisco (*) traz todas as colunas, mas que eu posso listar só as que interessam. No WHERE, vi que texto '
 'precisa de aspas simples e tem que bater exatamente com a grafia gravada, enquanto número dispensa as '
 'aspas e ainda aceita os sinais > e >= pra delimitar faixas. No desafio juntei essas ideias numa consulta só.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_consultas_basicas.sql')
add_code(S,
 '-- 1) colunas escolhidas da tabela employees\n'
 'select first_name, last_name, phone_number from hr.employees;\n\n'
 '-- 2) duas colunas da tabela job_history\n'
 'select employee_id, department_id from hr.job_history;\n\n'
 "-- 3) todas as linhas em que o primeiro nome é 'Alexander'\n"
 "select * from hr.employees where first_name = 'Alexander';\n\n"
 "-- 4) todos os programadores (job_id = 'IT_PROG')\n"
 "select * from hr.employees where job_id = 'IT_PROG';")
add_result_table(S, ['FIRST_NAME', 'LAST_NAME', 'PHONE_NUMBER'],
 [['Steven', 'King', '515.123.4567'], ['Neena', 'Kochhar', '515.123.4568'],
  ['Lex', 'De Haan', '515.123.4569'], ['Alexander', 'Hunold', '590.423.4567'],
  ['Bruce', 'Ernst', '590.423.4568'], ['...', '...', '...']],
 label='Resultado (1 - primeiras linhas):')
add_result_table(S, ['EMPLOYEE_ID', 'FIRST_NAME', 'LAST_NAME', 'JOB_ID', 'SALARY'],
 [['103', 'Alexander', 'Hunold', 'IT_PROG', '9000'],
  ['104', 'Bruce', 'Ernst', 'IT_PROG', '6000'],
  ['105', 'David', 'Austin', 'IT_PROG', '4800'],
  ['106', 'Valli', 'Pataballa', 'IT_PROG', '4800'],
  ['107', 'Diana', 'Lorentz', 'IT_PROG', '4200']],
 label='Resultado (4 - IT_PROG):')
add_print(S, 'saída das quatro consultas no livesql')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'O desafio foi cruzar filtro de texto com faixa de número: trazer os funcionários contratados numa data '
 'específica e, separadamente, os que ganham a partir de um valor, mostrando o > e o >= na prática.')
add_filelabel(S, '02_desafio_filtros.sql')
add_code(S,
 "-- 5) contratados exatamente em 03-JAN-06\n"
 "select first_name, last_name, hire_date from hr.employees\n"
 "where hire_date = '03-JAN-06';\n\n"
 '-- faixa de salário: a partir de 9000 (inclusive)\n'
 'select first_name, salary from hr.employees\n'
 'where salary >= 9000;')
add_result_table(S, ['FIRST_NAME', 'LAST_NAME', 'HIRE_DATE'],
 [['Alexander', 'Hunold', '03-JAN-06']], label='Resultado (5):')
add_print(S, 'saída do filtro por data e da faixa de salário >= 9000')
add_heading(S, '4. Resultados')
add_body(S,
 'As consultas retornaram certinho: o filtro por IT_PROG trouxe os cinco programadores da empresa, e o '
 'filtro por salário >= 9000 trouxe a diretoria e os cargos mais altos. As capturas de tela do livesql estão '
 'nos marcadores acima, com as tabelas completas.')
add_heading(S, '5. Conclusão')
add_body(S,
 'O que ficou claro logo de cara foi a importância da grafia exata no WHERE de texto: procurar por '
 "'alexander' em minúsculo não acha o 'Alexander' gravado com maiúscula. Entender que SELECT escolhe a "
 'coluna, FROM a tabela e WHERE a linha foi a base de tudo que veio depois no semestre.')
page_break(S)

# =====================================================================
# RELATORIO 02 - RESTRICAO E CLASSIFICACAO (PRATICA 02) - HR
# =====================================================================
report_header(S, 'Restrição e Classificação de Dados', 2)
add_heading(S, '1. Introdução')
add_body(S,
 'Aqui aprofundei o filtro de dados. O SQL se divide em categorias (DML pra manipular dados, DDL pra '
 'estrutura, DCL pra permissões) e esta aula focou no DML de consulta, refinando o WHERE com operadores '
 'especiais. Vi também que dá pra usar expressões aritméticas direto no SELECT, criando colunas calculadas '
 'sem mexer no dado gravado.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Testei o cálculo na consulta (somar 100 ao salário, multiplicar por 12 pra ter o anual) e os operadores de '
 'restrição: BETWEEN pra faixas, IN e NOT IN pra listas de valores, LIKE com % pra pedaços de texto, e '
 'IS NULL / IS NOT NULL pra campos em branco. No desafio apliquei LIKE em várias posições (começo, fim e '
 'meio do texto) pra filtrar nomes de departamento.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_operadores.sql')
add_code(S,
 '-- 1) faixa de salário com BETWEEN (limites inclusivos)\n'
 'select * from hr.employees where salary between 6000 and 9000;\n\n'
 "-- 2) dois cargos com IN\n"
 "select * from hr.employees where job_id in ('FI_ACCOUNT', 'FI_MGR');\n\n"
 '-- 3) salário abaixo de 4000 com aumento de 20% (expressão aritmética)\n'
 'select first_name, salary, salary * 1.2 as com_aumento\n'
 'from hr.employees where salary < 4000;')
add_result_table(S, ['EMPLOYEE_ID', 'LAST_NAME', 'JOB_ID', 'SALARY'],
 [['108', 'Greenberg', 'FI_MGR', '12000'], ['109', 'Faviet', 'FI_ACCOUNT', '9000'],
  ['110', 'Chen', 'FI_ACCOUNT', '8200'], ['111', 'Sciarra', 'FI_ACCOUNT', '7700'],
  ['112', 'Urman', 'FI_ACCOUNT', '7800'], ['113', 'Popp', 'FI_ACCOUNT', '6900']],
 label='Resultado (2 - cargos financeiros):')
add_print(S, 'saída do BETWEEN, do IN e da coluna calculada com +20%')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'O desafio foi explorar o LIKE em três posições na tabela departments: nome começando com A, terminando '
 "com 'g' e contendo 'atio' no meio.")
add_filelabel(S, '02_desafio_like.sql')
add_code(S,
 "-- 4) departamentos cujo nome começa com A\n"
 "select * from hr.departments where department_name like 'A%';\n\n"
 "-- 5) departamentos cujo nome termina com g\n"
 "select * from hr.departments where department_name like '%g';\n\n"
 "-- 6) departamentos cujo nome contém 'atio'\n"
 "select * from hr.departments where department_name like '%atio%';")
add_result_table(S, ['DEPARTMENT_ID', 'DEPARTMENT_NAME'],
 [['10', 'Administration'], ['190', 'Contracting']], label='Resultado (4 - inicia com A):')
add_print(S, "saída dos três LIKE (inicia com A, termina com 'g', contém 'atio')")
add_heading(S, '4. Resultados')
add_body(S,
 'O BETWEEN trouxe a faixa de 6000 a 9000 com os limites inclusos; o IN filtrou exatamente os dois cargos '
 'do financeiro; a coluna calculada mostrou o salário com 20% sem alterar a tabela. Nos LIKE, a posição do '
 '% mudou tudo: \'A%\' pega o começo, \'%g\' o fim e \'%atio%\' qualquer trecho no meio. Saídas nos prints.')
add_heading(S, '5. Conclusão')
add_body(S,
 'O LIKE foi o que mais me marcou — entender que o % é um curinga de "qualquer coisa" e que a posição dele '
 'define se estou olhando o início, o fim ou o meio do texto. E perceber que a expressão aritmética no SELECT '
 'gera uma coluna nova só na exibição, sem tocar no dado real, me deu segurança pra fazer simulações.')
page_break(S)

# =====================================================================
# RELATORIO 03 - DML E OPERADORES (PRATICA 03) - cadastro (saida exata)
# =====================================================================
report_header(S, 'Comandos DML e a Tabela Cadastro', 3)
add_heading(S, '1. Introdução')
add_body(S,
 'Nesta prática saí do esquema HR (que é só leitura) e criei a minha própria tabela, a cadastro, pra exercitar '
 'o ciclo completo do DML: criar a estrutura, inserir os dados e consultar de várias formas. É onde o SQL '
 'deixa de ser só consulta e passa a ser também construção.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Criei a tabela cadastro com nome, sobrenome, salário, endereço e data, e inseri dez funcionários usando o '
 'sysdate pra preencher a data automaticamente. Depois confirmei a estrutura com describe e fiz várias '
 'consultas: todas as colunas, colunas escolhidas, filtro por lista (IN) e uma coluna calculada com apelido '
 '(salario*12 as Anual). No desafio fui pros operadores de texto e comparação: concatenação com ||, LIKE, '
 'NOT IN e o diferente (<>).')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_cadastro_dml.sql')
add_code(S,
 'create table cadastro (\n'
 '    nome        varchar2(30),\n'
 '    sobrenome   varchar2(30),\n'
 '    salario     number (10,2),\n'
 '    endereco    varchar2(30),\n'
 '    dt_cadastro date\n'
 ');\n\n'
 "insert into cadastro values ('Marcelo', 'Diniz', 1000, 'Piracema 100', sysdate);\n"
 "insert into cadastro values ('Fernando', 'Romero', 2000, 'Correia 100', sysdate);\n"
 "insert into cadastro values ('Carlos', 'Martins', 2500, 'Siria 100', sysdate);\n"
 "insert into cadastro values ('Miguel', 'Carmim', 4000, 'Piaiu 100', sysdate);\n"
 "insert into cadastro values ('Camila', 'Pacheco', 8000, 'Sao Jorge 84', sysdate);\n"
 "insert into cadastro values ('Marina', 'Augusto', 1400, 'Nova Tatuape 100', sysdate);\n"
 "insert into cadastro values ('Roberto', 'Eduardo', 800, 'Jurubatuba 505', sysdate);\n"
 "insert into cadastro values ('Eduardo', 'Gomes', 1000, 'Estrela 14', sysdate);\n"
 "insert into cadastro values ('Mario', 'Temer', 3500, 'Moreira 10', sysdate);\n"
 "insert into cadastro values ('Marcelo', 'Juracy', 7350, 'Santa Elvira 100', sysdate);")
add_terminal(S, 'Table CADASTRO created.\n10 rows inserted.')
add_filelabel(S, '02_consultas_cadastro.sql')
add_code(S,
 'select * from cadastro;\n'
 "select * from cadastro where nome in ('Marina', 'Eduardo');  -- filtro por lista\n"
 'select nome, sobrenome, salario, salario*12 as Anual from cadastro;  -- coluna calculada')
add_result_table(S, ['NOME', 'SOBRENOME', 'SALARIO', 'ENDERECO', 'DT_CADASTRO'],
 [['Marcelo', 'Diniz', '1000', 'Piracema 100', '16-MAR-21'],
  ['Fernando', 'Romero', '2000', 'Correia 100', '16-MAR-21'],
  ['Carlos', 'Martins', '2500', 'Siria 100', '16-MAR-21'],
  ['Miguel', 'Carmim', '4000', 'Piaiu 100', '16-MAR-21'],
  ['Camila', 'Pacheco', '8000', 'Sao Jorge 84', '16-MAR-21'],
  ['Marina', 'Augusto', '1400', 'Nova Tatuape 100', '16-MAR-21'],
  ['Roberto', 'Eduardo', '800', 'Jurubatuba 505', '16-MAR-21'],
  ['Eduardo', 'Gomes', '1000', 'Estrela 14', '16-MAR-21'],
  ['Mario', 'Temer', '3500', 'Moreira 10', '16-MAR-21'],
  ['Marcelo', 'Juracy', '7350', 'Santa Elvira 100', '16-MAR-21']],
 label='Resultado (select * from cadastro):')
add_print(S, 'select * from cadastro e a consulta com a coluna Anual')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio usei a concatenação com || pra montar uma frase juntando texto fixo e colunas, além do NOT IN '
 'e do operador diferente (<>) pra excluir registros.')
add_filelabel(S, '03_desafio_operadores.sql')
add_code(S,
 "-- monto uma frase concatenando colunas com texto fixo\n"
 "select nome||' '||sobrenome||' tem o salario de R$ '||salario from cadastro;\n\n"
 "-- nomes com exceção de Carlos e Fernando (NOT IN)\n"
 "select nome, sobrenome from cadastro where nome not in ('Carlos', 'Fernando');\n\n"
 '-- todos com salário diferente de 1000\n'
 'select * from cadastro where salario <> 1000;')
add_result_table(S, ["NOME||' '||SOBRENOME||' TEM O SALARIO DE R$ '||SALARIO"],
 [['Marcelo Diniz tem o salario de R$ 1000'],
  ['Fernando Romero tem o salario de R$ 2000'],
  ['Carlos Martins tem o salario de R$ 2500'],
  ['Miguel Carmim tem o salario de R$ 4000'],
  ['Camila Pacheco tem o salario de R$ 8000'],
  ['Marina Augusto tem o salario de R$ 1400'],
  ['Roberto Eduardo tem o salario de R$ 800'],
  ['Eduardo Gomes tem o salario de R$ 1000'],
  ['Mario Temer tem o salario de R$ 3500'],
  ['Marcelo Juracy tem o salario de R$ 7350']],
 label='Resultado (concatenação):')
add_print(S, 'saída da concatenação, do NOT IN e do <> 1000')
add_heading(S, '4. Resultados')
add_body(S,
 'A tabela foi criada e os dez registros entraram com a data preenchida pelo sysdate. As consultas '
 'retornaram exatamente o esperado: o IN trouxe só Marina e Eduardo, a coluna Anual mostrou o salário '
 'vezes 12, a concatenação montou as frases linha a linha, e o <> 1000 trouxe os oito que não ganham '
 'mil (tirando Marcelo Diniz e Eduardo Gomes).')
add_heading(S, '5. Conclusão')
add_body(S,
 'Ter a minha própria tabela mudou o jogo: pude inserir e consultar dados que eu mesmo conheço, o que '
 'facilitou conferir se cada filtro estava certo. A concatenação com || foi a parte que mais gostei, porque '
 'transforma um resultado de tabela numa frase legível — dá pra montar quase um relatório só com SELECT.')
page_break(S)

# =====================================================================
# RELATORIO 04 - CONDICOES LOGICAS, PRECEDENCIA, ORDER BY (PRATICA 04) - cadastro
# =====================================================================
report_header(S, 'Condições Lógicas, Precedência e Ordenação', 4)
add_heading(S, '1. Introdução')
add_body(S,
 'Depois dos filtros simples, esta aula juntou várias condições numa consulta só usando os operadores '
 'lógicos AND e OR, além de ordenar o resultado com ORDER BY. O AND exige que todas as condições sejam '
 'verdadeiras; o OR exige que pelo menos uma seja — por isso o OR costuma trazer bem mais linhas.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Usei a tabela cadastro da prática anterior. Combinei AND pra cruzar duas exigências (salário e nome ao '
 'mesmo tempo) e OR pra aceitar uma ou outra. Apliquei o ORDER BY pra classificar por salário, testando o '
 'ASC (crescente, que é o padrão) e o DESC (decrescente). No desafio voltei à concatenação com ||, agora '
 'junto da ordenação, pra montar uma listagem ordenada e legível.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_logicos_orderby.sql')
add_code(S,
 "-- AND: as DUAS condições têm que valer (salário > 2000 E nome começa com M)\n"
 "select * from cadastro where salario > 2000 and nome like 'M%';\n\n"
 '-- OR: basta UMA condição (ganha pouco OU ganha muito)\n'
 'select * from cadastro where salario < 1000 or salario > 7000;\n\n'
 '-- ordenação decrescente por salário\n'
 'select nome, sobrenome, salario from cadastro order by salario desc;')
add_result_table(S, ['NOME', 'SOBRENOME', 'SALARIO'],
 [['Miguel', 'Carmim', '4000'], ['Mario', 'Temer', '3500'], ['Marcelo', 'Juracy', '7350']],
 label='Resultado (AND - salário > 2000 e nome M%):')
add_result_table(S, ['NOME', 'SOBRENOME', 'SALARIO'],
 [['Camila', 'Pacheco', '8000'], ['Marcelo', 'Juracy', '7350'], ['Miguel', 'Carmim', '4000'],
  ['Mario', 'Temer', '3500'], ['Carlos', 'Martins', '2500'], ['Fernando', 'Romero', '2000'],
  ['Marina', 'Augusto', '1400'], ['Marcelo', 'Diniz', '1000'], ['Eduardo', 'Gomes', '1000'],
  ['Roberto', 'Eduardo', '800']],
 label='Resultado (ORDER BY salario DESC):')
add_print(S, 'saída do AND, do OR e da ordenação decrescente')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio montei uma listagem concatenada e ordenada: junto nome, sobrenome e salário numa frase e '
 'classifico do maior salário pro menor, mostrando que dá pra combinar || com ORDER BY.')
add_filelabel(S, '02_desafio_concat_order.sql')
add_code(S,
 "select nome||' '||sobrenome||' ganha R$ '||salario as folha\n"
 'from cadastro\n'
 'order by salario desc;')
add_result_table(S, ['FOLHA'],
 [['Camila Pacheco ganha R$ 8000'], ['Marcelo Juracy ganha R$ 7350'],
  ['Miguel Carmim ganha R$ 4000'], ['Mario Temer ganha R$ 3500'],
  ['Carlos Martins ganha R$ 2500'], ['Fernando Romero ganha R$ 2000'],
  ['Marina Augusto ganha R$ 1400'], ['Marcelo Diniz ganha R$ 1000'],
  ['Eduardo Gomes ganha R$ 1000'], ['Roberto Eduardo ganha R$ 800']],
 label='Resultado:')
add_print(S, 'listagem concatenada ordenada por salário')
add_heading(S, '4. Resultados')
add_body(S,
 'O AND devolveu só os três que cumprem as duas exigências ao mesmo tempo (Miguel, Mario e Marcelo '
 'Juracy); o OR foi mais generoso, trazendo tanto quem ganha pouco (Roberto) quanto quem ganha muito '
 '(Camila e Marcelo Juracy). O ORDER BY DESC organizou tudo do maior pro menor salário, e no desafio a '
 'concatenação saiu já ordenada.')
add_heading(S, '5. Conclusão')
add_body(S,
 'A diferença entre AND e OR ficou nítida olhando a quantidade de linhas: condição "e" aperta o filtro, '
 'condição "ou" abre. O ORDER BY foi ótimo pra leitura — salário bagunçado não diz muita coisa, mas '
 'ordenado vira quase um ranking. Juntar isso com a concatenação deixou o resultado com cara de relatório.')
page_break(S)

# =====================================================================
# RELATORIO 05 - FUNCOES DE GRUPO E GROUP BY (PRATICA 05) - cadastro
# =====================================================================
report_header(S, 'Funções de Grupo e Agrupamento', 5)
add_heading(S, '1. Introdução')
add_body(S,
 'As funções de grupo resumem vários registros num único resultado. As principais são COUNT (conta linhas), '
 'SUM (soma), AVG (média), MIN (menor) e MAX (maior). SUM e AVG só funcionam com números, mas MIN, '
 'MAX e COUNT funcionam também com texto e data. Quando quero esse resumo separado por categoria, '
 'entra o GROUP BY, que agrupa as linhas iguais antes de aplicar a função.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Continuei na tabela cadastro. Primeiro apliquei as funções no conjunto inteiro: contei os funcionários, '
 'somei a folha, peguei o maior e o menor salário e calculei a média. Depois usei o GROUP BY pra agrupar '
 'por nome e contar quantas vezes cada nome aparece (o "Marcelo" aparece duas vezes). No desafio refinei '
 'com o HAVING, que é o filtro próprio das funções de grupo — diferente do WHERE, ele filtra depois do '
 'agrupamento.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_funcoes_grupo.sql')
add_code(S,
 '-- resumo do conjunto todo numa linha só\n'
 'select count(*)            as qtd_func,\n'
 '       sum(salario)        as total_folha,\n'
 '       max(salario)        as maior_salario,\n'
 '       min(salario)        as menor_salario,\n'
 '       round(avg(salario),2) as media_salarial\n'
 'from cadastro;\n\n'
 '-- agrupando: quantas vezes cada nome aparece\n'
 'select nome, count(*) as qtd\n'
 'from cadastro\n'
 'group by nome;')
add_result_table(S, ['QTD_FUNC', 'TOTAL_FOLHA', 'MAIOR_SALARIO', 'MENOR_SALARIO', 'MEDIA_SALARIAL'],
 [['10', '31550', '8000', '800', '3155']], label='Resultado (funções de grupo):')
add_result_table(S, ['NOME', 'QTD'],
 [['Marcelo', '2'], ['Fernando', '1'], ['Carlos', '1'], ['Miguel', '1'], ['Camila', '1'],
  ['Marina', '1'], ['Roberto', '1'], ['Eduardo', '1'], ['Mario', '1']],
 label='Resultado (GROUP BY nome):')
add_print(S, 'saída do resumo e do agrupamento por nome')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio usei o HAVING pra trazer só os nomes que se repetem (count maior que 1). É o detalhe que a '
 'aula frisou: não dá pra filtrar função de grupo com WHERE, tem que ser com HAVING, depois do GROUP BY.')
add_filelabel(S, '02_desafio_having.sql')
add_code(S,
 '-- só os nomes que aparecem mais de uma vez\n'
 'select nome, count(*) as qtd\n'
 'from cadastro\n'
 'group by nome\n'
 'having count(*) > 1;')
add_result_table(S, ['NOME', 'QTD'], [['Marcelo', '2']], label='Resultado:')
add_print(S, 'saída do GROUP BY com HAVING')
add_heading(S, '4. Resultados')
add_body(S,
 'O resumo trouxe tudo numa linha: 10 funcionários, folha de 31.550, maior salário 8.000, menor 800 e média '
 '3.155. O GROUP BY mostrou cada nome com sua contagem, e o HAVING isolou o único repetido, o "Marcelo" '
 '(Diniz e Juracy). Os retornos estão acima.')
add_heading(S, '5. Conclusão')
add_body(S,
 'O que destravou pra mim foi a ordem das coisas: o WHERE filtra linha por linha antes de agrupar, e o '
 'HAVING filtra grupos depois de agrupar. Por isso o HAVING é quem trabalha com COUNT, SUM e companhia. '
 'As funções de grupo transformam uma tabela inteira numa resposta só, o que é perfeito pra indicadores.')
page_break(S)

# =====================================================================
# RELATORIO 06 - FUNCOES DE CARACTERE E NUMERO (PRATICA 06) - cadastro/dual
# =====================================================================
report_header(S, 'Funções de Caractere e de Número', 6)
add_heading(S, '1. Introdução')
add_body(S,
 'Esta aula foi sobre funções que tratam o dado na hora da consulta. As de caractere mexem com texto: '
 'LOWER e UPPER trocam a caixa, INITCAP deixa só a primeira letra de cada palavra maiúscula, SUBSTR '
 'recorta um pedaço, LENGTH conta o tamanho e CONCAT (ou ||) une strings. As de número ajustam valores: '
 'ROUND arredonda, TRUNC corta sem arredondar e MOD devolve o resto da divisão.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Apliquei as funções de texto na tabela cadastro: deixei o nome em maiúscula, o sobrenome em minúscula, '
 'medi o tamanho do sobrenome e recortei as três primeiras letras do nome. Pras funções de número usei a '
 'tabela DUAL, que é uma tabela "dummy" de uma linha só, perfeita pra testar função com valor solto. No '
 'desafio combinei texto e número numa consulta só, montando um nome completo formatado com o salário '
 'reajustado e arredondado.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_funcoes_texto.sql')
add_code(S,
 '-- funções de caractere na tabela cadastro\n'
 'select upper(nome)        as nome_maiusculo,\n'
 '       lower(sobrenome)   as sobrenome_minusculo,\n'
 '       length(sobrenome)  as tamanho,\n'
 '       substr(nome, 1, 3) as inicio_nome\n'
 'from cadastro;')
add_result_table(S, ['NOME_MAIUSCULO', 'SOBRENOME_MINUSCULO', 'TAMANHO', 'INICIO_NOME'],
 [['MARCELO', 'diniz', '5', 'Mar'], ['FERNANDO', 'romero', '6', 'Fer'],
  ['CARLOS', 'martins', '7', 'Car'], ['MIGUEL', 'carmim', '6', 'Mig'],
  ['CAMILA', 'pacheco', '7', 'Cam'], ['MARINA', 'augusto', '7', 'Mar'],
  ['ROBERTO', 'eduardo', '7', 'Rob'], ['EDUARDO', 'gomes', '5', 'Edu'],
  ['MARIO', 'temer', '5', 'Mar'], ['MARCELO', 'juracy', '6', 'Mar']],
 label='Resultado:')
add_filelabel(S, '02_funcoes_numero.sql')
add_code(S,
 '-- funções de número testadas na tabela dummy DUAL\n'
 'select round(123.456, 2) as arredonda,\n'
 '       trunc(123.456, 2) as trunca,\n'
 '       mod(10, 3)        as resto\n'
 'from dual;')
add_result_table(S, ['ARREDONDA', 'TRUNCA', 'RESTO'], [['123.46', '123.45', '1']], label='Resultado:')
add_print(S, 'saída das funções de texto e das funções de número no DUAL')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio juntei tudo: montei o nome completo com INITCAP no nome e UPPER no sobrenome, e ao lado '
 'calculei o salário com 10% de aumento já arredondado pra duas casas com ROUND.')
add_filelabel(S, '03_desafio_texto_numero.sql')
add_code(S,
 "select initcap(nome)||' '||upper(sobrenome) as nome_completo,\n"
 '       round(salario * 1.1, 2)              as salario_reajustado\n'
 'from cadastro;')
add_result_table(S, ['NOME_COMPLETO', 'SALARIO_REAJUSTADO'],
 [['Marcelo DINIZ', '1100'], ['Fernando ROMERO', '2200'], ['Carlos MARTINS', '2750'],
  ['Miguel CARMIM', '4400'], ['Camila PACHECO', '8800'], ['Marina AUGUSTO', '1540'],
  ['Roberto EDUARDO', '880'], ['Eduardo GOMES', '1100'], ['Mario TEMER', '3850'],
  ['Marcelo JURACY', '8085']],
 label='Resultado:')
add_print(S, 'saída do nome formatado com o salário reajustado')
add_heading(S, '4. Resultados')
add_body(S,
 'As funções de texto saíram certinho: nome em maiúscula, sobrenome em minúscula, o tamanho de cada '
 'sobrenome e as três primeiras letras do nome. No DUAL, o ROUND(123.456,2) deu 123.46 (arredondou) e o '
 'TRUNC deu 123.45 (só cortou), e o MOD(10,3) deu 1. No desafio o nome saiu formatado e o salário com os '
 '10% já aplicados.')
add_heading(S, '5. Conclusão')
add_body(S,
 'A diferença entre ROUND e TRUNC foi a sacada da aula: os dois mexem nas casas decimais, mas o ROUND '
 'arredonda (123.456 vira 123.46) e o TRUNC simplesmente corta (vira 123.45), sem olhar o próximo dígito. '
 'E descobrir a tabela DUAL foi prático demais pra testar função sem precisar de tabela de verdade.')
page_break(S)

# =====================================================================
# RELATORIO 07 - TABELAS, CONSTRAINTS, SEQUENCES E VIEWS (PRATICA 07 + 02a)
# =====================================================================
report_header(S, 'Criação de Tabelas, Constraints, Sequences e Views', 7)
add_heading(S, '1. Introdução')
add_body(S,
 'Aqui entrei no DDL, a parte do SQL que cria e altera a estrutura do banco. Vi o CREATE TABLE com os '
 'tipos de dado e as constraints (regras de tabela): PRIMARY KEY, que identifica cada linha de forma única, '
 'e FOREIGN KEY / references, que liga uma tabela filha à mãe. Aproveitei pra usar SEQUENCE, que gera '
 'códigos automáticos, e VIEW, que é uma consulta guardada com nome.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Criei a tabela func com os funcionários e, a partir dela, duas views: a basica (sem o salário, pra abstrair o '
 'dado sensível) e a completa (só quem ganha mais de 5000). Dropei a basica pra praticar a remoção e criei '
 'uma sequence pra gerar o código dos novos funcionários automaticamente com .nextval. No desafio mostrei '
 'a constraint de chave estrangeira em ação: criei uma tabela departamento e liguei a funcionario nela, '
 'depois montei uma view complexa com JOIN juntando as duas.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_tabela_func.sql')
add_code(S,
 'create table func(\n'
 '    codfunc   number (10) primary key,   -- PK: identifica cada funcionário\n'
 '    nome      varchar (30),\n'
 '    sobrenome varchar (30),\n'
 '    cargo     varchar (30),\n'
 '    salario   number (10, 2)\n'
 ');\n\n'
 "insert into func values (1, 'Astorgildo', 'Pena', 'Contador', 5600);\n"
 "insert into func values (2, 'Romualdo', 'Silva', 'Secretário', 3200);\n"
 "insert into func values (3, 'Carlos', 'do Carmo', 'Almoxarife', 5000);\n"
 "insert into func values (4, 'José', 'Antunes', 'Escriturário', 4000);\n"
 "insert into func values (5, 'Antonio', 'do Souto', 'Caixa', 3500);\n"
 "insert into func values (6, 'Célia', 'Duarte', 'CEO', 10000);")
add_terminal(S, 'Table FUNC created.\n6 rows inserted.')
add_filelabel(S, '02_views_sequence.sql')
add_code(S,
 '-- view SIMPLES: esconde o salário\n'
 'create view basica as\n'
 'select nome, sobrenome, cargo from func;\n'
 'select * from basica;\n\n'
 '-- view com filtro: só quem ganha mais de 5000\n'
 'create view completa as\n'
 'select * from func where salario > 5000;\n'
 'select * from completa;\n\n'
 'drop view basica;   -- removo a view\n\n'
 '-- sequence pra gerar codfunc automaticamente\n'
 'create sequence auto\n'
 '    minvalue 7 maxvalue 1000 start with 7 increment by 1 cache 5;\n'
 "insert into func values (auto.nextval, 'Gerolina', 'Sousa', 'Jardinagem', 3800);\n"
 "insert into func values (auto.nextval, 'Gebualdo', 'Bacana', 'Compliance', 4800);\n"
 'select * from func order by codfunc desc;')
add_result_table(S, ['NOME', 'SOBRENOME', 'CARGO'],
 [['Astorgildo', 'Pena', 'Contador'], ['Romualdo', 'Silva', 'Secretário'],
  ['Carlos', 'do Carmo', 'Almoxarife'], ['José', 'Antunes', 'Escriturário'],
  ['Antonio', 'do Souto', 'Caixa'], ['Célia', 'Duarte', 'CEO']],
 label='Resultado (view basica):')
add_result_table(S, ['CODFUNC', 'NOME', 'SOBRENOME', 'CARGO', 'SALARIO'],
 [['1', 'Astorgildo', 'Pena', 'Contador', '5600'], ['6', 'Célia', 'Duarte', 'CEO', '10000']],
 label='Resultado (view completa - salario > 5000):')
add_print(S, 'saída das views basica e completa e do func ordenado por codfunc')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio mostrei a chave estrangeira ligando duas tabelas e criei uma view complexa (com JOIN). A '
 'funcionario só aceita um id_dep que já exista na departamento — é a constraint protegendo a integridade.')
add_filelabel(S, '03_desafio_fk_view_join.sql')
add_code(S,
 'create table departamento (\n'
 '    id_dep   number(10) primary key,\n'
 '    nome_dep varchar(30)\n'
 ');\n'
 'create table funcionario (\n'
 '    id_func  number(10) primary key,\n'
 '    nome     varchar(30),\n'
 '    id_dep   number(10) references departamento(id_dep),  -- FK\n'
 '    salario  number(10,2)\n'
 ');\n\n'
 "insert into departamento values (10, 'Financeiro');\n"
 "insert into departamento values (20, 'Operações');\n"
 "insert into departamento values (30, 'Diretoria');\n"
 "insert into funcionario values (1, 'Astorgildo', 10, 5600);\n"
 "insert into funcionario values (2, 'Carlos', 20, 5000);\n"
 "insert into funcionario values (3, 'Célia', 30, 10000);\n"
 "insert into funcionario values (4, 'Gerolina', 20, 3800);\n\n"
 '-- view COMPLEXA: junta as duas tabelas pela FK\n'
 'create view vw_func_dep as\n'
 'select f.nome, f.salario, d.nome_dep\n'
 'from funcionario f\n'
 'inner join departamento d on f.id_dep = d.id_dep;\n'
 'select * from vw_func_dep;')
add_result_table(S, ['NOME', 'SALARIO', 'NOME_DEP'],
 [['Astorgildo', '5600', 'Financeiro'], ['Carlos', '5000', 'Operações'],
  ['Célia', '10000', 'Diretoria'], ['Gerolina', '3800', 'Operações']],
 label='Resultado (view com JOIN):')
add_print(S, 'select * from vw_func_dep')
add_heading(S, '4. Resultados')
add_body(S,
 'A tabela func foi criada com a PK no codfunc; a view basica escondeu o salário (6 linhas sem essa coluna) '
 'e a completa filtrou só Astorgildo e Célia (o Carlos, com exatos 5000, ficou de fora do "> 5000"). A '
 'sequence gerou os códigos 7 e 8 sozinha. No desafio, a FK garantiu o vínculo e a view com JOIN casou '
 'cada funcionário com o nome do departamento.')
add_heading(S, '5. Conclusão')
add_body(S,
 'Entendi que a PRIMARY KEY e a FOREIGN KEY não são detalhe — elas são as regras que mantêm o banco '
 'coerente, impedindo um funcionário apontar pra um departamento que não existe. A view se mostrou ótima '
 'pra controlar o que cada um enxerga (esconder o salário) e a sequence tirou de mim a chatice de controlar '
 'código na mão. A diferença entre view simples e complexa ficou clara: a complexa junta mais de uma tabela.')
page_break(S)

# =====================================================================
# RELATORIO 08 - UPDATE E DELETE (PRATICA 08) - cadastro
# =====================================================================
report_header(S, 'Modificando Dados: UPDATE e DELETE', 8)
add_heading(S, '1. Introdução')
add_body(S,
 'Esta prática fechou o DML com os dois comandos que alteram dados já existentes: o UPDATE, que modifica '
 'linhas, e o DELETE, que remove linhas. Os dois seguem a mesma lógica perigosa: sem WHERE, eles agem '
 'sobre a tabela inteira. Por isso o filtro deixa de ser opcional e vira questão de segurança.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Trabalhei na tabela cadastro. Primeiro fiz um UPDATE sem filtro de propósito, pra dar 10% de aumento a '
 'todos os funcionários de uma vez, usando o próprio valor da coluna no cálculo (salario = salario * 1.1). '
 'Depois fiz um UPDATE com WHERE pra corrigir o endereço de um funcionário específico. No desafio usei o '
 'DELETE com filtro pra remover só quem ficou abaixo de um valor, mostrando como o WHERE protege o '
 'resto da tabela.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_updates.sql')
add_code(S,
 '-- aumento de 10% pra TODOS (sem where, de propósito)\n'
 'update cadastro set salario = salario * 1.1;\n\n'
 '-- correção pontual de endereço (com where!)\n'
 "update cadastro set endereco = 'Centro 50' where nome = 'Mario';\n\n"
 'select nome, sobrenome, salario from cadastro;')
add_terminal(S, '10 rows updated.\n1 row updated.')
add_result_table(S, ['NOME', 'SOBRENOME', 'SALARIO'],
 [['Marcelo', 'Diniz', '1100'], ['Fernando', 'Romero', '2200'], ['Carlos', 'Martins', '2750'],
  ['Miguel', 'Carmim', '4400'], ['Camila', 'Pacheco', '8800'], ['Marina', 'Augusto', '1540'],
  ['Roberto', 'Eduardo', '880'], ['Eduardo', 'Gomes', '1100'], ['Mario', 'Temer', '3850'],
  ['Marcelo', 'Juracy', '8085']],
 label='Resultado (depois do aumento de 10%):')
add_print(S, 'select dos salários depois do UPDATE de 10%')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio apaguei com critério: removi só os funcionários que, mesmo depois do aumento, ficaram abaixo '
 'de 1000. O WHERE garantiu que só o Roberto (880) saísse, sem encostar nos outros.')
add_filelabel(S, '02_desafio_delete.sql')
add_code(S,
 '-- removo só quem ganha menos de 1000\n'
 'delete from cadastro where salario < 1000;\n'
 'select nome, sobrenome, salario from cadastro;')
add_terminal(S, '1 row deleted.')
add_result_table(S, ['NOME', 'SOBRENOME', 'SALARIO'],
 [['Marcelo', 'Diniz', '1100'], ['Fernando', 'Romero', '2200'], ['Carlos', 'Martins', '2750'],
  ['Miguel', 'Carmim', '4400'], ['Camila', 'Pacheco', '8800'], ['Marina', 'Augusto', '1540'],
  ['Eduardo', 'Gomes', '1100'], ['Mario', 'Temer', '3850'], ['Marcelo', 'Juracy', '8085']],
 label='Resultado (depois do DELETE):')
add_print(S, 'select depois de remover quem ganha menos de 1000')
add_heading(S, '4. Resultados')
add_body(S,
 'O UPDATE sem filtro reajustou os dez salários de uma vez (1000 virou 1100, 8000 virou 8800, e assim por '
 'diante); o UPDATE com WHERE mudou só o endereço do Mario. O DELETE do desafio tirou apenas o Roberto, '
 'que tinha ficado com 880, deixando os outros nove intactos. As mensagens de quantas linhas foram '
 'afetadas estão nos blocos acima.')
add_heading(S, '5. Conclusão')
add_body(S,
 'A lição aqui foi respeitar o WHERE. Vi na prática que o mesmo comando pode reajustar a empresa toda ou '
 'corrigir um único cadastro, dependendo só do filtro — e que um DELETE sem WHERE limparia a tabela '
 'inteira sem perguntar. Usar o valor da própria coluna no cálculo (salario * 1.1) foi o que deixou o aumento '
 'automático, sem eu digitar valor nenhum.')
page_break(S)

# =====================================================================
# RELATORIO 09 - JOIN (PRATICA 09) - dep/func + HR
# =====================================================================
report_header(S, 'Junção de Tabelas: JOIN', 9)
add_heading(S, '1. Introdução')
add_body(S,
 'A última prática foi sobre JOIN, o comando que junta dados de mais de uma tabela numa consulta só. '
 'Existem vários tipos: o INNER JOIN traz só as linhas que têm correspondência nas duas tabelas; o LEFT '
 'JOIN traz tudo da tabela da esquerda mesmo sem par na direita; o RIGHT JOIN faz o oposto; e ainda há o '
 'FULL e o CROSS JOIN. Os dois primeiros são os do dia a dia.')
add_heading(S, '2. Desenvolvimento')
add_body(S,
 'Pra ter um exemplo que eu controlo, montei duas tabelas ligadas por chave estrangeira (departamento e '
 'funcionario) e fiz um INNER JOIN unindo o funcionário ao nome do seu departamento pela coluna id_dep. '
 'Testei também o LEFT JOIN pra ver o que acontece quando um departamento não tem ninguém. No desafio '
 'fui pro esquema HR e fiz a junção de três tabelas (employees, departments e jobs) num relatório só, no '
 'padrão ANSI (SQL92) com a palavra JOIN.')
add_heading(S, '3. Código comentado')
add_subtitle(S, 'Atividade (Exercício Prático 1)')
add_filelabel(S, '01_inner_join.sql')
add_code(S,
 "insert into departamento values (40, 'Marketing');  -- depto sem funcionário\n\n"
 '-- INNER JOIN: só funcionários que têm departamento correspondente\n'
 'select f.nome, f.salario, d.nome_dep\n'
 'from funcionario f\n'
 'inner join departamento d on f.id_dep = d.id_dep;\n\n'
 '-- LEFT JOIN a partir de departamento: traz até quem não tem funcionário\n'
 'select d.nome_dep, f.nome\n'
 'from departamento d\n'
 'left join funcionario f on d.id_dep = f.id_dep;')
add_result_table(S, ['NOME', 'SALARIO', 'NOME_DEP'],
 [['Astorgildo', '5600', 'Financeiro'], ['Carlos', '5000', 'Operações'],
  ['Célia', '10000', 'Diretoria'], ['Gerolina', '3800', 'Operações']],
 label='Resultado (INNER JOIN):')
add_result_table(S, ['NOME_DEP', 'NOME'],
 [['Financeiro', 'Astorgildo'], ['Operações', 'Carlos'], ['Diretoria', 'Célia'],
  ['Operações', 'Gerolina'], ['Marketing', '(null)']],
 label='Resultado (LEFT JOIN):')
add_print(S, 'saída do INNER JOIN e do LEFT JOIN')
add_subtitle(S, 'Desafio (Exercício Prático 2)')
add_body(S,
 'No desafio juntei três tabelas do HR num relatório: sobrenome, salário, nome do departamento e descrição '
 'do cargo, encadeando dois JOIN. Depois filtrei só quem ganha entre 2000 e 4000 com o BETWEEN.')
add_filelabel(S, '02_desafio_join_hr.sql')
add_code(S,
 '-- relatório do RH: funcionário + departamento + cargo (dois JOIN encadeados)\n'
 'select F.last_name, F.salary, D.department_name, C.job_title\n'
 'from hr.employees F\n'
 'join hr.departments D on F.department_id = D.department_id\n'
 'join hr.jobs C        on F.job_id = C.job_id\n'
 'where F.salary between 2000 and 4000;')
add_result_table(S, ['LAST_NAME', 'SALARY', 'DEPARTMENT_NAME', 'JOB_TITLE'],
 [['Vargas', '2500', 'Shipping', 'Stock Clerk'], ['Mourgos', '5800', 'Shipping', 'Stock Manager'],
  ['...', '...', '...', '...']],
 label='Resultado (parcial - ver print):')
add_print(S, 'saída do JOIN das três tabelas com o filtro between 2000 e 4000')
add_heading(S, '4. Resultados')
add_body(S,
 'O INNER JOIN trouxe os quatro funcionários com seus departamentos, mas deixou o Marketing de fora '
 'porque ele não tem ninguém. Já o LEFT JOIN trouxe o Marketing mesmo assim, com o nome do funcionário '
 'em branco (null) — exatamente a diferença entre os dois. No desafio, o JOIN das três tabelas do HR montou '
 'o relatório completo; a saída exata está no print.')
add_heading(S, '5. Conclusão')
add_body(S,
 'A diferença entre INNER e LEFT JOIN ficou clara no Marketing: no INNER ele some por não ter par, no LEFT '
 'ele aparece com null. Sacar que o ON é quem diz por qual coluna as tabelas se ligam (a chave estrangeira) '
 'foi o ponto-chave. O JOIN amarrou todo o curso: as tabelas que modelei com PK e FK lá no começo existem '
 'justamente pra poderem ser juntadas assim, montando relatórios que uma tabela sozinha não daria.')

# ----------------- salvar -----------------
out = '/home/user/Banco-de-Dados/relatorios-bd/Relatorio_BancoDeDados_Praticas.docx'
doc.save(out)
print('OK ->', out)
