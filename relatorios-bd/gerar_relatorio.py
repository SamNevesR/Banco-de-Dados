# -*- coding: utf-8 -*-
"""
Gera o Relatorio de Aulas Praticas de Banco de Dados (UNIP) no padrao do
relatorio de POO: capa -> cabecalho por aula -> 1.Introducao, 2.Desenvolvimento,
3.Codigo comentado (Atividade + Desafio), 4.Resultados, 5.Conclusao.
Dialeto Oracle. Voz em primeira pessoa (Samuel).
"""
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ----------------- helpers de formatacao -----------------

def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)

def _borders(table, color='AAAAAA', sz='4', val='single'):
    tblPr = table._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + edge)
        e.set(qn('w:val'), val); e.set(qn('w:sz'), sz); e.set(qn('w:space'), '0'); e.set(qn('w:color'), color)
        b.append(e)
    tblPr.append(b)

def _tight(p):
    pf = p.paragraph_format
    pf.space_before = Pt(0); pf.space_after = Pt(0); pf.line_spacing = 1.0

def add_heading(doc, text, size=14, space_before=10):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text); r.bold = True; r.font.size = Pt(size)
    r.font.name = 'Calibri'
    return p

def add_body(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(8)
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
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _borders(t, 'CCCCCC', '4')
    c = t.cell(0, 0); _shade(c, 'F3F3F3')
    p = c.paragraphs[0]; _tight(p)
    lines = code.split('\n')
    for i, line in enumerate(lines):
        if i > 0:
            p.add_run().add_break()
        r = p.add_run(line if line != '' else ' ')
        r.font.name = 'Consolas'; r.font.size = Pt(9)
    return t

def add_terminal(doc, text, label='Resultado:'):
    if label:
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(1)
        r = p.add_run(label); r.bold = True; r.font.size = Pt(10)
    t = doc.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _borders(t, '1A1A1A', '4')
    c = t.cell(0, 0); _shade(c, '1A1A1A')
    p = c.paragraphs[0]; _tight(p)
    for i, line in enumerate(text.split('\n')):
        if i > 0:
            p.add_run().add_break()
        r = p.add_run(line if line != '' else ' ')
        r.font.name = 'Consolas'; r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0xDD, 0xDD, 0xDD)
    return t

def add_result_table(doc, headers, rows, label='Resultado:'):
    if label:
        p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(1)
        r = p.add_run(label); r.bold = True; r.font.size = Pt(10)
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.LEFT
    _borders(t, '888888', '4')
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
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2); p.paragraph_format.space_after = Pt(6)
    r = p.add_run('[PRINT: ' + text + ']'); r.italic = True; r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x70, 0x70, 0x70)
    return p

def report_header(doc, titulo, numero):
    t = doc.add_table(rows=1, cols=3)
    _borders(t, '000000', '4')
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

# ---------- CAPA ----------
def capa():
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    r = p.add_run('UNIVERSIDADE PAULISTA – UNIP'); r.bold = True; r.font.size = Pt(14)
    for _ in range(8):
        doc.add_paragraph()
    for txt, sz in [('BANCO DE DADOS', 18), ('CIÊNCIA DA COMPUTAÇÃO', 14), ('RELATÓRIO DE AULAS PRÁTICAS', 14)]:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(txt); r.bold = True; r.font.size = Pt(sz)
    for _ in range(10):
        doc.add_paragraph()
    dados = [('Nome:', 'Samuel Neves Rodrigues'), ('RA:', '2500318'),
             ('Polo de matrícula:', 'Itaquera'),
             ('Local da realização da Aula Prática:', 'UNIP Tatuapé'),
             ('Ano da postagem:', '2026')]
    for lab, val in dados:
        p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(lab + ' '); r.bold = True; r.font.size = Pt(12)
        r2 = p.add_run(val); r2.font.size = Pt(12)
    page_break(doc)

capa()

# =====================================================================
# RELATORIO 01 - MODELAGEM DE DADOS (PIZZARIA DO BOLAO)
# =====================================================================
report_header(doc, 'Modelagem de Dados', 1)

add_heading(doc, '1. Introdução', 13)
add_body(doc,
 'Antes de sair criando tabela no banco eu precisei entender que existem três níveis de modelagem, '
 'do mais abstrato pro mais concreto. O modelo conceitual é a "ideia" do banco — um diagrama com as '
 'entidades e como elas se ligam, sem se preocupar com tipo de dado. O modelo lógico já é uma estrutura '
 'pronta pra virar tabela: tem as colunas, as chaves primárias e estrangeiras e os tipos, mas ainda '
 'independente do SGBD. E o modelo físico é a implementação de fato, em SQL, que roda no Oracle. '
 'Entidade é qualquer coisa que eu quero representar (cliente, pizza, pedido); atributo é a característica '
 'dela (nome, preço); e a cardinalidade é a regra de quantos registros de um lado conversam com o outro '
 '(1:1, 1:N ou N:N).')

add_heading(doc, '2. Desenvolvimento', 13)
add_body(doc,
 'A regra de negócio foi a da pizzaria do bolão, que acabou de inaugurar e precisa de três tabelas: '
 'clientes, pizzas e pedidos. O detalhe que me fez pensar foi a relação entre clientes e pizzas: um cliente '
 'pode pedir várias pizzas e uma mesma pizza pode ser pedida por vários clientes, ou seja, um N:N. '
 'E todo N:N na prática vira uma terceira tabela no meio — foi exatamente o papel da tabela pedidos, que '
 'guarda uma chave estrangeira pra clientes e outra pra pizzas, resolvendo o relacionamento. Montei o '
 'dicionário de dados, escrevi o modelo lógico e depois o físico com os CREATE TABLE, usando PRIMARY '
 'KEY nas três e FOREIGN KEY (references) na pedidos. No desafio estendi o modelo com uma quarta '
 'entidade, entregadores, pra praticar mais um relacionamento 1:N.')

add_subtitle(doc, 'Dicionário de Dados')
add_result_table(doc,
 ['Entidade', 'Atributo', 'Tipo', 'Descrição'],
 [
  ['clientes', 'id_cliente', 'NUMBER(10)', 'Chave primária do cliente'],
  ['clientes', 'nome', 'VARCHAR(30)', 'Nome do cliente'],
  ['clientes', 'endereco', 'VARCHAR(30)', 'Endereço de entrega'],
  ['clientes', 'telefone', 'VARCHAR(20)', 'Telefone de contato'],
  ['pizzas', 'id_pizza', 'NUMBER(10)', 'Chave primária da pizza'],
  ['pizzas', 'nome_pizza', 'VARCHAR(20)', 'Sabor da pizza'],
  ['pizzas', 'preco', 'NUMBER(10,2)', 'Preço com duas casas decimais'],
  ['pedidos', 'id_pedido', 'NUMBER(10)', 'Chave primária do pedido'],
  ['pedidos', 'id_cliente', 'NUMBER(10)', 'FK → clientes (quem pediu)'],
  ['pedidos', 'id_pizza', 'NUMBER(10)', 'FK → pizzas (o que foi pedido)'],
  ['pedidos', 'stat_pedido', 'VARCHAR(20)', 'Situação do pedido'],
 ], label='')

add_subtitle(doc, 'Modelo Lógico')
add_code(doc,
 'clientes (id_cliente PK, nome, endereco, telefone)\n'
 'pizzas   (id_pizza PK, nome_pizza, preco)\n'
 'pedidos  (id_pedido PK, id_cliente FK -> clientes, id_pizza FK -> pizzas, stat_pedido)')

add_heading(doc, '3. Código comentado', 13)
add_subtitle(doc, 'Atividade (Exercício Prático 1)')
add_filelabel(doc, '01_modelo_fisico.sql')
add_code(doc,
 '-- Modelo físico: traduzo o modelo lógico em CREATE TABLE no Oracle.\n'
 '-- clientes e pizzas são as entidades fortes; cada uma tem sua PK.\n'
 'create table clientes (\n'
 '    id_cliente  number  (10) primary key,\n'
 '    nome        varchar (30),\n'
 '    endereco    varchar (30),\n'
 '    telefone    varchar (20)\n'
 ');\n\n'
 'create table pizzas (\n'
 '    id_pizza    number  (10) primary key,\n'
 '    nome_pizza  varchar (20),\n'
 '    preco       number  (10,2)   -- (10,2): até 2 casas decimais pro preço\n'
 ');\n\n'
 '-- pedidos resolve o N:N: tem FK pra clientes E pra pizzas.\n'
 '-- uso not null nas FKs porque um pedido sem cliente ou sem pizza não faz sentido.\n'
 'create table pedidos (\n'
 '    id_pedido   number (10) primary key,\n'
 '    id_cliente  number (10) not null references clientes (id_cliente),\n'
 '    id_pizza    number (10) not null references pizzas   (id_pizza),\n'
 '    stat_pedido varchar(20)\n'
 ');')
add_terminal(doc,
 'Table CLIENTES created.\n'
 'Table PIZZAS created.\n'
 'Table PEDIDOS created.')

add_filelabel(doc, '02_describe.sql')
add_code(doc,
 '-- confiro a estrutura criada com o describe (ou desc)\n'
 'describe pedidos;')
add_result_table(doc,
 ['Name', 'Null?', 'Type'],
 [
  ['ID_PEDIDO', 'NOT NULL', 'NUMBER(10)'],
  ['ID_CLIENTE', 'NOT NULL', 'NUMBER(10)'],
  ['ID_PIZZA', 'NOT NULL', 'NUMBER(10)'],
  ['STAT_PEDIDO', '', 'VARCHAR2(20)'],
 ])
add_print(doc, 'describe das três tabelas no livesql')

add_subtitle(doc, 'Desafio (Exercício Prático 2)')
add_body(doc,
 'O desafio foi crescer o modelo sem quebrar o que já estava pronto: criei a entidade entregadores '
 '(relação 1:N com pedidos — um entregador leva vários pedidos, mas cada pedido tem um entregador só) '
 'e liguei ela na tabela pedidos com um ALTER TABLE, adicionando a coluna como chave estrangeira.')
add_filelabel(doc, '03_desafio_entregadores.sql')
add_code(doc,
 'create table entregadores (\n'
 '    id_entregador number (10) primary key,\n'
 '    nome          varchar(30),\n'
 '    veiculo       varchar(20)\n'
 ');\n\n'
 '-- adiciono a FK na pedidos: 1 entregador (mãe) para N pedidos (filha)\n'
 'alter table pedidos\n'
 '    add (id_entregador number(10) references entregadores(id_entregador));')
add_terminal(doc,
 'Table ENTREGADORES created.\n'
 'Table PEDIDOS altered.')
add_print(doc, 'modelo conceitual (diagrama ER feito no brModelo/draw.io)')

add_heading(doc, '4. Resultados', 13)
add_body(doc,
 'As três tabelas foram criadas sem erro e o describe confirmou as colunas, os tipos e as constraints '
 '(as duas FKs da pedidos saíram como NOT NULL, exatamente como pedi). O ALTER do desafio também '
 'passou, mostrando que dá pra evoluir o modelo depois de criado. As mensagens de retorno do livesql '
 'estão nos blocos acima e o diagrama conceitual vai no marcador de print.')

add_heading(doc, '5. Conclusão', 13)
add_body(doc,
 'O que fixou o conteúdo pra mim foi enxergar a tabela pedidos não como "mais uma tabela", mas como a '
 'tradução de um relacionamento N:N que não cabia direto entre clientes e pizzas. Modelar primeiro no '
 'papel (conceitual e lógico) e só depois escrever os CREATE TABLE deixou o físico quase automático — '
 'cada entidade virou uma tabela e cada cardinalidade virou uma chave estrangeira.')

page_break(doc)

# =====================================================================
# RELATORIO 02 - COMANDOS DML (PIZZARIA)
# =====================================================================
report_header(doc, 'Comandos DML (INSERT, SELECT, UPDATE e DELETE)', 2)

add_heading(doc, '1. Introdução', 13)
add_body(doc,
 'Com as tabelas da pizzaria já criadas, esta aula foi sobre DML (Data Manipulation Language), que é a '
 'parte do SQL que mexe nos dados em si — diferente do DDL, que mexe na estrutura. São quatro comandos: '
 'INSERT pra adicionar linhas, SELECT pra consultar, UPDATE pra alterar registros que já existem e DELETE '
 'pra remover. O que eu mais tive que ter cuidado foi com o WHERE: tanto no UPDATE quanto no DELETE, '
 'esquecer o filtro significa alterar ou apagar a tabela inteira de uma vez.')

add_heading(doc, '2. Desenvolvimento', 13)
add_body(doc,
 'Comecei populando o banco: cadastrei três pizzas, três clientes e três pedidos, sempre respeitando as '
 'chaves estrangeiras (só dá pra criar um pedido apontando pra um cliente e uma pizza que já existem). '
 'Usei tanto o INSERT explícito (listando as colunas) quanto o implícito (sem listar). Depois consultei os '
 'dados com SELECT, inclusive usando uma função de grupo (COUNT) pra contar os pedidos. No desafio fiz '
 'a manutenção dos dados: apliquei um reajuste de 10% no preço de todas as pizzas com um UPDATE '
 'calculado, troquei o endereço de um cliente, apaguei os pedidos que ainda estavam "na fila" e, por fim, '
 'apliquei uma lógica de desconto de 20% só na pizza Marguerita.')

add_heading(doc, '3. Código comentado', 13)
add_subtitle(doc, 'Atividade (Exercício Prático 1)')
add_filelabel(doc, '01_inserts.sql')
add_code(doc,
 '-- cadastro as pizzas (INSERT explícito: listo as colunas)\n'
 "insert into pizzas (id_pizza, nome_pizza, preco) values (1, 'Marguerita', 40.00);\n"
 "insert into pizzas (id_pizza, nome_pizza, preco) values (2, 'Calabresa',  50.00);\n"
 "insert into pizzas values (3, 'Portuguesa', 55.00);  -- implícito: sigo a ordem das colunas\n\n"
 '-- cadastro os clientes\n'
 "insert into clientes (id_cliente, nome, endereco, telefone)\n"
 "values (1, 'Astorbaldo Silva', 'R bananal, 100', '5555455');\n"
 "insert into clientes (id_cliente, nome, endereco, telefone)\n"
 "values (2, 'Fuzobaldo Souza', 'R do prego, 56', '6666566');\n"
 "insert into clientes values (3, 'Antonio Bandeira', 'Rua da caixa dagua, 3', '9990993');\n\n"
 '-- cadastro os pedidos, ligando cliente e pizza (as FKs precisam já existir)\n'
 "insert into pedidos (id_pedido, id_pizza, id_cliente, stat_pedido) values (1, 2, 2, 'em preparo');\n"
 "insert into pedidos (id_pedido, id_pizza, id_cliente, stat_pedido) values (2, 3, 1, 'na fila');\n"
 "insert into pedidos (id_pedido, id_pizza, id_cliente, stat_pedido) values (3, 3, 3, 'na fila');")
add_terminal(doc,
 '1 row inserted.   (x3 pizzas)\n'
 '1 row inserted.   (x3 clientes)\n'
 '1 row inserted.   (x3 pedidos)')

add_filelabel(doc, '02_consultas.sql')
add_code(doc,
 'select * from pizzas;\n'
 'select count(*) as total_pedidos from pedidos;  -- função de grupo: conta os registros')
add_result_table(doc,
 ['ID_PIZZA', 'NOME_PIZZA', 'PRECO'],
 [['1', 'Marguerita', '40'], ['2', 'Calabresa', '50'], ['3', 'Portuguesa', '55']])
add_result_table(doc, ['TOTAL_PEDIDOS'], [['3']], label='')
add_print(doc, 'select * from pizzas e o count dos pedidos')

add_subtitle(doc, 'Desafio (Exercício Prático 2)')
add_body(doc,
 'Aqui veio a manutenção da base. O reajuste usa o próprio valor da coluna no cálculo '
 '(preco = preco * 1.1); o desconto da Marguerita é a mesma ideia, mas com filtro e fator 0.8.')
add_filelabel(doc, '03_desafio_manutencao.sql')
add_code(doc,
 '-- reajuste de 10% em TODAS as pizzas (sem where, de propósito)\n'
 'update pizzas set preco = preco * 1.1;\n\n'
 '-- corrijo o endereço de um cliente específico (com where!)\n'
 "update clientes set endereco = 'Rua do Cano, 12' where id_cliente = 1;\n\n"
 "-- removo os pedidos que ainda estavam na fila\n"
 "delete from pedidos where stat_pedido = 'na fila';\n\n"
 '-- lógica de desconto: 20% só na Marguerita (id_pizza = 1)\n'
 'update pizzas set preco = preco * 0.8 where id_pizza = 1;\n\n'
 'select * from pizzas;')
add_terminal(doc,
 '3 rows updated.   -- reajuste nas pizzas\n'
 '1 row updated.    -- endereço do cliente 1\n'
 '2 rows deleted.   -- pedidos na fila\n'
 '1 row updated.    -- desconto da Marguerita')
add_result_table(doc,
 ['ID_PIZZA', 'NOME_PIZZA', 'PRECO'],
 [['1', 'Marguerita', '35.2'], ['2', 'Calabresa', '55'], ['3', 'Portuguesa', '60.5']])
add_print(doc, 'select * from pizzas depois do reajuste e do desconto')

add_heading(doc, '4. Resultados', 13)
add_body(doc,
 'Os INSERT entraram nas três tabelas respeitando as chaves estrangeiras. No desafio, o reajuste mexeu '
 'nas 3 pizzas (40→44, 50→55, 55→60,50), o endereço do cliente 1 foi atualizado, os 2 pedidos "na fila" '
 'foram apagados (sobrou só o pedido 1, que estava "em preparo") e o desconto deixou a Marguerita em '
 '35,20 (44 × 0,8). Cada saída está reproduzida acima.')

add_heading(doc, '5. Conclusão', 13)
add_body(doc,
 'O que ficou marcado foi o peso do WHERE. No primeiro UPDATE eu deixei sem filtro de propósito, pra '
 'reajustar tudo, e funcionou; mas no DELETE e no desconto, o filtro foi o que evitou apagar/alterar a '
 'tabela inteira. Também sacou bem a diferença entre DDL e DML: a estrutura ficou intacta, eu só mexi no '
 'conteúdo. Usar o valor da própria coluna no cálculo (preco * 1.1) foi o truque que resolveu reajuste e '
 'desconto sem precisar digitar valor nenhum na mão.')

page_break(doc)

# =====================================================================
# RELATORIO 03 - CRIACAO DE VIEWS
# =====================================================================
report_header(doc, 'Criação de Views', 3)

add_heading(doc, '1. Introdução', 13)
add_body(doc,
 'View é uma consulta guardada com um nome, criada a partir de uma ou mais tabelas. O ganho é poder '
 'abstrair ou até restringir o acesso a dados sensíveis: se o pessoal do marketing só precisa ver nome e '
 'cargo dos funcionários, eu crio uma view sem a coluna salário e libero só ela. Manipulo a view igual a '
 'uma tabela, sempre com FROM nome_da_view. Elas se dividem em simples (uma tabela só, sem função de '
 'grupo) e complexas (mais de uma tabela ou com função de grupo). Aproveitei a aula também pra usar '
 'sequence, que gera números sequenciais automáticos — ótimo pra chaves tipo código ou matrícula.')

add_heading(doc, '2. Desenvolvimento', 13)
add_body(doc,
 'Criei a tabela func com seis funcionários e a partir dela montei duas views: a basica, que mostra só nome, '
 'sobrenome e cargo (escondendo o salário), e a completa, que filtra só quem ganha mais de 5000. Depois '
 'dropei a basica pra praticar a remoção. Criei uma sequence (auto) e usei o .nextval pra inserir mais dois '
 'funcionários sem precisar digitar o código na mão. No desafio fui pra uma view complexa de verdade: criei '
 'duas tabelas (departamento e funcionario) ligadas por chave estrangeira e montei uma view com INNER '
 'JOIN, juntando os dados das duas numa consulta só.')

add_heading(doc, '3. Código comentado', 13)
add_subtitle(doc, 'Atividade (Exercício Prático 1)')
add_filelabel(doc, '01_tabela_func.sql')
add_code(doc,
 'create table func(\n'
 '    codfunc   number (10) primary key,\n'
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
add_terminal(doc, 'Table FUNC created.\n6 rows inserted.')

add_filelabel(doc, '02_views.sql')
add_code(doc,
 '-- view SIMPLES: esconde o salário, mostra só o básico\n'
 'create view basica as\n'
 'select nome, sobrenome, cargo from func;\n'
 'select * from basica;\n\n'
 '-- view com filtro: só quem ganha mais de 5000\n'
 'create view completa as\n'
 'select * from func where salario > 5000;\n'
 'select * from completa;\n\n'
 '-- removo a view basica\n'
 'drop view basica;')
add_result_table(doc,
 ['NOME', 'SOBRENOME', 'CARGO'],
 [['Astorgildo', 'Pena', 'Contador'], ['Romualdo', 'Silva', 'Secretário'],
  ['Carlos', 'do Carmo', 'Almoxarife'], ['José', 'Antunes', 'Escriturário'],
  ['Antonio', 'do Souto', 'Caixa'], ['Célia', 'Duarte', 'CEO']], label='Resultado (select * from basica):')
add_result_table(doc,
 ['CODFUNC', 'NOME', 'SOBRENOME', 'CARGO', 'SALARIO'],
 [['1', 'Astorgildo', 'Pena', 'Contador', '5600'], ['6', 'Célia', 'Duarte', 'CEO', '10000']],
 label='Resultado (select * from completa):')
add_print(doc, 'select das views basica e completa')

add_filelabel(doc, '03_sequence.sql')
add_code(doc,
 'create sequence auto\n'
 '    minvalue 7\n'
 '    maxvalue 1000\n'
 '    start with 7\n'
 '    increment by 1\n'
 '    cache 5;\n\n'
 "-- uso o .nextval pra gerar o codfunc automático\n"
 "insert into func values (auto.nextval, 'Gerolina', 'Sousa', 'Jardinagem', 3800);\n"
 "insert into func values (auto.nextval, 'Gebualdo', 'Bacana', 'Compliance', 4800);\n\n"
 'select * from func order by codfunc desc;')
add_result_table(doc,
 ['CODFUNC', 'NOME', 'SOBRENOME', 'CARGO', 'SALARIO'],
 [['8', 'Gebualdo', 'Bacana', 'Compliance', '4800'],
  ['7', 'Gerolina', 'Sousa', 'Jardinagem', '3800'],
  ['6', 'Célia', 'Duarte', 'CEO', '10000'],
  ['5', 'Antonio', 'do Souto', 'Caixa', '3500'],
  ['4', 'José', 'Antunes', 'Escriturário', '4000'],
  ['3', 'Carlos', 'do Carmo', 'Almoxarife', '5000'],
  ['2', 'Romualdo', 'Silva', 'Secretário', '3200'],
  ['1', 'Astorgildo', 'Pena', 'Contador', '5600']])
add_print(doc, 'select * from func order by codfunc desc')

add_subtitle(doc, 'Desafio (Exercício Prático 2)')
add_body(doc,
 'Pra fazer uma view complexa de verdade eu precisava de mais de uma tabela. Criei departamento e '
 'funcionario ligadas por FK e montei a view vw_func_dep com INNER JOIN, que só traz o funcionário quando '
 'existe o departamento correspondente.')
add_filelabel(doc, '04_desafio_view_join.sql')
add_code(doc,
 'create table departamento (\n'
 '    id_dep   number(10) primary key,\n'
 '    nome_dep varchar(30)\n'
 ');\n'
 'create table funcionario (\n'
 '    id_func  number(10) primary key,\n'
 '    nome     varchar(30),\n'
 '    id_dep   number(10) references departamento(id_dep),\n'
 '    salario  number(10,2)\n'
 ');\n\n'
 "insert into departamento values (10, 'Financeiro');\n"
 "insert into departamento values (20, 'Operações');\n"
 "insert into departamento values (30, 'Diretoria');\n\n"
 "insert into funcionario values (1, 'Astorgildo', 10, 5600);\n"
 "insert into funcionario values (2, 'Carlos', 20, 5000);\n"
 "insert into funcionario values (3, 'Célia', 30, 10000);\n"
 "insert into funcionario values (4, 'Gerolina', 20, 3800);\n\n"
 '-- view COMPLEXA: junta as duas tabelas pelo id_dep\n'
 'create view vw_func_dep as\n'
 'select f.nome, f.salario, d.nome_dep\n'
 'from funcionario f\n'
 'inner join departamento d on f.id_dep = d.id_dep;\n\n'
 'select * from vw_func_dep;')
add_result_table(doc,
 ['NOME', 'SALARIO', 'NOME_DEP'],
 [['Astorgildo', '5600', 'Financeiro'], ['Carlos', '5000', 'Operações'],
  ['Célia', '10000', 'Diretoria'], ['Gerolina', '3800', 'Operações']])
add_print(doc, 'select * from vw_func_dep')

add_heading(doc, '4. Resultados', 13)
add_body(doc,
 'A view basica trouxe os 6 funcionários sem a coluna salário, provando a abstração; a completa filtrou só '
 'os dois acima de 5000 (Astorgildo e Célia — o Carlos, com exatos 5000, ficou de fora porque o filtro era '
 '"> 5000"). A sequence gerou os códigos 7 e 8 sozinha, e o order by desc listou os 8 do maior pro menor. '
 'No desafio, o INNER JOIN da view casou cada funcionário com o nome do seu departamento. Os retornos '
 'estão nas tabelas acima.')

add_heading(doc, '5. Conclusão', 13)
add_body(doc,
 'A diferença entre view simples e complexa ficou clara na prática: a basica é só um recorte de uma tabela, '
 'enquanto a vw_func_dep junta duas com JOIN. O que mais me serviu foi entender a view como uma forma '
 'de controlar o que cada pessoa enxerga — esconder o salário não foi um detalhe técnico, foi uma decisão '
 'de quem pode ver o quê. A sequence, por tabela, tirou de mim a preocupação de controlar o código na mão.')

page_break(doc)

# =====================================================================
# RELATORIO 04 - STORED PROCEDURES
# =====================================================================
report_header(doc, 'Stored Procedures (Procedimentos Armazenados)', 4)

add_heading(doc, '1. Introdução', 13)
add_body(doc,
 'Uma stored procedure é um bloco de PL/SQL com nome próprio, guardado dentro do banco, que eu chamo '
 'quando preciso. Em vez de reescrever o mesmo UPDATE ou DELETE toda vez, eu encapsulo a lógica numa '
 'procedure e só executo passando os parâmetros. Crio com CREATE OR REPLACE PROCEDURE, declaro os '
 'parâmetros de entrada como IN, e o corpo fica entre IS/BEGIN/END. O OR REPLACE é prático porque deixa '
 'eu recompilar a procedure por cima da anterior sem precisar dropar antes.')

add_heading(doc, '2. Desenvolvimento', 13)
add_body(doc,
 'Criei a tabela alunos com chave primária no cd_aluno e uma sequence (SQ_ALUNO) com incremento de 10 '
 'pra gerar os códigos. Cadastrei três alunos como "Matriculado". Depois escrevi a procedure aprova_aluno, '
 'que recebe o código do aluno por parâmetro IN e faz um UPDATE no status pra "APROVADO" — passo o '
 'código por parâmetro porque é quem chama a procedure que sabe qual aluno aprovar. No desafio fiz a '
 'exclui_aluno, que recebe o nome e apaga o aluno; usei lower() na comparação pra não depender de '
 'maiúscula/minúscula no nome digitado.')

add_heading(doc, '3. Código comentado', 13)
add_subtitle(doc, 'Atividade (Exercício Prático 1)')
add_filelabel(doc, '01_tabela_alunos.sql')
add_code(doc,
 'create table alunos (\n'
 '    nome      varchar2(20),\n'
 '    sobrenome varchar2(11),\n'
 '    cd_aluno  number(30),\n'
 '    status    varchar2(30),\n'
 '    primary key (cd_aluno)\n'
 ');\n\n'
 'create sequence SQ_ALUNO\n'
 '    minvalue 1\n'
 '    maxvalue 10000\n'
 '    start with 1\n'
 '    increment by 10\n'
 '    cache 5;\n\n'
 "-- cd_aluno gerado pela sequence: 1, 11, 21...\n"
 "insert into alunos values ('Marcelo', 'Diniz', sq_aluno.nextval, 'Matriculado');\n"
 "insert into alunos values ('Astorbaldo', 'Silva', sq_aluno.nextval, 'Matriculado');\n"
 "insert into alunos values ('Gerolina', 'Souza', sq_aluno.nextval, 'Matriculado');")
add_terminal(doc, 'Table ALUNOS created.\nSequence SQ_ALUNO created.\n1 row inserted.   (x3)')

add_filelabel(doc, '02_aprova_aluno.sql')
add_code(doc,
 '-- recebo o código por parâmetro IN porque quem chama é que sabe qual aluno aprovar\n'
 'create or replace procedure aprova_aluno (p_cdaluno in number)\n'
 'is\n'
 'begin\n'
 "    update alunos\n"
 "    set status = 'APROVADO'\n"
 '    where cd_aluno = p_cdaluno;\n'
 'end;\n\n'
 '-- executo a procedure aprovando o aluno de código 11 (Astorbaldo)\n'
 'execute aprova_aluno(11);\n'
 'select * from alunos;')
add_terminal(doc, 'Procedure APROVA_ALUNO compiled.\nStatement processed.')
add_result_table(doc,
 ['NOME', 'SOBRENOME', 'CD_ALUNO', 'STATUS'],
 [['Marcelo', 'Diniz', '1', 'Matriculado'],
  ['Astorbaldo', 'Silva', '11', 'APROVADO'],
  ['Gerolina', 'Souza', '21', 'Matriculado']])
add_print(doc, 'select * from alunos depois do aprova_aluno(11)')

add_subtitle(doc, 'Desafio (Exercício Prático 2)')
add_body(doc,
 'A exclui_aluno recebe o nome como VARCHAR e apaga o registro. O detalhe foi o lower(nome) = p_nome: '
 'assim eu posso chamar com "marcelo" em minúsculo que ele acha o "Marcelo" cadastrado com maiúscula.')
add_filelabel(doc, '03_exclui_aluno.sql')
add_code(doc,
 'create or replace procedure exclui_aluno (p_nome in varchar)\n'
 'is\n'
 'begin\n'
 '    delete from alunos\n'
 '    where lower(nome) = p_nome;   -- comparo tudo em minúsculo pra não depender da grafia\n'
 'end;\n\n'
 "-- chamo passando o nome em minúsculo de propósito\n"
 "execute exclui_aluno('marcelo');\n"
 'select * from alunos;')
add_terminal(doc, 'Procedure EXCLUI_ALUNO compiled.\nStatement processed.')
add_result_table(doc,
 ['NOME', 'SOBRENOME', 'CD_ALUNO', 'STATUS'],
 [['Astorbaldo', 'Silva', '11', 'APROVADO'],
  ['Gerolina', 'Souza', '21', 'Matriculado']])
add_print(doc, 'select * from alunos depois do exclui_aluno(\'marcelo\')')

add_heading(doc, '4. Resultados', 13)
add_body(doc,
 'As duas procedures compilaram sem erro. O aprova_aluno(11) mudou só o status do Astorbaldo pra '
 'APROVADO, deixando os outros dois intactos — prova de que o parâmetro IN no WHERE mirou no aluno '
 'certo. O exclui_aluno(\'marcelo\') removeu o Marcelo mesmo eu tendo digitado o nome em minúsculo, '
 'graças ao lower(). Os SELECT antes e depois mostram a tabela mudando a cada chamada.')

add_heading(doc, '5. Conclusão', 13)
add_body(doc,
 'O que fez sentido foi pensar a procedure como uma ação pronta que fica morando no banco: em vez de '
 'lembrar o UPDATE inteiro toda vez que preciso aprovar alguém, eu só chamo aprova_aluno e passo o '
 'código. Os parâmetros IN são o que deixam isso reutilizável — a mesma procedure serve pra qualquer '
 'aluno. E o lower() no exclui_aluno me mostrou um cuidado real: nome é texto, e texto tem maiúscula e '
 'minúscula, então comparar tudo no mesmo caso evita não encontrar o registro por uma bobagem de grafia.')

# ----------------- salvar -----------------
out = '/home/user/Banco-de-Dados/relatorios-bd/Relatorio_BancoDeDados_Praticas.docx'
doc.save(out)
print('OK ->', out)
