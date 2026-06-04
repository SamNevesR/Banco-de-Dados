create table func(
    codfunc   number (10) primary key,
    nome      varchar (30),
    sobrenome varchar (30),
    cargo     varchar (30),
    salario   number (10, 2)
);

insert into func values (1, 'Astorgildo', 'Pena', 'Contador', 5600);
insert into func values (2, 'Romualdo', 'Silva', 'Secretário', 3200);
insert into func values (3, 'Carlos', 'do Carmo', 'Almoxarife', 5000);
insert into func values (4, 'José', 'Antunes', 'Escriturário', 4000);
insert into func values (5, 'Antonio', 'do Souto', 'Caixa', 3500);
insert into func values (6, 'Célia', 'Duarte', 'CEO', 10000);

create view basica as select nome, sobrenome, cargo from func;
select * from basica;
create view completa as select * from func where salario > 5000;
select * from completa;
drop view basica;

create sequence auto minvalue 7 maxvalue 1000 start with 7 increment by 1 cache 5;
insert into func values (auto.nextval, 'Gerolina', 'Sousa', 'Jardinagem', 3800);
insert into func values (auto.nextval, 'Gebualdo', 'Bacana', 'Compliance', 4800);
select * from func order by codfunc desc;

create table departamento (
    id_dep   number(10) primary key,
    nome_dep varchar(30)
);
create table funcionario (
    id_func  number(10) primary key,
    nome     varchar(30),
    id_dep   number(10) references departamento(id_dep),
    salario  number(10,2)
);
insert into departamento values (10, 'Financeiro');
insert into departamento values (20, 'Operações');
insert into departamento values (30, 'Diretoria');
insert into funcionario values (1, 'Astorgildo', 10, 5600);
insert into funcionario values (2, 'Carlos', 20, 5000);
insert into funcionario values (3, 'Célia', 30, 10000);
insert into funcionario values (4, 'Gerolina', 20, 3800);

create view vw_func_dep as
select f.nome, f.salario, d.nome_dep
from funcionario f inner join departamento d on f.id_dep = d.id_dep;
select * from vw_func_dep;
