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
from funcionario f
inner join departamento d on f.id_dep = d.id_dep;

select * from vw_func_dep;
