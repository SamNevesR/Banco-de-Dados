create table cadastro (
    nome        varchar2(30),
    sobrenome   varchar2(30),
    salario     number (10,2),
    endereco    varchar2(30),
    dt_cadastro date
);

insert into cadastro values ('Marcelo', 'Diniz', 1000, 'Piracema 100', sysdate);
insert into cadastro values ('Fernando', 'Romero', 2000, 'Correia 100', sysdate);
insert into cadastro values ('Carlos', 'Martins', 2500, 'Siria 100', sysdate);
insert into cadastro values ('Miguel', 'Carmim', 4000, 'Piaiu 100', sysdate);
insert into cadastro values ('Camila', 'Pacheco', 8000, 'Sao Jorge 84', sysdate);
insert into cadastro values ('Marina', 'Augusto', 1400, 'Nova Tatuape 100', sysdate);
insert into cadastro values ('Roberto', 'Eduardo', 800, 'Jurubatuba 505', sysdate);
insert into cadastro values ('Eduardo', 'Gomes', 1000, 'Estrela 14', sysdate);
insert into cadastro values ('Mario', 'Temer', 3500, 'Moreira 10', sysdate);
insert into cadastro values ('Marcelo', 'Juracy', 7350, 'Santa Elvira 100', sysdate);

describe cadastro;
select * from cadastro;
select * from cadastro where nome in ('Marina', 'Eduardo');
select nome, sobrenome, salario, salario*12 as Anual from cadastro;
select nome||' '||sobrenome||' tem o salario de R$ '||salario from cadastro;
select nome, sobrenome from cadastro where nome not in ('Carlos', 'Fernando');
select * from cadastro where salario <> 1000;
