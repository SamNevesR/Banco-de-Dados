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
