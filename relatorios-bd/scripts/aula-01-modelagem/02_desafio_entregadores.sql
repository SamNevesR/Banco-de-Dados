create table entregadores (
    id_entregador number (10) primary key,
    nome          varchar(30),
    veiculo       varchar(20)
);

alter table pedidos
    add (id_entregador number(10) references entregadores(id_entregador));
