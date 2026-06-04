create table clientes (
    id_cliente  number  (10) primary key,
    nome        varchar (30),
    endereco    varchar (30),
    telefone    varchar (20)
);

create table pizzas (
    id_pizza    number  (10) primary key,
    nome_pizza  varchar (20),
    preco       number  (10,2)
);

create table pedidos (
    id_pedido   number (10) primary key,
    id_cliente  number (10) not null references clientes (id_cliente),
    id_pizza    number (10) not null references pizzas   (id_pizza),
    stat_pedido varchar(20)
);

describe clientes;
describe pizzas;
describe pedidos;
