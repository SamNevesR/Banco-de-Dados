insert into pizzas (id_pizza, nome_pizza, preco) values (1, 'Marguerita', 40.00);
insert into pizzas (id_pizza, nome_pizza, preco) values (2, 'Calabresa',  50.00);
insert into pizzas values (3, 'Portuguesa', 55.00);

insert into clientes (id_cliente, nome, endereco, telefone)
values (1, 'Astorbaldo Silva', 'R bananal, 100', '5555455');
insert into clientes (id_cliente, nome, endereco, telefone)
values (2, 'Fuzobaldo Souza', 'R do prego, 56', '6666566');
insert into clientes values (3, 'Antonio Bandeira', 'Rua da caixa dagua, 3', '9990993');

insert into pedidos (id_pedido, id_pizza, id_cliente, stat_pedido) values (1, 2, 2, 'em preparo');
insert into pedidos (id_pedido, id_pizza, id_cliente, stat_pedido) values (2, 3, 1, 'na fila');
insert into pedidos (id_pedido, id_pizza, id_cliente, stat_pedido) values (3, 3, 3, 'na fila');

select * from pizzas;
select count(*) as total_pedidos from pedidos;
