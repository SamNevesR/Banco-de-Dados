update pizzas set preco = preco * 1.1;
update clientes set endereco = 'Rua do Cano, 12' where id_cliente = 1;
delete from pedidos where stat_pedido = 'na fila';
update pizzas set preco = preco * 0.8 where id_pizza = 1;
select * from pizzas;
