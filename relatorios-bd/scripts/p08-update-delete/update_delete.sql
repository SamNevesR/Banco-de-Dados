update cadastro set salario = salario * 1.1;
update cadastro set endereco = 'Centro 50' where nome = 'Mario';
select nome, sobrenome, salario from cadastro;

delete from cadastro where salario < 1000;
select nome, sobrenome, salario from cadastro;
