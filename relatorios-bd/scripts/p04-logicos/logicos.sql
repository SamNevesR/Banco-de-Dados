select * from cadastro where salario > 2000 and nome like 'M%';
select * from cadastro where salario < 1000 or salario > 7000;
select nome, sobrenome, salario from cadastro order by salario desc;
select nome||' '||sobrenome||' ganha R$ '||salario as folha from cadastro order by salario desc;
