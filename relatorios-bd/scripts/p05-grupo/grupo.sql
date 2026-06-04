select count(*) as qtd_func, sum(salario) as total_folha, max(salario) as maior_salario,
       min(salario) as menor_salario, round(avg(salario),2) as media_salarial
from cadastro;

select nome, count(*) as qtd from cadastro group by nome;
select nome, count(*) as qtd from cadastro group by nome having count(*) > 1;
