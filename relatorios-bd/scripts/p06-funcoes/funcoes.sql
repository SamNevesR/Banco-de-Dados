select upper(nome) as nome_maiusculo, lower(sobrenome) as sobrenome_minusculo,
       length(sobrenome) as tamanho, substr(nome, 1, 3) as inicio_nome
from cadastro;

select round(123.456, 2) as arredonda, trunc(123.456, 2) as trunca, mod(10, 3) as resto from dual;

select initcap(nome)||' '||upper(sobrenome) as nome_completo,
       round(salario * 1.1, 2) as salario_reajustado
from cadastro;
