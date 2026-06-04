insert into departamento values (40, 'Marketing');

select f.nome, f.salario, d.nome_dep
from funcionario f inner join departamento d on f.id_dep = d.id_dep;

select d.nome_dep, f.nome
from departamento d left join funcionario f on d.id_dep = f.id_dep;

select F.last_name, F.salary, D.department_name, C.job_title
from hr.employees F
join hr.departments D on F.department_id = D.department_id
join hr.jobs C        on F.job_id = C.job_id
where F.salary between 2000 and 4000;
