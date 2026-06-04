select * from hr.employees where salary between 6000 and 9000;
select * from hr.employees where job_id in ('FI_ACCOUNT', 'FI_MGR');
select first_name, salary, salary * 1.2 as com_aumento from hr.employees where salary < 4000;
select * from hr.departments where department_name like 'A%';
select * from hr.departments where department_name like '%g';
select * from hr.departments where department_name like '%atio%';
