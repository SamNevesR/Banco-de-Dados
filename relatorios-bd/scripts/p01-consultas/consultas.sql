select first_name, last_name, phone_number from hr.employees;
select employee_id, department_id from hr.job_history;
select * from hr.employees where first_name = 'Alexander';
select * from hr.employees where job_id = 'IT_PROG';
select first_name, last_name, hire_date from hr.employees where hire_date = '03-JAN-06';
select first_name, salary from hr.employees where salary >= 9000;
