create view basica as
select nome, sobrenome, cargo from func;
select * from basica;

create view completa as
select * from func where salario > 5000;
select * from completa;

drop view basica;

create sequence auto
    minvalue 7
    maxvalue 1000
    start with 7
    increment by 1
    cache 5;

insert into func values (auto.nextval, 'Gerolina', 'Sousa', 'Jardinagem', 3800);
insert into func values (auto.nextval, 'Gebualdo', 'Bacana', 'Compliance', 4800);

select * from func order by codfunc desc;
