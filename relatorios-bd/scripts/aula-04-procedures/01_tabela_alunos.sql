create table alunos (
    nome      varchar2(20),
    sobrenome varchar2(11),
    cd_aluno  number(30),
    status    varchar2(30),
    primary key (cd_aluno)
);

create sequence SQ_ALUNO
    minvalue 1
    maxvalue 10000
    start with 1
    increment by 10
    cache 5;

insert into alunos values ('Marcelo', 'Diniz', sq_aluno.nextval, 'Matriculado');
insert into alunos values ('Astorbaldo', 'Silva', sq_aluno.nextval, 'Matriculado');
insert into alunos values ('Gerolina', 'Souza', sq_aluno.nextval, 'Matriculado');
