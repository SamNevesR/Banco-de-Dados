create or replace procedure aprova_aluno (p_cdaluno in number)
is
begin
    update alunos
    set status = 'APROVADO'
    where cd_aluno = p_cdaluno;
end;

execute aprova_aluno(11);
select * from alunos;
