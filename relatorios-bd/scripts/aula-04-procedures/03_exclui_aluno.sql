create or replace procedure exclui_aluno (p_nome in varchar)
is
begin
    delete from alunos
    where lower(nome) = p_nome;
end;

execute exclui_aluno('marcelo');
select * from alunos;
