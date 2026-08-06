-- Rode este script inteiro no SQL Editor do seu projeto Supabase (Supabase > SQL Editor > New query).

create table if not exists app_state (
  key text primary key,
  value text,
  updated_at timestamptz default now()
);

alter table app_state enable row level security;

-- ATENÇÃO: esta política libera leitura e escrita para qualquer pessoa que tenha a
-- URL e a chave "anon" do projeto (que ficam visíveis no código do site publicado).
-- Isso é aceitável para um piloto controlado, mas NÃO é seguro para dados sensíveis
-- em produção real — veja o README para o caminho de evolução (Supabase Auth).
create policy "allow all for anon" on app_state
  for all
  using (true)
  with check (true);
