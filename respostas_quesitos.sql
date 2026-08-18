-- ============================================================
--  Robô Resposta aos Quesitos (INAS/DF) — tabela, RLS e view do painel
--  Rodar inteiro no SQL Editor do Supabase (mesmo projeto do Robô Parecer).
--
--  IDEMPOTENTE: pode rodar de novo sem quebrar. Serve tanto para a base
--  nova quanto para quem já rodou a versão anterior deste arquivo.
--
--  Modelo de acesso (importante, não mexer sem entender):
--    - o ROBÔ escreve com a chave anon -> policies de INSERT e UPDATE, mais a
--      de SELECT, sem a qual o `UPDATE ... WHERE guias` não enxerga a linha e
--      o upsert falha em silêncio (ver seção 4);
--    - o PAINEL lê com a mesma chave anon, pela VIEW vw_respostas_quesitos,
--      que não expõe idade nem data de adesão;
--    - o que mantém os dados do beneficiário fora do alcance da chave pública
--      (ela fica visível no bundle do navegador) é PRIVILÉGIO DE COLUNA: a
--      anon só tem SELECT nas colunas públicas. Vale para a tabela e para a
--      view, que roda como security_invoker.
-- ============================================================

-- ------------------------------------------------------------
--  1. Tabela
-- ------------------------------------------------------------
create table if not exists public.respostas_quesitos (
    id                  bigint generated always as identity primary key,
    created_at          timestamptz not null default now(),

    -- ----- identificação -----
    --  Guias normalizadas pelo robô: só dígitos, ordenadas, separadas por
    --  vírgula ("10814349,11672188"). A normalização é o que impede a mesma
    --  dupla em ordem diferente de criar duas linhas.
    guias               text not null,
    --  String vazia quando nao informado, NUNCA null: a chave e composta com
    --  as guias, e no PostgreSQL cada null conta como distinto -- com null, os
    --  casos sem processo voltariam a duplicar a cada geracao.
    numero_processo     text not null default '',
    data_documento      date,                   -- data que sai no topo do documento
    arquivo             text,                   -- nome do .docx gerado

    --  Semente da 2ª fase (gestão das respostas). Hoje o robô grava sempre
    --  'concluido'.
    status              text not null default 'concluido',

    -- ----- beneficiário: sem dado nominal, e fora da view do painel -----
    idade_beneficiario  smallint,
    data_adesao         date,                   -- quesito a)

    -- ----- quesito b) -----
    motivo_negativa     text,

    -- ----- quesito c) -----
    carencia_pendente   boolean,                -- null = não respondido
    carencia_lab        text,
    carencia_demais     text,
    carencia_parto      text,
    carencia_urgencia   text,
    carencia_consultas  text,
    carencia_exames     text,

    -- ----- quesitos d) a s): resposta curta + justificativa -----
    resposta_d          text,
    justificativa_d     text,
    resposta_e          text,
    justificativa_e     text,
    resposta_f          text,
    justificativa_f     text,
    resposta_g          text,
    justificativa_g     text,
    h_texto             text,                   -- tratamento adequado / avaliação
    i_resposta          text,                   -- urgência | emergência | eletiva
    i_observacao        text,
    j_opcao             text,                   -- sim | não (SUS)
    j_texto             text,
    k_opcao             text,                   -- sim | não (Rol da ANS)
    k_texto             text,
    l_texto             text,                   -- viabilidade administrativa
    l_justificativa     text,
    m_resposta          text,
    m_justificativa     text,
    n_percentuais       text,                   -- coparticipação mantida no documento
    resposta_o          text,
    justificativa_o     text,
    resposta_p          text,
    justificativa_p     text,
    resposta_q          text,
    justificativa_q     text,
    resposta_r          text,
    justificativa_r     text,
    resposta_s          text,
    justificativa_s     text,
    t_texto             text,                   -- valor mensal, contínuo ou único

    -- ----- itens das guias (quesito t) -----
    qtd_itens           smallint,
    valor_total         numeric(14,2),

    -- ----- assinatura -----
    assinatura_nome     text,
    assinatura_cargo    text,

    -- upsert do robô: regerar o mesmo processo + guias atualiza a linha
    constraint respostas_quesitos_chave_key unique (numero_processo, guias),

    -- ----- travas de integridade -----
    constraint respostas_quesitos_status_ck check (
        status in ('pendente', 'concluido')),
    constraint respostas_quesitos_valores_ck check (
        coalesce(qtd_itens, 0) >= 0 and coalesce(valor_total, 0) >= 0)
);

comment on table public.respostas_quesitos is
    'Respostas aos quesitos do INAS/DF geradas pelo robô (1 linha por conjunto de guias).';

-- ------------------------------------------------------------
--  2. Colunas que o robô sabe descartar sozinho (COLUNAS_OPCIONAIS no
--     robo_quesitos.py). Ficam aqui para a base antiga alcançar a nova
--     versão sem recriar nada: enquanto não rodar, o robô registra sem
--     elas e avisa no popup, em vez de perder o registro inteiro.
-- ------------------------------------------------------------
alter table public.respostas_quesitos add column if not exists status             text not null default 'concluido';
alter table public.respostas_quesitos add column if not exists idade_beneficiario smallint;
alter table public.respostas_quesitos add column if not exists assinatura_cargo   text;
alter table public.respostas_quesitos add column if not exists n_percentuais      text;
alter table public.respostas_quesitos add column if not exists l_justificativa    text;
alter table public.respostas_quesitos add column if not exists numero_processo    text not null default '';

-- ------------------------------------------------------------
--  2b. Chave do upsert: de (guias) para (numero_processo, guias).
--      O mesmo conjunto de guias pode aparecer em processos diferentes, e a
--      fase 2 (gestao) enxerga o caso pelo processo. As linhas ja gravadas
--      ficam com processo = '' e continuam unicas pelas guias.
-- ------------------------------------------------------------
alter table public.respostas_quesitos drop constraint if exists respostas_quesitos_guias_key;
do $$
begin
    if not exists (select 1 from pg_constraint
                    where conrelid = 'public.respostas_quesitos'::regclass
                      and conname = 'respostas_quesitos_chave_key') then
        alter table public.respostas_quesitos
            add constraint respostas_quesitos_chave_key unique (numero_processo, guias);
    end if;
end $$;

-- ------------------------------------------------------------
--  3. Índices
-- ------------------------------------------------------------
create index if not exists respostas_quesitos_created_at_idx on public.respostas_quesitos (created_at);
create index if not exists respostas_quesitos_guias_idx      on public.respostas_quesitos (guias);
create index if not exists respostas_quesitos_status_idx     on public.respostas_quesitos (status);
create index if not exists respostas_quesitos_carencia_idx   on public.respostas_quesitos (carencia_pendente);
create index if not exists respostas_quesitos_data_doc_idx   on public.respostas_quesitos (data_documento);
create index if not exists respostas_quesitos_processo_idx   on public.respostas_quesitos (numero_processo);

-- ------------------------------------------------------------
--  4. RLS + policies
--
--  O robô faz INSERT e, no 23505 (guias já registradas), UPDATE — upsert na
--  mão. Sem DELETE para a anon: uma chave vazada não apaga a base.
--
--  ⚠️ POR QUE EXISTE UMA POLICY DE SELECT AQUI (não remova achando que é
--  descuido): no PostgreSQL, `UPDATE ... WHERE guias = '...'` precisa LER a
--  linha para avaliar o filtro, e essa leitura passa pelas policies de SELECT.
--  Sem SELECT, o PATCH do robô volta 204 tendo afetado ZERO linhas, em
--  silêncio — o registro parece atualizado e não está. Isso foi observado na
--  prática antes desta correção.
--
--  A privacidade não vem mais do RLS, e sim de PRIVILÉGIO DE COLUNA logo
--  abaixo: a anon recebe SELECT apenas nas colunas que já são públicas pela
--  view. idade_beneficiario e data_adesao continuam inalcançáveis pela chave
--  pública, tanto na tabela quanto na view.
-- ------------------------------------------------------------
alter table public.respostas_quesitos enable row level security;

drop policy if exists "anon insere respostas" on public.respostas_quesitos;
create policy "anon insere respostas" on public.respostas_quesitos
    for insert to anon
    with check (true);

drop policy if exists "anon atualiza respostas (upsert)" on public.respostas_quesitos;
create policy "anon atualiza respostas (upsert)" on public.respostas_quesitos
    for update to anon
    using (true) with check (true);

drop policy if exists "anon localiza a linha do upsert" on public.respostas_quesitos;
create policy "anon localiza a linha do upsert" on public.respostas_quesitos
    for select to anon
    using (true);

--  Privilégio de coluna: a anon perde o SELECT amplo e recebe de volta só as
--  colunas públicas. Um "select=idade_beneficiario" na tabela passa a ser
--  negado pelo banco, e não por confiança na aplicação.
--  (INSERT e UPDATE continuam valendo para TODAS as colunas — o robô precisa
--  gravar a idade; ele só não pode lê-la de volta.)
revoke select on public.respostas_quesitos from anon;
grant select (
    id, created_at, guias, numero_processo, data_documento, arquivo, status,
    motivo_negativa,
    carencia_pendente, carencia_lab, carencia_demais, carencia_parto,
    carencia_urgencia, carencia_consultas, carencia_exames,
    resposta_d, justificativa_d,
    resposta_e, justificativa_e,
    resposta_f, justificativa_f,
    resposta_g, justificativa_g,
    h_texto,
    i_resposta, i_observacao,
    j_opcao, j_texto,
    k_opcao, k_texto,
    l_texto, l_justificativa,
    m_resposta, m_justificativa,
    n_percentuais,
    resposta_o, justificativa_o,
    resposta_p, justificativa_p,
    resposta_q, justificativa_q,
    resposta_r, justificativa_r,
    resposta_s, justificativa_s,
    t_texto,
    qtd_itens, valor_total,
    assinatura_nome, assinatura_cargo
) on public.respostas_quesitos to anon;

-- ------------------------------------------------------------
--  5. View do painel
--     O dashboard é 100% front-end e a chave anon fica visível no bundle,
--     então ele NÃO lê a tabela: lê esta view, que deixa de fora
--     idade_beneficiario e data_adesao. Assim "nunca mostrar dados do
--     beneficiário" vira uma trava do banco, não uma promessa da tela.
--
--     A view roda com SECURITY INVOKER (ver o alter logo abaixo): ela respeita
--     o RLS e os privilégios de coluna de QUEM CHAMA, em vez de rodar como
--     dono. A privacidade fica em duas camadas — a lista de colunas da view e
--     o privilégio de coluna da seção 4.
--
--     ⚠️ DEPENDÊNCIA, não mexa sem entender: a view só devolve linhas porque a
--     tabela tem a policy de SELECT para anon. Essa policy não está lá por
--     acaso — o upsert do robô precisa dela (o `UPDATE ... WHERE guias` tem de
--     enxergar a linha). Remover a policy quebra AS DUAS coisas de uma vez: o
--     painel fica vazio E o registro volta a falhar em silêncio.
--
--     No Table Editor a view aparece como "Unrestricted": é assim para toda
--     view, que não tem RLS próprio. Não é sinal de que falta proteção.
-- ------------------------------------------------------------
--  DROP + CREATE, e nao "create or replace": o replace so aceita coluna nova
--  no FIM da lista. Como numero_processo entrou no meio (logo apos guias), o
--  replace recusa com "cannot change name of view column" -- e, como o SQL
--  Editor roda o script em transacao, o erro derruba o restante junto. Ao
--  acrescentar coluna no meio da lista de novo, mantenha este drop.
drop view if exists public.vw_respostas_quesitos;
create view public.vw_respostas_quesitos as
select
    id, created_at, guias, numero_processo, data_documento, arquivo, status,
    motivo_negativa,
    carencia_pendente, carencia_lab, carencia_demais, carencia_parto,
    carencia_urgencia, carencia_consultas, carencia_exames,
    resposta_d, justificativa_d,
    resposta_e, justificativa_e,
    resposta_f, justificativa_f,
    resposta_g, justificativa_g,
    h_texto,
    i_resposta, i_observacao,
    j_opcao, j_texto,
    k_opcao, k_texto,
    l_texto, l_justificativa,
    m_resposta, m_justificativa,
    n_percentuais,
    resposta_o, justificativa_o,
    resposta_p, justificativa_p,
    resposta_q, justificativa_q,
    resposta_r, justificativa_r,
    resposta_s, justificativa_s,
    t_texto,
    qtd_itens, valor_total,
    assinatura_nome, assinatura_cargo
from public.respostas_quesitos;

comment on view public.vw_respostas_quesitos is
    'Leitura pública do painel: tudo da tabela EXCETO idade_beneficiario e data_adesao.';

--  Sem isto a view seria SECURITY DEFINER (o padrão) e furaria o RLS da tabela
--  — era o desenho antigo, de quando a tabela ainda não tinha policy de SELECT.
alter view public.vw_respostas_quesitos set (security_invoker = on);

grant select on public.vw_respostas_quesitos to anon;

-- ============================================================
--  CONFERÊNCIA — rode depois e compare com o esperado
-- ============================================================
-- 1) A view devolve linhas e não tem coluna de beneficiário:
--    select * from public.vw_respostas_quesitos limit 1;
--
-- 2) As policies (esperado: 3 linhas — insert, update e select):
--    select policyname, cmd from pg_policies
--     where tablename = 'respostas_quesitos';
--
-- 3) O que a anon pode ler coluna a coluna (esperado: a lista pública, SEM
--    idade_beneficiario e data_adesao):
--    select column_name from information_schema.column_privileges
--     where table_name = 'respostas_quesitos' and grantee = 'anon'
--       and privilege_type = 'SELECT' order by column_name;
--
-- 4) Pelo REST, com a chave anon (no SQL Editor você é postgres, então lá
--    tudo funciona e o teste não valeria):
--      curl "$URL/rest/v1/vw_respostas_quesitos?select=id" -H "apikey: $ANON"
--        -> a lista
--      curl "$URL/rest/v1/respostas_quesitos?select=idade_beneficiario" -H "apikey: $ANON"
--        -> 403 permission denied for column
--      curl -X PATCH "$URL/rest/v1/respostas_quesitos?guias=eq.<uma_guia>" ...
--        -> tem de afetar 1 linha (era isto que voltava 204 com zero linhas)
-- ============================================================

-- ============================================================
--  CONSULTAS DE REFERÊNCIA (as mesmas que o painel calcula)
-- ============================================================
-- Volume e valores do período:
--   select count(*), sum(valor_total), avg(valor_total), sum(qtd_itens)
--     from vw_respostas_quesitos
--    where data_documento >= :inicio and data_documento < :fim;
--
-- Enquadramento (quesitos d, e, f, g):
--   select resposta_e, resposta_f, count(*)
--     from vw_respostas_quesitos group by resposta_e, resposta_f;
--
-- Carência pendente:
--   select carencia_pendente, count(*)
--     from vw_respostas_quesitos group by carencia_pendente;
--
-- Natureza do atendimento e viabilidade administrativa:
--   select i_resposta, l_texto, count(*)
--     from vw_respostas_quesitos group by i_resposta, l_texto;
--
-- 2ª fase (gestão): fila de pendentes
--   select guias, created_at from vw_respostas_quesitos
--    where status = 'pendente' order by created_at;
-- ============================================================
