-- ============================================================
--  Tabela "respostas_quesitos" — Robô Resposta aos Quesitos (INAS/DF)
--  1 linha por documento gerado, com upsert pelas GUIAS: regerar a
--  resposta das mesmas guias atualiza a linha, sem duplicar.
--  Rodar no SQL Editor do Supabase (mesmo projeto do Robô Parecer).
-- ============================================================
--  LGPD: sem nome e sem carteirinha do beneficiário, pela mesma
--  decisão adotada na tabela 'pareceres'. O que fica é o que serve de
--  estatística (idade, data de adesão) e o que identifica o processo
--  operacional (as guias).
-- ============================================================

create table public.respostas_quesitos (
    id                  bigint generated always as identity primary key,
    created_at          timestamptz not null default now(),

    -- ----- identificação -----
    --  Guias normalizadas pelo robô: só dígitos, ordenadas, separadas por
    --  vírgula ("10814349,11672188"). A normalização é o que impede a mesma
    --  dupla em ordem diferente de criar duas linhas.
    guias               text not null,
    data_documento      date,                   -- data que sai no topo do documento
    arquivo             text,                   -- nome do .docx gerado

    --  Semente da 2ª fase (sistema de gestão das respostas). Entra agora só
    --  para não exigir migração depois; hoje o robô sempre grava 'concluido'.
    status              text not null default 'concluido',

    -- ----- beneficiário (sem dado nominal) -----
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
    m_resposta          text,
    m_justificativa     text,
    n_percentuais       text,                   -- percentuais de coparticipação mantidos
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

    -- upsert do robô: regerar as mesmas guias atualiza a linha
    constraint respostas_quesitos_guias_key unique (guias),

    -- ----- travas de integridade -----
    constraint respostas_quesitos_status_ck check (
        status in ('pendente', 'concluido')),
    constraint respostas_quesitos_valores_ck check (
        coalesce(qtd_itens, 0) >= 0 and coalesce(valor_total, 0) >= 0)
);

comment on table public.respostas_quesitos is
    'Respostas aos quesitos do INAS/DF geradas pelo robô (1 linha por conjunto de guias).';

-- Índices para os cruzamentos mais prováveis
create index respostas_quesitos_created_at_idx on public.respostas_quesitos (created_at);
create index respostas_quesitos_guias_idx      on public.respostas_quesitos (guias);
create index respostas_quesitos_status_idx     on public.respostas_quesitos (status);
create index respostas_quesitos_carencia_idx   on public.respostas_quesitos (carencia_pendente);

-- ============================================================
--  RLS — mesma política da tabela 'pareceres': a chave anon fica
--  EMBUTIDA no .exe distribuído, então ela só pode INSERT e UPDATE.
--  Sem SELECT nem DELETE: uma chave vazada não lê nem apaga o histórico.
--  O robô faz INSERT e, no 23505 (guias já registradas), UPDATE —
--  upsert sem o ON CONFLICT do PostgREST, que exigiria policy de SELECT.
--  (A service_role key, usada pelo dashboard, ignora o RLS.)
-- ============================================================
alter table public.respostas_quesitos enable row level security;

create policy "anon insere respostas" on public.respostas_quesitos
    for insert to anon
    with check (true);

create policy "anon atualiza respostas (upsert)" on public.respostas_quesitos
    for update to anon
    using (true) with check (true);

-- ============================================================
--  CONSULTAS DE REFERÊNCIA
-- ============================================================
-- Volume de respostas emitidas no período:
--   select count(*) from respostas_quesitos
--    where created_at >= :inicio and created_at < :fim;
--
-- Quantas ainda estavam em carência:
--   select carencia_pendente, count(*)
--     from respostas_quesitos group by carencia_pendente;
--
-- Natureza do atendimento (urgência x emergência x eletiva):
--   select i_resposta, count(*) from respostas_quesitos group by i_resposta;
--
-- Valor total envolvido no período:
--   select sum(valor_total), avg(valor_total), sum(qtd_itens)
--     from respostas_quesitos where created_at >= :inicio;
--
-- Enquadramento no rol (quesitos e/f) x viabilidade administrativa:
--   select resposta_e, resposta_f, l_texto, count(*)
--     from respostas_quesitos group by resposta_e, resposta_f, l_texto;
--
-- 2ª fase (gestão): fila de pendentes
--   select guias, created_at from respostas_quesitos
--    where status = 'pendente' order by created_at;
-- ============================================================
