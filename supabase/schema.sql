-- =====================================================================
--  KZ School Timetable — схема базы данных для Supabase (PostgreSQL)
--  Выполните целиком в Supabase → SQL Editor → New query → Run.
-- =====================================================================

create extension if not exists "pgcrypto";

-- ---------- Настройки школы (одна строка, id = 1) ----------
create table if not exists settings (
    id               int primary key default 1 check (id = 1),
    school_name      text    not null default 'Школа',
    academic_year    text    not null default '2026-2027',
    days_per_week    int     not null default 5 check (days_per_week between 5 and 6),
    lessons_per_day  int     not null default 7 check (lessons_per_day between 4 and 14),
    hard_threshold   int     not null default 8,   -- балл трудности, с которого предмет «трудный»
    updated_at       timestamptz not null default now()
);
insert into settings (id) values (1) on conflict do nothing;

-- ---------- Звонки ----------
create table if not exists bells (
    id          uuid primary key default gen_random_uuid(),
    lesson_no   int  not null unique check (lesson_no between 1 and 14),
    start_time  time not null,
    end_time    time not null,
    shift       int  not null default 1 check (shift in (1, 2)),
    check (end_time > start_time)
);

-- ---------- Кабинеты ----------
create table if not exists rooms (
    id         uuid primary key default gen_random_uuid(),
    name       text not null unique,
    room_type  text,                 -- 'общий', 'информатика', 'химия', 'спортзал', ...
    capacity   int  check (capacity is null or capacity > 0)
);

-- ---------- Классы ----------
create table if not exists classes (
    id                   uuid primary key default gen_random_uuid(),
    name                 text not null unique,       -- '5А'
    grade                int  not null check (grade between 0 and 12),  -- 0 = предшкола
    shift                int  not null default 1 check (shift in (1, 2)),
    language             text default 'каз',         -- язык обучения: каз / рус
    students             int  check (students is null or students >= 0),
    groups_count         int  not null default 1 check (groups_count between 1 and 3), -- на сколько подгрупп делится
    home_room_id         uuid references rooms(id) on delete set null,
    first_lesson         int  not null default 1,    -- с какого урока по звонкам начинается день класса (2 смена: 7..)
    max_lessons_per_day  int                          -- null = по норме для параллели
);

-- Миграция для базы, созданной раньше (безопасно выполнять повторно):
alter table classes add column if not exists groups_count int not null default 1;

-- ---------- Предметы ----------
create table if not exists subjects (
    id            uuid primary key default gen_random_uuid(),
    name          text not null unique,
    short         text,
    difficulty    int  not null default 5 check (difficulty between 1 and 15), -- балл трудности (Прил. 4 СП ҚР ДСМ-76)
    room_type     text,                   -- требуемый тип кабинета (null = любой/домашний)
    max_per_day   int  not null default 1 check (max_per_day between 1 and 3),
    allow_double  boolean not null default false  -- можно ставить сдвоенным (только 5–11 классы)
);

-- ---------- Учителя ----------
create table if not exists teachers (
    id                   uuid primary key default gen_random_uuid(),
    full_name            text not null,
    short                text,
    max_lessons_per_day  int,     -- null = без лимита
    max_gaps_per_day     int,     -- null = без лимита (окна)
    color                text,    -- цвет учителя в расписании (HEX), null = автоматически
    unique (full_name)
);
-- Миграция для базы, созданной раньше:
alter table teachers add column if not exists color text;

-- ---------- Запреты по времени (учитель / класс / кабинет) ----------
create table if not exists unavailability (
    id           uuid primary key default gen_random_uuid(),
    entity_type  text not null check (entity_type in ('teacher', 'class', 'room')),
    entity_id    uuid not null,
    day          int  not null check (day between 0 and 5),     -- 0 = понедельник
    lesson_no    int  not null check (lesson_no between 1 and 14),
    unique (entity_type, entity_id, day, lesson_no)
);

-- ---------- Нагрузка (учебный план: класс × предмет × учитель × часы) ----------
create table if not exists workloads (
    id              uuid primary key default gen_random_uuid(),
    class_id        uuid not null references classes(id)  on delete cascade,
    subject_id      uuid not null references subjects(id) on delete cascade,
    teacher_id      uuid not null references teachers(id) on delete cascade,
    room_id         uuid references rooms(id) on delete set null,  -- жёстко закреплённый кабинет
    hours_per_week  int  not null check (hours_per_week between 1 and 12),
    subgroup        text,   -- '1 гр', '2 гр' (деление класса)
    split_key       text    -- одинаковый ключ у подгрупп одного класса = идут одновременно
);
create index if not exists workloads_class_idx   on workloads(class_id);
create index if not exists workloads_teacher_idx on workloads(teacher_id);

-- ---------- Версии расписания ----------
create table if not exists schedule_versions (
    id          uuid primary key default gen_random_uuid(),
    name        text not null,
    status      text not null default 'draft' check (status in ('draft', 'active', 'archived')),
    score       numeric,
    hard_violations int,
    created_at  timestamptz not null default now()
);

-- ---------- Уроки (результат) ----------
create table if not exists lessons (
    id           uuid primary key default gen_random_uuid(),
    version_id   uuid not null references schedule_versions(id) on delete cascade,
    workload_id  uuid references workloads(id) on delete set null,
    class_id     uuid not null references classes(id)  on delete cascade,
    subject_id   uuid not null references subjects(id) on delete cascade,
    teacher_id   uuid not null references teachers(id) on delete cascade,
    room_id      uuid references rooms(id) on delete set null,
    split_key    text,
    day          int  not null check (day between 0 and 5),
    lesson_no    int  not null check (lesson_no between 1 and 14),
    locked       boolean not null default false
);

-- Учитель не может вести два урока одновременно
create unique index if not exists lessons_teacher_slot_uq
    on lessons(version_id, teacher_id, day, lesson_no);
-- Кабинет не может быть занят дважды
create unique index if not exists lessons_room_slot_uq
    on lessons(version_id, room_id, day, lesson_no) where room_id is not null;

-- Класс: в одном слоте либо один урок, либо подгруппы с одинаковым split_key
create or replace function lessons_check_class_clash() returns trigger
language plpgsql as $$
begin
    if exists (
        select 1 from lessons l
        where l.version_id = new.version_id
          and l.class_id   = new.class_id
          and l.day        = new.day
          and l.lesson_no  = new.lesson_no
          and l.id        <> new.id
          and (new.split_key is null or l.split_key is null or l.split_key <> new.split_key)
    ) then
        raise exception 'Конфликт класса: у класса % уже есть урок в день % урок %',
            new.class_id, new.day, new.lesson_no;
    end if;
    return new;
end $$;

drop trigger if exists trg_lessons_class_clash on lessons;
create trigger trg_lessons_class_clash
    before insert or update on lessons
    for each row execute function lessons_check_class_clash();

-- ---------- Полезные представления ----------
create or replace view v_teacher_hours as
select t.id, t.full_name, coalesce(sum(w.hours_per_week), 0) as hours_per_week
from teachers t left join workloads w on w.teacher_id = t.id
group by t.id, t.full_name;

create or replace view v_class_hours as
select c.id, c.name, c.grade, coalesce(sum(w.hours_per_week) filter (where w.subgroup is null or w.subgroup in ('1 гр','1')), 0) as hours_per_week
from classes c left join workloads w on w.class_id = c.id
group by c.id, c.name, c.grade;

-- ---------- Безопасность ----------
-- RLS включён, политик нет: доступ только через service_role ключ,
-- который хранится в секретах Streamlit на сервере (браузер его не видит).
alter table settings          enable row level security;
alter table bells             enable row level security;
alter table rooms             enable row level security;
alter table classes           enable row level security;
alter table subjects          enable row level security;
alter table teachers          enable row level security;
alter table unavailability    enable row level security;
alter table workloads         enable row level security;
alter table schedule_versions enable row level security;
alter table lessons           enable row level security;
