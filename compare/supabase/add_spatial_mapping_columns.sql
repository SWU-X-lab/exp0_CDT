-- 由数据库维护者先在独立测试库执行并验收。应用不会自动执行此迁移。
-- 新列允许为空，以兼容历史记录及共用表的其他实验。
ALTER TABLE public.vwm_data
    ADD COLUMN IF NOT EXISTS "responseMapping" text,
    ADD COLUMN IF NOT EXISTS "plannedChangeSide" text,
    ADD COLUMN IF NOT EXISTS "changeSide" text,
    ADD COLUMN IF NOT EXISTS "correctClickSide" text,
    ADD COLUMN IF NOT EXISTS "congruency" text;
