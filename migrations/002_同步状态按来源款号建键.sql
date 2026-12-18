-- 事项 185：同一来源可能按款生成多份副本，同步状态主键由
-- ("来源标识") 调整为 ("来源标识", "款号")。
--
-- 仅准备脚本，是否在生产执行由部署负责人决定。执行前请备份
-- size_sheet_automation."同步状态" 并确认无长事务占用该表；旧主键
-- 已保证同一"来源标识"只有一行，因此新主键不会产生数据冲突。
-- 该 DDL 会短暂取得表级锁并重建唯一索引；已有行与字段值不改写。
-- 回滚：删除新主键并恢复 ("来源标识") 主键；若已写入同源多款行，
-- 回滚前必须先人工清理每个来源除保留款外的行，否则无法恢复旧主键。

BEGIN;

DO $$
DECLARE
    pk_name text;
    pk_columns text[];
BEGIN
    SELECT con.conname,
           array_agg(att.attname ORDER BY ord.ordinality)
      INTO pk_name, pk_columns
      FROM pg_constraint AS con
      CROSS JOIN LATERAL unnest(con.conkey)
           WITH ORDINALITY AS ord(attnum, ordinality)
      JOIN pg_attribute AS att
        ON att.attrelid = con.conrelid
       AND att.attnum = ord.attnum
     WHERE con.conrelid = 'size_sheet_automation."同步状态"'::regclass
       AND con.contype = 'p'
     GROUP BY con.conname;

    IF pk_columns IS DISTINCT FROM ARRAY['来源标识', '款号'] THEN
        IF pk_name IS NOT NULL THEN
            EXECUTE format(
                'ALTER TABLE size_sheet_automation."同步状态" DROP CONSTRAINT %I',
                pk_name
            );
        END IF;
        ALTER TABLE size_sheet_automation."同步状态"
            ADD CONSTRAINT "同步状态_来源标识_款号_pkey"
            PRIMARY KEY ("来源标识", "款号");
    END IF;
END
$$;

COMMIT;
