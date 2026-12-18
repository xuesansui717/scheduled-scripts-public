BEGIN;

CREATE SCHEMA IF NOT EXISTS size_sheet_automation;

CREATE TABLE IF NOT EXISTS size_sheet_automation."扫描任务记录" (
    "运行编号" TEXT PRIMARY KEY,
    "开始时间" TIMESTAMPTZ NOT NULL,
    "结束时间" TIMESTAMPTZ,
    "状态" TEXT NOT NULL,
    "盘点数量" INTEGER NOT NULL DEFAULT 0,
    "排除数量" INTEGER NOT NULL DEFAULT 0,
    "错误信息" TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS size_sheet_automation."来源扫描记录" (
    "记录编号" BIGSERIAL PRIMARY KEY,
    "运行编号" TEXT NOT NULL
        REFERENCES size_sheet_automation."扫描任务记录"("运行编号"),
    "来源标识" TEXT NOT NULL,
    "来源类型" TEXT NOT NULL,
    "来源名称" TEXT NOT NULL,
    "来源链接" TEXT NOT NULL,
    "来源版本" TEXT NOT NULL,
    "来源修改时间" TEXT NOT NULL,
    "款号" TEXT NOT NULL,
    "表单名称" TEXT NOT NULL,
    "运营部门" TEXT NOT NULL,
    "截止行" INTEGER NOT NULL,
    "使用区域" TEXT NOT NULL,
    "内容哈希" TEXT NOT NULL,
    "单元格内容" JSONB NOT NULL,
    "合并单元格数" INTEGER NOT NULL,
    "图片数" INTEGER NOT NULL,
    "处理动作" TEXT NOT NULL,
    "审核状态" TEXT NOT NULL,
    "原因" TEXT NOT NULL,
    "创建时间" TIMESTAMPTZ NOT NULL
);

CREATE INDEX IF NOT EXISTS "来源扫描记录_来源标识_索引"
    ON size_sheet_automation."来源扫描记录"("来源标识", "记录编号" DESC);

CREATE INDEX IF NOT EXISTS "来源扫描记录_款号_索引"
    ON size_sheet_automation."来源扫描记录"("款号", "记录编号" DESC);

CREATE TABLE IF NOT EXISTS size_sheet_automation."同步状态" (
    "来源标识" TEXT PRIMARY KEY,
    "运行编号" TEXT NOT NULL,
    "来源类型" TEXT NOT NULL,
    "来源名称" TEXT NOT NULL,
    "来源链接" TEXT NOT NULL,
    "来源版本" TEXT NOT NULL,
    "来源修改时间" TEXT NOT NULL,
    "款号" TEXT NOT NULL,
    "表单名称" TEXT NOT NULL,
    "运营部门" TEXT NOT NULL,
    "截止行" INTEGER NOT NULL,
    "使用区域" TEXT NOT NULL,
    "内容哈希" TEXT NOT NULL,
    "单元格内容" JSONB NOT NULL,
    "合并单元格数" INTEGER NOT NULL,
    "图片数" INTEGER NOT NULL,
    "目标标识" TEXT NOT NULL,
    "目标名称" TEXT NOT NULL,
    "目标版本" TEXT NOT NULL,
    "同步时间" TIMESTAMPTZ NOT NULL
);

CREATE INDEX IF NOT EXISTS "同步状态_款号_索引"
    ON size_sheet_automation."同步状态"("款号");

CREATE TABLE IF NOT EXISTS size_sheet_automation."同步任务记录" (
    "任务编号" BIGSERIAL PRIMARY KEY,
    "运行编号" TEXT NOT NULL,
    "来源标识" TEXT NOT NULL,
    "目标标识" TEXT NOT NULL DEFAULT '',
    "目标名称" TEXT NOT NULL DEFAULT '',
    "状态" TEXT NOT NULL,
    "错误信息" TEXT NOT NULL DEFAULT '',
    "开始时间" TIMESTAMPTZ NOT NULL,
    "结束时间" TIMESTAMPTZ
);

CREATE TABLE IF NOT EXISTS size_sheet_automation."通知队列" (
    "通知编号" BIGSERIAL PRIMARY KEY,
    "幂等键" TEXT NOT NULL UNIQUE,
    "用户标识" TEXT NOT NULL,
    "用户名称" TEXT NOT NULL,
    "运营部门" TEXT NOT NULL DEFAULT '',
    "款号" TEXT NOT NULL,
    "目标标识" TEXT NOT NULL,
    "文件名称" TEXT NOT NULL,
    "文件链接" TEXT NOT NULL,
    "文件路径" TEXT NOT NULL,
    "来源清单" TEXT NOT NULL,
    "状态" TEXT NOT NULL DEFAULT 'pending',
    "重试次数" INTEGER NOT NULL DEFAULT 0,
    "创建时间" TIMESTAMPTZ NOT NULL,
    "最后尝试时间" TIMESTAMPTZ,
    "发送时间" TIMESTAMPTZ,
    "错误信息" TEXT NOT NULL DEFAULT ''
);

CREATE INDEX IF NOT EXISTS "通知队列_待发送_索引"
    ON size_sheet_automation."通知队列"("状态", "创建时间", "通知编号");

ALTER TABLE size_sheet_automation."通知队列"
    ADD COLUMN IF NOT EXISTS "用户名称" TEXT NOT NULL DEFAULT '';

ALTER TABLE size_sheet_automation."通知队列"
    ADD COLUMN IF NOT EXISTS "文件路径" TEXT NOT NULL DEFAULT '';

COMMIT;
