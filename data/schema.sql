-- 落库参考 DDL（示例，非本仓库运行所需）。
-- 约定：金额一律整数「分」；删除一律软删除（deleted_at 非空即视为删除）；
-- 所有业务表统一带 id / org_id / site_id / created_at / created_by / updated_at / deleted_at 7 个字段。

CREATE TABLE discount_limit (
    id                CHAR(36)     NOT NULL,           -- UUID
    org_id            CHAR(36)     NOT NULL,
    site_id           CHAR(36)     NOT NULL,
    created_at        TIMESTAMP    NOT NULL,
    created_by        CHAR(36)     NOT NULL,
    updated_at        TIMESTAMP    NOT NULL,
    deleted_at        TIMESTAMP    NULL,
    policy_version    VARCHAR(32)  NOT NULL,           -- 对应 data/matrix.yaml 的 meta.version
    role_code         VARCHAR(32)  NOT NULL,           -- sales / senior_sales / ...
    product_code      VARCHAR(32)  NOT NULL,           -- open_desk / fixed_desk / ...
    limit_bps         INTEGER      NOT NULL,           -- 最大折扣率，单位基点（1 bp = 0.01 个百分点）
    bonus_bps         INTEGER      NOT NULL DEFAULT 0, -- 租期加成，0 表示不加成
    bonus_from_months INTEGER      NOT NULL DEFAULT 0, -- 达到该租期月数才加成
    PRIMARY KEY (id),
    UNIQUE KEY uk_discount_limit (org_id, policy_version, role_code, product_code)
);

CREATE TABLE quote_line (
    id                CHAR(36)     NOT NULL,
    org_id            CHAR(36)     NOT NULL,
    site_id           CHAR(36)     NOT NULL,
    created_at        TIMESTAMP    NOT NULL,
    created_by        CHAR(36)     NOT NULL,
    updated_at        TIMESTAMP    NOT NULL,
    deleted_at        TIMESTAMP    NULL,
    quote_no          VARCHAR(64)  NOT NULL,
    line_no           INTEGER      NOT NULL,
    product_code      VARCHAR(32)  NOT NULL,
    months            INTEGER      NOT NULL,
    quantity          INTEGER      NOT NULL,
    unit_price_cents  BIGINT       NOT NULL,           -- 目录单价，单位分
    discount_bps      INTEGER      NOT NULL,           -- 明示折扣，单位基点
    free_rent_days    INTEGER      NOT NULL DEFAULT 0,
    meeting_room_hours INTEGER     NOT NULL DEFAULT 0,
    equivalent_bps    INTEGER      NULL,               -- 等效折扣率，落库时由校核服务回填
    required_role     VARCHAR(32)  NULL,               -- 该行所需审批层级
    PRIMARY KEY (id),
    UNIQUE KEY uk_quote_line (org_id, quote_no, line_no)
);
