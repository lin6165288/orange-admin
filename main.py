import os
import json
import secrets
import threading
import logging
import re
from contextlib import closing

from decimal import Decimal, InvalidOperation, ROUND_CEILING, ROUND_HALF_EVEN, ROUND_HALF_UP
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from typing import Optional
from urllib.parse import urlparse, unquote, quote

import pymysql

from fastapi import (
    FastAPI,
    Request,
    Depends,
    Form,
    HTTPException
)

from fastapi.security import (
    HTTPBasic,
    HTTPBasicCredentials
)

from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from fastapi.responses import JSONResponse, RedirectResponse, Response
import line_arrival
from shipping_excel import make_sellnow_xlsm, make_shipping_detail_xlsx
from profit_excel import make_profit_xlsx
from member_balance_excel import make_member_balance_xlsx
from return_recipient import decrypt_recipient, valid_shop_recipient, make_return_order_xlsm


# =========================================================
# FastAPI
# =========================================================

app = FastAPI(
    title="橘貓代購後台"
)


# =========================================================
# Static / Templates
# =========================================================

app.mount(
    "/static",
    StaticFiles(directory="static"),
    name="static"
)

templates = Jinja2Templates(
    directory="templates"
)


# =========================================================
# Admin Login
# =========================================================

security = HTTPBasic()


def verify_admin(
    credentials: HTTPBasicCredentials = Depends(security)
):

    admin_username = os.environ.get(
        "ADMIN_USERNAME",
        ""
    )

    admin_password = os.environ.get(
        "ADMIN_PASSWORD",
        ""
    )

    if not admin_username or not admin_password:

        raise HTTPException(
            status_code=500,
            detail="後台帳號密碼尚未設定"
        )


    correct_username = secrets.compare_digest(
        credentials.username,
        admin_username
    )

    correct_password = secrets.compare_digest(
        credentials.password,
        admin_password
    )


    if not (
        correct_username
        and correct_password
    ):

        raise HTTPException(
            status_code=401,
            detail="帳號或密碼錯誤",
            headers={
                "WWW-Authenticate": "Basic"
            }
        )


    return credentials.username


# =========================================================
# Database
# =========================================================

def get_db():

    database_url = os.environ[
        "DATABASE_URL"
    ]

    url = urlparse(
        database_url
    )

    return pymysql.connect(

        host=url.hostname,

        port=url.port or 3306,

        user=unquote(
            url.username or ""
        ),

        password=unquote(
            url.password or ""
        ),

        database=url.path.lstrip("/"),

        charset="utf8mb4",

        cursorclass=pymysql.cursors.DictCursor,

        connect_timeout=10,

        read_timeout=15,

        write_timeout=15
    )


# =========================================================
# 訂單採購付款方式 / 實際成本
# =========================================================

_order_cost_schema_lock = threading.Lock()
_order_cost_schema_ready = False


def ensure_order_cost_columns():
    """補上供利潤報表使用的採購付款方式與刷卡實際成本欄位。

    舊訂單欄位為 NULL 時，系統一律視為「支付寶」，以維持既有資料相容。
    """
    global _order_cost_schema_ready
    if _order_cost_schema_ready:
        return

    with _order_cost_schema_lock:
        if _order_cost_schema_ready:
            return

        conn = get_db()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SHOW COLUMNS FROM orders")
                existing = {row["Field"] for row in cursor.fetchall()}

                if "purchase_payment_method" not in existing:
                    cursor.execute(
                        """
                        ALTER TABLE orders
                        ADD COLUMN purchase_payment_method VARCHAR(20) NULL
                        """
                    )

                if "card_cost_twd" not in existing:
                    cursor.execute(
                        """
                        ALTER TABLE orders
                        ADD COLUMN card_cost_twd DECIMAL(12,2) NULL
                        """
                    )
            conn.commit()
            _order_cost_schema_ready = True
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def normalize_purchase_payment_method(value) -> str:
    method = str(value or "").strip().lower()
    return "card" if method == "card" else "alipay"


def parse_card_cost(value, *, amount_rmb=None, required=False):
    raw = str(value or "").strip()
    if not raw:
        if required:
            raise HTTPException(status_code=422, detail="刷卡付款請輸入刷卡金額")
        return None
    try:
        cost = Decimal(raw)
    except InvalidOperation:
        raise HTTPException(status_code=422, detail="刷卡金額格式不正確")
    if not cost.is_finite() or cost < 0 or cost > Decimal("999999999.99"):
        raise HTTPException(status_code=422, detail="刷卡金額超出可接受範圍")
    if cost.as_tuple().exponent < -2:
        raise HTTPException(status_code=422, detail="刷卡金額最多兩位小數")
    if required and amount_rmb is not None and Decimal(str(amount_rmb or 0)) > 0 and cost <= 0:
        raise HTTPException(status_code=422, detail="刷卡付款的刷卡金額必須大於 0")
    return cost.quantize(Decimal("0.01"))


# =========================================================
# 客戶付款方式 / 會員餘額
# =========================================================

CUSTOMER_PAYMENT_METHODS = {
    "bank_transfer": "銀行轉帳",
    "balance": "餘額扣款",
    "cod": "貨到付款",
}

_customer_balance_schema_lock = threading.Lock()
_customer_balance_schema_ready = False


def ensure_customer_payment_balance_schema():
    """補上客戶付款快照、會員餘額與餘額流水。

    舊訂單不強制補 customer_payment_method，避免把歷史訂單誤判成特定付款方式。
    """
    global _customer_balance_schema_ready
    if _customer_balance_schema_ready:
        return
    with _customer_balance_schema_lock:
        if _customer_balance_schema_ready:
            return
        conn = get_db()
        try:
            with conn.cursor() as cursor:
                cursor.execute("SHOW COLUMNS FROM orders")
                existing = {row["Field"] for row in cursor.fetchall()}
                additions = {
                    "customer_payment_method": "VARCHAR(30) NULL",
                    "customer_exchange_rate": "DECIMAL(10,4) NULL",
                    "customer_total_twd": "DECIMAL(12,2) NULL",
                    "balance_deducted_twd": "DECIMAL(12,2) NOT NULL DEFAULT 0",
                    "balance_member_id": "INT NULL",
                }
                for name, ddl in additions.items():
                    if name not in existing:
                        cursor.execute(f"ALTER TABLE orders ADD COLUMN {name} {ddl}")

                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS member_balances (
                        member_id INT NOT NULL,
                        balance DECIMAL(12,2) NOT NULL DEFAULT 0,
                        updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                            ON UPDATE CURRENT_TIMESTAMP,
                        PRIMARY KEY (member_id)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS member_balance_logs (
                        log_id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
                        member_id INT NOT NULL,
                        change_amount DECIMAL(12,2) NOT NULL,
                        balance_before DECIMAL(12,2) NOT NULL,
                        balance_after DECIMAL(12,2) NOT NULL,
                        action_type VARCHAR(40) NOT NULL,
                        order_id INT NULL,
                        note VARCHAR(255) NULL,
                        admin_username VARCHAR(100) NOT NULL,
                        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        PRIMARY KEY (log_id),
                        INDEX idx_balance_member (member_id, created_at),
                        INDEX idx_balance_order (order_id)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS site_settings (
                        setting_key VARCHAR(100) PRIMARY KEY,
                        setting_value TEXT NULL,
                        updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                            ON UPDATE CURRENT_TIMESTAMP
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )
                cursor.execute(
                    """
                    INSERT IGNORE INTO site_settings (setting_key, setting_value)
                    VALUES ('current_exchange_rate', '4.78')
                    """
                )
                cursor.execute(
                    """
                    SELECT setting_value
                    FROM site_settings
                    WHERE setting_key = 'current_exchange_rate'
                    LIMIT 1
                    """
                )
                _purchase_rate_row = cursor.fetchone() or {}
                _purchase_rate_default = str(
                    _purchase_rate_row.get("setting_value") or "4.78"
                )
                cursor.execute(
                    """
                    INSERT IGNORE INTO site_settings (setting_key, setting_value)
                    VALUES ('payment_exchange_rate', %s)
                    """,
                    (_purchase_rate_default,),
                )
            conn.commit()
            _customer_balance_schema_ready = True
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def normalize_customer_payment_method(value) -> str:
    method = str(value or "").strip().lower()
    if method not in CUSTOMER_PAYMENT_METHODS:
        return "bank_transfer"
    return method


def is_payment_order(platform, customer_name="") -> bool:
    """平台是新版分類依據；報表傳入姓名時兼容舊版代付記錄。"""
    return (
        str(platform or "").strip() == "代付"
        or str(customer_name or "").strip() == "代付"
    )


def is_payment_only_order(platform, tracking, weight) -> bool:
    """純代付無物流，不列入待運回；有物流的代付仍保留原物流流程。"""
    return (is_payment_order(platform)
            and not str(tracking or "").strip()
            and Decimal(str(weight or 0)) == 0)


def current_customer_exchange_rate(cursor, platform: str = "") -> Decimal:
    """新增訂單的定價匯率。

    下單平台為「代付」→ 使用 payment_exchange_rate。
    其他訂單 → 使用 current_exchange_rate（代購匯率 / 前台顯示匯率）。
    若代付匯率尚未建立，安全退回目前代購匯率。
    """
    use_payment_rate = is_payment_order(platform)
    setting_key = "payment_exchange_rate" if use_payment_rate else "current_exchange_rate"

    cursor.execute(
        "SELECT setting_value FROM site_settings WHERE setting_key = %s LIMIT 1",
        (setting_key,),
    )
    row = cursor.fetchone() or {}

    fallback = "4.78"
    if use_payment_rate and not row.get("setting_value"):
        cursor.execute(
            "SELECT setting_value FROM site_settings "
            "WHERE setting_key = 'current_exchange_rate' LIMIT 1"
        )
        purchase_row = cursor.fetchone() or {}
        fallback = str(purchase_row.get("setting_value") or "4.78")

    try:
        rate = Decimal(str(row.get("setting_value") or fallback))
    except InvalidOperation:
        rate = Decimal(str(fallback))
    if not rate.is_finite() or rate <= 0:
        rate = Decimal(str(fallback))
    return rate.quantize(Decimal("0.0001"))


def member_identity_for_name(cursor, name: str, *, lock=False):
    suffix = " FOR UPDATE" if lock else ""
    cursor.execute(
        f"SELECT member_id, member_level FROM members WHERE customer_name = %s LIMIT 1{suffix}",
        (name,),
    )
    return cursor.fetchone()


def member_balance_locked(cursor, member_id: int) -> Decimal:
    cursor.execute(
        "INSERT IGNORE INTO member_balances (member_id, balance) VALUES (%s, 0)",
        (member_id,),
    )
    cursor.execute(
        "SELECT balance FROM member_balances WHERE member_id = %s FOR UPDATE",
        (member_id,),
    )
    row = cursor.fetchone() or {}
    return Decimal(str(row.get("balance") or 0)).quantize(Decimal("0.01"))


def change_member_balance(
    cursor,
    *,
    member_id: int,
    change_amount: Decimal,
    action_type: str,
    admin_username: str,
    order_id=None,
    note=None,
    prevent_negative=True,
):
    change = Decimal(str(change_amount)).quantize(Decimal("0.01"))
    before = member_balance_locked(cursor, member_id)
    after = (before + change).quantize(Decimal("0.01"))
    if prevent_negative and after < 0:
        shortage = (-after).quantize(Decimal("0.01"))
        raise HTTPException(
            status_code=409,
            detail=f"會員餘額不足，目前 NT${before:.2f}，尚差 NT${shortage:.2f}",
        )
    cursor.execute(
        "UPDATE member_balances SET balance = %s WHERE member_id = %s",
        (after, member_id),
    )
    cursor.execute(
        """
        INSERT INTO member_balance_logs
        (member_id, change_amount, balance_before, balance_after,
         action_type, order_id, note, admin_username)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
        """,
        (
            member_id, change, before, after, action_type, order_id,
            (str(note).strip()[:255] if note else None), admin_username,
        ),
    )
    return before, after


def customer_fee_for_payment(amount: Decimal, level: str, platform: str, payment_method: str):
    base, vip_fee, vip_discount = calculate_add_fee(amount, level, platform)
    method = normalize_customer_payment_method(payment_method)
    if method == "cod":
        return base, Decimal("60.00"), Decimal("1.00")
    if method == "balance":
        return base, vip_fee.quantize(Decimal("0.01")), vip_discount
    return base, base.quantize(Decimal("0.01")), Decimal("1.00")


def customer_total_for_order(amount: Decimal, rate: Decimal, fee: Decimal) -> Decimal:
    """客戶應收台幣以元為單位四捨五入。"""
    return (amount * rate + fee).quantize(
        Decimal("1"),
        rounding=ROUND_HALF_UP,
    )


def parse_order_discount(value, gross_total: Decimal) -> Decimal:
    """活動折扣：整數新台幣，且不得超過折扣前應收。"""
    raw = str(value or "").strip()
    if not raw:
        return Decimal("0")
    try:
        discount = Decimal(raw)
    except (InvalidOperation, ValueError):
        raise HTTPException(status_code=422, detail="折扣優惠金額格式不正確")
    if not discount.is_finite() or discount < 0:
        raise HTTPException(status_code=422, detail="折扣優惠金額不能小於 0")
    if discount.as_tuple().exponent < 0:
        raise HTTPException(status_code=422, detail="折扣優惠金額請輸入整數台幣")
    discount = discount.quantize(Decimal("1"))
    if discount > gross_total:
        raise HTTPException(
            status_code=422,
            detail=f"折扣優惠金額不可超過本單折扣前應收 NT${gross_total:.0f}",
        )
    return discount


def refund_order_balance_for_delete(cursor, old_order, admin_username: str):
    deducted = Decimal(str(old_order.get("balance_deducted_twd") or 0)).quantize(Decimal("0.01"))
    if deducted <= 0:
        return Decimal("0.00")
    member_id = old_order.get("balance_member_id")
    if not member_id:
        member = member_identity_for_name(cursor, str(old_order.get("customer_name") or ""), lock=True)
        member_id = member.get("member_id") if member else None
    if not member_id:
        raise HTTPException(status_code=409, detail="找不到此餘額扣款訂單的會員，無法安全退款")
    change_member_balance(
        cursor,
        member_id=int(member_id),
        change_amount=deducted,
        action_type="order_delete_refund",
        admin_username=admin_username,
        order_id=old_order.get("order_id"),
        note="刪除訂單，自動退回原餘額扣款",
        prevent_negative=False,
    )
    return deducted


# =========================================================
# Fetch Single Order
# =========================================================

def fetch_order(
    order_id: int
):

    ensure_order_cost_columns()
    ensure_customer_payment_balance_schema()
    conn = get_db()

    try:

        with conn.cursor() as cursor:

            cursor.execute(
                """
                SELECT
                    order_id,
                    order_time,
                    customer_name,
                    platform,
                    tracking_number,
                    amount_rmb,
                    purchase_payment_method,
                    card_cost_twd,
                    customer_payment_method,
                    customer_exchange_rate,
                    customer_total_twd,
                    balance_deducted_twd,
                    balance_member_id,
                    weight_kg,
                    is_arrived,
                    is_returned,
                    remarks,
                    service_fee,
                    early_return,
                    is_early_returned,
                    reconcile_enabled,
                    exchange_rate,
                    member_level_snapshot,
                    original_service_fee,
                    vip_discount_rate,
                    final_service_fee,
                    extra_discount,
                    order_status,
                    cancel_note

                FROM orders

                WHERE order_id = %s

                LIMIT 1
                """,
                (order_id,)
            )

            return cursor.fetchone()

    finally:

        conn.close()


# =========================================================
# Customer Suggestions
# =========================================================

def fetch_locked_order(cursor, order_id: int):
    # SELECT * keeps new order columns in future audit snapshots as well.
    cursor.execute(
        "SELECT * FROM orders WHERE order_id = %s FOR UPDATE",
        (order_id,)
    )
    return cursor.fetchone()


def fetch_customer_names():

    conn = get_db()

    try:

        with conn.cursor() as cursor:

            cursor.execute(
                """
                SELECT DISTINCT customer_name

                FROM orders

                WHERE
                    customer_name IS NOT NULL
                    AND customer_name <> ''

                ORDER BY customer_name
                """
            )

            rows = cursor.fetchall()

            return [
                row["customer_name"]
                for row in rows
            ]

    finally:

        conn.close()


# =========================================================
# Platform Suggestions
# =========================================================

def fetch_platforms():

    conn = get_db()

    try:

        with conn.cursor() as cursor:

            cursor.execute(
                """
                SELECT DISTINCT platform

                FROM orders

                WHERE
                    platform IS NOT NULL
                    AND platform <> ''

                ORDER BY platform
                """
            )

            rows = cursor.fetchall()

            return sorted({"代付", *(row["platform"] for row in rows)})

    finally:

        conn.close()


# =========================================================
# Search Orders
# =========================================================

def query_orders(
    search_order_id="",
    search_customer_name="",
    search_tracking_number="",
    search_amount_rmb="",
    search_platform="",
    search_order_date="",
    search_arrived_status="",
    search_returned_status="",
    unreturned=""
):
    """訂單管理查詢。

    - 沒有任何篩選時：直接顯示最近 100 筆
    - 有篩選時：最多顯示 300 筆
    - unreturned 保留舊版相容性
    """

    conditions = []
    params = []
    search_error = ""

    search_order_id = str(search_order_id or "").strip()
    search_customer_name = str(search_customer_name or "").strip()
    search_tracking_number = str(search_tracking_number or "").strip()
    search_amount_rmb = str(search_amount_rmb or "").strip()
    search_platform = str(search_platform or "").strip()
    search_order_date = str(search_order_date or "").strip()
    search_arrived_status = str(search_arrived_status or "").strip()
    search_returned_status = str(search_returned_status or "").strip()
    unreturned = str(unreturned or "").strip()

    if search_order_id:
        try:
            order_id_value = int(search_order_id)
        except ValueError:
            search_error = "訂單編號只能輸入整數。"
        else:
            conditions.append("order_id = %s")
            params.append(order_id_value)

    if search_customer_name:
        conditions.append("customer_name LIKE %s")
        params.append(f"%{search_customer_name}%")

    if search_tracking_number:
        conditions.append("tracking_number LIKE %s")
        params.append(f"%{search_tracking_number}%")

    if search_amount_rmb and not search_error:
        try:
            amount_value = Decimal(search_amount_rmb)
        except InvalidOperation:
            search_error = "人民幣金額只能輸入數字。"
        else:
            conditions.append("amount_rmb = %s")
            params.append(amount_value)

    if search_platform == "代付":
        conditions.append("(TRIM(COALESCE(platform, '')) = %s OR TRIM(COALESCE(customer_name, '')) = %s)")
        params.extend(["代付", "代付"])
    elif search_platform:
        conditions.append("platform LIKE %s")
        params.append(f"%{search_platform}%")

    if search_order_date:
        try:
            datetime.strptime(search_order_date, "%Y-%m-%d")
        except ValueError:
            search_error = "下單日期格式錯誤。"
        else:
            conditions.append("DATE(order_time) = %s")
            params.append(search_order_date)

    if search_arrived_status == "arrived":
        conditions.append("COALESCE(is_arrived, 0) = 1")
    elif search_arrived_status == "unarrived":
        conditions.append("COALESCE(is_arrived, 0) = 0")

    # 新版三態篩選；同時保留舊 unreturned=1 相容
    if search_returned_status == "returned":
        conditions.append("COALESCE(is_returned, 0) = 1")
    elif search_returned_status == "unreturned":
        conditions.append("COALESCE(is_returned, 0) = 0")
    elif not search_returned_status:
        if unreturned == "1":
            conditions.append("COALESCE(is_returned, 0) = 0")
            conditions.append("COALESCE(order_status, '正常') <> '取消'")
        elif unreturned == "0":
            conditions.append("COALESCE(is_returned, 0) = 1")

    if (search_arrived_status in ("arrived", "unarrived")
            or search_returned_status in ("returned", "unreturned")
            or (not search_returned_status and unreturned in ("0", "1"))):
        conditions.append(
            "NOT (TRIM(COALESCE(platform, '')) = '代付' "
            "AND TRIM(COALESCE(tracking_number, '')) = '' "
            "AND COALESCE(weight_kg, 0) = 0)"
        )

    if search_error:
        return {
            "orders": [],
            "total_count": 0,
            "total_weight": 0.0,
            "showing_count": 0,
            "is_default_view": False,
            "search_error": search_error,
        }

    filtered = bool(conditions)
    where_sql = " AND ".join(conditions) if conditions else "1=1"
    limit_value = 300 if filtered else 100

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT
                    COUNT(*) AS total_count,
                    COALESCE(SUM(COALESCE(weight_kg, 0)), 0) AS total_weight
                FROM orders
                WHERE {where_sql}
                """,
                params,
            )
            stats = cursor.fetchone() or {}

            cursor.execute(
                f"""
                SELECT
                    order_id,
                    order_time,
                    customer_name,
                    platform,
                    tracking_number,
                    amount_rmb,
                    weight_kg,
                    is_arrived,
                    is_returned,
                    is_early_returned,
                    order_status
                FROM orders
                WHERE {where_sql}
                ORDER BY order_id DESC
                LIMIT {limit_value}
                """,
                params,
            )
            orders = cursor.fetchall()

        return {
            "orders": orders,
            "total_count": int(stats.get("total_count") or 0),
            "total_weight": float(stats.get("total_weight") or 0),
            "showing_count": len(orders),
            "is_default_view": not filtered,
            "search_error": "",
        }
    finally:
        conn.close()


# =========================================================
# Audit Log
# =========================================================

AUDIT_FIELD_LABELS = {

    "order_time":
        "下單日期",

    "customer_name":
        "客戶姓名",

    "platform":
        "平台",

    "tracking_number":
        "物流單號",

    "amount_rmb":
        "人民幣金額",

    "weight_kg":
        "重量",

    "remarks":
        "備註",

    "is_arrived":
        "已到倉",

    "is_returned":
        "已運回",

    "is_early_returned":
        "提前運回",

    "exchange_rate":
        "人民幣匯率",

    "member_level_snapshot":
        "會員等級",

    "original_service_fee":
        "原始手續費",

    "vip_discount_rate":
        "VIP 折扣率",

    "final_service_fee":
        "最終手續費",

    "extra_discount":
        "額外折扣",

    "order_status":
        "訂單狀態",

    "cancel_note":
        "取消原因",

    "customer_payment_method":
        "客戶付款方式",

    "customer_exchange_rate":
        "客戶定價匯率",

    "customer_total_twd":
        "客戶應付台幣",

    "balance_deducted_twd":
        "餘額實扣",

    "balance_member_id":
        "餘額會員編號"
}


def ensure_audit_table(
    cursor
):

    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS order_audit_logs (

            id BIGINT UNSIGNED
                NOT NULL
                AUTO_INCREMENT,

            order_id INT
                NOT NULL,

            action VARCHAR(20)
                NOT NULL,

            admin_username VARCHAR(100)
                NOT NULL,

            before_data LONGTEXT
                NULL,

            after_data LONGTEXT
                NULL,

            created_at TIMESTAMP
                NOT NULL
                DEFAULT CURRENT_TIMESTAMP,

            PRIMARY KEY (id),

            INDEX idx_audit_order_id (
                order_id
            ),

            INDEX idx_audit_created_at (
                created_at
            )

        )
        ENGINE=InnoDB
        DEFAULT CHARSET=utf8mb4
        """
    )


# MySQL CREATE TABLE can implicitly commit. Never run it in an order change transaction.
_audit_table_ready = False
_audit_table_lock = threading.Lock()


def ensure_audit_storage():
    global _audit_table_ready
    if _audit_table_ready:
        return
    with _audit_table_lock:
        if _audit_table_ready:
            return
        conn = get_db()
        try:
            with conn.cursor() as cursor:
                ensure_audit_table(cursor)
            conn.commit()
            _audit_table_ready = True
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def order_to_json(
    data
):

    if data is None:
        return None

    return json.dumps(
        data,
        ensure_ascii=False,
        default=str
    )


def write_audit_log(

    cursor,

    order_id: int,

    action: str,

    admin_username: str,

    before_data=None,

    after_data=None
):

    cursor.execute(
        """
        INSERT INTO order_audit_logs
        (
            order_id,
            action,
            admin_username,
            before_data,
            after_data
        )

        VALUES
        (
            %s,
            %s,
            %s,
            %s,
            %s
        )
        """,
        (
            order_id,
            action,
            admin_username,
            order_to_json(
                before_data
            ),
            order_to_json(
                after_data
            )
        )
    )


def parse_audit_json(
    value
):

    if not value:
        return {}

    if isinstance(
        value,
        dict
    ):
        return value

    try:

        return json.loads(
            value
        )

    except Exception:

        return {}


def display_audit_value(
    value
):

    if value is None:
        return "—"

    if value == "":
        return "—"

    if value is True:
        return "是"

    if value is False:
        return "否"

    if value == 1:
        return "是"

    if value == 0:
        return "否"

    return str(
        value
    )


# =========================================================
# Dashboard
# =========================================================

def dashboard_todo_snapshot(cursor=None):
    """回傳今日待辦；可傳入既有 cursor 以避免重複建立 DB 連線。"""
    taipei_now = datetime.now(ZoneInfo("Asia/Taipei"))
    today_text = taipei_now.strftime("%Y/%m/%d")

    snapshot = {
        "orders_last_update_time": "尚未設定",
        "orders_update_due": True,
        "pending_return_requests": 0,
        "pending_forwarding_registers": 0,
        "pending_total": 1,
    }

    own_conn = None
    own_cursor = None

    try:
        if cursor is None:
            own_conn = get_db()
            own_cursor = own_conn.cursor()
            cursor = own_cursor

        try:
            cursor.execute(
                """
                SELECT setting_value
                FROM site_settings
                WHERE setting_key = 'orders_last_update_time'
                LIMIT 1
                """
            )
            row = cursor.fetchone() or {}
            last_update = str(row.get("setting_value") or "").strip()
            if last_update:
                snapshot["orders_last_update_time"] = last_update
                snapshot["orders_update_due"] = not last_update.startswith(today_text)
        except Exception:
            # 若舊資料庫尚無 site_settings，維持「待更新」即可。
            pass

        try:
            cursor.execute(
                """
                SELECT COUNT(*) AS cnt
                FROM customer_return_requests
                WHERE status = 'pending'
                """
            )
            snapshot["pending_return_requests"] = int(
                (cursor.fetchone() or {}).get("cnt") or 0
            )
        except Exception:
            pass

        try:
            cursor.execute(
                """
                SELECT COUNT(*) AS cnt
                FROM customer_forwarding_registers
                WHERE status = 'pending'
                """
            )
            snapshot["pending_forwarding_registers"] = int(
                (cursor.fetchone() or {}).get("cnt") or 0
            )
        except Exception:
            pass

    finally:
        if own_cursor is not None:
            try:
                own_cursor.close()
            except Exception:
                pass

        if own_conn is not None:
            own_conn.close()

    snapshot["pending_total"] = (
        (1 if snapshot["orders_update_due"] else 0)
        + snapshot["pending_return_requests"]
        + snapshot["pending_forwarding_registers"]
    )
    return snapshot



def dashboard_stats():
    """首頁即時統計；訂單數字直接讀正式 orders，會員數字直接讀 members。"""
    taipei_now = datetime.now(ZoneInfo("Asia/Taipei"))
    month_start = taipei_now.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    if month_start.month == 12:
        next_month = month_start.replace(year=month_start.year + 1, month=1)
    else:
        next_month = month_start.replace(month=month_start.month + 1)

    ready_filter = """
        COALESCE(o.is_arrived, 0) = 1
        AND (
            COALESCE(o.is_early_returned, 0) = 1
            OR NOT EXISTS (
                SELECT 1
                FROM orders pending
                WHERE pending.customer_name = o.customer_name
                  AND COALESCE(pending.is_arrived, 0) = 0
                  AND COALESCE(pending.is_returned, 0) = 0
                  AND COALESCE(pending.order_status, '正常') <> '取消'
            )
        )
    """

    stats = {
        "total_orders": 0,
        "ready_orders": 0,
        "ready_weight": 0.0,
        "month_purchase_orders": 0,
        "total_members": 0,
        "line_bound": 0,
        "binding_rate": 0.0,
        "month_label": f"{taipei_now.month} 月",
    }

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT COUNT(*) AS cnt
                FROM orders
                WHERE COALESCE(order_status, '正常') <> '取消'
                """
            )
            stats["total_orders"] = int((cursor.fetchone() or {}).get("cnt") or 0)

            cursor.execute(
                f"""
                SELECT
                    COUNT(*) AS cnt,
                    COALESCE(SUM(COALESCE(o.weight_kg, 0)), 0) AS total_weight
                FROM orders o
                WHERE COALESCE(o.is_returned, 0) = 0
                  AND COALESCE(o.order_status, '正常') <> '取消'
                  AND o.customer_name IS NOT NULL
                  AND TRIM(o.customer_name) <> ''
                  AND ({ready_filter})
                """
            )
            ready_row = cursor.fetchone() or {}
            stats["ready_orders"] = int(ready_row.get("cnt") or 0)
            stats["ready_weight"] = float(ready_row.get("total_weight") or 0)

            cursor.execute(
                """
                SELECT COUNT(*) AS cnt
                FROM orders
                WHERE order_time >= %s
                  AND order_time < %s
                  AND COALESCE(order_status, '正常') <> '取消'
                  AND COALESCE(platform, '') <> '集運'
                """,
                (month_start.date(), next_month.date()),
            )
            stats["month_purchase_orders"] = int((cursor.fetchone() or {}).get("cnt") or 0)

            cursor.execute("SHOW TABLES LIKE 'members'")
            if cursor.fetchone():
                cursor.execute(
                    """
                    SELECT
                        COUNT(*) AS total_members,
                        SUM(
                            CASE
                                WHEN line_user_id IS NOT NULL
                                 AND TRIM(line_user_id) <> ''
                                THEN 1 ELSE 0
                            END
                        ) AS line_bound
                    FROM members
                    """
                )
                member_row = cursor.fetchone() or {}
                stats["total_members"] = int(member_row.get("total_members") or 0)
                stats["line_bound"] = int(member_row.get("line_bound") or 0)
                if stats["total_members"] > 0:
                    stats["binding_rate"] = (
                        stats["line_bound"] / stats["total_members"] * 100.0
                    )

            # 必須在 cursor 尚未離開 with 區塊前查詢今日待辦。
            # v3.28.2 放在 with 之後，cursor 已關閉，導致 fallback 成「尚未設定」。
            stats.update(dashboard_todo_snapshot(cursor))

        return stats
    finally:
        conn.close()


@app.get("/")
async def home(

    request: Request,

    admin: str = Depends(
        verify_admin
    )
):

    return templates.TemplateResponse(
        request=request,
        name="index.html",
        context=dashboard_stats()
    )


@app.get("/api/dashboard-todo-count")
async def dashboard_todo_count(
    admin: str = Depends(verify_admin),
):
    """左側選單徽章專用；由前端背景載入，不阻塞頁面切換。"""
    snapshot = dashboard_todo_snapshot()
    return {
        "pending_total": snapshot["pending_total"],
        "orders_update_due": snapshot["orders_update_due"],
        "orders_last_update_time": snapshot["orders_last_update_time"],
        "pending_return_requests": snapshot["pending_return_requests"],
        "pending_forwarding_registers": snapshot["pending_forwarding_registers"],
    }


# =========================================================
# Orders Page
# =========================================================

@app.get("/orders")
async def orders_page(
    request: Request,
    admin: str = Depends(verify_admin)
):
    result = query_orders()

    return templates.TemplateResponse(
        request=request,
        name="orders.html",
        context={
            **result,
            "platforms": fetch_platforms(),
            "search_order_id": "",
            "search_customer_name": "",
            "search_tracking_number": "",
            "search_amount_rmb": "",
            "search_platform": "",
            "search_order_date": "",
            "search_arrived_status": "",
            "search_returned_status": "",
            "unreturned": "",
        },
    )


# =========================================================
# Search Orders
# =========================================================

@app.get("/orders/search")
async def search_orders(
    request: Request,
    search_order_id: str = "",
    search_customer_name: str = "",
    search_tracking_number: str = "",
    search_amount_rmb: str = "",
    search_platform: str = "",
    search_order_date: str = "",
    search_arrived_status: str = "",
    search_returned_status: str = "",
    unreturned: str = "",
    admin: str = Depends(verify_admin),
):
    result = query_orders(
        search_order_id=search_order_id,
        search_customer_name=search_customer_name,
        search_tracking_number=search_tracking_number,
        search_amount_rmb=search_amount_rmb,
        search_platform=search_platform,
        search_order_date=search_order_date,
        search_arrived_status=search_arrived_status,
        search_returned_status=search_returned_status,
        unreturned=unreturned,
    )

    return templates.TemplateResponse(
        request=request,
        name="order_results.html",
        context={
            **result,
            "search_order_id": search_order_id,
            "search_customer_name": search_customer_name,
            "search_tracking_number": search_tracking_number,
            "search_amount_rmb": search_amount_rmb,
            "search_platform": search_platform,
            "search_order_date": search_order_date,
            "search_arrived_status": search_arrived_status,
            "search_returned_status": search_returned_status,
            "unreturned": unreturned,
        },
    )


# =========================================================
# Order Detail
# =========================================================

@app.get(
    "/orders/{order_id}/detail"
)
async def order_detail(

    request: Request,

    order_id: int,

    search_order_id: str = "",

    search_customer_name: str = "",

    search_tracking_number: str = "",

    search_amount_rmb: str = "",

    search_platform: str = "",

    search_order_date: str = "",

    search_arrived_status: str = "",

    search_returned_status: str = "",

    unreturned: str = "",

    admin: str = Depends(
        verify_admin
    )
):

    order = fetch_order(
        order_id
    )


    if not order:

        raise HTTPException(
            status_code=404,
            detail="找不到訂單"
        )


    return templates.TemplateResponse(
        request=request,
        name="order_detail.html",
        context={
            "order": order,

            "search_order_id":
                search_order_id,

            "search_customer_name":
                search_customer_name,

            "search_tracking_number":
                search_tracking_number,

            "search_amount_rmb":
                search_amount_rmb,

            "search_platform":
                search_platform,

            "search_order_date":
                search_order_date,

            "search_arrived_status":
                search_arrived_status,

            "search_returned_status":
                search_returned_status,

            "unreturned":
                unreturned
        }
    )


# =========================================================
# Edit Order Page
# =========================================================

@app.get(
    "/orders/{order_id}/edit"
)
async def edit_order_page(

    request: Request,

    order_id: int,

    search_order_id: str = "",

    search_customer_name: str = "",

    search_tracking_number: str = "",

    search_amount_rmb: str = "",

    search_platform: str = "",

    search_order_date: str = "",

    search_arrived_status: str = "",

    search_returned_status: str = "",

    unreturned: str = "",

    admin: str = Depends(
        verify_admin
    )
):

    order = fetch_order(
        order_id
    )


    if not order:

        raise HTTPException(
            status_code=404,
            detail="找不到訂單"
        )


    customer_names = (
        fetch_customer_names()
    )

    platforms = (
        fetch_platforms()
    )


    return templates.TemplateResponse(
        request=request,
        name="order_edit.html",
        context={
            "order":
                order,

            "customer_names":
                customer_names,

            "platforms":
                platforms,

            "search_order_id":
                search_order_id,

            "search_customer_name":
                search_customer_name,

            "search_tracking_number":
                search_tracking_number,

            "search_amount_rmb":
                search_amount_rmb,

            "search_platform":
                search_platform,

            "search_order_date":
                search_order_date,

            "search_arrived_status":
                search_arrived_status,

            "search_returned_status":
                search_returned_status,

            "unreturned":
                unreturned
        }
    )


# =========================================================
# Update Order
# =========================================================

@app.post(
    "/orders/{order_id}/edit"
)
async def update_order(

    request: Request,

    order_id: int,

    order_time: str = Form(""),

    customer_name: str = Form(""),

    platform: str = Form(""),

    tracking_number: str = Form(""),

    amount_rmb: str = Form(""),

    purchase_payment_method: str = Form("alipay"),

    card_cost_twd: str = Form(""),

    weight_kg: str = Form(""),

    remarks: str = Form(""),

    is_arrived: Optional[str] = Form(
        None
    ),

    is_returned: Optional[str] = Form(
        None
    ),

    search_order_id: str = Form(
        ""
    ),

    search_customer_name: str = Form(
        ""
    ),

    search_tracking_number: str = Form(
        ""
    ),

    search_amount_rmb: str = Form(
        ""
    ),

    search_platform: str = Form(
        ""
    ),

    search_order_date: str = Form(
        ""
    ),

    search_arrived_status: str = Form(
        ""
    ),

    search_returned_status: str = Form(
        ""
    ),

    unreturned: str = Form(
        ""
    ),

    admin: str = Depends(
        verify_admin
    )
):

    _check_same_origin(request)

    # =====================================================
    # Old Order
    # =====================================================



    # =====================================================
    # Customer
    # =====================================================

    customer_name = (
        customer_name.strip()
    )


    if not customer_name:

        raise HTTPException(
            status_code=400,
            detail="客戶姓名不能空白"
        )


    # =====================================================
    # Date
    # =====================================================

    order_time = (
        order_time.strip()
    )


    if order_time:

        try:

            datetime.strptime(
                order_time,
                "%Y-%m-%d"
            )

        except ValueError:

            raise HTTPException(
                status_code=400,
                detail="日期格式錯誤"
            )


        order_time_value = (
            order_time
        )

    else:

        order_time_value = None


    # =====================================================
    # Amount
    # =====================================================

    amount_rmb = (
        amount_rmb.strip()
    )


    if amount_rmb == "":

        amount_value = None

    else:

        try:

            amount_value = Decimal(
                amount_rmb
            )

        except InvalidOperation:

            raise HTTPException(
                status_code=400,
                detail="人民幣金額格式錯誤"
            )


        if amount_value < 0:

            raise HTTPException(
                status_code=400,
                detail="人民幣金額不能小於 0"
            )


    # =====================================================
    # Weight
    # =====================================================

    weight_kg = (
        weight_kg.strip()
    )


    if weight_kg == "":

        weight_value = None

    else:

        try:

            weight_value = Decimal(
                weight_kg
            )

        except InvalidOperation:

            raise HTTPException(
                status_code=400,
                detail="重量格式錯誤"
            )


        if weight_value < 0:

            raise HTTPException(
                status_code=400,
                detail="重量不能小於 0"
            )


    # =====================================================
    # 採購付款方式 / 實際刷卡成本
    # =====================================================

    purchase_method_value = normalize_purchase_payment_method(
        purchase_payment_method
    )

    try:
        card_cost_value = parse_card_cost(
            card_cost_twd,
            amount_rmb=amount_value or Decimal("0"),
            required=(purchase_method_value == "card"),
        )
    except HTTPException as exc:
        raise HTTPException(status_code=400, detail=exc.detail)

    if purchase_method_value == "alipay":
        card_cost_value = None


    # =====================================================
    # Checkboxes
    # =====================================================

    arrived_value = (
        1
        if is_arrived == "1"
        else 0
    )


    returned_value = (
        1
        if is_returned == "1"
        else 0
    )


    # =====================================================
    # Text
    # =====================================================

    platform_value = (
        platform.strip()
        or None
    )


    tracking_value = (
        tracking_number.strip()
        or None
    )


    remarks_value = (
        remarks.strip()
        or None
    )


    # =====================================================
    # Transaction
    # =====================================================

    ensure_order_cost_columns()
    ensure_audit_storage()
    ensure_rewards_tables()

    conn = get_db()


    try:

        with conn.cursor() as cursor:
            old_order = fetch_locked_order(cursor, order_id)
            if not old_order:
                raise HTTPException(status_code=404, detail="找不到訂單")



            if is_payment_only_order(platform_value, tracking_value, weight_value):
                arrived_value = returned_value = 1

            # Update
            cursor.execute(
                """
                UPDATE orders

                SET
                    order_time = %s,
                    customer_name = %s,
                    platform = %s,
                    tracking_number = %s,
                    amount_rmb = %s,
                    purchase_payment_method = %s,
                    card_cost_twd = %s,
                    weight_kg = %s,
                    remarks = %s,
                    is_arrived = %s,
                    is_returned = %s

                WHERE
                    order_id = %s
                """,
                (
                    order_time_value,
                    customer_name,
                    platform_value,
                    tracking_value,
                    amount_value,
                    purchase_method_value,
                    card_cost_value,
                    weight_value,
                    remarks_value,
                    arrived_value,
                    returned_value,
                    order_id
                )
            )


            # Keep the complete after snapshot (including future columns).
            new_order = fetch_locked_order(cursor, order_id)


            # Audit
            write_audit_log(
                cursor=
                    cursor,

                order_id=
                    order_id,

                action=
                    "UPDATE",

                admin_username=
                    admin,

                before_data=
                    old_order,

                after_data=
                    new_order
            )


        conn.commit()


    except Exception:

        conn.rollback()

        raise


    finally:

        conn.close()


    result = query_orders(

        search_order_id=
            search_order_id,

        search_customer_name=
            search_customer_name,

        search_tracking_number=
            search_tracking_number,

        search_amount_rmb=
            search_amount_rmb,

        search_platform=
            search_platform,

        search_order_date=
            search_order_date,

        search_arrived_status=
            search_arrived_status,

        search_returned_status=
            search_returned_status,

        unreturned=
            unreturned
    )


    return templates.TemplateResponse(
        request=request,
        name="order_results.html",
        context={
            **result,

            "search_order_id":
                search_order_id,

            "search_customer_name":
                search_customer_name,

            "search_tracking_number":
                search_tracking_number,

            "search_amount_rmb":
                search_amount_rmb,

            "search_platform":
                search_platform,

            "search_order_date":
                search_order_date,

            "search_arrived_status":
                search_arrived_status,

            "search_returned_status":
                search_returned_status,

            "unreturned":
                unreturned
        }
    )


def reverse_active_order_points_for_delete(
    cursor,
    order_id: int,
    admin_username: str,
):
    """刪除訂單前扣回該訂單所有尚未反轉的「訂單送點」。

    這個函式必須使用與 DELETE orders 相同的 cursor / transaction，
    這樣如果後續刪除失敗，點數扣回也會一起 rollback。
    """
    cursor.execute(
        """
        SELECT
            award_id,
            batch_id,
            member_id,
            points_awarded
        FROM order_point_awards
        WHERE order_id = %s
          AND is_reversed = 0
        ORDER BY award_id ASC
        FOR UPDATE
        """,
        (order_id,),
    )
    awards = cursor.fetchall()

    reversed_count = 0
    reversed_points = 0

    for award in awards:
        member_id = int(award["member_id"])
        points = int(award.get("points_awarded") or 0)

        if points <= 0:
            cursor.execute(
                """
                UPDATE order_point_awards
                SET is_reversed = 1,
                    reversed_at = CURRENT_TIMESTAMP,
                    reverse_reason = '訂單刪除'
                WHERE award_id = %s
                """,
                (award["award_id"],),
            )
            continue

        cursor.execute(
            """
            INSERT IGNORE INTO member_points (member_id, balance)
            VALUES (%s, 0)
            """,
            (member_id,),
        )
        cursor.execute(
            """
            SELECT balance
            FROM member_points
            WHERE member_id = %s
            FOR UPDATE
            """,
            (member_id,),
        )
        before = int((cursor.fetchone() or {}).get("balance") or 0)
        after = before - points

        cursor.execute(
            """
            UPDATE member_points
            SET balance = %s
            WHERE member_id = %s
            """,
            (after, member_id),
        )

        cursor.execute(
            """
            INSERT INTO member_point_logs
            (
                member_id,
                change_amount,
                balance_before,
                balance_after,
                reason,
                admin_username,
                source_type,
                source_order_id,
                source_batch_id
            )
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
            """,
            (
                member_id,
                -points,
                before,
                after,
                f"訂單 #{order_id} 已刪除，自動扣回訂單點數",
                admin_username,
                "order_delete_reversal",
                order_id,
                award.get("batch_id"),
            ),
        )

        cursor.execute(
            """
            UPDATE order_point_awards
            SET is_reversed = 1,
                reversed_at = CURRENT_TIMESTAMP,
                reverse_reason = '訂單刪除'
            WHERE award_id = %s
            """,
            (award["award_id"],),
        )

        reversed_count += 1
        reversed_points += points

    return reversed_count, reversed_points


# =========================================================
# Delete Order
# =========================================================

@app.post(
    "/orders/{order_id}/delete"
)
async def delete_order(

    request: Request,

    order_id: int,

    search_order_id: str = Form(
        ""
    ),

    search_customer_name: str = Form(
        ""
    ),

    search_tracking_number: str = Form(
        ""
    ),

    search_amount_rmb: str = Form(
        ""
    ),

    search_platform: str = Form(
        ""
    ),

    search_order_date: str = Form(
        ""
    ),

    search_arrived_status: str = Form(
        ""
    ),

    search_returned_status: str = Form(
        ""
    ),

    unreturned: str = Form(
        ""
    ),

    admin: str = Depends(
        verify_admin
    )
):

    _check_same_origin(request)



    ensure_customer_payment_balance_schema()
    ensure_audit_storage()

    conn = get_db()


    try:

        with conn.cursor() as cursor:
            old_order = fetch_locked_order(cursor, order_id)
            if not old_order:
                raise HTTPException(status_code=404, detail="找不到訂單")



            # Audit first
            write_audit_log(
                cursor=
                    cursor,

                order_id=
                    order_id,

                action=
                    "DELETE",

                admin_username=
                    admin,

                before_data=
                    old_order,

                after_data=
                    None
            )


            # 若此訂單曾透過批次送點取得點數，刪除前先在同一 transaction 扣回。
            reverse_active_order_points_for_delete(
                cursor=cursor,
                order_id=order_id,
                admin_username=admin,
            )

            # 餘額扣款訂單刪除時，退回「實際曾扣除」的台幣金額。
            refund_order_balance_for_delete(cursor, old_order, admin)

            # Delete
            cursor.execute(
                """
                DELETE FROM orders

                WHERE order_id = %s
                """,
                (
                    order_id,
                )
            )
            if cursor.rowcount != 1:
                raise HTTPException(status_code=409, detail="訂單已被其他操作移除")


        conn.commit()


    except pymysql.err.IntegrityError:

        conn.rollback()

        raise HTTPException(
            status_code=409,
            detail="這筆訂單仍被其他資料引用，目前無法刪除"
        )


    except Exception:

        conn.rollback()

        raise


    finally:

        conn.close()


    result = query_orders(

        search_order_id=
            search_order_id,

        search_customer_name=
            search_customer_name,

        search_tracking_number=
            search_tracking_number,

        search_amount_rmb=
            search_amount_rmb,

        search_platform=
            search_platform,

        search_order_date=
            search_order_date,

        search_arrived_status=
            search_arrived_status,

        search_returned_status=
            search_returned_status,

        unreturned=
            unreturned
    )


    return templates.TemplateResponse(
        request=request,
        name="order_results.html",
        context={
            **result,

            "search_order_id":
                search_order_id,

            "search_customer_name":
                search_customer_name,

            "search_tracking_number":
                search_tracking_number,

            "search_amount_rmb":
                search_amount_rmb,

            "search_platform":
                search_platform,

            "search_order_date":
                search_order_date,

            "search_arrived_status":
                search_arrived_status,

            "search_returned_status":
                search_returned_status,

            "unreturned":
                unreturned
        }
    )


# =========================================================
# Audit Logs / Restore
# =========================================================

@app.get("/audit-logs")
async def audit_logs_page(
    request: Request,
    restored: str = "",
    admin: str = Depends(verify_admin),
):
    ensure_audit_storage()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """SELECT id, order_id, action, admin_username,
                          before_data, after_data, created_at
                   FROM order_audit_logs ORDER BY id DESC LIMIT 300"""
            )
            rows = cursor.fetchall()
            # Include older restores outside the 300 most recent records.
            cursor.execute(
                """SELECT order_id, before_data FROM order_audit_logs
                   WHERE action = 'RESTORE'"""
            )
            restore_rows = cursor.fetchall()
            # Current presence determines whether a delete is already restored.
            deleted_ids = [row["order_id"] for row in rows if row["action"] == "DELETE"]
            existing_order_ids = set()
            if deleted_ids:
                placeholders = ",".join(["%s"] * len(deleted_ids))
                cursor.execute(
                    f"SELECT order_id FROM orders WHERE order_id IN ({placeholders})",
                    deleted_ids,
                )
                existing_order_ids = {r["order_id"] for r in cursor.fetchall()}
    finally:
        conn.close()

    restored_log_ids = set()
    for record in restore_rows:
        ref = parse_audit_json(record["before_data"]).get("delete_log_id")
        if isinstance(ref, int):
            restored_log_ids.add(ref)

    logs = []
    for row in rows:
        before_data = parse_audit_json(row["before_data"])
        after_data = parse_audit_json(row["after_data"])
        changes = []
        if row["action"] == "UPDATE":
            for field, label in AUDIT_FIELD_LABELS.items():
                original = before_data.get(field)
                current = after_data.get(field)
                if str(original) != str(current):
                    changes.append({
                        "field": field,
                        "label": label,
                        "before": display_audit_value(original),
                        "after": display_audit_value(current),
                    })
        logs.append({
            **row,
            "before": before_data,
            "after": after_data,
            "changes": changes,
            "was_restored": row["id"] in restored_log_ids,
            "order_exists": row["order_id"] in existing_order_ids,
        })

    return templates.TemplateResponse(
        request=request,
        name="audit_logs.html",
        context={"logs": logs, "restored": restored},
    )


def _check_same_origin(request: Request):
    # Basic Auth credentials may be sent by browsers automatically; prevent cross-site form POSTs.
    source = request.headers.get("origin") or request.headers.get("referer")
    if not source:
        raise HTTPException(status_code=403, detail="缺少來源資訊，請從操作紀錄頁按復原")
    parsed = urlparse(source)
    expected_host = request.headers.get("host", "").lower()
    if parsed.scheme != "https" or parsed.netloc.lower() != expected_host:
        raise HTTPException(status_code=403, detail="僅允許從同一個後台網址操作")


@app.post("/audit-logs/{audit_id}/restore")
async def restore_deleted_order(
    request: Request,
    audit_id: int,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_customer_payment_balance_schema()
    ensure_audit_storage()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            # Lock this specific deletion record to serialize two simultaneous restore clicks.
            cursor.execute(
                """SELECT id, order_id, action, before_data
                   FROM order_audit_logs WHERE id = %s FOR UPDATE""",
                (audit_id,),
            )
            deletion = cursor.fetchone()
            if not deletion or deletion["action"] != "DELETE":
                raise HTTPException(status_code=404, detail="找不到有效的刪除紀錄")

            snapshot = parse_audit_json(deletion["before_data"])
            order_id = deletion["order_id"]
            if not snapshot or snapshot.get("order_id") != order_id:
                raise HTTPException(status_code=409, detail="刪除快照不完整，無法安全復原")

            # Refuse reusing a past deletion log even if this order was subsequently deleted again.
            cursor.execute(
                """SELECT before_data FROM order_audit_logs
                   WHERE action = 'RESTORE' AND order_id = %s""",
                (order_id,),
            )
            for entry in cursor.fetchall():
                if parse_audit_json(entry["before_data"]).get("delete_log_id") == audit_id:
                    raise HTTPException(status_code=409, detail="這筆刪除紀錄已經復原過")

            cursor.execute(
                "SELECT order_id FROM orders WHERE order_id = %s FOR UPDATE",
                (order_id,),
            )
            if cursor.fetchone():
                raise HTTPException(status_code=409, detail="相同訂單編號已存在，未覆蓋現有訂單")

            cursor.execute("SHOW COLUMNS FROM orders")
            schema = cursor.fetchall()
            live_columns = {
                c["Field"] for c in schema
                if "GENERATED" not in (c.get("Extra") or "").upper()
            }
            # 允許資料表之後新增「可使用預設值 / NULL」的欄位，
            # 這樣 v3.7 上線前的刪除快照仍可復原。
            if not set(snapshot).issubset(live_columns):
                raise HTTPException(
                    status_code=409,
                    detail="刪除快照含有目前不存在的欄位；未執行復原",
                )

            fields = [col["Field"] for col in schema if col["Field"] in snapshot]
            columns_sql = ", ".join("`" + field.replace("`", "``") + "`" for field in fields)
            placeholders = ", ".join(["%s"] * len(fields))
            cursor.execute(
                f"INSERT INTO orders ({columns_sql}) VALUES ({placeholders})",
                [snapshot[field] for field in fields],
            )

            # 復原只恢復訂單本身，不自動重新扣會員餘額。
            if "balance_deducted_twd" in live_columns:
                cursor.execute(
                    "UPDATE orders SET balance_deducted_twd = 0, balance_member_id = NULL WHERE order_id = %s",
                    (order_id,),
                )
            new_order = fetch_locked_order(cursor, order_id)
            write_audit_log(
                cursor=cursor,
                order_id=order_id,
                action="RESTORE",
                admin_username=admin,
                before_data={"delete_log_id": audit_id},
                after_data=new_order,
            )
        conn.commit()
    except HTTPException:
        conn.rollback()
        raise
    except pymysql.err.IntegrityError as exc:
        conn.rollback()
        raise HTTPException(
            status_code=409,
            detail="復原與現有資料限制衝突（可能是編號、單號或關聯資料），未修改任何訂單",
        ) from exc
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return RedirectResponse(url=f"/audit-logs?restored={order_id}", status_code=303)


# =========================================================
# 新增訂單（與舊 Streamlit 的新增訂單公式一致）
# =========================================================

ORDER_PLATFORMS = (
    "集運", "代付", "拼多多", "淘寶", "閒魚", "1688", "微店",
    "小紅書", "抖音", "京東", "得物",
)
VIP_DISCOUNT = {
    "一般會員": Decimal("1.00"),
    "VIP1": Decimal("0.90"),
    "VIP2": Decimal("0.85"),
    "VIP3": Decimal("0.80"),
}


def member_level_for_name(cursor, name: str) -> str:
    if not name:
        return "一般會員"
    cursor.execute(
        "SELECT member_level FROM members WHERE customer_name = %s LIMIT 1",
        (name,),
    )
    member = cursor.fetchone()
    return str(member["member_level"]) if member and member.get("member_level") else "一般會員"


def calculate_add_fee(amount: Decimal, level: str, platform: str):
    """舊 app.py：集運免費；其餘 1–499→30、500–999→50、之後每 500 +50。
    舊版以 round() 做整數台幣銀行家捨入，這裡使用 Decimal ROUND_HALF_EVEN。
    """
    discount = VIP_DISCOUNT.get(level, Decimal("1.00"))
    if platform == "集運":
        return Decimal("0"), Decimal("0"), discount
    base = Decimal("30") if amount < 500 else Decimal(int(amount // 500) * 50)
    fee = (base * discount).quantize(Decimal("1"), rounding=ROUND_HALF_EVEN)
    return base, fee, discount


def valid_add_amount(raw: str, field: str, max_value: str) -> Decimal:
    try:
        value = Decimal(str(raw).strip())
    except (InvalidOperation, ValueError):
        raise HTTPException(status_code=422, detail=f"{field}格式不正確")
    if not value.is_finite() or value < 0 or value > Decimal(max_value):
        raise HTTPException(status_code=422, detail=f"{field}超出可接受範圍")
    if value.as_tuple().exponent < -2:
        raise HTTPException(status_code=422, detail=f"{field}最多兩位小數")
    return value.quantize(Decimal("0.01"))


def resolve_balance_deduction(method: str, raw, total: Decimal) -> Decimal:
    """空白=全額扣款；指定金額必須在應收範圍內，最多兩位小數。"""
    if method != "balance":
        return Decimal("0.00")
    raw = str(raw or "").strip()
    if not raw:
        return total.quantize(Decimal("0.01"))
    amount = valid_add_amount(raw, "儲值金扣款金額", "999999999.99")
    if amount > total:
        raise HTTPException(status_code=422, detail=f"儲值金扣款金額不可超過本單應收 NT${total:.0f}")
    if amount == 0 and total > 0:
        raise HTTPException(status_code=422, detail="儲值金扣款金額須大於 0；若不扣款請選擇其他付款方式")
    return amount


def add_order_context(**updates):
    state = {
        "order_time": datetime.now(ZoneInfo("Asia/Taipei")).date().isoformat(),
        "customer_name": "",
        "platform": "集運",
        "tracking_number": "",
        "amount_rmb": "0.00",
        "extra_discount": "0",
        "purchase_payment_method": "alipay",
        "card_cost_twd": "",
        "customer_payment_method": "bank_transfer",
        "current_exchange_rate": Decimal("4.7800"),
        "member_balance": Decimal("0.00"),
        "balance_recharge_amount": "",
        "balance_deduction_amount": "",
        "balance_prompt": False,
        "balance_prompt_message": "",
        "balance_required_twd": Decimal("0.00"),
        "balance_shortage_twd": Decimal("0.00"),
        "weight_kg": "0.00",
        "is_arrived": False,
        "is_returned": False,
        "remarks": "",
        "keep_last_name": True,
        "success_id": None,
        "error_message": "",
    }
    state.update(updates)
    return state


def new_order_page_context(**updates):
    ensure_order_cost_columns()
    ensure_customer_payment_balance_schema()
    context = add_order_context(**updates)
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            names = set()
            for source in ("members", "orders"):
                cursor.execute(
                    f"SELECT DISTINCT customer_name FROM {source} "
                    "WHERE customer_name IS NOT NULL AND TRIM(customer_name) <> ''"
                )
                names.update(
                    row["customer_name"] for row in cursor.fetchall()
                    if row.get("customer_name")
                )
            context["customer_names"] = sorted(names)
            context["member_level"] = member_level_for_name(cursor, context["customer_name"])
            context["current_exchange_rate"] = current_customer_exchange_rate(cursor, context["platform"])
            member = member_identity_for_name(cursor, str(context.get("customer_name") or "").strip())
            if member:
                cursor.execute(
                    "SELECT balance FROM member_balances WHERE member_id = %s LIMIT 1",
                    (member["member_id"],),
                )
                balance_row = cursor.fetchone() or {}
                context["member_balance"] = Decimal(str(balance_row.get("balance") or 0)).quantize(Decimal("0.01"))
            else:
                context["member_balance"] = Decimal("0.00")
    finally:
        conn.close()
    context["platforms"] = ORDER_PLATFORMS
    context["customer_payment_methods"] = CUSTOMER_PAYMENT_METHODS
    amount = context["amount_rmb"]
    try:
        amount_dec = valid_add_amount(str(amount), "人民幣金額", "99999999.99")
        base, fee, discount = customer_fee_for_payment(
            amount_dec,
            context["member_level"],
            context["platform"],
            context.get("customer_payment_method"),
        )
        gross_total = customer_total_for_order(
            amount_dec, context["current_exchange_rate"], fee
        )
        activity_discount = parse_order_discount(
            context.get("extra_discount"), gross_total
        )
        total = (gross_total - activity_discount).quantize(Decimal("1"))
        method = normalize_customer_payment_method(context.get("customer_payment_method"))
        deduction = resolve_balance_deduction(method, context.get("balance_deduction_amount"), total)
        context.update({
            "balance_deduction_twd": deduction,
            "other_payment_twd": total - deduction,
            "balance_enough": context["member_balance"] >= deduction,
            "customer_payment_label": CUSTOMER_PAYMENT_METHODS[method],
            "base_fee": base,
            "calculated_fee": fee,
            "vip_discount": discount,
            "gross_customer_total_twd": gross_total,
            "activity_discount_twd": activity_discount,
            "customer_total_twd": total,
            "order_type_label": (
                "代付" if is_payment_order(context.get("platform")) else "代購"
            ),
        })
    except HTTPException as exc:
        context.update({
            "error_message": context.get("error_message") or exc.detail,
            "base_fee": None,
            "calculated_fee": None,
            "vip_discount": None,
            "gross_customer_total_twd": None,
            "activity_discount_twd": None,
            "customer_total_twd": None,
        })
    return context


@app.get("/orders/new")
def new_order_page(request: Request, admin: str = Depends(verify_admin)):
    return templates.TemplateResponse(
        request=request, name="new_order.html", context=new_order_page_context()
    )


@app.get("/orders/new/fee")
def new_order_fee(
    request: Request,
    customer_name: str = "",
    platform: str = "集運",
    amount_rmb: str = "0",
    extra_discount: str = "0",
    customer_payment_method: str = "bank_transfer",
    balance_deduction_amount: str = "",
    admin: str = Depends(verify_admin),
):
    ensure_customer_payment_balance_schema()
    if platform not in ORDER_PLATFORMS:
        return templates.TemplateResponse(
            request=request, name="new_order_fee.html",
            context={"error_message": "請選擇有效的平台"},
        )
    method = normalize_customer_payment_method(customer_payment_method)
    try:
        amount = valid_add_amount(amount_rmb or "0", "人民幣金額", "99999999.99")
    except HTTPException as exc:
        return templates.TemplateResponse(
            request=request, name="new_order_fee.html",
            context={"error_message": exc.detail},
        )
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            level = member_level_for_name(cursor, customer_name.strip())
            rate = current_customer_exchange_rate(cursor, platform)
            member = member_identity_for_name(cursor, customer_name.strip())
            balance = Decimal("0.00")
            if member:
                cursor.execute(
                    "SELECT balance FROM member_balances WHERE member_id = %s LIMIT 1",
                    (member["member_id"],),
                )
                row = cursor.fetchone() or {}
                balance = Decimal(str(row.get("balance") or 0)).quantize(Decimal("0.01"))
    finally:
        conn.close()
    base, fee, discount = customer_fee_for_payment(amount, level, platform, method)
    gross_total = customer_total_for_order(amount, rate, fee)
    try:
        activity_discount = parse_order_discount(extra_discount, gross_total)
    except HTTPException as exc:
        return templates.TemplateResponse(
            request=request,
            name="new_order_fee.html",
            context={"error_message": exc.detail},
        )
    total = (gross_total - activity_discount).quantize(Decimal("1"))
    try:
        deduction = resolve_balance_deduction(method, balance_deduction_amount, total)
    except HTTPException as exc:
        return templates.TemplateResponse(
            request=request, name="new_order_fee.html",
            context={"error_message": exc.detail},
        )
    return templates.TemplateResponse(
        request=request,
        name="new_order_fee.html",
        context={
            "member_level": level,
            "base_fee": base,
            "calculated_fee": fee,
            "vip_discount": discount,
            "customer_payment_method": method,
            "customer_payment_label": CUSTOMER_PAYMENT_METHODS[method],
            "order_type_label": "代付" if is_payment_order(platform) else "代購",
            "current_exchange_rate": rate,
            "gross_customer_total_twd": gross_total,
            "activity_discount_twd": activity_discount,
            "customer_total_twd": total,
            "member_balance": balance,
            "balance_deduction_twd": deduction,
            "other_payment_twd": total - deduction,
            "balance_enough": balance >= deduction,
            "error_message": "",
        },
    )



def balance_recharge_modal_response(
    request: Request,
    *,
    message: str,
    current_balance: Decimal,
    required_twd: Decimal,
    shortage_twd: Decimal,
    recharge_amount: str = "",
):
    return templates.TemplateResponse(
        request=request,
        name="balance_recharge_modal.html",
        context={
            "message": message,
            "current_balance": current_balance,
            "required_twd": required_twd,
            "shortage_twd": shortage_twd,
            "recharge_amount": recharge_amount,
        },
        status_code=200,
        headers={
            "HX-Retarget": "#balance-modal-host",
            "HX-Reswap": "innerHTML",
        },
    )


@app.post("/orders/new")
def create_order(
    request: Request,
    order_time: str = Form(""),
    customer_name: str = Form(""),
    platform: str = Form("集運"),
    tracking_number: str = Form(""),
    amount_rmb: str = Form("0"),
    extra_discount: str = Form("0"),
    purchase_payment_method: str = Form("alipay"),
    card_cost_twd: str = Form(""),
    customer_payment_method: str = Form("bank_transfer"),
    balance_recharge_amount: str = Form(""),
    balance_deduction_amount: str = Form(""),
    weight_kg: str = Form("0"),
    is_arrived: Optional[str] = Form(None),
    is_returned: Optional[str] = Form(None),
    remarks: str = Form(""),
    keep_last_name: Optional[str] = Form(None),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    name = customer_name.strip()
    tracking = tracking_number.strip()
    notes = remarks.strip()
    keep_name = keep_last_name == "1"
    purchase_method = normalize_purchase_payment_method(purchase_payment_method)
    customer_method = normalize_customer_payment_method(customer_payment_method)
    inputs = dict(order_time=order_time, customer_name=name, platform=platform,
                  tracking_number=tracking, amount_rmb=amount_rmb,
                  extra_discount=extra_discount,
                  purchase_payment_method=purchase_method,
                  card_cost_twd=card_cost_twd,
                  customer_payment_method=customer_method,
                  balance_recharge_amount=balance_recharge_amount,
                  balance_deduction_amount=balance_deduction_amount,
                  weight_kg=weight_kg, is_arrived=is_arrived == "1",
                  is_returned=is_returned == "1", remarks=remarks,
                  keep_last_name=keep_name)

    def bad(message):
        return templates.TemplateResponse(
            request=request, name="new_order_panel.html",
            context=new_order_page_context(**inputs, error_message=message),
            status_code=200,  # HTMX replaces the form with a visible validation message.
        )

    if not name or len(name) > 50:
        return bad("請輸入客戶姓名（最多 50 字）")
    if platform not in ORDER_PLATFORMS:
        return bad("請選擇有效的平台")
    if name == "代付" and platform != "代付":
        return bad("代付訂單請在下單平台選擇「代付」，並輸入客戶姓名")
    if name == "代付" and customer_method == "balance":
        return bad("儲值金扣款請輸入實際會員姓名，不可使用「代付」作為姓名")
    if len(tracking) > 50:
        return bad("物流單號最多 50 字")
    if len(notes) > 65535:
        return bad("備註內容過長")
    try:
        date_value = datetime.strptime(order_time, "%Y-%m-%d").date()
    except ValueError:
        return bad("下單日期格式不正確")
    try:
        amount = valid_add_amount(amount_rmb, "人民幣金額", "99999999.99")
        weight = valid_add_amount(weight_kg, "重量", "99999999.99")
        card_cost = parse_card_cost(
            card_cost_twd,
            amount_rmb=amount,
            required=(purchase_method == "card"),
        )
    except HTTPException as exc:
        return bad(exc.detail)

    if purchase_method == "alipay":
        card_cost = None

    recharge_amount = Decimal("0.00")
    recharge_raw = str(balance_recharge_amount or "").strip()

    if recharge_raw and customer_method == "balance":
        try:
            recharge_amount = Decimal(recharge_raw).quantize(Decimal("0.01"))
        except (InvalidOperation, ValueError):
            return bad("請輸入正確的充值金額")

        if (
            not recharge_amount.is_finite()
            or recharge_amount <= 0
            or recharge_amount > Decimal("999999999.99")
        ):
            return bad("充值金額必須大於 0，且不可超過 NT$999,999,999.99")

    # DDL should not run in an order transaction; fail closed if auditing is unavailable.
    ensure_order_cost_columns()
    ensure_customer_payment_balance_schema()
    ensure_audit_storage()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            # 先確保會員存在，餘額扣款才有固定 member_id 可追蹤。
            cursor.execute(
                "INSERT IGNORE INTO members (customer_name) VALUES (%s)",
                (name,),
            )
            member = member_identity_for_name(cursor, name, lock=True)
            if not member:
                raise RuntimeError("新增或讀取會員失敗")
            member_id = int(member["member_id"])
            level = str(member.get("member_level") or "一般會員")
            rate = current_customer_exchange_rate(cursor, platform)
            original_fee, fee, discount = customer_fee_for_payment(
                amount, level, platform, customer_method
            )
            gross_total_twd = customer_total_for_order(amount, rate, fee)
            try:
                activity_discount = parse_order_discount(
                    extra_discount, gross_total_twd
                )
            except HTTPException as exc:
                conn.rollback()
                return bad(exc.detail)
            total_twd = (
                gross_total_twd - activity_discount
            ).quantize(Decimal("1"))

            deduction = resolve_balance_deduction(customer_method, balance_deduction_amount, total_twd)
            payment_only = is_payment_only_order(platform, tracking, weight)

            if customer_method == "balance" and deduction > 0:
                current_balance = member_balance_locked(cursor, member_id)
                shortage = max(
                    Decimal("0.00"),
                    (deduction - current_balance).quantize(Decimal("0.01")),
                )

                if shortage > 0 and recharge_amount <= 0:
                    conn.rollback()
                    return balance_recharge_modal_response(
                        request,
                        message="會員餘額不足，是否有充值？",
                        current_balance=current_balance,
                        required_twd=deduction,
                        shortage_twd=shortage,
                        recharge_amount="",
                    )

                if recharge_amount > 0:
                    balance_after_recharge = (
                        current_balance + recharge_amount
                    ).quantize(Decimal("0.01"))

                    if balance_after_recharge < deduction:
                        shortage_after = (
                            deduction - balance_after_recharge
                        ).quantize(Decimal("0.01"))
                        conn.rollback()
                        return balance_recharge_modal_response(
                            request,
                            message="充值後餘額仍不足，請確認充值金額。",
                            current_balance=current_balance,
                            required_twd=deduction,
                            shortage_twd=shortage_after,
                            recharge_amount=f"{recharge_amount:.2f}",
                        )

                    change_member_balance(
                        cursor,
                        member_id=member_id,
                        change_amount=recharge_amount,
                        action_type="recharge",
                        admin_username=admin,
                        note="新增訂單時充值",
                        prevent_negative=True,
                    )

            cursor.execute(
                """INSERT INTO orders
                   (order_time, customer_name, platform, tracking_number,
                    amount_rmb, purchase_payment_method, card_cost_twd,
                    customer_payment_method, customer_exchange_rate, customer_total_twd,
                    balance_deducted_twd, balance_member_id,
                    weight_kg, is_arrived, is_returned, service_fee, remarks,
                    exchange_rate, member_level_snapshot, original_service_fee,
                    vip_discount_rate, final_service_fee, extra_discount)
                   VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
                (date_value, name, platform, tracking or None, amount,
                 purchase_method, card_cost, customer_method, rate, total_twd,
                 deduction, (member_id if deduction > 0 else None),
                 weight, int(payment_only or is_arrived == "1"),
                 int(payment_only or is_returned == "1"), fee, notes or None,
                 rate, level, original_fee, discount, fee, activity_discount),
            )
            new_id = cursor.lastrowid

            if customer_method == "balance" and deduction > 0:
                change_member_balance(
                    cursor,
                    member_id=member_id,
                    change_amount=-deduction,
                    action_type="order_balance_payment",
                    admin_username=admin,
                    order_id=new_id,
                    note=f"訂單 #{new_id} 餘額扣款",
                    prevent_negative=True,
                )

            new_order = fetch_locked_order(cursor, new_id)
            if not new_order:
                raise RuntimeError("新增後無法讀取訂單，已取消交易")
            write_audit_log(cursor, new_id, "CREATE", admin, None, new_order)
        conn.commit()
    except HTTPException as exc:
        conn.rollback()
        return bad(exc.detail)
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return templates.TemplateResponse(
        request=request,
        name="new_order_panel.html",
        context=new_order_page_context(
            order_time=order_time, customer_name=name if keep_name else "",
            platform=platform, keep_last_name=keep_name, success_id=new_id,
        ),
    )


# =========================================================
# 入庫管理：沿用 Streamlit 解析與 0.05 kg 進位，增加預覽與交易紀錄
# =========================================================

INBOUND_PATTERNS = (
    re.compile(r"([A-Z]{1,3}\d{8,})[^\d\n]*入庫重量\s*([0-9]+(?:\.[0-9]+)?)\s*KG", re.I),
    re.compile(r"(\d{9,})[^\d\n]*入庫重量\s*([0-9]+(?:\.[0-9]+)?)\s*KG", re.I),
    re.compile(r"單號[:：]?\s*([A-Z0-9]{8,})[^\d\n]*重量[:：]?\s*([0-9]+(?:\.[0-9]+)?)", re.I),
)

INBOUND_LIMIT = 100
INBOUND_MAX_CHARS = 50000
INBOUND_MAX_LINES = 300
INBOUND_WEIGHT_MAX = Decimal("10000")
_failed_storage_ready = False
_failed_storage_lock = threading.Lock()


def ensure_failed_storage():
    """既有 failed_orders 相同結構；DDL 在寫入交易之外執行。"""
    global _failed_storage_ready
    if _failed_storage_ready:
        return
    with _failed_storage_lock:
        if _failed_storage_ready:
            return
        conn = get_db()
        try:
            with conn.cursor() as cursor:
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS failed_orders (
                        id INT AUTO_INCREMENT PRIMARY KEY,
                        tracking_number VARCHAR(64) NOT NULL,
                        weight_kg DECIMAL(10,3) NULL,
                        raw_message TEXT NULL,
                        retry_count INT NOT NULL DEFAULT 0,
                        last_error VARCHAR(255) NULL,
                        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                            ON UPDATE CURRENT_TIMESTAMP,
                        UNIQUE KEY uk_tracking (tracking_number)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """)
            conn.commit()
            _failed_storage_ready = True
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()


def inbound_weight(value):
    """舊版 round_weight：小於 0.1→0.1；其餘向上到 0.05。"""
    weight = Decimal(str(value))
    if not weight.is_finite() or weight < 0 or weight > INBOUND_WEIGHT_MAX:
        raise ValueError("重量超出可接受範圍")
    if weight < Decimal("0.1"):
        return Decimal("0.10")
    rounded = ((weight / Decimal("0.05")).to_integral_value(rounding=ROUND_CEILING)
               * Decimal("0.05"))
    if rounded > INBOUND_WEIGHT_MAX:
        raise ValueError("重量超出可接受範圍")
    return rounded.quantize(Decimal("0.01"))


def parse_inbound_text(raw_message):
    if len(raw_message) > INBOUND_MAX_CHARS:
        return {"items": [], "issues": ["貼上文字過長，請分批處理（每批不超過 5 萬字）"],
                "conflicts": [], "fatal": True, "duplicate_count": 0}
    lines = raw_message.splitlines()
    if len(lines) > INBOUND_MAX_LINES:
        return {"items": [], "issues": ["一次最多處理 300 行，請分批貼上"],
                "conflicts": [], "fatal": True, "duplicate_count": 0}
    items_by_tracking = {}
    issues = []
    conflicts = []
    duplicate_count = 0
    for number, line in enumerate(lines, 1):
        line = line.strip()
        if not line:
            continue
        matched = next((m for pattern in INBOUND_PATTERNS
                        if (m := pattern.search(line))), None)
        if not matched:
            issues.append(f"第 {number} 行未找到單號＋重量，已略過")
            continue
        tracking = matched.group(1).strip().upper()
        if len(tracking) > 50:
            issues.append(f"第 {number} 行物流單號過長，已略過")
            continue
        try:
            weight = inbound_weight(matched.group(2))
        except (ValueError, InvalidOperation):
            issues.append(f"第 {number} 行重量格式錯誤，已略過")
            continue
        old = items_by_tracking.get(tracking)
        if old is not None:
            duplicate_count += 1
            if old["weight_kg"] != weight:
                conflicts.append(f"第 {number} 行與第 {old['line']} 行的同一物流單號重量不同，請先確認")
            continue
        items_by_tracking[tracking] = {
            "line": number, "tracking_number": tracking,
            "weight_kg": weight, "raw_line": line,
        }
        if len(items_by_tracking) > INBOUND_LIMIT:
            return {"items": [], "issues": ["每批最多 100 個不同單號，請分批貼上"],
                    "conflicts": [], "fatal": True, "duplicate_count": duplicate_count}
    return {"items": list(items_by_tracking.values()), "issues": issues,
            "conflicts": conflicts, "fatal": False, "duplicate_count": duplicate_count}


def inbound_queue_data():
    ensure_failed_storage()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute("SELECT COUNT(*) AS n FROM failed_orders")
            total = cursor.fetchone()["n"]
            cursor.execute("""SELECT id, tracking_number, weight_kg, raw_message,
                              retry_count, last_error, updated_at FROM failed_orders
                              ORDER BY updated_at DESC, id DESC LIMIT 100""")
            return cursor.fetchall(), total
    finally:
        conn.close()


def inbound_page_context(result=None, raw_message=""):
    queue, queue_total = inbound_queue_data()
    return {"queue": queue, "queue_total": queue_total,
            "result": result, "raw_message": raw_message}


def record_missing_inbound(cursor, tracking, weight, raw, reason):
    # Upsert matches the old Streamlit failed_orders retry queue.
    cursor.execute("""
        INSERT INTO failed_orders
            (tracking_number, weight_kg, raw_message, retry_count, last_error)
        VALUES (%s, %s, %s, 1, %s)
        ON DUPLICATE KEY UPDATE
            weight_kg = VALUES(weight_kg),
            raw_message = VALUES(raw_message),
            last_error = VALUES(last_error),
            retry_count = retry_count + 1,
            updated_at = CURRENT_TIMESTAMP
    """, (tracking, weight, raw[:5000], reason[:250]))


def apply_one_inbound(item, admin):
    """單號一個 transaction；相同單號只一筆記重量，其他筆為 0kg。"""
    tracking, weight = item["tracking_number"], item["weight_kg"]
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""SELECT * FROM orders WHERE tracking_number = %s
                              ORDER BY order_id ASC FOR UPDATE""", (tracking,))
            orders = cursor.fetchall()
            if not orders:
                record_missing_inbound(cursor, tracking, weight,
                                      item.get("raw_line", ""), "找不到對應訂單")
                conn.commit()
                return {"tracking_number": tracking, "weight_kg": weight,
                        "status": "待重試", "note": "找不到對應訂單，已加入佇列"}
            # 顯示該物流單號所屬的客戶（同單號可能綁定不同客戶）。
            customer_names = list(dict.fromkeys(
                (str(order.get("customer_name") or "").strip() or "未填姓名")
                for order in orders
            ))
            owners = "、".join(customer_names)
            primary_owner = str(orders[0].get("customer_name") or "").strip() or "未填姓名"
            changed = 0
            now = datetime.now(ZoneInfo("Asia/Taipei")).strftime("%Y-%m-%d %H:%M")
            for idx, before in enumerate(orders):
                target_weight = weight if idx == 0 else Decimal("0.00")
                if before.get("is_arrived") and before.get("weight_kg") is not None \
                        and Decimal(str(before["weight_kg"])) == target_weight:
                    continue
                label = f"主筆={weight}kg" if idx == 0 else "同單號=0kg"
                note = f"｜自動入庫({now}) {label}"
                cursor.execute("""UPDATE orders
                    SET is_arrived = 1, weight_kg = %s,
                        remarks = CONCAT(COALESCE(remarks, ''), %s)
                    WHERE order_id = %s""",
                    (target_weight, note, before["order_id"]))
                after = fetch_locked_order(cursor, before["order_id"])
                write_audit_log(cursor, before["order_id"], "UPDATE", admin, before, after)
                changed += 1
            # 清除同單號的舊失敗佇列，與更新同時 commit。
            cursor.execute("DELETE FROM failed_orders WHERE tracking_number = %s", (tracking,))
        conn.commit()
        return {"tracking_number": tracking, "weight_kg": weight,
                "status": "成功" if changed else "無需變更",
                "note": (f"客戶：{owners}；{len(orders)} 筆訂單，更新 {changed} 筆；"
                         f"主筆 #{orders[0]['order_id']}（{primary_owner}）")}
    except Exception:
        conn.rollback()
        logging.exception("入庫失敗，單號尾碼=%s", tracking[-4:])
        return {"tracking_number": tracking, "weight_kg": weight,
                "status": "失敗", "note": "更新失敗並已回滾，請查看 Railway Logs"}
    finally:
        conn.close()


@app.get("/inbound")
def inbound_page(request: Request, admin: str = Depends(verify_admin)):
    return templates.TemplateResponse(request=request, name="inbound.html",
                                      context=inbound_page_context())


@app.post("/inbound/preview")
def inbound_preview(request: Request, raw_message: str = Form(""),
                    admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    parsed = parse_inbound_text(raw_message)
    if parsed["items"]:
        conn = get_db()
        try:
            with conn.cursor() as cursor:
                keys = [row["tracking_number"] for row in parsed["items"]]
                placeholders = ",".join(["%s"] * len(keys))
                cursor.execute(
                    "SELECT tracking_number, order_id, customer_name "
                    f"FROM orders WHERE tracking_number IN ({placeholders}) ORDER BY order_id ASC",
                    keys)
                matched_orders = {}
                for order in cursor.fetchall():
                    key = str(order["tracking_number"]).upper()
                    matched_orders.setdefault(key, []).append(order)
            for row in parsed["items"]:
                found = matched_orders.get(row["tracking_number"], [])
                row["matched_count"] = len(found)
                row["first_id"] = found[0]["order_id"] if found else None
                row["customer_names"] = list(dict.fromkeys(
                    str(order.get("customer_name") or "").strip() or "未填姓名"
                    for order in found
                ))
        finally:
            conn.close()
    return templates.TemplateResponse(request=request, name="inbound_preview.html",
                                      context={**parsed, "raw_message": raw_message})


@app.post("/inbound/apply")
def inbound_apply(request: Request, raw_message: str = Form(""),
                  admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    parsed = parse_inbound_text(raw_message)
    if parsed["fatal"] or parsed["conflicts"] or not parsed["items"]:
        result = {"error": "解析有衝突或沒有有效單號，請重新預覽後再確認", "rows": []}
    else:
        ensure_audit_storage()
        ensure_failed_storage()
        rows = [apply_one_inbound(row, admin) for row in parsed["items"]]
        result = {"error": "", "rows": rows,
                  "success_count": sum(r["status"] in ("成功", "無需變更") for r in rows),
                  "pending_count": sum(r["status"] == "待重試" for r in rows)}
    return templates.TemplateResponse(request=request, name="inbound_body.html",
                                      context=inbound_page_context(result=result))


@app.post("/inbound/retry")
def inbound_retry(request: Request, admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    ensure_audit_storage()
    ensure_failed_storage()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""SELECT id, tracking_number, weight_kg, raw_message
                              FROM failed_orders ORDER BY id ASC LIMIT 100""")
            queued = cursor.fetchall()
    finally:
        conn.close()
    results = []
    for row in queued:
        try:
            weight = inbound_weight(row["weight_kg"])
        except (ValueError, TypeError, InvalidOperation):
            results.append({"tracking_number": row["tracking_number"], "weight_kg": "—",
                            "status": "失敗", "note": "佇列重量無效，請刪除後重新貼上"})
            continue
        results.append(apply_one_inbound({"tracking_number": row["tracking_number"],
                                          "weight_kg": weight,
                                          "raw_line": row.get("raw_message") or ""}, admin))
    result = {"error": "", "rows": results,
              "success_count": sum(r["status"] in ("成功", "無需變更") for r in results),
              "pending_count": sum(r["status"] == "待重試" for r in results)}
    return templates.TemplateResponse(request=request, name="inbound_body.html",
                                      context=inbound_page_context(result=result))


@app.post("/inbound/queue/{queue_id}/delete")
def inbound_delete_failed(request: Request, queue_id: int,
                          admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    ensure_failed_storage()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute("DELETE FROM failed_orders WHERE id = %s", (queue_id,))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return templates.TemplateResponse(request=request, name="inbound_body.html",
                                      context=inbound_page_context(
                                          result={"error": "", "rows": [], "message": "佇列項目已刪除"}))

# =========================================================
# 出貨管理：可出貨名單／姓名批次處理（保留舊 Streamlit 的備註標記）
# =========================================================

SHIPPING_DELAY_TAG = "[延後]"
SHIPPING_NOTIFY_TAG = "[已通知]"
SHIPPING_HOME_TAG = "[宅配]"
SHIPPING_ACTIONS = {
    "returned": "標記已運回",
    "early": "標記提前運回",
    "delay": "延後運回",
    "undelay": "取消延後",
    "notify": "標記已通知",
    "unnotify": "取消已通知",
    "home_delivery": "標記宅配",
    "unhome_delivery": "取消宅配標記",
}


def shipping_rows(mode="ready", customer="", hide_delayed=False, hide_notified=False):
    """第一版以當前訂單快照產生名單；不會自動變更訂單。"""
    mode = mode if mode in ("ready", "customer") else "ready"
    customer = str(customer or "").strip()
    if len(customer) > 50:
        customer = customer[:50]
    if mode == "customer" and not customer:
        return [], 0

    ready_filter = """
        COALESCE(o.is_arrived, 0) = 1
        AND (
            COALESCE(o.is_early_returned, 0) = 1
            OR NOT EXISTS (
                SELECT 1 FROM orders pending
                WHERE pending.customer_name = o.customer_name
                  AND COALESCE(pending.is_arrived, 0) = 0
                  AND COALESCE(pending.is_returned, 0) = 0
                  AND COALESCE(pending.order_status, '正常') <> '取消'
            )
        )
    """
    where = [
        "COALESCE(o.is_returned, 0) = 0",
        "COALESCE(o.order_status, '正常') <> '取消'",
        "o.customer_name IS NOT NULL",
        "TRIM(o.customer_name) <> ''",
    ]
    params = []
    if mode == "ready":
        where.append(f"({ready_filter})")
    else:
        where.append("o.customer_name LIKE %s")
        params.append(f"%{customer}%")
    if hide_delayed:
        where.append("(o.remarks IS NULL OR o.remarks NOT LIKE %s)")
        params.append(f"%{SHIPPING_DELAY_TAG}%")
    if hide_notified:
        where.append("(o.remarks IS NULL OR o.remarks NOT LIKE %s)")
        params.append(f"%{SHIPPING_NOTIFY_TAG}%")
    condition = " AND ".join(where)
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""SELECT o.order_id, o.order_time, o.customer_name, o.platform,
                           o.tracking_number, o.weight_kg, o.is_arrived,
                           o.is_returned, o.is_early_returned, o.remarks
                    FROM orders o WHERE {condition}
                    ORDER BY o.customer_name, o.order_id DESC LIMIT 501""",
                params,
            )
            all_rows = cursor.fetchall()
    finally:
        conn.close()
    has_more = len(all_rows) > 500
    rows = [row for row in all_rows[:500] if not row.get("is_returned")]
    for row in rows:
        note = str(row.get("remarks") or "")
        row["delayed"] = SHIPPING_DELAY_TAG in note
        row["notified"] = SHIPPING_NOTIFY_TAG in note
        row["home_delivery"] = SHIPPING_HOME_TAG in note
        row["weight_num"] = float(row.get("weight_kg") or 0)
    return rows, int(has_more)


SHIPPING_RATE_DEFAULTS = {
    "purchase_shipping_rate": Decimal("70"),
    "forwarding_shipping_rate": Decimal("90"),
}


def parse_shipping_rate(value):
    """只接受正數、最多小數二位的每公斤台幣費率。"""
    try:
        rate = Decimal(str(value).strip())
        if not rate.is_finite() or not (Decimal("0.01") <= rate <= Decimal("100000")):
            return None
        if rate != rate.quantize(Decimal("0.01")):
            return None
        return rate
    except (InvalidOperation, ValueError, TypeError):
        return None


def normalize_shipping_rates(values):
    return {
        key: parse_shipping_rate(values.get(key)) or default
        for key, default in SHIPPING_RATE_DEFAULTS.items()
    }


def configured_shipping_rates():
    """出貨統整及賣貨便匯出與前台定價共用 site_settings。"""
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT setting_key, setting_value FROM site_settings
                WHERE setting_key IN ('purchase_shipping_rate', 'forwarding_shipping_rate')
                """
            )
            values = {row["setting_key"]: row["setting_value"] for row in cursor.fetchall()}
        return normalize_shipping_rates(values)
    except pymysql.err.ProgrammingError as exc:
        if exc.args and exc.args[0] == 1146:  # 舊資料庫尚未建立設定表
            return normalize_shipping_rates({})
        raise
    finally:
        conn.close()


def shipping_billable_weight(weight, kind):
    """每位客戶、每一種包裹分類合併重量後，以 0.5 kg 進位。"""
    weight = max(Decimal("0"), Decimal(str(weight or 0)))
    if weight == 0:
        # 未記重的訂單不估運費，避免將未知重量視為已知費用。
        return Decimal("0")
    rounded = (weight / Decimal("0.5")).to_integral_value(rounding=ROUND_CEILING) * Decimal("0.5")
    return max(Decimal("1.0"), rounded) if kind == "forwarding" else max(Decimal("0.5"), rounded)


TW_RETURN_FEES = {"宅配": 100, "賣貨便": 38}


def shipping_fee_breakdown(rows, rates=None, requests_by_order=None):
    """每次運回各自分類合重及進位。台灣端運費獨立列出，不計入 Excel 商品金額。"""
    rates = normalize_shipping_rates(rates or {})
    requests_by_order = requests_by_order or {}
    grouped = {}
    for row in rows:
        if row.get("is_returned") or row.get("order_status") == "取消":
            continue
        name = row["customer_name"]
        g = grouped.setdefault(name, {
            "name": name, "count": 0, "weight": Decimal("0"),
            "forwarding_count": 0, "forwarding_weight": Decimal("0"),
            "purchase_count": 0, "purchase_weight": Decimal("0"),
            "purchase_billed_weight": Decimal("0"), "forwarding_billed_weight": Decimal("0"),
            "purchase_fee": Decimal("0"), "forwarding_fee": Decimal("0"),
            "total_fee": Decimal("0"), "domestic_fee": 0, "shipments": {},
            "unknown_method": False, "partial": False,
        })
        info = requests_by_order.get(int(row.get("order_id") or 0)) or {}
        rid = info.get("request_id")
        method = str(info.get("delivery_method") or "").strip()
        if not method:
            method = "宅配" if row.get("home_delivery") or SHIPPING_HOME_TAG in (row.get("remarks") or "") else "未指定"
        part = g["shipments"].setdefault((rid, method), {
            "request_id": rid, "method": method, "count": 0,
            "expected": int(info.get("total_count") or 0),
            "pending": info.get("status") == "pending",
            "purchase": Decimal("0"), "forwarding": Decimal("0"),
        })
        kind = "forwarding" if row.get("platform") == "集運" else "purchase"
        weight = max(Decimal("0"), Decimal(str(row.get("weight_kg") or 0)))
        part[kind] += weight
        part["count"] += 1
        g["count"] += 1
        g["weight"] += weight
        g[f"{kind}_count"] += 1
        g[f"{kind}_weight"] += weight
    for g in grouped.values():
        g["shipments"] = list(g["shipments"].values())
        for part in g["shipments"]:
            f = shipping_billable_weight(part["forwarding"], "forwarding")
            p = shipping_billable_weight(part["purchase"], "purchase")
            if part["method"] == "宅配" and 0 < f + p < 2:
                if f and p:
                    f = p = Decimal("1")
                elif f:
                    f = Decimal("2")
                else:
                    p = Decimal("2")
            part["purchase_bill"], part["forwarding_bill"] = p, f
            pf = p * rates["purchase_shipping_rate"]
            ff = f * rates["forwarding_shipping_rate"]
            part["international"] = (pf + ff).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
            part["domestic"] = TW_RETURN_FEES.get(part["method"])
            part["partial"] = bool(part["expected"] and part["expected"] != part["count"])
            g["partial"] |= part["partial"]
            g["unknown_method"] |= part["domestic"] is None
            g["purchase_billed_weight"] += p
            g["forwarding_billed_weight"] += f
            g["purchase_fee"] += pf
            g["forwarding_fee"] += ff
            g["total_fee"] += part["international"]
            g["domestic_fee"] += part["domestic"] or 0
        g["estimated_total"] = g["total_fee"] + g["domestic_fee"]
    return list(grouped.values())


def return_batch_short_label(value):
    """只顯示申請當時的船班日期，不引用即將過期或已刪除的船班設定。"""
    first = re.split(r"[｜|]", str(value or "").strip(), maxsplit=1)[0].strip()
    # 既有格式：12/20 海快船班；亦接受完整日期、單純 M/D。
    match = re.match(r"^(?:(\d{4})[-/])?(\d{1,2})[-/](\d{1,2})(?!\d)", first)
    if match:
        try:
            day = datetime(int(match.group(1) or 2000), int(match.group(2)), int(match.group(3)))
            return f"{day.month}/{day.day} 船班"
        except ValueError:
            pass
    return "未選日期"


def shipping_requests_for_pricing(rows):
    """已確認申請優先，未確認的申請只用於估價，不改變原本出貨標記。"""
    names = {
        int(row["order_id"]): str(row.get("customer_name") or "").strip().casefold()
        for row in rows
    }
    if not names:
        return {}
    ids = sorted(names)
    placeholders = ",".join(["%s"] * len(ids))
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT i.order_id, r.customer_name, r.request_id,
                       r.selected_shipping_batch, r.delivery_method, r.total_count, r.status
                FROM customer_return_request_items i
                JOIN customer_return_requests r ON r.request_id = i.request_id
                WHERE i.order_id IN ({placeholders})
                  AND r.status IN ('pending', 'processed')
                ORDER BY (r.status = 'processed') DESC, r.updated_at DESC, r.request_id DESC
                """,
                ids,
            )
            records = cursor.fetchall()
    except pymysql.err.ProgrammingError as exc:
        # 舊資料庫尚未建立申請表時，仍可使用原本的出貨管理。
        if exc.args and exc.args[0] == 1146:
            return {}
        raise
    finally:
        conn.close()
    result = {}
    for record in records:
        order_id = int(record["order_id"])
        if order_id in result or names.get(order_id) != str(record.get("customer_name") or "").strip().casefold():
            continue
        batch = return_batch_short_label(record.get("selected_shipping_batch"))
        method = str(record.get("delivery_method") or "").strip() or "未指定方式"
        result[order_id] = {
            "request_id": record["request_id"],
            "delivery_method": method, "total_count": record.get("total_count"),
            "status": record.get("status"), "label": f"{method} {batch}",
        }
    return result


def shipping_context(mode="ready", customer="", hide_delayed="", hide_notified="", message="", error=""):
    mode = mode if mode in ("ready", "customer") else "ready"
    customer = str(customer or "").strip()[:50]
    hide_delayed = str(hide_delayed or "") == "1"
    hide_notified = str(hide_notified or "") == "1"
    rows, has_more = shipping_rows(mode, customer, hide_delayed, hide_notified)
    # 已運回訂單不進可選取清單、不計重量或運費（SQL 亦已排除）。
    rows = [row for row in rows if not row.get("is_returned")]
    total_weight = sum((max(Decimal("0"), Decimal(str(row.get("weight_kg") or 0))) for row in rows), Decimal("0"))
    request_info = shipping_requests_for_pricing(rows)
    groups = shipping_fee_breakdown(rows, configured_shipping_rates() if rows else None, request_info)
    # 備註標記與統整表共用同一批訂單；前台申請另外一次批次查詢。
    groups_by_name = {g["name"]: g for g in groups}
    processed_requests = {k: v for k, v in request_info.items() if v["status"] == "processed"}
    for g in groups:
        # 統整表的未運回件數只計入已記錄正重量的訂單。
        # 原 count 仍保留全部訂單，供備註標記及原有流程使用。
        g["weighted_package_count"] = 0
        g["delayed_count"] = 0
        g["notified_count"] = 0
        g["home_delivery_count"] = 0
        g["customer_request_count"] = 0
        g["return_batch_counts"] = {}
    for row in rows:
        if row.get("order_status") == "取消":
            continue
        g = groups_by_name.get(row["customer_name"])
        if g is not None:
            if Decimal(str(row.get("weight_kg") or 0)) > 0:
                g["weighted_package_count"] += 1
            g["delayed_count"] += int(bool(row.get("delayed")))
            g["notified_count"] += int(bool(row.get("notified")))
            g["home_delivery_count"] += int(bool(row.get("home_delivery")))
            request_record = processed_requests.get(int(row["order_id"]))
            row["processed_return_request"] = request_record
            if request_record:
                g["customer_request_count"] += 1
                label = request_record["label"]
                g["return_batch_counts"][label] = g["return_batch_counts"].get(label, 0) + 1
    total_fee = sum((g["total_fee"] for g in groups), Decimal("0"))
    return {
        "mode": mode,
        "customer": customer,
        "hide_delayed": hide_delayed,
        "hide_notified": hide_notified,
        "rows": rows,
        "count": len(rows),
        "total_weight": total_weight,
        "total_fee": total_fee,
        "groups": groups,
        "has_more": bool(has_more),
        "message": message,
        "error": error,
        "actions": SHIPPING_ACTIONS,
    }


def _shipping_update_text(remarks, action):
    before = str(remarks or "")
    add_tags = {
        "delay": SHIPPING_DELAY_TAG,
        "notify": SHIPPING_NOTIFY_TAG,
        "home_delivery": SHIPPING_HOME_TAG,
    }
    remove_tags = {
        "undelay": SHIPPING_DELAY_TAG,
        "unnotify": SHIPPING_NOTIFY_TAG,
        "unhome_delivery": SHIPPING_HOME_TAG,
    }
    if action in add_tags:
        tag = add_tags[action]
        return before if tag in before else (before + " " + tag).strip()
    if action in remove_tags:
        tag = remove_tags[action]
        return before.replace(tag, "").strip()
    return before


class ShippingDelayConfirmation(Exception):
    """延後訂單需由管理員再次確認，尚未修改任何訂單。"""
    def __init__(self, order_ids, delayed_rows):
        self.order_ids = list(order_ids)
        self.delayed_rows = [
            {"order_id": row["order_id"],
             "customer_name": str(row.get("customer_name") or ""),
             "tracking_number": str(row.get("tracking_number") or "")}
            for row in delayed_rows
        ]


def apply_shipping_action(order_ids, action, admin, mode="ready", customer="",
                          hide_delayed=False, hide_notified=False, max_orders=100,
                          confirmed_delayed_ids=()):
    """一批訂單同 transaction；無變更不寫 log。出錯時整批回滾。"""
    if action not in SHIPPING_ACTIONS:
        raise HTTPException(status_code=422, detail="無效的出貨操作")
    max_orders = max(1, min(int(max_orders or 100), 500))
    if len(order_ids) != len(set(order_ids)) or not 1 <= len(order_ids) <= max_orders:
        raise HTTPException(status_code=422, detail=f"每批請選擇 1～{max_orders} 筆不重複訂單")
    if any(oid <= 0 for oid in order_ids):
        raise HTTPException(status_code=422, detail="訂單編號不正確")
    if mode not in ("ready", "customer"):
        raise HTTPException(status_code=422, detail="出貨模式不正確")
    # 限制提交的訂單必須出現在本次查詢範圍，避免改造表單跨客戶批次操作。
    visible, truncated = shipping_rows(mode, customer, hide_delayed, hide_notified)
    allowed = {row["order_id"] for row in visible}
    if not set(order_ids).issubset(allowed):
        raise HTTPException(status_code=409, detail="訂單名單已變動，請刷新列表後重新勾選")
    ensure_audit_storage()
    conn = get_db()
    changed = 0
    try:
        with conn.cursor() as cursor:
            keys = sorted(order_ids)
            placeholders = ",".join(["%s"] * len(keys))
            cursor.execute(
                f"SELECT * FROM orders WHERE order_id IN ({placeholders}) ORDER BY order_id FOR UPDATE",
                keys,
            )
            before_rows = cursor.fetchall()
            if len(before_rows) != len(keys):
                raise HTTPException(status_code=409, detail="部分訂單已不存在，請重新查詢")
            # 先檢查整批，再寫入；即使延後訂單在最後一筆，也不會先更新其他訂單。
            for old in before_rows:
                oid = old["order_id"]
                if old.get("order_status") == "取消" or old.get("is_returned"):
                    raise HTTPException(status_code=409, detail=f"#{oid} 已取消或已運回，整批未更動")
                if action == "returned" and not old.get("is_arrived"):
                    raise HTTPException(status_code=409, detail=f"#{oid} 尚未到倉，整批未更動")
            if action == "returned":
                delayed_rows = [row for row in before_rows
                                if SHIPPING_DELAY_TAG in str(row.get("remarks") or "")]
                if not {row["order_id"] for row in delayed_rows}.issubset(set(confirmed_delayed_ids)):
                    # 鎖定後重新核對，包含送出前後才被標記延後的訂單。
                    raise ShippingDelayConfirmation(keys, delayed_rows)
            for old in before_rows:
                oid = old["order_id"]
                if action == "returned":
                    cursor.execute("UPDATE orders SET is_returned = 1 WHERE order_id = %s", (oid,))
                elif action == "early":
                    if old.get("is_early_returned"):
                        continue
                    cursor.execute("UPDATE orders SET is_early_returned = 1 WHERE order_id = %s", (oid,))
                else:
                    revised = _shipping_update_text(old.get("remarks"), action)
                    if revised == str(old.get("remarks") or ""):
                        continue
                    cursor.execute("UPDATE orders SET remarks = %s WHERE order_id = %s", (revised, oid))
                after = fetch_locked_order(cursor, oid)
                write_audit_log(cursor, oid, "UPDATE", admin, old, after)
                changed += 1
        conn.commit()
        return changed
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def shipping_delay_confirmation_response(request, confirmation, mode, customer,
                                         hide_delayed, hide_notified):
    return templates.TemplateResponse(
        request=request, name="shipping_delay_confirm.html",
        context={
            "order_ids": confirmation.order_ids,
            "delayed_rows": confirmation.delayed_rows,
            "mode": mode, "customer": customer,
            "hide_delayed": hide_delayed, "hide_notified": hide_notified,
        },
        headers={"HX-Retarget": "#ship-delay-confirm-host", "HX-Reswap": "innerHTML"},
    )


@app.get("/shipping")
def shipping_page(request: Request, mode: str = "ready", customer: str = "",
                  hide_delayed: str = "", hide_notified: str = "",
                  admin: str = Depends(verify_admin)):
    context = shipping_context(mode, customer, hide_delayed, hide_notified)
    return templates.TemplateResponse(request=request, name="shipping.html", context=context)


@app.get("/shipping/list")
def shipping_list(request: Request, mode: str = "ready", customer: str = "",
                  hide_delayed: str = "", hide_notified: str = "",
                  admin: str = Depends(verify_admin)):
    context = shipping_context(mode, customer, hide_delayed, hide_notified)
    return templates.TemplateResponse(request=request, name="shipping_body.html", context=context)


@app.post("/shipping/apply")
def shipping_apply(request: Request, selected_order_ids: list[int] = Form([]),
                   action: str = Form(""), mode: str = Form("ready"),
                   customer: str = Form(""), hide_delayed: str = Form(""),
                   hide_notified: str = Form(""),
                   admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    error = ""
    message = ""
    try:
        changed = apply_shipping_action(
            selected_order_ids, action, admin, mode, customer,
            hide_delayed == "1", hide_notified == "1",
        )
        message = f"{SHIPPING_ACTIONS[action]}：成功更新 {changed} 筆訂單，並記錄變更。" if changed else "選取的訂單沒有需要更新的欄位。"
    except ShippingDelayConfirmation as confirmation:
        return shipping_delay_confirmation_response(
            request, confirmation, mode, customer, hide_delayed, hide_notified,
        )
    except HTTPException as exc:
        if exc.status_code not in (409, 422):
            raise
        error = str(exc.detail)
    context = shipping_context(mode, customer, hide_delayed, hide_notified,
                               message=message, error=error)
    return templates.TemplateResponse(request=request, name="shipping_body.html", context=context)


def line_notice_visible_ids(mode, customer, hide_delayed, hide_notified, names):
    rows, _ = shipping_rows(mode, customer, hide_delayed == "1", hide_notified == "1")
    selected = {name: [] for name in names}
    for row in rows:
        if row["customer_name"] in selected:
            selected[row["customer_name"]].append(int(row["order_id"]))
    return selected


@app.post("/shipping/line-notices/preview")
def preview_line_notices(
    request: Request,
    selected_customers: list[str] = Form([]),
    mode: str = Form("ready"),
    customer: str = Form(""),
    hide_delayed: str = Form(""),
    hide_notified: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    names = list(dict.fromkeys(selected_customers))
    if not 1 <= len(names) <= 100:
        raise HTTPException(status_code=422, detail="每批請勾選 1～100 位客戶。")
    try:
        _, _, test_user = line_arrival.line_settings()
        ensure_return_request_tables()
        line_arrival.ensure_notice_table(get_db)
        visible = line_notice_visible_ids(mode, customer, hide_delayed, hide_notified, names)
        with closing(get_db()) as conn, conn.cursor() as cursor:
            entries = [line_arrival.preview_entry(cursor, name, visible[name], test_user) for name in names]
        return JSONResponse({"entries": entries, "test_mode": bool(test_user)},
                            headers={"Cache-Control": "no-store"})
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception:
        logging.exception("LINE notice preview failed")
        raise HTTPException(status_code=503, detail="無法讀取通知名單，請稍後再試。") from None


@app.post("/shipping/line-notices/send")
def send_line_notice(
    request: Request,
    name: str = Form(...),
    revision: str = Form(...),
    mode: str = Form("ready"),
    customer: str = Form(""),
    hide_delayed: str = Form(""),
    hide_notified: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    if not re.fullmatch(r"[0-9a-f]{64}", revision):
        raise HTTPException(status_code=422, detail="請先重新預覽通知。")
    try:
        token, liff_id, test_user = line_arrival.line_settings()
        visible = line_notice_visible_ids(mode, customer, hide_delayed, hide_notified, [name])
        notice = line_arrival.reserve_notice(get_db, name, visible[name], revision, admin, liff_id, test_user)
        if notice["sent_at"]:
            return {"status": "already_sent"}
        if notice["age_seconds"] >= 23 * 3600:
            raise ValueError("之前的發送結果未確認，請到 LINE 聊天室核對")
        ensure_audit_storage()
        line_arrival.push_notice(token, notice)
        line_arrival.record_notice_sent(
            get_db, notice["notice_id"], admin, _shipping_update_text, fetch_locked_order, write_audit_log
        )
        return {"status": "accepted"}
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception:
        logging.exception("LINE notice operation failed")
        raise HTTPException(status_code=503, detail="尚未確認發送結果，請重新預覽後再試。") from None


@app.post("/shipping/apply-customers")
def shipping_apply_customers(
    request: Request,
    selected_customers: list[str] = Form([]),
    action: str = Form(""),
    mode: str = Form("ready"),
    customer: str = Form(""),
    hide_delayed: str = Form(""),
    hide_notified: str = Form(""),
    admin: str = Depends(verify_admin),
):
    """將批次操作套用到勾選客戶在目前名單中的所有未運回訂單。"""
    _check_same_origin(request)
    error = ""
    message = ""
    try:
        names = [str(name or "").strip() for name in selected_customers]
        names = [name for name in names if name]
        if len(names) != len(set(names)) or not 1 <= len(names) <= 100:
            raise HTTPException(status_code=422, detail="每批請選擇 1～100 位不重複客戶")
        if action not in SHIPPING_ACTIONS:
            raise HTTPException(status_code=422, detail="請先選擇有效的批次操作")

        visible_rows, _ = shipping_rows(
            mode, customer, hide_delayed == "1", hide_notified == "1"
        )
        visible_names = {row["customer_name"] for row in visible_rows}
        if not set(names).issubset(visible_names):
            raise HTTPException(status_code=409, detail="客戶名單已變動，請更新列表後重新勾選")

        chosen = set(names)
        order_ids = [
            int(row["order_id"])
            for row in visible_rows
            if row["customer_name"] in chosen and not row.get("is_returned")
        ]
        if not order_ids:
            raise HTTPException(status_code=409, detail="勾選客戶目前沒有可批次處理的未運回訂單")
        if len(order_ids) > 500:
            raise HTTPException(status_code=422, detail="勾選客戶對應超過 500 筆訂單，請分批處理")

        changed = apply_shipping_action(
            order_ids, action, admin, mode, customer,
            hide_delayed == "1", hide_notified == "1",
            max_orders=500,
        )
        customer_count = len(names)
        message = (
            f"{SHIPPING_ACTIONS[action]}：已對 {customer_count} 位客戶執行，成功更新 {changed} 筆訂單，並記錄變更。"
            if changed else
            f"勾選的 {customer_count} 位客戶目前沒有需要更新的欄位。"
        )
    except ShippingDelayConfirmation as confirmation:
        return shipping_delay_confirmation_response(
            request, confirmation, mode, customer, hide_delayed, hide_notified,
        )
    except HTTPException as exc:
        if exc.status_code not in (409, 422):
            raise
        error = str(exc.detail)

    context = shipping_context(
        mode, customer, hide_delayed, hide_notified,
        message=message, error=error
    )
    return templates.TemplateResponse(
        request=request, name="shipping_body.html", context=context
    )


@app.post("/shipping/confirm-returned")
def shipping_confirm_returned(
    request: Request,
    selected_order_ids: list[int] = Form([]),
    confirmed_delayed_ids: list[int] = Form([]),
    mode: str = Form("ready"),
    customer: str = Form(""),
    hide_delayed: str = Form(""),
    hide_notified: str = Form(""),
    admin: str = Depends(verify_admin),
):
    """僅確認視窗中的原始訂單 ID，不重新展開客戶名單。"""
    _check_same_origin(request)
    error = ""
    message = ""
    try:
        if (not confirmed_delayed_ids or
                not set(confirmed_delayed_ids).issubset(set(selected_order_ids))):
            raise HTTPException(status_code=422, detail="確認的延後訂單不正確，請重新勾選")
        changed = apply_shipping_action(
            selected_order_ids, "returned", admin, mode, customer,
            hide_delayed == "1", hide_notified == "1", max_orders=500,
            confirmed_delayed_ids=confirmed_delayed_ids,
        )
        message = f"標記已運回：成功更新 {changed} 筆訂單，並記錄變更。"
    except ShippingDelayConfirmation as confirmation:
        return shipping_delay_confirmation_response(
            request, confirmation, mode, customer, hide_delayed, hide_notified,
        )
    except HTTPException as exc:
        if exc.status_code not in (409, 422):
            raise
        error = str(exc.detail)
    context = shipping_context(mode, customer, hide_delayed, hide_notified,
                               message=message, error=error)
    return templates.TemplateResponse(request=request, name="shipping_body.html", context=context)


# =========================================================
# 出貨 Excel：選客戶匯出統整／名下訂單明細，或只匯出勾選訂單
# =========================================================

@app.post("/shipping/export")
def shipping_export(
    request: Request,
    export_kind: str = Form(""),
    return_date: str = Form(""),
    selected_customers: list[str] = Form([]),
    selected_order_ids: list[int] = Form([]),
    mode: str = Form("ready"),
    customer: str = Form(""),
    hide_delayed: str = Form(""),
    hide_notified: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    if export_kind not in ("customer_summary", "customer_details", "selected_orders"):
        raise HTTPException(status_code=422, detail="匯出類型不正確")
    if mode not in ("ready", "customer"):
        raise HTTPException(status_code=422, detail="出貨模式不正確")

    # 所有出貨 Excel 都必須由使用者先指定本次運回日期。
    return_date = str(return_date or "").strip()
    try:
        ship_date = datetime.strptime(return_date, "%Y-%m-%d").date()
    except ValueError:
        raise HTTPException(status_code=422, detail="請先選擇正確的運回日期")

    if export_kind == "selected_orders":
        if not 1 <= len(selected_order_ids) <= 500 or len(set(selected_order_ids)) != len(selected_order_ids):
            raise HTTPException(status_code=422, detail="請先選取 1～500 筆不重複訂單")
    else:
        max_customers = 100 if export_kind == "customer_summary" else 500
        if not 1 <= len(selected_customers) <= max_customers or len(set(selected_customers)) != len(selected_customers):
            if export_kind == "customer_summary":
                raise HTTPException(status_code=422, detail="賣貨便統整表一次請選取 1～100 位不重複客戶")
            raise HTTPException(status_code=422, detail="請先選取 1～500 位不重複客戶")

    # 與目前畫面使用完全相同的查詢條件及前 500 筆範圍，避免偽造跨客戶匯出。
    rows, _has_more = shipping_rows(
        mode, customer, hide_delayed == "1", hide_notified == "1"
    )
    if export_kind == "selected_orders":
        allowed_ids = {row["order_id"] for row in rows}
        if not set(selected_order_ids).issubset(allowed_ids):
            raise HTTPException(status_code=409, detail="名單已變動，請更新後重新勾選訂單")
        chosen = set(selected_order_ids)
        export_rows = [row for row in rows if row["order_id"] in chosen]
    else:
        allowed_names = {row["customer_name"] for row in rows}
        if not set(selected_customers).issubset(allowed_names):
            raise HTTPException(status_code=409, detail="名單已變動，請更新後重新勾選客戶")
        chosen = set(selected_customers)
        export_rows = [row for row in rows if row["customer_name"] in chosen]

    # 明細表不含運費。賣貨便商品表沿用國際運費欄，避免重複計收台灣運費。
    if export_kind == "customer_summary":
        groups = shipping_fee_breakdown(export_rows, configured_shipping_rates() if export_rows else None,
                                        shipping_requests_for_pricing(export_rows))
    date_code = ship_date.strftime("%Y%m%d")

    try:
        if export_kind == "customer_summary":
            payload = make_sellnow_xlsm(groups, ship_date)
            filename = f"{date_code}賣貨便批次匯入.xlsm"
            media_type = "application/vnd.ms-excel.sheet.macroEnabled.12"
        else:
            payload = make_shipping_detail_xlsx(export_rows, ship_date)
            # 使用者指定的固定檔名格式：(運回日期)明細表
            filename = f"{date_code}明細表.xlsx"
            media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=422, detail=str(exc))

    return Response(
        content=payload,
        media_type=media_type,
        headers={
            "Content-Disposition": f"attachment; filename=shipping; filename*=UTF-8''{quote(filename)}",
            "Cache-Control": "no-store",
            "X-Content-Type-Options": "nosniff",
        },
    )



# =========================================================
# 前台運回申請管理
# =========================================================

RETURN_REQUEST_STATUS_LABELS = {
    "pending": "待處理",
    "processed": "已處理",
    "cancelled": "已取消",
}


def return_request_time_taipei(value) -> str:
    """Railway MySQL TIMESTAMP is stored/read as UTC here; display in Taiwan time."""
    if not value:
        return "—"

    dt = value

    if isinstance(value, str):
        text = value.strip()
        parsed = None
        for fmt in (
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%dT%H:%M:%S",
            "%Y-%m-%d %H:%M:%S.%f",
        ):
            try:
                parsed = datetime.strptime(text, fmt)
                break
            except ValueError:
                continue
        if parsed is None:
            return text
        dt = parsed

    if not isinstance(dt, datetime):
        return str(dt)

    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=ZoneInfo("UTC"))

    return dt.astimezone(
        ZoneInfo("Asia/Taipei")
    ).strftime("%Y-%m-%d %H:%M:%S")


def ensure_return_request_tables():
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS customer_return_requests (
                    request_id INT AUTO_INCREMENT PRIMARY KEY,
                    customer_name VARCHAR(255) NOT NULL,
                    selected_shipping_batch VARCHAR(255) NOT NULL,
                    delivery_method VARCHAR(50) NOT NULL DEFAULT '面交/自取',
                    total_count INT NOT NULL DEFAULT 0,
                    total_weight DECIMAL(10,3) NOT NULL DEFAULT 0,
                    estimated_fee DECIMAL(10,2) NOT NULL DEFAULT 0,
                    status ENUM('pending','processed','cancelled') NOT NULL DEFAULT 'pending',
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    INDEX idx_return_request_status_created (status, created_at),
                    INDEX idx_return_request_customer (customer_name)
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS customer_return_request_items (
                    id INT AUTO_INCREMENT PRIMARY KEY,
                    request_id INT NOT NULL,
                    order_id INT NOT NULL,
                    tracking_number VARCHAR(255) NULL,
                    platform VARCHAR(50) NULL,
                    weight_kg DECIMAL(10,3) NULL,
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE KEY uk_request_order (request_id, order_id),
                    INDEX idx_return_item_request (request_id),
                    CONSTRAINT fk_return_req_items_request
                        FOREIGN KEY (request_id) REFERENCES customer_return_requests(request_id)
                        ON DELETE CASCADE
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS customer_return_recipients (
                    request_id INT NOT NULL PRIMARY KEY,
                    recipient_ciphertext TEXT NOT NULL,
                    CONSTRAINT fk_return_recipient_request FOREIGN KEY (request_id)
                        REFERENCES customer_return_requests(request_id) ON DELETE CASCADE
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
            """)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def return_request_rows(status="pending", customer=""):
    ensure_return_request_tables()
    status = status if status in ("pending", "processed", "cancelled", "all") else "pending"
    customer = str(customer or "").strip()[:80]
    where = []
    params = []
    if status != "all":
        where.append("r.status = %s")
        params.append(status)
    if customer:
        where.append("r.customer_name LIKE %s")
        params.append(f"%{customer}%")
    where_sql = "WHERE " + " AND ".join(where) if where else ""
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT
                    r.request_id,
                    r.customer_name,
                    r.selected_shipping_batch,
                    r.delivery_method,
                    r.total_count,
                    r.total_weight,
                    r.estimated_fee,
                    r.status,
                    r.created_at,
                    r.updated_at,
                    EXISTS(SELECT 1 FROM customer_return_recipients p WHERE p.request_id=r.request_id) AS has_recipient
                FROM customer_return_requests r
                {where_sql}
                ORDER BY r.created_at DESC, r.request_id DESC
                LIMIT 300
                """,
                params,
            )
            rows = cursor.fetchall()
    finally:
        conn.close()
    for row in rows:
        row["shipping_batch_short"] = return_batch_short_label(row.get("selected_shipping_batch"))
        row["total_weight_num"] = float(row.get("total_weight") or 0)
        row["estimated_fee_num"] = float(row.get("estimated_fee") or 0)
        row["status_label"] = RETURN_REQUEST_STATUS_LABELS.get(
            row.get("status"),
            row.get("status") or "—",
        )
        row["created_at_tw"] = return_request_time_taipei(row.get("created_at"))
        row["updated_at_tw"] = return_request_time_taipei(row.get("updated_at"))
    return rows


def return_request_context(status="pending", customer="", message="", error=""):
    rows = return_request_rows(status, customer)
    return {
        "status": status if status in ("pending", "processed", "cancelled", "all") else "pending",
        "customer": str(customer or "").strip()[:80],
        "requests": rows,
        "shop_export_count": sum(
            1 for row in rows
            if row.get("delivery_method") == "賣貨便"
            and row.get("status") in ("pending", "processed")
            and row.get("has_recipient")
        ),
        "total_count": sum(int(row.get("total_count") or 0) for row in rows),
        "total_weight": sum(float(row.get("total_weight") or 0) for row in rows),
        "total_fee": sum(float(row.get("estimated_fee") or 0) for row in rows),
        "message": message,
        "error": error,
    }


def fetch_return_request_detail(request_id: int):
    ensure_return_request_tables()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT r.request_id, customer_name, selected_shipping_batch,
                       delivery_method, total_count, total_weight, estimated_fee,
                       r.status, r.created_at, r.updated_at, p.recipient_ciphertext
                FROM customer_return_requests r
                LEFT JOIN customer_return_recipients p ON p.request_id=r.request_id
                WHERE r.request_id = %s
                LIMIT 1
                """,
                (request_id,),
            )
            request_row = cursor.fetchone()
            if not request_row:
                return None, []
            cursor.execute(
                """
                SELECT
                    i.order_id,
                    COALESCE(o.order_time, NULL) AS order_time,
                    COALESCE(o.customer_name, %s) AS customer_name,
                    COALESCE(o.platform, i.platform) AS platform,
                    COALESCE(o.tracking_number, i.tracking_number) AS tracking_number,
                    COALESCE(o.weight_kg, i.weight_kg, 0) AS weight_kg,
                    COALESCE(o.is_arrived, 0) AS is_arrived,
                    COALESCE(o.is_returned, 0) AS is_returned,
                    COALESCE(o.is_early_returned, 0) AS is_early_returned,
                    COALESCE(o.remarks, '') AS remarks
                FROM customer_return_request_items i
                LEFT JOIN orders o ON o.order_id = i.order_id
                WHERE i.request_id = %s
                ORDER BY i.order_id ASC
                """,
                (request_row["customer_name"], request_id),
            )
            items = cursor.fetchall()
    finally:
        conn.close()
    ciphertext = request_row.pop("recipient_ciphertext", None)
    try:
        request_row["recipient"] = decrypt_recipient(ciphertext, request_id)
    except Exception:
        request_row["recipient_error"] = "無法解密收件資訊，請確認後台加密金鑰"
    request_row["shipping_batch_short"] = return_batch_short_label(request_row.get("selected_shipping_batch"))
    request_row["total_weight_num"] = float(request_row.get("total_weight") or 0)
    request_row["estimated_fee_num"] = float(request_row.get("estimated_fee") or 0)
    request_row["status_label"] = RETURN_REQUEST_STATUS_LABELS.get(
        request_row.get("status"),
        request_row.get("status") or "—",
    )
    request_row["created_at_tw"] = return_request_time_taipei(
        request_row.get("created_at")
    )
    request_row["updated_at_tw"] = return_request_time_taipei(
        request_row.get("updated_at")
    )
    for item in items:
        item["weight_num"] = float(item.get("weight_kg") or 0)
        item["is_early_returned_bool"] = bool(item.get("is_early_returned"))
    return request_row, items


@app.get("/shipping/requests")
def shipping_requests_page(
    request: Request,
    status: str = "pending",
    customer: str = "",
    message: str = "",
    admin: str = Depends(verify_admin),
):
    context = return_request_context(status, customer, message=message)
    return templates.TemplateResponse(
        request=request, name="shipping_requests.html", context=context,
        headers={"Cache-Control": "no-store"},
    )


@app.get("/shipping/requests/{request_id}/detail")
def shipping_request_detail(
    request: Request,
    request_id: int,
    admin: str = Depends(verify_admin),
):
    request_row, items = fetch_return_request_detail(request_id)
    if not request_row:
        raise HTTPException(status_code=404, detail="找不到這筆運回申請")
    return templates.TemplateResponse(
        request=request,
        name="shipping_request_detail.html",
        context={"request_row": request_row, "items": items},
        headers={"Cache-Control": "no-store"},
    )


def selected_return_export_ids(form):
    try:
        ids = [int(value) for value in form.getlist("selected_request_ids")]
    except (TypeError, ValueError):
        raise HTTPException(status_code=422, detail="申請編號不正確")
    if not 1 <= len(ids) <= 500 or len(ids) != len(set(ids)) or min(ids) <= 0:
        raise HTTPException(status_code=422, detail="請選擇 1～500 筆不重複的運回申請")
    return ids


def return_export_rows(ids):
    ensure_return_request_tables()
    placeholders = ",".join(["%s"] * len(ids))
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(f"""
                SELECT r.request_id, r.customer_name, r.selected_shipping_batch,
                       r.estimated_fee, r.status, r.delivery_method, p.recipient_ciphertext
                FROM customer_return_requests r
                LEFT JOIN customer_return_recipients p ON r.request_id=p.request_id
                WHERE r.request_id IN ({placeholders})
                ORDER BY r.request_id
            """, ids)
            rows = cursor.fetchall()
    finally:
        conn.close()
    if len(rows) != len(ids):
        raise HTTPException(status_code=409, detail="部分申請已不存在")
    bad = [str(row["request_id"]) for row in rows
           if row["delivery_method"] != "賣貨便" or row["status"] not in ("pending", "processed")]
    if bad:
        raise HTTPException(status_code=422, detail="只能匯出待處理或已處理的賣貨便申請，請取消勾選 #" + ", #".join(bad))
    for row in rows:
        try:
            row["recipient"] = decrypt_recipient(row.pop("recipient_ciphertext"), row["request_id"])
        except Exception:
            raise HTTPException(status_code=409, detail="收件資料無法解密，請確認後台金鑰設定")
        if not valid_shop_recipient(row["recipient"]):
            raise HTTPException(status_code=422, detail=f"申請 #{row['request_id']} 無完整六碼店號、姓名或手機，請勿匯出")
        row["shipping_batch_short"] = return_batch_short_label(row["selected_shipping_batch"])
        row["amount"] = int(Decimal(str(row["estimated_fee"] or 0)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        row["shipping"] = 38
        row["product"] = ("橘貓代購 " + row["shipping_batch_short"] + " 運費")[:200]
    return rows


@app.post("/shipping/requests/export-preview")
async def return_export_preview(request: Request, admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    form = await request.form()
    ids = selected_return_export_ids(form)
    rows = return_export_rows(ids)
    return templates.TemplateResponse(request=request, name="return_export_preview.html",
        context={"rows": rows}, headers={"Cache-Control": "no-store"})


@app.post("/shipping/requests/export")
async def return_export_download(request: Request, admin: str = Depends(verify_admin)):
    _check_same_origin(request)
    form = await request.form()
    ids = selected_return_export_ids(form)
    rows = return_export_rows(ids)
    try:
        for row in rows:
            rid = row["request_id"]
            row["amount"] = int(form.get(f"amount_{rid}", ""))
            row["shipping"] = int(form.get(f"shipping_{rid}", ""))
            row["product"] = str(form.get(f"product_{rid}", "")).strip()
            if not 1 <= len(row["product"]) <= 200 or re.search(r"[\x00-\x1f\x7f]", row["product"]):
                raise ValueError(f"申請 #{rid} 商品名稱不正確")
        data = make_return_order_xlsm(rows)
    except (TypeError, ValueError) as exc:
        return templates.TemplateResponse(request=request, name="return_export_preview.html",
            context={"rows": rows, "error": str(exc)}, status_code=422, headers={"Cache-Control":"no-store"})
    filename = quote("賣貨便_運回訂單匯入_" + datetime.now(ZoneInfo("Asia/Taipei")).strftime("%Y%m%d_%H%M") + ".xlsm")
    return Response(content=data, media_type="application/vnd.ms-excel.sheet.macroEnabled.12",
        headers={"Content-Disposition": "attachment; filename*=UTF-8''" + filename, "Cache-Control":"no-store"})


@app.post("/shipping/requests/apply")
async def shipping_requests_apply(
    request: Request,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)

    form = await request.form()

    action = str(form.get("action") or "").strip()
    status_filter = str(form.get("status_filter") or "pending").strip()
    customer_filter = str(form.get("customer_filter") or "").strip()

    if action not in ("processed", "cancelled"):
        raise HTTPException(status_code=422, detail="申請操作不正確")

    raw_ids = form.getlist("selected_request_ids")
    ids = []

    for value in raw_ids:
        try:
            request_id = int(value)
        except (TypeError, ValueError):
            continue

        if request_id > 0:
            ids.append(request_id)

    if len(ids) != len(set(ids)) or not 1 <= len(ids) <= 100:
        raise HTTPException(
            status_code=422,
            detail="每次請選擇 1～100 筆不重複申請",
        )

    ensure_return_request_tables()

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            placeholders = ",".join(["%s"] * len(ids))

            cursor.execute(
                f"""
                SELECT request_id, status
                FROM customer_return_requests
                WHERE request_id IN ({placeholders})
                FOR UPDATE
                """,
                ids,
            )
            current = cursor.fetchall()

            if len(current) != len(ids):
                raise HTTPException(
                    status_code=409,
                    detail="部分申請已不存在，請重新整理",
                )

            non_pending = [
                row["request_id"]
                for row in current
                if row.get("status") != "pending"
            ]

            if non_pending:
                raise HTTPException(
                    status_code=409,
                    detail="部分申請已被處理，請重新整理後再操作",
                )

            cursor.execute(
                f"""
                UPDATE customer_return_requests
                SET status = %s
                WHERE request_id IN ({placeholders})
                  AND status = 'pending'
                """,
                [action] + ids,
            )
            changed = cursor.rowcount

            early_return_count = 0

            # 「已處理」就是代表客戶的提前運回申請已接受，
            # 因此不再需要另外勾選，直接同步標記申請內訂單。
            if action == "processed":
                cursor.execute(
                    f"""
                    SELECT DISTINCT order_id
                    FROM customer_return_request_items
                    WHERE request_id IN ({placeholders})
                    """,
                    ids,
                )

                item_rows = cursor.fetchall()

                order_ids = [
                    int(row["order_id"])
                    for row in item_rows
                    if row.get("order_id") is not None
                ]

                if order_ids:
                    order_placeholders = ",".join(
                        ["%s"] * len(order_ids)
                    )

                    cursor.execute(
                        f"""
                        UPDATE orders
                        SET is_early_returned = 1
                        WHERE order_id IN ({order_placeholders})
                        """,
                        order_ids,
                    )

                    early_return_count = cursor.rowcount

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    label = RETURN_REQUEST_STATUS_LABELS[action]

    target_status = (
        "pending"
        if status_filter in ("pending", "all")
        else status_filter
    )

    result_message = f"已將 {changed} 筆申請標記為{label}。"

    if action == "processed":
        result_message += (
            f" 同步將 {early_return_count} 筆訂單標記為提前運回。"
        )

    qs = (
        f"status={quote(target_status)}"
        f"&customer={quote(customer_filter)}"
        f"&message={quote(result_message)}"
    )

    return RedirectResponse(
        url=f"/shipping/requests?{qs}",
        status_code=303,
    )


# =========================================================
# 會員管理：沿用舊 Streamlit 的會員等級 / 備註 / LINE 綁定資訊
# =========================================================

MEMBER_LEVELS = ("一般會員", "VIP1", "VIP2", "VIP3")


def ensure_members_table_admin():
    """確保會員表與舊版需要的欄位存在；不建立餘額 / 儲值欄位。"""
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS members (
                    member_id INT AUTO_INCREMENT PRIMARY KEY,
                    customer_name VARCHAR(255) NOT NULL,
                    member_level VARCHAR(50) NOT NULL DEFAULT '一般會員',
                    note TEXT NULL,
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    line_user_id VARCHAR(100) NULL,
                    line_name VARCHAR(100) NULL,
                    UNIQUE KEY uk_customer_name (customer_name)
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
            cursor.execute("SHOW COLUMNS FROM members")
            existing = {row["Field"] for row in cursor.fetchall()}
            additions = {
                "member_level": "VARCHAR(50) NOT NULL DEFAULT '一般會員'",
                "note": "TEXT NULL",
                "created_at": "TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP",
                "updated_at": "TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP",
                "line_user_id": "VARCHAR(100) NULL",
                "line_name": "VARCHAR(100) NULL",
            }
            for name, ddl in additions.items():
                if name not in existing:
                    cursor.execute(f"ALTER TABLE members ADD COLUMN {name} {ddl}")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def sync_members_from_orders_admin():
    """將 orders 中尚未存在的客戶同步進 members；不改既有會員資料。"""
    ensure_members_table_admin()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT DISTINCT customer_name
                FROM orders
                WHERE customer_name IS NOT NULL
                  AND TRIM(customer_name) <> ''
                """
            )
            names = [row["customer_name"] for row in cursor.fetchall() if row.get("customer_name")]
            if names:
                cursor.executemany(
                    "INSERT IGNORE INTO members (customer_name) VALUES (%s)",
                    [(name,) for name in names],
                )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def member_order_stats(names):
    """避免 members / orders customer_name 不同 collation 的 JOIN 問題，以 Python 合併統計。"""
    names = [str(x) for x in names if x]
    if not names:
        return {}
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            result = {}
            # 依批次查詢，避免 IN 過長。
            for start in range(0, len(names), 200):
                batch = names[start:start + 200]
                placeholders = ",".join(["%s"] * len(batch))
                cursor.execute(
                    f"""
                    SELECT
                        customer_name,
                        COUNT(*) AS order_count,
                        SUM(CASE WHEN COALESCE(is_returned,0)=0 THEN 1 ELSE 0 END) AS unreturned_count,
                        COALESCE(SUM(weight_kg),0) AS total_weight,
                        MAX(order_time) AS last_order_date
                    FROM orders
                    WHERE customer_name IN ({placeholders})
                      AND COALESCE(order_status, '正常') <> '取消'
                    GROUP BY customer_name
                    """,
                    batch,
                )
                for row in cursor.fetchall():
                    result[str(row["customer_name"])] = row
            return result
    finally:
        conn.close()


def member_rows(keyword="", level="all", page=1, per_page=50):
    """
    會員管理列表：
    - 不再每次進頁面都從 orders 全量同步 members。
    - 預設只抓當頁會員，避免一次渲染 500 人。
    - 訂單統計只計算當頁會員。
    """
    ensure_members_table_admin()
    ensure_customer_payment_balance_schema()

    keyword = str(keyword or "").strip()[:100]
    level = str(level or "all")

    if level not in ("all",) + MEMBER_LEVELS:
        level = "all"

    try:
        page = max(1, int(page or 1))
    except (TypeError, ValueError):
        page = 1

    try:
        per_page = int(per_page or 50)
    except (TypeError, ValueError):
        per_page = 50

    per_page = max(20, min(per_page, 100))

    where = ["1=1"]
    params = []

    if keyword:
        where.append(
            """
            (
                customer_name LIKE %s
                OR COALESCE(line_name,'') LIKE %s
                OR COALESCE(line_user_id,'') LIKE %s
            )
            """
        )
        like = f"%{keyword}%"
        params.extend([like, like, like])

    if level != "all":
        where.append("member_level = %s")
        params.append(level)

    where_sql = " AND ".join(where)

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            # 所有會員等級統計（不受目前搜尋條件影響）
            cursor.execute(
                """
                SELECT member_level, COUNT(*) AS cnt
                FROM members
                GROUP BY member_level
                """
            )
            counts = {
                row["member_level"]: int(row["cnt"] or 0)
                for row in cursor.fetchall()
            }

            cursor.execute(
                "SELECT COUNT(*) AS cnt FROM members"
            )
            all_member_count = int(
                (cursor.fetchone() or {}).get("cnt") or 0
            )

            # 目前仍存在於 members 的會員儲值金餘額加總
            # 避免 member_balances 中歷史殘留 / 孤兒 member_id 被一起計入。
            cursor.execute(
                """
                SELECT COALESCE(SUM(mb.balance), 0) AS total_balance
                FROM members m
                INNER JOIN member_balances mb
                    ON mb.member_id = m.member_id
                """
            )
            total_balance_row = cursor.fetchone() or {}
            total_balance = Decimal(
                str(total_balance_row.get("total_balance") or 0)
            ).quantize(Decimal("0.01"))

            # 目前搜尋條件筆數
            cursor.execute(
                f"""
                SELECT COUNT(*) AS cnt
                FROM members
                WHERE {where_sql}
                """,
                params,
            )
            filtered_count = int(
                (cursor.fetchone() or {}).get("cnt") or 0
            )

            total_pages = max(
                1,
                (filtered_count + per_page - 1) // per_page
            )

            if page > total_pages:
                page = total_pages

            offset = (page - 1) * per_page

            cursor.execute(
                f"""
                SELECT
                    member_id,
                    customer_name,
                    member_level,
                    note,
                    line_user_id,
                    line_name,
                    created_at,
                    updated_at
                FROM members
                WHERE {where_sql}
                ORDER BY updated_at DESC, member_id DESC
                LIMIT %s OFFSET %s
                """,
                params + [per_page, offset],
            )
            rows = cursor.fetchall()

    finally:
        conn.close()

    # 只計算本頁會員的訂單統計
    stats = member_order_stats(
        [row.get("customer_name") for row in rows]
    )

    for row in rows:
        st = stats.get(str(row.get("customer_name")), {})
        row["order_count"] = int(
            st.get("order_count") or 0
        )
        row["unreturned_count"] = int(
            st.get("unreturned_count") or 0
        )
        row["total_weight_num"] = float(
            st.get("total_weight") or 0
        )
        row["last_order_date"] = st.get("last_order_date")

        if row.get("member_level") not in MEMBER_LEVELS:
            row["member_level"] = "一般會員"

    pagination = {
        "page": page,
        "per_page": per_page,
        "total_pages": total_pages,
        "filtered_count": filtered_count,
        "all_member_count": all_member_count,
        "has_prev": page > 1,
        "has_next": page < total_pages,
        "prev_page": max(1, page - 1),
        "next_page": min(total_pages, page + 1),
        "start_item": (
            offset + 1 if filtered_count > 0 else 0
        ),
        "end_item": min(
            offset + len(rows),
            filtered_count,
        ),
    }

    return (
        rows,
        counts,
        keyword,
        level,
        pagination,
        total_balance,
    )



def fetch_member_admin(member_id: int):
    ensure_members_table_admin()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT member_id, customer_name, member_level, note,
                       line_user_id, line_name, created_at, updated_at
                FROM members
                WHERE member_id = %s
                LIMIT 1
                """,
                (member_id,),
            )
            return cursor.fetchone()
    finally:
        conn.close()


def member_detail_context(member_id: int):
    ensure_rewards_tables()
    ensure_customer_payment_balance_schema()
    member = fetch_member_admin(member_id)
    if not member:
        raise HTTPException(status_code=404, detail="找不到會員")
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT order_id, order_time, platform, tracking_number,
                       amount_rmb, weight_kg, is_arrived, is_returned, order_status
                FROM orders
                WHERE customer_name = %s
                ORDER BY order_time DESC, order_id DESC
                LIMIT 10
                """,
                (member["customer_name"],),
            )
            orders = cursor.fetchall()
            cursor.execute(
                """
                SELECT COUNT(*) AS order_count,
                       SUM(CASE WHEN COALESCE(is_returned,0)=0 THEN 1 ELSE 0 END) AS unreturned_count,
                       COALESCE(SUM(weight_kg),0) AS total_weight,
                       COALESCE(SUM(amount_rmb),0) AS total_rmb
                FROM orders
                WHERE customer_name = %s
                  AND COALESCE(order_status, '正常') <> '取消'
                """,
                (member["customer_name"],),
            )
            stats = cursor.fetchone() or {}

            cursor.execute(
                "SELECT balance FROM member_points WHERE member_id = %s LIMIT 1",
                (member_id,),
            )
            point_row = cursor.fetchone() or {}
            points_balance = int(point_row.get("balance") or 0)

            cursor.execute(
                """
                SELECT
                    mc.member_coupon_id,
                    mc.status,
                    mc.issued_reason,
                    mc.issued_at,
                    mc.expires_at,
                    ct.coupon_name
                FROM member_coupons mc
                LEFT JOIN coupon_templates ct ON ct.coupon_id = mc.coupon_id
                WHERE mc.member_id = %s
                ORDER BY mc.issued_at DESC, mc.member_coupon_id DESC
                LIMIT 10
                """,
                (member_id,),
            )
            member_coupons = cursor.fetchall()

            cursor.execute(
                "SELECT balance FROM member_balances WHERE member_id = %s LIMIT 1",
                (member_id,),
            )
            balance_row = cursor.fetchone() or {}
            balance_twd = Decimal(str(balance_row.get("balance") or 0)).quantize(Decimal("0.01"))

            cursor.execute(
                """
                SELECT log_id, change_amount, balance_before, balance_after,
                       action_type, order_id, note, admin_username, created_at
                FROM member_balance_logs
                WHERE member_id = %s
                ORDER BY log_id DESC
                LIMIT 10
                """,
                (member_id,),
            )
            balance_logs = cursor.fetchall()
    finally:
        conn.close()
    stats["order_count"] = int(stats.get("order_count") or 0)
    stats["unreturned_count"] = int(stats.get("unreturned_count") or 0)
    stats["total_weight_num"] = float(stats.get("total_weight") or 0)
    stats["total_rmb_num"] = float(stats.get("total_rmb") or 0)
    return {
        "member": member,
        "orders": orders,
        "stats": stats,
        "member_levels": MEMBER_LEVELS,
        "points_balance": points_balance,
        "member_coupons": member_coupons,
        "balance_twd": balance_twd,
        "balance_logs": balance_logs,
    }


@app.get("/members")
def members_page(
    request: Request,
    keyword: str = "",
    level: str = "all",
    page: int = 1,
    per_page: int = 50,
    admin: str = Depends(verify_admin),
):
    (
        rows,
        counts,
        keyword,
        level,
        pagination,
        total_balance,
    ) = member_rows(
        keyword,
        level,
        page,
        per_page,
    )

    return templates.TemplateResponse(
        request=request,
        name="members.html",
        context={
            "members": rows,
            "level_counts": counts,
            "keyword": keyword,
            "level": level,
            "member_levels": MEMBER_LEVELS,
            "pagination": pagination,
            "total_balance": total_balance,
        },
    )


@app.get("/members/search")
def members_search(
    request: Request,
    keyword: str = "",
    level: str = "all",
    page: int = 1,
    per_page: int = 50,
    admin: str = Depends(verify_admin),
):
    (
        rows,
        counts,
        keyword,
        level,
        pagination,
        total_balance,
    ) = member_rows(
        keyword,
        level,
        page,
        per_page,
    )

    return templates.TemplateResponse(
        request=request,
        name="members_results.html",
        context={
            "members": rows,
            "level_counts": counts,
            "keyword": keyword,
            "level": level,
            "member_levels": MEMBER_LEVELS,
            "pagination": pagination,
            "total_balance": total_balance,
        },
    )


@app.get("/members/export-balances")
def export_member_balances(admin: str = Depends(verify_admin)):
    ensure_members_table_admin()
    ensure_customer_payment_balance_schema()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
                SELECT m.customer_name, mb.balance
                FROM members m
                INNER JOIN member_balances mb ON mb.member_id = m.member_id
                WHERE mb.balance > 0
                ORDER BY mb.balance DESC, m.customer_name ASC
            """)
            rows = cursor.fetchall()
    finally:
        conn.close()

    data = make_member_balance_xlsx(rows)
    today = datetime.now(ZoneInfo("Asia/Taipei")).strftime("%Y%m%d")
    filename = f"會員儲值金餘額_{today}.xlsx"
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}",
            "Cache-Control": "no-store",
            "X-Content-Type-Options": "nosniff",
        },
    )


@app.get("/members/{member_id}/detail")
def member_detail(
    request: Request,
    member_id: int,
    admin: str = Depends(verify_admin),
):
    return templates.TemplateResponse(
        request=request,
        name="member_detail.html",
        context=member_detail_context(member_id),
    )


@app.get("/members/{member_id}/edit")
def member_edit_page(
    request: Request,
    member_id: int,
    admin: str = Depends(verify_admin),
):
    context = member_detail_context(member_id)
    return templates.TemplateResponse(request=request, name="member_edit.html", context=context)


@app.post("/members/{member_id}/edit")
def member_edit_save(
    request: Request,
    member_id: int,
    member_level: str = Form("一般會員"),
    note: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    if member_level not in MEMBER_LEVELS:
        raise HTTPException(status_code=422, detail="會員等級不正確")
    note_value = str(note or "").strip()
    if len(note_value) > 65535:
        raise HTTPException(status_code=422, detail="備註內容過長")

    ensure_members_table_admin()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                "SELECT member_id FROM members WHERE member_id = %s FOR UPDATE",
                (member_id,),
            )
            if not cursor.fetchone():
                raise HTTPException(status_code=404, detail="找不到會員")
            cursor.execute(
                """
                UPDATE members
                SET member_level = %s,
                    note = %s
                WHERE member_id = %s
                """,
                (member_level, note_value or None, member_id),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return templates.TemplateResponse(
        request=request,
        name="member_detail.html",
        context={**member_detail_context(member_id), "message": "會員資料已更新。"},
    )


@app.post("/members/{member_id}/balance/adjust")
def member_balance_adjust(
    request: Request,
    member_id: int,
    operation: str = Form("recharge"),
    amount_twd: str = Form(""),
    note: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_members_table_admin()
    ensure_customer_payment_balance_schema()
    operation = str(operation or "").strip()
    if operation not in ("recharge", "add", "subtract"):
        raise HTTPException(status_code=422, detail="餘額異動類型不正確")
    try:
        amount = Decimal(str(amount_twd).strip()).quantize(Decimal("0.01"))
    except (InvalidOperation, ValueError):
        raise HTTPException(status_code=422, detail="請輸入正確的台幣金額")
    if not amount.is_finite() or amount <= 0 or amount > Decimal("999999999.99"):
        raise HTTPException(status_code=422, detail="餘額異動金額超出可接受範圍")
    note_value = str(note or "").strip()[:255]
    change = -amount if operation == "subtract" else amount
    action_type = {
        "recharge": "recharge",
        "add": "manual_add",
        "subtract": "manual_subtract",
    }[operation]
    label = {
        "recharge": "儲值",
        "add": "手動增加",
        "subtract": "手動扣款",
    }[operation]

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                "SELECT member_id FROM members WHERE member_id = %s FOR UPDATE",
                (member_id,),
            )
            if not cursor.fetchone():
                raise HTTPException(status_code=404, detail="找不到會員")
            before, after = change_member_balance(
                cursor,
                member_id=member_id,
                change_amount=change,
                action_type=action_type,
                admin_username=admin,
                note=note_value or label,
                prevent_negative=True,
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return templates.TemplateResponse(
        request=request,
        name="member_detail.html",
        context={
            **member_detail_context(member_id),
            "message": f"{label}完成：NT${amount:.2f}，目前餘額 NT${after:.2f}",
        },
    )


# =========================================================
# 優惠券 / 點數
# =========================================================

REWARD_COUPON_STATUSES = ("unused", "used", "cancelled")
REWARD_EFFECT_TYPES = ("manual", "service_fee_free", "service_fee_discount")
_reward_schema_lock = threading.Lock()
_reward_schema_ready = False


def _reward_add_column(cursor, table_name, column_name, ddl):
    cursor.execute(f"SHOW COLUMNS FROM `{table_name}` LIKE %s", (column_name,))
    if cursor.fetchone():
        return
    cursor.execute(f"ALTER TABLE `{table_name}` ADD COLUMN {ddl}")


def ensure_rewards_tables():
    """優惠券 / 點數底層資料表。

    優惠券方案使用軟刪除，避免刪除方案後歷史發放紀錄失去名稱。
    已發放的優惠券可綁定指定訂單核銷，並把手續費異動寫回 orders，
    因此利潤報表會直接使用核銷後的 service_fee。
    """
    global _reward_schema_ready
    if _reward_schema_ready:
        return

    with _reward_schema_lock:
        if _reward_schema_ready:
            return

        ensure_members_table_admin()
        conn = get_db()
        try:
            with conn.cursor() as cursor:
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS member_points (
                        member_id INT NOT NULL PRIMARY KEY,
                        balance INT NOT NULL DEFAULT 0,
                        updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                            ON UPDATE CURRENT_TIMESTAMP
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS member_point_logs (
                        log_id BIGINT AUTO_INCREMENT PRIMARY KEY,
                        member_id INT NOT NULL,
                        change_amount INT NOT NULL,
                        balance_before INT NOT NULL,
                        balance_after INT NOT NULL,
                        reason VARCHAR(255) NULL,
                        admin_username VARCHAR(100) NULL,
                        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        INDEX idx_point_member (member_id),
                        INDEX idx_point_created (created_at)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )
                _reward_add_column(
                    cursor, "member_point_logs", "source_type",
                    "`source_type` VARCHAR(40) NULL"
                )
                _reward_add_column(
                    cursor, "member_point_logs", "source_order_id",
                    "`source_order_id` INT NULL"
                )
                _reward_add_column(
                    cursor, "member_point_logs", "source_batch_id",
                    "`source_batch_id` BIGINT NULL"
                )

                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS point_award_batches (
                        batch_id BIGINT AUTO_INCREMENT PRIMARY KEY,
                        start_date DATE NOT NULL,
                        end_date DATE NOT NULL,
                        points_per_order INT NOT NULL,
                        reason VARCHAR(255) NULL,
                        allow_repeat TINYINT(1) NOT NULL DEFAULT 0,
                        selected_count INT NOT NULL DEFAULT 0,
                        awarded_count INT NOT NULL DEFAULT 0,
                        skipped_count INT NOT NULL DEFAULT 0,
                        admin_username VARCHAR(100) NULL,
                        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        INDEX idx_point_batch_created (created_at)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )

                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS order_point_awards (
                        award_id BIGINT AUTO_INCREMENT PRIMARY KEY,
                        batch_id BIGINT NOT NULL,
                        order_id INT NOT NULL,
                        member_id INT NOT NULL,
                        points_awarded INT NOT NULL,
                        is_reversed TINYINT(1) NOT NULL DEFAULT 0,
                        reversed_at TIMESTAMP NULL,
                        reverse_reason VARCHAR(255) NULL,
                        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        UNIQUE KEY uk_point_batch_order (batch_id, order_id),
                        INDEX idx_point_award_order (order_id),
                        INDEX idx_point_award_member (member_id),
                        INDEX idx_point_award_reversed (is_reversed)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )

                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS coupon_templates (
                        coupon_id INT AUTO_INCREMENT PRIMARY KEY,
                        coupon_name VARCHAR(120) NOT NULL,
                        description TEXT NULL,
                        is_active TINYINT(1) NOT NULL DEFAULT 1,
                        created_by VARCHAR(100) NULL,
                        created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                            ON UPDATE CURRENT_TIMESTAMP
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )
                cursor.execute(
                    """
                    CREATE TABLE IF NOT EXISTS member_coupons (
                        member_coupon_id BIGINT AUTO_INCREMENT PRIMARY KEY,
                        coupon_id INT NOT NULL,
                        member_id INT NOT NULL,
                        status VARCHAR(20) NOT NULL DEFAULT 'unused',
                        issued_reason VARCHAR(255) NULL,
                        issued_by VARCHAR(100) NULL,
                        issued_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                        expires_at DATE NULL,
                        used_at TIMESTAMP NULL,
                        INDEX idx_member_coupon_member (member_id),
                        INDEX idx_member_coupon_status (status),
                        INDEX idx_member_coupon_coupon (coupon_id)
                    ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                    """
                )

                # 方案：核銷規則 + 軟刪除
                _reward_add_column(
                    cursor, "coupon_templates", "effect_type",
                    "`effect_type` VARCHAR(40) NOT NULL DEFAULT 'manual'"
                )
                _reward_add_column(
                    cursor, "coupon_templates", "effect_value",
                    "`effect_value` DECIMAL(10,2) NULL"
                )
                _reward_add_column(
                    cursor, "coupon_templates", "is_deleted",
                    "`is_deleted` TINYINT(1) NOT NULL DEFAULT 0"
                )

                # 會員券：綁定訂單與核銷前後手續費
                _reward_add_column(
                    cursor, "member_coupons", "used_order_id",
                    "`used_order_id` INT NULL"
                )
                _reward_add_column(
                    cursor, "member_coupons", "service_fee_before",
                    "`service_fee_before` DECIMAL(10,2) NULL"
                )
                _reward_add_column(
                    cursor, "member_coupons", "service_fee_after",
                    "`service_fee_after` DECIMAL(10,2) NULL"
                )
                _reward_add_column(
                    cursor, "member_coupons", "redemption_action",
                    "`redemption_action` VARCHAR(40) NULL"
                )
                _reward_add_column(
                    cursor, "member_coupons", "redemption_value",
                    "`redemption_value` DECIMAL(10,2) NULL"
                )
                _reward_add_column(
                    cursor, "member_coupons", "redemption_note",
                    "`redemption_note` VARCHAR(255) NULL"
                )
                _reward_add_column(
                    cursor, "member_coupons", "redeemed_by",
                    "`redeemed_by` VARCHAR(100) NULL"
                )

            conn.commit()
            _reward_schema_ready = True
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()



def reconcile_cancelled_order_points():
    """把已取消訂單先前透過「訂單批次送點」取得的點數自動扣回。

    同一訂單若曾參加多個送點批次，會逐筆扣回尚未反轉的點數紀錄。
    """
    ensure_rewards_tables()

    conn = get_db()
    reversed_count = 0
    reversed_points = 0

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    opa.award_id,
                    opa.order_id,
                    opa.member_id,
                    opa.points_awarded,
                    opa.batch_id
                FROM order_point_awards opa
                INNER JOIN orders o ON o.order_id = opa.order_id
                WHERE opa.is_reversed = 0
                  AND COALESCE(o.order_status, '正常') = '取消'
                ORDER BY opa.award_id ASC
                FOR UPDATE
                """
            )
            rows = cursor.fetchall()

            for row in rows:
                member_id = int(row["member_id"])
                points = int(row["points_awarded"] or 0)
                if points <= 0:
                    cursor.execute(
                        """
                        UPDATE order_point_awards
                        SET is_reversed = 1,
                            reversed_at = CURRENT_TIMESTAMP,
                            reverse_reason = '訂單取消'
                        WHERE award_id = %s
                        """,
                        (row["award_id"],),
                    )
                    continue

                cursor.execute(
                    """
                    INSERT IGNORE INTO member_points (member_id, balance)
                    VALUES (%s, 0)
                    """,
                    (member_id,),
                )
                cursor.execute(
                    """
                    SELECT balance
                    FROM member_points
                    WHERE member_id = %s
                    FOR UPDATE
                    """,
                    (member_id,),
                )
                before = int((cursor.fetchone() or {}).get("balance") or 0)
                after = before - points

                cursor.execute(
                    """
                    UPDATE member_points
                    SET balance = %s
                    WHERE member_id = %s
                    """,
                    (after, member_id),
                )

                cursor.execute(
                    """
                    INSERT INTO member_point_logs
                    (
                        member_id,
                        change_amount,
                        balance_before,
                        balance_after,
                        reason,
                        admin_username,
                        source_type,
                        source_order_id,
                        source_batch_id
                    )
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """,
                    (
                        member_id,
                        -points,
                        before,
                        after,
                        f"訂單 #{row['order_id']} 已取消，自動扣回訂單點數",
                        "SYSTEM",
                        "order_cancel_reversal",
                        row["order_id"],
                        row["batch_id"],
                    ),
                )

                cursor.execute(
                    """
                    UPDATE order_point_awards
                    SET is_reversed = 1,
                        reversed_at = CURRENT_TIMESTAMP,
                        reverse_reason = '訂單取消'
                    WHERE award_id = %s
                    """,
                    (row["award_id"],),
                )

                reversed_count += 1
                reversed_points += points

        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return reversed_count, reversed_points


def _reward_points_date_range(start_date="", end_date=""):
    taipei_today = datetime.now(ZoneInfo("Asia/Taipei")).date()

    if not str(start_date or "").strip():
        start_value = taipei_today.replace(day=1)
    else:
        try:
            start_value = datetime.strptime(str(start_date).strip(), "%Y-%m-%d").date()
        except ValueError:
            raise HTTPException(status_code=422, detail="點數查詢起始日期格式錯誤")

    if not str(end_date or "").strip():
        end_value = taipei_today
    else:
        try:
            end_value = datetime.strptime(str(end_date).strip(), "%Y-%m-%d").date()
        except ValueError:
            raise HTTPException(status_code=422, detail="點數查詢結束日期格式錯誤")

    if start_value > end_value:
        start_value, end_value = end_value, start_value

    return start_value, end_value


def load_reward_order_candidates(start_date="", end_date=""):
    """載入日期區間訂單與既有送點狀態。

    orders 與 members 不直接用 customer_name 做 SQL JOIN。
    兩表可能來自不同時期、不同 collation；改在 Python 以姓名合併，
    避免 MySQL `Illegal mix of collations` 造成 /rewards 500。
    """
    ensure_rewards_tables()
    sync_members_from_orders_admin()

    start_value, end_value = _reward_points_date_range(start_date, end_date)

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    o.order_id,
                    o.order_time,
                    o.customer_name,
                    o.platform,
                    o.tracking_number,
                    o.amount_rmb,
                    o.is_arrived,
                    o.is_returned,
                    o.order_status,
                    COALESCE(SUM(
                        CASE
                            WHEN opa.is_reversed = 0 THEN opa.points_awarded
                            ELSE 0
                        END
                    ), 0) AS active_awarded_points
                FROM orders o
                LEFT JOIN order_point_awards opa
                    ON opa.order_id = o.order_id
                WHERE DATE(o.order_time) BETWEEN %s AND %s
                  AND COALESCE(o.order_status, '正常') <> '取消'
                GROUP BY
                    o.order_id,
                    o.order_time,
                    o.customer_name,
                    o.platform,
                    o.tracking_number,
                    o.amount_rmb,
                    o.is_arrived,
                    o.is_returned,
                    o.order_status
                ORDER BY o.order_time DESC, o.order_id DESC
                LIMIT 1000
                """,
                (start_value, end_value),
            )
            rows = cursor.fetchall()

            # members.customer_name 是 UNIQUE，直接整批讀取後在 Python 合併。
            cursor.execute(
                """
                SELECT member_id, customer_name, member_level
                FROM members
                """
            )
            member_rows = cursor.fetchall()

        member_map = {}
        for member in member_rows:
            name = str(member.get("customer_name") or "").strip()
            if name:
                member_map[name] = {
                    "member_id": member.get("member_id"),
                    "member_level": member.get("member_level") or "一般會員",
                }

        for row in rows:
            name = str(row.get("customer_name") or "").strip()
            member = member_map.get(name) or {}
            row["member_id"] = member.get("member_id")
            row["member_level"] = member.get("member_level") or "一般會員"

        return rows, start_value, end_value

    finally:
        conn.close()


def rewards_context(
    message="",
    error="",
    points_start_date="",
    points_end_date="",
):
    ensure_rewards_tables()
    sync_members_from_orders_admin()

    reversed_count = 0
    reversed_points = 0
    reconciliation_warning = ""

    try:
        reversed_count, reversed_points = reconcile_cancelled_order_points()
    except Exception as exc:
        # 自動對帳不應讓整個優惠券 / 點數頁無法開啟。
        reconciliation_warning = (
            "取消訂單點數自動對帳暫時未執行；"
            "其他優惠券與點數功能仍可使用。"
        )

    point_orders, point_start, point_end = load_reward_order_candidates(
        points_start_date,
        points_end_date,
    )

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT member_id, customer_name, member_level
                FROM members
                ORDER BY customer_name ASC
                LIMIT 3000
                """
            )
            members = cursor.fetchall()

            cursor.execute(
                """
                SELECT
                    normalized.member_level,
                    COUNT(*) AS member_count
                FROM (
                    SELECT
                        COALESCE(
                            NULLIF(TRIM(member_level), ''),
                            '一般會員'
                        ) AS member_level
                    FROM members
                ) AS normalized
                GROUP BY normalized.member_level
                ORDER BY
                    FIELD(
                        normalized.member_level,
                        '一般會員','VIP1','VIP2','VIP3'
                    ),
                    normalized.member_level
                """
            )
            member_levels = cursor.fetchall()

            cursor.execute(
                """
                SELECT
                    coupon_id,
                    coupon_name,
                    description,
                    effect_type,
                    effect_value,
                    is_active,
                    created_at,
                    updated_at
                FROM coupon_templates
                WHERE COALESCE(is_deleted, 0) = 0
                ORDER BY is_active DESC, coupon_id DESC
                LIMIT 300
                """
            )
            coupons = cursor.fetchall()

            cursor.execute(
                """
                SELECT
                    mc.member_coupon_id,
                    mc.status,
                    mc.issued_reason,
                    mc.issued_at,
                    mc.expires_at,
                    mc.used_at,
                    mc.used_order_id,
                    mc.service_fee_before,
                    mc.service_fee_after,
                    mc.redemption_action,
                    mc.redemption_value,
                    m.customer_name,
                    m.member_level,
                    ct.coupon_name,
                    ct.effect_type,
                    ct.effect_value
                FROM member_coupons mc
                LEFT JOIN members m ON m.member_id = mc.member_id
                LEFT JOIN coupon_templates ct ON ct.coupon_id = mc.coupon_id
                ORDER BY mc.issued_at DESC, mc.member_coupon_id DESC
                LIMIT 150
                """
            )
            issued_coupons = cursor.fetchall()

            cursor.execute(
                """
                SELECT
                    l.log_id,
                    l.change_amount,
                    l.balance_before,
                    l.balance_after,
                    l.reason,
                    l.source_type,
                    l.source_order_id,
                    l.source_batch_id,
                    l.created_at,
                    m.customer_name
                FROM member_point_logs l
                LEFT JOIN members m ON m.member_id = l.member_id
                ORDER BY l.created_at DESC, l.log_id DESC
                LIMIT 150
                """
            )
            point_logs = cursor.fetchall()

            cursor.execute(
                """
                SELECT
                    b.batch_id,
                    b.start_date,
                    b.end_date,
                    b.points_per_order,
                    b.reason,
                    b.allow_repeat,
                    b.selected_count,
                    b.awarded_count,
                    b.skipped_count,
                    b.created_at
                FROM point_award_batches b
                ORDER BY b.batch_id DESC
                LIMIT 50
                """
            )
            point_batches = cursor.fetchall()

            cursor.execute("SELECT COALESCE(SUM(balance),0) AS total_points FROM member_points")
            total_points = int((cursor.fetchone() or {}).get("total_points") or 0)

            cursor.execute(
                "SELECT COUNT(*) AS cnt FROM member_coupons WHERE status = 'unused'"
            )
            unused_coupons = int((cursor.fetchone() or {}).get("cnt") or 0)

            cursor.execute(
                """
                SELECT COUNT(*) AS cnt
                FROM coupon_templates
                WHERE is_active = 1 AND COALESCE(is_deleted, 0) = 0
                """
            )
            active_coupon_templates = int((cursor.fetchone() or {}).get("cnt") or 0)
    finally:
        conn.close()

    auto_reversal_message = reconciliation_warning
    if reversed_count:
        auto_reversal_message = (
            f"已自動處理 {reversed_count} 筆取消訂單，"
            f"共扣回 {reversed_points} 點。"
        )

    return {
        "members": members,
        "member_levels": member_levels,
        "coupon_templates": coupons,
        "issued_coupons": issued_coupons,
        "point_logs": point_logs,
        "point_batches": point_batches,
        "point_orders": point_orders,
        "points_start_date": point_start.isoformat(),
        "points_end_date": point_end.isoformat(),
        "total_points": total_points,
        "unused_coupons": unused_coupons,
        "active_coupon_templates": active_coupon_templates,
        "message": str(message or ""),
        "error": str(error or ""),
        "auto_reversal_message": auto_reversal_message,
    }


@app.get("/rewards")
def rewards_page(
    request: Request,
    message: str = "",
    error: str = "",
    points_start_date: str = "",
    points_end_date: str = "",
    admin: str = Depends(verify_admin),
):
    return templates.TemplateResponse(
        request=request,
        name="rewards.html",
        context=rewards_context(
            message,
            error,
            points_start_date,
            points_end_date,
        ),
    )


@app.post("/rewards/points/batch-award")
async def rewards_points_batch_award(
    request: Request,
    points_start_date: str = Form(""),
    points_end_date: str = Form(""),
    points_per_order: int = Form(1),
    reason: str = Form(""),
    allow_repeat: Optional[str] = Form(None),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_rewards_tables()
    sync_members_from_orders_admin()
    reconcile_cancelled_order_points()

    if points_per_order <= 0 or points_per_order > 100000:
        raise HTTPException(
            status_code=422,
            detail="每筆訂單點數必須大於 0，且不可超過 100000",
        )

    start_value, end_value = _reward_points_date_range(
        points_start_date,
        points_end_date,
    )
    reason_value = str(reason or "").strip()[:255]
    allow_repeat_value = allow_repeat is not None

    form = await request.form()
    raw_order_ids = form.getlist("order_ids")
    selected_ids = []
    seen = set()

    for raw in raw_order_ids:
        try:
            oid = int(str(raw).strip())
        except (TypeError, ValueError):
            continue
        if oid > 0 and oid not in seen:
            seen.add(oid)
            selected_ids.append(oid)

    if not selected_ids:
        return RedirectResponse(
            url=(
                "/rewards?"
                + "points_start_date="
                + quote(start_value.isoformat())
                + "&points_end_date="
                + quote(end_value.isoformat())
                + "&error="
                + quote("請至少勾選一筆訂單")
            ),
            status_code=303,
        )

    if len(selected_ids) > 1000:
        raise HTTPException(status_code=422, detail="單次最多處理 1000 筆訂單")

    placeholders = ",".join(["%s"] * len(selected_ids))

    conn = get_db()
    awarded_count = 0
    skipped_count = 0

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO point_award_batches
                (
                    start_date,
                    end_date,
                    points_per_order,
                    reason,
                    allow_repeat,
                    selected_count,
                    awarded_count,
                    skipped_count,
                    admin_username
                )
                VALUES (%s,%s,%s,%s,%s,%s,0,0,%s)
                """,
                (
                    start_value,
                    end_value,
                    int(points_per_order),
                    reason_value or None,
                    int(allow_repeat_value),
                    len(selected_ids),
                    admin,
                ),
            )
            batch_id = int(cursor.lastrowid)

            cursor.execute(
                f"""
                SELECT
                    o.order_id,
                    o.order_time,
                    o.customer_name,
                    o.order_status
                FROM orders o
                WHERE o.order_id IN ({placeholders})
                FOR UPDATE
                """,
                selected_ids,
            )
            order_rows = {int(row["order_id"]): row for row in cursor.fetchall()}

            cursor.execute(
                """
                SELECT member_id, customer_name
                FROM members
                """
            )
            member_name_map = {
                str(row.get("customer_name") or "").strip(): row.get("member_id")
                for row in cursor.fetchall()
                if str(row.get("customer_name") or "").strip()
            }

            for order_id in selected_ids:
                row = order_rows.get(order_id)

                if not row:
                    skipped_count += 1
                    continue

                order_date = row.get("order_time")
                if hasattr(order_date, "date"):
                    order_date = order_date.date()

                if (
                    not order_date
                    or order_date < start_value
                    or order_date > end_value
                    or str(row.get("order_status") or "正常") == "取消"
                ):
                    skipped_count += 1
                    continue

                customer_name = str(row.get("customer_name") or "").strip()
                member_id = member_name_map.get(customer_name)
                if not member_id:
                    skipped_count += 1
                    continue

                if not allow_repeat_value:
                    cursor.execute(
                        """
                        SELECT 1
                        FROM order_point_awards
                        WHERE order_id = %s
                          AND is_reversed = 0
                        LIMIT 1
                        """,
                        (order_id,),
                    )
                    if cursor.fetchone():
                        skipped_count += 1
                        continue

                member_id = int(member_id)

                cursor.execute(
                    """
                    INSERT IGNORE INTO member_points (member_id, balance)
                    VALUES (%s, 0)
                    """,
                    (member_id,),
                )
                cursor.execute(
                    """
                    SELECT balance
                    FROM member_points
                    WHERE member_id = %s
                    FOR UPDATE
                    """,
                    (member_id,),
                )
                before = int((cursor.fetchone() or {}).get("balance") or 0)
                after = before + int(points_per_order)

                cursor.execute(
                    """
                    UPDATE member_points
                    SET balance = %s
                    WHERE member_id = %s
                    """,
                    (after, member_id),
                )

                cursor.execute(
                    """
                    INSERT INTO order_point_awards
                    (
                        batch_id,
                        order_id,
                        member_id,
                        points_awarded,
                        is_reversed
                    )
                    VALUES (%s,%s,%s,%s,0)
                    """,
                    (
                        batch_id,
                        order_id,
                        member_id,
                        int(points_per_order),
                    ),
                )

                cursor.execute(
                    """
                    INSERT INTO member_point_logs
                    (
                        member_id,
                        change_amount,
                        balance_before,
                        balance_after,
                        reason,
                        admin_username,
                        source_type,
                        source_order_id,
                        source_batch_id
                    )
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """,
                    (
                        member_id,
                        int(points_per_order),
                        before,
                        after,
                        reason_value
                        or f"訂單 #{order_id} 批次送點",
                        admin,
                        "order_award",
                        order_id,
                        batch_id,
                    ),
                )

                awarded_count += 1

            cursor.execute(
                """
                UPDATE point_award_batches
                SET awarded_count = %s,
                    skipped_count = %s
                WHERE batch_id = %s
                """,
                (awarded_count, skipped_count, batch_id),
            )

        conn.commit()

    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    msg = (
        f"批次送點完成：成功 {awarded_count} 筆，"
        f"略過 {skipped_count} 筆；每筆 +{points_per_order} 點"
    )

    return RedirectResponse(
        url=(
            "/rewards?"
            + "points_start_date="
            + quote(start_value.isoformat())
            + "&points_end_date="
            + quote(end_value.isoformat())
            + "&message="
            + quote(msg)
        ),
        status_code=303,
    )


@app.post("/rewards/points/adjust")
def rewards_points_adjust(
    request: Request,
    member_id: int = Form(...),
    change_amount: int = Form(...),
    reason: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_rewards_tables()

    reason_value = str(reason or "").strip()[:255]
    if change_amount == 0:
        return RedirectResponse(
            url="/rewards?error=" + quote("點數異動不可為 0"),
            status_code=303,
        )
    if abs(int(change_amount)) > 1000000:
        raise HTTPException(status_code=422, detail="單次點數異動過大")

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                "SELECT member_id FROM members WHERE member_id = %s LIMIT 1",
                (member_id,),
            )
            if not cursor.fetchone():
                raise HTTPException(status_code=404, detail="找不到會員")

            cursor.execute(
                """
                INSERT IGNORE INTO member_points (member_id, balance)
                VALUES (%s, 0)
                """,
                (member_id,),
            )
            cursor.execute(
                "SELECT balance FROM member_points WHERE member_id = %s FOR UPDATE",
                (member_id,),
            )
            before = int((cursor.fetchone() or {}).get("balance") or 0)
            after = before + int(change_amount)
            if after < 0:
                raise HTTPException(status_code=422, detail="扣除後點數不可小於 0")

            cursor.execute(
                "UPDATE member_points SET balance = %s WHERE member_id = %s",
                (after, member_id),
            )
            cursor.execute(
                """
                INSERT INTO member_point_logs
                    (member_id, change_amount, balance_before, balance_after, reason, admin_username)
                VALUES (%s,%s,%s,%s,%s,%s)
                """,
                (member_id, int(change_amount), before, after, reason_value or None, admin),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return RedirectResponse(
        url="/rewards?message=" + quote("點數已更新"),
        status_code=303,
    )


@app.post("/rewards/coupons/templates/create")
def rewards_coupon_template_create(
    request: Request,
    coupon_name: str = Form(""),
    description: str = Form(""),
    effect_type: str = Form("manual"),
    effect_value: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_rewards_tables()

    name = str(coupon_name or "").strip()
    desc = str(description or "").strip()
    effect_type = str(effect_type or "manual").strip()

    if not name or len(name) > 120:
        raise HTTPException(status_code=422, detail="優惠券名稱不可空白，且最多 120 字")
    if len(desc) > 65535:
        raise HTTPException(status_code=422, detail="優惠券說明過長")
    if effect_type not in REWARD_EFFECT_TYPES:
        raise HTTPException(status_code=422, detail="優惠券核銷規則不正確")

    effect_value_db = None
    if effect_type == "service_fee_discount":
        try:
            effect_value_db = Decimal(str(effect_value or "0")).quantize(Decimal("0.01"))
        except InvalidOperation:
            raise HTTPException(status_code=422, detail="手續費折抵金額格式不正確")
        if effect_value_db <= 0:
            raise HTTPException(status_code=422, detail="手續費折抵金額必須大於 0")

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO coupon_templates
                    (
                        coupon_name, description, effect_type, effect_value,
                        is_active, is_deleted, created_by
                    )
                VALUES (%s,%s,%s,%s,1,0,%s)
                """,
                (name, desc or None, effect_type, effect_value_db, admin),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return RedirectResponse(
        url="/rewards?message=" + quote("優惠券方案已建立"),
        status_code=303,
    )


@app.post("/rewards/coupons/templates/{coupon_id}/toggle")
def rewards_coupon_template_toggle(
    request: Request,
    coupon_id: int,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_rewards_tables()

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                UPDATE coupon_templates
                SET is_active = CASE WHEN is_active = 1 THEN 0 ELSE 1 END
                WHERE coupon_id = %s AND COALESCE(is_deleted, 0) = 0
                """,
                (coupon_id,),
            )
            if cursor.rowcount != 1:
                raise HTTPException(status_code=404, detail="找不到優惠券方案")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return RedirectResponse(url="/rewards", status_code=303)


@app.post("/rewards/coupons/templates/{coupon_id}/delete")
def rewards_coupon_template_delete(
    request: Request,
    coupon_id: int,
    admin: str = Depends(verify_admin),
):
    """方案採軟刪除，歷史已發放優惠券仍保留名稱與核銷能力。"""
    _check_same_origin(request)
    ensure_rewards_tables()

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                UPDATE coupon_templates
                SET is_deleted = 1, is_active = 0
                WHERE coupon_id = %s AND COALESCE(is_deleted, 0) = 0
                """,
                (coupon_id,),
            )
            if cursor.rowcount != 1:
                raise HTTPException(status_code=404, detail="找不到優惠券方案")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return RedirectResponse(
        url="/rewards?message=" + quote("優惠券方案已刪除；既有發放紀錄仍保留"),
        status_code=303,
    )


@app.post("/rewards/coupons/issue")
def rewards_coupon_issue(
    request: Request,
    target_type: str = Form("member"),
    member_id: str = Form(""),
    member_level: str = Form(""),
    coupon_id: int = Form(...),
    expires_at: str = Form(""),
    issued_reason: str = Form(""),
    skip_existing: Optional[str] = Form(None),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_rewards_tables()

    target_type = str(target_type or "member").strip()
    if target_type not in ("member", "level"):
        raise HTTPException(status_code=422, detail="發放對象不正確")

    expiry_value = None
    if str(expires_at or "").strip():
        try:
            expiry_value = datetime.strptime(expires_at, "%Y-%m-%d").date()
        except ValueError:
            raise HTTPException(status_code=422, detail="優惠券到期日格式錯誤")

    reason = str(issued_reason or "").strip()[:255]
    skip_dup = skip_existing is not None

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT coupon_id
                FROM coupon_templates
                WHERE coupon_id = %s
                  AND is_active = 1
                  AND COALESCE(is_deleted, 0) = 0
                LIMIT 1
                """,
                (coupon_id,),
            )
            if not cursor.fetchone():
                raise HTTPException(status_code=404, detail="找不到可發放的優惠券")

            if target_type == "member":
                try:
                    member_id_value = int(str(member_id or "").strip())
                except ValueError:
                    raise HTTPException(status_code=422, detail="請選擇會員")

                cursor.execute(
                    "SELECT member_id FROM members WHERE member_id = %s LIMIT 1",
                    (member_id_value,),
                )
                if not cursor.fetchone():
                    raise HTTPException(status_code=404, detail="找不到會員")

                if skip_dup:
                    cursor.execute(
                        """
                        SELECT 1
                        FROM member_coupons
                        WHERE member_id = %s
                          AND coupon_id = %s
                          AND status = 'unused'
                        LIMIT 1
                        """,
                        (member_id_value, coupon_id),
                    )
                    if cursor.fetchone():
                        return RedirectResponse(
                            url="/rewards?error=" + quote("該會員已有同方案的未使用優惠券，未重複發放"),
                            status_code=303,
                        )

                cursor.execute(
                    """
                    INSERT INTO member_coupons
                        (coupon_id, member_id, status, issued_reason, issued_by, expires_at)
                    VALUES (%s,%s,'unused',%s,%s,%s)
                    """,
                    (coupon_id, member_id_value, reason or None, admin, expiry_value),
                )
                issued_count = 1
                skipped_count = 0

            else:
                level = str(member_level or "").strip()
                if not level:
                    raise HTTPException(status_code=422, detail="請選擇會員等級")

                cursor.execute(
                    """
                    SELECT COUNT(*) AS cnt
                    FROM members
                    WHERE COALESCE(NULLIF(TRIM(member_level), ''), '一般會員') = %s
                    """,
                    (level,),
                )
                target_count = int((cursor.fetchone() or {}).get("cnt") or 0)
                if target_count <= 0:
                    return RedirectResponse(
                        url="/rewards?error=" + quote("此會員等級目前沒有會員"),
                        status_code=303,
                    )

                duplicate_clause = ""
                duplicate_params = []
                if skip_dup:
                    duplicate_clause = """
                    AND NOT EXISTS (
                        SELECT 1
                        FROM member_coupons existing
                        WHERE existing.member_id = m.member_id
                          AND existing.coupon_id = %s
                          AND existing.status = 'unused'
                    )
                    """
                    duplicate_params.append(coupon_id)

                sql = f"""
                    INSERT INTO member_coupons
                        (coupon_id, member_id, status, issued_reason, issued_by, expires_at)
                    SELECT
                        %s,
                        m.member_id,
                        'unused',
                        %s,
                        %s,
                        %s
                    FROM members m
                    WHERE COALESCE(NULLIF(TRIM(m.member_level), ''), '一般會員') = %s
                    {duplicate_clause}
                """
                params = [
                    coupon_id,
                    reason or None,
                    admin,
                    expiry_value,
                    level,
                    *duplicate_params,
                ]
                cursor.execute(sql, params)
                issued_count = int(cursor.rowcount or 0)
                skipped_count = max(0, target_count - issued_count)

        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    if target_type == "level":
        msg = f"已依會員等級批次發放 {issued_count} 張"
        if skipped_count:
            msg += f"，略過 {skipped_count} 位已有未使用同方案優惠券的會員"
    else:
        msg = "優惠券已發放"

    return RedirectResponse(
        url="/rewards?message=" + quote(msg),
        status_code=303,
    )


def _reward_coupon_for_redeem(cursor, member_coupon_id, lock=False):
    lock_sql = " FOR UPDATE" if lock else ""
    cursor.execute(
        f"""
        SELECT
            mc.member_coupon_id,
            mc.coupon_id,
            mc.member_id,
            mc.status,
            mc.expires_at,
            mc.used_at,
            mc.used_order_id,
            mc.service_fee_before,
            mc.service_fee_after,
            m.customer_name,
            m.member_level,
            ct.coupon_name,
            ct.description,
            ct.effect_type,
            ct.effect_value
        FROM member_coupons mc
        LEFT JOIN members m ON m.member_id = mc.member_id
        LEFT JOIN coupon_templates ct ON ct.coupon_id = mc.coupon_id
        WHERE mc.member_coupon_id = %s
        LIMIT 1
        {lock_sql}
        """,
        (member_coupon_id,),
    )
    return cursor.fetchone()


@app.get("/rewards/coupons/{member_coupon_id}/redeem")
def rewards_coupon_redeem_page(
    request: Request,
    member_coupon_id: int,
    admin: str = Depends(verify_admin),
):
    ensure_rewards_tables()

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            coupon = _reward_coupon_for_redeem(cursor, member_coupon_id)
            if not coupon:
                raise HTTPException(status_code=404, detail="找不到會員優惠券")
            if coupon.get("status") != "unused":
                return RedirectResponse(
                    url="/rewards?error=" + quote("只有未使用優惠券可以核銷"),
                    status_code=303,
                )

            cursor.execute(
                """
                SELECT
                    order_id,
                    order_time,
                    platform,
                    tracking_number,
                    amount_rmb,
                    service_fee,
                    is_arrived,
                    is_returned,
                    order_status
                FROM orders
                WHERE customer_name = %s
                  AND COALESCE(order_status, '正常') <> '取消'
                ORDER BY order_id DESC
                LIMIT 200
                """,
                (coupon.get("customer_name") or "",),
            )
            orders = cursor.fetchall()
    finally:
        conn.close()

    return templates.TemplateResponse(
        request=request,
        name="reward_redeem.html",
        context={
            "coupon": coupon,
            "orders": orders,
        },
    )


@app.post("/rewards/coupons/{member_coupon_id}/redeem")
def rewards_coupon_redeem(
    request: Request,
    member_coupon_id: int,
    order_id: int = Form(...),
    redemption_action: str = Form(""),
    redemption_value: str = Form(""),
    redemption_note: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_rewards_tables()
    ensure_audit_storage()

    note = str(redemption_note or "").strip()[:255]
    today_tw = datetime.now(ZoneInfo("Asia/Taipei")).date()

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            coupon = _reward_coupon_for_redeem(cursor, member_coupon_id, lock=True)
            if not coupon:
                raise HTTPException(status_code=404, detail="找不到會員優惠券")
            if coupon.get("status") != "unused":
                raise HTTPException(status_code=409, detail="此優惠券已不是未使用狀態")

            expires_at = coupon.get("expires_at")
            if expires_at and expires_at < today_tw:
                raise HTTPException(status_code=409, detail="此優惠券已過期")

            customer_name = str(coupon.get("customer_name") or "")
            cursor.execute(
                """
                SELECT *
                FROM orders
                WHERE order_id = %s
                  AND customer_name = %s
                  AND COALESCE(order_status, '正常') <> '取消'
                FOR UPDATE
                """,
                (order_id, customer_name),
            )
            before_order = cursor.fetchone()
            if not before_order:
                raise HTTPException(status_code=404, detail="找不到該會員的指定訂單")

            old_fee = Decimal(str(before_order.get("service_fee") or 0)).quantize(Decimal("0.01"))
            effect_type = str(coupon.get("effect_type") or "manual")
            effect_value = coupon.get("effect_value")

            action = effect_type
            applied_value = None

            if effect_type == "service_fee_free":
                new_fee = Decimal("0.00")
                applied_value = old_fee

            elif effect_type == "service_fee_discount":
                discount = Decimal(str(effect_value or 0)).quantize(Decimal("0.01"))
                if discount <= 0:
                    raise HTTPException(status_code=422, detail="此優惠券的手續費折抵金額未設定")
                new_fee = max(Decimal("0.00"), old_fee - discount)
                applied_value = discount

            else:
                action = str(redemption_action or "").strip()
                if action == "service_fee_free":
                    new_fee = Decimal("0.00")
                    applied_value = old_fee
                elif action == "service_fee_discount":
                    try:
                        discount = Decimal(str(redemption_value or "0")).quantize(Decimal("0.01"))
                    except InvalidOperation:
                        raise HTTPException(status_code=422, detail="手續費折抵金額格式不正確")
                    if discount <= 0:
                        raise HTTPException(status_code=422, detail="手續費折抵金額必須大於 0")
                    new_fee = max(Decimal("0.00"), old_fee - discount)
                    applied_value = discount
                elif action == "record_only":
                    new_fee = old_fee
                    applied_value = None
                else:
                    raise HTTPException(status_code=422, detail="請選擇優惠券核銷方式")

            # service_fee 是利潤報表的手續費收入來源。
            # 同步 final_service_fee，保留 original_service_fee 作為原始值。
            cursor.execute(
                """
                UPDATE orders
                SET service_fee = %s,
                    final_service_fee = %s
                WHERE order_id = %s
                """,
                (new_fee, new_fee, order_id),
            )

            after_order = fetch_locked_order(cursor, order_id)

            cursor.execute(
                """
                UPDATE member_coupons
                SET status = 'used',
                    used_at = CURRENT_TIMESTAMP,
                    used_order_id = %s,
                    service_fee_before = %s,
                    service_fee_after = %s,
                    redemption_action = %s,
                    redemption_value = %s,
                    redemption_note = %s,
                    redeemed_by = %s
                WHERE member_coupon_id = %s
                """,
                (
                    order_id,
                    old_fee,
                    new_fee,
                    action,
                    applied_value,
                    note or None,
                    admin,
                    member_coupon_id,
                ),
            )

            write_audit_log(
                cursor,
                order_id,
                "UPDATE",
                admin,
                before_order,
                after_order,
            )

        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    msg = (
        f"優惠券核銷完成：訂單 #{order_id} 手續費 "
        f"NT$ {old_fee:.2f} → NT$ {new_fee:.2f}"
    )
    return RedirectResponse(
        url="/rewards?message=" + quote(msg),
        status_code=303,
    )


@app.post("/rewards/coupons/{member_coupon_id}/status")
def rewards_coupon_status(
    request: Request,
    member_coupon_id: int,
    status: str = Form("unused"),
    admin: str = Depends(verify_admin),
):
    """只有未使用 / 已取消可互轉；「已使用」必須走核銷流程。"""
    _check_same_origin(request)
    ensure_rewards_tables()

    if status == "used":
        return RedirectResponse(
            url=f"/rewards/coupons/{member_coupon_id}/redeem",
            status_code=303,
        )
    if status not in ("unused", "cancelled"):
        raise HTTPException(status_code=422, detail="優惠券狀態不正確")

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT status
                FROM member_coupons
                WHERE member_coupon_id = %s
                FOR UPDATE
                """,
                (member_coupon_id,),
            )
            row = cursor.fetchone()
            if not row:
                raise HTTPException(status_code=404, detail="找不到會員優惠券")
            if row.get("status") == "used":
                return RedirectResponse(
                    url="/rewards?error=" + quote("已核銷優惠券不可直接改回其他狀態"),
                    status_code=303,
                )

            cursor.execute(
                """
                UPDATE member_coupons
                SET status = %s,
                    used_at = NULL
                WHERE member_coupon_id = %s
                """,
                (status, member_coupon_id),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return RedirectResponse(url="/rewards", status_code=303)


# =========================================================
# 利潤報表 / 每月匯率設定 / 匯出
# =========================================================


def _profit_decimal(value, default="0"):
    try:
        return Decimal(str(value if value not in (None, "") else default))
    except (InvalidOperation, ValueError, TypeError):
        return Decimal(default)


def _profit_parse_date(value: str, fallback):
    try:
        return datetime.strptime(str(value or ""), "%Y-%m-%d").date()
    except ValueError:
        return fallback


def _profit_valid_month(value: str, fallback=None):
    value = str(value or "").strip()
    try:
        return datetime.strptime(value, "%Y-%m").strftime("%Y-%m")
    except ValueError:
        return fallback


def ensure_profit_monthly_rates_table():
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS profit_monthly_rates (
                    rate_month CHAR(7) NOT NULL PRIMARY KEY,
                    rmb_rate DECIMAL(10,4) NOT NULL,
                    payment_sell_rate DECIMAL(10,4) NOT NULL,
                    purchase_sell_rate DECIMAL(10,4) NOT NULL,
                    updated_by VARCHAR(100) NULL,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                        ON UPDATE CURRENT_TIMESTAMP
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def _profit_rate_history(limit=36):
    ensure_profit_monthly_rates_table()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT rate_month, rmb_rate, payment_sell_rate,
                       purchase_sell_rate, updated_by, updated_at
                FROM profit_monthly_rates
                ORDER BY rate_month DESC
                LIMIT %s
                """,
                (int(limit),),
            )
            return cursor.fetchall()
    finally:
        conn.close()


def _profit_rates_for_months(months):
    months = [m for m in dict.fromkeys(months) if _profit_valid_month(m)]
    if not months:
        return {}
    ensure_profit_monthly_rates_table()
    placeholders = ",".join(["%s"] * len(months))
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT rate_month, rmb_rate, payment_sell_rate, purchase_sell_rate,
                       updated_by, updated_at
                FROM profit_monthly_rates
                WHERE rate_month IN ({placeholders})
                """,
                months,
            )
            rows = cursor.fetchall()
    finally:
        conn.close()
    return {str(row["rate_month"]): row for row in rows}


def _profit_months_between(start_date, end_date):
    result = []
    cursor = start_date.replace(day=1)
    end_month = end_date.replace(day=1)
    while cursor <= end_month:
        result.append(cursor.strftime("%Y-%m"))
        if cursor.month == 12:
            cursor = cursor.replace(year=cursor.year + 1, month=1)
        else:
            cursor = cursor.replace(month=cursor.month + 1)
    return result


def _profit_date_bounds():
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT MIN(order_time) AS min_date, MAX(order_time) AS max_date
                FROM orders
                WHERE order_time IS NOT NULL
                  AND COALESCE(order_status, '正常') <> '取消'
                """
            )
            row = cursor.fetchone() or {}
    finally:
        conn.close()
    return row.get("min_date"), row.get("max_date")


def _profit_rows(start_date, end_date, rates_by_month):
    ensure_order_cost_columns()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT
                    order_id, order_time, customer_name, platform, tracking_number,
                    amount_rmb, purchase_payment_method, card_cost_twd,
                    service_fee, extra_discount, weight_kg, is_arrived, is_returned,
                    is_early_returned, remarks, order_status
                FROM orders
                WHERE order_time >= %s AND order_time <= %s
                  AND COALESCE(order_status, '正常') <> '取消'
                ORDER BY order_time DESC, order_id DESC
                """,
                (start_date, end_date),
            )
            rows = cursor.fetchall()
    finally:
        conn.close()

    result = []
    for row in rows:
        amount = _profit_decimal(row.get("amount_rmb"))
        fee = _profit_decimal(row.get("service_fee")).quantize(Decimal("0.01"))
        activity_discount = _profit_decimal(
            row.get("extra_discount")
        ).quantize(Decimal("0.01"))
        weight = _profit_decimal(row.get("weight_kg"))
        order_time = row.get("order_time")
        month_key = order_time.strftime("%Y-%m") if order_time else ""
        rate_row = rates_by_month.get(month_key)
        is_payment = is_payment_order(row.get("platform"), row.get("customer_name"))

        payment_method = normalize_purchase_payment_method(
            row.get("purchase_payment_method")
        )
        card_cost_raw = row.get("card_cost_twd")
        card_cost = None
        if card_cost_raw not in (None, ""):
            card_cost = _profit_decimal(card_cost_raw).quantize(Decimal("0.01"))

        rmb_rate = None
        sell_rate = None
        cost_twd = None
        cost_rate = None
        rate_profit = None
        total_profit = None
        rate_missing = rate_row is None
        card_cost_missing = payment_method == "card" and (
            card_cost is None or (amount > 0 and card_cost <= 0)
        )

        if rate_row:
            rmb_rate = _profit_decimal(rate_row.get("rmb_rate"))
            sell_rate = _profit_decimal(
                rate_row.get("payment_sell_rate") if is_payment
                else rate_row.get("purchase_sell_rate")
            )

            if payment_method == "card":
                if not card_cost_missing:
                    cost_twd = card_cost
                    if amount > 0:
                        cost_rate = (card_cost / amount).quantize(Decimal("0.0001"))
            else:
                cost_twd = (amount * rmb_rate).quantize(Decimal("0.01"))
                cost_rate = rmb_rate

            if cost_twd is not None:
                sell_twd = (amount * sell_rate).quantize(Decimal("0.01"))
                rate_profit = (sell_twd - cost_twd).quantize(Decimal("0.01"))
                total_profit = (
                    rate_profit + fee - activity_discount
                ).quantize(Decimal("0.01"))

        item = dict(row)
        item.update({
            "rate_month": month_key,
            "rate_missing": rate_missing,
            "card_cost_missing": card_cost_missing,
            "profit_missing": rate_missing or card_cost_missing,
            "order_type": "代付" if is_payment else "代購",
            "payment_method": payment_method,
            "payment_method_label": "刷卡" if payment_method == "card" else "支付寶",
            "amount_rmb_num": amount,
            "card_cost_twd_num": card_cost,
            "cost_twd_num": cost_twd,
            "service_fee_num": fee,
            "activity_discount_num": activity_discount,
            "weight_num": weight,
            "rmb_rate_num": rmb_rate,
            "cost_rate_num": cost_rate,
            "sell_rate_num": sell_rate,
            "rate_profit_num": rate_profit,
            "total_profit_num": total_profit,
        })
        result.append(item)
    return result


def _profit_context(start_date="", end_date="", rate_month="", message="", error=""):
    taiwan_today = datetime.now(ZoneInfo("Asia/Taipei")).date()
    min_date, max_date = _profit_date_bounds()
    min_date = min_date or taiwan_today
    max_date = max_date or taiwan_today
    month_start = taiwan_today.replace(day=1)
    default_start = max(month_start, min_date)
    default_end = min(taiwan_today, max_date)
    if default_start > default_end:
        default_start = min_date
        default_end = max_date

    start = _profit_parse_date(start_date, default_start)
    end = _profit_parse_date(end_date, default_end)
    if start > end:
        start, end = end, start

    needed_months = _profit_months_between(start, end)
    rates_by_month = _profit_rates_for_months(needed_months)
    rows = _profit_rows(start, end, rates_by_month)
    months_with_orders = sorted({r["rate_month"] for r in rows if r.get("rate_month")})
    missing_months = [m for m in months_with_orders if m not in rates_by_month]
    missing_card_cost_orders = [
        int(r["order_id"]) for r in rows if r.get("card_cost_missing")
    ]
    can_calculate = not missing_months and not missing_card_cost_orders

    completed_rows = [r for r in rows if not r["profit_missing"]]
    payment_rows_complete = [r for r in completed_rows if r["order_type"] == "代付"]
    purchase_rows_complete = [r for r in completed_rows if r["order_type"] == "代購"]

    rate_profit = sum((r["rate_profit_num"] for r in completed_rows), Decimal("0"))
    service_fee = sum((r["service_fee_num"] for r in rows), Decimal("0"))
    activity_discount = sum(
        (r["activity_discount_num"] for r in rows),
        Decimal("0"),
    )
    total_profit = sum((r["total_profit_num"] for r in completed_rows), Decimal("0"))
    payment_profit = sum((r["total_profit_num"] for r in payment_rows_complete), Decimal("0"))
    purchase_profit = sum((r["total_profit_num"] for r in purchase_rows_complete), Decimal("0"))

    history = _profit_rate_history()
    history_map = {str(r["rate_month"]): r for r in history}
    chosen_month = _profit_valid_month(rate_month, taiwan_today.strftime("%Y-%m"))
    chosen_rate = history_map.get(chosen_month)

    return {
        "rows": rows[:500],
        "all_rows": rows,
        "total_count": len(rows),
        "has_more": len(rows) > 500,
        "start_date": start.isoformat(),
        "end_date": end.isoformat(),
        "min_date": min_date.isoformat(),
        "max_date": max_date.isoformat(),
        "rate_profit": float(rate_profit),
        "service_fee": float(service_fee),
        "activity_discount": float(activity_discount),
        "total_profit": float(total_profit),
        "payment_count": len([r for r in rows if r["order_type"] == "代付"]),
        "purchase_count": len([r for r in rows if r["order_type"] == "代購"]),
        "payment_profit": float(payment_profit),
        "purchase_profit": float(purchase_profit),
        "can_calculate": can_calculate,
        "missing_months": missing_months,
        "missing_card_cost_orders": missing_card_cost_orders,
        "used_months": months_with_orders,
        "rate_history": history,
        "rate_month": chosen_month,
        "selected_rate": chosen_rate,
        "message": str(message or ""),
        "error": str(error or ""),
    }


@app.get("/profit")
def profit_page(
    request: Request,
    start_date: str = "",
    end_date: str = "",
    rate_month: str = "",
    message: str = "",
    error: str = "",
    admin: str = Depends(verify_admin),
):
    context = _profit_context(start_date, end_date, rate_month, message, error)
    return templates.TemplateResponse(request=request, name="profit.html", context=context)


@app.post("/profit/rates/save")
def profit_rate_save(
    request: Request,
    rate_month: str = Form(""),
    rmb_rate: str = Form(""),
    payment_sell_rate: str = Form(""),
    purchase_sell_rate: str = Form(""),
    start_date: str = Form(""),
    end_date: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    month_key = _profit_valid_month(rate_month)
    if not month_key:
        raise HTTPException(status_code=422, detail="月份格式不正確")

    values = {
        "人民幣匯率": _profit_decimal(rmb_rate, "-1"),
        "代付定價匯率": _profit_decimal(payment_sell_rate, "-1"),
        "代購定價匯率": _profit_decimal(purchase_sell_rate, "-1"),
    }
    if any(v <= 0 for v in values.values()):
        raise HTTPException(status_code=422, detail="三個匯率都必須大於 0")
    if any(v > Decimal("20") for v in values.values()):
        raise HTTPException(status_code=422, detail="匯率數值看起來不合理，請確認後再儲存")

    ensure_profit_monthly_rates_table()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO profit_monthly_rates
                    (rate_month, rmb_rate, payment_sell_rate, purchase_sell_rate, updated_by)
                VALUES (%s, %s, %s, %s, %s)
                ON DUPLICATE KEY UPDATE
                    rmb_rate = VALUES(rmb_rate),
                    payment_sell_rate = VALUES(payment_sell_rate),
                    purchase_sell_rate = VALUES(purchase_sell_rate),
                    updated_by = VALUES(updated_by),
                    updated_at = CURRENT_TIMESTAMP
                """,
                (
                    month_key,
                    values["人民幣匯率"],
                    values["代付定價匯率"],
                    values["代購定價匯率"],
                    admin,
                ),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    qs = (
        f"rate_month={quote(month_key)}"
        f"&start_date={quote(str(start_date or ''))}"
        f"&end_date={quote(str(end_date or ''))}"
        f"&message={quote(month_key + ' 匯率設定已儲存。')}"
    )
    return RedirectResponse(url=f"/profit?{qs}", status_code=303)


@app.post("/profit/export")
def profit_export(
    request: Request,
    start_date: str = Form(""),
    end_date: str = Form(""),
    rate_month: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    context = _profit_context(start_date, end_date, rate_month)
    errors = []
    if context["missing_months"]:
        errors.append("請先設定以下月份的匯率：" + "、".join(context["missing_months"]))
    if context.get("missing_card_cost_orders"):
        errors.append(
            "以下刷卡訂單尚未填入刷卡金額："
            + "、".join(f"#{x}" for x in context["missing_card_cost_orders"])
        )
    if errors:
        context["error"] = "；".join(errors)
        return templates.TemplateResponse(request=request, name="profit.html", context=context, status_code=422)

    rows = context["all_rows"]
    rate_records = _profit_rates_for_months(context["used_months"])
    data = make_profit_xlsx(
        rows,
        context["start_date"],
        context["end_date"],
        rate_records,
    )
    filename = f"代購利潤報表_{context['start_date'].replace('-', '')}_{context['end_date'].replace('-', '')}.xlsx"
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
    )


# =========================================================
# 前台設定 / 公告管理
# =========================================================

FRONTEND_DELIVERY_TYPES = {
    "home_delivery": "宅配",
    "shop_delivery": "賣貨便",
}


def ensure_frontend_config_tables_admin():
    """建立 / 補齊前台設定與船班資料表。"""
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS site_settings (
                    setting_key VARCHAR(100) PRIMARY KEY,
                    setting_value TEXT NULL,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                        ON UPDATE CURRENT_TIMESTAMP
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS shipping_batches (
                    batch_id INT AUTO_INCREMENT PRIMARY KEY,
                    batch_text VARCHAR(255) NOT NULL,
                    ship_date DATE NULL,
                    delivery_type VARCHAR(30) NOT NULL DEFAULT 'home_delivery',
                    sort_order INT NOT NULL DEFAULT 0,
                    is_active TINYINT(1) NOT NULL DEFAULT 1,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                        ON UPDATE CURRENT_TIMESTAMP,
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS frontend_contents (
                    content_id INT AUTO_INCREMENT PRIMARY KEY,
                    content_type VARCHAR(20) NOT NULL,
                    title VARCHAR(255) NOT NULL,
                    description TEXT NULL,
                    tag_label VARCHAR(50) NULL,
                    sort_order INT NOT NULL DEFAULT 0,
                    is_active TINYINT(1) NOT NULL DEFAULT 1,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                        ON UPDATE CURRENT_TIMESTAMP,
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    INDEX idx_frontend_contents_type_active_sort
                        (content_type, is_active, sort_order, content_id)
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )

            cursor.execute("SHOW COLUMNS FROM shipping_batches")
            existing = {row["Field"] for row in cursor.fetchall()}
            additions = {
                "ship_date": "DATE NULL",
                "delivery_type": "VARCHAR(30) NOT NULL DEFAULT 'home_delivery'",
                "sort_order": "INT NOT NULL DEFAULT 0",
                "is_active": "TINYINT(1) NOT NULL DEFAULT 1",
                "updated_at": "TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP",
                "created_at": "TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP",
            }
            for name, ddl in additions.items():
                if name not in existing:
                    cursor.execute(f"ALTER TABLE shipping_batches ADD COLUMN {name} {ddl}")

            cursor.execute(
                """
                INSERT IGNORE INTO site_settings (setting_key, setting_value)
                VALUES ('current_exchange_rate', '4.78')
                """
            )
            cursor.execute(
                """
                SELECT setting_value
                FROM site_settings
                WHERE setting_key = 'current_exchange_rate'
                LIMIT 1
                """
            )
            _purchase_rate_row = cursor.fetchone() or {}
            _purchase_rate_default = str(
                _purchase_rate_row.get("setting_value") or "4.78"
            )
            cursor.execute(
                """
                INSERT IGNORE INTO site_settings (setting_key, setting_value)
                VALUES ('payment_exchange_rate', %s)
                """,
                (_purchase_rate_default,),
            )
            cursor.execute(
                """
                INSERT IGNORE INTO site_settings (setting_key, setting_value)
                VALUES ('purchase_shipping_rate', '70'), ('forwarding_shipping_rate', '90')
                """
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()



def cleanup_expired_shipping_batches():
    """
    自動刪除已過日期的船班。
    - ship_date < CURDATE()：刪除
    - 今天的船班保留
    - ship_date IS NULL 的舊資料不刪除，避免誤刪
    """
    ensure_frontend_config_tables_admin()
    conn = get_db()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                DELETE FROM shipping_batches
                WHERE ship_date IS NOT NULL
                  AND ship_date < CURDATE()
                """
            )
            deleted = int(cursor.rowcount or 0)

        conn.commit()
        return deleted

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()


def frontend_settings_context(message="", error=""):
    ensure_frontend_config_tables_admin()
    cleanup_expired_shipping_batches()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT setting_key, setting_value, updated_at
                FROM site_settings
                WHERE setting_key IN (
                    'orders_last_update_time',
                    'current_exchange_rate',
                    'payment_exchange_rate',
                    'purchase_shipping_rate',
                    'forwarding_shipping_rate'
                )
                """
            )
            setting_rows = cursor.fetchall()
            settings = {row["setting_key"]: row for row in setting_rows}

            cursor.execute(
                """
                SELECT batch_id, batch_text, ship_date, delivery_type,
                       sort_order, is_active, updated_at, created_at
                FROM shipping_batches
                ORDER BY delivery_type ASC,
                         is_active DESC,
                         sort_order ASC,
                         batch_id DESC
                """
            )
            batches = cursor.fetchall()

            cursor.execute(
                """
                SELECT
                    content_id,
                    content_type,
                    title,
                    description,
                    tag_label,
                    sort_order,
                    is_active,
                    updated_at,
                    created_at
                FROM frontend_contents
                ORDER BY
                    content_type ASC,
                    is_active DESC,
                    sort_order ASC,
                    content_id DESC
                """
            )
            contents = cursor.fetchall()
    finally:
        conn.close()

    rate_value = settings.get("current_exchange_rate", {}).get("setting_value")
    try:
        current_rate = float(rate_value) if rate_value is not None else 4.78
    except (TypeError, ValueError):
        current_rate = 4.78

    payment_rate_value = settings.get("payment_exchange_rate", {}).get("setting_value")
    try:
        payment_rate = (
            float(payment_rate_value)
            if payment_rate_value is not None
            else current_rate
        )
    except (TypeError, ValueError):
        payment_rate = current_rate

    for row in batches:
        row["delivery_label"] = FRONTEND_DELIVERY_TYPES.get(
            row.get("delivery_type"), "宅配"
        )
        row["is_active_bool"] = bool(row.get("is_active"))

        ship_date_value = row.get("ship_date")
        if ship_date_value:
            try:
                row["ship_date_input"] = ship_date_value.strftime("%Y-%m-%d")
            except AttributeError:
                row["ship_date_input"] = str(ship_date_value)
        else:
            row["ship_date_input"] = ""

    return {
        "orders_last_update_time": settings.get("orders_last_update_time", {}).get("setting_value") or "尚未設定",
        "orders_last_update_updated_at": settings.get("orders_last_update_time", {}).get("updated_at"),
        "current_rate": current_rate,
        "rate_updated_at": settings.get("current_exchange_rate", {}).get("updated_at"),
        "payment_rate": payment_rate,
        "payment_rate_updated_at": settings.get("payment_exchange_rate", {}).get("updated_at"),
        **normalize_shipping_rates({
            key: row.get("setting_value") for key, row in settings.items()
        }),
        "batches": batches,
        "delivery_types": FRONTEND_DELIVERY_TYPES,
        "contents": [
            {
                **row,
                "is_active_bool": bool(row.get("is_active")),
                "type_label": FRONTEND_CONTENT_TYPES.get(
                    row.get("content_type"),
                    row.get("content_type") or "—",
                ),
            }
            for row in contents
            if row.get("content_type") != "terms"
        ],
        "terms_document": next(
            (
                {
                    **row,
                    "is_active_bool": bool(row.get("is_active")),
                }
                for row in contents
                if row.get("content_type") == "terms"
                and bool(row.get("is_active"))
            ),
            next(
                (
                    {
                        **row,
                        "is_active_bool": bool(row.get("is_active")),
                    }
                    for row in contents
                    if row.get("content_type") == "terms"
                ),
                None,
            ),
        ),
        "message": str(message or ""),
        "error": str(error or ""),
    }


def _frontend_redirect(message="", error=""):
    parts = []
    if message:
        parts.append("message=" + quote(str(message)))
    if error:
        parts.append("error=" + quote(str(error)))
    suffix = ("?" + "&".join(parts)) if parts else ""
    return RedirectResponse(url="/frontend-settings" + suffix, status_code=303)


@app.get("/frontend-settings")
def frontend_settings_page(
    request: Request,
    message: str = "",
    error: str = "",
    admin: str = Depends(verify_admin),
):
    return templates.TemplateResponse(
        request=request,
        name="frontend_settings.html",
        context=frontend_settings_context(message=message, error=error),
    )


@app.post("/frontend-settings/update-order-time")
def frontend_update_order_time(
    request: Request,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    now_str = datetime.now(ZoneInfo("Asia/Taipei")).strftime("%Y/%m/%d %H:%M")
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO site_settings (setting_key, setting_value)
                VALUES ('orders_last_update_time', %s)
                ON DUPLICATE KEY UPDATE setting_value = VALUES(setting_value)
                """,
                (now_str,),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return _frontend_redirect(message=f"已更新前台訂單資料時間：{now_str}")


@app.post("/frontend-settings/exchange-rate")
def frontend_save_exchange_rate(
    request: Request,
    exchange_rate: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    try:
        rate = Decimal(str(exchange_rate).strip())
    except (InvalidOperation, ValueError):
        return _frontend_redirect(error="匯率格式不正確。")
    if rate <= 0 or rate > Decimal("20"):
        return _frontend_redirect(error="前台顯示匯率必須大於 0。")
    rate_text = format(rate.quantize(Decimal("0.01")), "f")

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO site_settings (setting_key, setting_value)
                VALUES ('current_exchange_rate', %s)
                ON DUPLICATE KEY UPDATE setting_value = VALUES(setting_value)
                """,
                (rate_text,),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return _frontend_redirect(message=f"代購匯率已更新為 {rate_text}。")


@app.post("/frontend-settings/payment-exchange-rate")
def frontend_save_payment_exchange_rate(
    request: Request,
    payment_exchange_rate: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    try:
        rate = Decimal(str(payment_exchange_rate).strip())
    except (InvalidOperation, ValueError):
        return _frontend_redirect(error="代付匯率格式不正確。")
    if not rate.is_finite() or rate <= 0 or rate > Decimal("20"):
        return _frontend_redirect(error="代付匯率必須大於 0。")
    rate_text = format(rate.quantize(Decimal("0.01")), "f")

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO site_settings (setting_key, setting_value)
                VALUES ('payment_exchange_rate', %s)
                ON DUPLICATE KEY UPDATE setting_value = VALUES(setting_value)
                """,
                (rate_text,),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return _frontend_redirect(message=f"代付匯率已更新為 {rate_text}。")



@app.post("/frontend-settings/shipping-rates")
def frontend_save_shipping_rates(
    request: Request,
    purchase_shipping_rate: str = Form(""),
    forwarding_shipping_rate: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    purchase = parse_shipping_rate(purchase_shipping_rate)
    forwarding = parse_shipping_rate(forwarding_shipping_rate)
    if purchase is None or forwarding is None:
        return _frontend_redirect(error="國際運費須為正數（最多小數二位），請重新輸入。")
    ensure_frontend_config_tables_admin()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO site_settings (setting_key, setting_value)
                VALUES ('purchase_shipping_rate', %s), ('forwarding_shipping_rate', %s)
                ON DUPLICATE KEY UPDATE setting_value = VALUES(setting_value)
                """,
                (format(purchase.quantize(Decimal("0.01")), "f"),
                 format(forwarding.quantize(Decimal("0.01")), "f")),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    return _frontend_redirect(message="國際運費已更新。")


FRONTEND_CONTENT_TYPES = {
    "announcement": "重要公告",
    "promotion": "優惠活動",
    "faq": "FAQ",
    "terms": "交易須知",
}


def _validate_frontend_content_fields(
    content_type: str,
    title: str,
    description: str,
    tag_label: str,
    sort_order: int,
):
    content_type = str(content_type or "").strip()
    title = str(title or "").strip()
    description = str(description or "").strip()
    tag_label = str(tag_label or "").strip()

    if content_type not in FRONTEND_CONTENT_TYPES:
        return None, "內容類型不正確。"

    if not title:
        return None, "請輸入標題。"

    if len(title) > 255:
        return None, "標題最多 255 個字。"

    if len(description) > 2000:
        return None, "內容最多 2000 個字。"

    if len(tag_label) > 50:
        return None, "標籤最多 50 個字。"

    sort_value = max(0, min(int(sort_order or 0), 9999))

    return {
        "content_type": content_type,
        "title": title,
        "description": description,
        "tag_label": tag_label,
        "sort_order": sort_value,
    }, ""



@app.post("/frontend-settings/terms/save")
def frontend_save_terms_document(
    request: Request,
    description: str = Form(""),
    is_active: Optional[str] = Form(None),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()

    description = str(description or "").strip()

    if not description:
        return _frontend_redirect(error="請輸入交易須知內容。")

    if len(description) > 20000:
        return _frontend_redirect(error="交易須知最多 20,000 個字。")

    active_value = 1 if is_active == "1" else 0

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT content_id
                FROM frontend_contents
                WHERE content_type = 'terms'
                ORDER BY is_active DESC, content_id DESC
                LIMIT 1
                """
            )
            existing = cursor.fetchone()

            if existing:
                content_id = int(existing["content_id"])

                cursor.execute(
                    """
                    UPDATE frontend_contents
                    SET
                        title = '交易須知',
                        description = %s,
                        tag_label = NULL,
                        sort_order = 0,
                        is_active = %s
                    WHERE content_id = %s
                    """,
                    (
                        description,
                        active_value,
                        content_id,
                    ),
                )

                cursor.execute(
                    """
                    UPDATE frontend_contents
                    SET is_active = 0
                    WHERE content_type = 'terms'
                      AND content_id <> %s
                    """,
                    (content_id,),
                )
            else:
                cursor.execute(
                    """
                    INSERT INTO frontend_contents (
                        content_type,
                        title,
                        description,
                        tag_label,
                        sort_order,
                        is_active
                    )
                    VALUES (
                        'terms',
                        '交易須知',
                        %s,
                        NULL,
                        0,
                        %s
                    )
                    """,
                    (
                        description,
                        active_value,
                    ),
                )

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    return _frontend_redirect(message="交易須知已更新。")


@app.post("/frontend-settings/contents/add")
def frontend_add_content(
    request: Request,
    content_type: str = Form("announcement"),
    title: str = Form(""),
    description: str = Form(""),
    tag_label: str = Form(""),
    sort_order: int = Form(0),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()

    data, error = _validate_frontend_content_fields(
        content_type,
        title,
        description,
        tag_label,
        sort_order,
    )
    if error:
        return _frontend_redirect(error=error)

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO frontend_contents (
                    content_type,
                    title,
                    description,
                    tag_label,
                    sort_order,
                    is_active
                )
                VALUES (%s, %s, %s, %s, %s, 1)
                """,
                (
                    data["content_type"],
                    data["title"],
                    data["description"] or None,
                    data["tag_label"] or None,
                    data["sort_order"],
                ),
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return _frontend_redirect(
        message=f"已新增{FRONTEND_CONTENT_TYPES[data['content_type']]}。"
    )


@app.post("/frontend-settings/contents/{content_id}/save")
def frontend_save_content(
    request: Request,
    content_id: int,
    content_type: str = Form("announcement"),
    title: str = Form(""),
    description: str = Form(""),
    tag_label: str = Form(""),
    sort_order: int = Form(0),
    is_active: Optional[str] = Form(None),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()

    data, error = _validate_frontend_content_fields(
        content_type,
        title,
        description,
        tag_label,
        sort_order,
    )
    if error:
        return _frontend_redirect(error=error)

    active_value = 1 if is_active == "1" else 0

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                UPDATE frontend_contents
                SET
                    content_type = %s,
                    title = %s,
                    description = %s,
                    tag_label = %s,
                    sort_order = %s,
                    is_active = %s
                WHERE content_id = %s
                """,
                (
                    data["content_type"],
                    data["title"],
                    data["description"] or None,
                    data["tag_label"] or None,
                    data["sort_order"],
                    active_value,
                    content_id,
                ),
            )
            if cursor.rowcount == 0:
                cursor.execute(
                    "SELECT content_id FROM frontend_contents WHERE content_id = %s",
                    (content_id,),
                )
                if not cursor.fetchone():
                    conn.rollback()
                    return _frontend_redirect(error="找不到這筆前台內容。")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return _frontend_redirect(message=f"前台內容 #{content_id} 已更新。")


@app.post("/frontend-settings/contents/{content_id}/delete")
def frontend_delete_content(
    request: Request,
    content_id: int,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                "DELETE FROM frontend_contents WHERE content_id = %s",
                (content_id,),
            )
            deleted = cursor.rowcount
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    if not deleted:
        return _frontend_redirect(error="找不到這筆前台內容。")

    return _frontend_redirect(message=f"前台內容 #{content_id} 已刪除。")



def _parse_shipping_date(value: str):
    value = str(value or "").strip()

    if not value:
        return None

    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        return None


def _shipping_batch_text(ship_date_value):
    eta_start = ship_date_value + timedelta(days=6)
    eta_end = ship_date_value + timedelta(days=8)

    return (
        f"{ship_date_value.month}/{ship_date_value.day} 海快船班｜"
        f"預計 {eta_start.month}/{eta_start.day}～"
        f"{eta_end.month}/{eta_end.day} 到超商"
    )



@app.post("/frontend-settings/batches/bulk-add")
async def frontend_bulk_add_shipping_batches(
    request: Request,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    cleanup_expired_shipping_batches()

    form = await request.form()
    raw_dates = form.getlist("ship_dates")
    sort_order = int(form.get("sort_order") or 0)
    sort_order = max(0, min(sort_order, 9999))

    dates = []
    seen = set()

    for raw in raw_dates:
        value = _parse_shipping_date(raw)

        if value is None:
            continue

        if value < datetime.now(ZoneInfo("Asia/Taipei")).date():
            continue

        key = value.isoformat()

        if key in seen:
            continue

        seen.add(key)
        dates.append(value)

    if not dates:
        return _frontend_redirect(
            error="請至少選擇一個今天或未來的船班日期。"
        )

    dates.sort()

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            inserted = 0
            skipped = 0

            for index, ship_date_value in enumerate(dates):
                cursor.execute(
                    """
                    SELECT batch_id
                    FROM shipping_batches
                    WHERE ship_date = %s
                      AND delivery_type = 'shop_delivery'
                    LIMIT 1
                    """,
                    (ship_date_value,),
                )

                if cursor.fetchone():
                    skipped += 1
                    continue

                batch_text = _shipping_batch_text(ship_date_value)

                cursor.execute(
                    """
                    INSERT INTO shipping_batches
                        (
                            batch_text,
                            ship_date,
                            delivery_type,
                            sort_order,
                            is_active
                        )
                    VALUES (%s, %s, 'shop_delivery', %s, 1)
                    """,
                    (
                        batch_text,
                        ship_date_value,
                        sort_order + index,
                    ),
                )
                inserted += 1

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    msg = f"已新增 {inserted} 筆船班。"

    if skipped:
        msg += f" 另有 {skipped} 筆重複日期已略過。"

    return _frontend_redirect(message=msg)


@app.post("/frontend-settings/batches/bulk-update")
async def frontend_bulk_update_shipping_batches(
    request: Request,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    cleanup_expired_shipping_batches()

    form = await request.form()
    raw_ids = form.getlist("selected_batch_ids")
    action = str(form.get("bulk_action") or "").strip()
    sort_order_raw = str(form.get("bulk_sort_order") or "").strip()

    ids = []
    seen = set()

    for raw in raw_ids:
        try:
            batch_id = int(raw)
        except (TypeError, ValueError):
            continue

        if batch_id > 0 and batch_id not in seen:
            seen.add(batch_id)
            ids.append(batch_id)

    if not ids:
        return _frontend_redirect(error="請先勾選至少一筆船班。")

    if len(ids) > 100:
        return _frontend_redirect(error="一次最多編輯 100 筆船班。")

    allowed_actions = {
        "activate",
        "deactivate",
        "delete",
        "set_sort",
    }

    if action not in allowed_actions:
        return _frontend_redirect(error="請選擇批次操作。")

    placeholders = ",".join(["%s"] * len(ids))
    conn = get_db()

    try:
        with conn.cursor() as cursor:
            if action == "activate":
                cursor.execute(
                    f"""
                    UPDATE shipping_batches
                    SET is_active = 1
                    WHERE batch_id IN ({placeholders})
                    """,
                    ids,
                )

            elif action == "deactivate":
                cursor.execute(
                    f"""
                    UPDATE shipping_batches
                    SET is_active = 0
                    WHERE batch_id IN ({placeholders})
                    """,
                    ids,
                )

            elif action == "delete":
                cursor.execute(
                    f"""
                    DELETE FROM shipping_batches
                    WHERE batch_id IN ({placeholders})
                    """,
                    ids,
                )

            elif action == "set_sort":
                try:
                    base_sort = int(sort_order_raw)
                except (TypeError, ValueError):
                    return _frontend_redirect(error="請輸入有效的排序數字。")

                base_sort = max(0, min(base_sort, 9999))

                cursor.execute(
                    f"""
                    SELECT batch_id
                    FROM shipping_batches
                    WHERE batch_id IN ({placeholders})
                    ORDER BY ship_date ASC, batch_id ASC
                    """,
                    ids,
                )

                ordered_ids = [
                    int(row["batch_id"])
                    for row in cursor.fetchall()
                ]

                for index, batch_id in enumerate(ordered_ids):
                    cursor.execute(
                        """
                        UPDATE shipping_batches
                        SET sort_order = %s
                        WHERE batch_id = %s
                        """,
                        (base_sort + index, batch_id),
                    )

            changed = int(cursor.rowcount or 0)

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    labels = {
        "activate": "設為顯示",
        "deactivate": "設為隱藏",
        "delete": "刪除",
        "set_sort": "更新排序",
    }

    return _frontend_redirect(
        message=f"已批次{labels[action]} {len(ids)} 筆船班。"
    )


@app.post("/frontend-settings/batches/add")
def frontend_add_shipping_batch(
    request: Request,
    ship_date: str = Form(""),
    sort_order: int = Form(0),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    cleanup_expired_shipping_batches()

    ship_date_value = _parse_shipping_date(ship_date)

    if ship_date_value is None:
        return _frontend_redirect(error="請選擇有效的船班日期。")

    if ship_date_value < datetime.now(ZoneInfo("Asia/Taipei")).date():
        return _frontend_redirect(error="船班日期不能早於今天。")

    batch_text = _shipping_batch_text(ship_date_value)
    sort_order = max(0, min(int(sort_order or 0), 9999))

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                INSERT INTO shipping_batches
                    (
                        batch_text,
                        ship_date,
                        delivery_type,
                        sort_order,
                        is_active
                    )
                VALUES (%s, %s, 'shop_delivery', %s, 1)
                """,
                (
                    batch_text,
                    ship_date_value,
                    sort_order,
                ),
            )

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    return _frontend_redirect(message=f"已新增 {batch_text}。")


@app.post("/frontend-settings/batches/{batch_id}/save")
def frontend_save_shipping_batch(
    request: Request,
    batch_id: int,
    ship_date: str = Form(""),
    sort_order: int = Form(0),
    is_active: Optional[str] = Form(None),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    cleanup_expired_shipping_batches()

    ship_date_value = _parse_shipping_date(ship_date)

    if ship_date_value is None:
        return _frontend_redirect(error="請選擇有效的船班日期。")

    if ship_date_value < datetime.now(ZoneInfo("Asia/Taipei")).date():
        return _frontend_redirect(error="船班日期不能早於今天。")

    batch_text = _shipping_batch_text(ship_date_value)
    sort_order = max(0, min(int(sort_order or 0), 9999))
    active_value = 1 if is_active == "1" else 0

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                UPDATE shipping_batches
                SET
                    batch_text = %s,
                    ship_date = %s,
                    delivery_type = 'shop_delivery',
                    sort_order = %s,
                    is_active = %s
                WHERE batch_id = %s
                """,
                (
                    batch_text,
                    ship_date_value,
                    sort_order,
                    active_value,
                    batch_id,
                ),
            )

            if cursor.rowcount == 0:
                cursor.execute(
                    """
                    SELECT batch_id
                    FROM shipping_batches
                    WHERE batch_id = %s
                    """,
                    (batch_id,),
                )

                if not cursor.fetchone():
                    conn.rollback()
                    return _frontend_redirect(error="找不到這筆船班。")

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    return _frontend_redirect(
        message=f"船班 #{batch_id} 已更新為 {batch_text}。"
    )


@app.post("/frontend-settings/batches/{batch_id}/delete")
def frontend_delete_shipping_batch(
    request: Request,
    batch_id: int,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_frontend_config_tables_admin()
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute("DELETE FROM shipping_batches WHERE batch_id = %s", (batch_id,))
            deleted = cursor.rowcount
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()
    if not deleted:
        return _frontend_redirect(error="找不到這筆船班。")
    return _frontend_redirect(message=f"船班 #{batch_id} 已刪除。")

# =========================================================
# 集運登記管理：沿用舊 Streamlit 前台登記 -> 建立集運訂單邏輯
# =========================================================

FORWARDING_STATUS_LABELS = {
    "pending": "待處理",
    "processed": "已處理",
    "cancelled": "已取消",
}


def ensure_forwarding_register_table_admin():
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS customer_forwarding_registers (
                    register_id INT AUTO_INCREMENT PRIMARY KEY,
                    customer_name VARCHAR(255) NOT NULL,
                    tracking_number VARCHAR(255) NOT NULL,
                    item_name VARCHAR(255) NOT NULL,
                    quantity INT NOT NULL DEFAULT 1,
                    unit_price_rmb DECIMAL(10,2) NOT NULL DEFAULT 0,
                    remarks TEXT NULL,
                    status ENUM('pending','processed','cancelled') NOT NULL DEFAULT 'pending',
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    UNIQUE KEY uk_tracking_number (tracking_number)
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
            cursor.execute("SHOW COLUMNS FROM customer_forwarding_registers")
            existing = {row["Field"] for row in cursor.fetchall()}
            additions = {
                "quantity": "INT NOT NULL DEFAULT 1",
                "unit_price_rmb": "DECIMAL(10,2) NOT NULL DEFAULT 0",
                "remarks": "TEXT NULL",
                "status": "ENUM('pending','processed','cancelled') NOT NULL DEFAULT 'pending'",
                "created_at": "TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP",
                "updated_at": "TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP",
            }
            for name, ddl in additions.items():
                if name not in existing:
                    cursor.execute(f"ALTER TABLE customer_forwarding_registers ADD COLUMN {name} {ddl}")
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def forwarding_register_rows(status="pending", keyword=""):
    ensure_forwarding_register_table_admin()
    status = str(status or "pending")
    if status not in ("all", "pending", "processed", "cancelled"):
        status = "pending"
    keyword = str(keyword or "").strip()[:100]

    where = ["1=1"]
    params = []
    if status != "all":
        where.append("status = %s")
        params.append(status)
    if keyword:
        like = f"%{keyword}%"
        where.append(
            "(customer_name LIKE %s OR tracking_number LIKE %s OR item_name LIKE %s OR COALESCE(remarks,'') LIKE %s)"
        )
        params.extend([like, like, like, like])

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            # TIMESTAMP is returned in the session time zone; read UTC explicitly.
            cursor.execute("SET SESSION time_zone = '+00:00'")
            cursor.execute(
                f"""
                SELECT register_id, customer_name, tracking_number, item_name,
                       quantity, unit_price_rmb, remarks, status, created_at, updated_at
                FROM customer_forwarding_registers
                WHERE {' AND '.join(where)}
                ORDER BY created_at DESC, register_id DESC
                LIMIT 500
                """,
                params,
            )
            rows = cursor.fetchall()
            cursor.execute(
                """
                SELECT status, COUNT(*) AS cnt
                FROM customer_forwarding_registers
                GROUP BY status
                """
            )
            counts = {row["status"]: int(row["cnt"] or 0) for row in cursor.fetchall()}
    finally:
        conn.close()

    for row in rows:
        row["status_label"] = FORWARDING_STATUS_LABELS.get(row.get("status"), row.get("status") or "—")
        row["quantity_num"] = int(row.get("quantity") or 0)
        row["unit_price_num"] = float(row.get("unit_price_rmb") or 0)
        row["created_at_tw"] = return_request_time_taipei(row.get("created_at"))
        row["updated_at_tw"] = return_request_time_taipei(row.get("updated_at"))
    return rows, counts, status, keyword


def _forwarding_redirect(status_filter="pending", keyword="", message="", error=""):
    parts = [f"status={quote(str(status_filter or 'pending'))}"]
    if keyword:
        parts.append("keyword=" + quote(str(keyword)))
    if message:
        parts.append("message=" + quote(str(message)))
    if error:
        parts.append("error=" + quote(str(error)))
    return RedirectResponse(url="/forwarding-registers?" + "&".join(parts), status_code=303)


@app.get("/forwarding-registers")
def forwarding_registers_page(
    request: Request,
    status: str = "pending",
    keyword: str = "",
    message: str = "",
    error: str = "",
    admin: str = Depends(verify_admin),
):
    rows, counts, status, keyword = forwarding_register_rows(status, keyword)
    return templates.TemplateResponse(
        request=request,
        name="forwarding_registers.html",
        context={
            "rows": rows,
            "counts": counts,
            "status": status,
            "keyword": keyword,
            "message": str(message or ""),
            "error": str(error or ""),
            "status_labels": FORWARDING_STATUS_LABELS,
        },
    )


@app.post("/forwarding-registers/apply")
def forwarding_registers_apply(
    request: Request,
    selected_register_ids: list[int] = Form([]),
    action: str = Form(""),
    status_filter: str = Form("pending"),
    keyword_filter: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    ensure_forwarding_register_table_admin()
    ids = []
    seen = set()
    for raw in selected_register_ids:
        try:
            rid = int(raw)
        except (TypeError, ValueError):
            continue
        if rid > 0 and rid not in seen:
            seen.add(rid)
            ids.append(rid)
    if not ids:
        return _forwarding_redirect(status_filter, keyword_filter, error="請先勾選至少一筆集運登記。")
    if len(ids) > 100:
        return _forwarding_redirect(status_filter, keyword_filter, error="一次最多處理 100 筆集運登記。")
    if action not in ("processed", "cancelled"):
        return _forwarding_redirect(status_filter, keyword_filter, error="批次操作不正確。")

    ensure_audit_storage()
    conn = get_db()
    created_count = 0
    duplicate_count = 0
    changed_count = 0
    skipped_count = 0
    invalid_count = 0
    try:
        with conn.cursor() as cursor:
            for register_id in ids:
                cursor.execute(
                    """
                    SELECT register_id, customer_name, tracking_number, item_name,
                           quantity, unit_price_rmb, remarks, status
                    FROM customer_forwarding_registers
                    WHERE register_id = %s
                    FOR UPDATE
                    """,
                    (register_id,),
                )
                row = cursor.fetchone()
                if not row or row.get("status") != "pending":
                    skipped_count += 1
                    continue

                if action == "cancelled":
                    cursor.execute(
                        "UPDATE customer_forwarding_registers SET status='cancelled' WHERE register_id=%s",
                        (register_id,),
                    )
                    changed_count += 1
                    continue

                customer_name = str(row.get("customer_name") or "").strip()
                tracking_number = str(row.get("tracking_number") or "").strip()
                item_name = str(row.get("item_name") or "").strip()
                remarks = str(row.get("remarks") or "").strip()
                quantity = int(row.get("quantity") or 1)
                unit_price = Decimal(str(row.get("unit_price_rmb") or 0))

                if not customer_name or not tracking_number or not item_name:
                    invalid_count += 1
                    continue

                cursor.execute(
                    "SELECT order_id FROM orders WHERE tracking_number = %s LIMIT 1",
                    (tracking_number,),
                )
                existing = cursor.fetchone()

                cursor.execute(
                    "UPDATE customer_forwarding_registers SET status='processed' WHERE register_id=%s",
                    (register_id,),
                )
                changed_count += 1

                if existing:
                    duplicate_count += 1
                    continue

                auto_remarks = (
                    f"前台集運登記｜內容物：{item_name}｜數量：{quantity}｜"
                    f"單價：{format(unit_price, 'f')} RMB"
                )
                if remarks:
                    auto_remarks += f"｜備註：{remarks}"

                order_date = datetime.now(ZoneInfo("Asia/Taipei")).date()
                cursor.execute(
                    """
                    INSERT INTO orders
                    (order_time, customer_name, platform, tracking_number,
                     amount_rmb, weight_kg, is_arrived, is_returned,
                     service_fee, remarks)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    """,
                    (
                        order_date,
                        customer_name,
                        "集運",
                        tracking_number,
                        Decimal("0"),
                        Decimal("0"),
                        0,
                        0,
                        Decimal("0"),
                        auto_remarks,
                    ),
                )
                new_order_id = int(cursor.lastrowid)
                cursor.execute(
                    "INSERT IGNORE INTO members (customer_name) VALUES (%s)",
                    (customer_name,),
                )
                new_order = fetch_locked_order(cursor, new_order_id)
                if not new_order:
                    raise RuntimeError("集運登記建立訂單後無法讀取訂單，已取消交易")
                write_audit_log(cursor, new_order_id, "CREATE", admin, None, new_order)
                created_count += 1
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    if action == "cancelled":
        msg = f"已取消 {changed_count} 筆集運登記。"
        if skipped_count:
            msg += f" 另有 {skipped_count} 筆因狀態已變更而略過。"
        return _forwarding_redirect(status_filter, keyword_filter, message=msg)

    msg = f"已處理 {changed_count} 筆集運登記，其中新增 {created_count} 筆集運訂單。"
    if duplicate_count:
        msg += f" {duplicate_count} 筆因 orders 已有相同快遞單號，未重複新增。"
    if invalid_count:
        msg += f" {invalid_count} 筆資料不完整，仍維持待處理。"
    if skipped_count:
        msg += f" {skipped_count} 筆因狀態已變更而略過。"
    return _forwarding_redirect(status_filter, keyword_filter, message=msg)



# =========================================================
# 匿名回饋管理
# 舊版管理頁欄位：id / created_at / content / status / staff_note
# 舊 feedback_store.py 未包含在目前專案，因此新版後台改用 MySQL 持久化。
# 若資料庫已有相容的 feedbacks 表，優先沿用；否則使用 anonymous_feedbacks。
# =========================================================

FEEDBACK_STATUSES = ("未處理", "已讀", "已回覆", "忽略")
FEEDBACK_TABLE_CANDIDATES = ("anonymous_feedbacks", "feedbacks")


def _feedback_table_has_required_columns(cursor, table_name: str) -> bool:
    if table_name not in FEEDBACK_TABLE_CANDIDATES:
        return False
    cursor.execute(f"SHOW COLUMNS FROM `{table_name}`")
    columns = {row["Field"] for row in cursor.fetchall()}
    return {"id", "content", "status", "staff_note", "created_at"}.issubset(columns)


def ensure_feedback_table_admin() -> str:
    """回傳實際使用的回饋表名，優先沿用相容舊表。"""
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            for table_name in FEEDBACK_TABLE_CANDIDATES:
                cursor.execute("SHOW TABLES LIKE %s", (table_name,))
                if cursor.fetchone() and _feedback_table_has_required_columns(cursor, table_name):
                    return table_name

            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS anonymous_feedbacks (
                    id INT AUTO_INCREMENT PRIMARY KEY,
                    content TEXT NOT NULL,
                    status VARCHAR(20) NOT NULL DEFAULT '未處理',
                    staff_note TEXT NULL,
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
                    INDEX idx_feedback_status (status),
                    INDEX idx_feedback_created_at (created_at)
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
        conn.commit()
        return "anonymous_feedbacks"
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def feedback_rows(keyword="", status="all"):
    table_name = ensure_feedback_table_admin()
    keyword = str(keyword or "").strip()[:120]
    status = str(status or "all")
    if status not in ("all",) + FEEDBACK_STATUSES:
        status = "all"

    where = ["1=1"]
    params = []
    if status != "all":
        where.append("status = %s")
        params.append(status)
    if keyword:
        like = f"%{keyword}%"
        where.append("(content LIKE %s OR COALESCE(staff_note,'') LIKE %s)")
        params.extend([like, like])

    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT id, created_at, content, status, staff_note
                FROM `{table_name}`
                WHERE {' AND '.join(where)}
                ORDER BY created_at DESC, id DESC
                LIMIT 500
                """,
                params,
            )
            rows = cursor.fetchall()
            cursor.execute(
                f"""
                SELECT status, COUNT(*) AS cnt
                FROM `{table_name}`
                GROUP BY status
                """
            )
            counts = {row["status"]: int(row["cnt"] or 0) for row in cursor.fetchall()}
    finally:
        conn.close()

    for row in rows:
        if row.get("status") not in FEEDBACK_STATUSES:
            row["status"] = "未處理"
    return rows, counts, keyword, status


def _feedback_redirect(status_filter="all", keyword="", message="", error=""):
    parts = [f"status={quote(str(status_filter or 'all'))}"]
    if keyword:
        parts.append("keyword=" + quote(str(keyword)))
    if message:
        parts.append("message=" + quote(str(message)))
    if error:
        parts.append("error=" + quote(str(error)))
    return RedirectResponse(url="/feedbacks?" + "&".join(parts), status_code=303)


@app.get("/feedbacks")
def feedbacks_page(
    request: Request,
    keyword: str = "",
    status: str = "all",
    message: str = "",
    error: str = "",
    admin: str = Depends(verify_admin),
):
    rows, counts, keyword, status = feedback_rows(keyword, status)
    return templates.TemplateResponse(
        request=request,
        name="feedbacks.html",
        context={
            "rows": rows,
            "counts": counts,
            "keyword": keyword,
            "status": status,
            "message": str(message or ""),
            "error": str(error or ""),
            "feedback_statuses": FEEDBACK_STATUSES,
        },
    )


@app.post("/feedbacks/apply")
def feedbacks_apply(
    request: Request,
    selected_feedback_ids: list[int] = Form([]),
    new_status: str = Form(""),
    staff_note: str = Form(""),
    status_filter: str = Form("all"),
    keyword_filter: str = Form(""),
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)
    table_name = ensure_feedback_table_admin()

    ids = []
    seen = set()
    for raw in selected_feedback_ids:
        try:
            fid = int(raw)
        except (TypeError, ValueError):
            continue
        if fid > 0 and fid not in seen:
            seen.add(fid)
            ids.append(fid)

    if not ids:
        return _feedback_redirect(status_filter, keyword_filter, error="請先勾選至少一筆匿名回饋。")
    if len(ids) > 100:
        return _feedback_redirect(status_filter, keyword_filter, error="一次最多處理 100 筆匿名回饋。")
    if new_status not in ("已讀", "已回覆", "忽略"):
        return _feedback_redirect(status_filter, keyword_filter, error="請選擇要套用的狀態。")

    note_value = str(staff_note or "").strip()
    if len(note_value) > 65535:
        return _feedback_redirect(status_filter, keyword_filter, error="備註內容過長。")

    placeholders = ",".join(["%s"] * len(ids))
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            # 舊版邏輯：有輸入備註就覆蓋 staff_note；未輸入則只改狀態。
            if note_value:
                cursor.execute(
                    f"UPDATE `{table_name}` SET status=%s, staff_note=%s WHERE id IN ({placeholders})",
                    [new_status, note_value] + ids,
                )
            else:
                cursor.execute(
                    f"UPDATE `{table_name}` SET status=%s WHERE id IN ({placeholders})",
                    [new_status] + ids,
                )
            changed = int(cursor.rowcount or 0)
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return _feedback_redirect(
        status_filter,
        keyword_filter,
        message=f"已將 {changed} 筆回饋更新為「{new_status}」。",
    )


# =========================================================
# 系統問題回報管理
# =========================================================

ISSUE_REPORT_STATUSES = ("待處理", "處理中", "已完成", "忽略")


def ensure_issue_report_table():
    conn = get_db()
    try:
        with conn.cursor() as cursor:
            cursor.execute(
                """
                CREATE TABLE IF NOT EXISTS system_issue_reports (
                    report_id INT AUTO_INCREMENT PRIMARY KEY,
                    issue_type VARCHAR(50) NOT NULL,
                    page_name VARCHAR(100) NOT NULL,
                    description TEXT NOT NULL,
                    customer_name VARCHAR(255) NULL,
                    line_user_id VARCHAR(255) NULL,
                    frontend_version VARCHAR(50) NULL,
                    page_path VARCHAR(255) NULL,
                    status VARCHAR(20) NOT NULL DEFAULT '待處理',
                    staff_note TEXT NULL,
                    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                    updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP
                      ON UPDATE CURRENT_TIMESTAMP,
                    INDEX idx_issue_status (status),
                    INDEX idx_issue_created_at (created_at),
                    INDEX idx_issue_customer (customer_name)
                ) CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci
                """
            )
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def issue_report_rows(keyword="", status="all"):
    ensure_issue_report_table()

    keyword = str(keyword or "").strip()[:120]
    status = str(status or "all").strip()

    if status not in ("all",) + ISSUE_REPORT_STATUSES:
        status = "all"

    where = ["1=1"]
    params = []

    if status != "all":
        where.append("status = %s")
        params.append(status)

    if keyword:
        like = f"%{keyword}%"
        where.append(
            """
            (
                issue_type LIKE %s
                OR page_name LIKE %s
                OR description LIKE %s
                OR COALESCE(customer_name,'') LIKE %s
                OR COALESCE(line_user_id,'') LIKE %s
                OR COALESCE(staff_note,'') LIKE %s
            )
            """
        )
        params.extend([like] * 6)

    conn = get_db()

    try:
        with conn.cursor() as cursor:
            cursor.execute(
                f"""
                SELECT
                    report_id,
                    issue_type,
                    page_name,
                    description,
                    customer_name,
                    line_user_id,
                    frontend_version,
                    page_path,
                    status,
                    staff_note,
                    created_at,
                    updated_at
                FROM system_issue_reports
                WHERE {' AND '.join(where)}
                ORDER BY created_at DESC, report_id DESC
                LIMIT 500
                """,
                params,
            )
            rows = cursor.fetchall()

            cursor.execute(
                """
                SELECT status, COUNT(*) AS cnt
                FROM system_issue_reports
                GROUP BY status
                """
            )
            counts = {
                row["status"]: int(row["cnt"] or 0)
                for row in cursor.fetchall()
            }
    finally:
        conn.close()

    for row in rows:
        if row.get("status") not in ISSUE_REPORT_STATUSES:
            row["status"] = "待處理"

        row["created_at_tw"] = return_request_time_taipei(
            row.get("created_at")
        )
        row["updated_at_tw"] = return_request_time_taipei(
            row.get("updated_at")
        )

    return rows, counts, keyword, status


def _issue_report_redirect(
    status_filter="all",
    keyword="",
    message="",
    error="",
):
    parts = [
        "status=" + quote(str(status_filter or "all"))
    ]

    if keyword:
        parts.append("keyword=" + quote(str(keyword)))

    if message:
        parts.append("message=" + quote(str(message)))

    if error:
        parts.append("error=" + quote(str(error)))

    return RedirectResponse(
        url="/issue-reports?" + "&".join(parts),
        status_code=303,
    )


@app.get("/issue-reports")
def issue_reports_page(
    request: Request,
    keyword: str = "",
    status: str = "all",
    message: str = "",
    error: str = "",
    admin: str = Depends(verify_admin),
):
    rows, counts, keyword, status = issue_report_rows(
        keyword,
        status,
    )

    return templates.TemplateResponse(
        request=request,
        name="issue_reports.html",
        context={
            "rows": rows,
            "counts": counts,
            "keyword": keyword,
            "status": status,
            "message": str(message or ""),
            "error": str(error or ""),
            "issue_statuses": ISSUE_REPORT_STATUSES,
        },
    )


@app.post("/issue-reports/apply")
async def issue_reports_apply(
    request: Request,
    admin: str = Depends(verify_admin),
):
    _check_same_origin(request)

    form = await request.form()

    raw_ids = form.getlist("selected_report_ids")
    new_status = str(form.get("new_status") or "").strip()
    staff_note = str(form.get("staff_note") or "").strip()
    status_filter = str(
        form.get("status_filter") or "all"
    ).strip()
    keyword_filter = str(
        form.get("keyword_filter") or ""
    ).strip()

    ids = []
    seen = set()

    for raw in raw_ids:
        try:
            report_id = int(raw)
        except (TypeError, ValueError):
            continue

        if report_id > 0 and report_id not in seen:
            seen.add(report_id)
            ids.append(report_id)

    if not ids:
        return _issue_report_redirect(
            status_filter,
            keyword_filter,
            error="請先勾選至少一筆問題回報。",
        )

    if len(ids) > 100:
        return _issue_report_redirect(
            status_filter,
            keyword_filter,
            error="一次最多處理 100 筆問題回報。",
        )

    if new_status not in ISSUE_REPORT_STATUSES:
        return _issue_report_redirect(
            status_filter,
            keyword_filter,
            error="請選擇正確的處理狀態。",
        )

    if len(staff_note) > 65535:
        return _issue_report_redirect(
            status_filter,
            keyword_filter,
            error="處理備註過長。",
        )

    ensure_issue_report_table()

    placeholders = ",".join(["%s"] * len(ids))
    conn = get_db()

    try:
        with conn.cursor() as cursor:
            if staff_note:
                cursor.execute(
                    f"""
                    UPDATE system_issue_reports
                    SET status=%s, staff_note=%s
                    WHERE report_id IN ({placeholders})
                    """,
                    [new_status, staff_note] + ids,
                )
            else:
                cursor.execute(
                    f"""
                    UPDATE system_issue_reports
                    SET status=%s
                    WHERE report_id IN ({placeholders})
                    """,
                    [new_status] + ids,
                )

            changed = int(cursor.rowcount or 0)

        conn.commit()

    except Exception:
        conn.rollback()
        raise

    finally:
        conn.close()

    return _issue_report_redirect(
        status_filter,
        keyword_filter,
        message=(
            f"已將 {changed} 筆問題回報更新為"
            f"「{new_status}」。"
        ),
    )
