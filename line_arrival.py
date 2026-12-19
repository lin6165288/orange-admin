"""LINE arrival notices. Only the authenticated admin routes can create notices."""

import hashlib
import json
import os
import re
from contextlib import closing
from decimal import Decimal
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from uuid import uuid4


DEFAULT_LIFF_ID = "2010286756-vFt0pTVk"
PUSH_URL = "https://api.line.me/v2/bot/message/push"


def line_settings():
    token = os.getenv("LINE_CHANNEL_ACCESS_TOKEN", "").strip()
    liff_id = os.getenv("LINE_ARRIVAL_LIFF_ID", DEFAULT_LIFF_ID).strip()
    test_user = os.getenv("LINE_ARRIVAL_TEST_USER_ID", "").strip()
    if not token:
        raise ValueError("請先在 Railway 設定 LINE_CHANNEL_ACCESS_TOKEN。")
    if not re.fullmatch(r"[0-9]+-[A-Za-z0-9]+", liff_id):
        raise ValueError("LINE_ARRIVAL_LIFF_ID 格式不正確。")
    if test_user and not re.fullmatch(r"U[0-9a-fA-F]{32}", test_user):
        raise ValueError("LINE_ARRIVAL_TEST_USER_ID 格式不正確。")
    return token, liff_id, test_user


def ensure_notice_table(get_db):
    with closing(get_db()) as conn, conn.cursor() as cursor:
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS shipping_line_notices (
                notice_id CHAR(36) CHARACTER SET ascii PRIMARY KEY,
                snapshot_key CHAR(64) CHARACTER SET ascii NOT NULL UNIQUE,
                member_id INT NOT NULL,
                customer_name VARCHAR(255) NOT NULL,
                line_user_id VARCHAR(100) CHARACTER SET ascii COLLATE ascii_bin NOT NULL,
                order_ids TEXT NOT NULL,
                message_json TEXT NOT NULL,
                sent_by VARCHAR(100) NOT NULL,
                created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
                sent_at TIMESTAMP NULL DEFAULT NULL,
                delayed_at TIMESTAMP NULL DEFAULT NULL
            ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
        """)
        conn.commit()


def title_for(all_arrived):
    return "包裹已到齊" if all_arrived else "已有包裹到倉"


def arrival_card(notice_id, liff_id, count, weight, all_arrived):
    title = title_for(all_arrived)
    def text(value, **style):
        return {"type": "text", "text": value, **style}

    buttons = []
    for label, choice, style in (
        ("宅配運回", "home_delivery", "primary"),
        ("賣貨便運回", "shop_delivery", "secondary"),
        ("延後運回", "delay", "link"),
    ):
        params = urlencode({"page": "return-request", "notice": notice_id, "choice": choice})
        button = {
            "type": "button",
            "style": style,
            "height": "sm",
            "action": {"type": "uri", "label": label, "uri": f"https://liff.line.me/{liff_id}?{params}"},
        }
        if style == "primary":
            button["color"] = "#B5521C"
        buttons.append(button)

    return {
        "type": "flex",
        "altText": f"橘貓代購｜{title}・{count} 件",
        "contents": {
            "type": "bubble",
            "header": {
                "type": "box", "layout": "vertical", "spacing": "sm", "backgroundColor": "#FFEDDA",
                "contents": [
                    text("橘貓代購", size="sm", weight="bold", color="#88461C"),
                    text(title, size="xl", weight="bold", color="#34261E", wrap=True),
                ],
            },
            "body": {
                "type": "box", "layout": "vertical", "spacing": "md",
                "contents": [
                    text(
                        "包裹已抵達集運倉，可以申請運回囉！" if all_arrived
                        else "部分包裹已到倉，您可先運回這批包裹或等其他包裹到齊。",
                        size="sm", color="#45392F", wrap=True,
                    ),
                    {"type": "box", "layout": "horizontal", "paddingAll": "10px",
                     "cornerRadius": "md", "backgroundColor": "#FFF8EF", "contents": [
                        text("可運回包裹", size="sm", color="#635449"),
                        text(f"{count} 件／{weight:.2f} kg", size="sm", align="end",
                             weight="bold", color="#7C3D16"),
                     ]},
                    text("請選擇寄送方式，或先延後運回。", size="sm", color="#65594D", wrap=True),
                ],
            },
            "footer": {"type": "box", "layout": "vertical", "spacing": "sm", "contents": buttons},
        },
    }


def candidate_for(cursor, name, visible_ids, test_user=""):
    if not visible_ids:
        return None, "客戶已不在目前清單，請更新名單"
    cursor.execute("""
        SELECT member_id, customer_name, line_user_id FROM members
        WHERE LOWER(TRIM(customer_name)) = LOWER(TRIM(%s)) LIMIT 2
    """, (name,))
    members = cursor.fetchall()
    if not members:
        return None, "查無會員"
    if len(members) != 1:
        return None, "會員姓名重複，請先確認綁定"
    member = members[0]
    if member["customer_name"].strip().lower() != name.strip().lower():
        return None, "訂單姓名與會員綁定不符"
    line_id = str(member["line_user_id"] or "")
    if not re.fullmatch(r"U[0-9a-fA-F]{32}", line_id):
        return None, "尚未綁定 LINE"
    if test_user and line_id != test_user:
        return None, "測試模式僅發送給指定帳號"
    cursor.execute("""
        SELECT member_id FROM members WHERE BINARY line_user_id = BINARY %s LIMIT 2
    """, (line_id,))
    if len(cursor.fetchall()) != 1:
        return None, "LINE 綁定重複，請先確認會員"

    placeholders = ",".join(["%s"] * len(visible_ids))
    cursor.execute(f"""
        SELECT o.order_id, o.weight_kg FROM orders o
        WHERE o.order_id IN ({placeholders})
          AND BINARY o.customer_name = BINARY %s
          AND COALESCE(o.is_arrived, 0) = 1
          AND COALESCE(o.is_returned, 0) = 0
          AND COALESCE(o.order_status, '正常') <> '取消'
          AND NOT EXISTS (
              SELECT 1 FROM customer_return_request_items i
              JOIN customer_return_requests r ON r.request_id = i.request_id
              WHERE i.order_id = o.order_id AND r.status IN ('pending', 'processed')
          )
        ORDER BY o.order_id
    """, (*visible_ids, name))
    orders = cursor.fetchall()
    weights = [max(Decimal("0"), Decimal(str(row["weight_kg"] or 0))) for row in orders]
    count = sum(weight > 0 for weight in weights)
    if not count:
        return None, "無可申請且已登錄重量的包裹"
    cursor.execute("""
        SELECT 1 FROM orders WHERE LOWER(TRIM(customer_name)) = LOWER(TRIM(%s))
          AND COALESCE(is_arrived, 0) = 0 AND COALESCE(is_returned, 0) = 0
          AND COALESCE(order_status, '正常') <> '取消'
        LIMIT 1
    """, (member["customer_name"],))
    all_arrived = cursor.fetchone() is None
    ids = [int(row["order_id"]) for row in orders]
    weight = sum(weights)
    # One notification per member and exact package set. Retried requests keep the same LINE payload.
    key = hashlib.sha256(json.dumps([member["member_id"], line_id, ids]).encode()).hexdigest()
    # A status/weight change between the preview and the send requires a new preview.
    revision = hashlib.sha256(json.dumps([key, count, str(weight), all_arrived]).encode()).hexdigest()
    return {
        "member_id": member["member_id"], "line_user_id": line_id,
        "name": name, "order_ids": ids, "key": key, "revision": revision,
        "count": count, "weight": weight, "all_arrived": all_arrived,
    }, None


def existing_notice(cursor, key, lock=False):
    query = """
        SELECT notice_id, order_ids, message_json, line_user_id, sent_at,
               TIMESTAMPDIFF(SECOND, created_at, CURRENT_TIMESTAMP) AS age_seconds
        FROM shipping_line_notices WHERE snapshot_key = %s
    """
    cursor.execute(query + (" FOR UPDATE" if lock else ""), (key,))
    return cursor.fetchone()


def preview_entry(cursor, name, ids, test_user):
    candidate, error = candidate_for(cursor, name, ids, test_user)
    if error:
        return {"name": name, "status": error}
    notice = existing_notice(cursor, candidate["key"])
    status = None
    if notice and notice["sent_at"]:
        status = "同一批包裹已發送"
    elif notice and notice["age_seconds"] >= 23 * 3600:
        status = "之前的發送結果未確認，請到 LINE 聊天室核對"
    return {
        "name": name, "status": status,
        "title": title_for(candidate["all_arrived"]), "count": candidate["count"],
        "weight": f"{candidate['weight']:.2f}", "revision": candidate["revision"],
    }


def reserve_notice(get_db, name, ids, revision, admin, liff_id, test_user):
    with closing(get_db()) as conn, conn.cursor() as cursor:
        candidate, error = candidate_for(cursor, name, ids, test_user)
        if error:
            raise ValueError(error)
        if candidate["revision"] != revision:
            raise ValueError("包裹狀態或重量已更新，請重新預覽")
        notice_id = str(uuid4())
        card = arrival_card(
            notice_id, liff_id, candidate["count"], candidate["weight"], candidate["all_arrived"]
        )
        cursor.execute("""
            INSERT INTO shipping_line_notices
            (notice_id, snapshot_key, member_id, customer_name, line_user_id, order_ids, message_json, sent_by)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE snapshot_key = snapshot_key
        """, (
            notice_id, candidate["key"], candidate["member_id"], candidate["name"],
            candidate["line_user_id"], json.dumps(candidate["order_ids"]),
            json.dumps(card, ensure_ascii=False), admin,
        ))
        notice = existing_notice(cursor, candidate["key"], lock=True)
        if not notice["sent_at"] and notice["notice_id"] != notice_id:
            pending_card = arrival_card(notice["notice_id"], liff_id, candidate["count"],
                                        candidate["weight"], candidate["all_arrived"])
            if json.loads(notice["message_json"]) != pending_card:
                raise ValueError("上次發送結果未確認，且卡片內容已變更，請先到 LINE 聊天室核對")
        conn.commit()
        return notice


def push_notice(token, notice):
    request = Request(
        PUSH_URL,
        data=json.dumps({"to": notice["line_user_id"], "messages": [json.loads(notice["message_json"])]},
                        ensure_ascii=False).encode(),
        headers={
            "Authorization": "Bearer " + token,
            "Content-Type": "application/json",
            "X-Line-Retry-Key": notice["notice_id"],
        },
        method="POST",
    )
    try:
        with urlopen(request, timeout=8) as response:
            if 200 <= response.status < 300:
                return
            raise ValueError(f"LINE 未接受通知（HTTP {response.status}）")
    except HTTPError as exc:
        with exc:
            if exc.code == 409 and exc.headers.get("x-line-accepted-request-id"):
                return
            if exc.code == 429:
                raise ValueError("LINE 訊息額度或發送速率已達上限，請確認後再試") from None
            if exc.code in (401, 403):
                raise ValueError("LINE 拒絕授權，請確認 Messaging API Channel Access Token") from None
            if exc.code >= 500:
                raise ValueError("LINE 暫時無法確認發送結果，可重新預覽再試") from None
            raise ValueError(f"LINE 未接受通知（HTTP {exc.code}）") from None
    except (URLError, TimeoutError):
        raise ValueError("尚未取得 LINE 發送結果，可重新預覽再試") from None


def record_notice_sent(get_db, notice_id, admin, update_text, fetch_order, audit):
    with closing(get_db()) as conn, conn.cursor() as cursor:
        cursor.execute("""
            SELECT sent_at, order_ids, customer_name FROM shipping_line_notices
            WHERE notice_id = %s FOR UPDATE
        """, (notice_id,))
        notice = cursor.fetchone()
        if notice["sent_at"]:
            return
        ids = json.loads(notice["order_ids"])
        placeholders = ",".join(["%s"] * len(ids))
        cursor.execute(f"""
            SELECT * FROM orders WHERE order_id IN ({placeholders})
                AND BINARY customer_name = BINARY %s
                AND COALESCE(is_returned, 0) = 0 AND COALESCE(is_arrived, 0) = 1
                AND COALESCE(order_status, '正常') <> '取消'
            ORDER BY order_id FOR UPDATE
        """, (*ids, notice["customer_name"]))
        for old in cursor.fetchall():
            updated = update_text(old.get("remarks"), "notify")
            if updated == str(old.get("remarks") or ""):
                continue
            order_id = old["order_id"]
            cursor.execute("UPDATE orders SET remarks = %s WHERE order_id = %s", (updated, order_id))
            audit(cursor, order_id, "UPDATE", admin, old, fetch_order(cursor, order_id))
        cursor.execute("""
            UPDATE shipping_line_notices SET sent_at = CURRENT_TIMESTAMP WHERE notice_id = %s
        """, (notice_id,))
        conn.commit()
