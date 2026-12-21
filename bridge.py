"""네이버·다음 받은편지함의 새 메일을 Gmail 받은편지함에 원본 그대로 넣는다.

- 원본 메일은 지우거나 옮기지 않는다. Gmail로 옮긴 메일만 원본에서 읽음 표시한다.
- 이미 옮긴 메일은 state.json(계정별 UIDVALIDITY, 마지막 UID)으로 기억한다.
- 한 번 더 막기: Gmail 전체보관함에 같은 Message-ID가 있으면 넣지 않는다.
- 첫 실행은 기준점만 잡고 옛 메일은 옮기지 않는다(BACKFILL_DAYS로 바꿀 수 있음).
- 공개 저장소라 로그가 누구에게나 보이므로 제목·주소는 절대 출력하지 않는다.
"""
import datetime
import imaplib
import json
import os
import re
import sys
import time

# 일시적인 접속 문제(시간 초과 · 연결 끊김). 한 번 더 해 보고, 그래도 안 되면 경고만 남긴다.
# 로그인 거부(imaplib.IMAP4.error)는 여기 들지 않으므로 그대로 실패로 알린다.
TRANSIENT = (TimeoutError, ConnectionError, OSError, imaplib.IMAP4.abort)
RETRY_WAIT = 30  # 초

STATE_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "state.json")
MAX_PER_RUN = 50  # 한 번에 너무 많이 옮기지 않게

SOURCES = [
    {"key": "naver", "host": "imap.naver.com", "user_env": "NAVER_USER",
     "pass_env": "NAVER_APP_PASSWORD", "label": "Naver"},
    {"key": "daum", "host": "imap.daum.net", "user_env": "DAUM_USER",
     "pass_env": "DAUM_APP_PASSWORD", "label": "Daum"},
]


def load_state():
    try:
        with open(STATE_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def save_state(state):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2, sort_keys=True)
        f.write("\n")


def login(host, user, password):
    """접속이 시간 초과 등으로 끊기면 RETRY_WAIT 초 뒤 한 번 더 시도한다."""
    try:
        return _login_once(host, user, password)
    except TRANSIENT as e:
        print("[%s] 접속 재시도: %s" % (host, type(e).__name__))
        time.sleep(RETRY_WAIT)
        return _login_once(host, user, password)


def _login_once(host, user, password):
    conn = imaplib.IMAP4_SSL(host, 993, timeout=60)
    try:
        conn.login(user, password)
        return conn
    except imaplib.IMAP4.error:
        conn.logout()
        # 아이디에 @가 붙어 실패하면 앞부분만으로 한 번 더
        if "@" in user:
            conn = imaplib.IMAP4_SSL(host, 993, timeout=60)
            conn.login(user.split("@", 1)[0], password)
            return conn
        raise


def find_all_mail(gmail):
    """Gmail 전체보관함 폴더 이름 찾기(언어 설정에 따라 이름이 달라서 \\All 표시로 찾음)."""
    typ, data = gmail.list()
    for raw in data or []:
        line = raw.decode("utf-8", "replace") if isinstance(raw, bytes) else str(raw)
        if "\\All" in line:
            m = re.search(r'"([^"]+)"\s*$', line) or re.search(r"(\S+)\s*$", line)
            if m:
                return m.group(1)
    return None


def already_in_gmail(gmail, all_mail, message_id):
    if not (all_mail and message_id):
        return False
    mid = message_id.strip().strip("<>").replace('"', "")
    if not mid:
        return False
    gmail.select('"%s"' % all_mail, readonly=True)
    typ, data = gmail.uid("SEARCH", "X-GM-RAW", '"rfc822msgid:%s"' % mid)
    return typ == "OK" and bool(data and data[0] and data[0].split())


def header_message_id(raw):
    head = raw.split(b"\r\n\r\n", 1)[0].split(b"\n\n", 1)[0]
    m = re.search(rb"^message-id:\s*(.+?)\s*$", head, re.I | re.M)
    return m.group(1).decode("ascii", "replace") if m else ""


def add_label(gmail, append_resp, label):
    """APPEND 응답의 APPENDUID로 방금 넣은 메일에 라벨을 붙인다(실패해도 무시)."""
    try:
        text = b" ".join(x for x in append_resp if isinstance(x, bytes)).decode()
        m = re.search(r"APPENDUID \d+ (\d+)", text)
        if not m:
            return
        gmail.select("INBOX")
        gmail.uid("STORE", m.group(1), "+X-GM-LABELS", "(%s)" % label)
    except Exception:  # 라벨은 덤이라 실패해도 메일은 이미 들어가 있음
        pass


def mark_seen(conn, uid):
    """원본 메일함에서 읽음 표시만 한다(실패해도 무시)."""
    try:
        conn.uid("STORE", str(uid), "+FLAGS", "(\\Seen)")
    except Exception:
        pass


def sync_source(src, state, gmail, all_mail, backfill_days):
    user = os.environ.get(src["user_env"], "").strip()
    password = os.environ.get(src["pass_env"], "").replace(" ", "").strip()
    if not user or not password:
        print("[%s] 비밀값 없음, 건너뜀" % src["key"])
        return 0

    conn = login(src["host"], user, password)
    try:
        typ, _ = conn.select("INBOX")  # 읽음 표시를 하려고 쓰기 가능으로 연다
        if typ != "OK":
            raise RuntimeError("INBOX 열기 실패")
        uidvalidity = int(re.search(rb"\d+", conn.response("UIDVALIDITY")[1][0]).group())

        st = state.get(src["key"])
        typ, data = conn.uid("SEARCH", None, "ALL")
        uids = [int(u) for u in (data[0] or b"").split()]
        max_uid = max(uids) if uids else 0

        if not st or st.get("uidvalidity") != uidvalidity:
            # 첫 실행(또는 메일함이 재구성됨): 기준점만 잡는다
            if backfill_days > 0:
                since = (datetime.date.today() - datetime.timedelta(days=backfill_days)).strftime("%d-%b-%Y")
                typ, data = conn.uid("SEARCH", None, "SINCE", since)
                todo = sorted(int(u) for u in (data[0] or b"").split())
                st = {"uidvalidity": uidvalidity, "last_uid": (min(todo) - 1) if todo else max_uid}
            else:
                state[src["key"]] = {"uidvalidity": uidvalidity, "last_uid": max_uid}
                print("[%s] 첫 실행: 기준점만 저장(옛 메일 %d통은 옮기지 않음)" % (src["key"], len(uids)))
                return 0

        new = sorted(u for u in uids if u > st["last_uid"])[:MAX_PER_RUN]
        moved = skipped = 0
        for uid in new:
            typ, data = conn.uid("FETCH", str(uid), "(INTERNALDATE BODY.PEEK[])")
            raw = None
            idate = None
            for part in data or []:
                if isinstance(part, tuple):
                    raw = part[1]
                    idate = imaplib.Internaldate2tuple(part[0])
            if raw is None:
                # 서버에서 이미 지워진 메일 등: 건너뛰고 다음으로
                st["last_uid"] = uid
                continue

            if already_in_gmail(gmail, all_mail, header_message_id(raw)):
                skipped += 1
            else:
                when = imaplib.Time2Internaldate(idate) if idate else None
                typ, resp = gmail.append("INBOX", None, when, raw)
                if typ != "OK":
                    raise RuntimeError("Gmail에 넣기 실패")
                add_label(gmail, resp, src["label"])
                moved += 1
            mark_seen(conn, uid)  # 옮긴 메일(또는 이미 Gmail에 있던 메일)은 원본에서 읽음 표시
            st["last_uid"] = uid
            state[src["key"]] = st
            save_state(state)  # 한 통마다 저장: 중간에 멈춰도 중복이 안 생김

        state[src["key"]] = st
        print("[%s] 새 메일 %d통 옮김, 이미 있던 %d통 건너뜀" % (src["key"], moved, skipped))
        return moved
    finally:
        try:
            conn.logout()
        except Exception:
            pass


def main():
    backfill_days = int(os.environ.get("BACKFILL_DAYS", "0") or 0)
    gmail_user = os.environ["GMAIL_USER"].strip()
    gmail_pass = os.environ["GMAIL_APP_PASSWORD"].replace(" ", "").strip()

    state = load_state()
    try:
        gmail = login("imap.gmail.com", gmail_user, gmail_pass)
    except TRANSIENT as e:
        # 재시도까지 안 되면 이번 회차만 건너뛴다(다음 회차가 이어서 옮김).
        print("::warning::[gmail] 접속 안 됨, 이번 회차 건너뜀: %s" % type(e).__name__)
        return
    for label in {s["label"] for s in SOURCES}:
        try:
            gmail.create(label)  # 이미 있으면 오류가 나도 괜찮음
        except Exception:
            pass
    all_mail = find_all_mail(gmail)

    failed = []
    for src in SOURCES:
        try:
            sync_source(src, state, gmail, all_mail, backfill_days)
        except TRANSIENT as e:
            # 일시적 접속 문제: 실패로 치지 않는다. 옮긴 만큼은 state 에 저장돼 있어 다음 회차가 이어서 옮김.
            print("::warning::[%s] 접속 문제로 이번 회차 건너뜀: %s" % (src["key"], type(e).__name__))
        except Exception as e:  # 한 계정이 실패해도 다른 계정은 계속
            # 공개 로그라 오류 종류만 남김
            print("[%s] 실패: %s %s" % (src["key"], type(e).__name__, str(e)[:150]))
            failed.append(src["key"])
    save_state(state)
    try:
        gmail.logout()
    except Exception:
        pass
    if failed:
        sys.exit(1)


if __name__ == "__main__":
    main()
