"""제어판 발송 안전장치 검증: 가짜 드라이브 + 가짜 SMTP로 process()를 돌려, 어떤 경우에 회사 메일 서버에 접속하는지 센다.

실행: python3 test_notice_queue.py
- 테스트 항목은 비밀번호가 맞으면 3통 모두 본인 주소(보내는 사람) 하나에게만 (헤더, 실제 전송 대상 둘 다)
- 비밀번호가 틀리면 SMTP 접속 0회
- 대조군: 진짜 항목 + 맞는 비밀번호면 3통 발송 (가짜 서버가 실제로 잡아낸다는 증명)
"""
import copy
import hashlib
import json
import os
import smtplib

os.environ["NOTICE_PASSWORD"] = "pw-정답"
ME = "me@example.com"
os.environ["NOTICE_CONFIG_JSON"] = json.dumps({  # 실제 수신자는 드라이브 설정 파일에만 있음. 검증은 가짜 주소로
    "from": ME, "sender_name": "보내는사람", "signature": "<p>서명</p>",
    "group": {"to": [["", "a1@example.com"], ["", "a2@example.com"]], "cc": [["", "c1@example.com"]]},
    "has": {"to": [["", "b1@example.com"]], "cc": [["", "c2@example.com"]]},
    "choi": {"to": [["", "d1@example.com"]], "cc": []}})
os.environ["POP_USER"], os.environ["POP_PASS"] = "u", "p"

import fx_job  # noqa: E402
import notice_queue as nq  # noqa: E402
import salary_notice  # noqa: E402

SMTP_LOG = []


class FakeSMTP:
    def __init__(self, host, port, timeout=None):
        SMTP_LOG.append(("connect", host, port))

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False

    def ehlo(self):
        pass

    def has_extn(self, x):
        return x == "starttls"

    def starttls(self, context=None):
        pass

    def quit(self):
        pass

    def login(self, u, p):
        SMTP_LOG.append(("login", u))

    def send_message(self, msg, to_addrs=None):
        SMTP_LOG.append(("send", msg["To"], msg["Subject"], tuple(to_addrs or ()), msg["Cc"]))


smtplib.SMTP = FakeSMTP  # 회사 메일 서버 대신 기록만 하는 가짜
smtplib.SMTP_SSL = lambda host, port, timeout=None, context=None: FakeSMTP(host, port, timeout)


class Resp:
    def __init__(self, content=b"", js=None):
        self.content, self._js = content, js

    def raise_for_status(self):
        pass

    def json(self):
        return self._js


class FakeDrive:
    def __init__(self, queue, confirms, cancels=()):
        self.queue, self.confirms, self.cancels = queue, confirms, list(cancels)

    def get(self, url, params=None):
        if url.endswith(nq.QUEUE_ID):
            return Resp(json.dumps(self.queue).encode())
        if "q" in (params or {}):
            if "cancel_" in params["q"]:
                return Resp(js={"files": [{"id": n, "name": n, "createdTime": n} for n in self.cancels]})
            return Resp(js={"files": [{"id": cid, "name": f"confirm_{c['key']}_{c['ts']}.json", "createdTime": cid}
                                      for cid, c in self.confirms.items()]})
        cid = url.rsplit("/", 1)[1]
        return Resp(json.dumps(self.confirms[cid]).encode())

    def patch(self, url, params=None, data=None, headers=None):
        self.queue = json.loads(data)
        return Resp()


def confirm(key, password, ts="1793630000000"):
    return {"key": key, "ts": ts, "hash": hashlib.sha256(f"{password}|{key}|{ts}".encode()).hexdigest()}


MAILS = salary_notice.build(
    {"월": ["2026-09", "2026-10", "2026-11"],
     "EUR": {"월평균": ["97.803116", "93.087456", "90.048853"], "3개월 평균": "93.646475", "급여환율": "94"},
     "USD": {"월평균": ["84.905856", "83.000432", "80.614262"], "3개월 평균": "82.840183", "급여환율": "83"},
     "CNY": {"월평균": ["12.6533", "12.4105", "12.1141"], "3개월 평균": "12.392633", "급여환율": "12.40"}},
    __import__("datetime").date(2026, 11, 2), __import__("datetime").date(2026, 11, 10))


def run(key, test, password, cancel_ts=None, tg=False):
    """tg=True: 제어판 파일 대신 텔레그램 입력(TG_CONFIRM, TG_CANCEL)으로 승인/취소."""
    SMTP_LOG.clear()
    q = {"notices": [{"key": key, "title": key, "created": "-", "status": "pending", "test": test,
                      "summary": [], "mails": copy.deepcopy(MAILS), "history": []}], "processed": []}
    os.environ.pop("TG_CONFIRM", None); os.environ.pop("TG_CANCEL", None)
    if tg:
        import hmac as _h
        os.environ["TG_TOKEN"] = "123:test-token"
        ts = "1793630000000"
        mac = _h.new(b"123:test-token", f"notice|{password}|{key}|{ts}".encode(), hashlib.sha256).hexdigest()
        os.environ["TG_CONFIRM"] = f"{key}|{ts}|{mac}"
        if cancel_ts:
            os.environ["TG_CANCEL"] = f"{key}|{cancel_ts}"
        drive = FakeDrive(q, {}, [])
    else:
        drive = FakeDrive(q, {"c1": confirm(key, password)}, [f"cancel_{key}_{cancel_ts}.json"] if cancel_ts else [])
    fx_job.drive = lambda: drive
    fx_job.mail = lambda *a: None
    nq.process()
    return drive.queue["notices"][0]["status"], [x for x in SMTP_LOG if x[0] == "connect"], [x for x in SMTP_LOG if x[0] == "send"]


cases = [
    ("테스트 항목(test=true, -test) + 맞는 비밀번호", "salary-20261110-test", True, "pw-정답"),
    ("test 표시 없이 이름만 -test + 맞는 비밀번호", "salary-20261110-test", False, "pw-정답"),
    ("test=true 표시만 + 맞는 비밀번호", "salary-20261110", True, "pw-정답"),
    ("진짜 항목 + 틀린 비밀번호", "salary-20261110", False, "pw-오답"),
    ("대조군: 진짜 항목 + 맞는 비밀번호", "salary-20261110", False, "pw-정답"),
]
for name, key, test, pw in cases:
    status, conns, sends = run(key, test, pw)
    print(f"{name:<40} -> 상태 {status:<15} 회사 SMTP 접속 {len(conns)}회, 발송 {len(sends)}통")
    if "대조군" in name:
        assert status == "sent" and len(sends) == 3, "대조군에서 발송이 잡혀야 함"
        for _, to, subj, env, cc in sends:
            print(f"    (가짜 서버가 받은 것) 실제 전송 대상: {', '.join(env)} / 제목: {subj}")
    elif status == "test_ok":
        assert len(sends) == 3
        for _, to, subj, env, cc in sends:
            assert env == (ME,) and to == ME and cc is None and subj.startswith("[테스트]")
            print(f"    (가짜 서버가 받은 것) 실제 전송 대상: {', '.join(env)} / 참조: {cc} / 제목: {subj}")
    else:
        assert not conns and not sends, f"{name}: 발송되면 안 됨"
status, conns, sends = run("salary-20261110", False, "pw-정답", cancel_ts="1793630000500")
print(f"{'진짜 항목 + 맞는 비밀번호 + 승인 취소':<40} -> 상태 {status:<15} 회사 SMTP 접속 {len(conns)}회, 발송 {len(sends)}통")
assert status == "pending" and not conns, "취소한 승인은 발송되면 안 됨"
status, conns, sends = run("salary-20261110", False, "pw-정답", cancel_ts="1793629999000")
assert status == "sent", "승인보다 먼저 한 취소는 새 승인을 막으면 안 됨"
for tgname, key, test, pw, cts, want in [
        ("텔레그램: 진짜 항목 + 틀린 비밀번호", "salary-20261110", False, "pw-오답", None, "wrong_password"),
        ("텔레그램: 테스트 항목 + 맞는 비밀번호", "salary-20261110-test", True, "pw-정답", None, "test_ok"),
        ("텔레그램: 진짜 항목 + 맞는 비밀번호 + 취소", "salary-20261110", False, "pw-정답", "1793630000500", "pending"),
        ("텔레그램: 진짜 항목 + 맞는 비밀번호", "salary-20261110", False, "pw-정답", None, "sent")]:
    status, conns, sends = run(key, test, pw, cancel_ts=cts, tg=True)
    print(f"{tgname:<40} -> 상태 {status:<15} 회사 SMTP 접속 {len(conns)}회, 발송 {len(sends)}통")
    assert status == want, tgname
    if want in ("wrong_password", "pending"):
        assert not conns and not sends
    if want == "test_ok":
        assert all(x[3] == (ME,) for x in sends)
# 공개 입력에 예전 방식 hash(sha256)를 넣어도 통과하면 안 됨
SMTP_LOG.clear()
c = confirm("salary-20261110", "pw-정답")
os.environ["TG_CONFIRM"] = f"{c['key']}|{c['ts']}|{c['hash']}"
q = {"notices": [{"key": "salary-20261110", "title": "x", "created": "-", "status": "pending", "test": False,
                  "summary": [], "mails": copy.deepcopy(MAILS), "history": []}], "processed": []}
drive = FakeDrive(q, {}, []); fx_job.drive = lambda: drive; nq.process()
assert drive.queue["notices"][0]["status"] == "wrong_password" and not SMTP_LOG, "텔레그램 입력은 봇 토큰 HMAC만 인정"
print("텔레그램 입력에 sha256 hash를 넣으면 거부 (봇 토큰 HMAC만 인정)")
os.environ.pop("TG_CONFIRM", None); os.environ.pop("TG_CANCEL", None); os.environ.pop("TG_TOKEN", None)
# 제어판과 텔레그램 양쪽에서 승인해도 한 번만 발송 (같은 실행 안에서도, 다음 실행에서도)
import hmac as _h2
SMTP_LOG.clear()
os.environ["TG_TOKEN"] = "123:test-token"
_k, _ts = "salary-20261110", "1793630000900"
os.environ["TG_CONFIRM"] = f"{_k}|{_ts}|" + _h2.new(b"123:test-token", f"notice|pw-정답|{_k}|{_ts}".encode(), hashlib.sha256).hexdigest()
q = {"notices": [{"key": _k, "title": "x", "created": "-", "status": "pending", "test": False,
                  "summary": [], "mails": copy.deepcopy(MAILS), "history": []}], "processed": []}
drive = FakeDrive(q, {"c1": confirm(_k, "pw-정답")}, []); fx_job.drive = lambda: drive; nq.process()
n1 = len([x for x in SMTP_LOG if x[0] == "send"])
drive.confirms = {"c2": confirm(_k, "pw-정답", ts="1793630001000")}; nq.process()  # 다음 실행: 늦게 들어온 승인
n2 = len([x for x in SMTP_LOG if x[0] == "send"])
assert n1 == 3 and n2 == 3 and drive.queue["notices"][0]["status"] == "sent", (n1, n2)
print("제어판 + 텔레그램 동시 승인, 발송 뒤 또 승인 -> 3통만 발송 (중복 없음)")
os.environ.pop("TG_CONFIRM", None); os.environ.pop("TG_TOKEN", None)
# 중간에 끊겨도 보낸 통은 기록되고, 다시 승인하면 안 보낸 통만 보냄
import salary_notice as _sn
_orig = _sn._send_company
calls = {"n": 0}
def _flaky(m, test=False):
    calls["n"] += 1
    if calls["n"] == 2:
        raise TimeoutError("timed out")
    return _orig(m, test)
_sn._send_company = _flaky
SMTP_LOG.clear()
q = {"notices": [{"key": "salary-20261110", "title": "x", "created": "-", "status": "pending", "test": False,
                  "summary": [], "mails": copy.deepcopy(MAILS), "history": []}], "processed": []}
drive = FakeDrive(q, {"c1": confirm("salary-20261110", "pw-정답")}, []); fx_job.drive = lambda: drive; nq.process()
n0 = drive.queue["notices"][0]
assert n0["status"] == "retry" and n0["sent_idx"] == [0] and len([x for x in SMTP_LOG if x[0] == "send"]) == 1
SMTP_LOG.clear()
drive2 = FakeDrive(drive.queue, {}, []); fx_job.drive = lambda: drive2; nq.process()  # 새 승인 없이 다음 실행
n1 = drive2.queue["notices"][0]
assert n1["status"] == "sent" and n1["sent_idx"] == [0, 1, 2] and len([x for x in SMTP_LOG if x[0] == "send"]) == 2
print("발송 중 끊김: 1통 보낸 뒤 오류 -> 다음 실행 때 자동 재시도로 나머지 2통만 발송 (중복 없음)")
# 재시도 대기 중 취소하면 멈춤
calls["n"] = 0
_sn._send_company = lambda m, test=False: (_ for _ in ()).throw(TimeoutError("timed out"))
SMTP_LOG.clear()
q = {"notices": [{"key": "salary-20261110", "title": "x", "created": "-", "status": "pending", "test": False,
                  "summary": [], "mails": copy.deepcopy(MAILS), "history": []}], "processed": []}
drive3 = FakeDrive(q, {"c1": confirm("salary-20261110", "pw-정답")}, []); fx_job.drive = lambda: drive3; nq.process()
assert drive3.queue["notices"][0]["status"] == "retry"
import time as _t
drive4 = FakeDrive(drive3.queue, {}, [f"cancel_salary-20261110_{int(_t.time()*1000)+5000}.json"]); fx_job.drive = lambda: drive4; nq.process()
assert drive4.queue["notices"][0]["status"] == "pending"
# 계속 실패하면 6번째에 error로 끝
q5 = copy.deepcopy(drive3.queue)
for _ in range(20):
    d = FakeDrive(q5, {}, []); fx_job.drive = lambda: d; nq.process(); q5 = d.queue
assert q5["notices"][0]["status"] == "error" and q5["notices"][0]["retries"] == nq.RETRY_MAX
print("재시도 중 취소하면 멈춤, 계속 실패하면 약 1시간 뒤 error로 끝")
_sn._send_company = _orig
print("모든 검증 통과: 테스트는 본인 주소로만, 틀린 비밀번호는 서버 접속 없음, 진짜 항목만 원래 수신자에게")
