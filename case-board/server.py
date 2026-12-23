# -*- coding: utf-8 -*-
"""사건 현황판 서버.

메인 컴퓨터에서 실행하면 사무실의 다른 컴퓨터들이 인터넷 창(크롬/엣지)으로
http://메인컴퓨터주소:8080 에 접속해 같은 사건 현황판을 보고 수정할 수 있습니다.

- 파이썬 기본 기능만 사용합니다. (추가 설치 없음)
- 데이터: 프로그램 폴더 안 data/cases.json, 매일 data/backups 에 백업
- 기존 '사건일정표.xlsx'(1월~12월 시트)를 불러올 수 있고,
  월별 사건일정표를 엑셀에서 열 수 있는 CSV 파일로 내보낼 수 있습니다.
"""

import argparse
import csv
import io
import json
import os
import re
import shutil
import socket
import sys
import threading
import time
import uuid
import zipfile
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 사건 진행 단계 (순서대로)
STAGES = ["card", "drafting", "saved", "paid", "ready", "filed"]
STAGE_NAMES = {
    "card": "카드접수", "drafting": "서류작성", "saved": "저장완료",
    "paid": "잔금완료", "ready": "접수대기", "filed": "접수완료",
}
FILE_ROLES = ("clerk", "admin")  # 접수완료 처리를 할 수 있는 역할
TEXT_FIELDS = ["date", "time", "client", "address", "registry", "sales", "inside",
               "cancel", "note", "receiptNo"]

lock = threading.Lock()
state = {"rev": 0, "cases": [], "staff": {"sales": [], "inside": [], "clerk": []},
         "settings": {"deadline": "18:00"}}
paths = {}


def now_iso():
    return datetime.now().isoformat(timespec="seconds")


# ---------------------------------------------------------------- 저장
def load():
    if os.path.exists(paths["data"]):
        with open(paths["data"], "r", encoding="utf-8") as f:
            data = json.load(f)
        for key in ("rev", "cases", "staff", "settings"):
            if key in data:
                state[key] = data[key]
    save()  # 켤 때 지난달 접수완료 사건 정리


def archived(month):
    p = os.path.join(os.path.dirname(paths["data"]), "archive", month + ".json")
    if not os.path.exists(p):
        return []
    with open(p, "r", encoding="utf-8") as f:
        return json.load(f)


def archive_old():
    """지난달 이전에 접수완료된 사건은 data/archive/년-월.json 으로 옮겨 현황판을 가볍게 유지합니다.
    접수완료가 안 된 지난 사건은 놓치지 않도록 그대로 남겨 둡니다."""
    month_start = date.today().isoformat()[:8] + "01"
    old = [c for c in state["cases"] if c.get("stage") == "filed" and c.get("date") and c["date"] < month_start]
    if not old:
        return
    folder = os.path.join(os.path.dirname(paths["data"]), "archive")
    os.makedirs(folder, exist_ok=True)
    by_month = {}
    for c in old:
        by_month.setdefault(c["date"][:7], []).append(c)
    for month, cases in by_month.items():
        p = os.path.join(folder, month + ".json")
        kept = []
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                kept = json.load(f)
        ids = {c["id"] for c in kept}
        kept += [c for c in cases if c["id"] not in ids]
        with open(p + ".tmp", "w", encoding="utf-8") as f:
            json.dump(kept, f, ensure_ascii=False, separators=(",", ":"))
        os.replace(p + ".tmp", p)
    moved = {c["id"] for c in old}
    state["cases"] = [c for c in state["cases"] if c["id"] not in moved]
    state["rev"] += 1


def save():
    """임시 파일에 먼저 쓴 뒤 바꿔치기해서, 저장 중 꺼져도 파일이 깨지지 않게 합니다."""
    if paths.get("archived_on") != date.today().isoformat():
        paths["archived_on"] = date.today().isoformat()
        archive_old()
    os.makedirs(os.path.dirname(paths["data"]), exist_ok=True)
    tmp = paths["data"] + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, separators=(",", ":"))
    os.replace(tmp, paths["data"])
    folder = paths["backups"]
    os.makedirs(folder, exist_ok=True)
    target = os.path.join(folder, "cases-" + date.today().isoformat() + ".json")
    if not os.path.exists(target):
        shutil.copyfile(paths["data"], target)
        cutoff = time.time() - 90 * 86400
        for name in os.listdir(folder):
            p = os.path.join(folder, name)
            if name.startswith("cases-") and os.path.getmtime(p) < cutoff:
                os.remove(p)


# ---------------------------------------------------------------- 사건 정리
def clean_items(items):
    out = []
    for it in items or []:
        row = {k: str(it.get(k, "") or "").strip()[:200] for k in ("kind", "holder", "obligor")}
        if any(row.values()):
            out.append(row)
    return out


def apply_fields(body, case):
    for key in TEXT_FIELDS:
        if key in body:
            v = body[key]
            case[key] = ("" if v is None else str(v)).strip()[:1000]
    if "items" in body:
        case["items"] = clean_items(body["items"])
    if case.get("date") and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", case["date"]):
        raise ValueError("진행일 형식이 올바르지 않습니다.")
    if not case.get("client"):
        raise ValueError("의뢰인을 입력해 주세요.")


def change_stage(case, stage, by, role):
    if stage not in STAGES:
        raise ValueError("알 수 없는 단계입니다.")
    old = case.get("stage")
    if stage == old:
        return
    if (stage == "filed" or old == "filed") and role not in FILE_ROLES:
        raise PermissionError("접수완료 처리는 접수사무원만 할 수 있습니다.")
    case["stage"] = stage
    case.setdefault("history", []).append({"stage": stage, "at": now_iso(), "by": by})
    case["history"] = case["history"][-30:]


def snapshot():
    return {"rev": state["rev"], "cases": state["cases"], "staff": state["staff"],
            "settings": state["settings"]}


# ---------------------------------------------------------------- 엑셀 불러오기
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def read_xlsx(data):
    """xlsx 파일을 시트별 {(행, 열문자): 값} 으로 읽습니다. 수식 칸은 건너뜁니다."""
    z = zipfile.ZipFile(io.BytesIO(data))
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall(NS + "si"):
            parts = [t.text or "" for t in si.findall(NS + "t")]
            parts += [t.text or "" for r in si.findall(NS + "r") for t in r.findall(NS + "t")]
            shared.append("".join(parts))
    rels = {}
    for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
        target = rel.get("Target")
        target = target.lstrip("/") if target.startswith("/") else "xl/" + target
        rels[rel.get("Id")] = target
    sheets = []
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    for sh in wb.find(NS + "sheets"):
        target = rels.get(sh.get(RNS + "id"))
        if not target or target not in z.namelist():
            continue
        cells = {}
        root = ET.fromstring(z.read(target))
        for c in root.iter(NS + "c"):
            if c.find(NS + "f") is not None:
                continue
            m = re.match(r"([A-Z]+)(\d+)", c.get("r", ""))
            if not m:
                continue
            t = c.get("t")
            v = c.find(NS + "v")
            if t == "s" and v is not None:
                val = shared[int(v.text)]
            elif t == "inlineStr":
                val = "".join(x.text or "" for x in c.iter(NS + "t"))
            elif v is not None and v.text is not None:
                if t in ("str", "e", "b"):
                    val = v.text
                else:
                    f = float(v.text)
                    val = int(f) if f.is_integer() else f
            else:
                continue
            cells[(int(m.group(2)), m.group(1))] = val
        sheets.append((sh.get("name", "").strip(), cells))
    return sheets


def excel_time(v):
    if isinstance(v, float) and 0 < v < 1:
        minutes = round(v * 24 * 60)
        h, m = divmod(minutes, 60)
        return f"{h}시" + (f"{m}분" if m else "")
    return str(v).strip()


def text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s{2,}", "  ", str(v)).strip()


def parse_schedule(sheets, default_year):
    """사건일정표 형식(3행 제목, 4행부터 사건)을 사건 목록으로 바꿉니다."""
    cases = []
    for name, cells in sheets:
        title = text(cells.get((1, "G"), "")) + " " + name
        ym = re.search(r"(\d{4})\s*년", title)
        year = int(ym.group(1)) if ym else default_year
        mm = re.search(r"(\d{1,2})\s*월", name) or re.search(r"\((\d{1,2})\s*월\)", title)
        sheet_month = int(mm.group(1)) if mm else None
        if text(cells.get((3, "C"), "")).replace(" ", "") != "의뢰인":
            continue  # 사건일정표 형식이 아닌 시트
        rows = sorted({r for r, _ in cells if r >= 4})
        current, last_date = None, ""
        for r in rows:
            get = lambda col: cells.get((r, col))
            a = get("A")
            if isinstance(a, (int, float)) and not isinstance(a, bool):
                b = get("B")
                d = last_date
                if isinstance(b, str):
                    m = re.match(r"\s*(\d{1,2})\s*[/.\-]\s*(\d{1,2})", b)
                    if m:
                        d = f"{year}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
                elif isinstance(b, (int, float)) and b > 30000:
                    d = (date(1899, 12, 30) + timedelta(days=int(b))).isoformat()
                if not d and sheet_month:
                    d = f"{year}-{sheet_month:02d}-01"
                last_date = d
                client = text(get("C"))
                if not client and not text(get("D")):
                    current = None
                    continue
                current = {
                    "date": d, "time": excel_time(get("L")) if get("L") is not None else "",
                    "client": client or text(get("E")) or "(의뢰인 미기재)",
                    "address": text(get("G")), "registry": text(get("H")),
                    "sales": text(get("I")), "inside": "",
                    "note": text(get("J")), "cancel": text(get("K")), "receiptNo": "",
                    "items": clean_items([{"kind": text(get("D")), "holder": text(get("E")),
                                           "obligor": text(get("F"))}]),
                    "source": name,
                }
                cases.append(current)
            elif current is not None and (get("D") is not None or get("E") is not None or get("F") is not None):
                current["items"] += clean_items([{"kind": text(get("D")), "holder": text(get("E")),
                                                  "obligor": text(get("F"))}])
                if get("K") is not None and not current["cancel"]:
                    current["cancel"] = text(get("K"))
                if get("J") is not None and not current["note"]:
                    current["note"] = text(get("J"))
            else:
                current = None if a is not None else current
    return cases


def case_key(c):
    return "|".join([c.get("date", ""), c.get("client", ""), re.sub(r"\s+", "", c.get("address", ""))])


def import_cases(parsed, by):
    today = date.today().isoformat()
    month_start = today[:8] + "01"
    existing = {case_key(c) for c in state["cases"]}
    added = skipped = old = 0
    for c in parsed:
        if c["date"] and c["date"] < month_start:  # 지난달 이전 사건은 불러오지 않음
            old += 1
            continue
        if case_key(c) in existing:  # 이미 프로그램에 있는 사건 (같은 파일 안의 비슷한 건은 모두 넣음)
            skipped += 1
            continue
        if c["date"] and c["date"] < today:
            stage = "filed"
        elif "서류완" in c["time"]:
            stage = "saved"
        else:
            stage = "drafting"
        c.update({
            "id": uuid.uuid4().hex[:12], "stage": stage, "createdAt": now_iso(),
            "updatedAt": now_iso(), "updatedBy": by,
            "history": [{"stage": stage, "at": now_iso(), "by": (by or "") + " (엑셀 불러오기)"}],
        })
        state["cases"].append(c)
        added += 1
    return added, skipped, old


# ---------------------------------------------------------------- CSV 내보내기
def export_csv(month):
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow([f"{month[:4]}년 사건일정표 ({int(month[5:7])}월)"])
    w.writerow(["순번", "진행일", "의뢰인", "사건명", "등기권리자", "등기의무자", "물건지주소",
                "등기소", "수임자", "신말서류수령", "말소", "시간", "내근담당", "진행단계", "접수번호"])
    live = [c for c in state["cases"] if c.get("date", "").startswith(month)]
    ids = {c["id"] for c in live}
    cases = sorted(live + [c for c in archived(month) if c["id"] not in ids],
                   key=lambda c: (c["date"], time_key(c.get("time", "")), c.get("client", "")))
    seq, last = 0, None
    for c in cases:
        seq = seq + 1 if c["date"] == last else 1
        last = c["date"]
        items = c.get("items") or [{}]
        first = items[0]
        m, d = int(c["date"][5:7]), int(c["date"][8:10])
        w.writerow([seq, f"{m}/{d}", c.get("client", ""), first.get("kind", ""), first.get("holder", ""),
                    first.get("obligor", ""), c.get("address", ""), c.get("registry", ""), c.get("sales", ""),
                    c.get("note", ""), c.get("cancel", ""), c.get("time", ""), c.get("inside", ""),
                    STAGE_NAMES.get(c.get("stage"), ""), c.get("receiptNo", "")])
        for it in items[1:]:
            w.writerow(["", "", "", it.get("kind", ""), it.get("holder", ""), it.get("obligor", "")])
    return ("\ufeff" + out.getvalue()).encode("utf-8")


def time_key(t):
    m = re.search(r"(\d{1,2})\s*시(?:\s*(\d{1,2})\s*분)?", t or "")
    if not m:
        return 9999
    h = int(m.group(1))
    if h <= 8:
        h += 12  # 1시~8시는 오후로 봅니다
    return h * 60 + int(m.group(2) or 0)


# ---------------------------------------------------------------- 웹 서버
class Handler(BaseHTTPRequestHandler):
    server_version = "CaseBoard/1.0"

    def log_message(self, fmt, *args):
        pass

    def send_bytes(self, code, body, ctype, extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def send_json(self, code, obj):
        self.send_bytes(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                        "application/json; charset=utf-8")

    def read_raw(self, limit):
        length = int(self.headers.get("Content-Length") or 0)
        if length > limit:
            raise ValueError("파일이나 내용이 너무 큽니다.")
        return self.rfile.read(length) if length else b""

    def read_body(self):
        raw = self.read_raw(2_000_000)
        return json.loads(raw.decode("utf-8") or "{}")

    def who(self, body=None):
        by = (body or {}).get("by") or ""
        role = (body or {}).get("role") or ""
        return str(by)[:40], str(role)

    def do_GET(self):
        url = urlparse(self.path)
        q = parse_qs(url.query)
        if url.path in ("/", "/index.html"):
            with open(os.path.join(BASE_DIR, "index.html"), "rb") as f:
                return self.send_bytes(200, f.read(), "text/html; charset=utf-8")
        if url.path == "/api/state":
            with lock:
                if q.get("rev", [""])[0] == str(state["rev"]):
                    return self.send_json(200, {"rev": state["rev"], "same": True})
                return self.send_json(200, snapshot())
        if url.path == "/api/archive":
            month = q.get("month", [""])[0]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                return self.send_json(400, {"error": "월 형식이 올바르지 않습니다."})
            return self.send_json(200, {"cases": archived(month)})
        if url.path == "/api/export.csv":
            month = q.get("month", [date.today().strftime("%Y-%m")])[0]
            if not re.fullmatch(r"\d{4}-\d{2}", month):
                return self.send_json(400, {"error": "월 형식이 올바르지 않습니다."})
            with lock:
                body = export_csv(month)
            name = f"사건일정표_{month}.csv"
            return self.send_bytes(200, body, "text/csv; charset=utf-8",
                                   {"Content-Disposition": "attachment; filename*=UTF-8''" + quote(name)})
        self.send_json(404, {"error": "없는 주소입니다."})

    def do_POST(self):
        url = urlparse(self.path)
        try:
            if url.path == "/api/import":
                raw = self.read_raw(50_000_000)
                q = parse_qs(url.query)
                by = q.get("by", [""])[0][:40]
                try:
                    parsed = parse_schedule(read_xlsx(raw), date.today().year)
                except (zipfile.BadZipFile, KeyError, ET.ParseError):
                    raise ValueError("엑셀(xlsx) 파일을 읽지 못했습니다. 한셀/엑셀에서 'xlsx' 형식으로 저장한 파일인지 확인하세요.")
                with lock:
                    added, skipped, old = import_cases(parsed, by)
                    state["rev"] += 1
                    save()
                    return self.send_json(200, {"added": added, "skipped": skipped, "old": old, **snapshot()})
            body = self.read_body()
            by, role = self.who(body)
            with lock:
                if url.path == "/api/cases":
                    case = {"id": uuid.uuid4().hex[:12], "createdAt": now_iso(), "items": [],
                            "history": [], "stage": "card"}
                    apply_fields(body, case)
                    case["history"].append({"stage": "card", "at": now_iso(), "by": by})
                    if body.get("stage") and body["stage"] != "card":
                        change_stage(case, body["stage"], by, role)
                    case["updatedAt"], case["updatedBy"] = now_iso(), by
                    state["cases"].append(case)
                elif url.path == "/api/staff":
                    staff = body.get("staff") or {}
                    for key in ("sales", "inside", "clerk"):
                        names = [str(n).strip()[:20] for n in staff.get(key, [])]
                        state["staff"][key] = [n for i, n in enumerate(names) if n and n not in names[:i]]
                    if re.fullmatch(r"\d{1,2}:\d{2}", str(body.get("deadline", ""))):
                        state["settings"]["deadline"] = body["deadline"]
                else:
                    return self.send_json(404, {"error": "없는 주소입니다."})
                state["rev"] += 1
                save()
                self.send_json(200, snapshot())
        except PermissionError as e:
            self.send_json(403, {"error": str(e)})
        except ValueError as e:
            self.send_json(400, {"error": str(e)})

    def do_PUT(self):
        url = urlparse(self.path)
        if not url.path.startswith("/api/cases/"):
            return self.send_json(404, {"error": "없는 주소입니다."})
        case_id = url.path.rsplit("/", 1)[-1]
        try:
            body = self.read_body()
            by, role = self.who(body)
            with lock:
                case = next((c for c in state["cases"] if c["id"] == case_id), None)
                if case is None:
                    return self.send_json(404, {"error": "다른 사람이 이 사건을 삭제했어요.", **snapshot()})
                base = body.get("base")
                if base and base != case.get("updatedAt"):
                    return self.send_json(409, {"error": "다른 사람이 방금 이 사건을 수정했어요. 최신 내용으로 다시 불러옵니다.", **snapshot()})
                updated = json.loads(json.dumps(case))
                apply_fields(body, updated)
                if body.get("stage"):
                    change_stage(updated, body["stage"], by, role)
                updated["updatedAt"], updated["updatedBy"] = now_iso(), by
                case.clear()
                case.update(updated)
                state["rev"] += 1
                save()
                self.send_json(200, snapshot())
        except PermissionError as e:
            self.send_json(403, {"error": str(e)})
        except ValueError as e:
            self.send_json(400, {"error": str(e)})

    def do_DELETE(self):
        url = urlparse(self.path)
        if not url.path.startswith("/api/cases/"):
            return self.send_json(404, {"error": "없는 주소입니다."})
        case_id = url.path.rsplit("/", 1)[-1]
        with lock:
            case = next((c for c in state["cases"] if c["id"] == case_id), None)
            role = parse_qs(url.query).get("role", [""])[0]
            if case and case.get("stage") == "filed" and role not in FILE_ROLES:
                return self.send_json(403, {"error": "접수완료된 사건은 접수사무원만 삭제할 수 있습니다."})
            state["cases"] = [c for c in state["cases"] if c["id"] != case_id]
            state["rev"] += 1
            save()
            self.send_json(200, snapshot())


def local_addresses():
    addrs = set()
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))
        addrs.add(s.getsockname()[0])
        s.close()
    except OSError:
        pass
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            addrs.add(info[4][0])
    except OSError:
        pass
    return sorted(a for a in addrs if not a.startswith("127."))


def main():
    parser = argparse.ArgumentParser(description="사건 현황판")
    parser.add_argument("--port", type=int, default=8080)
    parser.add_argument("--data", default=os.path.join(BASE_DIR, "data"),
                        help="데이터를 저장할 폴더 (기본: 프로그램 폴더 안 data)")
    args = parser.parse_args()
    paths["data"] = os.path.join(args.data, "cases.json")
    paths["backups"] = os.path.join(args.data, "backups")
    load()
    try:
        server = ThreadingHTTPServer(("0.0.0.0", args.port), Handler)
    except OSError:
        print(f"[오류] {args.port}번 포트를 쓸 수 없습니다. 현황판이 이미 켜져 있는지 확인하세요.")
        sys.exit(1)
    print("=" * 56)
    print("  사건 현황판이 켜졌습니다. 이 창을 닫으면 꺼집니다.")
    print("=" * 56)
    print(f"  이 컴퓨터에서:   http://localhost:{args.port}")
    for a in local_addresses():
        print(f"  다른 컴퓨터에서: http://{a}:{args.port}")
    print(f"  (또는 http://{socket.gethostname()}:{args.port})")
    print(f"  데이터 파일: {paths['data']}")
    print("=" * 56)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
