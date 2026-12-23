# -*- coding: utf-8 -*-
"""사무실 작업 현황판 서버.

메인 컴퓨터에서 실행하면 같은 사무실 네트워크의 다른 컴퓨터들이
인터넷 창(크롬/엣지)으로 http://메인컴퓨터주소:8080 에 접속해
같은 작업 현황판을 보고 수정할 수 있습니다.

추가 설치 없이 파이썬 기본 기능만 사용합니다.
데이터는 이 파일과 같은 폴더의 data 폴더(tasks.json)에 저장되고,
하루에 한 번 backups 폴더에 백업본이 만들어집니다.
"""

import argparse
import json
import os
import shutil
import socket
import sys
import threading
import time
import uuid
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATUSES = ["todo", "doing", "review", "done"]
PRIORITIES = ["high", "normal", "low"]
TASK_FIELDS = ["title", "assignee", "status", "priority", "due", "client", "memo"]

lock = threading.Lock()
state = {"rev": 0, "tasks": [], "people": []}
paths = {}


def now_iso():
    return datetime.now().isoformat(timespec="seconds")


def load():
    path = paths["data"]
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        state["tasks"] = data.get("tasks", [])
        state["people"] = data.get("people", [])
        state["rev"] = int(data.get("rev", 0))
    else:
        state["people"] = ["직원1", "직원2", "직원3"]
        save()


def save():
    """임시 파일에 먼저 쓴 뒤 바꿔치기해서, 저장 중 꺼져도 파일이 깨지지 않게 합니다."""
    path = paths["data"]
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)
    backup()


def backup():
    folder = paths["backups"]
    os.makedirs(folder, exist_ok=True)
    target = os.path.join(folder, "tasks-" + datetime.now().strftime("%Y-%m-%d") + ".json")
    if not os.path.exists(target):
        shutil.copyfile(paths["data"], target)
        # 60일보다 오래된 백업은 정리
        cutoff = time.time() - 60 * 86400
        for name in os.listdir(folder):
            p = os.path.join(folder, name)
            if name.startswith("tasks-") and os.path.getmtime(p) < cutoff:
                os.remove(p)


def clean_task(body, task):
    for key in TASK_FIELDS:
        if key in body:
            value = body[key]
            value = "" if value is None else str(value).strip()
            task[key] = value[:2000]
    if task.get("status") not in STATUSES:
        task["status"] = "todo"
    if task.get("priority") not in PRIORITIES:
        task["priority"] = "normal"
    if not task.get("title"):
        raise ValueError("작업 제목을 입력해 주세요.")


def snapshot():
    return {"rev": state["rev"], "tasks": state["tasks"], "people": state["people"]}


class Handler(BaseHTTPRequestHandler):
    server_version = "OfficeBoard/1.0"

    def log_message(self, fmt, *args):
        pass  # 접속 기록은 화면에 출력하지 않음

    def send_json(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_body(self):
        length = int(self.headers.get("Content-Length") or 0)
        if length > 1_000_000:
            raise ValueError("내용이 너무 깁니다.")
        raw = self.rfile.read(length) if length else b"{}"
        return json.loads(raw.decode("utf-8") or "{}")

    def do_GET(self):
        path = urlparse(self.path).path
        if path in ("/", "/index.html"):
            with open(os.path.join(BASE_DIR, "index.html"), "rb") as f:
                body = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path == "/api/state":
            with lock:
                self.send_json(200, snapshot())
        else:
            self.send_json(404, {"error": "없는 주소입니다."})

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            body = self.read_body()
            with lock:
                if path == "/api/tasks":
                    task = {"id": uuid.uuid4().hex[:10], "createdAt": now_iso()}
                    clean_task(body, task)
                    task["updatedAt"] = now_iso()
                    task["updatedBy"] = str(body.get("by", ""))[:40]
                    if task["status"] == "done":
                        task["doneAt"] = now_iso()
                    state["tasks"].append(task)
                elif path == "/api/people":
                    people = [str(p).strip()[:40] for p in body.get("people", [])]
                    state["people"] = [p for i, p in enumerate(people) if p and p not in people[:i]]
                else:
                    return self.send_json(404, {"error": "없는 주소입니다."})
                state["rev"] += 1
                save()
                self.send_json(200, snapshot())
        except ValueError as e:
            self.send_json(400, {"error": str(e)})

    def do_PUT(self):
        path = urlparse(self.path).path
        if not path.startswith("/api/tasks/"):
            return self.send_json(404, {"error": "없는 주소입니다."})
        task_id = path.rsplit("/", 1)[-1]
        try:
            body = self.read_body()
            with lock:
                task = next((t for t in state["tasks"] if t["id"] == task_id), None)
                if task is None:
                    return self.send_json(404, {"error": "다른 사람이 이 작업을 삭제했어요.", **snapshot()})
                base = body.get("base")
                if base and base != task.get("updatedAt"):
                    return self.send_json(409, {"error": "다른 사람이 방금 이 작업을 수정했어요. 최신 내용으로 다시 불러옵니다.", **snapshot()})
                old_status = task.get("status")
                updated = dict(task)
                clean_task(body, updated)
                task.update(updated)
                if task["status"] == "done" and old_status != "done":
                    task["doneAt"] = now_iso()
                elif task["status"] != "done":
                    task.pop("doneAt", None)
                task["updatedAt"] = now_iso()
                task["updatedBy"] = str(body.get("by", ""))[:40]
                state["rev"] += 1
                save()
                self.send_json(200, snapshot())
        except ValueError as e:
            self.send_json(400, {"error": str(e)})

    def do_DELETE(self):
        path = urlparse(self.path).path
        if not path.startswith("/api/tasks/"):
            return self.send_json(404, {"error": "없는 주소입니다."})
        task_id = path.rsplit("/", 1)[-1]
        with lock:
            state["tasks"] = [t for t in state["tasks"] if t["id"] != task_id]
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
    parser = argparse.ArgumentParser(description="사무실 작업 현황판")
    parser.add_argument("--port", type=int, default=8080)
    parser.add_argument("--data", default=os.path.join(BASE_DIR, "data"),
                        help="데이터를 저장할 폴더 (기본: 프로그램 폴더 안 data)")
    args = parser.parse_args()

    paths["data"] = os.path.join(args.data, "tasks.json")
    paths["backups"] = os.path.join(args.data, "backups")
    load()

    try:
        server = ThreadingHTTPServer(("0.0.0.0", args.port), Handler)
    except OSError:
        print(f"[오류] {args.port}번 포트를 쓸 수 없습니다. 현황판이 이미 켜져 있는지 확인하세요.")
        input("엔터를 누르면 닫힙니다...")
        sys.exit(1)

    print("=" * 56)
    print("  사무실 작업 현황판이 켜졌습니다. 이 창을 닫으면 꺼집니다.")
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
