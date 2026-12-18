"""이슈 칸반보드 exe: 화면은 web/index.html, 엑셀 읽기와 쓰기는 이 프로그램이 직접 한다."""
import base64
import json
import os
import re
import ssl
import sys
import tempfile
import urllib.error
import urllib.request
import webbrowser
from html.parser import HTMLParser

import webview

APP_TITLE = "이슈 칸반보드"
DEFAULT_FILE = "kanban_data.xlsx"
CONFIG_FILE = "kanban_config.json"


def base_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(rel):
    root = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(root, rel)


def storage_dir():
    root = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    path = os.path.join(root, "KanbanBoard")
    os.makedirs(path, exist_ok=True)
    return path


# ---------- 토큰 암호화 (Windows 사용자 계정에 묶어서 저장) ----------
def _dpapi(data, protect):
    if os.name != "nt":
        return data
    import ctypes
    from ctypes import wintypes

    class Blob(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(data, len(data))
    src = Blob(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    dst = Blob()
    fn = ctypes.windll.crypt32.CryptProtectData if protect else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(src), None, None, None, None, 0, ctypes.byref(dst)):
        raise OSError("토큰을 처리하지 못했습니다.")
    try:
        return ctypes.string_at(dst.pbData, dst.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(dst.pbData)


class _HtmlText(HTMLParser):
    """지라가 그려 준 설명(HTML)을 읽기 쉬운 글로 바꾼다."""
    BLOCK = {"p", "div", "br", "li", "tr", "h1", "h2", "h3", "h4", "h5", "h6", "pre", "blockquote", "hr"}

    def __init__(self):
        super().__init__()
        self.out = []
        self.skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self.skip += 1
        elif tag in self.BLOCK:
            self.out.append("\n")
            if tag == "li":
                self.out.append("- ")
        elif tag in ("td", "th"):
            self.out.append(" ")

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)

    def handle_endtag(self, tag):
        if tag in ("script", "style"):
            self.skip = max(0, self.skip - 1)
        elif tag in ("p", "pre", "blockquote", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "table"):
            self.out.append("\n")

    def handle_data(self, data):
        if not self.skip:
            self.out.append(data)

    def text(self):
        t = "".join(self.out).replace("\xa0", " ")
        t = re.sub(r"[ \t]+\n", "\n", t)
        t = re.sub(r"\n{3,}", "\n\n", t)
        return t.strip()


def html_to_text(html):
    p = _HtmlText()
    p.feed(html or "")
    return p.text()


class Api:
    def __init__(self):
        self._cfg = os.path.join(base_dir(), CONFIG_FILE)
        self._path = os.path.join(base_dir(), DEFAULT_FILE)
        try:
            with open(self._cfg, encoding="utf-8") as f:
                saved = json.load(f).get("file")
            if saved:
                self._path = saved
        except (OSError, ValueError):
            pass

    def _save_cfg(self):
        try:
            with open(self._cfg, "w", encoding="utf-8") as f:
                json.dump({"file": self._path}, f, ensure_ascii=False)
        except OSError:
            pass

    # ---------- 링크 ----------
    def open_url(self, url):
        if re.match(r"^https?://", str(url or ""), re.I):
            webbrowser.open(url)
        return {"ok": True}

    # ---------- 지라 ----------
    def _jira_path(self):
        return os.path.join(storage_dir(), "jira.json")

    def _jira_load(self):
        try:
            with open(self._jira_path(), encoding="utf-8") as f:
                cfg = json.load(f)
        except (OSError, ValueError):
            cfg = {}
        token = ""
        if cfg.get("token"):
            try:
                token = _dpapi(base64.b64decode(cfg["token"]), False).decode("utf-8")
            except Exception:
                token = ""
        return cfg.get("base", "https://jira.navercorp.com"), token

    def jira_settings_get(self):
        base, token = self._jira_load()
        return {"base": base, "has_token": bool(token)}

    def jira_settings_save(self, base, token):
        old_base, old_token = self._jira_load()
        token = token or old_token
        try:
            enc = base64.b64encode(_dpapi(token.encode("utf-8"), True)).decode("ascii") if token else ""
            with open(self._jira_path(), "w", encoding="utf-8") as f:
                json.dump({"base": (base or old_base).rstrip("/"), "token": enc}, f)
            return {"ok": True}
        except Exception:
            return {"ok": False, "error": "지라 설정을 저장하지 못했습니다."}

    def _jira_get(self, path):
        base, token = self._jira_load()
        if not token:
            raise PermissionError("settings")
        req = urllib.request.Request(
            base.rstrip("/") + path,
            headers={"Authorization": "Bearer " + token, "Accept": "application/json"},
        )
        with urllib.request.urlopen(req, timeout=15, context=ssl.create_default_context()) as res:
            return base, json.loads(res.read().decode("utf-8"))

    @staticmethod
    def _jira_error(e):
        if isinstance(e, PermissionError):
            return "지라 토큰을 먼저 설정해 주세요."
        if isinstance(e, urllib.error.HTTPError):
            if e.code == 401:
                return "토큰이 올바르지 않거나 만료되었습니다. 지라 설정에서 토큰을 다시 넣어 주세요."
            if e.code == 403:
                return "이 이슈를 볼 권한이 없습니다."
            if e.code == 404:
                return "이슈를 찾을 수 없습니다."
            return f"지라에서 오류가 났습니다. ({e.code})"
        if isinstance(e, urllib.error.URLError) and isinstance(getattr(e, "reason", None), ssl.SSLError):
            return "지라 보안 인증서를 확인하지 못했습니다."
        if isinstance(e, urllib.error.URLError):
            return "지라에 연결할 수 없습니다. 사내망이나 VPN 연결을 확인해 주세요."
        return "지라에서 불러오지 못했습니다."

    def jira_test(self):
        try:
            _, me = self._jira_get("/rest/api/2/myself")
            return {"ok": True, "name": me.get("displayName") or me.get("name") or ""}
        except Exception as e:
            return {"ok": False, "error": self._jira_error(e)}

    def jira_fetch(self, keys):
        _, token = self._jira_load()
        if not token:
            return {"ok": False, "error": "지라 토큰을 먼저 설정해 주세요.", "settings": True}
        items = []
        for key in list(dict.fromkeys(keys))[:50]:
            key = str(key).strip().upper()
            if not re.match(r"^[A-Z][A-Z0-9_]+-\d+$", key):
                continue
            try:
                base, data = self._jira_get(f"/rest/api/2/issue/{key}?fields=summary,description&expand=renderedFields")
                fields = data.get("fields") or {}
                rendered = (data.get("renderedFields") or {}).get("description")
                desc = html_to_text(rendered) if rendered else (fields.get("description") or "")
                real_key = data.get("key") or key
                items.append({
                    "ok": True, "key": real_key, "title": fields.get("summary") or "",
                    "description": desc, "url": f"{base.rstrip('/')}/browse/{real_key}",
                })
            except Exception as e:
                msg = self._jira_error(e)
                if "토큰" in msg:
                    return {"ok": False, "error": msg, "settings": True}
                if "연결할 수 없습니다" in msg or "인증서" in msg:
                    return {"ok": False, "error": msg}
                items.append({"ok": False, "key": key, "error": msg})
        return {"ok": True, "items": items}

    def info(self):
        return {"name": os.path.basename(self._path), "path": self._path, "exists": os.path.exists(self._path)}

    def mtime(self):
        try:
            return int(os.path.getmtime(self._path) * 1000)
        except OSError:
            return 0

    def read(self):
        try:
            with open(self._path, "rb") as f:
                data = f.read()
            return {"ok": True, "data": base64.b64encode(data).decode("ascii"), "mtime": self.mtime()}
        except FileNotFoundError:
            return {"ok": True, "data": "", "mtime": 0}
        except PermissionError:
            return {"ok": False, "error": "locked"}
        except OSError as e:
            return {"ok": False, "error": str(e)}

    def write(self, b64):
        folder = os.path.dirname(os.path.abspath(self._path)) or "."
        tmp = None
        try:
            os.makedirs(folder, exist_ok=True)
            fd, tmp = tempfile.mkstemp(suffix=".tmp", dir=folder)
            with os.fdopen(fd, "wb") as f:
                f.write(base64.b64decode(b64))
            os.replace(tmp, self._path)  # 엑셀에서 열려 있으면 PermissionError
            tmp = None
            return {"ok": True, "mtime": self.mtime()}
        except PermissionError:
            return {"ok": False, "error": "locked"}
        except OSError as e:
            return {"ok": False, "error": str(e)}
        finally:
            if tmp and os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

    def pick_open(self):
        win = webview.windows[0]
        dialog = getattr(getattr(webview, "FileDialog", None), "OPEN", None) or webview.OPEN_DIALOG
        result = win.create_file_dialog(
            dialog,
            directory=os.path.dirname(os.path.abspath(self._path)),
            file_types=("Excel 파일 (*.xlsx)",),
        )
        if not result:
            return {"ok": False}
        path = result[0] if isinstance(result, (list, tuple)) else result
        self._path = path
        self._save_cfg()
        return {"ok": True, "name": os.path.basename(path)}


WIN_DEFAULT = {"width": 1440, "height": 900, "x": None, "y": None, "maximized": False}


def load_window_state():
    state = dict(WIN_DEFAULT)
    try:
        with open(os.path.join(storage_dir(), "window.json"), encoding="utf-8") as f:
            saved = json.load(f)
        for k in state:
            if k in saved:
                state[k] = saved[k]
    except (OSError, ValueError):
        pass
    state["width"] = max(960, min(int(state["width"] or 1440), 7680))
    state["height"] = max(600, min(int(state["height"] or 900), 4320))
    # 모니터를 바꿔서 창이 화면 밖으로 나가지 않도록 위치를 확인한다
    try:
        x, y = state["x"], state["y"]
        if x is not None and y is not None:
            visible = any(
                sc.x - 100 <= x <= sc.x + sc.width - 200 and sc.y - 50 <= y <= sc.y + sc.height - 100
                for sc in webview.screens
            )
            if not visible:
                state["x"] = state["y"] = None
    except Exception:
        state["x"] = state["y"] = None
    return state


def save_window_state(state):
    try:
        with open(os.path.join(storage_dir(), "window.json"), "w", encoding="utf-8") as f:
            json.dump(state, f)
    except OSError:
        pass


def main():
    state = load_window_state()
    win = webview.create_window(
        APP_TITLE,
        resource_path(os.path.join("web", "index.html")),
        js_api=Api(),
        width=state["width"],
        height=state["height"],
        x=state["x"],
        y=state["y"],
        min_size=(960, 600),
        maximized=bool(state["maximized"]),
    )

    # 화면 배율(DPI)에 따라 창 크기 단위가 달라도 켤 때마다 커지거나 작아지지 않게 맞춘다
    ratio = {"v": 1.0}
    asked = (state["width"], state["height"])

    def on_shown():
        try:
            r = win.width / asked[0]
            if 0.5 <= r <= 4:
                ratio["v"] = r
        except Exception:
            pass

    def on_resized(width, height):
        if not state["maximized"]:
            state["width"], state["height"] = round(width / ratio["v"]), round(height / ratio["v"])

    def on_moved(x, y):
        if not state["maximized"]:
            state["x"], state["y"] = x, y

    def on_maximized():
        state["maximized"] = True

    def on_restored():
        state["maximized"] = False

    def on_closing():
        if not state["maximized"]:
            try:
                state["width"], state["height"] = round(win.width / ratio["v"]), round(win.height / ratio["v"])
                state["x"], state["y"] = win.x, win.y
            except Exception:
                pass
        save_window_state(state)

    win.events.shown += on_shown
    win.events.resized += on_resized
    win.events.moved += on_moved
    win.events.maximized += on_maximized
    win.events.restored += on_restored
    win.events.closing += on_closing
    # 화면 설정(알림 패널 접힘 등)이 꺼졌다 켜도 남도록 저장 공간을 고정한다
    webview.start(private_mode=False, storage_path=storage_dir())


if __name__ == "__main__":
    main()
