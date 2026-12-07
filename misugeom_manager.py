# -*- coding: utf-8 -*-
"""
미수검자 관리 v0.1 (시제품)
- 원청/하청 사업장관리카드, 미수검자 명단(엑셀) 불러오기, 상태·메모 이력,
  누리온 접수현황 자동 대조, 연도별 관리
- 데이터는 공유폴더의 원청별 폴더(JSON)에 저장하고, 프로그램은 각자 PC에서 실행합니다.
"""
import sys, os, re, json, time, hashlib, zipfile, datetime, getpass, threading, copy, shutil
from pathlib import Path
from collections import Counter, defaultdict

try:
    from PySide6.QtCore import Qt, QTimer, QItemSelectionModel
    from PySide6.QtGui import QFont, QColor, QFontDatabase
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QDialog, QVBoxLayout, QHBoxLayout, QFormLayout,
        QLabel, QLineEdit, QPlainTextEdit, QPushButton, QComboBox, QCheckBox, QTableWidget,
        QTableWidgetItem, QTabWidget, QTreeWidget, QTreeWidgetItem, QSplitter, QMessageBox,
        QFileDialog, QInputDialog, QAbstractItemView, QSpinBox)
except ImportError:  # 화면 없이 로직만 테스트할 때
    QApplication = None
    QDialog = QMainWindow = QTableWidgetItem = object

APP_VERSION = "0.4.0"
APP_NAME = "미수검자 관리"

STATUSES = ["처리 필요", "개인 수검 예정", "내원 예정", "타병원 수검", "제외", "휴직", "퇴사", "완료"]
OPEN_STATUSES = {"처리 필요", "개인 수검 예정", "내원 예정", "타병원 수검"}
TABS = [("전체 미수검자", ["처리 필요", "개인 수검 예정", "내원 예정", "타병원 수검"]),
        ("처리 필요", ["처리 필요"]),
        ("개인·타병원", ["개인 수검 예정", "타병원 수검"]),
        ("내원 예정", ["내원 예정"]),
        ("제외·휴직·퇴사", ["제외", "휴직", "퇴사"]),
        ("완료", ["완료"])]
ITEMS = ["보건증", "지질", "일검", "뇌심", "직무", "대장", "유기", "혈종"]
DELIVERY = ["", "우편", "카카오톡", "이메일", "담당자 수령", "직접 수령"]
BILLING = ["개인", "회사", "무료", "미정"]


# ============================================================ 기본 유틸
def local_dir():
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    d = Path(base) / "MisugeomManager"
    d.mkdir(parents=True, exist_ok=True)
    return d


def read_json(p, default=None, strict=False):
    try:
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return default
    except Exception:
        if strict:
            raise
        return default


def write_json_atomic(p, obj):
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    tmp = p.with_name(p.name + ".%d.tmp" % os.getpid())
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=1)
    for i in range(5):
        try:
            os.replace(tmp, p)
            return
        except PermissionError:
            time.sleep(0.2)
    os.replace(tmp, p)


class FileLock:
    """공유폴더에서도 동작하는 단순 잠금 파일 (30초 지나면 낡은 잠금으로 보고 정리)."""

    def __init__(self, p, timeout=8.0):
        self.lp = Path(str(p) + ".lock")
        self.timeout = timeout
        self.fd = None

    def __enter__(self):
        self.lp.parent.mkdir(parents=True, exist_ok=True)
        t0 = time.time()
        while True:
            try:
                self.fd = os.open(str(self.lp), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
                return self
            except FileExistsError:
                try:
                    if time.time() - self.lp.stat().st_mtime > 30:
                        self.lp.unlink()
                        continue
                except OSError:
                    pass
                if time.time() - t0 > self.timeout:
                    raise TimeoutError("다른 직원이 저장 중입니다. 잠시 후 다시 시도해 주세요.")
                time.sleep(0.1)

    def __exit__(self, *a):
        try:
            os.close(self.fd)
        except Exception:
            pass
        try:
            self.lp.unlink()
        except OSError:
            pass


def mutate(p, default, fn):
    """최신 파일을 읽어서 → 수정하고 → 안전하게 저장 (저장 직전 다른 직원의 변경을 덮어쓰지 않음)."""
    p = Path(p)
    with FileLock(p):
        data = read_json(p, None, strict=True)
        if data is None:
            data = default() if callable(default) else default
        res = fn(data)
        write_json_atomic(p, data)
        return res


def now_s():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M")


def today_s():
    return datetime.date.today().isoformat()


def safe_name(s):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(s)).strip(" .")
    return s or "_"


def norm_co(s):
    s = str(s or "")
    for t in ("㈜", "(주)", "（주）", "주식회사", "유한회사"):
        s = s.replace(t, "")
    return re.sub(r"[\s\(\)（）\-_.,·]", "", s).lower()


def load_settings():
    return read_json(local_dir() / "settings.json", {}) or {}


def save_settings(s):
    write_json_atomic(local_dir() / "settings.json", s)


def user_name():
    return load_settings().get("user") or getpass.getuser()


# ============================================================ 값 해석
def parse_dob(v):
    """주민번호(13자리/앞7자리) 또는 생년월일(6·8자리, 날짜) → {'dob6','sex'} . 뒷자리는 버립니다."""
    if v is None or v == "":
        return {"dob6": "", "sex": ""}
    if isinstance(v, (datetime.datetime, datetime.date)):
        return {"dob6": v.strftime("%y%m%d"), "sex": ""}
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = re.sub(r"\D", "", str(v))
    if len(s) == 5:
        s = s.zfill(6)
    if len(s) >= 13:
        return {"dob6": s[:6], "sex": s[6]}
    if len(s) == 7:
        return {"dob6": s[:6], "sex": s[6]}
    if len(s) == 8:
        return {"dob6": s[2:], "sex": ""}
    if len(s) == 6:
        return {"dob6": s, "sex": ""}
    return {"dob6": "", "sex": ""}


def dob_display(rec):
    d, s = rec.get("dob6", ""), rec.get("sex", "")
    return d + ("-" + s if s else "") if d else ""


def parse_date(s):
    m = re.match(r"\s*(\d{4})\D{1,2}(\d{1,2})\D{1,2}(\d{1,2})", str(s or ""))
    if m:
        try:
            return datetime.date(int(m[1]), int(m[2]), int(m[3])).isoformat()
        except ValueError:
            return None
    return None


STATUS_RULES = [
    ("퇴사", r"퇴사|퇴직"),
    ("완료", r"내원수검|수검완료|^수검$|검진완료|수검함"),
    ("타병원 수검", r"타병원|다른병원|외부병원"),
    ("휴직", r"휴직|육휴|휴가|병가|산재|휴무|복귀|파견|출장|입원|예비군|군복무"),
    ("제외", r"제외|비대상|검진안함"),
    ("개인 수검 예정", r"개인|개별"),
    ("내원 예정", r"내원|종검|종합검진|^\d{1,2}일$|예정"),
]


def classify_status(text):
    t = re.sub(r"\s+", "", text or "")
    if not t:
        return None
    for st, pat in STATUS_RULES:
        if re.search(pat, t):
            return st
    return None


def extract_when(text):
    t = text or ""
    m = (re.search(r"(\d{1,2})\s*/\s*(\d{1,2})", t) or
         re.search(r"(\d{1,2})\s*월\s*(\d{1,2})\s*일", t))
    if m:
        return "%d/%d" % (int(m[1]), int(m[2]))
    m = re.search(r"\d{1,2}\s*월\s*(첫째|둘째|셋째|넷째|마지막)\s*주|다음\s*주|다음\s*달|\d{1,2}\s*월\s*(중|예정)", t)
    if m:
        return re.sub(r"\s+", "", m[0])
    m = re.fullmatch(r"\s*(\d{1,2})\s*일\s*", t)
    if m:
        return "%d일" % int(m[1])
    return ""


def norm_item(v):
    s = str(v or "").strip()
    if not s:
        return ""
    l = s.replace(" ", "").lower()
    if l in ("o", "0", "○", "ㅇ"):
        return "대상"
    if l in ("x", "×"):
        return "X"
    if "수검완료" in l or l == "수검":
        return "완료"
    if "비대상" in l or "제외" in l:
        return "비대상"
    if "회사청구" in l:
        return "회사청구"
    if "배치후" in l:
        return "배치후"
    if l.startswith("o"):
        return "대상"
    return s


_KOR = [("이만원", 20000), ("삼만원", 30000), ("만오천원", 15000), ("오천원", 5000), ("칠천원", 7000),
        ("삼천원", 3000), ("이천원", 2000), ("만원", 10000)]


def parse_amount(text):
    t = str(text or "").replace(" ", "").replace(",", "")
    if "무료" in t:
        return "무료"
    m = re.search(r"(\d{3,6})원?", t)
    if m:
        return m.group(1)
    m = re.search(r"(\d)천원?", t)
    if m:
        return str(int(m.group(1)) * 1000)
    for k, v in _KOR:
        if k in t:
            return str(v)
    return ""


def extract_prices(raws, notes):
    """보건증·지질 칸의 금액 표기와 비고의 금액 메모를 (항목, 금액) 후보로 뽑습니다."""
    out = []
    r = raws.get("보건증", "")
    if r and parse_amount(r):
        out.append(("보건증", parse_amount(r)))
    r = raws.get("지질", "")
    if r and parse_amount(r):
        out.append(("지질(계산값)" if "계산" in r else "지질(실측값)" if "실측" in r else "지질", parse_amount(r)))
    for t in notes:
        tt = str(t or "").replace(" ", "")
        if not tt:
            continue
        amt = parse_amount(tt)
        if not amt:
            continue
        if "보건증" in tt:
            out.append(("보건증", amt))
        if "지질" in tt:
            out.append(("지질(계산값)" if "계산" in tt else "지질(실측값)" if "실측" in tt else "지질", amt))
        if "방사선" in tt or "요추" in tt:
            out.append(("방사선(요추)", amt))
    seen, res = set(), []
    for x in out:
        if x not in seen:
            seen.add(x)
            res.append(x)
    return res


# ============================================================ 엑셀 읽기
COLS = {
    "검진일자": ["검진일자", "검진일", "출장일"], "대표": ["대표사업장", "원청", "원청사업장"],
    "소속": ["소속", "사업장명", "사업장", "회사명"], "이름": ["성명", "이름"],
    "생년월일": ["생년월일", "주민번호", "주민등록번호", "생일"],
    "부서": ["부서/공정", "부서", "부서명(사번)"], "부서코드": ["부서코드"], "유해인자": ["유해인자", "유해물질"],
    "특이사항": ["특이사항"], "비고1": ["비고1"], "비고2": ["비고2"], "비고3": ["비고3"],
    "챠트번호": ["챠트번호", "차트번호"], "검진유형": ["검진유형"], "번호": ["번호"],
}
ITEM_NAMES = {"일검": ["일검", "일반검진"], "대장": ["대장", "대장암검진"], "유기": ["유기", "유기화합물"]}


def read_tables(path):
    ext = Path(path).suffix.lower()
    out = []
    if ext == ".xls":
        import xlrd
        wb = xlrd.open_workbook(str(path))
        for sh in wb.sheets():
            rows = []
            for r in range(sh.nrows):
                row = []
                for c in range(sh.ncols):
                    cl = sh.cell(r, c)
                    v = cl.value
                    if cl.ctype == xlrd.XL_CELL_DATE:
                        try:
                            v = xlrd.xldate_as_datetime(v, wb.datemode)
                        except Exception:
                            pass
                    elif cl.ctype == xlrd.XL_CELL_EMPTY:
                        v = None
                    row.append(v)
                rows.append(row)
            out.append((sh.name, rows, sh.visibility != 0))
    else:
        import openpyxl
        wb = openpyxl.load_workbook(str(path), data_only=True, keep_vba=(ext == ".xlsm"))
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            out.append((ws.title, rows, ws.sheet_state != "visible"))
    return out


def find_header(rows):
    for i, r in enumerate(rows[:20]):
        cells = [re.sub(r"\s+", "", str(v)) if v is not None else "" for v in r]
        if ("소속" in cells or "사업장명" in cells) and ("성명" in cells or "검진일자" in cells or "생년월일" in cells):
            m = {}
            for key, names in list(COLS.items()) + [(x, ITEM_NAMES.get(x, [x])) for x in ITEMS]:
                for j, c in enumerate(cells):
                    if c in names and key not in m:
                        m[key] = j
            return i, m
    return None, None


def cell(row, m, key):
    j = m.get(key)
    if j is None or j >= len(row) or row[j] is None:
        return ""
    v = row[j]
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%Y-%m-%d")
    return re.sub(r"[ \t]+", " ", str(v).replace("\r", "")).strip()


def hint_from_filename(path):
    s = Path(path).stem
    s = re.sub(r"20\d\d(년도?)?", "", s)
    for w in ["미수검자", "미수검", "미수", "명단", "출장검진", "출장", "검진", "최신", "최종", "수정본", "수정",
              "엑셀", "리스트", "관리대장", "현황", "파일", "사본"]:
        s = s.replace(w, "")
    return re.sub(r"[_\-\s\(\)\[\]\d]+", " ", s).strip()


RRN_RE = re.compile(r"^\d{6}-?\d{7}$")


def detect_rrn_col(rows, m):
    """머리글이 없는 열(예: Y열)에 주민번호가 들어 있는 경우를 내용으로 찾습니다."""
    width = max((len(r) for r in rows), default=0)
    nonempty = sum(1 for r in rows if any(v not in (None, "") for v in r)) or 1
    best, bn = None, 0
    for j in range(width):
        n = sum(1 for r in rows if j < len(r) and r[j] not in (None, "") and RRN_RE.match(re.sub(r"\s", "", str(r[j]))))
        if n > bn:
            best, bn = j, n
    return best if bn >= max(2, 0.3 * nonempty) else None


def find_title(rows):
    for r in rows:
        for v in r:
            mm = re.match(r"\s*사업장명\s*[:：]\s*(.+)", str(v or ""))
            if mm:
                return mm.group(1).strip()
    return ""


def parse_workbook(path, file_hint=""):
    """미수검자 명단 엑셀 또는 출장 접수파일(‘수검’·‘미수검’ 시트)을 읽습니다."""
    tables = read_tables(path)
    jubsu = any(t[0] == "미수검" for t in tables)
    rows = []
    info = {"sheets": {}, "bad_date": 0, "unknown": Counter(), "status": Counter(),
            "mode": "접수파일" if jubsu else "명단", "title": "", "done": []}
    for sname, tr, hidden in tables:
        if hidden:
            continue
        if jubsu and sname not in ("미수검", "수검"):
            continue
        hi, m = find_header(tr)
        if hi is None or "소속" not in m:
            continue
        if jubsu and not info["title"]:
            info["title"] = find_title(tr[:hi])
        rrn = detect_rrn_col(tr[hi + 1:], m)
        n = 0
        for ridx, row in enumerate(tr[hi + 1:], start=hi + 2):
            co = cell(row, m, "소속")
            if not co:
                continue
            dv = None
            if "생년월일" in m and m["생년월일"] < len(row) and row[m["생년월일"]] not in (None, ""):
                dv = row[m["생년월일"]]
            elif rrn is not None and rrn < len(row):
                dv = row[rrn]
            dob = parse_dob(dv)
            if jubsu and sname == "수검":
                info["done"].append({"소속": co, "이름": cell(row, m, "이름"), "dob6": dob["dob6"],
                                     "sex": dob["sex"], "번호": cell(row, m, "번호")})
                n += 1
                continue
            raw_date = cell(row, m, "검진일자")
            d = parse_date(raw_date)
            if raw_date.strip() and not d:
                info["bad_date"] += 1
            items, raws = {}, {}
            for k in ITEMS:
                v = cell(row, m, k)
                if v:
                    items[k] = norm_item(v)
                    if k in ("보건증", "지질", "유기", "혈종") and items[k] not in ("대상", "비대상", "X", "완료"):
                        raws[k] = v
            orig = {k: cell(row, m, k) for k in ("특이사항", "비고1", "비고2", "비고3")}
            orig = {k: v for k, v in orig.items() if v}
            orig.update(raws)
            word = cell(row, m, "번호") if jubsu else ""
            if word.isdigit():
                word = ""
            status, src_text = None, ""
            if word:
                orig["구분"] = word
                s0 = classify_status(word)
                if s0:
                    status, src_text = s0, word
            if status is None:
                for k in ("비고1", "특이사항", "비고2", "비고3"):
                    if orig.get(k):
                        s1 = classify_status(orig[k])
                        if s1:
                            status, src_text = s1, orig[k]
                            break
            unknown = status is None and bool(orig.get("비고1") or word)
            if unknown:
                info["unknown"][re.sub(r"\s+", " ", orig.get("비고1") or word)] += 1
            status = status or "처리 필요"
            info["status"][status] += 1
            prices = extract_prices(raws, [orig.get("비고2"), orig.get("비고3"), orig.get("특이사항")])
            rows.append({
                "대표": cell(row, m, "대표"), "소속": co, "이름": cell(row, m, "이름"),
                "dob6": dob["dob6"], "sex": dob["sex"], "부서": cell(row, m, "부서"),
                "부서코드": cell(row, m, "부서코드"), "검진일": d or "", "항목": items,
                "유해인자": cell(row, m, "유해인자"), "원본": orig, "상태": status,
                "예정": extract_when(src_text), "확인필요": unknown, "금액메모": prices,
                "시트": sname, "행": ridx, "jubsu": jubsu})
            n += 1
        info["sheets"][sname] = n
    return rows, info


# ============================================================ 저장소
def new_card(name):
    return {"이름": name, "별칭": [], "결과전달": "", "담당자": "", "메모": "",
            "계약": {}, "계약확인": {}, "하청": {}, "단가후보": {}}


def new_sub():
    return {"별칭": [], "결과전달": "", "담당자": "", "메모": "", "계약": {}}


class Repo:
    def __init__(self, data_dir):
        self.dir = Path(data_dir)
        self.cache = {}

    def _read(self, p):
        key = str(p)
        try:
            m = os.stat(p).st_mtime_ns
        except OSError:
            self.cache.pop(key, None)
            return None
        c = self.cache.get(key)
        if c and c[0] == m:
            return c[1]
        d = read_json(p, None)
        self.cache[key] = (m, d)
        return d

    def card_path(self, co):
        return self.dir / safe_name(co) / "카드.json"

    def people_path(self, co, year):
        return self.dir / safe_name(co) / str(year) / "수검자.json"

    def cards(self):
        out = {}
        if not self.dir.exists():
            return out
        for d in sorted(self.dir.iterdir()):
            if d.is_dir() and not d.name.startswith("_"):
                c = self._read(d / "카드.json")
                if c and c.get("이름"):
                    out[c["이름"]] = c
        return out

    def people(self, co, year):
        return self._read(self.people_path(co, year)) or {}

    def years(self):
        ys = set()
        if self.dir.exists():
            for d in self.dir.iterdir():
                if d.is_dir() and not d.name.startswith("_"):
                    for y in d.iterdir():
                        if y.is_dir() and re.fullmatch(r"\d{4}", y.name):
                            ys.add(int(y.name))
        return sorted(ys)

    def inflow(self, year):
        return self._read(self.dir / "_접수이력" / ("%s_수시유입.json" % year)) or []


def build_lookup(cards):
    lk = {}
    for n, c in cards.items():
        for a in [n] + list(c.get("별칭", [])):
            lk.setdefault(norm_co(a), (n, None))
        for h, hc in c.get("하청", {}).items():
            for a in [h] + list(hc.get("별칭", [])):
                lk.setdefault(norm_co(a), (n, h))
    return lk


def resolve_rows(repo, rows, hint=""):
    cards = repo.cards()
    lk = build_lookup(cards)
    out = []
    for r in rows:
        top = r["대표"] or hint
        raw = r["소속"]
        if top:
            cn, _ = lk.get(norm_co(top), (None, None))
            co = cn or top
        else:
            cn, _ = lk.get(norm_co(raw), (None, None))
            co = cn or raw
        if norm_co(raw) == norm_co(co):
            sub = None
        else:
            c2, h2 = lk.get(norm_co(raw), (None, None))
            if c2 == co and h2:
                sub = h2
            elif c2 == co and h2 is None:
                sub = None
            else:
                sub = raw
        out.append((co, sub))
    return out


def summarize_rows(repo, rows, resolved, info):
    cards = repo.cards()
    new_co = sorted({co for co, _ in resolved if co not in cards})
    new_sub_n = len({(co, s) for co, s in resolved if s and (co not in cards or s not in cards[co].get("하청", {}))})
    L = []
    if info.get("mode") == "접수파일":
        L.append("출장 접수파일 형식 · 사업장명: %s · ‘미수검’ 시트의 사람을 쌓고, ‘수검’ 시트 %d명은 기존 미수검자의 완료 대조에 씁니다." % (
            info.get("title") or "(없음)", len(info.get("done", []))))
    L += ["시트: " + ", ".join("%s %d명" % (k, v) for k, v in info["sheets"].items()),
         "총 %d명 · 원청 %d곳 (신규 %d곳) · 신규 하청 %d곳" % (
             len(rows), len({co for co, _ in resolved}), len(new_co), new_sub_n), ""]
    L.append("상태 자동 분류: " + " / ".join("%s %d" % (k, v) for k, v in info["status"].most_common()))
    if info["unknown"]:
        L.append("")
        L.append("분류하지 못한 비고(‘처리 필요’로 두고 확인필요 표시): %d건" % sum(info["unknown"].values()))
        for t, c in info["unknown"].most_common(8):
            L.append("   · %s (%d)" % (t[:30], c))
    if info["bad_date"]:
        L.append("")
        L.append("날짜 형식 오류: %d건 (검진일 비움)" % info["bad_date"])
    pc = Counter()
    for r in rows:
        for it, amt in r["금액메모"]:
            pc[(it, amt)] += 1
    if pc:
        L.append("")
        L.append("금액 메모에서 찾은 단가 후보(사업장 카드에서 확정): " +
                 ", ".join("%s %s(%d)" % (k[0], k[1], v) for k, v in pc.most_common(6)))
    if new_co:
        L.append("")
        L.append("새로 만들 원청 카드(앞 10곳): " + ", ".join(new_co[:10]) + (" …" if len(new_co) > 10 else ""))
    return "\n".join(L)


def match_person(rec, d):
    a, b = rec.get("dob6", ""), d.get("dob6", "")
    if a and b:
        if a != b or (rec.get("sex") and d.get("sex") and rec["sex"] != d["sex"]):
            return False
        return not (rec.get("이름") and d.get("이름") and rec["이름"] != d["이름"])
    return bool(rec.get("이름") and rec["이름"] == d.get("이름"))


def apply_done(repo, done, hint, year, who, trip=""):
    """접수파일의 ‘수검’ 시트에 있는 사람이 기존 미수검자에 있으면 완료 처리합니다."""
    S = Counter()
    if not done:
        return S
    res = resolve_rows(repo, [{"대표": "", "소속": d["소속"]} for d in done], hint)
    by_co = defaultdict(list)
    for d, (co, sub) in zip(done, res):
        by_co[co].append(d)
    for co, lst in by_co.items():
        if not repo.card_path(co).exists() or not repo.people(co, year):
            continue

        def fn(db, lst=lst):
            open_ = [r for r in db.values() if r.get("상태") != "완료"]
            for d in lst:
                cand = [r for r in open_ if match_person(r, d)]
                if len(cand) == 1:
                    r = cand[0]
                    r["상태"] = "완료"
                    r["완료일"] = trip or today_s()
                    r["확인필요"] = False
                    r.setdefault("이력", []).append({"t": now_s(), "who": who, "text": "접수파일 ‘수검’ 시트와 대조 → 완료 (접수번호 %s)" % d.get("번호", "")})
                    open_.remove(r)
                    S["수검 시트 대조 → 완료"] += 1
                elif len(cand) > 1:
                    S["동일인 후보가 여러 명(판단 불가)"] += 1
        mutate(repo.people_path(co, year), dict, fn)
    return S


def apply_import(repo, rows, resolved, year, src, who):
    summary = Counter()
    # 같은 사람이 이미 어느 원청 폴더에 있으면 그 자리에서 갱신합니다 (재업로드 때 사업장 분류가 달라져도 중복 방지)
    where = {}
    for c in repo.cards():
        for rid0 in repo.people(c, year):
            where[rid0] = c
    tomb = set(read_json(_tomb_path(repo, year), []) or [])
    seen = Counter()
    by_co = defaultdict(list)
    for r, (co, sub) in zip(rows, resolved):
        so = sub or co
        base = "|".join([r["이름"], r["dob6"] + (r["sex"] if r.get("jubsu") else ""), norm_co(so), "" if r.get("jubsu") else r["검진일"], r["부서"]])
        seen[base] += 1
        rid = hashlib.sha1(("%s|%d" % (base, seen[base])).encode("utf-8")).hexdigest()[:16]
        tgt = where.get(rid)
        if tgt and tgt != co:
            co, sub = tgt, None
        by_co[co].append((r, sub, so, rid))
    for co, items in by_co.items():
        hints = defaultdict(lambda: defaultdict(Counter))
        recs = []
        for r, sub, so, rid in items:
            owner = sub or "@원청"
            h = hashlib.sha1(json.dumps([r["상태"], r["원본"], r["항목"]], sort_keys=True,
                                        ensure_ascii=False).encode("utf-8")).hexdigest()[:12]
            for it, amt in r["금액메모"]:
                hints[owner][it][amt] += 1
            recs.append({
                "id": rid, "원청": co, "소속": so, "이름": r["이름"], "dob6": r["dob6"], "sex": r["sex"],
                "부서": r["부서"], "부서코드": r["부서코드"], "검진일": r["검진일"], "항목": r["항목"],
                "유해인자": r["유해인자"], "원본": r["원본"], "상태": r["상태"], "예정": r["예정"],
                "완료일": "", "확인필요": r["확인필요"],
                "추가항목": [{"항목": it, "금액": amt, "청구": "무료" if amt == "무료" else "미정", "출처": "불러옴"}
                             for it, amt in r["금액메모"]],
                "이력": [{"t": now_s(), "who": who,
                          "text": "엑셀에서 불러옴 (%s · %s %d행) → %s" % (src, r["시트"], r["행"], r["상태"])}],
                "src_file": src, "src_hash": h, "manual": False})
        items = [(r, sub) for r, sub, so, rid in items]

        def fn_card(card, co=co, items=items, hints=hints):
            card.setdefault("하청", {})
            for _, sub in items:
                if sub:
                    card["하청"].setdefault(sub, new_sub())
            card.setdefault("계약", {}).setdefault(str(year), [])
            card.setdefault("단가후보", {})
            for owner, d in hints.items():
                card["단가후보"][owner] = {it: dict(c) for it, c in d.items()}
        mutate(repo.card_path(co), lambda co=co: new_card(co), fn_card)

        def fn_people(db, recs=recs, co=co):
            ids = set()
            for rec in recs:
                ids.add(rec["id"])
                ex = db.get(rec["id"])
                if rec["id"] in tomb and ex is None:
                    summary["삭제했던 인원(건너뜀)"] += 1
                elif ex is None:
                    db[rec["id"]] = rec
                    summary["신규"] += 1
                elif ex.get("src_hash") == rec["src_hash"]:
                    summary["변경 없음"] += 1
                elif ex.get("manual"):
                    ex.setdefault("이력", []).append({"t": now_s(), "who": who,
                                                      "text": "엑셀 값이 바뀜 (직원이 수정한 상태 유지): 비고=%s" % json.dumps(rec["원본"], ensure_ascii=False)})
                    ex["src_hash"] = rec["src_hash"]
                    summary["직원 수정 유지(엑셀 변경 있음)"] += 1
                else:
                    ex.update({k: rec[k] for k in ("상태", "예정", "원본", "항목", "유해인자", "확인필요", "src_hash")})
                    ex.setdefault("이력", []).append({"t": now_s(), "who": who, "text": "엑셀 변경 반영 → %s" % rec["상태"]})
                    summary["엑셀 변경 반영"] += 1
            for rid, ex in db.items():
                if ex.get("src_file") == src and rid not in ids and ex.get("상태") != "완료":
                    summary["이번 파일에 없는 기존 인원"] += 1
        mutate(repo.people_path(co, year), dict, fn_people)
    return summary


# ============================================================ 접수현황 대조
def apply_jubsu(repo, path, year, who):
    cards = repo.cards()
    lk = build_lookup(cards)
    rows = []
    for sname, tr, hidden in read_tables(path):
        hi, m = find_header(tr)
        if hi is None or "이름" not in m:
            continue
        for row in tr[hi + 1:]:
            if not cell(row, m, "소속") and not cell(row, m, "이름"):
                continue
            dob = parse_dob(row[m["생년월일"]] if "생년월일" in m and m["생년월일"] < len(row) else None)
            rows.append({"이름": cell(row, m, "이름"), "dob6": dob["dob6"], "sex": dob["sex"],
                         "사업장": cell(row, m, "소속"), "일자": parse_date(cell(row, m, "검진일자")) or "",
                         "유형": cell(row, m, "검진유형"), "챠트": cell(row, m, "챠트번호")})
    done_p = repo.dir / "_접수이력" / ("%s.json" % year)
    done = set((read_json(done_p, {}) or {}).get("done", []))
    people = defaultdict(list)
    for co in cards:
        for rid, rec in repo.people(co, year).items():
            if rec.get("이름") and rec.get("상태") != "완료":
                people[rec["이름"]].append((co, rec))
    S = Counter()
    upd = defaultdict(list)
    inflow = []
    newdone = []
    for r in rows:
        key = "|".join([r["챠트"], r["일자"], r["유형"], r["이름"]])
        if key in done:
            S["이미 처리한 접수"] += 1
            continue
        if not r["이름"]:
            S["이름 없는 행(대조 불가)"] += 1
            continue
        cand = [(co, rec) for co, rec in people.get(r["이름"], [])
                if not (rec["dob6"] and r["dob6"]) or rec["dob6"] == r["dob6"]]
        if len(cand) > 1:
            nc = norm_co(r["사업장"])
            c2 = [(co, rec) for co, rec in cand if norm_co(rec["소속"]) == nc]
            cand = c2 or cand
        newdone.append(key)
        if len(cand) == 1:
            co, rec = cand[0]
            upd[co].append((rec["id"], r))
            S["미수검자 → 완료"] += 1
            people[r["이름"]] = [x for x in people[r["이름"]] if x[1]["id"] != rec["id"]]
        elif len(cand) > 1:
            S["동명이인 등 판단 불가"] += 1
        else:
            cn, hn = lk.get(norm_co(r["사업장"]), (None, None))
            if cn:
                S["수시 유입(등록 사업장)"] += 1
                inflow.append({"날짜": r["일자"], "이름": r["이름"], "dob6": r["dob6"], "사업장": r["사업장"],
                               "원청": cn, "하청": hn or "", "유형": r["유형"], "챠트": r["챠트"], "key": key})
            else:
                S["미등록 사업장 접수"] += 1
    for co, lst in upd.items():
        def fn(db, lst=lst):
            for rid, r in lst:
                rec = db.get(rid)
                if rec and rec.get("상태") != "완료":
                    rec["상태"] = "완료"
                    rec["완료일"] = r["일자"] or today_s()
                    rec["확인필요"] = False
                    rec.setdefault("이력", []).append({"t": now_s(), "who": who, "text": "접수현황 자동 대조 → 완료 (%s, %s)" % (r["일자"], r["유형"])})
        mutate(repo.people_path(co, year), dict, fn)
    if inflow:
        def fi(lst):
            ks = {x.get("key") for x in lst}
            lst.extend(x for x in inflow if x["key"] not in ks)
        mutate(repo.dir / "_접수이력" / ("%s_수시유입.json" % year), list, fi)
    if newdone:
        def fd(d):
            d.setdefault("done", [])
            d["done"] = sorted(set(d["done"]) | set(newdone))
        mutate(done_p, dict, fd)
    S["읽은 접수 행"] = len(rows)
    return S


# ============================================================ 카드 편집·연도·이동
def add_company(repo, name):
    mutate(repo.card_path(name), lambda: new_card(name), lambda c: None)


def add_sub(repo, co, sub):
    mutate(repo.card_path(co), lambda: new_card(co), lambda c: c.setdefault("하청", {}).setdefault(sub, new_sub()))


def update_card(repo, co, sub, fields, year=None, prices=None):
    def fn(card):
        t = card if sub is None else card.setdefault("하청", {}).setdefault(sub, new_sub())
        t.update(fields)
        if prices is not None:
            t.setdefault("계약", {})[str(year)] = prices
    mutate(repo.card_path(co), lambda: new_card(co), fn)


def confirm_contract(repo, co, year):
    mutate(repo.card_path(co), lambda: new_card(co), lambda c: c.setdefault("계약확인", {}).__setitem__(str(year), True))


def move_sub(repo, src, sub, dst, who):
    if src == dst:
        return 0
    box = {}
    mutate(repo.card_path(src), lambda: new_card(src), lambda c: box.__setitem__("e", c.setdefault("하청", {}).pop(sub, None)))
    mutate(repo.card_path(dst), lambda: new_card(dst), lambda c: c.setdefault("하청", {}).__setitem__(sub, box.get("e") or new_sub()))
    moved = 0
    for y in repo.years():
        pm = {}

        def fs(db):
            for rid in [k for k, v in db.items() if v.get("소속") == sub]:
                pm[rid] = db.pop(rid)
        mutate(repo.people_path(src, y), dict, fs)
        if pm:
            def fd(db):
                for rid, rec in pm.items():
                    rec["원청"] = dst
                    rec.setdefault("이력", []).append({"t": now_s(), "who": who, "text": "원청 변경: %s → %s" % (src, dst)})
                    db[rid] = rec
            mutate(repo.people_path(dst, y), dict, fd)
            moved += len(pm)
    return moved


def rollover(repo, old, new, carry, who):
    n = 0
    for co, c in repo.cards().items():
        def fc(card):
            card.setdefault("계약", {})
            card["계약"].setdefault(str(new), copy.deepcopy(card["계약"].get(str(old), [])))
            card.setdefault("계약확인", {})[str(new)] = False
            for h in card.get("하청", {}).values():
                h.setdefault("계약", {})
                if str(old) in h["계약"]:
                    h["계약"].setdefault(str(new), copy.deepcopy(h["계약"][str(old)]))
        mutate(repo.card_path(co), lambda co=co: new_card(co), fc)
        if carry:
            keep = {k: copy.deepcopy(v) for k, v in repo.people(co, old).items() if v.get("상태") in OPEN_STATUSES}
            if keep:
                def fp(db, keep=keep):
                    for k, v in keep.items():
                        if k not in db:
                            v.setdefault("이력", []).append({"t": now_s(), "who": who, "text": "%s년도에서 이월" % old})
                            db[k] = v
                mutate(repo.people_path(co, new), dict, fp)
                n += len(keep)
    return n


def _trash(repo):
    d = repo.dir / "_휴지통"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _tomb_path(repo, year):
    return repo.dir / "_접수이력" / ("%s_삭제목록.json" % year)


def archive_deleted(repo, co, year, recs, who, tomb=True):
    """삭제한 인원을 휴지통 파일에 보관하고, 같은 엑셀을 다시 올려도 되살아나지 않도록 ID를 기록합니다."""
    def fa(lst):
        lst.extend({"삭제일": now_s(), "who": who, "원청": co, "연도": year, "rec": r} for r in recs)
    mutate(_trash(repo) / ("수검자_%s_%s.json" % (safe_name(co), year)), list, fa)

    if tomb:
        def ft(lst):
            lst[:] = sorted(set(lst) | {r["id"] for r in recs})
        mutate(_tomb_path(repo, year), list, ft)


def delete_people(repo, co, year, ids, who, tomb=True):
    """tomb=True: 같은 엑셀을 다시 불러와도 되살아나지 않음 / tomb=False: 목록 초기화용(다시 불러오면 다시 들어옴)"""
    gone = []

    def fn(db):
        for rid in ids:
            if rid in db:
                gone.append(db.pop(rid))
    mutate(repo.people_path(co, year), dict, fn)
    if gone:
        archive_deleted(repo, co, year, gone, who, tomb)
    return len(gone)


def delete_inflow(repo, year, keys):
    keys = set(keys)
    mutate(repo.dir / "_접수이력" / ("%s_수시유입.json" % year), list, lambda lst: lst.__setitem__(slice(None), [x for x in lst if x.get("key") not in keys]))


def count_people(repo, co, sub=None):
    n = 0
    for y in repo.years():
        for r in repo.people(co, y).values():
            if sub is None or r.get("소속") == sub:
                n += 1
    return n


def delete_sub(repo, co, sub, delete_ppl, who):
    """하청 삭제. delete_ppl=True 이면 소속 인원도 휴지통으로, False 이면 인원은 원청 소속으로 옮깁니다."""
    n = 0
    for y in repo.years():
        if not repo.people_path(co, y).exists():
            continue
        gone = []

        def fn(db):
            ids = [k for k, v in db.items() if v.get("소속") == sub]
            for k in ids:
                if delete_ppl:
                    gone.append(db.pop(k))
                else:
                    db[k]["소속"] = co
                    db[k].setdefault("이력", []).append({"t": now_s(), "who": who, "text": "하청 ‘%s’ 삭제 → 원청 소속으로 이동" % sub})
            return len(ids)
        n += mutate(repo.people_path(co, y), dict, fn)
        if gone:
            archive_deleted(repo, co, y, gone, who)
    mutate(repo.card_path(co), lambda: new_card(co), lambda c: c.setdefault("하청", {}).pop(sub, None))
    return n


def delete_company(repo, co, who):
    """원청 폴더 전체(카드·모든 연도 인원)를 _휴지통으로 옮깁니다. 필요하면 폴더를 되돌려 복구할 수 있습니다."""
    src = repo.dir / safe_name(co)
    if not src.exists():
        return 0
    n = count_people(repo, co)
    dst = _trash(repo) / ("%s_%s" % (datetime.datetime.now().strftime("%Y%m%d_%H%M%S"), safe_name(co)))
    try:
        shutil.move(str(src), str(dst))
    except OSError as e:
        raise TimeoutError("폴더를 옮기지 못했습니다. 다른 직원이 사용 중일 수 있습니다. (%s)" % e)
    repo.cache.clear()
    return n


def get_config(repo):
    """모든 직원이 공유하는 설정(데이터 폴더의 _설정.json)."""
    c = read_json(repo.dir / "_설정.json", {}) or {}
    try:
        days = int(c.get("독촉일수", 10))
    except (TypeError, ValueError):
        days = 10
    return {"독촉일수": days, "독촉상태": list(c.get("독촉상태", ["처리 필요", "개인 수검 예정", "내원 예정"]))}


def set_config(repo, **kw):
    mutate(repo.dir / "_설정.json", dict, lambda c: c.update(kw))


def date_from_filename(path):
    """파일명에서 날짜를 찾습니다. 예: 접수파일_26_11_26 → 2026-11-26, 20261126, 2026-11-26, 11월26일"""
    s = Path(path).stem
    pats = [r"(20\d{2})[-_.년\s]*(\d{1,2})[-_.월\s]*(\d{1,2})",
            r"(?<!\d)(\d{2})[-_.](\d{1,2})[-_.](\d{1,2})(?!\d)",
            r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)",
            r"(\d{1,2})\s*월\s*(\d{1,2})\s*일"]
    for i, pat in enumerate(pats):
        m = re.search(pat, s)
        if not m:
            continue
        g = [int(x) for x in m.groups()]
        try:
            if i == 3:
                d = datetime.date(datetime.date.today().year, g[0], g[1])
            else:
                d = datetime.date(g[0] + 2000 if g[0] < 100 else g[0], g[1], g[2])
            return d.isoformat()
        except ValueError:
            continue
    return ""


def base_date(rec):
    """독촉 기준일 = 검진일. 검진일이 없으면 처음 불러온 날짜."""
    d = parse_date(rec.get("검진일", ""))
    if not d:
        h = rec.get("이력", [])
        d = h[0]["t"][:10] if h else ""
    try:
        return datetime.date.fromisoformat(d) if d else None
    except ValueError:
        return None


def due_list(people, days, statuses, today=None, hide_reminded=True):
    """검진일로부터 days일이 지난 미수검자 목록 → [(원청, rec, 경과일, 기준일)] (경과일 많은 순)."""
    today = today or datetime.date.today()
    out = []
    for co, rec in people:
        if rec.get("상태") not in statuses:
            continue
        b = base_date(rec)
        if not b:
            continue
        el = (today - b).days
        if el < days:
            continue
        rd = rec.get("독촉일", "")
        if hide_reminded and rd:
            try:
                if (today - datetime.date.fromisoformat(rd)).days < days:
                    continue
            except ValueError:
                pass
        out.append((co, rec, el, b))
    out.sort(key=lambda x: (-x[2], x[0], x[1].get("이름", "")))
    return out


def _last_memo(rec):
    h = rec.get("이력", [])
    if h and not h[-1]["text"].startswith("엑셀에서 불러옴"):
        return h[-1]["text"].replace("\n", " ")[:80]
    o = rec.get("원본", {})
    return " / ".join(o.get(k, "") for k in ("비고1", "특이사항") if o.get(k))[:80]


def export_due_xlsx(path, rows):
    """독촉 대상 명단을 엑셀로 저장 (‘전체’ 시트 + 원청별 시트)."""
    import openpyxl
    from openpyxl.styles import Font
    head = ["원청", "소속(하청)", "부서/공정", "이름", "생년월일", "검진일", "경과일", "상태", "예정", "최근 메모", "독촉 결과(직접 기록)"]
    widths = [22, 22, 18, 10, 12, 12, 8, 14, 10, 40, 24]

    def put(ws, rs):
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
        for co, rec, el, b in rs:
            ws.append([co, rec.get("소속", ""), rec.get("부서", ""), rec.get("이름", ""), dob_display(rec),
                       b.isoformat(), el, rec.get("상태", ""), rec.get("예정", ""), _last_memo(rec), ""])
        for i, w in enumerate(widths):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
        ws.freeze_panes = "A2"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "전체"
    put(ws, rows)
    by = defaultdict(list)
    for r in rows:
        by[r[0]].append(r)
    used = {"전체"}
    for co in sorted(by):
        nm = re.sub(r"[\\/*?:\[\]]", "_", co)[:28] or "시트"
        base, k = nm, 2
        while nm in used:
            nm = "%s_%d" % (base[:25], k)
            k += 1
        used.add(nm)
        put(wb.create_sheet(nm), by[co])
    wb.save(path)


def mark_reminded(repo, year, by_co, who, memo="", clear=False):
    n = 0
    for co, ids in by_co.items():
        def fn(db, ids=ids):
            c = 0
            for rid in ids:
                r = db.get(rid)
                if r:
                    r["독촉일"] = "" if clear else today_s()
                    r.setdefault("이력", []).append({"t": now_s(), "who": who, "text": ("독촉 기록 취소" if clear else "독촉 안내(회사 연락)" + (": " + memo if memo else ""))})
                    c += 1
            return c
        n += mutate(repo.people_path(co, year), dict, fn)
    return n


def daily_backup(data_dir, keep=14):
    try:
        d = Path(data_dir) / "_백업"
        d.mkdir(parents=True, exist_ok=True)
        name = d / (datetime.date.today().strftime("%Y%m%d") + ".zip")
        if name.exists():
            return
        tmp = name.with_suffix(".tmp")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            for p in Path(data_dir).rglob("*.json"):
                if "_백업" not in p.parts:
                    z.write(p, str(p.relative_to(data_dir)))
        os.replace(tmp, name)
        for o in sorted(d.glob("*.zip"))[:-keep]:
            o.unlink()
    except Exception:
        pass


# ============================================================ 화면 (PySide6)
TABLE_COLS = ["원청", "소속", "부서/공정", "이름", "생년월일", "검진일", "항목", "상태", "예정", "최근 메모"]
TABLE_W = [150, 170, 140, 80, 90, 90, 120, 100, 80, 300]
UR = Qt.ItemDataRole.UserRole if QApplication else None


def info(parent, text):
    QMessageBox.information(parent, APP_NAME, text)


def warn(parent, text):
    QMessageBox.warning(parent, APP_NAME, text)


def yes(parent, text):
    return QMessageBox.question(parent, APP_NAME, text) == QMessageBox.StandardButton.Yes


def make_table(cols, widths=None):
    t = QTableWidget(0, len(cols))
    t.setHorizontalHeaderLabels(cols)
    t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    t.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)  # 드래그·Ctrl·Shift·Ctrl+A 지원
    t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    t.verticalHeader().setVisible(False)
    t.verticalHeader().setDefaultSectionSize(30)
    t.setAlternatingRowColors(True)
    t.horizontalHeader().setStretchLastSection(True)
    t.setSortingEnabled(True)
    for i, w in enumerate(widths or []):
        t.setColumnWidth(i, w)
    return t


def table_keys(t, selected=True):
    if selected:
        rows = sorted({i.row() for i in t.selectionModel().selectedRows()})
    else:
        rows = range(t.rowCount())
    return [t.item(r, 0).data(UR) for r in rows if t.item(r, 0)]


def fill_table(t, rows, keys, flags=None, restore=None):
    t.setSortingEnabled(False)
    t.clearContents()
    t.setRowCount(len(rows))
    for i, (row, key) in enumerate(zip(rows, keys)):
        for j, v in enumerate(row):
            it = NItem(str(v)) if str(v).isdigit() else QTableWidgetItem(str(v))
            if j == 0:
                it.setData(UR, key)
            if flags and flags[i]:
                it.setForeground(QColor("#c0392b"))
            t.setItem(i, j, it)
    t.setSortingEnabled(True)
    if restore:
        sm = t.selectionModel()
        for r in range(t.rowCount()):
            if t.item(r, 0) and t.item(r, 0).data(UR) in restore:
                sm.select(t.model().index(r, 0), QItemSelectionModel.SelectionFlag.Select | QItemSelectionModel.SelectionFlag.Rows)


class NItem(QTableWidgetItem):
    """숫자는 숫자 크기로 정렬 (예: 경과일 9 < 10)."""
    def __lt__(self, other):
        try:
            return int(self.text()) < int(other.text())
        except ValueError:
            return QTableWidgetItem.__lt__(self, other)


def btn(text, fn):
    b = QPushButton(text)
    b.clicked.connect(lambda *a: fn())
    return b


def data_signature(repo, year):
    sig = []
    try:
        for d in sorted(repo.dir.iterdir()):
            if d.is_dir() and not d.name.startswith("_"):
                for p in (d / "카드.json", d / str(year) / "수검자.json"):
                    try:
                        sig.append((str(p), os.stat(p).st_mtime_ns))
                    except OSError:
                        pass
        p = repo.dir / "_접수이력" / ("%s_수시유입.json" % year)
        if p.exists():
            sig.append((str(p), os.stat(p).st_mtime_ns))
    except OSError:
        pass
    return tuple(sig)


class PersonDialog(QDialog):
    def __init__(self, win, items):
        super().__init__(win)
        self.win, self.items = win, items
        self.single = len(items) == 1
        co, rec = items[0]
        self.extra = copy.deepcopy(rec.get("추가항목", [])) if self.single else None
        self.setWindowTitle("상태·메모" if self.single else "%d명 일괄 변경" % len(items))
        self.resize(760, 760 if self.single else 360)
        lay = QVBoxLayout(self)
        if self.single:
            h = QLabel("%s  ›  %s\n%s · %s · 검진일 %s" % (co, rec["소속"], rec.get("이름") or "(이름 없음)",
                                                         dob_display(rec) or "생년월일 없음", rec.get("검진일", "")))
            h.setStyleSheet("font-weight:bold;font-size:15px")
            lay.addWidget(h)
            lay.addWidget(QLabel("부서 %s  |  항목: %s" % (rec.get("부서", ""), " · ".join("%s(%s)" % (k, v) for k, v in rec.get("항목", {}).items()))))
            if rec.get("원본"):
                o = QLabel("엑셀 원본 메모: " + " / ".join("%s=%s" % (k, v) for k, v in rec["원본"].items()))
                o.setWordWrap(True)
                o.setStyleSheet("color:#555")
                lay.addWidget(o)
        else:
            lay.addWidget(QLabel("선택한 %d명에게 같은 상태·예정일·메모를 적용합니다." % len(items)))
        form = QFormLayout()
        self.cb = QComboBox()
        self.cb.addItems(([] if self.single else ["(변경 안 함)"]) + STATUSES)
        self.cb.setCurrentText(rec["상태"] if self.single else "(변경 안 함)")
        self.ent = QLineEdit(rec.get("예정", "") if self.single else "")
        self.ent.setPlaceholderText("예: 12/20, 다음주, 11월 첫째주")
        self.txt = QPlainTextEdit()
        self.txt.setFixedHeight(90)
        self.txt.setPlaceholderText("메모를 자유롭게 입력하세요. 날짜와 작성자가 이력에 자동으로 기록됩니다.")
        form.addRow("상태", self.cb)
        form.addRow("예정일/시기", self.ent)
        form.addRow("메모(자유 입력)", self.txt)
        lay.addLayout(form)
        if self.single:
            lay.addWidget(QLabel("추가 항목·금액"))
            self.tv = make_table(["항목", "금액", "청구"], [220, 110, 110])
            self.tv.setSortingEnabled(False)
            self.tv.setMaximumHeight(130)
            lay.addWidget(self.tv)
            r = QHBoxLayout()
            self.e_it = QComboBox()
            self.e_it.setEditable(True)
            self.e_it.addItems(["", "보건증", "요추촬영", "지질(계산값)", "지질(실측값)", "혈액종합검사", "방사선(요추)"])
            self.e_amt = QLineEdit()
            self.e_amt.setPlaceholderText("금액")
            self.e_bill = QComboBox()
            self.e_bill.addItems(BILLING)
            for w in (self.e_it, self.e_amt, self.e_bill):
                r.addWidget(w)
            r.addWidget(btn("추가", self.add_extra))
            r.addWidget(btn("선택 삭제", self.del_extra))
            lay.addLayout(r)
            self.fill_extra()
            lay.addWidget(QLabel("이력"))
            hx = QPlainTextEdit()
            hx.setReadOnly(True)
            hx.setPlainText("\n".join("%s  %s\n   %s" % (h["t"], h["who"], h["text"]) for h in reversed(rec.get("이력", []))))
            lay.addWidget(hx, 1)
        bt = QHBoxLayout()
        bt.addStretch()
        bt.addWidget(btn("저장", self.save))
        bt.addWidget(btn("닫기", self.reject))
        lay.addLayout(bt)

    def fill_extra(self):
        self.tv.setRowCount(len(self.extra))
        for i, x in enumerate(self.extra):
            for j, k in enumerate(("항목", "금액", "청구")):
                self.tv.setItem(i, j, QTableWidgetItem(str(x.get(k, ""))))

    def add_extra(self):
        it = self.e_it.currentText().strip()
        if not it:
            return
        self.extra.append({"항목": it, "금액": self.e_amt.text().strip(), "청구": self.e_bill.currentText(), "출처": "직원"})
        self.e_it.setCurrentText("")
        self.e_amt.clear()
        self.fill_extra()

    def del_extra(self):
        rows = sorted({i.row() for i in self.tv.selectionModel().selectedRows()}, reverse=True)
        for r in rows:
            del self.extra[r]
        self.fill_extra()

    def save(self):
        st = self.cb.currentText()
        date = self.ent.text().strip()
        memo = self.txt.toPlainText().strip()
        who = user_name()
        by_co = defaultdict(list)
        for co, rec in self.items:
            by_co[co].append(rec["id"])
        single, extra = self.single, self.extra
        try:
            for co, ids in by_co.items():
                def fn(db, ids=ids):
                    for rid in ids:
                        r = db.get(rid)
                        if not r:
                            continue
                        parts = []
                        old = r["상태"]
                        if st in STATUSES and st != old:
                            r["상태"] = st
                            r["manual"] = True
                            parts.append("상태 %s→%s" % (old, st))
                            r["완료일"] = (r.get("완료일") or today_s()) if st == "완료" else ""
                        if (single and date != r.get("예정", "")) or (not single and date):
                            r["예정"] = date
                            parts.append("예정 %s" % date)
                        if extra is not None and extra != r.get("추가항목", []):
                            r["추가항목"] = copy.deepcopy(extra)
                            parts.append("추가 항목 수정")
                        if memo:
                            parts.append(memo)
                        if parts:
                            r["manual"] = True
                            r["확인필요"] = False
                            r.setdefault("이력", []).append({"t": now_s(), "who": who, "text": " / ".join(parts)})
                mutate(self.win.repo.people_path(co, self.win.year), dict, fn)
        except TimeoutError as e:
            warn(self, str(e))
            return
        self.accept()


class ImportDialog(QDialog):
    def __init__(self, win, path):
        super().__init__(win)
        self.win, self.path = win, path
        self.setWindowTitle("명단 불러오기 미리보기")
        self.resize(860, 660)
        lay = QVBoxLayout(self)
        t = QLabel(Path(path).name)
        t.setStyleSheet("font-weight:bold;font-size:15px")
        lay.addWidget(t)
        r = QHBoxLayout()
        r.addWidget(QLabel("원청(사업장명) — 엑셀에 대표사업장이 없을 때 사용 · 없으면 비움:"))
        self.hint = QLineEdit(hint_from_filename(path))
        r.addWidget(self.hint, 1)
        r.addWidget(btn("다시 계산", self.recalc))
        lay.addLayout(r)
        r2 = QHBoxLayout()
        r2.addWidget(QLabel("출장(검진)일 YYYY-MM-DD (엑셀에 날짜가 없을 때 · 선택):"))
        self.trip = QLineEdit(date_from_filename(path))
        self.trip.setMaximumWidth(140)
        r2.addWidget(self.trip)
        r2.addWidget(QLabel("← 파일명에서 읽은 날짜입니다. 다르면 고쳐 주세요." if date_from_filename(path) else "(파일명에 날짜가 없으면 불러온 날짜를 기준으로 합니다)"))
        r2.addStretch()
        lay.addLayout(r2)
        self.out = QPlainTextEdit()
        self.out.setReadOnly(True)
        lay.addWidget(self.out, 1)
        bt = QHBoxLayout()
        bt.addWidget(QLabel("연도: %s (선택한 연도 폴더에 저장됩니다)" % win.year))
        bt.addStretch()
        self.btn_go = btn("불러오기", self.go)
        bt.addWidget(self.btn_go)
        bt.addWidget(btn("취소", self.reject))
        lay.addLayout(bt)
        self.rows, self.info, self.err = [], None, ""
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            self.rows, self.info = parse_workbook(path, "")
            if self.info.get("title"):
                self.hint.setText(self.info["title"])
        except Exception as e:
            self.err = "파일을 읽지 못했습니다: %s" % e
        finally:
            QApplication.restoreOverrideCursor()
        self.recalc()

    def recalc(self):
        if self.err:
            txt, self.resolved = self.err, []
        else:
            self.resolved = resolve_rows(self.win.repo, self.rows, self.hint.text().strip())
            txt = summarize_rows(self.win.repo, self.rows, self.resolved, self.info)
        self.out.setPlainText(txt)
        self.btn_go.setEnabled(bool(self.rows))

    def go(self):
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            trip = parse_date(self.trip.text()) or ""
            for r in self.rows:
                if not r["검진일"]:
                    r["검진일"] = trip
            src = self.info["title"] if self.info.get("mode") == "접수파일" and self.info.get("title") else Path(self.path).name
            hint = self.hint.text().strip()
            Sd = apply_done(self.win.repo, self.info.get("done", []), hint, self.win.year, user_name(), trip)
            S = apply_import(self.win.repo, self.rows, self.resolved, self.win.year, src, user_name())
            S.update(Sd)
        except TimeoutError as e:
            QApplication.restoreOverrideCursor()
            warn(self, str(e))
            return
        QApplication.restoreOverrideCursor()
        info(self, "불러오기 완료\n\n" + "\n".join("%s: %d" % (k, v) for k, v in S.items()))
        self.accept()


class SettingsDialog(QDialog):
    def __init__(self, win, s, cfg):
        super().__init__(win)
        self.setWindowTitle("설정")
        self.resize(680, 380)
        lay = QVBoxLayout(self)
        form = QFormLayout()
        r = QHBoxLayout()
        self.folder = QLineEdit(s.get("data_dir", ""))
        r.addWidget(self.folder, 1)
        r.addWidget(btn("찾기", self.pick))
        form.addRow("데이터 폴더(공유폴더)", r)
        self.name = QLineEdit(s.get("user", getpass.getuser()))
        form.addRow("작업자 이름", self.name)
        self.days = QSpinBox()
        self.days.setRange(1, 365)
        self.days.setValue(cfg["독촉일수"])
        self.days.setSuffix(" 일")
        form.addRow("독촉 기준 (검진일 + )", self.days)
        box = QHBoxLayout()
        self.chks = {}
        for st in ("처리 필요", "개인 수검 예정", "내원 예정", "타병원 수검"):
            c = QCheckBox(st)
            c.setChecked(st in cfg["독촉상태"])
            self.chks[st] = c
            box.addWidget(c)
        form.addRow("독촉 대상 상태", box)
        lay.addLayout(form)
        n = QLabel("독촉 기준과 대상 상태는 모든 직원에게 공유됩니다. 검진일로부터 기준 일수가 지난 미수검자가 ‘독촉 대상’ 탭에 모이고 엑셀로 내려받을 수 있습니다.")
        n.setWordWrap(True)
        n.setStyleSheet("color:#555")
        lay.addWidget(n)
        lay.addStretch()
        bt = QHBoxLayout()
        bt.addStretch()
        bt.addWidget(btn("저장", self.accept))
        bt.addWidget(btn("취소", self.reject))
        lay.addLayout(bt)

    def pick(self):
        d = QFileDialog.getExistingDirectory(self, "데이터 폴더(공유폴더) 선택", self.folder.text())
        if d:
            self.folder.setText(d)

    def values(self):
        return {"data_dir": self.folder.text().strip(), "user": self.name.text().strip(), "days": self.days.value(),
                "statuses": [k for k, c in self.chks.items() if c.isChecked()]}


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.ok = False
        self.setWindowTitle("%s v%s" % (APP_NAME, APP_VERSION))
        self.resize(1560, 880)
        self.s = load_settings()
        if not self.s.get("data_dir") or not Path(self.s["data_dir"]).exists():
            self.open_settings(first=True)
        if not self.s.get("data_dir"):
            return
        self.repo = Repo(self.s["data_dir"])
        self.year = datetime.date.today().year
        self.sel = None
        self.cards, self.people, self._sig = {}, [], None
        self.cfg = get_config(self.repo)
        self.due_rows = {}
        self._build()
        threading.Thread(target=daily_backup, args=(self.repo.dir,), daemon=True).start()
        self.refresh()
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.auto)
        self.timer.start(60000)
        self.ok = True

    # ---------- 설정
    def open_settings(self, first=False):
        d0 = self.s.get("data_dir", "")
        cfg = get_config(Repo(d0)) if d0 and Path(d0).exists() else {"독촉일수": 10, "독촉상태": ["처리 필요", "개인 수검 예정", "내원 예정"]}
        dlg = SettingsDialog(self, self.s, cfg)
        if not dlg.exec():
            return
        v = dlg.values()
        if not v["data_dir"]:
            return
        try:
            Path(v["data_dir"]).mkdir(parents=True, exist_ok=True)
        except OSError as e:
            warn(self, "폴더를 사용할 수 없습니다: %s" % e)
            return
        self.s["data_dir"] = v["data_dir"]
        if v["user"]:
            self.s["user"] = v["user"]
        save_settings(self.s)
        try:
            set_config(Repo(v["data_dir"]), 독촉일수=v["days"], 독촉상태=v["statuses"])
        except Exception as e:
            warn(self, "공유 설정을 저장하지 못했습니다: %s" % e)
        if not first:
            self.repo = Repo(v["data_dir"])
            self.refresh()

    # ---------- 화면 구성
    def _build(self):
        c = QWidget()
        self.setCentralWidget(c)
        v = QVBoxLayout(c)
        top = QHBoxLayout()
        top.addWidget(QLabel("연도"))
        self.cb_year = QComboBox()
        self.cb_year.activated.connect(self.on_year)
        top.addWidget(self.cb_year)
        top.addWidget(QLabel("  검색(이름·부서·메모)"))
        self.q = QLineEdit()
        self.q.setPlaceholderText("이름 등을 입력")
        self.q.setClearButtonEnabled(True)
        self.q.setMinimumWidth(220)
        self.q.textChanged.connect(self.refresh_people)
        top.addWidget(self.q)
        self.chk_scope = QCheckBox("선택한 사업장 안에서만")
        self.chk_scope.toggled.connect(self.refresh_people)
        top.addWidget(self.chk_scope)
        top.addStretch()
        for t, f in (("명단 불러오기", self.do_import), ("접수현황 불러오기", self.do_jubsu), ("새로고침", self.refresh),
                     ("새해 시작", self.do_rollover), ("연도 명단 전체 삭제", self.del_year), ("설정", self.open_settings)):
            top.addWidget(btn(t, f))
        v.addLayout(top)
        self.lbl_due = QLabel("")
        self.lbl_due.setStyleSheet("color:#b9770e;font-weight:bold")
        v.addWidget(self.lbl_due)
        self.lbl_scope = QLabel("")
        self.lbl_scope.setStyleSheet("color:#2c6fbb")
        v.addWidget(self.lbl_scope)
        sp = QSplitter(Qt.Orientation.Horizontal)
        v.addWidget(sp, 1)
        left = QWidget()
        lv = QVBoxLayout(left)
        lv.setContentsMargins(0, 0, 0, 0)
        lv.addWidget(QLabel("사업장 (원청 › 하청)  [미완료 인원]"))
        self.qs = QLineEdit()
        self.qs.setPlaceholderText("사업장 검색")
        self.qs.setClearButtonEnabled(True)
        self.qs.textChanged.connect(self.refresh_tree)
        lv.addWidget(self.qs)
        self.tree = QTreeWidget()
        self.tree.setHeaderHidden(True)
        self.tree.itemSelectionChanged.connect(self.on_tree)
        lv.addWidget(self.tree, 1)
        bb = QHBoxLayout()
        for t, f in (("+ 원청", self.new_company), ("+ 하청", self.new_sub), ("선택 삭제", self.del_node), ("전체 보기", self.clear_sel)):
            bb.addWidget(btn(t, f))
        lv.addLayout(bb)
        sp.addWidget(left)
        self.nb = QTabWidget()
        sp.addWidget(self.nb)
        sp.setStretchFactor(1, 1)
        sp.setSizes([360, 1200])
        self.tabs = []
        for name, sts in TABS:
            w = QWidget()
            lay = QVBoxLayout(w)
            t = make_table(TABLE_COLS, TABLE_W)
            t.doubleClicked.connect(lambda idx, t=t: self.edit(t))
            lay.addWidget(t, 1)
            r = QHBoxLayout()
            r.addWidget(btn("상태·메모 변경 (더블클릭)", lambda t=t: self.edit(t)))
            r.addWidget(btn("전체 선택", lambda t=t: t.selectAll()))
            r.addWidget(btn("선택 삭제", lambda t=t: self.del_people(t)))
            r.addWidget(btn("이 목록 전체 삭제", lambda t=t: self.del_people(t, True)))
            r.addStretch()
            lay.addLayout(r)
            self.nb.addTab(w, name)
            self.tabs.append((t, sts))
        self._build_due()
        w = QWidget()
        lay = QVBoxLayout(w)
        self.tv_in = make_table(["날짜", "사업장", "원청", "이름", "생년월일", "유형", "챠트번호"], [100, 220, 180, 90, 90, 140, 100])
        lay.addWidget(self.tv_in, 1)
        r = QHBoxLayout()
        r.addWidget(btn("전체 선택", lambda: self.tv_in.selectAll()))
        r.addWidget(btn("선택 삭제", self.del_inflow))
        r.addWidget(btn("이 목록 전체 삭제", lambda: self.del_inflow(True)))
        r.addStretch()
        lay.addLayout(r)
        self.nb.addTab(w, "수시 유입")
        self._build_card()

    def _build_due(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        self.lbl_due_info = QLabel("")
        self.lbl_due_info.setWordWrap(True)
        lay.addWidget(self.lbl_due_info)
        self.chk_hide = QCheckBox("이미 독촉한 사람은 숨기기 (독촉 후 기준 일수 동안)")
        self.chk_hide.setChecked(True)
        self.chk_hide.toggled.connect(self.refresh_due)
        lay.addWidget(self.chk_hide)
        self.tv_due = make_table(["경과일", "검진일", "원청", "소속", "부서/공정", "이름", "생년월일", "상태", "예정", "마지막 독촉일", "최근 메모"],
                                 [70, 95, 150, 160, 130, 80, 90, 100, 80, 100, 300])
        self.tv_due.doubleClicked.connect(lambda idx: self.edit(self.tv_due))
        lay.addWidget(self.tv_due, 1)
        r = QHBoxLayout()
        r.addWidget(btn("엑셀로 내려받기 (선택한 사람 또는 전체)", self.export_due))
        r.addWidget(btn("독촉함 기록", self.remind))
        r.addWidget(btn("독촉 기록 취소", lambda: self.remind(clear=True)))
        r.addWidget(btn("상태·메모 변경", lambda: self.edit(self.tv_due)))
        r.addWidget(btn("전체 선택", lambda: self.tv_due.selectAll()))
        r.addWidget(btn("선택 삭제", lambda: self.del_people(self.tv_due)))
        r.addStretch()
        lay.addLayout(r)
        self.nb.addTab(w, "독촉 대상")

    def refresh_due(self, *a):
        days, sts = self.cfg["독촉일수"], self.cfg["독촉상태"]
        q = self.q.text().strip().lower()
        scoped = [(co, r) for co, r in self.people if self._in_scope(co, r["소속"])]
        rows, keys, flags = [], [], []
        self.due_rows = {}
        for co, rec, el, b in due_list(scoped, days, sts, hide_reminded=self.chk_hide.isChecked()):
            row = (el, b.isoformat(), co, rec["소속"], rec.get("부서", ""), rec.get("이름") or "(이름 없음)", dob_display(rec),
                   rec["상태"], rec.get("예정", ""), rec.get("독촉일", ""), _last_memo(rec))
            if q and q not in " ".join(map(str, row)).lower():
                continue
            k = "%s||%s" % (co, rec["id"])
            self.due_rows[k] = (co, rec, el, b)
            rows.append(row)
            keys.append(k)
            flags.append(False)
        prev = set(table_keys(self.tv_due))
        fill_table(self.tv_due, rows, keys, flags, prev)
        idx = self.nb.count() and [self.nb.tabText(i).startswith("독촉 대상") for i in range(self.nb.count())].index(True)
        self.nb.setTabText(idx, "독촉 대상 (%d)" % len(rows))
        self.lbl_due_info.setText("검진일로부터 %d일 이상 지난 미수검자 (대상 상태: %s). 기준은 설정에서 바꿀 수 있습니다." % (days, ", ".join(sts) or "없음"))
        allp = due_list(self.people, days, sts, hide_reminded=self.chk_hide.isChecked())
        new = sum(1 for x in allp if x[2] <= days + 2)
        self.lbl_due.setText("⏰ 검진 후 %d일이 지난 독촉 대상 %d명 (기준일 도래 후 3일 이내 %d명) — ‘독촉 대상’ 탭에서 엑셀로 내려받을 수 있습니다." % (days, len(allp), new) if allp else "")

    def export_due(self):
        keys = table_keys(self.tv_due) or table_keys(self.tv_due, selected=False)
        rows = [self.due_rows[k] for k in keys if k in self.due_rows]
        if not rows:
            info(self, "내려받을 명단이 없습니다.")
            return
        p, _ = QFileDialog.getSaveFileName(self, "독촉 대상 명단 저장", "독촉대상_%s.xlsx" % datetime.date.today().strftime("%Y%m%d"), "Excel (*.xlsx)")
        if not p:
            return
        try:
            export_due_xlsx(p, rows)
        except Exception as e:
            warn(self, "저장하지 못했습니다 (엑셀 파일이 열려 있으면 닫고 다시 시도하세요).\n%s" % e)
            return
        info(self, "%d명을 저장했습니다.\n(전체 시트 + 원청별 시트)\n\n%s" % (len(rows), p))

    def remind(self, clear=False):
        keys = table_keys(self.tv_due)
        if not keys:
            info(self, "대상을 선택하세요. (마우스로 드래그하면 여러 명을 선택할 수 있습니다)")
            return
        memo = ""
        if not clear:
            memo, ok = QInputDialog.getText(self, APP_NAME, "독촉 방법·내용 (선택, 예: 인사담당자 전화)")
            if not ok:
                return
        by_co = defaultdict(list)
        for k in keys:
            co, rid = k.split("||", 1)
            by_co[co].append(rid)
        try:
            mark_reminded(self.repo, self.year, by_co, user_name(), memo.strip(), clear)
        except TimeoutError as e:
            warn(self, str(e))
            return
        self.refresh()

    def _build_card(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        self.lbl_path = QLabel("왼쪽에서 사업장을 선택하세요")
        self.lbl_path.setStyleSheet("font-weight:bold;font-size:17px")
        lay.addWidget(self.lbl_path)
        self.lbl_inh = QLabel("")
        self.lbl_inh.setWordWrap(True)
        self.lbl_inh.setStyleSheet("color:#666")
        lay.addWidget(self.lbl_inh)
        form = QFormLayout()
        self.e_alias = QLineEdit()
        self.c_deliv = QComboBox()
        self.c_deliv.setEditable(True)
        self.c_deliv.addItems(DELIVERY)
        self.e_contact = QLineEdit()
        self.t_memo = QPlainTextEdit()
        self.t_memo.setFixedHeight(90)
        form.addRow("별칭(쉼표로 구분)", self.e_alias)
        form.addRow("결과 전달 방식", self.c_deliv)
        form.addRow("담당자/연락처", self.e_contact)
        form.addRow("메모(계약 특이사항 등)", self.t_memo)
        lay.addLayout(form)
        lay.addWidget(QLabel("단가표"))
        self.tv_price = make_table(["항목", "금액", "청구"], [240, 120, 120])
        self.tv_price.setSortingEnabled(False)
        self.tv_price.setMaximumHeight(170)
        lay.addWidget(self.tv_price)
        r = QHBoxLayout()
        self.p_it = QComboBox()
        self.p_it.setEditable(True)
        self.p_it.addItems(["", "보건증", "요추촬영", "지질(계산값)", "지질(실측값)", "혈액종합검사", "방사선(요추)", "뇌심혈관위험평가", "직무스트레스"])
        self.p_amt = QLineEdit()
        self.p_amt.setPlaceholderText("금액")
        self.p_bill = QComboBox()
        self.p_bill.addItems(BILLING)
        for x in (self.p_it, self.p_amt, self.p_bill):
            r.addWidget(x)
        r.addWidget(btn("추가", self.price_add))
        r.addWidget(btn("선택 삭제", self.price_del))
        lay.addLayout(r)
        lay.addWidget(QLabel("엑셀 메모에서 찾은 단가 후보"))
        self.tv_hint = make_table(["항목", "금액", "건수"], [240, 120, 80])
        self.tv_hint.setMaximumHeight(130)
        lay.addWidget(self.tv_hint)
        lay.addWidget(btn("선택 후보를 단가표에 적용", self.hint_apply))
        r = QHBoxLayout()
        r.addWidget(btn("카드 저장", self.card_save))
        r.addWidget(btn("올해 계약 확인 완료", self.card_confirm))
        self.b_move = btn("원청 변경(하청 이동)", self.card_move)
        r.addWidget(self.b_move)
        r.addWidget(btn("이 사업장 삭제", self.del_node))
        r.addStretch()
        lay.addLayout(r)
        lay.addStretch()
        self.nb.addTab(w, "사업장 카드")

    # ---------- 새로고침
    def on_year(self, *a):
        self.year = int(self.cb_year.currentText())
        self.refresh()

    def auto(self):
        if QApplication.activeModalWidget():
            return
        sig = data_signature(self.repo, self.year)
        if sig != self._sig:
            self.refresh()

    def refresh(self):
        try:
            self.cards = self.repo.cards()
            self.cfg = get_config(self.repo)
            years = sorted(set(self.repo.years()) | {self.year})
            self.cb_year.blockSignals(True)
            self.cb_year.clear()
            self.cb_year.addItems([str(y) for y in years])
            self.cb_year.setCurrentText(str(self.year))
            self.cb_year.blockSignals(False)
            self.people = [(co, rec) for co in self.cards for rec in self.repo.people(co, self.year).values()]
            self._sig = data_signature(self.repo, self.year)
        except Exception as e:
            warn(self, "데이터를 읽는 중 문제가 발생했습니다.\n%s" % e)
            return
        self.refresh_tree()
        self.refresh_people()
        self.refresh_inflow()
        self.load_card()

    def refresh_tree(self):
        qs = norm_co(self.qs.text())
        oc, sc = Counter(), Counter()
        for co, rec in self.people:
            if rec["상태"] in OPEN_STATUSES:
                oc[co] += 1
                sc[(co, rec["소속"])] += 1
        self.tree.blockSignals(True)
        self.tree.clear()
        keep = None
        for co in sorted(self.cards):
            c = self.cards[co]
            names = [co] + c.get("별칭", []) + list(c.get("하청", {})) + [a for h in c.get("하청", {}).values() for a in h.get("별칭", [])]
            if qs and not any(qs in norm_co(n) for n in names):
                continue
            warn_mark = " ⚠" if c.get("계약확인", {}).get(str(self.year)) is False else ""
            it = QTreeWidgetItem(["%s  [%d]%s" % (co, oc[co], warn_mark)])
            it.setData(0, UR, (co, None))
            self.tree.addTopLevelItem(it)
            if self.sel and self.sel == (co, None):
                keep = it
            for h in sorted(c.get("하청", {})):
                ch = QTreeWidgetItem(["%s  [%d]" % (h, sc[(co, h)])])
                ch.setData(0, UR, (co, h))
                it.addChild(ch)
                if self.sel and self.sel == (co, h):
                    keep = ch
                    it.setExpanded(True)
            if qs:
                it.setExpanded(True)
        if keep:
            self.tree.setCurrentItem(keep)
        self.tree.blockSignals(False)

    def on_tree(self):
        it = self.tree.currentItem()
        if not it:
            return
        self.sel = tuple(it.data(0, UR))
        self.refresh_people()
        self.refresh_inflow()
        self.load_card()

    def clear_sel(self):
        self.sel = None
        self.tree.blockSignals(True)
        self.tree.clearSelection()
        self.tree.setCurrentItem(None)
        self.tree.blockSignals(False)
        self.refresh_people()
        self.refresh_inflow()
        self.load_card()

    def _match_sel(self, co, sub):
        if not self.sel:
            return True
        return co == self.sel[0] and (self.sel[1] is None or sub == self.sel[1])

    def _in_scope(self, co, sub):
        """검색어가 있으면 기본은 전체 사업장에서 찾고, ‘선택한 사업장 안에서만’을 켜면 선택 범위로 제한합니다."""
        if self.q.text().strip() and not self.chk_scope.isChecked():
            return True
        return self._match_sel(co, sub)

    def refresh_people(self, *a):
        q = self.q.text().strip().lower()
        scope = "선택한 사업장: %s" % (self.sel[0] if not self.sel or not self.sel[1] else "%s › %s" % self.sel) if self.sel else "전체 사업장"
        if q:
            scope = "🔎 ‘%s’ — %s에서 검색 중" % (self.q.text().strip(), "선택한 사업장 안" if self.chk_scope.isChecked() and self.sel else "전체 사업장")
        self.lbl_scope.setText("범위: " + scope)
        counts = []
        for i, (t, sts) in enumerate(self.tabs):
            prev = set(table_keys(t))
            rows, keys, flags = [], [], []
            for co, rec in self.people:
                if rec["상태"] not in sts or not self._in_scope(co, rec["소속"]):
                    continue
                hist = rec.get("이력", [])
                orig = rec.get("원본", {})
                last = hist[-1]["text"] if hist and not hist[-1]["text"].startswith("엑셀에서 불러옴") else " / ".join(orig.get(k, "") for k in ("비고1", "특이사항") if orig.get(k))
                row = (co, rec["소속"], rec.get("부서", ""), rec.get("이름") or "(이름 없음)", dob_display(rec), rec.get("검진일", ""),
                       " ".join(k for k, v in rec.get("항목", {}).items() if v not in ("비대상", "X", "제외")),
                       rec["상태"] + (" ❗" if rec.get("확인필요") else ""), rec.get("예정", ""), last.replace("\n", " ")[:80])
                if q and q not in " ".join(row).lower():
                    continue
                rows.append(row)
                keys.append("%s||%s" % (co, rec["id"]))
                flags.append(bool(rec.get("확인필요")))
            fill_table(t, rows, keys, flags, prev)
            self.nb.setTabText(i, "%s (%d)" % (TABS[i][0], len(rows)))
            counts.append(len(rows))
        if q:
            self.lbl_scope.setText(self.lbl_scope.text() + " → 총 %d명" % (counts[0] + counts[4] + counts[5]))
        self.refresh_due()

    def refresh_inflow(self):
        rows, keys = [], []
        for x in self.repo.inflow(self.year):
            if self.sel and (x["원청"] != self.sel[0] or (self.sel[1] and x["하청"] != self.sel[1])):
                continue
            rows.append((x["날짜"], x["사업장"], x["원청"], x["이름"], x["dob6"], x["유형"], x["챠트"]))
            keys.append(x["key"])
        fill_table(self.tv_in, rows, keys)

    def edit(self, t):
        items = []
        for k in table_keys(t):
            co, rid = k.split("||", 1)
            rec = self.repo.people(co, self.year).get(rid)
            if rec:
                items.append((co, rec))
        if items and PersonDialog(self, items).exec():
            self.refresh()

    # ---------- 사업장 카드
    def _target(self):
        if not self.sel or self.sel[0] not in self.cards:
            return None, None
        c = self.cards[self.sel[0]]
        return c, (c if self.sel[1] is None else c.get("하청", {}).get(self.sel[1]))

    def _set_rows(self, t, rows):
        t.setRowCount(len(rows))
        for i, r in enumerate(rows):
            for j, v in enumerate(r):
                t.setItem(i, j, QTableWidgetItem(str(v)))

    def load_card(self):
        c, t = self._target()
        self._set_rows(self.tv_price, [])
        self.tv_hint.setSortingEnabled(False)
        self._set_rows(self.tv_hint, [])
        self.e_alias.clear()
        self.c_deliv.setCurrentText("")
        self.e_contact.clear()
        self.t_memo.clear()
        if not c or t is None:
            self.lbl_path.setText("왼쪽에서 사업장을 선택하세요")
            self.lbl_inh.setText("")
            return
        sub = self.sel[1]
        self.lbl_path.setText(("%s  ›  %s (하청)" % (self.sel[0], sub)) if sub else "%s (원청)" % self.sel[0])
        inh = ""
        if sub:
            inh = "비어 있는 항목은 원청 설정을 따릅니다 (원청: 결과 전달=%s, 담당자=%s)" % (c.get("결과전달") or "-", c.get("담당자") or "-")
        if c.get("계약확인", {}).get(str(self.year)) is False:
            inh += ("\n" if inh else "") + "⚠ %s년 계약 확인이 필요합니다 (전년도 단가표를 복사해 둔 상태입니다)." % self.year
        self.lbl_inh.setText(inh)
        self.e_alias.setText(", ".join(t.get("별칭", [])))
        self.c_deliv.setCurrentText(t.get("결과전달", ""))
        self.e_contact.setText(t.get("담당자", ""))
        self.t_memo.setPlainText(t.get("메모", ""))
        rows = t.get("계약", {}).get(str(self.year))
        if rows is None and sub:
            rows = c.get("계약", {}).get(str(self.year), [])
        self._set_rows(self.tv_price, [(x["항목"], x["금액"], x["청구"]) for x in rows or []])
        hints = []
        for it, d in c.get("단가후보", {}).get(sub or "@원청", {}).items():
            for amt, n in d.items():
                hints.append((it, amt, n))
        self._set_rows(self.tv_hint, hints)
        self.tv_hint.setSortingEnabled(True)
        self.b_move.setEnabled(bool(sub))

    def price_add(self):
        it = self.p_it.currentText().strip()
        if it:
            n = self.tv_price.rowCount()
            self.tv_price.setRowCount(n + 1)
            for j, v in enumerate((it, self.p_amt.text().strip(), self.p_bill.currentText())):
                self.tv_price.setItem(n, j, QTableWidgetItem(v))
            self.p_it.setCurrentText("")
            self.p_amt.clear()

    def price_del(self):
        for r in sorted({i.row() for i in self.tv_price.selectionModel().selectedRows()}, reverse=True):
            self.tv_price.removeRow(r)

    def hint_apply(self):
        for r in sorted({i.row() for i in self.tv_hint.selectionModel().selectedRows()}):
            it, amt = self.tv_hint.item(r, 0).text(), self.tv_hint.item(r, 1).text()
            n = self.tv_price.rowCount()
            self.tv_price.setRowCount(n + 1)
            for j, v in enumerate((it, amt, "무료" if amt == "무료" else "미정")):
                self.tv_price.setItem(n, j, QTableWidgetItem(v))

    def card_save(self):
        c, t = self._target()
        if not c:
            return
        fields = {"별칭": [a.strip() for a in self.e_alias.text().split(",") if a.strip()],
                  "결과전달": self.c_deliv.currentText().strip(), "담당자": self.e_contact.text().strip(),
                  "메모": self.t_memo.toPlainText().strip()}
        prices = [{"항목": self.tv_price.item(r, 0).text(), "금액": self.tv_price.item(r, 1).text(), "청구": self.tv_price.item(r, 2).text()}
                  for r in range(self.tv_price.rowCount())]
        try:
            update_card(self.repo, self.sel[0], self.sel[1], fields, self.year, prices)
        except TimeoutError as e:
            warn(self, str(e))
            return
        self.refresh()

    def card_confirm(self):
        if self.sel:
            confirm_contract(self.repo, self.sel[0], self.year)
            self.refresh()

    def card_move(self):
        if not self.sel or not self.sel[1]:
            return
        names = [n for n in sorted(self.cards) if n != self.sel[0]]
        dst, ok = QInputDialog.getItem(self, APP_NAME, "이동할 원청을 고르거나 새 이름을 입력하세요.", names, 0, True)
        if not ok or not dst.strip():
            return
        n = move_sub(self.repo, self.sel[0], self.sel[1], dst.strip(), user_name())
        info(self, "%s 이동 완료 (미수검자 %d명 포함)" % (self.sel[1], n))
        self.sel = (dst.strip(), self.sel[1])
        self.refresh()

    def new_company(self):
        n, ok = QInputDialog.getText(self, APP_NAME, "원청(또는 독립 사업장) 이름")
        if ok and n.strip():
            add_company(self.repo, n.strip())
            self.sel = (n.strip(), None)
            self.refresh()

    def new_sub(self):
        if not self.sel:
            info(self, "먼저 원청을 선택하세요.")
            return
        n, ok = QInputDialog.getText(self, APP_NAME, "%s 의 하청 이름" % self.sel[0])
        if ok and n.strip():
            add_sub(self.repo, self.sel[0], n.strip())
            self.sel = (self.sel[0], n.strip())
            self.refresh()

    # ---------- 삭제
    def _confirm_big(self, msg, n):
        if n < 30:
            return yes(self, msg)
        a, ok = QInputDialog.getText(self, APP_NAME, msg + "\n\n진행하려면 아래에 ‘삭제’ 라고 입력하세요.")
        return ok and a.strip() == "삭제"

    def _delete_ids(self, by_co, tomb):
        try:
            return sum(delete_people(self.repo, co, self.year, ids, user_name(), tomb) for co, ids in by_co.items())
        except TimeoutError as e:
            warn(self, str(e))
            return None

    def del_node(self):
        if not self.sel:
            info(self, "왼쪽에서 삭제할 사업장을 선택하세요.")
            return
        co, sub = self.sel
        try:
            if sub:
                n = count_people(self.repo, co, sub)
                box = QMessageBox(self)
                box.setWindowTitle(APP_NAME)
                box.setText("하청 ‘%s’ (원청: %s) 을(를) 삭제합니다.\n소속 인원 %d명 (모든 연도)" % (sub, co, n))
                b1 = box.addButton("인원도 함께 삭제 (휴지통 보관)", QMessageBox.ButtonRole.AcceptRole)
                b2 = box.addButton("인원은 원청 소속으로 이동", QMessageBox.ButtonRole.AcceptRole)
                box.addButton("취소", QMessageBox.ButtonRole.RejectRole)
                box.exec()
                if box.clickedButton() not in (b1, b2):
                    return
                delete_sub(self.repo, co, sub, box.clickedButton() is b1, user_name())
                self.sel = (co, None)
            else:
                n = count_people(self.repo, co)
                subs = len(self.cards.get(co, {}).get("하청", {}))
                if not yes(self, "원청 ‘%s’ 을(를) 삭제합니다.\n\n하청 %d곳, 모든 연도 인원 %d명이 함께 _휴지통 폴더로 이동합니다.\n(필요하면 휴지통 폴더의 내용을 데이터 폴더로 되돌려 복구할 수 있습니다)\n\n계속할까요?" % (co, subs, n)):
                    return
                delete_company(self.repo, co, user_name())
                self.sel = None
        except TimeoutError as e:
            warn(self, str(e))
            return
        self.refresh()

    def del_people(self, t, all_=False):
        keys = table_keys(t, selected=not all_)
        if not keys:
            info(self, "삭제할 항목이 없습니다." if all_ else "삭제할 항목을 선택하세요. (마우스로 드래그하면 여러 명을 선택할 수 있습니다)")
            return
        if all_:
            msg = "이 목록에 보이는 %d명을 모두 삭제합니다.\n(휴지통에 보관됩니다. 같은 엑셀을 다시 불러오면 다시 들어옵니다)" % len(keys)
        else:
            msg = "선택한 %d명을 삭제할까요?\n(휴지통에 보관되며, 같은 엑셀을 다시 불러와도 되살아나지 않습니다)" % len(keys)
        if not self._confirm_big(msg, len(keys)):
            return
        by_co = defaultdict(list)
        for k in keys:
            co, rid = k.split("||", 1)
            by_co[co].append(rid)
        if self._delete_ids(by_co, tomb=not all_) is not None:
            self.refresh()

    def del_year(self):
        scope = "모든 사업장" if not self.sel else (self.sel[0] if not self.sel[1] else "%s › %s" % self.sel)
        by_co = defaultdict(list)
        for co, rec in self.people:
            if self._match_sel(co, rec["소속"]):
                by_co[co].append(rec["id"])
        n = sum(len(v) for v in by_co.values())
        if not n:
            info(self, "삭제할 명단이 없습니다.")
            return
        msg = "%d년도 명단 전체를 삭제합니다.\n\n범위: %s\n인원: %d명 (모든 상태 포함)\n\n휴지통에 보관되며, 사업장 카드는 그대로 남습니다.\n같은 엑셀을 다시 불러오면 다시 들어옵니다." % (self.year, scope, n)
        if not self._confirm_big(msg, max(n, 30)):
            return
        if self._delete_ids(by_co, tomb=False) is not None:
            self.refresh()

    def del_inflow(self, all_=False):
        keys = table_keys(self.tv_in, selected=not all_)
        if not keys:
            info(self, "삭제할 항목이 없습니다." if all_ else "삭제할 항목을 선택하세요.")
            return
        if yes(self, "%s %d건을 목록에서 삭제할까요?" % ("목록 전체" if all_ else "선택한", len(keys))):
            delete_inflow(self.repo, self.year, keys)
            self.refresh()

    # ---------- 불러오기·새해
    def do_import(self):
        p, _ = QFileDialog.getOpenFileName(self, "명단/접수파일 엑셀 선택", "", "Excel (*.xlsx *.xlsm *.xls)")
        if p and ImportDialog(self, p).exec():
            self.refresh()

    def do_jubsu(self):
        p, _ = QFileDialog.getOpenFileName(self, "누리온 접수현황 엑셀 선택", "", "Excel (*.xls *.xlsx)")
        if not p:
            return
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            S = apply_jubsu(self.repo, p, self.year, user_name())
        except Exception as e:
            QApplication.restoreOverrideCursor()
            warn(self, "접수현황을 처리하지 못했습니다.\n%s" % e)
            return
        QApplication.restoreOverrideCursor()
        info(self, "접수현황 대조 결과\n\n" + "\n".join("%s: %d" % (k, v) for k, v in S.items()))
        self.refresh()

    def do_rollover(self):
        new, ok = QInputDialog.getInt(self, APP_NAME, "새로 시작할 연도", self.year + 1, 2000, 2100)
        if not ok:
            return
        carry = yes(self, "%d년도의 미완료자(처리 필요·개인·내원 예정·타병원)를 %d년도로 이월할까요?\n\n※ 사업장 계약(단가표)은 항상 복사되고 ‘확인 필요’ 표시가 붙습니다." % (self.year, new))
        n = rollover(self.repo, self.year, new, carry, user_name())
        self.year = new
        info(self, "%d년도를 시작했습니다. (이월 %d명)" % (new, n))
        self.refresh()


def run_gui():
    app = QApplication(sys.argv)
    fams = QFontDatabase.families()
    for f in ("Malgun Gothic", "맑은 고딕", "Noto Sans CJK KR", "NanumGothic"):
        if f in fams:
            app.setFont(QFont(f, 10))
            break
    win = MainWindow()
    if win.ok:
        win.show()
        sys.exit(app.exec())


if __name__ == "__main__":
    run_gui()
