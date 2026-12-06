# -*- coding: utf-8 -*-
"""采集公开实验报告语料（GitHub 开源仓库），用于统计「人写报告长什么样」。

用法：
    python scripts/collect_corpus.py --target 500
    python scripts/collect_corpus.py --target 500 --minutes 12
    python scripts/collect_corpus.py --target 500 --max-repos 300 --workers 8

产出（技能内 corpus/，仅在本地用于统计，不参与分发）：
    manifest.json   仓库清单 + 每份样本的来源与字数（不含正文）
    texts.jsonl.gz  样本正文
    _cache/         原始下载缓存（可删）

设计要点（都是上一版踩过的坑）：
  1. 只抽 .md/.txt 产出率极低 —— 大量报告是 docx/pdf，必须一起抽。
  2. 搜索结果是按 star 排的，前 100 个里一堆 star 高但无关的仓库 —— 必须按
     仓库名/描述的相关性重排，先啃最像的。
  3. 一次跑满 500 份可能跑很久 —— 必须有 --minutes 时间预算，到点就把已采到的写盘。
  4. 中途崩了不能全丢 —— 每采到一批就增量落盘。

伦理与边界：只采 GitHub 公开仓库的文本，只做统计与风格基线，
不复制、不二次发布原文；manifest 里保留来源 URL 以便追溯。
"""

import argparse
import gzip
import hashlib
import io
import json
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
CORPUS = os.path.join(SKILL, "corpus")
CACHE = os.path.join(tempfile.gettempdir(), "lab_report_corpus")

# 搜索接口未认证时 10 次/分钟，且带 in:name 的中文查询会直接返回 0
# （实测：q=实验报告 in:name → total_count=0；q=物理实验报告 → 199）。
# 所以查询词一律不带 in: 限定，靠「相关性重排」提纯。
QUERIES = [
    "物理实验报告",
    "实验报告 模板",
    "实验报告 大学",
    "电路 实验报告",
    "电子技术 实验报告",
    "传感器 实验报告",
    "自动控制 实验报告",
    "lab report 实验",
]

# 仓库名/描述里出现这些词，说明大概率真是报告仓库
_NAME_HINTS = ("实验报告", "实验", "报告", "lab", "report", "coursework",
               "homework", "assignment", "物理实验", "电子", "传感器", "自动控制")

KEYWORDS = ("实验目的", "实验原理", "实验步骤", "实验内容", "数据分析",
            "实验结果", "实验仪器", "实验小结", "误差分析", "实验报告",
            "实验数据", "数据处理", "思考题", "实验心得")

TEXT_EXT = (".md", ".markdown", ".txt")
DOC_EXT = (".docx", ".pdf")
ALL_EXT = TEXT_EXT + DOC_EXT

MAX_BLOB = 400_000          # 单文件解压后上限（400 KB 文本已足够长）
MIN_CHARS = 800
MAX_CHARS = 60000
UA = {"User-Agent": "lab-report-corpus/1.1 (local research)"}

_lock = threading.Lock()
_seen_hashes = set()
_deadline = 0.0


def _get(url, timeout=45, retries=2):
    req = urllib.request.Request(url, headers=UA)
    last = None
    for _ in range(retries):
        if _deadline and time.time() > _deadline:
            raise TimeoutError("deadline")
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except Exception as e:
            last = e
            time.sleep(1.2)
    raise last


# ---------------------------------------------------------------- 搜索

def _score(repo):
    """仓库名/描述的相关性打分；同分看 star，但 star 只占很小权重。"""
    blob = (repo["full_name"] + " " + repo["desc"]).lower()
    hit = sum(1 for k in _NAME_HINTS if k.lower() in blob)
    # 名字里带「实验报告」的权重最高，其次是「实验」，再次是 report/lab
    score = hit * 10 + min(repo["stars"], 9)
    if "实验报告" in repo["full_name"]:
        score += 15
    if repo["size_kb"] and repo["size_kb"] <= 2000:
        score += 3          # 小而精的报告仓库，比资源合集好用
    return score


def search_repos(max_repos, pages=2):
    """按关键词搜仓库，去重后按相关性重排。

    搜索接口未认证只有 10 次/分钟，撞 403 要等一分钟，所以：
      · 每次请求之间强制间隔 6.5 秒
      · 403 就冷却 65 秒再来一次，不浪费查询词
      · 某页不足 100 条说明到底了，不再翻页
    """
    got, seen = [], set()
    last_req = [0.0]

    def _api(url):
        for attempt in range(4):
            gap = 6.5 - (time.time() - last_req[0])
            if gap > 0:
                time.sleep(gap)
            last_req[0] = time.time()
            try:
                return _get(url, timeout=30, retries=1)
            except Exception as e:
                code = getattr(e, "code", None)
                if code == 403:
                    print("      搜索限流，冷却 65 秒 …", file=sys.stderr)
                    time.sleep(65)
                    continue
                # IncompleteRead / 连接中断：GitHub 长响应偶发，退一步重试
                print("      重试（%s）…" % type(e).__name__, file=sys.stderr)
                time.sleep(2.0)
        return None

    for q in QUERIES:
        for page in range(1, pages + 1):
            if _deadline and time.time() > _deadline:
                break
            url = ("https://api.github.com/search/repositories?q=%s"
                   "&sort=stars&order=desc&per_page=100&page=%d"
                   % (urllib.parse.quote(q), page))
            try:
                raw = _api(url)
                if raw is None:
                    break
                data = json.loads(raw.decode("utf-8"))
            except Exception as e:
                print("  search fail %s p%d: %s" % (q, page, e), file=sys.stderr)
                break
            items = data.get("items") or []
            for it in items:
                fn = it.get("full_name")
                if not fn or fn in seen:
                    continue
                seen.add(fn)
                got.append({
                    "full_name": fn,
                    "size_kb": it.get("size") or 0,
                    "stars": it.get("stargazers_count") or 0,
                    "desc": (it.get("description") or "")[:120],
                    "branch": it.get("default_branch") or "main",
                    "html": it.get("html_url"),
                })
                if len(got) >= max_repos:
                    break
            print("      %s p%d → %d 条（累计 %d）" % (q, page, len(items), len(got)),
                  file=sys.stderr)
            if len(items) < 100:        # 最后一页
                break
        if len(got) >= max_repos:
            break
    got.sort(key=_score, reverse=True)
    return got


# ---------------------------------------------------------------- 文本抽取

def _docx_text(blob):
    """docx → 纯文本（段落 + 表格按行拼）。"""
    try:
        from docx import Document
    except Exception:
        return ""
    try:
        d = Document(io.BytesIO(blob))
    except Exception:
        return ""
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def _pdf_text(blob):
    """pdf → 纯文本；页数过多说明是扫描件合集/书籍，跳过。"""
    try:
        import fitz
    except Exception:
        return ""
    try:
        doc = fitz.open(stream=blob, filetype="pdf")
    except Exception:
        return ""
    try:
        if doc.page_count > 40:
            return ""           # 几十页以上基本不是单份学生报告
        return "\n".join(p.get_text() for p in doc)
    finally:
        try:
            doc.close()
        except Exception:
            pass


def _looks_like_report(text, path=""):
    """判断一段文本是不是实验报告正文。

    命中 3 个以上结构词 → 是；
    命中 2 个且有一定篇幅 → 是；
    只命中 1 个但路径/内容明确写着「实验报告」且超过 1500 字 → 也算。
    """
    if not (MIN_CHARS <= len(text) <= MAX_CHARS):
        return False
    hits = sum(1 for k in KEYWORDS if k in text)
    if hits >= 3:
        return True
    if hits >= 2:
        return True
    low = (path or "").lower()
    if hits >= 1 and len(text) >= 1500 and (
            "实验" in low or "报告" in low or "report" in low or "lab" in low):
        return True
    return False


def _clean(text):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+\n", "\n", text)
    text = re.sub(r"\n{4,}", "\n\n\n", text)
    return text.strip()


# ---------------------------------------------------------------- 单仓库

def harvest_repo(repo):
    """下载仓库 zip，抽出像实验报告的 md/txt/docx/pdf。"""
    fn, branch = repo["full_name"], repo["branch"]
    blob = None
    used_ref = branch
    for ref in (branch, "master", "main"):
        if _deadline and time.time() > _deadline:
            return []
        url = "https://codeload.github.com/%s/zip/refs/heads/%s" % (fn, ref)
        try:
            blob = _get(url)
            used_ref = ref
            break
        except Exception:
            continue
    if not blob:
        return []

    try:
        zf = zipfile.ZipFile(io.BytesIO(blob))
    except Exception:
        return []

    out = []
    for info in zf.infolist():
        if info.is_dir():
            continue
        name = info.filename
        low = name.lower()
        if not low.endswith(ALL_EXT):
            continue
        if info.file_size < MIN_CHARS or info.file_size > MAX_BLOB:
            continue
        if any(seg in low for seg in ("/node_modules/", "/.git/", "/vendor/",
                                      "/dist/", "/build/", "/.venv/")):
            continue
        # 文档类体积大，先看名字像不像报告，避免解一堆无关 pdf
        if low.endswith(DOC_EXT):
            nice = os.path.basename(low)
            if not any(k in nice for k in ("实验", "报告", "lab", "report",
                                           "报告", "作业", "hw", "course")):
                continue
        try:
            raw = zf.read(info)
        except Exception:
            continue

        if low.endswith(".docx"):
            text = _docx_text(raw)
        elif low.endswith(".pdf"):
            text = _pdf_text(raw)
        else:
            text = raw.decode("utf-8", "ignore")

        text = _clean(text)
        if not _looks_like_report(text, name):
            continue

        h = hashlib.sha1(re.sub(r"\s+", "", text).encode("utf-8")).hexdigest()
        with _lock:
            if h in _seen_hashes:
                continue
            _seen_hashes.add(h)
        out.append({
            "repo": fn,
            "ref": used_ref,
            "path": name,
            "url": "https://github.com/%s/blob/%s/%s" % (
                fn, used_ref, urllib.parse.quote(name)),
            "chars": len(text),
            "sha1": h,
            "text": text,
        })
    return out


# ---------------------------------------------------------------- 落盘

def _write(samples, repos_examined, note=""):
    os.makedirs(CORPUS, exist_ok=True)
    tmp = os.path.join(CORPUS, "texts.jsonl.gz.tmp")
    with gzip.open(tmp, "wt", encoding="utf-8") as f:
        for s in samples:
            row = {k: s[k] for k in ("repo", "path", "url", "chars", "sha1")}
            row["text"] = s["text"]
            f.write(json.dumps(row, ensure_ascii=False) + "\n")
    os.replace(tmp, os.path.join(CORPUS, "texts.jsonl.gz"))

    by_repo = {}
    for s in samples:
        by_repo[s["repo"]] = by_repo.get(s["repo"], 0) + 1
    manifest = {
        "collected_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "queries": QUERIES,
        "repos_examined": repos_examined,
        "samples": len(samples),
        "repos_with_samples": len(by_repo),
        "chars_total": sum(s["chars"] for s in samples),
        "note": note,
        "sources": [{"repo": k, "samples": v} for k, v in
                    sorted(by_repo.items(), key=lambda kv: -kv[1])],
        "files": [{"repo": s["repo"], "path": s["path"], "url": s["url"],
                   "chars": s["chars"]} for s in samples],
    }
    with open(os.path.join(CORPUS, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)
    return manifest


# ---------------------------------------------------------------- 主流程

def _load_existing():
    """断点续采：把已采到的样本读回内存，并返回已考察过的仓库名集合。"""
    path = os.path.join(CORPUS, "texts.jsonl.gz")
    samples, repos = [], set()
    if not os.path.exists(path):
        return samples, repos
    try:
        with gzip.open(path, "rt", encoding="utf-8") as f:
            for line in f:
                try:
                    row = json.loads(line)
                except Exception:
                    continue
                h = row.get("sha1")
                if h:
                    _seen_hashes.add(h)
                repos.add(row.get("repo"))
                samples.append({
                    "repo": row.get("repo"), "ref": row.get("ref", ""),
                    "path": row.get("path"), "url": row.get("url"),
                    "chars": row.get("chars") or len(row.get("text") or ""),
                    "sha1": h, "text": row.get("text") or "",
                })
    except Exception as e:
        print("  续采读取失败（忽略，从头来）：%s" % e, file=sys.stderr)
    return samples, repos


def _pid_alive(pid):
    """Windows 下判断 pid 是否还活着（不依赖 psutil）。"""
    try:
        import ctypes
        h = ctypes.windll.kernel32.OpenProcess(0x1000, False, int(pid))
        if not h:
            return False
        ctypes.windll.kernel32.CloseHandle(h)
        return True
    except Exception:
        return False


def _acquire_lock():
    """同一份语料只允许一个进程写。

    踩过的坑：两个采集进程同时往 corpus/ 写，日志和 manifest 互相覆盖，
    数字对不上还查不出原因。这里用 pid 文件挡住第二个进程。
    """
    os.makedirs(CORPUS, exist_ok=True)
    lock = os.path.join(CORPUS, ".lock")
    if os.path.exists(lock):
        try:
            pid = int(open(lock, encoding="utf-8").read().strip())
        except Exception:
            pid = 0
        if pid and pid != os.getpid() and _pid_alive(pid):
            print("已有采集进程在跑（pid=%d），不要开第二个。" % pid, file=sys.stderr)
            print("确认它已经死了的话，删掉 %s 再跑。" % lock, file=sys.stderr)
            return False
    with open(lock, "w", encoding="utf-8") as f:
        f.write(str(os.getpid()))
    return True


def _release_lock():
    try:
        os.remove(os.path.join(CORPUS, ".lock"))
    except Exception:
        pass


def main(argv=None):
    global _deadline
    ap = argparse.ArgumentParser(description="采集公开实验报告语料")
    ap.add_argument("--target", type=int, default=500, help="目标样本数")
    ap.add_argument("--max-repos", type=int, default=400, help="最多考察多少个仓库")
    ap.add_argument("--pages", type=int, default=2, help="每个查询取几页")
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--minutes", type=float, default=0,
                    help="时间预算（分钟），到点把已采到的写盘退出")
    ap.add_argument("--keep-cache", action="store_true")
    ap.add_argument("--resume", action="store_true",
                    help="续采：保留已有样本，跳过已考察过的仓库")
    ap.add_argument("--query", action="append", default=[],
                    help="追加查询词（可重复），用于补量时换方向搜")
    args = ap.parse_args(argv)

    if args.query:
        QUERIES.extend(args.query)

    if args.minutes > 0:
        _deadline = time.time() + args.minutes * 60

    os.makedirs(CORPUS, exist_ok=True)
    os.makedirs(CACHE, exist_ok=True)
    if not _acquire_lock():
        return 2

    samples, done_repos = _load_existing() if args.resume else ([], set())
    if samples:
        print("[0/3] 续采：已有 %d 份，来自 %d 个仓库"
              % (len(samples), len(done_repos)), file=sys.stderr)

    print("[1/3] 搜索仓库 …", file=sys.stderr)
    repos = search_repos(args.max_repos, args.pages)
    print("      候选仓库 %d 个（已按相关性重排）" % len(repos), file=sys.stderr)
    if done_repos:
        before = len(repos)
        repos = [r for r in repos if r["full_name"] not in done_repos]
        print("      跳过已采过的 %d 个，剩 %d 个" % (before - len(repos), len(repos)),
              file=sys.stderr)

    # 超大仓库是资源合集，性价比低；空仓库直接跳过
    repos = [r for r in repos if 0 < r["size_kb"] <= 8000]
    print("      体积过滤后 %d 个" % len(repos), file=sys.stderr)
    if not repos:
        _write(samples, len(done_repos), "no new repos")
        print(json.dumps({"samples": len(samples)}, ensure_ascii=False))
        return 0 if samples else 1

    # 续采时 samples 已带着旧样本进来，目标按总数算
    done, examined, last_flush = 0, 0, time.time()
    print("[2/3] 下载并抽取文本 …（已有 %d 份）" % len(samples), file=sys.stderr)

    pool = ThreadPoolExecutor(max_workers=args.workers)
    futs = {pool.submit(harvest_repo, r): r for r in repos}
    stopped = False
    try:
        for fut in as_completed(futs):
            done += 1
            examined += 1
            try:
                got = fut.result()
            except Exception as e:
                got = []
                if "deadline" not in str(e):
                    print("      fail %s: %s" % (futs[fut]["full_name"], e),
                          file=sys.stderr)
            if got:
                samples.extend(got)
                print("      [%d/%d] %s +%d（累计 %d）" % (
                    done, len(repos), futs[fut]["full_name"], len(got),
                    len(samples)), file=sys.stderr)

            # 每 60 秒增量落盘，跑到一半被杀也不白干
            if time.time() - last_flush > 60:
                _write(samples, examined, "in-progress")
                last_flush = time.time()

            if len(samples) >= args.target:
                print("      达标 %d 份，收工" % len(samples), file=sys.stderr)
                stopped = True
                break
            if _deadline and time.time() > _deadline:
                print("      时间到，先收已采到的 %d 份" % len(samples),
                      file=sys.stderr)
                stopped = True
                break
    finally:
        pool.shutdown(wait=False, cancel_futures=True)

    samples = samples[:args.target]
    print("[3/3] 写盘 …", file=sys.stderr)
    note = "target-reached" if stopped and len(samples) >= args.target else (
        "time-budget" if args.minutes else "exhausted")
    manifest = _write(samples, examined, note)

    if not args.keep_cache:
        shutil.rmtree(CACHE, ignore_errors=True)

    print(json.dumps({k: manifest[k] for k in
                      ("samples", "repos_with_samples", "chars_total", "note")},
                     ensure_ascii=False))

    # 提前收工时还有一堆下载线程在跑；ThreadPoolExecutor 的线程非守护，
    # 正常 return 会被解释器 join 住，进程看起来「跑完了却不退出」。
    # 结果已经落盘，这里直接硬退出。
    if stopped:
        _release_lock()
        sys.stdout.flush()
        sys.stderr.flush()
        os._exit(0)
    _release_lock()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
