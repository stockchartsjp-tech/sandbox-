"""Qr1 から銘柄ごとの値を読み取り、Excel に書き出す(初版)。

使い方(詳しくは README.md):
    # 画面の構造を調べる(最初に1回)
    python qr1_fetch.py --inspect 7203

    # 本番: 入力Excelの「コード」列の銘柄について、見出しに並べた項目を取得
    python qr1_fetch.py --input 銘柄リスト.xlsx

ログイン情報は環境変数 QR1_USER / QR1_PASS、無ければ実行時に入力する。
--manual-login を付けると、ブラウザで自分でログインしてから続行できる。

【推測】Qr1 の画面部品は実画面を見ずに qr1_config.json に仮置きしている。
"""

from __future__ import annotations

import argparse
import datetime as dt
import getpass
import json
import os
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from playwright.sync_api import BrowserContext, Frame, Page, sync_playwright

HERE = Path(__file__).resolve().parent
CODE_HEADER_CANDIDATES = ("コード", "銘柄コード", "code", "Code")
TIME_HEADER = "取得時刻"

# 画面上で「ラベル文字列」を探し、その後ろにある値を返す。
# 画面の文字を「見えている末端要素」の並び(文書順)として扱い、
# ラベルの offset 個あとの要素を値とみなす(既定 1 = すぐ後ろ)。
# Qr1 の銘柄画面は「O 3,410 9:00」「PER 11.2」のようにラベルの直後に値が並ぶ(2026-12-04 確認)。
LABEL_LOOKUP_JS = r"""
([label, offset]) => {
  // 空白を除き、全角かっこを半角にそろえる
  const norm = s => (s || '').replace(/\s+/g, '').replace(/（/g, '(').replace(/）/g, ')').trim();
  // 「売買高(千株)」→「売買高」のように、かっこ書きの単位を除いたもの
  const base = s => norm(s).replace(/\([^)]*\)/g, '');
  const isUnit = s => /^\([^0-9]*\)$/.test(norm(s));   // (千株) (百万円) など数字を含まないかっこ書き
  const target = norm(label);
  const visible = el => el.getClientRects().length > 0;
  const leaves = Array.from(document.querySelectorAll('body *')).filter(
    el => el.children.length === 0 && norm(el.textContent) && visible(el)
           && !['SCRIPT', 'STYLE', 'OPTION'].includes(el.tagName));
  const all = Array.from(document.querySelectorAll('body *')).filter(visible);
  // 1) 文字が完全に一致する要素 2) かっこ書きを除いて一致する要素
  let hit = all.find(el => norm(el.innerText) === target);
  if (!hit && base(target)) {
    hit = all.find(el => base(el.innerText) === base(target));
  }
  if (!hit) return null;
  let last = -1;
  leaves.forEach((lf, i) => { if (lf === hit || hit.contains(lf)) last = i; });
  if (last < 0) return null;
  // ラベル直後の単位(かっこ書き)は飛ばして offset 個目を値とする
  let k = last, n = 0;
  while (n < offset) {
    k += 1;
    if (k >= leaves.length) return null;
    if (isUnit(leaves[k].textContent)) continue;
    n += 1;
  }
  return leaves[k].textContent.trim();
}
"""


# ---------------------------------------------------------------- 設定・入力

def load_config(path: Path) -> dict:
    with path.open(encoding="utf-8") as f:
        return json.load(f)


def read_input(path: Path) -> tuple[list[str], list[str]]:
    """銘柄コードの一覧と、取得したい項目(見出し)の一覧を返す。

    Excel: 1行目が見出し。「コード」列に銘柄、それ以外の列名が取得項目。
    テキスト/CSV: 1行1銘柄(項目は --items で指定)。
    """
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(path, read_only=True)
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            sys.exit(f"{path} が空です")
        headers = [str(h).strip() if h is not None else "" for h in rows[0]]
        code_idx = next((i for i, h in enumerate(headers) if h in CODE_HEADER_CANDIDATES), None)
        if code_idx is None:
            sys.exit(f"1行目に「コード」列がありません: {headers}")
        items = [h for i, h in enumerate(headers) if i != code_idx and h and h != TIME_HEADER]
        codes = [normalize_code(r[code_idx]) for r in rows[1:] if r and r[code_idx] is not None]
        return [c for c in codes if c], items

    text = path.read_text(encoding="utf-8-sig")
    codes = [normalize_code(re.split(r"[,\t]", line)[0]) for line in text.splitlines()]
    return [c for c in codes if c], []


def normalize_code(v) -> str:
    s = str(v).strip()
    if s.endswith(".0"):  # Excel が数値で持っている場合 7203.0 → 7203
        s = s[:-2]
    return s


def to_value(text: str | None, number_re: re.Pattern):
    if text is None:
        return None
    t = text.strip().translate(str.maketrans({"−": "-", "－": "-", "＋": "+", "，": ","}))
    if t.endswith("%") and number_re.match(t[:-1]):
        t = t[:-1]  # -0.55% → -0.55(単位は%のまま)
    if number_re.match(t):
        try:
            return float(t.replace(",", "")) if "." in t else int(t.replace(",", ""))
        except ValueError:
            return t
    return t


# ---------------------------------------------------------------- ブラウザ操作

def find_frame(page: Page, url_part: str | None) -> Frame:
    if not url_part:
        return page.main_frame
    for fr in page.frames:
        if url_part in fr.url:
            return fr
    raise RuntimeError(f"URLに '{url_part}' を含むフレームが見つかりません: {[f.url for f in page.frames]}")


def first_visible(frame: Frame, selector: str):
    """selector に合う要素のうち、見えている最初のものを返す(全フレームではなく指定フレーム内)。"""
    loc = frame.locator(selector)
    for i in range(loc.count()):
        el = loc.nth(i)
        if el.is_visible():
            return el
    return None


def open_url(page: Page, url: str) -> bool:
    """URL を開く。読み込み完了を待ちすぎて止まらないよう、HTMLが届いた時点で戻る。"""
    print(f"開いています: {url}")
    try:
        page.bring_to_front()
        page.goto(url, wait_until="domcontentloaded", timeout=60_000)
        return True
    except Exception as e:
        print(f"自動で開けませんでした({type(e).__name__}: {str(e).splitlines()[0][:200]})。"
              f"開いている Edge のアドレス欄に次の URL を貼ってください:\n  {url}")
        return False


def find_qr1_page(ctx: BrowserContext, fallback: Page) -> Page:
    """Qr1 のメイン画面(別ウィンドウで開くことがある)を探す。"""
    pages = list(ctx.pages)
    for pg in reversed(pages):
        if "qrx.do" in pg.url:
            return pg
    for pg in reversed(pages):
        if "quick.co.jp" in pg.url:
            return pg
    return fallback


def launch_browser(pw, args) -> BrowserContext:
    """スクリプト専用の Edge を起動する(ログインは別途必要)。"""
    launch_kw = dict(headless=args.headless)
    if args.executable_path:
        launch_kw["executable_path"] = args.executable_path
    elif args.channel != "chromium":
        launch_kw["channel"] = args.channel
    print(f"ブラウザ({args.channel})を起動しています…(最大60秒)")
    try:
        ctx = pw.chromium.launch_persistent_context(str(args.profile), timeout=60_000, **launch_kw)
    except Exception as e:
        sys.exit(f"ブラウザを起動できませんでした: {type(e).__name__}: {str(e)[:300]}\n"
                 "README の「普段の Edge につなぐ」の方法(--attach)を試してください。")
    print("ブラウザを起動しました。")
    return ctx


def attach_browser(pw, port: int) -> tuple[BrowserContext, Page]:
    """自分で起動してログイン済みの Edge につなぐ。終わってもブラウザは閉じない。"""
    url = f"http://127.0.0.1:{port}"
    print(f"起動中の Edge({url})につないでいます…")
    try:
        browser = pw.chromium.connect_over_cdp(url, timeout=30_000)
    except Exception as e:
        sys.exit(f"Edge につなげませんでした: {type(e).__name__}: {str(e)[:300]}\n"
                 "README の「普段の Edge につなぐ」の手順で Edge を起動してから実行してください。")
    ctx = browser.contexts[0]
    page = find_qr1_page(ctx, ctx.pages[0] if ctx.pages else ctx.new_page())
    print(f"つなぎました。対象の画面: {page.url}")
    return ctx, page


def login(page: Page, cfg: dict, manual: bool) -> None:
    open_url(page, cfg["login_url"])
    if manual:
        input("Edge でログインし、Qr1 のメイン画面が出たらここで Enter を押してください… ")
        return

    user = os.environ.get("QR1_USER") or input("Qr1 ユーザーID: ")
    pw = os.environ.get("QR1_PASS") or getpass.getpass("Qr1 パスワード: ")
    lc = cfg["login"]
    u = first_visible(page.main_frame, lc["user_selector"])
    p = first_visible(page.main_frame, lc["pass_selector"])
    if not (u and p):
        sys.exit("ログイン欄が見つかりません。--manual-login で手動ログインするか、"
                 "qr1_config.json の login を直してください。")
    u.fill(user)
    p.fill(pw)
    btn = first_visible(page.main_frame, lc["submit_selector"])
    if btn:
        btn.click()
    else:
        p.press("Enter")
    page.wait_for_timeout(lc.get("wait_after_ms", 3000))


def open_code(page: Page, cfg: dict, code: str) -> None:
    ci = cfg["code_input"]
    fr = find_frame(page, ci.get("frame_url_contains"))
    box = first_visible(fr, ci["selector"])
    if box is None:
        raise RuntimeError("銘柄コードの入力欄が見つかりません(qr1_config.json の code_input を確認)")
    box.fill(code)
    if ci.get("press"):
        box.press(ci["press"])
    page.wait_for_timeout(ci.get("wait_after_ms", 2000))


def read_item(page: Page, cfg: dict, item: str, code: str = "") -> str | None:
    spec = cfg.get("items", {}).get(item, {})
    if "selector" in spec:
        # {code} は銘柄コードに置き換える。フレーム指定が無ければ全フレームを探す。
        sel = spec["selector"].replace("{code}", code)
        frames = ([find_frame(page, spec["frame_url_contains"])] if spec.get("frame_url_contains")
                  else page.frames)
        for fr in frames:
            try:
                el = first_visible(fr, sel)
            except Exception:
                continue
            if el:
                return el.inner_text()
        if "label" not in spec:
            return None
        # 部品が見つからなければラベル探索に回す
    label = spec.get("label", item)
    frames = [find_frame(page, spec["frame_url_contains"])] if spec.get("frame_url_contains") else page.frames
    for fr in frames:
        try:
            v = fr.evaluate(LABEL_LOOKUP_JS, [label, int(spec.get("offset", 1))])
        except Exception:
            continue
        if v:
            return v
    return None


# ---------------------------------------------------------------- 調査モード

def inspect(ctx: BrowserContext, page: Page, cfg: dict, code: str | None, out_dir: Path) -> None:
    """画面の構造(フレーム・入力欄・HTML・通信)を保存し、設定を書くための材料にする。

    保存物には Qr1 の相場データが含まれる。社外に出さない・リポジトリに入れないこと。
    """
    out_dir.mkdir(parents=True, exist_ok=True)
    responses = []

    def on_response(resp):
        ct = resp.headers.get("content-type", "")
        if resp.request.resource_type in ("xhr", "fetch") or "json" in ct:
            try:
                body = resp.text()[:5000]
            except Exception:
                body = "(取得できず)"
            responses.append({"url": resp.url, "status": resp.status, "content_type": ct, "body_head": body})

    ws_frames = []
    ctx.on("response", on_response)
    page.on("websocket", lambda ws: ws.on("framereceived", lambda p: ws_frames.append(
        {"url": ws.url, "payload_head": str(p)[:2000]}) if len(ws_frames) < 200 else None))

    if "qrx.do" not in page.url:
        open_url(page, cfg["screen_url"])
        page.wait_for_timeout(5000)
    print(f"調査する画面: {page.url}")
    if code:
        try:
            open_code(page, cfg, code)
        except Exception as e:
            print(f"銘柄入力は失敗しました(画面構造だけ保存します): {e}")
        page.wait_for_timeout(3000)

    page.screenshot(path=str(out_dir / "screen.png"), full_page=True)
    summary = []
    all_ids = []
    for i, fr in enumerate(page.frames):
        try:
            html = fr.content()
        except Exception:
            html = ""
        (out_dir / f"frame{i}.html").write_text(html, encoding="utf-8")
        # 数字をすべて 9 に置き換えた版。相場の値を消して構造だけ共有するために使う。
        (out_dir / f"frame{i}_masked.html").write_text(re.sub(r"[0-9０-９]", "9", html), encoding="utf-8")
        try:
            inputs = fr.evaluate("""() => Array.from(document.querySelectorAll('input,select,textarea,button'))
                .map(e => ({tag: e.tagName, type: e.type, id: e.id, name: e.name,
                            placeholder: e.placeholder, visible: !!(e.offsetWidth || e.offsetHeight)}))""")
        except Exception:
            inputs = []
        summary.append({"index": i, "url": fr.url, "name": fr.name, "inputs": inputs,
                        "has_quote_table": "Tick" in html})
        # id の付いた短い表示要素の一覧(数字は 9 に伏せる)。値の部品の id を探すのに使う。
        try:
            ids = fr.evaluate("""() => Array.from(document.querySelectorAll('[id]'))
                .filter(e => e.getClientRects().length > 0)
                .map(e => ({id: e.id, tag: e.tagName, cls: e.className && e.className.baseVal === undefined ? e.className : '',
                            text: (e.innerText || '').trim().slice(0, 30)}))
                .filter(x => x.text && x.text.length <= 30)""")
        except Exception:
            ids = []
        for x in ids:
            x["text"] = re.sub(r"[0-9０-９]", "9", x["text"])
            x["frame"] = i
        all_ids.extend(ids)

    (out_dir / "ids_masked.json").write_text(json.dumps(all_ids, ensure_ascii=False, indent=1), encoding="utf-8")
    for f in summary:
        if f["has_quote_table"]:
            print(f"銘柄の表があるのは frame{f['index']} です({f['url'][:80]})")
    (out_dir / "frames.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "responses.json").write_text(json.dumps(responses, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "websocket.json").write_text(json.dumps(ws_frames, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"調査結果を {out_dir} に保存しました(frames.json から見るのがおすすめ)。")


# ---------------------------------------------------------------- 出力

def write_output(src: Path, out: Path, codes: list[str], items: list[str], results: dict) -> None:
    if src.suffix.lower() in (".xlsx", ".xlsm"):
        wb = load_workbook(src)
        ws = wb.worksheets[0]
        headers = [c.value for c in ws[1]]
        if TIME_HEADER not in headers:
            ws.cell(row=1, column=len(headers) + 1, value=TIME_HEADER)
            headers.append(TIME_HEADER)
        col = {h: i + 1 for i, h in enumerate(headers) if h}
        code_col = next(col[h] for h in CODE_HEADER_CANDIDATES if h in col)
        for r in range(2, ws.max_row + 1):
            code = normalize_code(ws.cell(row=r, column=code_col).value or "")
            if code not in results:
                continue
            for k, v in results[code].items():
                if k in col:
                    ws.cell(row=r, column=col[k], value=v)
    else:
        wb = Workbook()
        ws = wb.active
        ws.append(["コード", *items, TIME_HEADER])
        for code in codes:
            row = results.get(code, {})
            ws.append([code, *[row.get(i) for i in items], row.get(TIME_HEADER)])
    wb.save(out)


# ---------------------------------------------------------------- main

def main() -> None:
    ap = argparse.ArgumentParser(description="Qr1 から値を読み取り Excel に書き出す")
    ap.add_argument("--input", type=Path, help="銘柄リスト(.xlsx / .txt / .csv)")
    ap.add_argument("--output", type=Path, help="出力先 .xlsx(省略時は 結果_日時.xlsx)")
    ap.add_argument("--items", default="", help="テキスト入力時の取得項目(カンマ区切り)")
    ap.add_argument("--config", type=Path, default=HERE / "qr1_config.json")
    ap.add_argument("--inspect", nargs="?", const="", metavar="CODE", help="画面構造の調査モード")
    ap.add_argument("--manual-login", action="store_true", help="ブラウザで手動ログインする")
    ap.add_argument("--attach", nargs="?", type=int, const=9222, metavar="PORT",
                    help="自分で起動したログイン済みの Edge につなぐ(既定ポート 9222)")
    ap.add_argument("--channel", default="msedge", help="ブラウザ(既定 msedge。テスト時は chromium)")
    ap.add_argument("--profile", type=Path, default=HERE / ".qr1_profile",
                    help="ログイン状態を保存するフォルダ(次回ログインを省ける場合がある)")
    ap.add_argument("--executable-path", help="ブラウザ本体のパス(通常は不要)")
    ap.add_argument("--headless", action="store_true")
    args = ap.parse_args()

    cfg = load_config(args.config)
    number_re = re.compile(cfg.get("number_columns_regex", r"^[+\-]?[0-9,]+(\.[0-9]+)?$"))

    if args.inspect is None and not args.input:
        ap.error("--input か --inspect のどちらかを指定してください")

    codes, items = ([], [])
    if args.input:
        codes, items = read_input(args.input)
        if not items:
            items = [s.strip() for s in args.items.split(",") if s.strip()]
        if not items:
            sys.exit("取得項目がありません。Excelの見出しに書くか、--items で指定してください。")
        print(f"{len(codes)} 銘柄 × {len(items)} 項目: {items}")

    with sync_playwright() as pw:
        if args.attach:
            ctx, page = attach_browser(pw, args.attach)
            owns_browser = False
        else:
            ctx = launch_browser(pw, args)
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            owns_browser = True
        try:
            if owns_browser:
                login(page, cfg, args.manual_login)
                page = find_qr1_page(ctx, page)

            if args.inspect is not None:
                inspect(ctx, page, cfg, args.inspect or None, HERE / "inspect_out")
                return

            if "qrx.do" not in page.url:
                open_url(page, cfg["screen_url"])
            page.wait_for_timeout(3000)
            results: dict[str, dict] = {}
            for code in codes:
                row = {}
                try:
                    open_code(page, cfg, code)
                    for item in items:
                        row[item] = to_value(read_item(page, cfg, item, code), number_re)
                except Exception as e:
                    print(f"[{code}] 失敗: {e}")
                row[TIME_HEADER] = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                results[code] = row
                print(f"[{code}] {row}")
        finally:
            if owns_browser:
                ctx.close()

    out = args.output or Path(f"結果_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    write_output(args.input, out, codes, items, results)
    print(f"保存しました: {out}")


if __name__ == "__main__":
    main()
