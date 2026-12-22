"""用真正的瀏覽器直接打開 index.html 跑測試。需要：pip install python-docx playwright"""
import os, re, sys, subprocess
from playwright.sync_api import sync_playwright
D = os.path.dirname(os.path.abspath(__file__)); ROOT = os.path.dirname(D)
subprocess.run([sys.executable, f"{D}/make_samples.py"], check=True)
WANT = {
 "埋錯範例.docx": ["交叉參照壞掉了", "圖 3-4 用了兩次", "跳號：少了圖 3-3", "內文提到圖 3-7，但沒有這張圖", "表 3-2 內文沒有提到", "公式 (3-4) 用了兩次", "公式跳號：少了 (3-3)", "內文提到公式 (3-9)，但沒有這條公式", "內文提到 3.7 節，但沒有這一節",
   "文獻清單跳號：少了 [4]", "引用了 [8]，但清單裡沒有", "[5] 列在清單裡，但內文沒引用"],
 "正確範例.docx": [],
 "英文範例.docx": ["表 2 內文沒有提到"],
 "IEEE範例.docx": ["跳號：少了表 III"],
 "作者年份範例.docx": ["這篇好像沒被引用", "清單裡好像沒有 Hsu 2023", "清單裡好像沒有 張大同 2018"],
}
ok = True
with sync_playwright() as pw:
    b = pw.chromium.launch(); pg = b.new_page(viewport={"width": 1000, "height": 900}, locale="zh-TW")
    net = []; pg.on("request", lambda r: net.append(r.url)); pg.on("pageerror", lambda e: print("頁面錯誤", e)); pg.on("console", lambda m: print("console", m.text))
    pg.goto("file://" + ROOT + "/index.html"); loaded = len(net); base = set(net)
    for name, want in WANT.items():
        pg.set_input_files("#file", f"{D}/{name}")
        pg.locator("#result:visible, #status.bad").first.wait_for(timeout=10000)
        got = pg.locator(".tt").all_text_contents()
        same = sorted(got) == sorted(want); ok &= same
        print("通過" if same else "失敗", name, pg.text_content("#stats")[:40])
        if not same: print("  多報", [g for g in got if g not in want], "漏報", [w for w in want if w not in got])
        if os.environ.get("SHOT"): pg.screenshot(path=f"{os.environ['SHOT']}/{list(WANT).index(name)}.png", full_page=True)
    for name, data in {"舊檔.doc": b"\xd0\xcf\x11\xe0" + b"0" * 99, "壞檔.docx": b"PK\x03\x04" + b"0" * 99, "論文.pdf": b"%PDF"}.items():
        pg.set_input_files("#file", {"name": name, "mimeType": "", "buffer": data}); pg.locator("#status.bad").wait_for(timeout=5000)
        print("錯誤提示", name, pg.text_content("#status"))
    pg.set_input_files("#file", f"{D}/全是圖片範例.docx"); pg.locator("#status.bad").wait_for(timeout=5000)
    same = "3 張圖片" in pg.text_content("#status") and not pg.locator("#result").is_visible(); ok &= same
    print("通過" if same else "失敗", "全是圖片範例.docx")
    # 英文版：同一份檔案，問題數要一樣，而且介面文字不能混到中文
    zh = re.compile(r"[\u4e00-\u9fff]")
    pg.click("#lang")
    for name, want in WANT.items():
        pg.set_input_files("#file", f"{D}/{name}"); pg.locator("#result:visible").wait_for(timeout=10000)
        got = pg.locator(".tt").all_text_contents()
        ui = got + pg.locator(".d:not(.w)").all_text_contents() + pg.locator("[data-t], .lv, #lists h3, #headline, #stats, #foot a, #title").all_text_contents()
        # 引用論文原文的部分本來就是中文，不算
        mixed = [t for t in ui if zh.search(t) and not re.search(r"The other one is in|never appear together|may be missing from the list", t)]
        same = len(got) == len(want) and not mixed; ok &= same
        print("通過" if same else "失敗", "英文介面", name, mixed or "")
    pg.set_input_files("#file", f"{D}/埋錯範例.docx"); pg.locator("#result:visible").wait_for()
    if os.environ.get("SHOT"): pg.screenshot(path=f"{os.environ['SHOT']}/en.png", full_page=True)
    pg.click("#lang"); pg.locator(".tt", has_text="交叉參照壞掉了").wait_for(timeout=5000)
    print("通過 切回中文會重新顯示結果"); pg.reload(); assert pg.title() == "論文交件檢查"
    extra = [u for u in net[loaded:] if u not in base]; ok &= not extra; print("檢查時的連線數", len(extra))
    if os.environ.get("SHOT"):
        pg.set_viewport_size({"width": 375, "height": 800}); print("手機橫向溢出", pg.evaluate("document.documentElement.scrollWidth - innerWidth")); pg.screenshot(path=f"{os.environ['SHOT']}/m.png")
    b.close()
sys.exit(0 if ok else 1)
