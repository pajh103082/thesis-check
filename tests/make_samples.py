"""產生測試用的假論文。內容全是虛構的。"""
import os, copy
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
D = os.path.dirname(os.path.abspath(__file__))
FAKE = ["A. Chen, \"Example study number one on toy networks,\" 2019.", "B. Lin, \"Second made-up paper about queues,\" 2020.",
        "C. Wang, \"Third invented article on relays,\" 2021.", "D. Wu, \"Fourth imaginary report on coverage,\" 2022.",
        "E. Hsu, \"Fifth fictional survey of links,\" 2023."]

def seq(par, before, n, after):
    par.add_run(before)
    for kind, txt in (("begin", None), ("instr", " SEQ 圖 \\* ARABIC "), ("separate", None), ("t", str(n)), ("end", None)):
        r = par.add_run()
        if kind == "t": r.text = txt
        elif kind == "instr":
            e = OxmlElement("w:instrText"); e.text = txt; r._r.append(e)
        else:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind); r._r.append(e)
    par.add_run(after)

def toc(d):
    d.add_paragraph("圖目錄")
    d.add_paragraph("圖 3-1 系統架構\t12"); d.add_paragraph("圖 9-9 只在目錄裡的舊標題\t99")

def eqn(d, num, table=False):
    p = d.add_paragraph(); m = OxmlElement("m:oMath"); r = OxmlElement("m:r"); t = OxmlElement("m:t"); t.text = "y=x+1"
    r.append(t); m.append(r); p._p.append(m); p.add_run("\t(" + num + ")")

def bad():
    d = Document(); toc(d)
    d.add_heading("第一章 緒論", 1)
    d.add_paragraph("本研究代表 5 種情境，機率落在 [0, 1] 之間。相關研究見 [1]、[2, 3]，另有 [8] 提出改良。")
    d.add_heading("第三章 系統設計", 1)
    d.add_paragraph("整體流程如圖3-1所示，細節見圖 3-2 與圖 3－7。表 3-1 為參數設定，共 12 個節點。")
    seq(d.add_paragraph(style="Caption"), "圖 3-", 1, " 系統架構")
    d.add_paragraph("圖 3-2 中繼節點配置"); d.add_paragraph("圖 3-4 可靠度比較"); d.add_paragraph("圖 3-4 延遲比較")
    d.add_paragraph("由圖 3-4 可知結果較佳。")
    d.add_paragraph("表 3-1 參數設定"); d.add_paragraph("表 3-2 未提到的表")
    d.add_heading("3.1 甲", 2); d.add_heading("3.2 乙", 2); d.add_heading("3.3 丙", 2)
    for n in ("3-1", "3-2", "3-4", "3-4"): eqn(d, n)
    d.add_paragraph("依 (3-2) 與 (3-1)～(3-9) 計算，見 3.2 節與 3.7 節，共 3.5 節點。")
    d.add_paragraph("詳見錯誤! 找不到參照來源。的說明。")
    d.add_heading("參考文獻", 1)
    for i, t in zip((1, 2, 3, 5), FAKE): d.add_paragraph(f"[{i}] {t}")
    d.save(f"{D}/埋錯範例.docx")

def good():
    d = Document(); toc(d)
    d.add_heading("第一章 緒論", 1)
    d.add_paragraph("相關研究見 [1]-[3] 與 [4, pp. 3-5]。本文發表 2 篇成果，如地圖 3 個區域。圖一般不必放大。")
    d.add_heading("第二章 方法", 1)
    for h in ("2.1 甲", "2.2 乙", "2.2.1 丙"): d.add_heading(h, 2)
    for n in ("2-1", "2-2", "2-3"): eqn(d, n)
    d.add_paragraph("由 (2-1) 代入可得 (2-3)，詳見 2.2.1 節；第 1 項取值 (1-5) 分。延遲總和依 (2-2)")
    d.add_paragraph("如圖 2-1 至圖 2-3 所示，並參考表 2-1、2-2，以及 Figures 5-1 and 5-2。由 [5] 得知效果。")
    for i, t in enumerate(("是否中繼之判斷", "可靠度", "中繼節點"), 1): seq(d.add_paragraph(style="Caption"), "圖 2-", i, " " + t)
    d.add_paragraph("表 2-1 符號"); d.add_paragraph("表 2-2 參數"); d.add_paragraph("表 2-2 參數（續）")
    # 真論文遇過的誤報：標題含「延續」、標題用頓號、內文段落誤套標題樣式
    d.add_paragraph("另見圖 2-4 與圖 2-5。"); d.add_paragraph("圖 2-4、連續任務的延續方式"); d.add_paragraph("圖 2-5、結果")
    d.add_paragraph("表 2-1 中的符號由本研究自行定義。", style="Caption")
    d.add_paragraph("圖 5-1 結果甲"); d.add_paragraph("圖 5-2 結果乙")
    d.add_heading("參考文獻", 1)
    for t in FAKE: d.add_paragraph(t, style="List Number")     # Word 自動編號
    d.add_heading("附錄 A 補充", 1); d.add_paragraph("補充見圖 A-1。"); d.add_paragraph("圖 A-1 補充結果")
    d.save(f"{D}/正確範例.docx")

def apa():
    d = Document(); d.add_heading("第一章 緒論", 1)
    d.add_paragraph("先前研究（Chen & Lin, 2019）指出此現象，王小明（2020）也有類似結果，但 Hsu et al. (2023) 不同意（張大同，2018）。")
    d.add_heading("參考文獻", 1); d.add_paragraph("中文部分")
    d.add_paragraph("王小明（2020）。虛構的研究題目。假期刊，1，1-10。"); d.add_paragraph("陳阿土（2017）。沒人引用的研究。假期刊，2，1-9。")
    d.add_paragraph("英文部分"); d.add_paragraph("Chen, A., & Lin, B. (2019). A fictional paper. Fake Journal, 3, 1-8.")
    d.save(f"{D}/作者年份範例.docx")
def pics():
    import base64, io
    png = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==")
    d = Document()
    for _ in range(3): d.add_picture(io.BytesIO(png))
    d.save(f"{D}/全是圖片範例.docx")
def english():
    d = Document(); d.add_paragraph("List of Figures"); d.add_paragraph("Fig. 5 Shows the invented gap between two lines\t7")
    d.add_heading("Chapter 1 Introduction", 1); d.add_paragraph("The gap is in Fig. 5.")
    d.add_paragraph("Fig. 1 through Fig. 3 describe the design, see [1]-[4] and [5]. The values are defined by Table 5.7.4-1 in 3GPP TS 23.501.")
    d.add_paragraph("Fig. 4 outlines the invented process."); d.add_paragraph("Cluster sizes are [100, 50, 25, 10]. Table 1 lists them.")
    for i, t in enumerate(("Overview", "Workflow", "Result in different areas", "Process"), 1): d.add_paragraph(f"Fig. {i} {t}")
    d.add_paragraph("Fig. 5 Shows the invented gap between two lines")
    d.add_paragraph("Table 1 Parameters"); d.add_paragraph("Table 2 Never mentioned")
    d.add_heading("Reference", 1)
    for i, t in enumerate(FAKE, 1): d.add_paragraph(f"[{i}] {t}")
    d.save(f"{D}/英文範例.docx")
def ieee():
    d = Document(); d.add_heading("I. INTRODUCTION", 1)
    d.add_paragraph("Fig. 1 shows the model. Table I lists symbols, and Tables II and IV give results [1]-[5]. See Fig. 2(a) and Section V. We use M = [30, 300] users.")
    d.add_paragraph("Fig. 1. System model of the invented network."); d.add_paragraph("Fig. 2. (a) First case. (b) Second case.")
    d.add_paragraph("TABLE I SYMBOLS"); d.add_paragraph("TABLE II RESULTS"); d.add_paragraph("TABLE IV MORE RESULTS")
    d.add_heading("REFERENCES", 1)
    for i, t in enumerate(FAKE, 1): d.add_paragraph(f"[{i}] {t}")
    d.save(f"{D}/IEEE範例.docx")
bad(); good(); apa(); pics(); english(); ieee()
