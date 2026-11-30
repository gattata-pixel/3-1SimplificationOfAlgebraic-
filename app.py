import os
import random
import re
import shutil
import subprocess
import tempfile

import streamlit as st
import sympy as sp
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

x = sp.symbols("x")
QUESTION_TYPES = ["文字符號列式", "乘除簡記", "代數式的值", "合併同類項",
                  "去括號與分配律", "多層括號化簡", "分數一次式化簡"]


def math_inline(value):
    return r"\(" + str(value) + r"\)"


def render_math_markdown(text):
    """僅於網頁呈現時轉成 Streamlit 支援的公式分隔符，不改動 Word 來源。"""
    text = re.sub(r"\\\[(.*?)\\\]", lambda match: "$$" + match.group(1) + "$$",
                  text, flags=re.DOTALL)
    text = re.sub(r"\\\((.*?)\\\)", lambda match: "$" + match.group(1) + "$",
                  text, flags=re.DOTALL)
    st.markdown(text)


def signed_sum(parts):
    """保留原題各項，不讓符號運算先行合併同類項。"""
    result = ""
    for coefficient, suffix in parts:
        if coefficient == 0:
            continue
        magnitude = abs(coefficient)
        term = ("" if magnitude == 1 and suffix else str(magnitude)) + suffix
        if not result:
            result = ("-" if coefficient < 0 else "") + term
        else:
            result += (" - " if coefficient < 0 else " + ") + term
    return result or "0"


def linear(a, b):
    return signed_sum([(a, "x"), (b, "")])


def make_question(kind, bound):
    nz = lambda: random.choice([i for i in range(-bound, bound + 1) if i])
    a, b, c, d = (nz() for _ in range(4))
    hint = ""
    stages = []
    prompt = "化簡："
    value = None
    if kind == "合併同類項":
        latex = signed_sum([(a, "x"), (b, ""), (c, "x"), (d, "")])
        expr = (a + c)*x + b + d
        stages = [r"(" + str(a) + "+(" + str(c) + r"))x + (" + str(b) + "+(" + str(d) + "))"]
        hint = "含 x 的項與含 x 的項合併；常數項另行合併。只加減係數，不改變 x 的次數。"
    elif kind == "去括號與分配律":
        mode = random.choice(["minus", "multiply"])
        k = -1 if mode == "minus" else random.choice([i for i in range(-bound, bound+1) if abs(i) >= 2])
        prefix = "-" if k == -1 else str(k)
        latex = prefix + r"\left(" + linear(a,b) + r"\right) + \left(" + linear(c,d) + r"\right)"
        expr = k*(a*x+b)+c*x+d
        stages = [signed_sum([(k*a,"x"),(k*b,""),(c,"x"),(d,"")])]
        hint = "利用分配律，把括號外的數乘到括號內每一項；括號前是負號時，每一項都要變號。最後合併同類項。"
    elif kind == "多層括號化簡":
        k = random.randint(2,bound)
        latex = sp.latex(a*x) + r" - " + str(k) + r"\left[" + sp.latex(b*x) + r" - \left(" + linear(c,d) + r"\right)\right]"
        expr = a*x-k*(b*x-(c*x+d))
        inner = linear(b-c,-d)
        stages = [sp.latex(a*x)+" - "+str(k)+r"\left["+inner+r"\right]",
                  signed_sum([(a,"x"),(-k*(b-c),"x"),(k*d,"")])]
        hint = "由最內層括號開始。先處理小括號前的負號並合併中括號內同類項，再分配外面的負數。"
    elif kind == "分數一次式化簡":
        p,q = random.sample(range(2,10),2)
        sign = random.choice([1,-1])
        operation = "+" if sign == 1 else "-"
        latex = r"\frac{"+linear(a,b)+"}{"+str(p)+"} "+operation+r" \frac{"+linear(c,d)+"}{"+str(q)+"}"
        expr = (a*x+b)/p + sign*(c*x+d)/q
        common = int(sp.ilcm(p,q)); u,v = common//p,common//q
        numerator = str(u)+r"\left("+linear(a,b)+r"\right) "+operation+" "+str(v)+r"\left("+linear(c,d)+r"\right)"
        stages = [r"\frac{"+numerator+"}{"+str(common)+"}",
                  r"\frac{"+signed_sum([(u*a,"x"),(u*b,""),(sign*v*c,"x"),(sign*v*d,"")])+"}{"+str(common)+"}"]
        hint = "以兩分母的最小公倍數通分，將乘數（含負號）分配到分子每一項，再合併同類項。這是式子化簡，不是等號兩邊去分母。"
    elif kind == "乘除簡記":
        prompt = "簡記並化簡："
        if random.choice([True,False]):
            latex = r"x \times ("+str(a)+") "+("+ " if b>0 else "- ")+str(abs(b))
            expr = a*x+b
            hint = "數字與字母相乘時，數字寫在字母前，乘號可以省略；係數為 1 或 -1 時省略 1。"
        else:
            divisor = sp.Rational(a, random.randint(2,9))
            latex = r"x \div \left("+sp.latex(divisor)+r"\right) "+("+ " if b>0 else "- ")+str(abs(b))
            expr = x/divisor+b
            hint = "除以非零分數，等於乘以它的倒數，再將係數寫在字母前面。"
            stages = [r"\left("+sp.latex(1/divisor)+r"\right)x "+("+ " if b>0 else "- ")+str(abs(b))]
    elif kind == "代數式的值":
        expr = sp.Rational(a,random.randint(1,5))*x+b
        value = sp.Rational(random.randint(-bound,bound),random.randint(1,5))
        latex = sp.latex(expr)
        prompt = "當 "+math_inline("x="+sp.latex(value))+" 時，求下列代數式的值："
        stages = [r"\left("+sp.latex(expr.coeff(x))+r"\right)\times\left("+sp.latex(value)+r"\right)"+("+" if b>0 else "-")+str(abs(b))]
        hint = "將給定的數值代入 x，先乘除後加減；代入負數時加上括號。"
    elif kind == "文字符號列式":
        prompt = ""
        mode = random.randrange(3)
        k,t = random.randint(2,bound),random.randint(1,bound)
        if mode == 0:
            latex = ""
            prompt = "一件商品的單價為 "+math_inline("x")+f" 元，另一件商品比它貴 {t} 元。買 {k} 件較貴的商品，共需多少元？請列式並化簡。"
            expr = k*(x+t)
            stages = [str(k)+r"\left(x+"+str(t)+r"\right)"]
            hint = "先寫出較貴商品的單價，再乘以購買件數。"
        elif mode == 1:
            latex = ""
            prompt = "某數為 "+math_inline("x")+f"，求這個數的 {k} 倍少 {t} 所得到的數。請以代數式表示。"
            expr = k*x-t
            stages = [str(k)+r"\times x - "+str(t)]
            hint = "「幾倍」表示乘法，「少」表示在倍數的結果上減去指定數量。"
        else:
            latex = ""
            prompt = "共有 "+math_inline("x")+f" 公升果汁，再加入 {t} 公升後，平均分裝成 {k} 瓶。每瓶有多少公升？請列式並化簡。"
            expr = (x+t)/k
            stages = [r"\frac{x+"+str(t)+"}{"+str(k)+"}"]
            hint = "先求總量，再除以瓶數；除法作用於整個總量。"
    else:
        raise ValueError("不支援的題型")
    expr = sp.expand(expr)
    answer = sp.simplify(expr.subs(x,value)) if value is not None else expr
    answer_latex = sp.latex(answer)
    # 儲存原題文字；化簡後的答案不能拿來取代原題。
    question_text = prompt + (math_inline(latex) if latex else "")
    formulas = []
    if latex:
        formulas.append(latex)
    formulas.extend(stages)
    formulas.append(answer_latex)
    equations = []
    for formula in formulas:
        if not equations or equations[-1] != formula:
            equations.append(formula)
    steps = hint + "\n\n" + math_inline(" = ".join(equations))
    return {"kind":kind, "question_text":question_text, "expr_latex":latex,
            "answer_latex":answer_latex,"steps":steps,"expression":expr,
            "value":value,"answer":answer}


def generate_questions(n, question_type, max_coefficient):
    """單次試卷避免相同題幹；混合模式輪流覆蓋各類型。"""
    if not 1 <= n <= 50 or max_coefficient < 2:
        raise ValueError("題數須為 1～50，係數上限須至少為 2。")
    if question_type not in ["混合題型"] + QUESTION_TYPES:
        raise ValueError("不支援的題型")
    questions, used = [], set()
    cycle = random.sample(QUESTION_TYPES,len(QUESTION_TYPES))
    for _ in range(n*200):
        if len(questions) >= n:
            break
        kind = cycle[len(questions)%len(cycle)] if question_type == "混合題型" else question_type
        item = make_question(kind,max_coefficient)
        key = item["question_text"]
        if key in used:
            continue
        used.add(key)
        questions.append(item)
    return questions


def build_exam_markdown(items):
    header = "# 代數式的化簡練習\n\n班級：＿＿＿＿＿＿ 姓名：＿＿＿＿＿＿ 座號：＿＿＿＿\n\n"
    return header + "\n\n".join(f"{i}. {item['question_text']}" for i,item in enumerate(items,1)) + "\n"


def build_answer_markdown(items):
    blocks = []
    for i,item in enumerate(items,1):
        blocks.append(f"{i}. {item['question_text']}\n\n   詳解：{item['steps'].replace(chr(10)+chr(10), chr(10)+chr(10)+'   ')}\n\n   答案：{math_inline(item['answer_latex'])}")
    return "# 代數式的化簡練習 — 參考答案與詳解\n\n" + "\n\n".join(blocks) + "\n"


def find_pandoc():
    executable = shutil.which("pandoc")
    if executable:
        return executable
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        return None

def apply_exam_layout(docx_path, header_paras=2, blank_lines=4):
    """
    微調試卷 Word 排版：
    1. 前 header_paras 段（標題 + 班級姓名座號）維持單欄
    2. 題目區改為接續本頁的雙欄排版
    3. 每道題目後方插入 blank_lines 個空行 (Enter)
    """
    doc = Document(docx_path)

    # 1. 在「班級姓名座號」段落結束第一節（單欄）
    if len(doc.paragraphs) > header_paras:
        p_header_end = doc.paragraphs[header_paras - 1]
        pPr = p_header_end._p.get_or_add_pPr()
        sectPr_1 = OxmlElement("w:sectPr")
        cols_1 = OxmlElement("w:cols")
        cols_1.set(qn("w:num"), "1")
        sectPr_1.append(cols_1)
        pPr.append(sectPr_1)

    # 2. 設定第二節（題目區）為「接續本頁」且「雙欄」
    sectPr_2 = doc.sections[-1]._sectPr
    sect_type = sectPr_2.find(qn("w:type"))
    if sect_type is None:
        sect_type = OxmlElement("w:type")
        sectPr_2.append(sect_type)
    sect_type.set(qn("w:val"), "continuous")

    cols_2 = sectPr_2.find(qn("w:cols"))
    if cols_2 is None:
        cols_2 = OxmlElement("w:cols")
        sectPr_2.append(cols_2)
    cols_2.set(qn("w:num"), "2")
    cols_2.set(qn("w:space"), "425")

    # 3. 每道題目後方插入 4 個 Enter（空段落）
    question_paras = list(doc.paragraphs[header_paras:])
    for p in question_paras:
        for _ in range(blank_lines):
            p._p.addnext(OxmlElement("w:p"))

    doc.save(docx_path)


@st.cache_data(show_spinner=False)
def markdown_to_docx(md_text, is_exam=False):
    """寫入暫存檔 → 呼叫 Pandoc →（若為試卷則套用雙欄與空行）→ 讀回 docx 位元組。"""
    executable = find_pandoc()
    if not executable:
        st.error("Word 匯出需要 Pandoc；可安裝 pypandoc_binary 或使用系統 Pandoc。")
        return None
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "doc.md")
            out = os.path.join(tmp, "doc.docx")

            with open(src, "w", encoding="utf-8") as f:
                f.write(md_text)

            subprocess.run(
                [executable, "--from=markdown+tex_math_single_backslash", src, "-o", out],
                check=True,
                capture_output=True,
                text=True,
            )

            if is_exam:
                apply_exam_layout(out, header_paras=2, blank_lines=4)

            # Word「中等」邊界：上下 1 英吋、左右 0.75 英吋。
            # 在試卷分節完成後套用，確保標題區、雙欄題目區與詳解皆一致。
            from docx.shared import Inches
            doc = Document(out)
            for section in doc.sections:
                section.top_margin = Inches(1)
                section.bottom_margin = Inches(1)
                section.left_margin = Inches(0.75)
                section.right_margin = Inches(0.75)
            doc.save(out)

            with open(out, "rb") as f:
                return f.read()

    except FileNotFoundError:
        st.error("找不到 Pandoc，請確認環境已安裝 Pandoc。")
        return None
    except subprocess.CalledProcessError as e:
        st.error("Word 匯出失敗，請確認 Pandoc 可正常執行後重試。")
        return None



def render_app():
    st.set_page_config(page_title="代數式的化簡出題機", page_icon="🧮", layout="wide")
    st.info(
        "📱 **找不到題目設定？** 手機或窄螢幕請先點網頁左上角的「»」（展開側邊欄）。\n\n"
        "展開後，選擇題目類型、題目數量與數值範圍，再按「🎲 產生題目」。"
        "電腦版若已看到左側「⚙️ 題目設定」，可直接操作。\n\n"
        "💡 調整設定後，請再按一次「產生題目」，才會更新題目；"
        "Word 匯出按鈕位於題目預覽下方。"
    )
    st.title("🧮 代數式的化簡出題機")
    st.write("115 學年度・康軒國中數學第一冊・3-1 代數式的化簡")
    st.caption("已核對教材資料庫。依單元觀念隨機產生原創練習題，非教材原題逐字重製；不含解方程式、因式分解或二次式運算。")
    st.sidebar.header("⚙️ 題目設定")
    question_type = st.sidebar.selectbox("題目類型", ["混合題型"] + QUESTION_TYPES)
    num_questions = st.sidebar.number_input("題目數量", min_value=5, max_value=50, value=10, step=5)
    max_coefficient = st.sidebar.selectbox("整數係數與常數的絕對值上限", [5,9,12,15], index=1)
    st.sidebar.caption("分母另取 2～9；化簡結果可能超過設定上限。每次試卷避免相同題幹，再次產生時不保證與前一份完全不同。")
    if st.sidebar.button("🎲 產生題目",type="primary",use_container_width=True):
        new_questions = generate_questions(int(num_questions), question_type, int(max_coefficient))
        if len(new_questions) < num_questions:
            st.warning(f"目前產生 {len(new_questions)} 題不重複題目，可調大數值範圍或改用混合題型。")
        st.session_state["algebra_questions"] = new_questions
        st.session_state["algebra_exam_md"] = build_exam_markdown(new_questions)
        st.session_state["algebra_answer_md"] = build_answer_markdown(new_questions)
    if "algebra_questions" not in st.session_state:
        st.info("請從左側設定題目條件，按下「產生題目」開始使用。")
        return
    items = st.session_state["algebra_questions"]
    st.subheader("📝 題目預覽")
    if not items:
        st.warning("目前沒有題目，請重新產生。")
        return
    for i,item in enumerate(items,1):
        with st.container(border=True):
            st.markdown(f"**第 {i} 題・{item['kind']}**")
            render_math_markdown(item["question_text"])
            with st.expander("查看答案與解題步驟"):
                st.markdown("**答案：**")
                st.latex(item["answer_latex"])
                render_math_markdown(item["steps"])
    st.divider()
    st.subheader("📄 匯出 Word")
    if not find_pandoc():
        st.warning("目前未安裝 Pandoc，仍可產生及預覽題目；安裝 pypandoc_binary 後即可匯出 Word。")
        return
    col1,col2 = st.columns(2)
    with col1:
        exam_docx = markdown_to_docx(st.session_state["algebra_exam_md"],is_exam=True)
        if exam_docx:
            st.download_button("匯出 Word 試卷（雙欄）",exam_docx,"代數式的化簡試卷.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)
    with col2:
        answer_docx = markdown_to_docx(st.session_state["algebra_answer_md"],is_exam=False)
        if answer_docx:
            st.download_button("匯出 Word 答案與詳解",answer_docx,"代數式的化簡答案與詳解.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)


def main():
    render_app()
    st.divider()
    st.caption("© Yuan的康軒國中數學教室")


if __name__ == "__main__":
    main()
