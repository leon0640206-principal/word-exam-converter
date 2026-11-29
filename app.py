import os
import platform
import re
import tarfile
import tempfile
import urllib.request

import pypandoc
import streamlit as st
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

# =======================================================
# 頁面配置
# =======================================================
st.set_page_config(
    page_title="Word 數學考卷轉換神器 🖨️",
    page_icon="🖨️",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


# =======================================================
# 轉檔引擎初始化 (支援 Streamlit Cloud / Windows / macOS)
# =======================================================
@st.cache_resource(show_spinner="轉檔引擎初始化中...")
def ensure_pandoc_engine() -> tuple[bool, str]:
    """確保 Pandoc 轉檔引擎就緒，支援 Streamlit Cloud 與跨平台部署。"""
    try:
        ver = pypandoc.get_pandoc_version()
        return True, f"系統原生 Pandoc (v{ver})"
    except Exception:
        pass

    # Linux (Streamlit Community Cloud 備援下載)
    if platform.system() == "Linux":
        pandoc_dir = "/tmp/pandoc_bin"
        pandoc_ver = "3.1.12"
        pandoc_exe = os.path.join(pandoc_dir, f"pandoc-{pandoc_ver}", "bin", "pandoc")
        if not os.path.exists(pandoc_exe):
            try:
                os.makedirs(pandoc_dir, exist_ok=True)
                tar_path = os.path.join(pandoc_dir, "pandoc.tar.gz")
                url = (
                    f"https://github.com/jgm/pandoc/releases/download/"
                    f"{pandoc_ver}/pandoc-{pandoc_ver}-linux-amd64.tar.gz"
                )
                urllib.request.urlretrieve(url, tar_path)
                with tarfile.open(tar_path, "r:gz") as tar:
                    tar.extractall(path=pandoc_dir)
                if os.path.exists(tar_path):
                    os.remove(tar_path)
            except Exception as e:
                return False, f"自動下載 Pandoc 失敗：{e}"
        if os.path.exists(pandoc_exe):
            os.environ["PYPANDOC_PANDOC"] = pandoc_exe
            return True, f"Linux 可攜式 Pandoc (v{pandoc_ver})"

    # Windows / macOS 嘗試透過 pypandoc 自動下載
    try:
        pypandoc.download_pandoc()
        ver = pypandoc.get_pandoc_version()
        return True, f"已自動下載 Pandoc (v{ver})"
    except Exception as e:
        return False, f"未找到 Pandoc 引擎：{e}"


engine_ready, engine_msg = ensure_pandoc_engine()


# =======================================================
# 核心處理：LaTeX 清理、考卷預處理、智慧算式分流、表格美化
# =======================================================
def clean_latex_math(text: str) -> str:
    """清理並標準化各家 AI 產出的 LaTeX 語法，提升 Pandoc 與 Word OMML 相容性。"""
    # 1. 將 \[...\] 與 \(...\) 標準化為 $$...$$ 與 $...$
    text = re.sub(r"\\\[(.*?)\\\]", r"$$\1$$", text, flags=re.DOTALL)
    text = re.sub(r"\\\((.*?)\\\)", r"$\1$", text, flags=re.DOTALL)

    # 2. 移除行內公式頭尾多餘空白（如 $ x = 1 $ -> $x = 1$）
    text = re.sub(r"(?<!\$)\$\s+(.*?)\s+\$(?!\$)", r"$\1$", text)

    def sanitize(match: re.Match) -> str:
        content = match.group(1)
        content = re.sub(
            r"\\(Huge|huge|LARGE|Large|large|normalsize|small|footnotesize|tiny)\b\s*",
            "",
            content,
        )
        content = re.sub(r"\\textbf\{", r"\\mathbf{", content)
        content = re.sub(r"\\boldsymbol\{", r"\\mathbf{", content)
        delimiter = "$$" if match.group(0).startswith("$$") else "$"
        return f"{delimiter}{content.strip()}{delimiter}"

    text = re.sub(r"\$\$(.*?)\$\$", sanitize, text, flags=re.DOTALL)
    text = re.sub(r"(?<!\$)\$(?!\$)(.*?)(?<!\$)\$(?!\$)", sanitize, text)
    return text


def format_all_tables(doc: Document) -> None:
    """為 Word 中所有表格套用標準黑色實線框線、置中對齊、垂直置中與跨頁防斷裂。"""
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_pr = table._tbl.tblPr
        borders = parse_xml(
            f"""
            <w:tblBorders {nsdecls("w")}>
                <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>
                <w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            </w:tblBorders>
            """
        )
        old_borders = tbl_pr.find(qn("w:tblBorders"))
        if old_borders is not None:
            tbl_pr.remove(old_borders)
        tbl_pr.append(borders)

        for row in table.rows:
            tr_pr = row._tr.get_or_add_trPr()
            tr_pr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
            for cell in row.cells:
                tc_pr = cell._tc.get_or_add_tcPr()
                v_align = parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>')
                tc_pr.append(v_align)
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def optimize_math_markdown(
    text: str, enable_optimization: bool = True
) -> tuple[str, int, int]:
    """
    智慧算式分流：
    - 複合數學結構（分數、根號、上下標、幾何符號、不等式、箭頭等）保留為 $...$ 轉成 Word OMML。
    - 單純數字、變數、簡易算式脫殼為純文字，避免 Word 產生大量方程式物件造成卡頓。
    """
    if not enable_optimization:
        return text, 0, text.count("$") // 2

    complex_math_patterns = [
        r"\\frac",
        r"\\dfrac",
        r"\\tfrac",
        r"\\sqrt",
        r"\\overline",
        r"\\overleftrightarrow",
        r"\\overrightarrow",
        r"\\widehat",
        r"\\vec",
        r"\\angle",
        r"\\triangle",
        r"\\odot",
        r"\\sim",
        r"\\cong",
        r"\\perp",
        r"\\parallel",
        r"\\pm",
        r"\\mp",
        r"\\times",
        r"\\div",
        r"\\cdot",
        r"\\le\b",
        r"\\ge\b",
        r"\\neq\b",
        r"\\approx\b",
        r"\\equiv\b",
        r"<",
        r">",
        r"\\sum",
        r"\\prod",
        r"\\int",
        r"\\iint",
        r"\\lim",
        r"\\infty",
        r"\\to\b",
        r"\\rightarrow\b",
        r"\\Rightarrow\b",
        r"\\implies\b",
        r"\\iff\b",
        r"\\Leftarrow\b",
        r"\\leftarrow\b",
        r"\\Leftrightarrow\b",
        r"\\mapsto\b",
        r"\\therefore\b",
        r"\\because\b",
        r"\\pi\b",
        r"\\alpha\b",
        r"\\beta\b",
        r"\\theta\b",
        r"\\lambda\b",
        r"\\sigma\b",
        r"\\omega\b",
        r"\\Delta\b",
        r"\^",
        r"_",
        r"\\{",
        r"\\}",
        r"\\left",
        r"\\right",
        r"\\begin",
        r"\\end",
    ]
    complex_regex = re.compile("|".join(complex_math_patterns))

    # 先保護獨立行公式 $$...$$
    display_math_blocks: list[str] = []

    def save_display_math(match: re.Match) -> str:
        display_math_blocks.append(match.group(0))
        return f"__DISPLAY_MATH_{len(display_math_blocks) - 1}__"

    temp_text = re.sub(r"\$\$.*?\$\$", save_display_math, text, flags=re.DOTALL)

    simplified_count = 0
    preserved_count = 0

    def inline_math_replacer(match: re.Match) -> str:
        nonlocal simplified_count, preserved_count
        content = match.group(1).strip()
        if not content:
            return ""

        if complex_regex.search(content):
            preserved_count += 1
            return f"${content}$"

        s = content
        s = s.replace(r"\,", " ")
        s = s.replace(r"\;", " ")
        s = s.replace(r"\quad", "  ")
        s = s.replace(r"\qquad", "   ")
        s = re.sub(r"\\text\{([^}]*)\}", r"\1", s)
        s = re.sub(r"\\rm\{([^}]*)\}", r"\1", s)
        s = s.replace(r"\degree", "°")
        s = s.replace(r"^\circ", "°")

        # 若殘留未知 LaTeX 指令則保留為公式，避免 Pandoc 丟失內容
        if re.search(r"\\[a-zA-Z]+", s):
            preserved_count += 1
            return f"${content}$"

        s = re.sub(r"(?<=\d)\s*-\s*(?=\d)", "－", s)
        s = re.sub(r"^\s*-\s*", "－", s)

        simplified_count += 1
        return s

    processed_text = re.sub(
        r"(?<!\$)\$(?!\$)(.*?)(?<!\$)\$(?!\$)", inline_math_replacer, temp_text
    )

    for idx, block in enumerate(display_math_blocks):
        processed_text = processed_text.replace(f"__DISPLAY_MATH_{idx}__", block)
        preserved_count += 1

    return processed_text, simplified_count, preserved_count


def preprocess_exam_text(text: str) -> str:
    """考卷排版預處理：移除程式碼區塊外框、表格/清單防黏連、作答括號全形化。"""
    text = text.strip()
    text = re.sub(r"^```[a-zA-Z]*\n", "", text)
    text = re.sub(r"\n```$", "", text)

    lines = text.splitlines()
    processed_lines: list[str] = []
    in_table = False

    for line in lines:
        stripped = line.strip()

        # 1. 表格防黏連
        if stripped.startswith("|") and stripped.endswith("|"):
            if not in_table:
                if processed_lines and processed_lines[-1].strip() != "":
                    processed_lines.append("")
                in_table = True
        else:
            in_table = False

        # 2. 移除「- (1)」前多餘的清單符號
        line = re.sub(r"^(\s*)[-*+]\s*(\(\d+\))", r"\1\2", line)

        # 3. 清單防黏連
        is_list = bool(re.match(r"^(\s*[-*+]|\s*\d+\.)\s+", line))
        if is_list and not in_table and processed_lines:
            prev = processed_lines[-1].strip()
            prev_is_list = bool(
                re.match(r"^(\s*[-*+]|\s*\d+\.)\s+", processed_lines[-1])
            )
            prev_is_heading = prev.startswith("#")
            if prev != "" and not prev_is_list and not prev_is_heading:
                processed_lines.append("")

        # 4. 引言區塊內清單防黏連
        if stripped.startswith(">"):
            inner = re.sub(r"^>\s*", "", stripped)
            is_inner_list = bool(re.match(r"^([-*+]|\d+\.)\s+", inner))
            if is_inner_list and processed_lines:
                prev_inner = re.sub(r"^>\s*", "", processed_lines[-1].strip())
                prev_is_inner_list = bool(re.match(r"^([-*+]|\d+\.)\s+", prev_inner))
                if (
                    prev_inner != ""
                    and not prev_is_inner_list
                    and not prev_inner.startswith("#")
                ):
                    processed_lines.append("> ")

        # 5. 作答括號全形化
        line = re.sub(r"\(\s*\)", "（\u3000\u3000）", line)
        line = re.sub(r"（\s*）", "（\u3000\u3000）", line)

        # 6. 修正題號與作答括號黏在同一行問題
        if re.search(r"（\u3000+）\s*\d+\.", line) or re.search(r"（[A-D]）", line):
            line += "\n"

        processed_lines.append(line)

    return "\n".join(processed_lines)


def convert_markdown_to_docx_bytes(
    markdown_text: str,
    is_b4: bool,
    is_two_cols: bool,
    enable_math_opt: bool,
) -> tuple[bytes, int, int, str | None]:
    """
    將考卷 Markdown 轉為 Word (.docx) 位元組資料。
    使用獨立暫存目錄避免雲端多人併發寫檔衝突。
    """
    if is_b4:
        template_name = (
            "b4_two_columns_template.docx" if is_two_cols else "b4_single_template.docx"
        )
    else:
        template_name = (
            "a4_two_columns_template.docx" if is_two_cols else "a4_single_template.docx"
        )

    template_path = os.path.join(BASE_DIR, template_name)
    if not os.path.exists(template_path):
        fallback_name = (
            "two_columns_template.docx" if is_two_cols else "default_template.docx"
        )
        template_path = os.path.join(BASE_DIR, fallback_name)

    extra_args: list[str] = []
    warning_msg: str | None = None
    if os.path.exists(template_path):
        extra_args.append(f"--reference-doc={template_path}")
    else:
        warning_msg = f"找不到範本檔 `{template_name}`，已改用 Pandoc 預設樣式。"

    cleaned_text = clean_latex_math(markdown_text)
    preprocessed_text = preprocess_exam_text(cleaned_text)
    optimized_text, simp_count, pres_count = optimize_math_markdown(
        preprocessed_text, enable_optimization=enable_math_opt
    )

    with tempfile.TemporaryDirectory() as tmpdir:
        output_path = os.path.join(tmpdir, "output_converted.docx")
        pypandoc.convert_text(
            optimized_text,
            "docx",
            format="markdown",
            outputfile=output_path,
            extra_args=extra_args,
        )

        # 後處理表格樣式
        doc = Document(output_path)
        format_all_tables(doc)
        doc.save(output_path)

        with open(output_path, "rb") as f:
            docx_bytes = f.read()

    return docx_bytes, simp_count, pres_count, warning_msg


# =======================================================
# 側邊欄控制台
# =======================================================
with st.sidebar:
    st.header("⚙️ 排版與效能設定")

    paper_size = st.selectbox(
        "📄 紙張規格：",
        options=[
            "B4 (257 × 364 mm，大考標準規格)",
            "A4 (210 × 297 mm，隨堂測驗/講義)",
        ],
        index=0,
        help="台灣中學段考、模擬考多採 JIS B4 規格；一般印表機與個人講義請選 A4。",
    )
    is_b4 = "B4" in paper_size

    layout_mode = st.radio(
        "📑 版面欄數：",
        options=[
            "雙欄考卷排版（考卷標準、省紙美觀）",
            "單欄主題排版（詳解手冊、備課卷）",
        ],
        index=0,
        help="雙欄適合標準試題卷；單欄適合附帶長解析的備課卷。",
    )
    is_two_cols = "雙欄" in layout_mode

    st.divider()

    st.subheader("⚡ 效能優化（防卡死核心）")
    enable_math_opt = st.checkbox(
        "啟用「極速防卡死」算式輕量化",
        value=True,
        help="將純數字與單一字母脫殼為純文字，僅保留分數、根號、幾何符號等複合公式為 Word 原生 OMML 方程式。",
    )

    st.divider()
    st.caption(f"轉檔引擎狀態：{engine_msg}")
    st.caption("字型標準：中文標楷體 13pt / 英數 Times New Roman 13pt")


# =======================================================
# 主畫面
# =======================================================
st.title("Word 數學考卷轉換神器 🖨️")
st.markdown(
    "專為台灣國高中數學段考與模擬考設計的排版轉換工具。支援 **JIS B4 / A4 雙欄考卷**、"
    "**全形手寫作答括號** 與 **Word 原生 OMML 數學方程式**。"
)

with st.expander("💡 AI 提示詞（Prompt）指南 — 避免 AI 擅自解題或跑版", expanded=False):
    tab_format, tab_generate = st.tabs(
        [
            "📋 模式一：既有題目純排版（嚴禁解題）",
            "✨ 模式二：請 AI 出新題目（含解析）",
        ]
    )

    with tab_format:
        st.markdown(
            "**適用情境**：手邊已有題目，純粹請 AI 轉為本工具專用的 Markdown 格式，不解題、不計算。"
        )
        prompt_format_only = """你現在是一位專業的「數學考卷排版重構助理」。
【核心任務】：請將我下方提供的題目內容，原封不動地重新整理排版為標準 Markdown 考卷格式，並放入單一個『程式碼區塊 (Code block)』中輸出。

【重要約束條件（請嚴格遵守）】：
1. 嚴禁解題與計算：請絕對不要回答題目、不要計算數值、不要自行補充答案或解析！
2. 嚴禁腦補內容：100% 保持原文內容，原文有的字句才輸出，切勿自行增減。
3. 題號與作答括號：選擇題題號前統一加上作答括號，例如：(   ) 1. 題目內容...
4. 選項排版：四個選項統一標記為 (A)、(B)、(C)、(D)，選項之間適度留空格。
5. 數學公式輕量化規範：
   - 僅在分數(\\frac{}{})、根號(\\sqrt{})、次方/下標(^、_)、幾何符號(\\overline{AB}、\\angle)等複合運算時使用 $ $ 包裹。
   - 一般純數字、負數、單一變數(x, y, A, B)請直接輸出純文字，不要加上 $ $。
6. 表格規範：使用標準 Markdown 表格語法（| 表格 |），上下各留一行空白。

【待排版內容如下】：
"""
        st.code(prompt_format_only, language="markdown")

    with tab_generate:
        st.markdown("**適用情境**：請 AI 全新出題或改寫題目，並附上參考答案與詳解。")
        prompt_generate = """請擔任中學數學教師，依據我的出題需求產出試題，並將所有內容放入單一個『程式碼區塊 (Code block)』中輸出，遵守以下格式：
1. 題號與作答括號：選擇題題號前預留作答括號，例如：(   ) 1. 題目內容...
2. 選項排版：四個選項標記為 (A)、(B)、(C)、(D)，選項之間適度留空格。
3. 數學公式輕量化規範：
   - 僅在分數(\\frac{}{})、根號(\\sqrt{})、次方/下標(^、_)、幾何符號(\\overline{AB}、\\angle)等複合運算時使用 $ $ 包裹。
   - 一般純數字、負數、單一變數請直接輸出純文字，不要加上 $ $。
4. 表格規範：使用標準 Markdown 表格語法（| 表格 |），上下各留一行空白。
5. 詳解格式：
   ▶ 【答案】：(X)
   【解析】：
   1. 步驟說明..."""
        st.code(prompt_generate, language="markdown")

st.divider()

# =======================================================
# 檔案上傳與文字輸入
# =======================================================
if "input_text" not in st.session_state:
    st.session_state["input_text"] = ""


def load_uploaded_file() -> None:
    if st.session_state.uploaded_file is not None:
        try:
            st.session_state["input_text"] = (
                st.session_state.uploaded_file.getvalue().decode("utf-8")
            )
        except Exception as e:
            st.error(f"檔案讀取失敗，請確認為 UTF-8 純文字檔。錯誤訊息：{e}")


col_top1, col_top2, col_top3 = st.columns([2, 1, 1])
with col_top1:
    st.file_uploader(
        "📂 上傳 Markdown 或文字檔 (.txt / .md)：",
        type=["txt", "md"],
        key="uploaded_file",
        on_change=load_uploaded_file,
    )
with col_top2:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("📝 載入示範題目", use_container_width=True):
        st.session_state["input_text"] = """### 115學年度 第一學期 國中七年級數學科 第一次段考精選試卷

(   ) 1. 若 $a = -3^2$，$b = (-3)^2$，$c = -(-3)^2$，則 $a, b, c$ 之大小關係為何？
(A) b > a = c       (B) b > a > c       (C) a = b > c       (D) b > c > a

(   ) 2. 計算 $|-5 - (-8)| - |3 - (-2)|$ 之值為何？
(A) －2             (B) 2               (C) －8             (D) 8

(   ) 3. 若方程式 $\\frac{2x - 1}{3} - \\frac{x + 2}{2} = 1$，則 $x$ 之值為何？
(A) 7               (B) －7             (C) 14              (D) －14

(   ) 4. 數線上 A 點坐標為 $-5$，B 點坐標為 $11$，若 C 點為 $\\overline{AB}$ 的中點，則 C 點坐標為何？
(A) 3               (B) 6               (C) 8               (D) 16

| 題號 | 1 | 2 | 3 | 4 |
| :---: | :---: | :---: | :---: | :---: |
| **答案** | (A) | (A) | (C) | (A) |

【題目詳解與解析】：
1. 原式去括號：$a = -(3 \\times 3) = -9$；$b = (-3) \\times (-3) = 9$；$c = -[9] = -9$。故 $b > a = c$，選(A)。
2. 計算絕對值：$|-5 + 8| - |3 + 2| = |3| - |5| = 3 - 5 = -2$。故選(A)。
3. 同乘 6 去分母：$2(2x - 1) - 3(x + 2) = 6 \\Rightarrow x - 8 = 6 \\Rightarrow x = 14$。故選(C)。
4. 中點坐標公式：$C = \\frac{-5 + 11}{2} = \\frac{6}{2} = 3$。故選(A)。"""
        st.rerun()

with col_top3:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("🗑️ 一鍵清空", use_container_width=True):
        st.session_state["input_text"] = ""
        st.rerun()

text_input = st.text_area(
    "請在此貼上題目內容（支援標準 Markdown 與 LaTeX）：",
    key="input_text",
    height=320,
    placeholder="在此貼上 AI 產生的試題內容...",
)

# =======================================================
# 預覽與轉檔下載
# =======================================================
if text_input.strip():
    st.divider()

    with st.expander("👀 畫面預覽（點擊展開 / 收合）", expanded=False):
        st.markdown(text_input)

    st.subheader("📥 匯出專業排版 Word 檔")

    col_btn1, _ = st.columns([2, 2])
    with col_btn1:
        default_name = (
            f"數學試卷_{'B4' if is_b4 else 'A4'}_{'雙欄' if is_two_cols else '單欄'}.docx"
        )
        custom_file_name = st.text_input("自訂下載檔案名稱：", value=default_name)

    if st.button("🚀 開始排版並產生 Word 檔", type="primary", use_container_width=True):
        if not engine_ready:
            st.error(f"轉檔引擎未就緒：{engine_msg}。請確認 Pandoc 是否已正確安裝。")
        else:
            try:
                with st.spinner("正在進行考卷格式修復、算式智慧分流與 Word 排版..."):
                    docx_bytes, simp_count, pres_count, warning_msg = (
                        convert_markdown_to_docx_bytes(
                            text_input,
                            is_b4=is_b4,
                            is_two_cols=is_two_cols,
                            enable_math_opt=enable_math_opt,
                        )
                    )

                if warning_msg:
                    st.warning(f"⚠️ {warning_msg}")

                st.success("🎉 轉檔成功！已套用標楷體 13pt 與專業考卷排版。")
                st.info(
                    f"⚡ **效能優化報告**：\n"
                    f"- 輕量化算式：成功脫殼 **{simp_count}** 個簡單數字/代號（轉為純文字）\n"
                    f"- 原生微軟方程式：保留 **{pres_count}** 個複合算式為原生 OMML"
                )

                final_name = (
                    custom_file_name
                    if custom_file_name.endswith(".docx")
                    else f"{custom_file_name}.docx"
                )
                st.download_button(
                    label=f"💾 點此下載：{final_name}",
                    data=docx_bytes,
                    file_name=final_name,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    type="primary",
                    use_container_width=True,
                )
            except Exception as e:
                st.error(f"轉換過程中發生錯誤：{e}")
