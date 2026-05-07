# -*- coding: utf-8 -*-
"""
LaTeX -> DOCX 转换驱动：
  1. 从 thesis.aux 抽取所有 \newlabel 的标签 -> 编号映射；
  2. 预处理 thesis.tex：
       - \ref{X}     替换为对应数字
       - \figref{X}  -> "图 N"
       - \tabref{X}  -> "表 N"
       - \equref{X}  -> "式 (N)"
       - \secref{X}  -> "第 N 节"
       - \chapref{X} -> "第 N 章"
       - \cite{key}  保留交给 pandoc + bibtex 处理
       - 移除算法块为可读的伪代码段
       - 调整封面、声明、致谢等页面布局
  3. pandoc 转换为 docx；
  4. 用 python-docx 打补丁修复样式问题。
"""
import os
import re
import sys
import shutil
import subprocess
import pypandoc

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
TEX = os.path.join(HERE, 'thesis.tex')
AUX = os.path.join(HERE, 'thesis.aux')
OUT_DOCX = os.path.join(ROOT, 'thesis.docx')
TMP_TEX = os.path.join(HERE, 'thesis_processed.tex')


# -----------------------------------------------------------------------------
# 1. 抽取 aux 标签
# -----------------------------------------------------------------------------
def parse_aux_labels(aux_path):
    """解析 \\newlabel{label}{{number}{page}{...}{...}{...}} 模式。"""
    labels = {}
    if not os.path.exists(aux_path):
        return labels
    text = open(aux_path, 'r', encoding='utf-8', errors='ignore').read()
    pat = re.compile(r'\\newlabel\{([^}]+)\}\{\{([^}]*)\}\{([^}]*)\}')
    for m in pat.finditer(text):
        labels[m.group(1)] = m.group(2)  # number
    return labels


# -----------------------------------------------------------------------------
# 2. 预处理 LaTeX
# -----------------------------------------------------------------------------
def preprocess(tex_path, labels):
    text = open(tex_path, 'r', encoding='utf-8').read()

    # 替换自定义命令
    def repl_ref(m):
        key = m.group(1)
        return labels.get(key, key)

    text = re.sub(r'\\ref\{([^}]+)\}', repl_ref, text)
    text = re.sub(r'\\figref\{([^}]+)\}',
                  lambda m: f'图~{labels.get(m.group(1), m.group(1))}', text)
    text = re.sub(r'\\tabref\{([^}]+)\}',
                  lambda m: f'表~{labels.get(m.group(1), m.group(1))}', text)
    text = re.sub(r'\\equref\{([^}]+)\}',
                  lambda m: f'式~({labels.get(m.group(1), m.group(1))})', text)
    text = re.sub(r'\\secref\{([^}]+)\}',
                  lambda m: f'第~{labels.get(m.group(1), m.group(1))}~节', text)
    text = re.sub(r'\\chapref\{([^}]+)\}',
                  lambda m: f'第~{labels.get(m.group(1), m.group(1))}~章', text)

    # 算法块：保留 caption + 显式编号，不依赖 algorithm 包
    def replace_braced(text, cmd, formatter):
        """匹配 \\cmd{...} 但正确处理嵌套 {}。"""
        out = []
        i = 0
        token = '\\' + cmd + '{'
        while i < len(text):
            j = text.find(token, i)
            if j < 0:
                out.append(text[i:])
                break
            out.append(text[i:j])
            depth = 1
            k = j + len(token)
            while k < len(text) and depth > 0:
                ch = text[k]
                if ch == '{':
                    depth += 1
                elif ch == '}':
                    depth -= 1
                k += 1
            inner = text[j + len(token): k - 1]
            out.append(formatter(inner))
            i = k
        return ''.join(out)

    def repl_algo(m):
        body = m.group(0)
        cap = re.search(r'\\caption\{([^}]+)\}', body)
        label = re.search(r'\\label\{([^}]+)\}', body)
        algo_num = labels.get(label.group(1), '?') if label else '?'
        cap_text = cap.group(1) if cap else '算法'
        inner = re.search(r'\\begin\{algorithmic\}\[?\d*\]?(.*?)\\end\{algorithmic\}', body, re.S)
        if inner:
            steps = inner.group(1)
            steps = re.sub(r'\\Require\s*', r'\\textbf{输入：} ', steps)
            steps = re.sub(r'\\Ensure\s*',  r'\\textbf{输出：} ', steps)
            steps = re.sub(r'\\State\s*',   r' \\\\ ', steps)
            steps = replace_braced(steps, 'For',     lambda x: f' \\\\ \\textbf{{for}} {x} \\textbf{{do}}')
            steps = replace_braced(steps, 'If',      lambda x: f' \\\\ \\textbf{{if}} {x} \\textbf{{then}}')
            steps = replace_braced(steps, 'ElsIf',   lambda x: f' \\\\ \\textbf{{else if}} {x} \\textbf{{then}}')
            steps = replace_braced(steps, 'Comment', lambda x: f' \\textit{{// {x}}}')
            steps = re.sub(r'\\EndFor', r' \\\\ \\textbf{end for}', steps)
            steps = re.sub(r'\\Else',   r' \\\\ \\textbf{else}', steps)
            steps = re.sub(r'\\EndIf',  r' \\\\ \\textbf{end if}', steps)
            steps = re.sub(r'\\Return\s*', r' \\\\ \\textbf{return} ', steps)
        else:
            steps = ''
        new_body = (f'\n\n\\textbf{{算法 {algo_num}：{cap_text}}}\n\n'
                    f'\\begin{{quote}}\n{steps}\n\\end{{quote}}\n\n')
        return new_body

    text = re.sub(r'\\begin\{algorithm\}.*?\\end\{algorithm\}', repl_algo, text, flags=re.S)

    # 移除 hyperref 等 docx 不需要的 setup
    text = re.sub(r'\\hypersetup\{[^}]*\}', '', text)

    # 把 includegraphics 中的 .pdf 替换为 .png（Word 不支持 PDF 内嵌图片）
    text = re.sub(r'(\\includegraphics\[[^\]]*\]\{[^}]+?)\.pdf\}',
                  lambda m: m.group(1) + '.png}', text)
    # 没显式后缀的也强制加 .png
    def add_png(m):
        opts, name = m.group(1), m.group(2)
        if not name.endswith(('.png', '.jpg', '.jpeg')):
            name = name + '.png'
        return f'\\includegraphics[{opts}]{{{name}}}'
    text = re.sub(r'\\includegraphics\[([^\]]*)\]\{([^}]+)\}', add_png, text)

    return text


def post_process(docx_path):
    """
    Word 端样式补丁：
      - 全局中文字体 SimSun（正文）、SimHei（标题）
      - 正文小四 + 1.5 倍行距 + 首行缩进 2 字符
      - 标题居中；图表标题居中
      - 页边距 上下 2.5cm 左 3cm 右 2.5cm
    """
    import docx
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = docx.Document(docx_path)

    # 页边距
    for sec in doc.sections:
        sec.top_margin = Cm(2.5)
        sec.bottom_margin = Cm(2.5)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(2.5)

    def set_font(run, cn='宋体', en='Times New Roman', size=12, bold=False):
        run.font.name = en
        run.font.size = Pt(size)
        run.font.bold = bold
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), cn)
        rFonts.set(qn('w:ascii'), en)
        rFonts.set(qn('w:hAnsi'), en)

    for p in doc.paragraphs:
        sty = p.style.name if p.style else ''
        pf = p.paragraph_format
        if sty.startswith('Heading 1'):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.space_before = Pt(24)
            pf.space_after = Pt(18)
            pf.line_spacing = 1.5
            for run in p.runs:
                set_font(run, cn='黑体', en='Times New Roman', size=18, bold=True)
        elif sty.startswith('Heading 2'):
            pf.space_before = Pt(18)
            pf.space_after = Pt(12)
            pf.line_spacing = 1.5
            for run in p.runs:
                set_font(run, cn='黑体', en='Times New Roman', size=15, bold=True)
        elif sty.startswith('Heading 3'):
            pf.space_before = Pt(12)
            pf.space_after = Pt(6)
            pf.line_spacing = 1.5
            for run in p.runs:
                set_font(run, cn='黑体', en='Times New Roman', size=14, bold=True)
        elif sty.startswith('Heading 4'):
            for run in p.runs:
                set_font(run, cn='黑体', en='Times New Roman', size=12, bold=True)
        elif sty in ('Image Caption', 'Figure Caption', 'Table Caption'):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.line_spacing = 1.5
            for run in p.runs:
                set_font(run, cn='黑体', en='Times New Roman', size=11, bold=True)
        else:
            pf.line_spacing = 1.5
            pf.first_line_indent = Pt(24)
            for run in p.runs:
                set_font(run, cn='宋体', en='Times New Roman', size=12)

    # 表格样式
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.first_line_indent = Pt(0)
                    p.paragraph_format.line_spacing = 1.25
                    for run in p.runs:
                        set_font(run, cn='宋体', en='Times New Roman', size=11)

    doc.save(docx_path)
    print('Post-processed:', docx_path)


def main():
    labels = parse_aux_labels(AUX)
    print(f'Found {len(labels)} labels')

    processed = preprocess(TEX, labels)
    open(TMP_TEX, 'w', encoding='utf-8').write(processed)
    print(f'Preprocessed: {TMP_TEX}')

    pypandoc.convert_file(
        TMP_TEX,
        'docx',
        outputfile=OUT_DOCX,
        extra_args=[
            '--bibliography=refs.bib',
            '--citeproc',
            '--resource-path=.;../figures',
            '--standalone',
            '--number-sections',
        ],
    )
    print(f'Output: {OUT_DOCX}')
    post_process(OUT_DOCX)


if __name__ == '__main__':
    main()
