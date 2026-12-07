"""Build a realistic course-assignment docx (inverted pendulum + LQR).

The document is written the way a student would submit it: cover page,
abstract, numbered sections, LaTeX text formulas with (n) numbers, tables,
figures and references.  It is used as the end-to-end input for the
docx2mathtype pipeline.

Run:
    python examples/make_coursework.py
"""

from __future__ import annotations

import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from scipy.integrate import solve_ivp
from scipy.linalg import solve_continuous_are

BASE = os.path.dirname(os.path.abspath(__file__))
FIG1 = os.path.join(BASE, "coursework_fig1.png")
FIG2 = os.path.join(BASE, "coursework_fig2.png")
OUT = os.path.join(BASE, "coursework.docx")

# ── model parameters ────────────────────────────────────────────────────────
M, m, l, b, g = 0.5, 0.2, 0.3, 0.1, 9.8
I = m * l ** 2 / 3.0
den = I * (M + m) + M * m * l ** 2

A = np.array([
    [0.0, 1.0, 0.0, 0.0],
    [0.0, -(I + m * l ** 2) * b / den, m ** 2 * g * l ** 2 / den, 0.0],
    [0.0, 0.0, 0.0, 1.0],
    [0.0, -m * l * b / den, m * g * l * (M + m) / den, 0.0],
])
B = np.array([[0.0],
              [(I + m * l ** 2) / den],
              [0.0],
              [m * l / den]])
C = np.array([[1.0, 0.0, 0.0, 0.0],
              [0.0, 0.0, 1.0, 0.0]])

Q = np.diag([10.0, 1.0, 10.0, 1.0])
R = np.array([[1.0]])
P = solve_continuous_are(A, B, Q, R)
K = np.linalg.solve(R, B.T @ P)
Acl = A - B @ K
eigvals = np.linalg.eigvals(A)

# ── simulation ──────────────────────────────────────────────────────────────
x0 = np.array([0.0, 0.0, 0.10, 0.0])
T = 5.0
t_eval = np.linspace(0.0, T, 1001)
sol = solve_ivp(lambda t, x: Acl @ x, (0.0, T), x0, t_eval=t_eval,
                rtol=1e-9, atol=1e-11)
t = sol.t
x = sol.y
u = (-K @ x).ravel()
theta = x[2]
pos = x[0]

def settle_time(t, y, band):
    """Last time the signal leaves +-band (settling time definition)."""
    idx = np.where(np.abs(y) > band)[0]
    if len(idx) == 0:
        return 0.0
    return float(t[min(idx[-1] + 1, len(t) - 1)])


theta_settle = settle_time(t, theta, 0.02 * 0.10)
pos_settle = settle_time(t, pos, 0.01)
u_peak = float(np.max(np.abs(u)))
itae = float(np.trapezoid(t * np.abs(theta), t))

# ── figures ─────────────────────────────────────────────────────────────────
plt.rcParams.update({
    "font.sans-serif": ["SimHei", "Microsoft YaHei", "SimSun"],
    "axes.unicode_minus": False,
    "font.size": 10.5,
    "axes.linewidth": 0.8,
})
fig, axes = plt.subplots(2, 1, figsize=(7.0, 4.4), sharex=True)
axes[0].plot(t, pos, color="#1f4e79", lw=1.3)
axes[0].set_ylabel("小车位置 x / m")
axes[0].grid(alpha=0.3, lw=0.5)
axes[1].plot(t, theta, color="#a33a1e", lw=1.3)
axes[1].set_ylabel("摆杆角度 θ / rad")
axes[1].set_xlabel("时间 t / s")
axes[1].grid(alpha=0.3, lw=0.5)
fig.tight_layout()
fig.savefig(FIG1, dpi=220)
plt.close(fig)

fig, ax = plt.subplots(figsize=(7.0, 2.3))
ax.plot(t, u, color="#2e6b34", lw=1.3)
ax.set_ylabel("控制输入 u / N")
ax.set_xlabel("时间 t / s")
ax.grid(alpha=0.3, lw=0.5)
fig.tight_layout()
fig.savefig(FIG2, dpi=220)
plt.close(fig)


# ── docx helpers ────────────────────────────────────────────────────────────
def set_font(run, east="宋体", ascii_="Times New Roman", size=12,
             bold=None, italic=None):
    run.font.name = ascii_
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), east)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def body(doc, text, indent=True, size=12, space_after=6):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    if indent:
        pf.first_line_indent = Pt(size * 2)
    set_font(p.add_run(text), size=size)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(12 if level == 1 else 8)
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    size = {1: 16, 2: 14, 3: 12}[level]
    set_font(p.add_run(text), east="黑体", size=size, bold=True)
    return p


def equation(doc, tex, number, text_width_cm=15.9):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(3)
    pf.space_after = Pt(3)
    pf.tab_stops.add_tab_stop(Cm(text_width_cm / 2), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(text_width_cm), WD_TAB_ALIGNMENT.RIGHT)
    run = p.add_run("$$" + tex + "$$\t(" + str(number) + ")")
    set_font(run, size=12)
    return p


def caption(doc, text, keep_with_next=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = keep_with_next
    set_font(p.add_run(text), size=10.5)
    return p


def no_split_rows(table):
    """Prevent table rows from splitting across pages and keep the table on
    one page (all rows except the last keep with the next row)."""
    from docx.oxml import OxmlElement
    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
    for row in table.rows[:-1]:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True


def three_line_table(table, header_rows: int = 1):
    """Apply the academic three-line table borders (top/header/bottom only)."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tbl_pr = table._tbl.tblPr
    for old in tbl_pr.findall(qn("w:tblBorders")):
        tbl_pr.remove(old)
    borders = OxmlElement("w:tblBorders")
    for edge, sz in (("top", 12), ("bottom", 12), ("insideH", 6)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    el = OxmlElement("w:insideV")
    el.set(qn("w:val"), "none")
    borders.append(el)
    tbl_pr.append(borders)

    # Header rule: slightly heavier than the row rules.
    for cell in table.rows[header_rows - 1].cells:
        tc_pr = cell._tc.get_or_add_tcPr()
        tc_borders = OxmlElement("w:tcBorders")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "8")
        bottom.set(qn("w:space"), "0")
        bottom.set(qn("w:color"), "000000")
        tc_borders.append(bottom)
        tc_pr.append(tc_borders)


def fmt(v):
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    return f"{v:.4f}"


def bmatrix(rows):
    body = r" \\ ".join(" & ".join(fmt(v) for v in row) for row in rows)
    return r"\begin{bmatrix}" + body + r"\end{bmatrix}"


# ── document ────────────────────────────────────────────────────────────────
doc = Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.54)
sec.bottom_margin = Cm(2.54)
sec.left_margin = Cm(2.54)
sec.right_margin = Cm(2.54)

style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

# cover page
for _ in range(3):
    doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("现 代 控 制 理 论"), east="黑体", size=26, bold=True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("课 程 大 作 业"), east="黑体", size=22, bold=True)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(30)
set_font(p.add_run("一级倒立摆系统的状态空间建模与 LQR 控制"),
         east="黑体", size=18, bold=True)

for _ in range(6):
    doc.add_paragraph()

info = [
    ("姓    名", "张 三"),
    ("学    号", "2024110248"),
    ("专    业", "控制科学与工程"),
    ("指导教师", "李 四"),
]
table = doc.add_table(rows=len(info), cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.autofit = False
for i, (k, v) in enumerate(info):
    c0, c1 = table.rows[i].cells
    c0.width = Cm(4.0)
    c1.width = Cm(6.0)
    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_font(p0.add_run(k + "："), size=14)
    p1 = c1.paragraphs[0]
    set_font(p1.add_run(v), size=14)

for _ in range(5):
    doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
set_font(p.add_run("2026 年 12 月"), size=14)

doc.add_page_break()

# abstract
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(12)
set_font(p.add_run("摘  要"), east="黑体", size=16, bold=True)

body(doc,
     "倒立摆系统具有多变量、非线性、强耦合和自然不稳定等特点，是检验控制算法的经典实验平台。"
     "本文以一级直线倒立摆为研究对象，基于拉格朗日方程建立其非线性动力学模型，并在平衡点附近"
     "进行线性化，得到四阶状态空间描述。在此基础上分析系统的能控性与能观性，采用线性二次型"
     "调节器（LQR）设计状态反馈控制器，通过求解代数 Riccati 方程获得最优反馈增益。仿真结果"
     f"表明，所设计的控制器能够在约 {theta_settle:.1f} s 内将摆杆角度稳定在零附近，小车位置在 "
     f"{pos_settle:.1f} s 内回到原点，控制输入平滑且峰值约 {u_peak:.1f} N，满足执行机构的饱和"
     "约束，验证了模型与算法的有效性。")

p = doc.add_paragraph()
p.paragraph_format.line_spacing = 1.5
set_font(p.add_run("关键词："), size=12, bold=True)
set_font(p.add_run("倒立摆；状态空间；LQR；Riccati 方程；能控性"), size=12)

# 1
heading(doc, "1  引言", 1)
body(doc,
     "倒立摆是控制理论中广为人知的欠驱动系统：小车仅能施加水平方向的驱动力，却需要同时控制"
     "小车位置和摆杆角度两个输出。由于摆杆在竖直向上的平衡点处是不稳定的，任何微小的扰动都会"
     "使其倒下，因此倒立摆常被用于验证状态反馈、最优控制和鲁棒控制等算法的有效性。")
body(doc,
     "目前针对倒立摆的控制方法主要包括 PID 控制、状态反馈极点配置、线性二次型最优控制以及"
     "滑模控制等。PID 结构简单，但难以处理多变量耦合；极点配置可以任意安排闭环极点，却无法"
     "兼顾控制能量；LQR 通过最小化包含状态偏差和控制能量的二次型指标，能够在快速性与平稳性"
     "之间取得较好的折中。本文采用 LQR 方法完成一级倒立摆的平衡控制设计。")

# 2
heading(doc, "2  系统建模", 1)
heading(doc, "2.1  物理模型与基本假设", 2)
body(doc,
     "一级倒立摆由小车、摆杆和导轨组成。小车质量为 $M$，摆杆质量为 $m$、半长为 $l$，摆杆绕"
     "铰接点的转动惯量为 $I$，小车与导轨之间的粘性摩擦系数为 $b$。为简化建模，作如下假设："
     "摆杆为均匀刚性杆，忽略铰接处的摩擦和空气阻力；小车与导轨之间的摩擦与速度成正比；"
     "驱动力直接作用在小车上。系统参数如表 1 所示。")

caption(doc, "表 1  一级倒立摆系统参数", keep_with_next=True)
table = doc.add_table(rows=7, cols=4)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
headers = ["符号", "含义", "数值", "单位"]
params = [
    ("$M$", "小车质量", "$0.5$", "kg"),
    ("$m$", "摆杆质量", "$0.2$", "kg"),
    ("$l$", "摆杆半长", "$0.3$", "m"),
    ("$I$", "转动惯量", "$0.006$", "kg·m²"),
    ("$b$", "摩擦系数", "$0.1$", "N·s/m"),
    ("$g$", "重力加速度", "$9.8$", "m/s²"),
]
for j, h in enumerate(headers):
    cell = table.rows[0].cells[j]
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run(h), size=10.5, bold=True)
for i, row in enumerate(params, start=1):
    for j, val in enumerate(row):
        cell = table.rows[i].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(p.add_run(val), size=10.5)

three_line_table(table)
no_split_rows(table)

heading(doc, "2.2  动力学方程", 2)
body(doc,
     "取小车位置 $x$ 和摆杆与竖直方向的夹角 $\\theta$ 为广义坐标，根据拉格朗日方程")
equation(doc, r"\frac{\mathrm{d}}{\mathrm{d}t}\left( \frac{\partial L}{\partial \dot{q}_i} \right) - \frac{\partial L}{\partial q_i} = F_i", 1)
body(doc,
     "其中 $L = T - V$ 为拉格朗日函数，$T$ 为系统动能，$V$ 为势能，$F_i$ 为广义力。将动能和势能"
     "代入并整理，可得小车的运动方程")
equation(doc, r"(M + m)\ddot{x} + m l \ddot{\theta}\cos\theta - m l \dot{\theta}^{2}\sin\theta + b\dot{x} = F", 2)
body(doc, "以及摆杆的转动方程")
equation(doc, r"(I + m l^{2})\ddot{\theta} + m l \ddot{x}\cos\theta - m g l \sin\theta = 0", 3)
body(doc,
     "式 (2) 和式 (3) 构成了倒立摆的非线性动力学模型。该模型包含三角函数项和速度平方项，"
     "直接用于控制器设计较为困难，需要在平衡点附近进行线性化。")

heading(doc, "2.3  线性化与状态空间模型", 2)
body(doc,
     r"选取状态变量为 $\mathbf{x} = [x, \dot{x}, \theta, \dot{\theta}]^{\top}$，在平衡点 "
     r"$x = 0$、$\theta = 0$ 附近有 $\sin\theta \approx \theta$、$\cos\theta \approx 1$，"
     r"并忽略高阶小量 $\dot{\theta}^{2}$，可将式 (2) 和式 (3) 化为线性状态空间形式")
equation(doc, r"\dot{\mathbf{x}} = \mathbf{A}\mathbf{x} + \mathbf{B}u", 4)
body(doc, "其中系统矩阵和输入矩阵分别为")
equation(doc, r"\mathbf{A} = " + bmatrix(A), 5)
equation(doc, r"\mathbf{B} = " + bmatrix(B), 6)
body(doc,
     "取小车位置和摆杆角度为输出，输出方程为")
equation(doc, r"\mathbf{y} = \mathbf{C}\mathbf{x}, \qquad \mathbf{C} = \begin{bmatrix} 1 & 0 & 0 & 0 \\ 0 & 0 & 1 & 0 \end{bmatrix}", 7)
body(doc,
     "将表 1 中的参数代入，得到数值模型。矩阵 $\\mathbf{A}$ 的第 2 行第 3 列元素约为 2.67，"
     "第 4 行第 3 列元素约为 31.18，说明摆杆角度对加速度非常敏感，这也是倒立摆难以控制的原因之一。")

# 3
heading(doc, "3  系统特性分析", 1)
heading(doc, "3.1  能控性", 2)
body(doc,
     "对于 $n$ 阶线性定常系统，若能控性矩阵满秩，则系统完全能控。四阶倒立摆系统的能控性矩阵为")
equation(doc, r"\mathcal{C} = \begin{bmatrix} \mathbf{B} & \mathbf{A}\mathbf{B} & \mathbf{A}^{2}\mathbf{B} & \mathbf{A}^{3}\mathbf{B} \end{bmatrix}", 8)
body(doc,
     r"代入数值计算可得 $\mathrm{rank}(\mathcal{C}) = 4$，等于系统阶数，因此系统完全能控，"
     "可以通过状态反馈任意配置闭环极点。")

heading(doc, "3.2  能观性", 2)
body(doc,
     "类似地，能观性矩阵为")
equation(doc, r"\mathcal{O} = \begin{bmatrix} \mathbf{C} \\ \mathbf{C}\mathbf{A} \\ \mathbf{C}\mathbf{A}^{2} \\ \mathbf{C}\mathbf{A}^{3} \end{bmatrix}", 9)
body(doc,
     r"计算得 $\mathrm{rank}(\mathcal{O}) = 4$，系统完全能观，可以由输出量重构全部状态，"
     "为状态反馈的实现提供了理论依据。")

heading(doc, "3.3  稳定性", 2)
body(doc,
     "开环系统的特征值由特征方程")
equation(doc, r"\det(\lambda \mathbf{I} - \mathbf{A}) = 0", 10)
body(doc,
     r"确定。代入数值求得特征值为 $\lambda_1 = \lambda_2 = 0$、"
     f"$\\lambda_3 \\approx {max(eigvals.real):.2f}$、"
     f"$\\lambda_4 \\approx {min(eigvals.real):.2f}$。其中正实部特征值"
     "对应摆杆倒下的不稳定模态，因此开环系统不稳定，必须引入反馈控制。")

# 4
heading(doc, "4  LQR 控制器设计", 1)
heading(doc, "4.1  性能指标", 2)
body(doc,
     "线性二次型调节器通过最小化如下二次型性能指标来设计状态反馈增益：")
equation(doc, r"J = \int_{0}^{\infty} \left( \mathbf{x}^{\top}\mathbf{Q}\mathbf{x} + u^{\top} R u \right) \mathrm{d}t", 11)
body(doc,
     r"其中 $\mathbf{Q}$ 为半正定状态加权矩阵，$R$ 为正定控制加权矩阵。增大 $\mathbf{Q}$ 中"
     r"对应分量的权重，可以加快该状态的收敛；增大 $R$ 则会抑制控制能量。本文取 "
     r"$\mathbf{Q} = \mathrm{diag}(10, 1, 10, 1)$、$R = 1$，兼顾小车位置与摆杆角度的控制精度。")

heading(doc, "4.2  Riccati 方程", 2)
body(doc,
     r"使指标 $J$ 最小的最优控制为 $u = -\mathbf{K}\mathbf{x}$，其中矩阵 $\mathbf{P}$ 是如下"
     "代数 Riccati 方程的唯一正定解：")
equation(doc, r"\mathbf{A}^{\top}\mathbf{P} + \mathbf{P}\mathbf{A} - \mathbf{P}\mathbf{B}R^{-1}\mathbf{B}^{\top}\mathbf{P} + \mathbf{Q} = 0", 12)
body(doc, "最优反馈增益由下式给出：")
equation(doc, r"\mathbf{K} = R^{-1}\mathbf{B}^{\top}\mathbf{P}", 13)
body(doc,
     "利用数值方法求解式 (12)，得到反馈增益矩阵")
equation(doc, r"\mathbf{K} = \begin{bmatrix} " + " & ".join(f"{v:.3f}" for v in K[0]) + r" \end{bmatrix}", 14)
body(doc,
     "闭环系统方程为")
equation(doc, r"\dot{\mathbf{x}} = (\mathbf{A} - \mathbf{B}\mathbf{K})\mathbf{x}", 15)
body(doc,
     "将 $\\mathbf{K}$ 代入可验证闭环极点均位于左半平面，系统渐近稳定。")

heading(doc, "4.3  饱和约束", 2)
body(doc,
     r"实际执行机构的输出有限，设控制量的饱和限幅为 $u_{\max} = 3$ N，则实际施加的控制为")
equation(doc, r"u = \begin{cases} u_{\max}, & -K\mathbf{x} > u_{\max} \\ -K\mathbf{x}, & \left| K\mathbf{x} \right| \le u_{\max} \\ -u_{\max}, & -K\mathbf{x} < -u_{\max} \end{cases}", 16)
body(doc,
     "在本文的仿真工况下，控制输入峰值约为 " + f"{u_peak:.2f}" + " N，未触发饱和，"
     "因此饱和环节对响应的影响可以忽略。")

# 5
heading(doc, "5  仿真结果与分析", 1)
heading(doc, "5.1  仿真设置", 2)
body(doc,
     r"在 MATLAB/Simulink 中搭建闭环仿真模型，初始条件设为小车位置 $x(0) = 0$、摆杆角度 "
     r"$\theta(0) = 0.1$ rad、初始速度均为零，仿真时间 5 s，求解器采用定步长四阶 "
     "Runge-Kutta 法，步长 0.01 s。")

heading(doc, "5.2  响应曲线", 2)
body(doc,
     "图 1 给出了闭环系统的小车位置和摆杆角度响应。可以看出，摆杆角度在控制器作用下迅速"
     f"回零，约 {theta_settle:.1f} s 后进入 ±2% 误差带；小车位置在经历短暂的反向调整后于 "
     f"{pos_settle:.1f} s 内回到原点。图 2 为控制输入曲线，控制量平滑无抖振，峰值约为 "
     f"{u_peak:.2f} N。")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.keep_with_next = True
p.add_run().add_picture(FIG1, width=Cm(13.5))
caption(doc, "图 1  闭环系统位置与摆角响应")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.keep_with_next = True
p.add_run().add_picture(FIG2, width=Cm(13.5))
caption(doc, "图 2  控制输入曲线")

heading(doc, "5.3  性能指标", 2)
body(doc,
     "为定量评价控制效果，采用时间乘绝对误差积分准则（ITAE）衡量系统的快速性和阻尼程度：")
equation(doc, r"\mathrm{ITAE} = \int_{0}^{T} t \left| e(t) \right| \mathrm{d}t", 17)
body(doc,
     r"其中 $e(t)$ 为摆杆角度误差。主要性能指标如表 2 所示。")

caption(doc, "表 2  闭环系统性能指标", keep_with_next=True)
table = doc.add_table(rows=5, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
rows = [
    ("指标", "数值"),
    ("角度调节时间（±2%）", f"{theta_settle:.2f} s"),
    ("位置调节时间（±2%）", f"{pos_settle:.2f} s"),
    ("控制输入峰值", f"{u_peak:.2f} N"),
    ("ITAE", f"{itae:.3f}"),
]
for i, (k, v) in enumerate(rows):
    for j, val in enumerate((k, v)):
        cell = table.rows[i].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(p.add_run(val), size=10.5, bold=(i == 0))

three_line_table(table)
no_split_rows(table)

# 6
heading(doc, "6  结论", 1)
body(doc,
     "本文围绕一级倒立摆的平衡控制问题，完成了从物理建模、线性化、特性分析到 LQR 控制器"
     "设计与仿真验证的完整流程。结果表明，基于状态空间的 LQR 控制器能够有效镇定不稳定的"
     "倒立摆系统，角度调节时间约为 " + f"{theta_settle:.2f}" + " s，控制输入平滑且满足饱和约束。"
     "后续工作可以考虑引入状态观测器，在仅有位置和角度测量的条件下实现全状态反馈，并进一步"
     "研究模型参数摄动和外部扰动下的鲁棒性。")

# references
heading(doc, "参考文献", 1)
refs = [
    "[1] 胡寿松. 自动控制原理[M]. 7 版. 北京: 科学出版社, 2019.",
    "[2] 刘豹, 唐万生. 现代控制理论[M]. 3 版. 北京: 机械工业出版社, 2011.",
    "[3] Ogata K. Modern Control Engineering[M]. 5th ed. Upper Saddle River: Pearson, 2010.",
    "[4] Anderson B D O, Moore J B. Optimal Control: Linear Quadratic Methods[M]. Englewood Cliffs: Prentice Hall, 1990.",
    "[5] Åström K J, Hägglund T. PID Controllers: Theory, Design, and Tuning[M]. 2nd ed. Research Triangle Park: ISA, 1995.",
]
for ref in refs:
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.left_indent = Pt(21)
    p.paragraph_format.first_line_indent = Pt(-21)
    set_font(p.add_run(ref), size=10.5)

doc.save(OUT)

print("wrote", OUT)
print("A =\n", np.round(A, 4))
print("B =\n", np.round(B, 4))
print("eigvals", np.round(eigvals, 4))
print("K =", np.round(K, 4))
print(f"theta_settle={theta_settle:.2f}s pos_settle={pos_settle:.2f}s "
      f"u_peak={u_peak:.2f}N ITAE={itae:.3f}")
