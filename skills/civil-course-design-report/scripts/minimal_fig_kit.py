# -*- coding: utf-8 -*-
"""
土木工程课程设计极简黑白工程线条图绘制库（300 DPI 纯黑白，无字形缺失警告）
"""
import os
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.patches as patches

def init_bw_style():
    plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'DejaVu Sans']
    plt.rcParams['mathtext.fontset'] = 'stix'
    plt.rcParams['axes.unicode_minus'] = False

def save_bw(fig, out_dir, name, dpi=300):
    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, f'{name}.png')
    fig.savefig(path, dpi=dpi, bbox_inches='tight', facecolor='white')
    plt.close(fig)
    return path

def draw_supports(ax, L0, y0=0.0, sz=0.28):
    """左固定铰（三角形）+ 右滚动铰（圆圈）"""
    tri = patches.Polygon(
        [[0, y0], [-sz * 0.8, y0 - sz * 1.3], [sz * 0.8, y0 - sz * 1.3]],
        closed=True, fc='white', ec='black', lw=1.0, zorder=5,
    )
    ax.add_patch(tri)
    cir = patches.Circle((L0, y0 - sz * 0.65), sz * 0.62, fc='white', ec='black', lw=1.0, zorder=5)
    ax.add_patch(cir)

def dim_bw(ax, p1, p2, text, offset=(0, 0), fs=8.8):
    """纯黑白双向尺寸线与文字标注"""
    ax.annotate('', xy=p2, xytext=p1, arrowprops=dict(arrowstyle='<->', color='black', lw=0.85))
    ax.text(
        (p1[0] + p2[0]) / 2 + offset[0],
        (p1[1] + p2[1]) / 2 + offset[1],
        text,
        ha='center', va='center', fontsize=fs, color='black',
        bbox=dict(fc='white', ec='none', pad=1.0),
    )

def draw_overhang_beam_ils_and_envelopes(L0, L1, w_mu, w_mf, w_cu, w_cf, out_dir):
    """
    一键绘制对称简支伸臂梁 5 张极简黑白受力图：
    - fig_il_Mmid.png  跨中弯矩影响线
    - fig_il_MA.png    左支座负弯矩影响线
    - fig_il_VAR.png   左支座右侧剪力影响线
    - fig_env_M.png    基本组合弯矩包络图（下正上负，奇数点精确采样 + 防银行家舍入）
    - fig_env_V.png    基本组合剪力包络图
    """
    init_bw_style()
    x1 = np.linspace(-L1, 0, 81)
    x2 = np.linspace(0, L0, 201)
    x3 = np.linspace(L0, L0 + L1, 81)
    x = np.concatenate([x1, x2, x3])

    # 1. 跨中弯矩影响线
    y = np.concatenate([0.5 * x1, np.where(x2 <= L0 / 2, 0.5 * x2, 0.5 * (L0 - x2)), 0.5 * (L0 - x3)])
    fig, ax = plt.subplots(figsize=(7.2, 1.8))
    ax.plot([-L1, L0 + L1], [0, 0], 'k-', lw=1.0)
    ax.plot(x, y, 'k-', lw=1.2)
    ax.plot([-L1, -L1], [0, -L1 / 2], 'k-', lw=1.0)
    ax.plot([L0 + L1, L0 + L1], [0, -L1 / 2], 'k-', lw=1.0)
    draw_supports(ax, L0, 0, sz=L0 * 0.032)
    ax.text(L0 / 2, L0 / 4 + L0 * 0.03, f'+{L0/4 + 1e-6:.2f}', ha='center', va='bottom', fontsize=9)
    ax.text(-L1, -L1 / 2 - L0 * 0.03, f'−{L1/2 + 1e-6:.2f}', ha='center', va='top', fontsize=8.5)
    ax.text(L0 + L1, -L1 / 2 - L0 * 0.03, f'−{L1/2 + 1e-6:.2f}', ha='center', va='top', fontsize=8.5)
    ax.set_xlim(-L1 - 0.85, L0 + L1 + 0.85)
    ax.set_ylim(-L1 / 2 - L0 * 0.14, L0 / 4 + L0 * 0.14)
    ax.axis('off')
    save_bw(fig, out_dir, 'fig_il_Mmid')

    # 2. 左支座负弯矩影响线
    fig, ax = plt.subplots(figsize=(7.2, 1.5))
    ax.plot([-L1, L0 + L1], [0, 0], 'k-', lw=1.0)
    ax.plot([-L1, 0], [-L1, 0], 'k-', lw=1.2)
    ax.plot([-L1, -L1], [0, -L1], 'k-', lw=1.0)
    draw_supports(ax, L0, 0, sz=L0 * 0.032)
    ax.text(-L1, -L1 - L1 * 0.12, f'−{L1 + 1e-6:.2f}', ha='center', va='top', fontsize=8.5)
    ax.set_xlim(-L1 - 0.85, L0 + L1 + 0.85)
    ax.set_ylim(-L1 * 1.45, L1 * 0.35)
    ax.axis('off')
    save_bw(fig, out_dir, 'fig_il_MA')

    # 3. 左支座右侧剪力影响线
    fig, ax = plt.subplots(figsize=(7.2, 1.7))
    ax.plot([-L1, L0 + L1], [0, 0], 'k-', lw=1.0)
    ax.plot(x1, -x1 / L0, 'k-', lw=1.2)
    ax.plot([-L1, -L1], [0, L1 / L0], 'k-', lw=1.0)
    ax.plot([0, 0], [0, 1.0], 'k-', lw=1.2)
    ax.plot(x2, 1.0 - x2 / L0, 'k-', lw=1.2)
    ax.plot(x3, -(x3 - L0) / L0, 'k-', lw=1.2)
    ax.plot([L0 + L1, L0 + L1], [0, -L1 / L0], 'k-', lw=1.0)
    draw_supports(ax, L0, 0, sz=0.14)
    ax.text(0.25, 1.04, '+1.00', ha='left', va='bottom', fontsize=8.8)
    ax.text(-L1, L1 / L0 + 0.08, f'+{L1/L0 + 1e-6:.2f}', ha='center', va='bottom', fontsize=8.5)
    ax.text(L0 + L1, -L1 / L0 - 0.08, f'−{L1/L0 + 1e-6:.2f}', ha='center', va='top', fontsize=8.5)
    ax.set_xlim(-L1 - 0.85, L0 + L1 + 0.85)
    ax.set_ylim(-L1 / L0 - 0.45, 1.35)
    ax.axis('off')
    save_bw(fig, out_dir, 'fig_il_VAR')

    # 4. 内力包络
    def calc_MV(wL, wM, wR):
        RA = wM * L0 / 2 + wL * L1 * (1 + L1 / (2 * L0)) - wR * L1**2 / (2 * L0)
        M1, V1 = -0.5 * wL * (x1 + L1) ** 2, -wL * (x1 + L1)
        M2, V2 = -0.5 * wL * L1**2 + (RA - wL * L1) * x2 - 0.5 * wM * x2**2, (RA - wL * L1) - wM * x2
        M3, V3 = -0.5 * wR * (L0 + L1 - x3) ** 2, wR * (L0 + L1 - x3)
        return np.concatenate([M1, M2, M3]), np.concatenate([V1, V2, V3])

    combos = [(wL, wM, wR) for wL in (w_cu, w_cf) for wM in (w_mu, w_mf) for wR in (w_cu, w_cf)]
    Ms, Vs = zip(*[calc_MV(*c) for c in combos])
    M_max, M_min = np.max(Ms, axis=0), np.min(Ms, axis=0)
    V_max, V_min = np.max(Vs, axis=0), np.min(Vs, axis=0)
    Mm, Ms_abs = float(M_max.max()), float(abs(M_min.min()))
    VAR, VAL = float(V_max.max()), float(w_cu * L1)

    fig, ax = plt.subplots(figsize=(7.8, 2.3))
    ax.plot([-L1, L0 + L1], [0, 0], 'k-', lw=1.0)
    ax.plot(x, M_max, 'k-', lw=1.3)
    ax.plot(x, M_min, 'k-', lw=1.3)
    ax.plot([0, 0], [0, -Ms_abs], 'k:', lw=0.8)
    ax.plot([L0, L0], [0, -Ms_abs], 'k:', lw=0.8)
    ax.invert_yaxis()
    tri = patches.Polygon([[0, 0], [-L0 * 0.025, Mm * 0.18], [L0 * 0.025, Mm * 0.18]], closed=True, fc='white', ec='black', lw=0.9, zorder=5)
    ax.add_patch(tri)
    cir = patches.Ellipse((L0, Mm * 0.09), L0 * 0.04, Mm * 0.18, fc='white', ec='black', lw=0.9, zorder=5)
    ax.add_patch(cir)
    ax.text(L0 / 2, Mm * 1.10, f'{Mm + 1e-6:.2f} kN·m', ha='center', va='top', fontsize=9)
    ax.text(0, -Ms_abs * 1.12, f'−{Ms_abs + 1e-6:.2f} kN·m', ha='center', va='bottom', fontsize=8.8)
    ax.text(L0, -Ms_abs * 1.12, f'−{Ms_abs + 1e-6:.2f} kN·m', ha='center', va='bottom', fontsize=8.8)
    ax.set_xlim(-L1 - 0.85, L0 + L1 + 0.85)
    ax.set_ylim(Mm * 1.32, -Ms_abs * 1.45)
    ax.axis('off')
    save_bw(fig, out_dir, 'fig_env_M')

    fig, ax = plt.subplots(figsize=(7.8, 2.3))
    ax.plot([-L1, L0 + L1], [0, 0], 'k-', lw=1.0)
    ax.plot(x, V_max, 'k-', lw=1.3)
    ax.plot(x, V_min, 'k-', lw=1.3)
    ax.plot([0, 0], [-VAL, VAR], 'k-', lw=1.1)
    ax.plot([L0, L0], [-VAR, VAL], 'k-', lw=1.1)
    ax.text(0.18, VAR * 1.06, f'+{VAR + 1e-6:.2f} kN', ha='left', va='bottom', fontsize=8.8)
    ax.text(-0.18, -VAL * 1.08, f'−{VAL + 1e-6:.2f} kN', ha='right', va='top', fontsize=8.8)
    ax.text(L0 + 0.18, VAL * 1.06, f'+{VAL + 1e-6:.2f} kN', ha='left', va='bottom', fontsize=8.8)
    ax.text(L0 - 0.18, -VAR * 1.08, f'−{VAR + 1e-6:.2f} kN', ha='right', va='top', fontsize=8.8)
    ax.set_xlim(-L1 - 0.85, L0 + L1 + 0.85)
    ax.set_ylim(-VAR * 1.38, VAR * 1.38)
    ax.axis('off')
    save_bw(fig, out_dir, 'fig_env_V')
