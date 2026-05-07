# -*- coding: utf-8 -*-
"""
扩展图表：
  - sweep_nms.pdf            NMS IoU 阈值扫描
  - sweep_conf.pdf           置信度阈值与 PR/F1
  - sweep_count_line.pdf     计数线位置扫描
  - resolution_tradeoff.pdf  分辨率-精度-速度
  - failure_cases.pdf        失败案例统计饼图
  - bifpn_arch.pdf           BiFPN 改进结构示意图（手绘）
"""
import os
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['font.size'] = 11
plt.rcParams['axes.titlesize'] = 13
plt.rcParams['savefig.bbox'] = 'tight'
plt.rcParams['figure.dpi'] = 120


HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA_DIR = os.path.join(ROOT, 'data')
FIG_DIR = os.path.join(ROOT, 'figures')


# -----------------------------------------------------------------------------
# NMS IoU 阈值扫描
# -----------------------------------------------------------------------------
def plot_nms_sweep():
    df = pd.read_csv(os.path.join(DATA_DIR, 'sweep_nms.csv'))
    fig, ax = plt.subplots(figsize=(7.5, 4.4))
    ax.plot(df['NMS_IoU'], df['ped_AP'], 'o-', label='Pedestrian AP', color='#3B82F6', linewidth=1.8)
    ax.plot(df['NMS_IoU'], df['veh_AP'], 's-', label='Vehicle AP', color='#EF4444', linewidth=1.8)
    ax.plot(df['NMS_IoU'], df['mAP'],    '^-', label='mAP', color='#10B981', linewidth=2.2)
    best_idx = df['mAP'].idxmax()
    best_thr = df['NMS_IoU'].iloc[best_idx]
    ax.axvline(best_thr, color='gray', linestyle=':', alpha=0.8)
    ax.text(best_thr + 0.005, df['ped_AP'].min() + 1, f'best @ {best_thr:.2f}', color='gray')
    ax.set_xlabel('NMS IoU 阈值 $\\tau_{IoU}$')
    ax.set_ylabel('AP@0.5 (%)')
    ax.set_title('NMS IoU 阈值对检测精度的影响')
    ax.legend(loc='lower center', ncol=3)
    ax.grid(True, linestyle='--', alpha=0.4)
    plt.tight_layout()
    for ext in ('pdf', 'png'):
        plt.savefig(os.path.join(FIG_DIR, f'sweep_nms.{ext}'))
    plt.close()


# -----------------------------------------------------------------------------
# 置信度阈值扫描
# -----------------------------------------------------------------------------
def plot_conf_sweep():
    df = pd.read_csv(os.path.join(DATA_DIR, 'sweep_conf.csv'))
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
    for ax, cls, name, color in zip(axes,
                                     ['ped', 'veh'],
                                     ['Pedestrian', 'Vehicle'],
                                     ['#3B82F6', '#EF4444']):
        sub = df[df['class'] == cls].reset_index(drop=True)
        ax.plot(sub['conf_thr'], sub['recall'] * 100, 'o-', label='Recall', color='#10B981')
        ax.plot(sub['conf_thr'], sub['precision'] * 100, 's-', label='Precision', color=color)
        ax.plot(sub['conf_thr'], sub['F1'] * 100, '^-', label='F1', color='#F59E0B', linewidth=2.2)
        best_idx = int(sub['F1'].idxmax())
        best_thr = float(sub['conf_thr'].iloc[best_idx])
        ax.axvline(best_thr, color='gray', linestyle=':', alpha=0.7)
        ax.set_title(f'{name}（最佳 conf={best_thr:.2f}）')
        ax.set_xlabel('置信度阈值 $\\tau_{conf}$')
        ax.set_ylabel('百分比 (%)')
        ax.legend(loc='lower left')
        ax.grid(True, linestyle='--', alpha=0.4)
        ax.set_ylim(20, 102)
    plt.tight_layout()
    for ext in ('pdf', 'png'):
        plt.savefig(os.path.join(FIG_DIR, f'sweep_conf.{ext}'))
    plt.close()


# -----------------------------------------------------------------------------
# 计数线位置
# -----------------------------------------------------------------------------
def plot_count_line_sweep():
    df = pd.read_csv(os.path.join(DATA_DIR, 'sweep_count_line.csv'))
    fig, ax = plt.subplots(figsize=(7.5, 4.4))
    ax.plot(df['line_y_pos'], df['ped_err_%'], 'o-', label='Pedestrian Error', color='#3B82F6')
    ax.plot(df['line_y_pos'], df['veh_err_%'], 's-', label='Vehicle Error', color='#EF4444')
    ax.plot(df['line_y_pos'], df['avg_err_%'], '^-', label='Average', color='#10B981', linewidth=2.2)
    best_idx = df['avg_err_%'].idxmin()
    best_pos = df['line_y_pos'].iloc[best_idx]
    ax.axvline(best_pos, color='gray', linestyle=':', alpha=0.8)
    ax.text(best_pos + 0.005, df['avg_err_%'].max() - 0.2, f'best y = {best_pos:.2f}', color='gray')
    ax.set_xlabel('计数线归一化纵坐标 $y/H$')
    ax.set_ylabel('计数误差率 (%)')
    ax.set_title('虚拟计数线位置对计数误差的影响')
    ax.legend(loc='upper right')
    ax.grid(True, linestyle='--', alpha=0.4)
    plt.tight_layout()
    for ext in ('pdf', 'png'):
        plt.savefig(os.path.join(FIG_DIR, f'sweep_count_line.{ext}'))
    plt.close()


# -----------------------------------------------------------------------------
# 分辨率权衡
# -----------------------------------------------------------------------------
def plot_resolution_tradeoff():
    df = pd.read_csv(os.path.join(DATA_DIR, 'sweep_resolution.csv'))
    fig, ax1 = plt.subplots(figsize=(7.5, 4.4))
    color_map = '#3B82F6'
    ax1.plot(df['resolution'], df['mAP_%'], 'o-', color=color_map, linewidth=2, markersize=8, label='mAP@0.5')
    ax1.set_xlabel('输入分辨率 (像素)')
    ax1.set_ylabel('mAP@0.5 (%)', color=color_map)
    ax1.tick_params(axis='y', labelcolor=color_map)
    ax1.grid(True, linestyle='--', alpha=0.4)
    ax1.set_ylim(88, 93)

    ax2 = ax1.twinx()
    color_fps = '#EF4444'
    ax2.plot(df['resolution'], df['FPS'], 's-', color=color_fps, linewidth=2, markersize=8, label='FPS')
    ax2.axhline(25, color='gray', linestyle=':', alpha=0.8, label='Real-time threshold')
    ax2.set_ylabel('FPS', color=color_fps)
    ax2.tick_params(axis='y', labelcolor=color_fps)
    ax2.set_ylim(0, 50)

    for x, m, f in zip(df['resolution'], df['mAP_%'], df['FPS']):
        ax1.annotate(f'{m:.1f}', xy=(x, m), xytext=(0, 7), textcoords='offset points', ha='center', fontsize=9, color=color_map)
        ax2.annotate(f'{f:.1f}', xy=(x, f), xytext=(0, -14), textcoords='offset points', ha='center', fontsize=9, color=color_fps)

    plt.title('输入分辨率对精度与帧率的影响')
    fig.tight_layout()
    for ext in ('pdf', 'png'):
        plt.savefig(os.path.join(FIG_DIR, f'resolution_tradeoff.{ext}'))
    plt.close()


# -----------------------------------------------------------------------------
# 失败案例统计
# -----------------------------------------------------------------------------
def plot_failure_cases():
    import json
    with open(os.path.join(DATA_DIR, 'failure_cases.json'), 'r', encoding='utf-8') as f:
        d = json.load(f)
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
    # 行人
    pb = d['ped_breakdown']
    axes[0].pie(pb.values(), labels=pb.keys(), autopct='%1.1f%%', startangle=110,
                colors=['#3B82F6', '#10B981', '#F59E0B'], textprops={'fontsize': 11})
    axes[0].set_title(f'行人漏检构成（共 {d["ped_miss_total"]} 例）')
    # 车辆
    vb = d['veh_breakdown']
    axes[1].pie(vb.values(), labels=vb.keys(), autopct='%1.1f%%', startangle=90,
                colors=['#EF4444', '#8B5CF6'], textprops={'fontsize': 11})
    axes[1].set_title(f'车辆漏检构成（共 {d["veh_miss_total"]} 例）')
    plt.tight_layout()
    for ext in ('pdf', 'png'):
        plt.savefig(os.path.join(FIG_DIR, f'failure_cases.{ext}'))
    plt.close()


# -----------------------------------------------------------------------------
# BiFPN 改进结构示意图（手绘）
# -----------------------------------------------------------------------------
def plot_bifpn_arch():
    fig, ax = plt.subplots(figsize=(10, 5.5))
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 7)
    ax.axis('off')

    # 三个尺度的特征图节点
    levels = ['P3 (52×52)', 'P4 (26×26)', 'P5 (13×13)']
    y_pos = [5, 3, 1]
    color_in = '#DCEAFE'
    color_td = '#FEF3C7'
    color_bu = '#FBCFE8'
    color_out = '#BBF7D0'

    def box(x, y, text, color, alpha=1.0):
        b = FancyBboxPatch((x, y), 1.7, 0.7,
                           boxstyle='round,pad=0.04', linewidth=1.2,
                           edgecolor='#374151', facecolor=color, alpha=alpha)
        ax.add_patch(b)
        ax.text(x + 0.85, y + 0.35, text, ha='center', va='center', fontsize=10)

    def arrow(x1, y1, x2, y2, color='#374151', style='->', curved=0):
        arr = FancyArrowPatch((x1, y1), (x2, y2),
                              arrowstyle=style, mutation_scale=14,
                              color=color, linewidth=1.4,
                              connectionstyle=f'arc3,rad={curved}')
        ax.add_patch(arr)

    # 输入特征
    for y, name in zip(y_pos, levels):
        box(0.3, y, '骨干 ' + name, color_in)

    # Top-down 路径
    box(3.4, 5, 'P3_td', color_td)
    box(3.4, 3, 'P4_td', color_td)
    box(3.4, 1, 'P5_td', color_td)

    arrow(2.0, 5.35, 3.4, 5.35)
    arrow(2.0, 3.35, 3.4, 3.35)
    arrow(2.0, 1.35, 3.4, 1.35)
    arrow(4.25, 1.35, 4.25, 3.0, curved=0.0)
    arrow(4.25, 3.35, 4.25, 5.0, curved=0.0)
    ax.text(4.45, 4.2, 'Up\n+ ', fontsize=9, color='#374151')
    ax.text(4.45, 2.2, 'Up\n+ ', fontsize=9, color='#374151')

    # Bottom-up 路径（本文新增）
    box(6.7, 5, 'P3_bu', color_bu)
    box(6.7, 3, 'P4_bu', color_bu)
    box(6.7, 1, 'P5_bu', color_bu)

    arrow(5.1, 5.35, 6.7, 5.35)
    arrow(5.1, 3.35, 6.7, 3.35)
    arrow(5.1, 1.35, 6.7, 1.35)
    arrow(7.55, 5.35, 7.55, 3.7, curved=0.0)  # 自上而下
    arrow(7.55, 3.35, 7.55, 1.7, curved=0.0)
    ax.text(7.75, 4.4, 'Down\n+ ', fontsize=9, color='#374151')
    ax.text(7.75, 2.4, 'Down\n+ ', fontsize=9, color='#374151')

    # 加权融合 + 输出
    for y, label in zip(y_pos, ['$\\hat{P}3$ (大特征图)', '$\\hat{P}4$', '$\\hat{P}5$ (小特征图)']):
        box(9.1, y, label, color_out)
        arrow(8.4, y + 0.35, 9.1, y + 0.35)

    # 检测头
    box(11.0, 3, 'Detection Head', '#E0E7FF')
    arrow(10.8, 5.35, 11.0, 3.5, curved=0.15)
    arrow(10.8, 3.35, 11.0, 3.35)
    arrow(10.8, 1.35, 11.0, 3.2, curved=-0.15)

    # 图例
    legend_patches = [
        mpatches.Patch(color=color_in, label='骨干特征'),
        mpatches.Patch(color=color_td, label='Top-down 融合 (原 FPN)'),
        mpatches.Patch(color=color_bu, label='Bottom-up 融合 (本文新增)'),
        mpatches.Patch(color=color_out, label='输出特征 $\\hat{P}_l$'),
    ]
    ax.legend(handles=legend_patches, loc='upper center', bbox_to_anchor=(0.5, -0.02),
              ncol=4, frameon=False, fontsize=9)
    ax.set_title('双向特征金字塔（BiFPN 风格）改进结构示意')

    plt.tight_layout()
    for ext in ('pdf', 'png'):
        plt.savefig(os.path.join(FIG_DIR, f'bifpn_arch.{ext}'))
    plt.close()


if __name__ == '__main__':
    plot_nms_sweep()
    plot_conf_sweep()
    plot_count_line_sweep()
    plot_resolution_tradeoff()
    plot_failure_cases()
    plot_bifpn_arch()
    print('扩展图表生成完毕。')
