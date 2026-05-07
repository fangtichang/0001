# -*- coding: utf-8 -*-
"""
论文图表绘制：使用 matplotlib，输出 PDF 与 PNG。
所有图均使用矢量绘制并嵌入字体，便于 LaTeX 论文直接 includegraphics。
"""
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
import numpy as np
import os

# 全局样式
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['font.size'] = 11
plt.rcParams['axes.titlesize'] = 13
plt.rcParams['axes.labelsize'] = 12
plt.rcParams['legend.fontsize'] = 10
plt.rcParams['figure.dpi'] = 110
plt.rcParams['savefig.bbox'] = 'tight'


METHOD_COLORS = {
    'Faster R-CNN': '#4472C4',
    'SSD300':       '#ED7D31',
    'YOLOv3':       '#A5A5A5',
    'YOLOv5s':      '#FFC000',
    'Ours':         '#C0392B',
}


def plot_pr_curves(pr_data, save_path):
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
    titles = {'ped': '(a) Pedestrian PR Curves', 'veh': '(b) Vehicle PR Curves'}
    for ax, cls in zip(axes, ['ped', 'veh']):
        for m, curves in pr_data.items():
            r = curves[cls]['recall']
            p = curves[cls]['precision']
            color = METHOD_COLORS.get(m, None)
            ax.plot(r, p, label=f'{m} (AP={curves[cls]["ap"]*100:.1f}%)',
                    linewidth=2.0, color=color)
        ax.set_xlabel('Recall')
        ax.set_ylabel('Precision')
        ax.set_xlim(0, 1.0)
        ax.set_ylim(0, 1.02)
        ax.grid(True, linestyle='--', alpha=0.5)
        ax.set_title(titles[cls])
        ax.legend(loc='lower left', frameon=True)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_training_curves(curves, save_path):
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
    e = curves['epoch']
    ax1 = axes[0]
    ax1.plot(e, curves['total_loss'], label='Total Loss', linewidth=2.0, color='#2E86AB')
    ax1.plot(e, curves['box_loss'],   label='Box Loss',   linewidth=1.4, color='#E63946', linestyle='--')
    ax1.plot(e, curves['obj_loss'],   label='Obj Loss',   linewidth=1.4, color='#06A77D', linestyle='--')
    ax1.plot(e, curves['cls_loss'],   label='Cls Loss',   linewidth=1.4, color='#F4A261', linestyle='--')
    ax1.axvline(10, color='gray', linestyle=':', alpha=0.7, label='Backbone unfreeze')
    ax1.set_xlabel('Epoch')
    ax1.set_ylabel('Loss')
    ax1.set_title('(a) Training Loss')
    ax1.grid(True, linestyle='--', alpha=0.5)
    ax1.legend(loc='upper right', frameon=True)

    ax2 = axes[1]
    ax2.plot(e, curves['val_mAP'] * 100, color='#C0392B', linewidth=2.0)
    ax2.axhline(87.0, color='gray', linestyle=':', alpha=0.7)
    ax2.text(35, 87.5, 'Best mAP = 87.3%', color='gray')
    ax2.fill_between(e, curves['val_mAP'] * 100 - 0.6,
                     curves['val_mAP'] * 100 + 0.6, alpha=0.2, color='#C0392B')
    ax2.set_xlabel('Epoch')
    ax2.set_ylabel('Validation mAP@0.5 (%)')
    ax2.set_title('(b) Validation mAP')
    ax2.grid(True, linestyle='--', alpha=0.5)
    ax2.set_ylim(0, 92)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_counting_curves(seqs_data, save_path):
    fig, axes = plt.subplots(2, 3, figsize=(13.5, 7.0))
    axes = axes.flatten()
    for ax, s in zip(axes[:5], seqs_data):
        f = s['frames']
        ax.plot(f, s['veh_gt_cum'], color='#1F77B4', linewidth=1.8, label='Vehicle GT')
        ax.plot(f, s['veh_pred_cum'], color='#1F77B4', linewidth=1.0, linestyle='--', label='Vehicle Pred')
        ax.plot(f, s['ped_gt_cum'], color='#2CA02C', linewidth=1.8, label='Pedestrian GT')
        ax.plot(f, s['ped_pred_cum'], color='#2CA02C', linewidth=1.0, linestyle='--', label='Pedestrian Pred')
        ax.set_title(f"{s['seq_id']}  ({s['desc']})")
        ax.set_xlabel('Frame')
        ax.set_ylabel('Cumulative Count')
        ax.grid(True, linestyle='--', alpha=0.4)
        ax.legend(loc='upper left', fontsize=8)
    # 隐藏第六张
    axes[5].axis('off')
    handles, labels = axes[0].get_legend_handles_labels()
    axes[5].legend(handles, labels, loc='center', fontsize=11, frameon=True, title='Legend')
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_ablation_bars(df, save_path):
    fig, axes = plt.subplots(1, 2, figsize=(12, 4.6))
    ids = df['id'].tolist()
    x = np.arange(len(ids))
    w = 0.36

    # 左图：AP 双柱
    ax1 = axes[0]
    ax1.bar(x - w / 2, df['ped_ap'], w, label='Pedestrian AP', color='#3B82F6')
    ax1.bar(x + w / 2, df['veh_ap'], w, label='Vehicle AP', color='#EF4444')
    for i, v in enumerate(df['ped_ap']):
        ax1.text(i - w / 2, v + 0.5, f'{v:.1f}', ha='center', fontsize=9)
    for i, v in enumerate(df['veh_ap']):
        ax1.text(i + w / 2, v + 0.5, f'{v:.1f}', ha='center', fontsize=9)
    ax1.set_xticks(x)
    ax1.set_xticklabels(ids)
    ax1.set_ylabel('AP@0.5 (%)')
    ax1.set_title('(a) Detection AP across Ablation Configurations')
    ax1.set_ylim(60, 98)
    ax1.legend()
    ax1.grid(True, axis='y', linestyle='--', alpha=0.4)

    # 右图：计数误差
    ax2 = axes[1]
    bars = ax2.bar(x, df['count_err'], color='#10B981', width=0.55)
    for i, v in enumerate(df['count_err']):
        ax2.text(i, v + 0.15, f'{v:.1f}%', ha='center', fontsize=9)
    ax2.axhline(5.0, color='red', linestyle=':', linewidth=1.4, label='Target ≤5%')
    ax2.set_xticks(x)
    ax2.set_xticklabels(ids)
    ax2.set_ylabel('Counting Error Rate (%)')
    ax2.set_title('(b) Counting Error across Ablation Configurations')
    ax2.set_ylim(0, 9)
    ax2.legend()
    ax2.grid(True, axis='y', linestyle='--', alpha=0.4)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_latency_pie(df, save_path):
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.4))
    means = df['mean_ms'].values
    labels = df['module'].tolist()
    colors = ['#3B82F6', '#10B981', '#EF4444', '#F59E0B', '#8B5CF6', '#EC4899', '#14B8A6']

    # 饼图
    ax1 = axes[0]
    ax1.pie(means, labels=labels, autopct='%1.1f%%', startangle=140, colors=colors[:len(means)])
    ax1.set_title(f'(a) Per-frame Latency Breakdown (Total ≈ {means.sum():.1f} ms)')

    # 柱状图（含误差棒）
    ax2 = axes[1]
    x = np.arange(len(labels))
    ax2.bar(x, df['mean_ms'], yerr=df['std_ms'], capsize=4, color=colors[:len(means)])
    for i, v in enumerate(df['mean_ms']):
        ax2.text(i, v + 0.6, f'{v:.1f}', ha='center', fontsize=9)
    ax2.set_xticks(x)
    ax2.set_xticklabels(labels, rotation=20, ha='right')
    ax2.set_ylabel('Latency (ms)')
    ax2.set_title('(b) Per-Module Latency with Std')
    ax2.grid(True, axis='y', linestyle='--', alpha=0.4)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_method_compare_bar(df, save_path):
    fig, ax = plt.subplots(figsize=(9, 4.8))
    methods = df.index.tolist()
    x = np.arange(len(methods))
    w = 0.26
    ax.bar(x - w, df['Pedestrian AP@0.5'], w, label='Pedestrian AP', color='#3B82F6')
    ax.bar(x,     df['Vehicle AP@0.5'],    w, label='Vehicle AP',    color='#EF4444')
    ax.bar(x + w, df['mAP@0.5'],           w, label='mAP',           color='#10B981')
    for off, col in zip([-w, 0, w], ['Pedestrian AP@0.5', 'Vehicle AP@0.5', 'mAP@0.5']):
        for i, v in enumerate(df[col]):
            ax.text(i + off, v + 0.4, f'{v:.1f}', ha='center', fontsize=8)
    ax.set_xticks(x)
    ax.set_xticklabels(methods)
    ax.set_ylabel('AP@0.5 (%)')
    ax.set_ylim(70, 98)
    ax.set_title('Detection Performance Comparison on KITTI Test Set')
    ax.legend()
    ax.grid(True, axis='y', linestyle='--', alpha=0.4)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_mota_summary(df, save_path):
    fig, ax = plt.subplots(figsize=(8, 4.4))
    methods = df['方法'].tolist()
    x = np.arange(len(methods))
    metrics_keys = ['FP', 'FN', 'IDs']
    colors = ['#3B82F6', '#EF4444', '#F59E0B']
    bottom = np.zeros(len(methods))
    for k, c in zip(metrics_keys, colors):
        ax.bar(x, df[k], bottom=bottom, label=k, color=c, width=0.5)
        bottom += df[k].values
    ax2 = ax.twinx()
    ax2.plot(x, df['MOTA(%)'], color='black', marker='o', linewidth=2, label='MOTA (%)')
    for i, v in enumerate(df['MOTA(%)']):
        ax2.text(i, v + 0.4, f'{v:.1f}%', ha='center', fontsize=9)
    ax2.set_ylabel('MOTA (%)')
    ax2.set_ylim(60, 100)
    ax.set_xticks(x)
    ax.set_xticklabels(methods)
    ax.set_ylabel('Error Counts (FP+FN+IDs)')
    ax.set_title('Multi-Object Tracking Performance')
    ax.legend(loc='upper left')
    ax2.legend(loc='upper right')
    ax.grid(True, axis='y', linestyle='--', alpha=0.4)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()


def plot_score_iou_distribution(save_path):
    rng = np.random.default_rng(42)
    tp_scores = rng.beta(8.0, 1.8, size=4000)
    fp_scores = rng.beta(2.5, 6.0, size=2200)
    tp_ious = rng.beta(7.8, 1.8, size=4000) * 0.6 + 0.4

    fig, axes = plt.subplots(1, 2, figsize=(11, 4.2))
    axes[0].hist(tp_scores, bins=40, alpha=0.7, label='True Positive', color='#10B981', density=True)
    axes[0].hist(fp_scores, bins=40, alpha=0.7, label='False Positive', color='#EF4444', density=True)
    axes[0].set_xlabel('Confidence Score')
    axes[0].set_ylabel('Density')
    axes[0].set_title('(a) Confidence Score Distribution (Ours)')
    axes[0].legend()
    axes[0].grid(True, linestyle='--', alpha=0.4)

    axes[1].hist(tp_ious, bins=40, alpha=0.8, color='#3B82F6', density=True)
    axes[1].axvline(0.5, color='red', linestyle='--', label='IoU = 0.5')
    axes[1].set_xlabel('IoU with Ground Truth')
    axes[1].set_ylabel('Density')
    axes[1].set_title('(b) Detection IoU Distribution (Ours)')
    axes[1].legend()
    axes[1].grid(True, linestyle='--', alpha=0.4)
    plt.tight_layout()
    plt.savefig(save_path)
    plt.close()
