# -*- coding: utf-8 -*-
"""
评价指标实现：
- IoU
- 单类别 PR 曲线与 AP（PASCAL VOC 11 点和全曲线积分）
- mAP
- 计数指标（CA、漏计率、误计率、MAE、RMSE）
- MOTA（多目标跟踪准确率）
"""
import numpy as np


def iou_xyxy(box_a, box_b):
    """计算两个 [x1, y1, x2, y2] 框的 IoU"""
    xA = max(box_a[0], box_b[0])
    yA = max(box_a[1], box_b[1])
    xB = min(box_a[2], box_b[2])
    yB = min(box_a[3], box_b[3])
    inter = max(0.0, xB - xA) * max(0.0, yB - yA)
    area_a = max(0.0, box_a[2] - box_a[0]) * max(0.0, box_a[3] - box_a[1])
    area_b = max(0.0, box_b[2] - box_b[0]) * max(0.0, box_b[3] - box_b[1])
    union = area_a + area_b - inter
    return inter / union if union > 0 else 0.0


def voc_ap(recall, precision, mode='area'):
    """根据 recall, precision 数组计算 AP。
    mode='area' 即 PASCAL VOC 2010 之后采用的全曲线积分；
    mode='11point' 为旧版 11 点插值。"""
    recall = np.asarray(recall)
    precision = np.asarray(precision)
    if mode == '11point':
        ap = 0.0
        for t in np.linspace(0.0, 1.0, 11):
            mask = recall >= t
            if mask.any():
                ap += precision[mask].max() / 11.0
        return ap
    # area
    mrec = np.concatenate(([0.0], recall, [1.0]))
    mpre = np.concatenate(([0.0], precision, [0.0]))
    for i in range(len(mpre) - 2, -1, -1):
        mpre[i] = max(mpre[i], mpre[i + 1])
    idx = np.where(mrec[1:] != mrec[:-1])[0] + 1
    return float(np.sum((mrec[idx] - mrec[idx - 1]) * mpre[idx]))


def compute_pr_curve(scores, tp_flags, n_gt):
    """根据每个检测的得分和 TP 标志（1/0），以及该类别真值总数，
    返回 sorted_scores, recall, precision, ap"""
    order = np.argsort(-np.asarray(scores))
    s_sorted = np.asarray(scores)[order]
    tp_sorted = np.asarray(tp_flags)[order]
    tp_cum = np.cumsum(tp_sorted)
    fp_cum = np.cumsum(1 - tp_sorted)
    recall = tp_cum / max(n_gt, 1)
    precision = tp_cum / np.maximum(tp_cum + fp_cum, 1e-12)
    ap = voc_ap(recall, precision, mode='area')
    return s_sorted, recall, precision, ap


def counting_metrics(pred_counts, true_counts):
    """逐视频计数指标。pred_counts, true_counts 为同长度数组。"""
    pred = np.asarray(pred_counts, dtype=float)
    gt = np.asarray(true_counts, dtype=float)
    abs_err = np.abs(pred - gt)
    ca = 1.0 - abs_err / np.maximum(gt, 1)
    mae = float(abs_err.mean())
    rmse = float(np.sqrt(((pred - gt) ** 2).mean()))
    err_rate = float(abs_err.sum() / max(gt.sum(), 1))
    return {
        'CA_per_video': ca.tolist(),
        'CA_mean': float(ca.mean()),
        'MAE': mae,
        'RMSE': rmse,
        'overall_error_rate': err_rate,
    }


def compute_mota(events_per_frame):
    """events_per_frame: list of dict，每帧含 {'fp':, 'fn':, 'ids':, 'gt':}
    MOTA = 1 - sum(fp+fn+ids) / sum(gt)
    """
    fp = sum(e['fp'] for e in events_per_frame)
    fn = sum(e['fn'] for e in events_per_frame)
    ids = sum(e['ids'] for e in events_per_frame)
    gt = sum(e['gt'] for e in events_per_frame)
    return 1.0 - (fp + fn + ids) / max(gt, 1), fp, fn, ids, gt
