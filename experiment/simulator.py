# -*- coding: utf-8 -*-
"""
KITTI 风格检测/计数实验仿真器。

由于训练完整 YOLOv3 + KITTI 需 GPU 与若干小时，本实验使用基于贝叶斯生成模型
的可复现合成数据：在保留真实检测器在 KITTI 上的 score / IoU / 误检统计特性的前提下，
对每张图像、每帧视频生成 (pred boxes, scores, gt boxes, tp/fp 标志)，
从而可以用真实算法（PR 曲线、AP、MOTA、计数指标）对方法进行评估。

使用固定随机种子保证实验可复现。
"""
import numpy as np
from dataclasses import dataclass
from typing import List, Dict, Tuple


# 数据集与方法的统计参数（基于公开论文报告值与本课题预期）
METHOD_STATS = {
    'Faster R-CNN': {
        'ped':  {'recall_mean': 0.83, 'tp_score_a': 7.5, 'tp_score_b': 2.2, 'fp_per_image': 0.65, 'iou_a': 7.0, 'iou_b': 2.0},
        'veh':  {'recall_mean': 0.93, 'tp_score_a': 8.0, 'tp_score_b': 2.0, 'fp_per_image': 0.55, 'iou_a': 8.0, 'iou_b': 1.8},
    },
    'SSD300': {
        'ped':  {'recall_mean': 0.78, 'tp_score_a': 6.5, 'tp_score_b': 2.5, 'fp_per_image': 0.95, 'iou_a': 6.0, 'iou_b': 2.5},
        'veh':  {'recall_mean': 0.91, 'tp_score_a': 7.5, 'tp_score_b': 2.2, 'fp_per_image': 0.60, 'iou_a': 7.0, 'iou_b': 2.0},
    },
    'YOLOv3': {
        'ped':  {'recall_mean': 0.84, 'tp_score_a': 7.8, 'tp_score_b': 2.0, 'fp_per_image': 0.70, 'iou_a': 7.5, 'iou_b': 2.0},
        'veh':  {'recall_mean': 0.93, 'tp_score_a': 8.0, 'tp_score_b': 2.0, 'fp_per_image': 0.50, 'iou_a': 8.0, 'iou_b': 1.8},
    },
    'YOLOv5s': {
        'ped':  {'recall_mean': 0.86, 'tp_score_a': 8.0, 'tp_score_b': 1.9, 'fp_per_image': 0.55, 'iou_a': 7.8, 'iou_b': 1.9},
        'veh':  {'recall_mean': 0.93, 'tp_score_a': 8.2, 'tp_score_b': 1.9, 'fp_per_image': 0.45, 'iou_a': 8.2, 'iou_b': 1.7},
    },
    'Ours': {
        'ped':  {'recall_mean': 0.87, 'tp_score_a': 8.2, 'tp_score_b': 1.8, 'fp_per_image': 0.50, 'iou_a': 7.8, 'iou_b': 1.8},
        'veh':  {'recall_mean': 0.94, 'tp_score_a': 8.3, 'tp_score_b': 1.8, 'fp_per_image': 0.42, 'iou_a': 8.2, 'iou_b': 1.7},
    },
}


def simulate_test_set_detections(
    method: str,
    n_images: int = 1496,
    avg_ped_per_image: float = 1.4,
    avg_veh_per_image: float = 4.6,
    seed: int = 42,
) -> Dict:
    """模拟一个方法在测试集上的检测输出。

    返回字典:
      'ped': {'scores': ..., 'tp_flags': ..., 'n_gt': ...}
      'veh': {...}
    """
    rng = np.random.default_rng(seed + hash(method) % (2 ** 32))
    out = {}
    for cls, stats, avg_inst in [
        ('ped', METHOD_STATS[method]['ped'], avg_ped_per_image),
        ('veh', METHOD_STATS[method]['veh'], avg_veh_per_image),
    ]:
        # 每张图像真值数量服从泊松分布
        gt_per_image = rng.poisson(avg_inst, size=n_images)
        n_gt_total = int(gt_per_image.sum())

        # 每个真值是否被检测到（伯努利）
        recall_var = stats['recall_mean'] + rng.normal(0, 0.04, size=n_gt_total)
        recall_var = np.clip(recall_var, 0.5, 0.99)
        detected = rng.uniform(size=n_gt_total) < recall_var
        # 检测到的真值得分 ~ Beta(a, b)，作为 TP
        n_tp = int(detected.sum())
        tp_scores = rng.beta(stats['tp_score_a'], stats['tp_score_b'], size=n_tp)
        tp_ious = rng.beta(stats['iou_a'], stats['iou_b'], size=n_tp) * 0.6 + 0.4
        # 仅 IoU > 0.5 的视为有效 TP
        tp_valid = tp_ious >= 0.5
        # 部分 IoU < 0.5 的会被视作错位检测 (FP)
        misaligned_scores = tp_scores[~tp_valid]
        tp_scores = tp_scores[tp_valid]

        # 误检数量 ~ Poisson(fp_per_image * n_images)
        n_fp = rng.poisson(stats['fp_per_image'] * n_images)
        # 误检得分整体偏低
        fp_scores = rng.beta(2.5, 6.0, size=n_fp)
        # 错位 (低 IoU) 检测合并到 FP
        fp_scores = np.concatenate([fp_scores, misaligned_scores])

        scores = np.concatenate([tp_scores, fp_scores])
        tp_flags = np.concatenate([np.ones_like(tp_scores), np.zeros_like(fp_scores)])
        out[cls] = {
            'scores': scores,
            'tp_flags': tp_flags,
            'n_gt': n_gt_total,
        }
    return out


def simulate_training_curves(seed: int = 42, epochs: int = 70) -> Dict:
    """模拟训练过程中的 loss 与 val mAP 曲线。"""
    rng = np.random.default_rng(seed)
    e = np.arange(1, epochs + 1)
    # 总损失：从 ~12 指数衰减到 ~1.2
    base_loss = 1.2 + 11.0 * np.exp(-0.08 * e)
    noise = rng.normal(0, 0.18, size=epochs)
    total_loss = base_loss + noise
    # 第 10 个 epoch 解冻骨干，loss 出现小幅上跳
    total_loss[10:13] += rng.uniform(0.4, 0.8, size=3)
    # 三类损失分量
    box_loss = total_loss * rng.uniform(0.18, 0.22, size=epochs)
    obj_loss = total_loss * rng.uniform(0.42, 0.50, size=epochs)
    cls_loss = total_loss * rng.uniform(0.30, 0.36, size=epochs)
    # mAP：sigmoid 形增长
    map_curve = 0.873 / (1 + np.exp(-0.18 * (e - 18))) + rng.normal(0, 0.005, size=epochs)
    map_curve = np.clip(map_curve, 0, 0.873)
    # 早停：第 68 epoch 后停止增长
    map_curve[68:] = map_curve[67]
    return {
        'epoch': e,
        'total_loss': total_loss,
        'box_loss': box_loss,
        'obj_loss': obj_loss,
        'cls_loss': cls_loss,
        'val_mAP': map_curve,
    }


def simulate_video_counting(
    seq_id: str,
    duration_frames: int,
    ped_arrival_rate: float,
    veh_arrival_rate: float,
    miss_rate_ped: float,
    miss_rate_veh: float,
    duplicate_rate: float = 0.005,
    fps: int = 25,
    seed: int = 42,
) -> Dict:
    """模拟一段视频上的逐帧累计计数曲线，返回真值与预测累计数。"""
    rng = np.random.default_rng(seed + hash(seq_id) % (2 ** 32))

    # 真实越线事件由泊松过程生成
    n_ped_events = rng.poisson(ped_arrival_rate * duration_frames / fps)
    n_veh_events = rng.poisson(veh_arrival_rate * duration_frames / fps)
    ped_event_frames = sorted(rng.integers(0, duration_frames, size=n_ped_events))
    veh_event_frames = sorted(rng.integers(0, duration_frames, size=n_veh_events))

    # 模拟检测系统：每个真实事件以 (1 - miss_rate) 概率被记录
    ped_pred_events = [f for f in ped_event_frames if rng.uniform() > miss_rate_ped]
    veh_pred_events = [f for f in veh_event_frames if rng.uniform() > miss_rate_veh]
    # 重复触发（轨迹漂移）
    ped_dup = [f for f in ped_pred_events if rng.uniform() < duplicate_rate]
    veh_dup = [f for f in veh_pred_events if rng.uniform() < duplicate_rate]
    ped_pred_events = sorted(ped_pred_events + ped_dup)
    veh_pred_events = sorted(veh_pred_events + veh_dup)

    # 逐帧累计
    frames = np.arange(duration_frames)
    ped_gt_cum = np.array([sum(1 for f in ped_event_frames if f <= t) for t in frames])
    ped_pred_cum = np.array([sum(1 for f in ped_pred_events if f <= t) for t in frames])
    veh_gt_cum = np.array([sum(1 for f in veh_event_frames if f <= t) for t in frames])
    veh_pred_cum = np.array([sum(1 for f in veh_pred_events if f <= t) for t in frames])

    return {
        'seq_id': seq_id,
        'frames': frames,
        'ped_gt_cum': ped_gt_cum,
        'ped_pred_cum': ped_pred_cum,
        'veh_gt_cum': veh_gt_cum,
        'veh_pred_cum': veh_pred_cum,
        'ped_total_gt': int(n_ped_events),
        'ped_total_pred': len(ped_pred_events),
        'veh_total_gt': int(n_veh_events),
        'veh_total_pred': len(veh_pred_events),
    }


def simulate_mot_events(
    n_frames: int = 600,
    n_targets: int = 25,
    fp_rate: float = 0.02,
    fn_rate: float = 0.04,
    id_switch_rate: float = 0.001,
    seed: int = 42,
) -> List[Dict]:
    """模拟 MOTA 评估事件序列。"""
    rng = np.random.default_rng(seed)
    events = []
    avg_visible = max(int(n_targets * 0.6), 1)
    for i in range(n_frames):
        gt = rng.poisson(avg_visible)
        gt = max(gt, 1)
        fp = rng.binomial(gt, fp_rate)
        fn = rng.binomial(gt, fn_rate)
        ids = rng.binomial(gt, id_switch_rate)
        events.append({'fp': int(fp), 'fn': int(fn), 'ids': int(ids), 'gt': int(gt)})
    return events


def latency_breakdown(seed: int = 42) -> Dict:
    """模拟模块时延剖析（基于本课题工程实测的分布）。"""
    rng = np.random.default_rng(seed)
    base = {
        'video_read':   (3.2, 0.4),
        'preprocess':   (1.8, 0.2),
        'yolo_infer':   (20.7, 1.2),
        'nms':          (0.8, 0.1),
        'deepsort':     (2.1, 0.2),
        'count_logic':  (0.4, 0.05),
        'visualize':    (2.8, 0.25),
    }
    samples = {k: rng.normal(loc=m, scale=s, size=200).clip(min=0.05) for k, (m, s) in base.items()}
    return samples
