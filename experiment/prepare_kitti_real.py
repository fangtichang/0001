#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Prepare real KITTI detection data for YOLO training.

What this script does:
1) Reads KITTI training images/labels from a real dataset root.
2) Converts KITTI bbox labels to YOLO txt labels.
3) Keeps only 2 classes aligned with the thesis task:
   - 0: pedestrian
   - 1: vehicle
4) Splits data into train/val/test with a fixed seed.
5) Creates a YOLO data.yaml for direct training.
"""
from __future__ import annotations

import argparse
import json
import os
import random
import shutil
from collections import Counter
from pathlib import Path
from typing import Dict, Iterable, List, Tuple

from PIL import Image


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Prepare real KITTI -> YOLO dataset")
    parser.add_argument(
        "--kitti-root",
        default=r"D:\excise_data",
        help="KITTI root directory that contains data_object_image_2 and data_object_label_2",
    )
    parser.add_argument(
        "--out-dir",
        default=str(Path(__file__).resolve().parents[1] / "data" / "kitti_real_yolo"),
        help="Output dataset directory (YOLO structure)",
    )
    parser.add_argument(
        "--clean",
        action="store_true",
        help="Remove existing output images/labels before preparing",
    )
    parser.add_argument("--seed", type=int, default=42, help="Random seed for split")
    parser.add_argument("--train-ratio", type=float, default=0.70, help="Train split ratio")
    parser.add_argument("--val-ratio", type=float, default=0.10, help="Val split ratio")
    parser.add_argument(
        "--materialize-mode",
        choices=["hardlink", "copy"],
        default="hardlink",
        help="How to place images into YOLO split folders",
    )
    parser.add_argument(
        "--include-person-sitting",
        action="store_true",
        help="Treat KITTI Person_sitting as pedestrian class",
    )
    parser.add_argument(
        "--vehicle-types",
        default="Car,Van,Truck,Tram",
        help="Comma-separated KITTI classes mapped to vehicle",
    )
    return parser.parse_args()


def ensure_dirs(out_dir: Path) -> None:
    for split in ("train", "val", "test"):
        (out_dir / "images" / split).mkdir(parents=True, exist_ok=True)
        (out_dir / "labels" / split).mkdir(parents=True, exist_ok=True)


def clean_dirs(out_dir: Path) -> None:
    for rel in ("images", "labels"):
        p = out_dir / rel
        if p.exists():
            shutil.rmtree(p)


def link_or_copy(src: Path, dst: Path, mode: str) -> str:
    if dst.exists():
        return "exists"
    dst.parent.mkdir(parents=True, exist_ok=True)
    if mode == "hardlink":
        try:
            os.link(src, dst)
            return "linked"
        except OSError:
            shutil.copy2(src, dst)
            return "copied"
    shutil.copy2(src, dst)
    return "copied"


def kitti_line_to_yolo(
    fields: List[str],
    image_wh: Tuple[int, int],
    ped_types: set,
    veh_types: set,
) -> Tuple[int, float, float, float, float] | None:
    cls = fields[0]
    if cls in ped_types:
        yolo_cls = 0
    elif cls in veh_types:
        yolo_cls = 1
    else:
        return None

    # KITTI bbox: left, top, right, bottom in pixel coords
    x1, y1, x2, y2 = map(float, fields[4:8])
    w = max(0.0, x2 - x1)
    h = max(0.0, y2 - y1)
    if w <= 1e-6 or h <= 1e-6:
        return None

    img_w, img_h = image_wh
    cx = (x1 + x2) / 2.0 / img_w
    cy = (y1 + y2) / 2.0 / img_h
    nw = w / img_w
    nh = h / img_h

    # Clip to YOLO legal range
    cx = min(max(cx, 0.0), 1.0)
    cy = min(max(cy, 0.0), 1.0)
    nw = min(max(nw, 0.0), 1.0)
    nh = min(max(nh, 0.0), 1.0)
    return yolo_cls, cx, cy, nw, nh


def split_ids(ids: List[str], train_ratio: float, val_ratio: float, seed: int) -> Dict[str, List[str]]:
    assert 0.0 < train_ratio < 1.0
    assert 0.0 <= val_ratio < 1.0
    assert train_ratio + val_ratio < 1.0
    rng = random.Random(seed)
    ids = sorted(ids)
    rng.shuffle(ids)
    n = len(ids)
    n_train = int(round(n * train_ratio))
    n_val = int(round(n * val_ratio))
    if n_train + n_val >= n:
        # Keep at least one sample in test split.
        overflow = n_train + n_val - (n - 1)
        if overflow > 0:
            if n_val >= overflow:
                n_val -= overflow
            else:
                n_train = max(1, n_train - (overflow - n_val))
                n_val = 0
    n_test = n - n_train - n_val
    return {
        "train": ids[:n_train],
        "val": ids[n_train : n_train + n_val],
        "test": ids[n_train + n_val : n_train + n_val + n_test],
    }


def main() -> None:
    args = parse_args()
    kitti_root = Path(args.kitti_root).resolve()
    out_dir = Path(args.out_dir).resolve()

    image_dir = kitti_root / "data_object_image_2" / "training" / "image_2"
    label_dir = kitti_root / "data_object_label_2" / "training" / "label_2"

    if not image_dir.exists() or not label_dir.exists():
        raise FileNotFoundError(
            "Could not find KITTI training paths:\n"
            f"  images: {image_dir}\n"
            f"  labels: {label_dir}"
        )

    image_ids = {p.stem for p in image_dir.glob("*.png")}
    label_ids = {p.stem for p in label_dir.glob("*.txt")}
    ids = sorted(image_ids & label_ids)
    if not ids:
        raise RuntimeError("No matched image/label pairs found.")

    if args.clean:
        clean_dirs(out_dir)
    ensure_dirs(out_dir)
    split = split_ids(ids, args.train_ratio, args.val_ratio, args.seed)

    ped_types = {"Pedestrian"}
    if args.include_person_sitting:
        ped_types.add("Person_sitting")
    veh_types = {x.strip() for x in args.vehicle_types.split(",") if x.strip()}

    split_manifest = []
    global_raw_counter = Counter()
    global_yolo_counter = Counter()
    materialized_counter = Counter()

    for split_name, subset_ids in split.items():
        for sid in subset_ids:
            src_img = image_dir / f"{sid}.png"
            src_lab = label_dir / f"{sid}.txt"
            dst_img = out_dir / "images" / split_name / f"{sid}.png"
            dst_lab = out_dir / "labels" / split_name / f"{sid}.txt"

            materialized_counter[link_or_copy(src_img, dst_img, args.materialize_mode)] += 1

            with Image.open(src_img) as im:
                image_wh = im.size  # (w, h)

            yolo_lines = []
            raw_lines = src_lab.read_text(encoding="utf-8", errors="ignore").splitlines()
            for line in raw_lines:
                parts = line.strip().split()
                if len(parts) < 8:
                    continue
                global_raw_counter[parts[0]] += 1
                yolo_box = kitti_line_to_yolo(parts, image_wh, ped_types, veh_types)
                if yolo_box is None:
                    continue
                cls_id, cx, cy, nw, nh = yolo_box
                yolo_lines.append(f"{cls_id} {cx:.6f} {cy:.6f} {nw:.6f} {nh:.6f}")
                global_yolo_counter[cls_id] += 1

            dst_lab.write_text("\n".join(yolo_lines), encoding="utf-8")
            split_manifest.append({"id": sid, "split": split_name, "n_labels": len(yolo_lines)})

    # Write data.yaml for Ultralytics
    yaml_text = (
        f"path: {out_dir.as_posix()}\n"
        "train: images/train\n"
        "val: images/val\n"
        "test: images/test\n"
        "names:\n"
        "  0: pedestrian\n"
        "  1: vehicle\n"
    )
    (out_dir / "data.yaml").write_text(yaml_text, encoding="utf-8")

    # Save summary artifacts
    (out_dir / "split_manifest.json").write_text(
        json.dumps(split_manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    summary = {
        "kitti_root": str(kitti_root),
        "out_dir": str(out_dir),
        "total_pairs": len(ids),
        "split_counts": {k: len(v) for k, v in split.items()},
        "materialize_counts": dict(materialized_counter),
        "raw_class_counts": dict(global_raw_counter),
        "yolo_class_counts": {
            "pedestrian(0)": int(global_yolo_counter[0]),
            "vehicle(1)": int(global_yolo_counter[1]),
        },
        "ped_types": sorted(ped_types),
        "vehicle_types": sorted(veh_types),
    }
    (out_dir / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    print("Done. YOLO dataset prepared:")
    print("  data.yaml:", out_dir / "data.yaml")
    print("  summary  :", out_dir / "summary.json")
    print("  split    :", summary["split_counts"])
    print("  yolo cls :", summary["yolo_class_counts"])


if __name__ == "__main__":
    main()
