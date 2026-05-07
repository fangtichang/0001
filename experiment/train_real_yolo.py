#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Train YOLO on the prepared real KITTI dataset.

Usage example:
  python experiment/train_real_yolo.py ^
    --data C:\\path\\to\\kitti_real_yolo\\data.yaml ^
    --epochs 100 --imgsz 640 --batch 16
"""
from __future__ import annotations

import argparse
from pathlib import Path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Train YOLO with real KITTI data")
    parser.add_argument(
        "--data",
        default=str(Path(__file__).resolve().parents[1] / "data" / "kitti_real_yolo" / "data.yaml"),
        help="Path to YOLO data.yaml",
    )
    parser.add_argument("--model", default="yolov8n.pt", help="Ultralytics model name/path")
    parser.add_argument("--epochs", type=int, default=100)
    parser.add_argument("--imgsz", type=int, default=640)
    parser.add_argument("--batch", type=int, default=16)
    parser.add_argument("--workers", type=int, default=0, help="Windows-safe default")
    parser.add_argument("--device", default="auto", help="auto | cpu | 0 | 0,1 ...")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--project", default="runs/real_train")
    parser.add_argument("--name", default="kitti_ped_vehicle")
    parser.add_argument("--fraction", type=float, default=1.0, help="Use fraction of dataset for quick debug")
    parser.add_argument("--cache", default=False, action="store_true", help="Enable dataset cache")
    parser.add_argument("--eval-test", action="store_true", help="After training, evaluate on test split")
    return parser.parse_args()


def resolve_device(device: str) -> str | int:
    if device != "auto":
        return device
    try:
        import torch

        return 0 if torch.cuda.is_available() else "cpu"
    except Exception:
        return "cpu"


def main() -> None:
    args = parse_args()
    data_path = Path(args.data).resolve()
    if not data_path.exists():
        raise FileNotFoundError(f"data.yaml not found: {data_path}")

    try:
        from ultralytics import YOLO
    except Exception as e:
        raise RuntimeError(
            "Ultralytics is not installed. Run:\n"
            "  pip install ultralytics pyyaml opencv-python pillow\n"
        ) from e

    device = resolve_device(args.device)
    print("Training config:")
    print(f"  data   : {data_path}")
    print(f"  model  : {args.model}")
    print(f"  epochs : {args.epochs}")
    print(f"  imgsz  : {args.imgsz}")
    print(f"  batch  : {args.batch}")
    print(f"  device : {device}")
    print(f"  fraction: {args.fraction}")

    model = YOLO(args.model)
    model.train(
        data=str(data_path),
        epochs=args.epochs,
        imgsz=args.imgsz,
        batch=args.batch,
        workers=args.workers,
        device=device,
        seed=args.seed,
        project=args.project,
        name=args.name,
        fraction=args.fraction,
        cache=args.cache,
        pretrained=True,
        verbose=True,
    )

    split = "test" if args.eval_test else "val"
    print(f"Running evaluation on split: {split}")
    model.val(data=str(data_path), split=split, device=device, workers=args.workers)

    print("Training + evaluation finished.")


if __name__ == "__main__":
    main()

