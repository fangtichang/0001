#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Simple one-image detection script for your trained YOLO model.

Examples:
  python experiment/detect_one_image.py --source D:\\test.jpg
  python experiment/detect_one_image.py --source D:\\test.jpg --conf 0.35
  python experiment/detect_one_image.py --source D:\\imgs --model C:\\path\\best.pt
"""
from __future__ import annotations

import argparse
from pathlib import Path
from typing import Optional


def find_latest_best_model(project_root: Path) -> Optional[Path]:
    candidates = []
    search_roots = [
        project_root / "runs" / "detect" / "runs" / "real_train",
        project_root / "runs" / "real_train",
    ]
    for root in search_roots:
        if not root.exists():
            continue
        for p in root.glob("*/weights/best.pt"):
            if p.exists():
                candidates.append(p)
    if not candidates:
        return None
    candidates.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Run detection on one image/folder with trained YOLO model.")
    parser.add_argument("--source", default="", help="Image path (or folder path).")
    parser.add_argument("--model", default="", help="Model path (.pt). If empty, auto-find latest best.pt.")
    parser.add_argument("--imgsz", type=int, default=640, help="Inference image size.")
    parser.add_argument("--conf", type=float, default=0.25, help="Confidence threshold.")
    parser.add_argument("--iou", type=float, default=0.7, help="NMS IoU threshold.")
    parser.add_argument("--device", default="0", help="Device, e.g. 0 or cpu.")
    parser.add_argument("--project", default="runs/detect", help="Output project directory.")
    parser.add_argument("--name", default="predict_custom", help="Output run name.")
    parser.add_argument("--save-txt", action="store_true", help="Save YOLO txt results.")
    parser.add_argument("--save-conf", action="store_true", help="Save confidence in txt results.")
    parser.add_argument("--show", action="store_true", help="Show preview window.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    project_root = Path(__file__).resolve().parents[1]

    source = args.source.strip()
    if not source:
        source = input("Please input image path (or folder path): ").strip()
    if not source:
        raise ValueError("No source provided.")

    model_path = args.model.strip()
    if model_path:
        model_file = Path(model_path).resolve()
        if not model_file.exists():
            raise FileNotFoundError(f"Model not found: {model_file}")
    else:
        auto_model = find_latest_best_model(project_root)
        if auto_model is None:
            raise FileNotFoundError(
                "Could not auto-find best.pt. Please pass --model explicitly."
            )
        model_file = auto_model

    try:
        from ultralytics import YOLO
    except Exception as e:
        raise RuntimeError("Ultralytics is not installed. Run: pip install ultralytics") from e

    print(f"Using model: {model_file}")
    print(f"Using source: {source}")

    model = YOLO(str(model_file))
    results = model.predict(
        source=source,
        imgsz=args.imgsz,
        conf=args.conf,
        iou=args.iou,
        device=args.device,
        save=True,
        save_txt=args.save_txt,
        save_conf=args.save_conf,
        show=args.show,
        project=str((project_root / args.project).resolve()),
        name=args.name,
    )

    total_boxes = 0
    for r in results:
        if r.boxes is not None:
            total_boxes += len(r.boxes)

    save_dir = getattr(results[0], "save_dir", None) if results else None
    print("Done.")
    print(f"Detections: {total_boxes}")
    if save_dir is not None:
        print(f"Saved to: {save_dir}")


if __name__ == "__main__":
    main()

