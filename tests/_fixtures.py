"""Temporary image fixtures and package verification for the standalone tests."""

import subprocess
import sys
from pathlib import Path

from PIL import Image, ImageDraw


def make_test_images(directory: Path, count: int) -> list[str]:
    colors = ("#527092", "#5f8269", "#9a674e", "#554c79")
    sizes = ((960, 540), (600, 900), (840, 630), (1080, 540))
    paths = []
    for index in range(count):
        width, height = sizes[index % len(sizes)]
        image = Image.new("RGB", (width, height), colors[index % len(colors)])
        draw = ImageDraw.Draw(image)
        sun_x = (index % 4 + 1) * width // 5
        draw.ellipse((sun_x, height // 8, sun_x + width // 7, height // 3), fill="#eac883")
        draw.polygon(
            [(0, height * 3 // 4), (width // 3, height // 3),
             (width * 2 // 3, height * 5 // 8), (width, height // 2), (width, height), (0, height)],
            fill="#253d47",
        )
        draw.rectangle((0, height * 7 // 8, width, height), fill=colors[(index + 1) % len(colors)])
        path = directory / f"scene_{index + 1:02d}.png"
        image.save(path)
        paths.append(str(path))
    return paths


def validate_schema(deck: Path) -> None:
    validator = Path(__file__).resolve().parents[1] / "scripts" / "office" / "validate.py"
    subprocess.run([sys.executable, "-X", "utf8", str(validator), str(deck)], check=True)
