from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / "static" / "algerie_telecom.png"
TARGET = ROOT / "electron" / "build" / "icon.ico"


def build_icon():
    TARGET.parent.mkdir(parents=True, exist_ok=True)
    logo = Image.open(SOURCE).convert("RGBA")
    canvas = Image.new("RGB", (256, 256), "white")
    logo.thumbnail((236, 150), Image.Resampling.LANCZOS)
    position = ((256 - logo.width) // 2, (256 - logo.height) // 2)
    canvas.paste(logo, position, logo)
    canvas.save(
        TARGET,
        format="ICO",
        sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )
    print(f"Icon: {TARGET} ({TARGET.stat().st_size} bytes)")


if __name__ == "__main__":
    build_icon()
