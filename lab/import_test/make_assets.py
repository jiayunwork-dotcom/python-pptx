"""Build small PNG and JPEG fixtures used by the import_isolated test suite."""

import sys

from PIL import Image


def main(out_dir: str) -> None:
    png = Image.new("RGBA", (16, 12), (255, 0, 0, 255))
    png.putpixel((0, 0), (0, 255, 0, 255))
    png.save(f"{out_dir}/red.png")

    jpg = Image.new("RGB", (24, 18), (0, 0, 255))
    jpg.save(f"{out_dir}/blue.jpg", "JPEG", quality=90)

    gif = Image.new("P", (8, 8), 0)
    gif.save(f"{out_dir}/tiny.gif")


if __name__ == "__main__":
    main(sys.argv[1])
