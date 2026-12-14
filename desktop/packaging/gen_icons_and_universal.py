#!/usr/bin/env python3
"""
AirOffice Native Desktop Icon & Universal Mach-O Fat Binary Builder
1. --icons <svg_path> <out_dir>:
   Renders vector icon.svg into crisp multi-resolution PNGs, multi-frame Windows .ico (16..256),
   and Apple Retina macOS AppIcon.icns.
2. --lipo <arm64_macho> <amd64_macho> <universal_out>:
   Combines darwin/amd64 and darwin/arm64 Mach-O 64-bit binaries into an Apple 16KB-page-aligned
   Universal Fat Binary (0xCAFEBABE), preserving Go's ad-hoc LC_CODE_SIGNATURE on Apple Silicon.
"""
import os
import struct
import subprocess
import sys
from PIL import Image


def build_icons(svg_path: str, out_dir: str) -> None:
    os.makedirs(out_dir, exist_ok=True)
    sizes = [16, 32, 48, 64, 128, 256, 512, 1024]
    png_map = {}
    for sz in sizes:
        out_png = os.path.join(out_dir, f"icon_{sz}.png")
        subprocess.run(
            ["rsvg-convert", "-w", str(sz), "-h", str(sz), svg_path, "-o", out_png],
            check=True,
        )
        png_map[sz] = out_png

    # 1. Multi-resolution Windows .ico (16, 32, 48, 64, 128, 256)
    ico_path = os.path.join(out_dir, "AirOffice.ico")
    base_img = Image.open(png_map[256]).convert("RGBA")
    base_img.save(
        ico_path,
        format="ICO",
        sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )

    # 2. Apple Retina macOS .icns
    icns_path = os.path.join(out_dir, "AppIcon.icns")
    res = subprocess.run(
        [
            "png2icns",
            icns_path,
            png_map[16],
            png_map[32],
            png_map[48],
            png_map[128],
            png_map[256],
            png_map[512],
            png_map[1024],
        ],
        capture_output=True,
        text=True,
    )
    if res.returncode != 0:
        subprocess.run(
            [
                "png2icns",
                icns_path,
                png_map[16],
                png_map[32],
                png_map[48],
                png_map[128],
                png_map[256],
                png_map[512],
            ],
            check=True,
        )
    print(f"Generated {ico_path} ({os.path.getsize(ico_path)} B) and {icns_path} ({os.path.getsize(icns_path)} B)")


def build_universal_macho(arm64_path: str, amd64_path: str, out_path: str) -> None:
    with open(amd64_path, "rb") as f:
        amd64_data = f.read()
    with open(arm64_path, "rb") as f:
        arm64_data = f.read()

    MH_MAGIC_64 = 0xFEEDFACF
    m0, cpu0, sub0 = struct.unpack("<III", amd64_data[:12])
    m1, cpu1, sub1 = struct.unpack("<III", arm64_data[:12])
    if m0 != MH_MAGIC_64 or m1 != MH_MAGIC_64:
        raise RuntimeError(f"Expected 64-bit Mach-O slices, got magics {hex(m0)}, {hex(m1)}")

    ALIGN_BITS = 14
    PAGE_SIZE = 1 << ALIGN_BITS  # 16384 (0x4000), required by Apple Silicon kernel loader

    offset0 = PAGE_SIZE
    size0 = len(amd64_data)
    offset1 = ((offset0 + size0 + PAGE_SIZE - 1) // PAGE_SIZE) * PAGE_SIZE
    size1 = len(arm64_data)

    FAT_MAGIC = 0xCAFEBABE
    header = struct.pack(">II", FAT_MAGIC, 2)
    arch0 = struct.pack(">IIIII", cpu0, sub0, offset0, size0, ALIGN_BITS)
    arch1 = struct.pack(">IIIII", cpu1, sub1, offset1, size1, ALIGN_BITS)

    with open(out_path, "wb") as out:
        out.write(header)
        out.write(arch0)
        out.write(arch1)
        out.write(b"\x00" * (offset0 - out.tell()))
        out.write(amd64_data)
        out.write(b"\x00" * (offset1 - out.tell()))
        out.write(arm64_data)

    os.chmod(out_path, 0o755)
    print(
        f"Built Universal Mach-O binary {out_path} ({os.path.getsize(out_path)} B: x86_64={size0} B + arm64={size1} B)"
    )


def main() -> None:
    if len(sys.argv) >= 4 and sys.argv[1] == "--icons":
        build_icons(sys.argv[2], sys.argv[3])
    elif len(sys.argv) >= 5 and sys.argv[1] == "--lipo":
        build_universal_macho(sys.argv[2], sys.argv[3], sys.argv[4])
    else:
        raise SystemExit(
            "Usage:\n"
            "  gen_icons_and_universal.py --icons <icon.svg> <out_dir>\n"
            "  gen_icons_and_universal.py --lipo <arm64_bin> <amd64_bin> <universal_out>"
        )


if __name__ == "__main__":
    main()
