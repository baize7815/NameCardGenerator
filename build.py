# -*- coding: utf-8 -*-
"""
一键打包发布脚本：
- 使用 PyInstaller 构建独立无黑框高分屏可执行文件 名片生成器.exe
- 自动排除全局 Python 环境中无关的大型科学计算/深度学习包，保持 exe 轻量快速
- 自动将主程序、使用说明、两套标准 PPT 模板（名片 + 带照片与长段落海报）及真 Excel 示例打包至 '发布版本' 目录
"""
import os
import shutil
import PyInstaller.__main__
from sample_assets import create_business_card_template, create_photo_poster_template, create_sample_excel

# 需要显式排除的无关大型第三方库（防止全局环境污染导致包体积暴涨）
EXCLUDE_MODULES = [
    "torch", "torchaudio", "torchvision", "scipy", "numpy", "pandas",
    "matplotlib", "PyQt5", "PySide6", "shiboken6", "playwright", "cv2",
    "spacy", "thinc", "transformers", "ctranslate2", "faster_whisper",
    "demucs", "sympy", "trimesh", "pytest", "IPython", "notebook",
]


def build_release():
    for folder in ("build", "dist", "发布版本"):
        if os.path.exists(folder):
            shutil.rmtree(folder)

    pyi_args = [
        "card_generator.py",
        "--name=名片生成器",
        "--windowed",
        "--onefile",
        "--clean",
        "--noconfirm",
    ]
    for mod in EXCLUDE_MODULES:
        pyi_args.append(f"--exclude-module={mod}")

    PyInstaller.__main__.run(pyi_args)

    release_dir = "发布版本"
    os.makedirs(release_dir, exist_ok=True)

    shutil.copy2("dist/名片生成器.exe", os.path.join(release_dir, "名片生成器.exe"))
    shutil.copy2("说明.txt", os.path.join(release_dir, "使用说明.txt"))

    # 生成整套开箱即用的标准示例模板与真实 Excel 数据到发布目录
    create_business_card_template(os.path.join(release_dir, "示例模板_商务名片.pptx"))
    create_photo_poster_template(os.path.join(release_dir, "示例模板_带照片与简介海报.pptx"))
    create_sample_excel(os.path.join(release_dir, "示例名单.xlsx"), avatar_rel_prefix="示例头像")

    print("打包完成！所有发布文件已输出至 '发布版本' 目录。")


if __name__ == "__main__":
    build_release()
