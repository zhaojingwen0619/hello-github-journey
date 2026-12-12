from pathlib import Path

messy_dir = Path("test_messy_files")
messy_dir.mkdir(exist_ok=True)

sample_files = [
    "IMG_9021.jpg", "DSC_0045.jpg", "现场边坡.png",
    "储量评估初稿.pdf", "踏勘记录.txt", "高程数据.csv", "测绘坐标.xlsx"
]

for name in sample_files:
    (messy_dir / name).touch()

print(f"测试文件夹已生成，共 {len(sample_files)} 个杂乱文件！")