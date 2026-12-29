# 导入 os 与 re，用来处理文件路径和清理微信带过来的奇怪书名符号
import os
import re
# 导入 shutil，用来把扫描完成的 PDF 原书移入 archived 已归档文件夹留底
import shutil
# 导入 tempfile，用来存放单页临时高清渲染图（扫描完自动清理，不占硬盘）
import tempfile
# 导入 time，用来计算扫描耗时并预估剩余分钟数
import time
# 导入 datetime，用来生成入库日期
from datetime import datetime
# 导入 Path，用来跨文件夹读写 PDF 与 Obsidian 笔记
from pathlib import Path

# 导入苹果底层内存池管理 objc，确保连续扫描几百页电子书时内存不暴涨
import objc
# 导入苹果 macOS 原生 PDF 渲染与图像引擎（预览 App 同款底层，无需额外安装任何软件）
import Quartz
from CoreFoundation import CFURLCreateFromFileSystemRepresentation, kCFAllocatorDefault
# 导入苹果 macOS 原厂离线视觉识字引擎 ocrmac
from ocrmac import ocrmac
# 导入 pypdf，用来秒提“文字版 PDF”（如果是影印扫描版则自动切换苹果离线视觉 OCR）
from pypdf import PdfReader

# 1. 配置路径：待扫描电子书收件箱 & 你的 Obsidian 本地数字图书馆路径
INBOX_DIR = Path("ebook_inbox")
ARCHIVE_DIR = INBOX_DIR / "archived"
OBSIDIAN_VAULT = Path("/Users/step/Documents/Obsidian数字图书馆")
EBOOK_SHELF = OBSIDIAN_VAULT / "01_整本电子书馆"
VAULT_INDEX_FILE = OBSIDIAN_VAULT / "00_数字图书馆总目录.md"

# 每多少页拆分成一个清爽的 Obsidian 章节文件（20 页一卷，秒开不卡且支持断点续扫！）
PAGES_PER_VOLUME = 20


def clean_book_title(raw_stem: str) -> str:
    """清理微信文件名末尾常见的 (1)、空格及影响 Obsidian 双链的特殊符号"""
    name = re.sub(r"\s*\(\d+\)\s*$", "", raw_stem).strip()
    name = re.sub(r'[\\/:*?"<>|#^\[\]]+', "_", name)
    name = re.sub(r"\s+", "_", name)
    return name.strip("_") or "未命名电子书"


def make_cfurl(file_path: Path):
    """把本地路径转换成苹果底层 CoreFoundation 识别的 URL（完美兼容中文文件名）"""
    path_bytes = os.path.abspath(str(file_path)).encode("utf-8")
    return CFURLCreateFromFileSystemRepresentation(
        kCFAllocatorDefault, path_bytes, len(path_bytes), False
    )


def render_pdf_page_to_png(cg_pdf, page_number: int, out_png: Path, scale: float = 2.0):
    """使用 Mac 原生 Quartz 引擎把 PDF 第 page_number 页（从 1 开始）渲染成 2 倍高清 PNG 图片"""
    page = Quartz.CGPDFDocumentGetPage(cg_pdf, page_number)
    if page is None:
        raise RuntimeError(f"无法读取 PDF 第 {page_number} 页")

    box = Quartz.CGPDFPageGetBoxRect(page, Quartz.kCGPDFMediaBox)
    rotation = Quartz.CGPDFPageGetRotationAngle(page) % 360
    if rotation in (90, 270):
        orig_w, orig_h = box.size.height, box.size.width
    else:
        orig_w, orig_h = box.size.width, box.size.height

    width = max(1, int(orig_w * scale))
    height = max(1, int(orig_h * scale))

    color_space = Quartz.CGColorSpaceCreateDeviceRGB()
    ctx = Quartz.CGBitmapContextCreate(
        None,
        width,
        height,
        8,
        width * 4,
        color_space,
        Quartz.kCGImageAlphaPremultipliedLast,
    )
    if ctx is None:
        raise RuntimeError(f"无法为第 {page_number} 页创建高清画布")

    # 先铺一层纯白底色，防止透明底 PDF 影响识字清晰度
    Quartz.CGContextSetRGBFillColor(ctx, 1.0, 1.0, 1.0, 1.0)
    Quartz.CGContextFillRect(ctx, Quartz.CGRectMake(0, 0, width, height))

    # 先放大 2 倍画布以保证小字笔画锐利，再套用页面原始坐标与旋转变换
    Quartz.CGContextScaleCTM(ctx, scale, scale)
    transform = Quartz.CGPDFPageGetDrawingTransform(
        page,
        Quartz.kCGPDFMediaBox,
        Quartz.CGRectMake(0, 0, orig_w, orig_h),
        0,
        True,
    )
    Quartz.CGContextConcatCTM(ctx, transform)
    Quartz.CGContextDrawPDFPage(ctx, page)

    cg_image = Quartz.CGBitmapContextCreateImage(ctx)
    dest = Quartz.CGImageDestinationCreateWithURL(make_cfurl(out_png), "public.png", 1, None)
    Quartz.CGImageDestinationAddImage(dest, cg_image, None)
    if not Quartz.CGImageDestinationFinalize(dest):
        raise RuntimeError(f"第 {page_number} 页临时渲染图保存失败")


def ocr_image_file(img_path: Path) -> str:
    """调用苹果 Vision 离线引擎识别整页中英文排版文字"""
    results = ocrmac.OCR(
        str(img_path),
        recognition_level="accurate",
        language_preference=["zh-Hans", "en-US"],
    ).recognize()
    results_sorted = sorted(results, key=lambda item: (-round(item[2][1], 2), item[2][0]))
    lines = [item[0].strip() for item in results_sorted if item[0].strip()]
    return "\n".join(lines)


def convert_single_pdf(pdf_path: Path):
    """把一整本 PDF 电子书（文字版或影印扫描版）全自动转换为 Obsidian 分卷 Markdown 书库"""
    book_name = clean_book_title(pdf_path.stem)
    book_dir = EBOOK_SHELF / book_name
    book_dir.mkdir(parents=True, exist_ok=True)
    index_note_name = f"{book_name}_全书总目录"

    print("=" * 60)
    print(f"📖 开始处理电子书：《{book_name}》")
    print(f"📂 目标 Obsidian 书架：{book_dir}")

    # 尝试打开 pypdf（用于优先秒提内嵌文字）
    reader = None
    try:
        reader = PdfReader(str(pdf_path))
        if reader.is_encrypted:
            reader.decrypt("")
    except Exception as err:
        print(f"   ℹ️ pypdf 直接读取受限（{err}），将全程使用苹果原生视觉引擎扫描识字。")
        reader = None

    # 打开苹果原生 Quartz PDF 引擎获取总页数
    cg_pdf = Quartz.CGPDFDocumentCreateWithURL(make_cfurl(pdf_path))
    if cg_pdf is None:
        raise RuntimeError(f"无法打开 PDF 文件：{pdf_path.name}")

    total_pages = Quartz.CGPDFDocumentGetNumberOfPages(cg_pdf)
    if total_pages <= 0:
        raise RuntimeError(f"PDF 页数为 0：{pdf_path.name}")

    print(f"📄 全书共 {total_pages} 页，每 {PAGES_PER_VOLUME} 页自动保存一卷（支持实时在 Obsidian 阅读 & 断点续扫）！")

    # 自动截取 PDF 第 1 页保存为本书专属高清缩略封面，供 Obsidian 视觉书架展示！
    cover_filename = f"{book_name}_封面.png"
    cover_path = book_dir / cover_filename
    if not cover_path.exists():
        with objc.autorelease_pool():
            render_pdf_page_to_png(cg_pdf, 1, cover_path, scale=1.5)
        print(f"🖼️ 已自动提取原书封面图：{cover_filename}")

    # 先规划好所有分卷文件名，方便生成“上一卷 / 下一卷”双链导航
    volumes = []
    for vol_idx, start_p in enumerate(range(1, total_pages + 1, PAGES_PER_VOLUME), start=1):
        end_p = min(start_p + PAGES_PER_VOLUME - 1, total_pages)
        vol_stem = f"{book_name}_第{vol_idx:02d}卷_第{start_p:03d}-{end_p:03d}页"
        volumes.append((vol_idx, start_p, end_p, vol_stem))

    today_str = datetime.now().strftime("%Y-%m-%d")

    # 开扫前先把带封面和总页数的总目录上架，这样 2 秒钟内就能在 Obsidian 视觉书架上看到新书封面！
    vol_links_preview = "\n".join(
        f"- [[{v_stem}|第 {v_idx:02d} 卷（原书第 {s_p}–{e_p} 页）]]"
        for v_idx, s_p, e_p, v_stem in volumes
    )
    index_file_path = book_dir / f"{index_note_name}.md"
    if not index_file_path.exists():
        early_index_md = (
            f"---\n"
            f"title: {index_note_name}\n"
            f'book_title: "《{book_name}》"\n'
            f'cover: "[[{cover_filename}]]"\n'
            f'status: "📖 在读"\n'
            f"current_page: 0\n"
            f"total_pages: {total_pages}\n"
            f"date: {today_str}\n"
            f"tags:\n"
            f"  - 电子书总目录\n"
            f"  - {book_name}\n"
            f"---\n\n"
            f"# 📖 《{book_name}》全书总目录\n\n"
            f"返回视觉书架首页：[[00_数字图书馆总目录]]\n\n"
            f"![[{cover_filename}|180]]\n\n"
            f"> [!info] 正在后台扫描入库中...\n"
            f"> 原书共 **{total_pages} 页**，每扫完 20 页下方分卷即可直接点开阅读！\n\n"
            f"## 📑 分卷阅读目录\n\n"
            f"{vol_links_preview}\n"
        )
        index_file_path.write_text(early_index_md, encoding="utf-8")
    total_chars = 0
    ocr_pages_done = 0
    ocr_time_spent = 0.0

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_png = Path(tmp_dir) / "page_render.png"

        for i, (vol_idx, start_p, end_p, vol_stem) in enumerate(volumes):
            vol_file = book_dir / f"{vol_stem}.md"

            # 断点续扫：如果这一卷之前已经扫完保存过，直接跳过不重复耗时！
            if vol_file.exists() and vol_file.stat().st_size > 200:
                existing_len = len(vol_file.read_text(encoding="utf-8", errors="ignore"))
                total_chars += existing_len
                print(f"⏭️ 第 {vol_idx:02d} 卷（第 {start_p}-{end_p} 页）已存在，自动跳过续扫！")
                continue

            page_sections = []
            for p_num in range(start_p, end_p + 1):
                # 用苹果自动释放内存池包裹每一页，扫 1000 页内存也稳如泰山
                with objc.autorelease_pool():
                    page_text = ""
                    used_ocr = False

                    # 先尝试直接提取电子文字层（如果有 >= 30 个有效字就不用耗时扫描）
                    if reader is not None and (p_num - 1) < len(reader.pages):
                        try:
                            extracted = (reader.pages[p_num - 1].extract_text() or "").strip()
                            if len(re.sub(r"\s+", "", extracted)) >= 30:
                                page_text = extracted
                        except Exception:
                            page_text = ""

                    # 如果没有现成文字层（影印扫描版书页），自动渲染高清图并用苹果 Vision 离线识字
                    if not page_text:
                        used_ocr = True
                        t0 = time.time()
                        render_pdf_page_to_png(cg_pdf, p_num, tmp_png, scale=2.0)
                        page_text = ocr_image_file(tmp_png)
                        cost = time.time() - t0
                        ocr_pages_done += 1
                        ocr_time_spent += cost

                        avg_sec = ocr_time_spent / ocr_pages_done
                        remain_pages = total_pages - p_num
                        eta_min = (remain_pages * avg_sec) / 60.0
                        print(
                            f"   🔍 [第 {p_num}/{total_pages} 页 · 识字 {len(page_text)} 字 · 预计还剩 {eta_min:.1f} 分钟]"
                        )
                    elif p_num % 10 == 0 or p_num == end_p:
                        print(f"   ⚡ [第 {p_num}/{total_pages} 页] 文字版极速提取中...")

                    total_chars += len(page_text)
                    clean_body = page_text if page_text else "*（本页为封面/插图或留白页）*"
                    page_sections.append(f"### 📄 原书第 {p_num} 页\n\n{clean_body}")

            # 组装前后卷 Obsidian 双链导航条
            nav_parts = [f"📚 [[{index_note_name}|返回本书总目录]]"]
            if i > 0:
                prev_stem = volumes[i - 1][3]
                nav_parts.append(f"⬅️ [[{prev_stem}|上一卷]]")
            if i + 1 < len(volumes):
                next_stem = volumes[i + 1][3]
                nav_parts.append(f"➡️ [[{next_stem}|下一卷]]")
            nav_bar = " ｜ ".join(nav_parts)

            vol_md = (
                f"---\n"
                f"title: {vol_stem}\n"
                f"book: {book_name}\n"
                f"pages: {start_p}-{end_p}\n"
                f"date: {today_str}\n"
                f"tags:\n"
                f"  - 电子书\n"
                f"  - {book_name}\n"
                f"---\n\n"
                f"# 《{book_name}》第 {vol_idx:02d} 卷（第 {start_p}–{end_p} 页）\n\n"
                f"> [!info] 卷内导航\n"
                f"> {nav_bar}\n\n"
                + "\n\n---\n\n".join(page_sections)
                + f"\n\n---\n\n> 🎯 **读完本卷进度提醒**：读完本卷即达原书 **第 {end_p} 页**！点击 [[{index_note_name}|返回本书总目录]] 把顶部的 `current_page` 改为 `{end_p}`，首页书架百分比就会自动更新！\n\n{nav_bar}\n"
            )
            vol_file.write_text(vol_md, encoding="utf-8")
            print(f"✅ 已实时写入 Obsidian：{vol_file.name}（现在打开 Obsidian 就能读这一卷啦！）")

    # 生成全书总目录页（如果用户在扫描期间已经改过 current_page，贴心保留她的阅读页码）
    saved_current_page = 0
    if index_file_path.exists():
        m = re.search(r"^current_page:\s*(\d+)", index_file_path.read_text(encoding="utf-8", errors="ignore"), re.M)
        if m:
            saved_current_page = int(m.group(1))

    vol_links = "\n".join(
        f"- [[{v_stem}|第 {v_idx:02d} 卷（原书第 {s_p}–{e_p} 页）]]"
        for v_idx, s_p, e_p, v_stem in volumes
    )
    index_md = (
        f"---\n"
        f"title: {index_note_name}\n"
        f'book_title: "《{book_name}》"\n'
        f'cover: "[[{cover_filename}]]"\n'
        f'status: "📖 在读"\n'
        f"current_page: {saved_current_page}\n"
        f"total_pages: {total_pages}\n"
        f"date: {today_str}\n"
        f"tags:\n"
        f"  - 电子书总目录\n"
        f"  - {book_name}\n"
        f"---\n\n"
        f"# 📖 《{book_name}》全书总目录\n\n"
        f"返回视觉书架首页：[[00_数字图书馆总目录]]\n\n"
        f"![[{cover_filename}|180]]\n\n"
        f"> [!success] 馆藏信息与进度更新\n"
        f"> - **更新阅读百分比**：直接修改本页最顶部 `current_page`（已读到第几页），首页书架的绿色进度条就会自动算出百分比！\n"
        f"> - **原书总页数**：{total_pages} 页（共拆分为 {len(volumes)} 卷）\n"
        f"> - **累计提取字数**：约 {total_chars:,} 字\n"
        f"> - **入库日期**：{today_str}\n"
        f"> - **全文搜索技巧**：在 Obsidian 按 `Command + Shift + F` 输入任意关键词即可跨全书秒搜原句与页码！\n\n"
        f"## 📑 分卷阅读目录\n\n"
        f"{vol_links}\n"
    )
    index_file_path.write_text(index_md, encoding="utf-8")

    # 自动把新书挂到图书馆首页《00_数字图书馆总目录.md》书架上
    if VAULT_INDEX_FILE.exists():
        home_text = VAULT_INDEX_FILE.read_text(encoding="utf-8")
        book_entry = f"- 📖 [[{index_note_name}|《{book_name}》]]（共 {total_pages} 页 · {today_str} 入库）"
        if index_note_name not in home_text:
            if "## 📚 已入库电子书架" not in home_text:
                home_text += f"\n\n## 📚 已入库电子书架\n\n{book_entry}\n"
            else:
                home_text += f"{book_entry}\n"
            VAULT_INDEX_FILE.write_text(home_text, encoding="utf-8")

    # 把处理完的原 PDF 移入归档夹留底，避免下次重复扫描
    ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.move(str(pdf_path), str(ARCHIVE_DIR / f"{stamp}_{pdf_path.name}"))

    print("🎉" * 20)
    print(f"🏆 全书入库完成！《{book_name}》（共 {total_pages} 页，约 {total_chars:,} 字）已存入 Obsidian！")


def main():
    INBOX_DIR.mkdir(parents=True, exist_ok=True)
    ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)
    EBOOK_SHELF.mkdir(parents=True, exist_ok=True)

    pdfs = sorted(p for p in INBOX_DIR.iterdir() if p.is_file() and p.suffix.lower() == ".pdf")
    if not pdfs:
        print("📂 电子书收件箱目前是空的！请把微信里的 PDF 电子书另存或拖进下面这个文件夹：")
        print(f"   👉 {INBOX_DIR.resolve()}")
        print("💡 放进去后再点一次运行，就会全自动扫描/提取整本书并存入你的 Obsidian 数字图书馆！")
        return

    for pdf_path in pdfs:
        convert_single_pdf(pdf_path)


if __name__ == "__main__":
    main()
