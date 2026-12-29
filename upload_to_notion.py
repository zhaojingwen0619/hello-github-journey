# 导入 json 模块，用来把中文以真实 UTF-8 发送（比默认转义体积直接减小一半！）
import json
# 导入 os 模块，用来从 .env 保险箱读取 Notion 密钥
import os
# 导入 re 正则表达式模块，用来识别“1-1”、“2-4”这样的【组号-序号】
import re
# 导入 shutil 模块，用来在全部上传成功后把文件移入 archived 已归档夹
import shutil
# 导入 time 模块，用来断网自动重试及长文分批发送防限流
import time
# 导入 datetime，用来自动生成今天的打卡日期
from datetime import datetime
# 导入 Path，用来管理本地文件夹与文件路径
from pathlib import Path

# 导入 requests 库，用来调用 Notion 官方接口
import requests
# 导入 load_dotenv，自动加载本地 .env 里的 NOTION_TOKEN
from dotenv import load_dotenv
# 导入苹果 macOS 原厂离线视觉识字引擎 ocrmac
from ocrmac import ocrmac

# 1. 加载本地 .env 里的 NOTION_TOKEN
load_dotenv()
NOTION_TOKEN = os.getenv("NOTION_TOKEN", "").strip().strip('"').strip("'")
NOTION_VERSION = "2022-06-28"

# 2. 三个日常收集箱对应的 Notion 数据库 ID 与字段标签配置
STUDY_GROUPS = {
    "india_book": {
        "label": "📖 印度共读笔记",
        "database_id": "44016a62-4bdb-817e-bec9-d2e6025ba346",
        "title_prop": "章节或主题",
        "date_prop": "学习日期",
        "img_tag": "讲义图片",
        "audio_tag": "语音转写",
        "text_tag": "老师文字",
        "summary_prop": "重点摘要",
        "audio_loc_prop": None,
    },
    "tibetan": {
        "label": "🏔️ 藏语学习笔记",
        "database_id": "44016a62-4bdb-8151-b3c8-ceddc1c8f48e",
        "title_prop": "课时或主题",
        "date_prop": "学习日期",
        "img_tag": "拼读板书图",
        "audio_tag": "藏语原声",
        "text_tag": "语法文字",
        "summary_prop": None,
        "audio_loc_prop": "语音原声位置",
    },
    "daily_gems": {
        "label": "💎 每日灵感与资源百宝箱",
        "database_id": "44416a62-4bdb-812e-8e4b-f05a7da89a68",
        "title_prop": "灵感或资源主题",
        "date_prop": "收藏日期",
        "img_tag": "好图收藏",
        "audio_tag": "语音灵感",
        "text_tag": "微信金句",
        "summary_prop": "内容摘要",
        "audio_loc_prop": None,
    },
}

IMAGE_MIMES = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
    ".gif": "image/gif",
}

AUDIO_MIMES = {
    ".m4a": "audio/mp4",
    ".mp4": "audio/mp4",
    ".mp3": "audio/mpeg",
    ".wav": "audio/wav",
    ".aac": "audio/aac",
    ".ogg": "audio/ogg",
    ".flac": "audio/x-flac",
}

TEXT_EXTS = {".txt", ".md"}


def request_with_retry(method: str, url: str, max_attempts: int = 3, **kwargs) -> requests.Response:
    """带 3 次自动重连保护与限流自动等待的网络请求函数"""
    last_err = None
    for attempt in range(1, max_attempts + 1):
        try:
            resp = requests.request(method, url, **kwargs)
            # 如果写长文太快触发 Notion 429 限速或临时 502/503，自动等 2 秒再试
            if resp.status_code in (429, 502, 503, 504) and attempt < max_attempts:
                print(f"   ⏳ Notion 服务器繁忙 ({resp.status_code})，2 秒后继续...")
                time.sleep(2)
                continue
            return resp
        except requests.exceptions.RequestException as err:
            last_err = err
            if attempt < max_attempts:
                print(f"   ⚠️ 网络轻微抖动，2 秒后自动进行第 {attempt + 1}/{max_attempts} 次重连...")
                time.sleep(2)
    raise RuntimeError(f"连续 {max_attempts} 次连接 Notion 失败，请检查网络节点后重试：{last_err}")


def post_notion_json(method: str, url: str, payload: dict) -> requests.Response:
    """使用真实 UTF-8 编码发送 JSON，中文体积直接减半，彻底告别 413 包裹超重报错"""
    headers = {
        "Authorization": f"Bearer {NOTION_TOKEN}",
        "Notion-Version": NOTION_VERSION,
        "Content-Type": "application/json; charset=utf-8",
    }
    raw_bytes = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    return request_with_retry(method, url, headers=headers, data=raw_bytes, timeout=45)


def run_apple_ocr(img_path: Path) -> str:
    """调用 Mac 原厂 Vision 引擎离线提取图片中的文字"""
    results = ocrmac.OCR(
        str(img_path),
        recognition_level="accurate",
        language_preference=["zh-Hans", "en-US"],
    ).recognize()
    results_sorted = sorted(results, key=lambda item: (-round(item[2][1], 2), item[2][0]))
    lines = [item[0].strip() for item in results_sorted if item[0].strip()]
    return "\n".join(lines)


def read_text_file(txt_path: Path) -> str:
    """读取本地 .txt / .md 群聊记录文件（自动兼容 UTF-8 与 GB18030 中文编码）"""
    for enc in ("utf-8", "utf-8-sig", "gb18030"):
        try:
            return txt_path.read_text(encoding=enc).strip()
        except UnicodeDecodeError:
            continue
    return txt_path.read_text(encoding="utf-8", errors="replace").strip()


def split_text_to_paragraphs(raw_text: str, max_chars: int = 1200) -> list:
    """按换行符把超长群聊讨论切分成清爽的 Notion 段落块（每段最多 1200 字，轻巧不超重）"""
    blocks = []
    current_lines = []
    current_len = 0

    for line in raw_text.splitlines():
        while len(line) > max_chars:
            part, line = line[:max_chars], line[max_chars:]
            if current_lines:
                blocks.append("\n".join(current_lines))
                current_lines, current_len = [], 0
            blocks.append(part)

        if current_len + len(line) + 1 > max_chars and current_lines:
            blocks.append("\n".join(current_lines))
            current_lines = [line]
            current_len = len(line)
        else:
            current_lines.append(line)
            current_len += len(line) + 1

    if current_lines:
        blocks.append("\n".join(current_lines))

    return [
        {
            "object": "block",
            "type": "paragraph",
            "paragraph": {
                "rich_text": [{"type": "text", "text": {"content": chunk}}]
            },
        }
        for chunk in blocks
        if chunk.strip()
    ]


def upload_file_to_notion(file_path: Path, mime_type: str) -> str:
    """把本地图片或录音永久直传到 Notion 官方存储（自带断网自动重连保护）"""
    size_mb = file_path.stat().st_size / (1024 * 1024)
    if size_mb > 20:
        raise RuntimeError(f"文件 {file_path.name} ({size_mb:.1f}MB) 超过 Notion 单文件 20MB 上限，请分段后再传。")

    create_resp = post_notion_json(
        "POST",
        "https://api.notion.com/v1/file_uploads",
        {"mode": "single_part", "filename": file_path.name, "content_type": mime_type},
    )
    if create_resp.status_code != 200:
        raise RuntimeError(f"申请上传凭证失败 [{create_resp.status_code}]: {create_resp.text}")

    file_upload_id = create_resp.json()["id"]

    upload_headers = {
        "Authorization": f"Bearer {NOTION_TOKEN}",
        "Notion-Version": NOTION_VERSION,
    }
    last_err = None
    for attempt in range(1, 4):
        try:
            with open(file_path, "rb") as f:
                send_resp = requests.post(
                    f"https://api.notion.com/v1/file_uploads/{file_upload_id}/send",
                    headers=upload_headers,
                    files={"file": (file_path.name, f, mime_type)},
                    timeout=180,
                )
            if send_resp.status_code != 200:
                raise RuntimeError(f"上传文件内容失败 [{send_resp.status_code}]: {send_resp.text}")
            return file_upload_id
        except requests.exceptions.RequestException as err:
            last_err = err
            if attempt < 3:
                print(f"   ⚠️ 上传文件时网络抖动，2 秒后自动第 {attempt + 1}/3 次重传...")
                time.sleep(2)

    raise RuntimeError(f"文件 {file_path.name} 连续 3 次上传失败：{last_err}")


def parse_image_group(img_path: Path):
    """识别 1-1.jpg、2-4.jpg 这样的【组号-序号】命名"""
    match = re.match(r"^(\d+)-(\d+)(?:[-_\s].*)?$", img_path.stem.strip())
    if match:
        return int(match.group(1)), int(match.group(2))
    return None, None


def parse_audio_group(audio_path: Path):
    """识别 1.m4a、1-录音.m4a、第1组.m4a 这样的单组专属录音；总录音返回 None"""
    stem = audio_path.stem.strip()
    match_num = re.match(r"^(\d+)(?:[-_\s].*)?$", stem)
    if match_num:
        return int(match_num.group(1))
    match_cn = re.match(r"^第(\d+)组.*$", stem)
    if match_cn:
        return int(match_cn.group(1))
    return None


def make_audio_blocks(title_text: str, file_upload_id: str) -> list:
    """生成音频标题 + Notion 原生可拖进度条播放器"""
    return [
        {
            "object": "block",
            "type": "paragraph",
            "paragraph": {
                "rich_text": [
                    {"type": "text", "text": {"content": f"🔊 {title_text}"}, "annotations": {"bold": True}}
                ]
            },
        },
        {
            "object": "block",
            "type": "audio",
            "audio": {"type": "file_upload", "file_upload": {"id": file_upload_id}},
        },
    ]


def make_image_blocks(label_text: str, file_upload_id: str, ocr_text: str) -> list:
    """生成图片标题 + 永久高清原图 + 可折叠的 OCR 文字抽屉"""
    clean_text = ocr_text if ocr_text else "（图片以排版/图形为主，高清原图已永久保存）"
    toggle_children = split_text_to_paragraphs(clean_text, max_chars=1200)
    return [
        {
            "object": "block",
            "type": "paragraph",
            "paragraph": {
                "rich_text": [
                    {"type": "text", "text": {"content": f"🖼️ {label_text}"}, "annotations": {"bold": True}}
                ]
            },
        },
        {
            "object": "block",
            "type": "image",
            "image": {"type": "file_upload", "file_upload": {"id": file_upload_id}},
        },
        {
            "object": "block",
            "type": "toggle",
            "toggle": {
                "rich_text": [
                    {"type": "text", "text": {"content": f"🔍 点击展开 {label_text} 识别文字（支持全文搜索）"}}
                ],
                "children": toggle_children,
            },
        },
    ]


def save_page_to_notion(database_id: str, properties: dict, children: list):
    """创建 Notion 页面，并按每车 20 段轻装分批写入（单包仅 ~70KB，远低于 500KB 限制，几十万字也能稳传！）"""
    batch_size = 20
    resp = post_notion_json(
        "POST",
        "https://api.notion.com/v1/pages",
        {
            "parent": {"database_id": database_id},
            "properties": properties,
            "children": children[:batch_size],
        },
    )
    if resp.status_code != 200:
        raise RuntimeError(f"创建 Notion 页面失败 [{resp.status_code}]: {resp.text}")

    page_id = resp.json()["id"]
    total_blocks = len(children)

    if total_blocks > batch_size:
        print(f"   📄 长篇内容共拆分为 {total_blocks} 段，已写入前 {batch_size} 段，正在分批续传...")

    for idx in range(batch_size, total_blocks, batch_size):
        time.sleep(0.35)  # 温柔限速，避免触发 Notion 每秒请求上限
        end_idx = min(idx + batch_size, total_blocks)
        append_resp = post_notion_json(
            "PATCH",
            f"https://api.notion.com/v1/blocks/{page_id}/children",
            {"children": children[idx:end_idx]},
        )
        if append_resp.status_code != 200:
            raise RuntimeError(f"追加页面内容失败 [{append_resp.status_code}]: {append_resp.text}")
        print(f"   📄 分批写入进度：{end_idx}/{total_blocks} 段...")


def process_folder(cfg: dict, inbox: Path, archive_box: Path) -> int:
    """把一个收件箱里的文字(.txt)、录音(.m4a/.mp3)和全部图片自动合并排成一张今日学习卡片"""
    all_files = [p for p in inbox.iterdir() if p.is_file() and not p.name.startswith(".")]
    texts = sorted([p for p in all_files if p.suffix.lower() in TEXT_EXTS], key=lambda p: p.name)
    audios = sorted([p for p in all_files if p.suffix.lower() in AUDIO_MIMES], key=lambda p: p.name)
    images = [p for p in all_files if p.suffix.lower() in IMAGE_MIMES]

    if not texts and not audios and not images:
        return 0

    grouped_images = {}
    unnumbered_images = []
    for img in images:
        g_num, item_num = parse_image_group(img)
        if g_num is not None:
            grouped_images.setdefault(g_num, []).append((item_num, img))
        else:
            unnumbered_images.append(img)

    for g_num in grouped_images:
        grouped_images[g_num].sort(key=lambda pair: (pair[0], pair[1].name))
    unnumbered_images.sort(key=lambda p: p.name)

    total_steps = len(texts) + len(audios) + len(images)
    step_now = 0
    children = []
    summary_pieces = []

    # 1) 读取所有 .txt / .md 老师与群友聊天文字，放在页面上半部分
    for txt_path in texts:
        step_now += 1
        print(f"⏳ [{step_now}/{total_steps}] 正在读取群聊文字记录: {txt_path.name} ...")
        content = read_text_file(txt_path)
        if content:
            summary_pieces.append(content)
            children.append(
                {
                    "object": "block",
                    "type": "heading_2",
                    "heading_2": {
                        "rich_text": [{"type": "text", "text": {"content": f"💬 共读讨论与讲义文字：{txt_path.stem}"}}]
                    },
                }
            )
            children.extend(split_text_to_paragraphs(content, max_chars=1200))

    # 2) 上传录音文件
    top_audios = []
    group_audios = {}
    for audio_path in audios:
        step_now += 1
        size_mb = audio_path.stat().st_size / (1024 * 1024)
        print(f"⏳ [{step_now}/{total_steps}] 正在上传原声录音: {audio_path.name} ({size_mb:.1f} MB) ...")
        a_id = upload_file_to_notion(audio_path, AUDIO_MIMES[audio_path.suffix.lower()])
        g_num = parse_audio_group(audio_path)
        if g_num is not None:
            group_audios.setdefault(g_num, []).append((audio_path.name, a_id))
        else:
            top_audios.append((audio_path.name, a_id))

    if top_audios:
        if children:
            children.append({"object": "block", "type": "divider", "divider": {}})
        children.append(
            {
                "object": "block",
                "type": "heading_2",
                "heading_2": {
                    "rich_text": [{"type": "text", "text": {"content": "🎧 本课老师原声录音"}}]
                },
            }
        )
        for a_name, a_id in top_audios:
            children.extend(make_audio_blocks(f"原声录音：{a_name}", a_id))

    # 3) 按组号排列带 1-1、2-2 编号的图片与单组录音
    all_group_nums = sorted(set(grouped_images.keys()) | set(group_audios.keys()))
    for g_num in all_group_nums:
        if children:
            children.append({"object": "block", "type": "divider", "divider": {}})
        children.append(
            {
                "object": "block",
                "type": "heading_2",
                "heading_2": {
                    "rich_text": [{"type": "text", "text": {"content": f"📌 第 {g_num} 组"}}]
                },
            }
        )
        for a_name, a_id in group_audios.get(g_num, []):
            children.extend(make_audio_blocks(f"第 {g_num} 组专属录音：{a_name}", a_id))

        for item_num, img_path in grouped_images.get(g_num, []):
            step_now += 1
            print(f"⏳ [{step_now}/{total_steps}] 正在识字并上传图片: {img_path.name} ...")
            ocr_text = run_apple_ocr(img_path)
            if ocr_text:
                summary_pieces.append(ocr_text)
            img_id = upload_file_to_notion(img_path, IMAGE_MIMES[img_path.suffix.lower()])
            children.extend(make_image_blocks(f"编号 {g_num}-{item_num}（{img_path.name}）", img_id, ocr_text))

    # 4) 排列普通讲义/书页图片
    if unnumbered_images:
        if children:
            children.append({"object": "block", "type": "divider", "divider": {}})
        children.append(
            {
                "object": "block",
                "type": "heading_2",
                "heading_2": {
                    "rich_text": [{"type": "text", "text": {"content": f"🖼️ 共读讲义与书页图片（共 {len(unnumbered_images)} 张）"}}]
                },
            }
        )
        for idx, img_path in enumerate(unnumbered_images, start=1):
            step_now += 1
            print(f"⏳ [{step_now}/{total_steps}] 正在识字并上传图片 ({idx}/{len(unnumbered_images)}): {img_path.name} ...")
            ocr_text = run_apple_ocr(img_path)
            if ocr_text:
                summary_pieces.append(ocr_text)
            img_id = upload_file_to_notion(img_path, IMAGE_MIMES[img_path.suffix.lower()])
            children.extend(make_image_blocks(f"图 {idx}：{img_path.stem}", img_id, ocr_text))

    # 5) 智能生成笔记标题
    today_str = datetime.now().strftime("%Y-%m-%d")
    desc_parts = []
    if all_group_nums:
        desc_parts.append(f"第{'、'.join(str(g) for g in all_group_nums)}组")
    elif images:
        desc_parts.append(f"共{len(images)}张图")
    if texts:
        desc_parts.append("含讨论文字")
    suffix_desc = f"（{' · '.join(desc_parts)}）" if desc_parts else ""

    if texts:
        main_title = f"{today_str}｜{texts[0].stem}{suffix_desc}"
    elif top_audios:
        main_title = f"{today_str}｜{Path(top_audios[0][0]).stem}{suffix_desc}"
    elif len(images) == 1 and not all_group_nums:
        main_title = f"{today_str}｜{images[0].stem}"
    else:
        main_title = f"{today_str}｜学习归档{suffix_desc}"

    tags = []
    if texts:
        tags.append({"name": cfg["text_tag"]})
    if images:
        tags.append({"name": cfg["img_tag"]})
    if audios:
        tags.append({"name": cfg["audio_tag"]})

    properties = {
        cfg["title_prop"]: {"title": [{"text": {"content": main_title}}]},
        cfg["date_prop"]: {"date": {"start": today_str}},
        "资料类型": {"multi_select": tags},
    }

    if cfg["audio_loc_prop"] and audios:
        audio_names = "、".join(a.name for a in audios)
        properties[cfg["audio_loc_prop"]] = {
            "rich_text": [{"text": {"content": f"已直传本页 Notion 播放器：{audio_names}"}}]
        }

    if cfg["summary_prop"] and summary_pieces:
        preview = " ".join(summary_pieces).replace("\n", " ")[:100]
        properties[cfg["summary_prop"]] = {
            "rich_text": [{"text": {"content": preview}}]
        }

    print(f"✍️ 正在写入 Notion [{cfg['label']}]：{main_title} ...")
    save_page_to_notion(cfg["database_id"], properties, children)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for f_path in texts + audios + images:
        shutil.move(str(f_path), str(archive_box / f"{stamp}_{f_path.name}"))

    print(f"✅ 已永久归档《{main_title}》（文字 {len(texts)} 份 / 录音 {len(audios)} 段 / 图片 {len(images)} 张）")
    return total_steps


def main():
    if not NOTION_TOKEN:
        print("❌ 还没检测到 NOTION_TOKEN！请先在 .env 文件里加上 NOTION_TOKEN=你的密钥")
        return

    base_dir = Path("notion_uploads")
    archived_dir = base_dir / "archived"

    for folder_key in STUDY_GROUPS:
        (base_dir / folder_key).mkdir(parents=True, exist_ok=True)
        (archived_dir / folder_key).mkdir(parents=True, exist_ok=True)

    total_files = 0
    for folder_key, cfg in STUDY_GROUPS.items():
        total_files += process_folder(
            cfg,
            base_dir / folder_key,
            archived_dir / folder_key,
        )

    if total_files == 0:
        print("📂 收件箱目前是空的，支持同时放入【.txt文字 + .m4a/.mp3录音 + 图片】：")
        print(f"   1) 印度共读群 -> {(base_dir / 'india_book').resolve()}")
        print(f"   2) 藏语学习群 -> {(base_dir / 'tibetan').resolve()}")
        print(f"   3) 微信灵感百宝箱 -> {(base_dir / 'daily_gems').resolve()}")
    else:
        print("-" * 50)
        print(f"🎉 本次共成功永久归档 {total_files} 个学习素材到 Notion！")


if __name__ == "__main__":
    main()
