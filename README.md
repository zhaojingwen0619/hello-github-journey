# 🚀 hello-github-journey — 30 天 AI 时代企业主数字武器库（毕业作品）

> 从 0 开始的 30 天实战旅程：打通 GitHub 学生包全套云端与开发生态，为 **西安施德普遥感科技有限公司**（[steprs.me](https://steprs.me)）与 **陕西金罗盘生态科技有限公司**（[goldencompass.tech](https://goldencompass.tech)）以及个人双修知识库，打造一套开箱即用的 **十项全能桌面 AI 办公总控台**！

---

## 🌐 两座已上线运行的企业官网

- 🔵 **西安施德普遥感科技有限公司**：[https://steprs.me](https://steprs.me)（国家高新技术企业 · 16 组业务弹窗 · SEO + JSON-LD + 每日自动巡检）
- 🟢 **陕西金罗盘生态科技有限公司**：[https://goldencompass.tech](https://goldencompass.tech)（空天地遥感与生态修复 · 多层业务页 + Web3Forms 在线留资表单）

---

## 🏆 核心毕业作品：`workbench.py` 十项全能桌面 AI 总控台

双击 Mac 桌面 `启动全能工作台.command`（或在终端运行 `streamlit run workbench.py`）即可打开浏览器总控台：

| 模块 | 核心解决的实际痛点 | 对应引擎脚本 |
| :--- | :--- | :--- |
| **🏠 0. 老板主页与资产雷达** | 内置 BOSS 四步指挥模板 + 12 项数字资产与订阅实时防过期/防扣费倒计时 | `workbench.py` |
| **📲 1. 微信图文音归档 Notion** | 离线 OCR 识字 + 微信图片/`.m4a` 原声录音永久直传 Notion 云端防过期 | `upload_to_notion.py` |
| **📚 2. PDF 电子书入库 Obsidian** | 自动截首页书封 + Apple Vision 扫描分卷写入 Obsidian 视觉封面书架 | `ebook_to_obsidian.py` |
| **📄 3. 双公司 PDF 合并加水印** | 批量合并标书/报告，自动盖 3 排 35° 半透明企业防伪水印与统一页码 | `pdf_merge_watermark.py` |
| **🔍 4. 图片批量离线识字转 Excel** | 调用 macOS 原厂 Apple Vision 离线识别票据单据，自动提取日期金额出表 | `batch_ocr.py` |
| **📝 5. 双公司 Word 报价单生成器** | 一键切换施德普/金罗盘抬头，高精度算总价与财务规范人民币大写导出 `.docx` | `generate_quotation_docx.py` |
| **🗺️ 6. 双公司项目 GIS 卫星一张图** | 基于 `folium` 生成可切换高清卫星/地形底图、点击查经纬度的交互地图 `.html` | `build_project_map.py` |
| **📽️ 7. 双公司项目汇报 PPT 生成器** | 1 秒生成 5 页宽屏 16:9 商务汇报文稿（含 KPI 卡片与原生可编辑柱状图） | `generate_report_pptx.py` |
| **📱 8. 企业二维码名片与资产贴纸** | 离线永久静态高清官网码、手机一键存通讯录 vCard 码及批量资产贴纸 `.zip` | `generate_qr_cards.py` |
| **🖼️ 9. 外业照片瘦身与留痕水印** | 自动矫正竖拍方向、无损瘦身 80%+，右下角印上公司/地点/EXIF 拍摄时间牌 | `batch_photo_studio.py` |
| **🔎 10. 标书合同全能关键词雷达** | 一次穿透几十份 PDF/Word（含表格）/Excel/TXT 精准定位页码行号导出核对表 | `doc_keyword_radar.py` |

---

## ☁️ 云端与自动化基础设施矩阵

- **GitHub Actions 每日巡检哨兵**（`.github/workflows/site_monitor.yml`）：每天 09:00 自动巡检双官网在线状态
- **双公司云端协同记账看板**（`cloud_app.py`）：Streamlit + Plotly + MongoDB Atlas 云数据库 + Azure VM 部署验证
- **Sentry 线上报错黑匣子**（`sentry_test.py`）：7×24h 自动捕获异常行号与现场变量
- **安全规范**：所有 API 密钥、数据库密码均存放在本地 `.env`，并在 `.gitignore` 严格屏蔽 `.env` 与所有私人素材收件箱

---

## ⚡ 快速启动指南

```bash
# 1. 进入项目并激活虚拟环境
cd ~/Documents/Projects/hello-github-journey
source .venv/bin/activate

# 2. 启动十项全能桌面工作台
streamlit run workbench.py
```
