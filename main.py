"""
公众号推文生成器 - 基于素材库的智能排版系统
核心思路：AI分析内容 → 从素材库选择组合 → 代码生成HTML
装饰模式：mixed（SVG用于标题/分割线/页脚等视觉重元素，emoji用于列表/高亮等轻量标记）
"""

import os
import sys
import re
import json
import zipfile
from pathlib import Path
from docx import Document
import requests

# ==================== 配置 ====================
# 获取脚本所在目录作为基础路径
BASE_DIR = Path(__file__).parent.resolve()
ASSETS_DIR = BASE_DIR / "素材库"
OUTPUT_DIR = BASE_DIR / "output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# API配置 - 从环境变量读取 DeepSeek API Key
DEEPSEEK_API_KEY = os.environ.get("DEEPSEEK_API_KEY", "")
DEEPSEEK_URL = "https://api.deepseek.com/v1/chat/completions"


# ==================== 素材库加载 ====================
class AssetLibrary:
    """素材库管理器 - 支持emoji和svg双装饰库"""
    
    def __init__(self, assets_dir=ASSETS_DIR):
        self.assets_dir = Path(assets_dir)
        self.color_schemes = self._load_json("配色方案.json", "color_schemes")
        self.emoji_decorations = self._load_json("emoji装饰.json", "decorations")
        self.svg_decorations = self._load_json("svg装饰.json", "svg_decorations")
        self.layouts = self._load_json("布局模板.json", "layouts")
        self.typography = self._load_json("字体排版.json", "typography")
    
    def _load_json(self, filename, key):
        filepath = self.assets_dir / filename
        if filepath.exists():
            with open(filepath, 'r', encoding='utf-8') as f:
                data = json.load(f)
                return data.get(key, [])
        return []
    
    def get_combination(self, content_type, has_subtitles=False):
        """
        根据内容类型返回推荐的素材组合（固定 mixed 装饰模式）
        
        Args:
            content_type: AI识别出的内容类型标签
            has_subtitles: 是否有小标题（影响布局选择）
        """
        # 配色、布局、排版始终从各自库中选择
        color = self._match_by_tags(self.color_schemes, content_type)
        
        # 如果有小标题，优先使用章节层级布局
        if has_subtitles:
            layout = next((l for l in self.layouts if l.get('id') == 'chapter_hierarchy'), 
                         self._match_by_tags(self.layouts, content_type))
        else:
            layout = self._match_by_tags(self.layouts, content_type)
        
        typography = self._match_by_tags(self.typography, content_type)
        
        # mixed 装饰模式：SVG用于视觉重元素，emoji用于轻量标记
        decoration = self._select_mixed_decoration(content_type)
        
        return {
            "color_scheme": color,
            "decoration": decoration,
            "decoration_type": "mixed",
            "layout": layout,
            "typography": typography,
            "has_subtitles": has_subtitles
        }
    
    def _select_mixed_decoration(self, content_type):
        """
        选择混合装饰元素组合
        
        SVG优先用于视觉重的元素（分割线、标题前缀、页脚），
        emoji用于轻量标记（列表、高亮、引用）
        """
        emoji_set = self._match_by_tags(self.emoji_decorations, content_type) or {}
        svg_set = self._match_by_tags(self.svg_decorations, content_type) or {}
        
        svg_fields = {"title_prefix", "section_divider", "footer_decoration"}
        emoji_fields = {"list_marker", "highlight_marker", "quote_marker"}
        
        mixed = {
            "id": "mixed_" + emoji_set.get("id", ""),
            "name": f"混合装饰({emoji_set.get('name','')}/{svg_set.get('name','')})",
            "tags": emoji_set.get("tags", []),
            "type": "mixed"
        }
        
        for field in svg_fields:
            mixed[field] = svg_set.get(field, emoji_set.get(field, ""))
        for field in emoji_fields:
            mixed[field] = emoji_set.get(field, svg_set.get(field, ""))
        
        return mixed
    
    def _match_by_tags(self, items, content_type):
        """根据内容类型匹配最佳素材"""
        if not items:
            return None
        
        # 简单的标签匹配逻辑
        best_match = items[0]
        best_score = 0
        
        for item in items:
            tags = item.get("tags", [])
            score = sum(1 for tag in tags if tag in content_type)
            if score > best_score:
                best_score = score
                best_match = item
        
        return best_match


# ==================== Word文档解析 ====================
def extract_images_from_docx(docx_path):
    """从Word文档提取图片"""
    image_map = {}
    img_counter = 1
    
    with zipfile.ZipFile(docx_path, 'r') as zip_ref:
        for file_info in zip_ref.filelist:
            if file_info.filename.startswith('word/media/') and not file_info.filename.endswith('/'):
                ext = os.path.splitext(file_info.filename)[1]
                if ext.lower() in ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp']:
                    img_data = zip_ref.read(file_info.filename)
                    img_filename = f"img_{img_counter}{ext}"
                    img_path = os.path.join(OUTPUT_DIR, img_filename)
                    with open(img_path, 'wb') as f:
                        f.write(img_data)
                    image_map[img_counter] = img_path
                    img_counter += 1
    
    return image_map


def is_subtitle(paragraph):
    """
    判断段落是否为小标题
    
    设计思路：不同格式的小标题有不同的特征长度，按格式分别设上限，
    同时排除日期、长句等误判。优先检查 Word 自带的标题样式（最可靠）。
    """
    text = paragraph.text.strip()
    
    if not text:
        return False
    
    # 0. Word 自带标题样式（最可靠信号）
    style_name = paragraph.style.name if paragraph.style else ""
    if style_name and style_name.startswith("Heading"):
        return True
    
    # 1. "第X章/节/部分/条" 格式 — 可靠度高，允许稍长
    if re.match(r'^第[一二三四五六七八九十\d]+[章节部分条][、.．:：]?\s*', text) and len(text) <= 40:
        return True
    
    # 2. 中文数字序号：一、 二、 三、（要求序号后有实际内容，且总长度短）
    if re.match(r'^[一二三四五六七八九十]+[、.．]\s*\S', text) and len(text) <= 30:
        return True
    
    # 3. 阿拉伯数字序号：1. 2. 3、（排除日期如 2024.10 或 10月15日）
    if re.match(r'^\d{1,3}[.、．]\s*\S', text) and len(text) <= 30:
        if not re.match(r'^\d{4}[./年]', text):  # 排除年份开头的日期
            return True
    
    # 4. 冒号结尾的标题格式（长度限制严格，避免长句误判）
    if (text.endswith('：') or text.endswith(':')) and len(text) <= 30:
        return True
    
    # 5. 括号包裹的标题：【标题】「标题」
    if re.match(r'^[【「『\[].+[】」』\]]$', text) and len(text) <= 30:
        return True
    
    # 6. 整体加粗的短文本（强信号，但需短）
    if paragraph.runs and all(run.bold for run in paragraph.runs if run.text.strip()):
        if len(text) <= 25:
            return True
    
    return False


def parse_docx_with_images(docx_path):
    """解析Word文档，提取文字、图片位置和小标题"""
    doc = Document(docx_path)
    items = []
    img_counter = 1
    subtitle_counter = 0
    
    for paragraph in doc.paragraphs:
        has_image = False
        for run in paragraph.runs:
            if run._element.find('.//' + '{http://schemas.openxmlformats.org/drawingml/2006/main}blip') is not None:
                has_image = True
                break
        
        text = paragraph.text.strip()
        if has_image:
            items.append({'type': 'image', 'content': f'[图片{img_counter}]'})
            img_counter += 1
        elif text:
            # 检测是否为小标题
            if is_subtitle(paragraph):
                subtitle_counter += 1
                items.append({
                    'type': 'subtitle', 
                    'content': text,
                    'number': subtitle_counter
                })
            else:
                items.append({'type': 'text', 'content': text})
    
    return items


def has_subtitles(items):
    """检查内容中是否包含小标题"""
    return any(item.get('type') == 'subtitle' for item in items)


# ==================== AI内容分析 ====================
def analyze_content_type(full_text, api_key):
    """调用AI分析内容类型，返回活动类型标签"""
    prompt = f"""
请分析以下公众号文章内容，判断它属于哪种活动类型。

可选类型：
1. 学生活动/社团/日常
2. 党建/团建/正式会议
3. 节日/庆祝/活动
4. 学术/讲座/论坛
5. 毕业/典礼/纪念
6. 科技/创新/比赛
7. 环保/志愿/户外
8. 商务/论坛/企业
9. 文体/比赛/表演
10. 文化/传统/展览

请只返回最匹配的1个类型的关键词（如"学生活动"、"学术"、"党团"等）。

【内容】
{full_text[:2000]}
"""
    
    headers = {"Content-Type": "application/json", "Authorization": f"Bearer {api_key}"}
    payload = {
        "model": "deepseek-chat",
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.3,
        "max_tokens": 100
    }
    
    response = requests.post(DEEPSEEK_URL, headers=headers, json=payload, timeout=30)
    if response.status_code != 200:
        raise Exception(f"API调用失败: {response.status_code}\n响应: {response.text[:500]}")
    
    result = response.json()["choices"][0]["message"]["content"].strip()
    return result


# ==================== HTML生成 ====================
def generate_html(content_items, assets, output_filename="output.html"):
    """根据素材组合生成HTML"""
    
    color = assets["color_scheme"]
    decoration = assets["decoration"]
    layout = assets["layout"]
    typography = assets["typography"]
    has_subs = assets.get("has_subtitles", False)
    
    # 提取纯文本
    full_text = "\n".join([item['content'] for item in content_items if item['type'] == 'text'])
    img_count = sum(1 for item in content_items if item['type'] == 'image')
    
    # 提取小标题信息
    subtitles_info = []
    if has_subs:
        for item in content_items:
            if item['type'] == 'subtitle':
                subtitles_info.append({
                    'number': item['number'],
                    'content': item['content']
                })
    
    # 构建小标题渲染说明
    subtitle_instruction = ""
    if has_subs and subtitles_info:
        subtitle_instruction = f"""

### 小标题渲染要求（重要！）

文档中包含以下小标题，必须按章节层级布局渲染：

{chr(10).join([f"- 第{s['number']}节：{s['content']}" for s in subtitles_info])}

小标题样式：
1. 字号：20px，字重：bold
2. 左侧加4px主色调色条
3. 左侧显示序号（如"1. "、"2. "）
4. 背景色使用辅助色
5. 内边距：12px 16px
6. 每个小标题后跟的内容作为该章节的正文

正文段落：
- 首行缩进2em
- 行高1.8
- 段落间距12px

"""
    
    # 构建装饰元素说明（区分emoji和svg的渲染方式）
    deco_type = assets.get("decoration_type", "emoji")
    
    def format_decoration(value, field_name):
        """根据装饰内容类型生成渲染说明"""
        if not value:
            return f"- {field_name}：（无）"
        if '<svg' in value:
            return (f"- {field_name}：{value}\n"
                    f"  （SVG矢量图形，使用 currentColor 自动继承文字颜色，"
                    f"用 display:inline-block; vertical-align:middle 嵌入）")
        else:
            return f"- {field_name}：{value}"
    
    decoration_section = "\n".join([
        format_decoration(decoration.get('title_prefix', ''), "标题前缀"),
        format_decoration(decoration.get('section_divider', ''), "分隔符"),
        format_decoration(decoration.get('list_marker', ''), "列表标记"),
        format_decoration(decoration.get('highlight_marker', ''), "高亮标记"),
        format_decoration(decoration.get('quote_marker', ''), "引用标记"),
        format_decoration(decoration.get('footer_decoration', ''), "底部装饰"),
    ])
    
    # 构建详细的HTML生成prompt
    prompt = f"""
请根据以下内容和设计规范，生成一篇**直接可用的公众号推文HTML代码**。

### 一、设计规范

**配色方案：**
- 主色调：{color['primary']}
- 辅助背景色：{color['secondary']}
- 强调色：{color['accent']}
- 背景渐变：{color['background_gradient']}
- 主文字色：{color['text_primary']}
- 副文字色：{color['text_secondary']}
- 卡片背景：{color['card_bg']}

**装饰元素（当前模式：{deco_type}）：**
{decoration_section}

**布局结构：** {layout['description']}
具体结构：{json.dumps(layout['structure'], ensure_ascii=False, indent=2)}

**字体排版：** {typography['description']}
- 标题字号：{typography['title']['font_size']}，字重：{typography['title']['font_weight']}
- 正文字号：{typography['body']['font_size']}，行高：{typography['body']['line_height']}
{subtitle_instruction}### 二、强制要求

1. **主容器**：使用背景渐变，圆角20px，外边框，轻微阴影
2. **卡片化**：每个段落放入独立卡片，卡片背景：{color['card_bg']}，圆角14px
3. **标题区**：标题左侧加粗色条（4px，主色调）
4. **图片占位**：遇到 [图片] 标记时，生成美观的占位框（浅色背景+虚线边框）
5. **装饰运用**：必须将装饰元素运用到标题、分隔符、引用块等处。SVG装饰用color:主色调包裹，emoji直接使用
6. **所有样式内联**，宽度用百分比，最外层 max-width:640px

### 三、排版顺序

1. 顶部标题区
2. 导语/时间标签
3. 正文段落（卡片化，如有小标题则按章节组织）
4. 图片占位符
5. 总结/引用块
6. 底部版权

### 四、技术约束

- 只输出完整的HTML代码（从 <!DOCTYPE html> 到 </html>）
- 不要任何解释文字
- 确保代码完整

【活动内容】
{full_text[:3500]}
"""
    
    headers = {"Content-Type": "application/json", "Authorization": f"Bearer {DEEPSEEK_API_KEY}"}
    payload = {
        "model": "deepseek-chat",
        "messages": [
            {"role": "system", "content": "你是一位专业的公众号排版编辑，擅长根据设计规范生成美观的HTML。"},
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.5,
        "max_tokens": 4096
    }
    
    print("🤖 正在生成HTML...")
    response = requests.post(DEEPSEEK_URL, headers=headers, json=payload, timeout=60)
    if response.status_code != 200:
        raise Exception(f"API调用失败: {response.status_code}\n响应: {response.text[:500]}")
    
    html_content = response.json()["choices"][0]["message"]["content"]
    
    # 清理markdown包裹
    if html_content.startswith("```html"):
        html_content = html_content[7:]
    if html_content.startswith("```"):
        html_content = html_content[3:]
    if html_content.endswith("```"):
        html_content = html_content[:-3]
    html_content = html_content.strip()
    
    # 保存
    output_path = os.path.join(OUTPUT_DIR, output_filename)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html_content)
    
    print(f"✅ 完成！HTML 已保存至: {output_path}")
    return output_path


# ==================== 主流程 ====================
def generate_article(docx_path, output_filename="output.html"):
    """
    完整流程：解析 → 分析 → 选素材 → 生成HTML（固定 mixed 装饰模式）
    
    Args:
        docx_path: Word文档路径
        output_filename: 输出HTML文件名
    """
    if not DEEPSEEK_API_KEY:
        raise RuntimeError("未设置 DEEPSEEK_API_KEY 环境变量，请在服务端配置")
    
    print("📖 步骤1：解析Word文档...")
    image_map = extract_images_from_docx(docx_path)
    print(f"   提取到 {len(image_map)} 张图片")
    
    content_items = parse_docx_with_images(docx_path)
    full_text = "\n".join([item['content'] for item in content_items if item['type'] == 'text'])
    print(f"   解析到 {len(content_items)} 个内容块")
    
    # 检测是否有小标题
    has_subs = has_subtitles(content_items)
    if has_subs:
        subtitle_count = sum(1 for item in content_items if item['type'] == 'subtitle')
        print(f"   📌 检测到 {subtitle_count} 个小标题，将使用章节层级布局")
    
    print("\n🔍 步骤2：AI分析内容类型...")
    content_type = analyze_content_type(full_text, DEEPSEEK_API_KEY)
    print(f"   识别为：{content_type}")
    
    print(f"\n🎨 步骤3：从素材库选择素材组合（mixed 装饰模式）...")
    lib = AssetLibrary()
    assets = lib.get_combination(content_type, has_subtitles=has_subs)
    print(f"   配色：{assets['color_scheme']['name']}")
    print(f"   装饰：{assets['decoration']['name']}")
    print(f"   布局：{assets['layout']['name']}")
    print(f"   排版：{assets['typography']['name']}")
    
    print("\n✨ 步骤4：生成HTML...")
    output_path = generate_html(content_items, assets, output_filename)
    
    return output_path


# ==================== 命令行入口 ====================
if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python main.py <word文档路径> [输出文件名]")
        print("示例:")
        print("  python main.py 活动总结.docx")
        print("  python main.py 活动总结.docx my_article.html")
        sys.exit(1)
    
    docx_path = sys.argv[1]
    output_filename = sys.argv[2] if len(sys.argv) > 2 else "output.html"
    
    generate_article(docx_path, output_filename)
