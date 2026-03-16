# XIAOHONGSHU_SCRAPER# 小红书面经爬取工具

一个基于 Selenium 的小红书面经自动爬取和整理工具，可自动搜索、抓取面经内容并生成 Word 文档。

## 功能特点

- 🔍 **自动搜索**：支持多关键词搜索小红书面经
- 📄 **内容抓取**：自动进入每个链接抓取完整文字内容
- 🖼️ **图片下载**：自动下载笔记中的图片到本地
- 📝 **Word 生成**：生成格式化的 Word 文档，包含目录、内容、图片
- 🔄 **去重处理**：自动去除重复的面经条目
- 💾 **断点保护**：每处理 10 条自动保存临时文件

## 技术栈

- **Python 3.x**
- **Selenium 4.x**：浏览器自动化
- **python-docx**：Word 文档生成
- **webdriver-manager**：驱动程序管理
- **requests**：图片下载

## 项目结构

```
ops-refiner/
├── search_xiaohongshu_interview.py    # 基础版：搜索并收集链接
├── fetch_xiaohongshu_details.py       # 增强版：抓取详细内容和图片
├── xiaohongshu_images/                 # 图片存储目录
│   ├── note_1/
│   ├── note_2/
│   └── ...
├── TikTok_Shop_海外运营面经整理_*.docx      # 基础版输出
└── TikTok_Shop_海外运营面经详细版_*.docx    # 增强版输出
```

## 安装依赖

```bash
pip install selenium python-docx webdriver-manager requests
```

## 使用方法

### 1. 基础版（仅收集链接）

```bash
python search_xiaohongshu_interview.py
```

### 2. 增强版（抓取详细内容和图片）

```bash
python fetch_xiaohongshu_details.py
```

运行后会自动打开浏览器，请确保已登录小红书账号，然后按回车键继续。

---

## 技术实现详解

### 一、浏览器自动化控制

#### 1.1 Selenium WebDriver 配置

使用 Selenium 控制浏览器是整个项目的核心。以下是完整的浏览器初始化代码：

```python
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

def init_driver(self):
    """初始化浏览器驱动"""
    options = webdriver.ChromeOptions()
    
    # 创建独立的用户数据目录（避免与正在运行的 Chrome 冲突）
    import os
    user_data_dir = os.path.join(os.getcwd(), "chrome_selenium_profile")
    if not os.path.exists(user_data_dir):
        os.makedirs(user_data_dir)
    options.add_argument(f'--user-data-dir={user_data_dir}')
    
    # 必要的参数
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.add_argument('--disable-gpu')
    options.add_argument('--disable-blink-features=AutomationControlled')
    
    # 设置为非自动化模式（防止被检测）
    options.add_experimental_option('excludeSwitches', ['enable-automation'])
    options.add_experimental_option('useAutomationExtension', False)
    
    # 设置 User-Agent
    options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36')
    
    # 使用 webdriver-manager 自动管理驱动
    service = Service(ChromeDriverManager().install())
    self.driver = webdriver.Chrome(service=service, options=options)
    self.driver.maximize_window()
```

#### 1.2 关键配置说明

| 配置项 | 作用 | 说明 |
|--------|------|------|
| `--user-data-dir` | 用户数据目录 | 创建独立目录，避免与已运行的 Chrome 冲突 |
| `--no-sandbox` | 禁用沙箱 | 解决某些环境下的权限问题 |
| `--disable-dev-shm-usage` | 禁用共享内存 | 解决 Linux/Docker 环境下的崩溃问题 |
| `--disable-blink-features=AutomationControlled` | 禁用自动化检测 | 防止网站检测到 Selenium |
| `excludeSwitches: ['enable-automation']` | 移除自动化标记 | 进一步隐藏自动化特征 |
| `useAutomationExtension: False` | 禁用扩展 | 避免加载自动化扩展 |

#### 1.3 常见问题解决

**问题 1：DevToolsActivePort file doesn't exist**

```
SessionNotCreatedException: session not created: DevToolsActivePort file doesn't exist
```

**原因**：尝试使用正在运行的 Chrome 的用户数据目录

**解决方案**：创建独立的用户数据目录
```python
user_data_dir = os.path.join(os.getcwd(), "chrome_selenium_profile")
options.add_argument(f'--user-data-dir={user_data_dir}')
```

**问题 2：无法自动下载 ChromeDriver**

```
NoSuchDriverException: Unable to obtain driver for chrome
```

**解决方案**：使用 webdriver-manager 自动管理
```python
from webdriver_manager.chrome import ChromeDriverManager
service = Service(ChromeDriverManager().install())
driver = webdriver.Chrome(service=service, options=options)
```

---

### 二、页面元素定位策略

#### 2.1 多重选择器策略

小红书的页面结构可能会更新，因此采用多重选择器策略：

```python
def get_note_detail(self, url, index):
    """获取笔记详情页内容"""
    # 等待页面加载
    self.driver.get(url)
    time.sleep(3)
    
    # 滚动加载更多内容
    for _ in range(3):
        self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(1)
    
    # 提取标题 - 多重选择器
    title = ""
    title_selectors = [
        "#detail-title",           # ID 选择器（最优先）
        ".title",                   # class 选择器
        "[class*='title']",         # 属性选择器
        "h1",                       # 标签选择器
        "span.title"                # 组合选择器
    ]
    for ts in title_selectors:
        try:
            title_elem = self.driver.find_element(By.CSS_SELECTOR, ts)
            if title_elem and title_elem.text.strip():
                title = title_elem.text.strip()
                break
        except:
            continue
    
    # 提取正文内容 - 多重选择器
    content = ""
    content_selectors = [
        "#detail-desc",
        ".note-content",
        ".desc",
        "[class*='content']",
        "article",
        ".note-text"
    ]
    for cs in content_selectors:
        try:
            content_elem = self.driver.find_element(By.CSS_SELECTOR, cs)
            if content_elem and content_elem.text.strip():
                content = content_elem.text.strip()
                break
        except:
            continue
    
    return title, content
```

#### 2.2 页面源码解析

当常规选择器失效时，从页面源码中提取：

```python
if not content:
    try:
        page_source = self.driver.page_source
        # 使用正则从 JSON 数据中提取
        import re
        desc_match = re.search(r'"desc":"([^"]+)"', page_source)
        if desc_match:
            content = desc_match.group(1).replace('\\n', '\n').replace('\\r', '')
    except:
        pass
```

---

### 三、搜索结果收集

#### 3.1 搜索流程

```python
def search_and_collect_links(self):
    """搜索并收集链接"""
    keywords = [
        "字节 TikTok Shop 海外运营 面经",
        "TikTok Shop 运营 面试题",
        "字节跳动 TikTok 面经",
        # ... 更多关键词
    ]
    
    all_data = []
    
    for keyword in keywords:
        # 构建搜索 URL
        url_keyword = keyword.replace(" ", "%20")
        self.driver.get(f"https://www.xiaohongshu.com/search_result?keyword={url_keyword}")
        time.sleep(5)
        
        # 滚动加载更多
        for _ in range(3):
            self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(2)
        
        # 收集笔记链接
        notes = self.driver.find_elements(By.CSS_SELECTOR, ".note-item")
        
        for note in notes[:15]:  # 每个关键词最多15条
            # 提取标题和链接
            title = note.find_element(By.CSS_SELECTOR, ".title").text
            link = note.find_element(By.TAG_NAME, "a").get_attribute("href")
            
            if self.is_interview_related(title):
                all_data.append({
                    "keyword": keyword,
                    "title": title,
                    "link": link
                })
        
        time.sleep(2)  # 避免请求过快
    
    return all_data
```

#### 3.2 内容过滤

```python
def is_interview_related(self, text):
    """判断内容是否与面试相关"""
    keywords = ["面试", "面经", "一面", "二面", "三面", "hr面", 
               "终面", "笔试", "真题", "字节", "tiktok", "运营",
               "实习", "offer", "入职", "求职"]
    text_lower = text.lower()
    return any(kw in text_lower for kw in keywords)
```

---

### 四、图片下载

#### 4.1 图片提取与下载

```python
import requests
import hashlib

def download_image(self, url, save_dir):
    """下载图片"""
    try:
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
            'Referer': 'https://www.xiaohongshu.com/'
        }
        response = requests.get(url, headers=headers, timeout=10)
        
        if response.status_code == 200:
            # 从 URL 生成唯一文件名
            url_hash = hashlib.md5(url.encode()).hexdigest()[:8]
            ext = '.jpg'
            if '.png' in url.lower():
                ext = '.png'
            elif '.webp' in url.lower():
                ext = '.webp'
            filename = f"{url_hash}{ext}"
            filepath = os.path.join(save_dir, filename)
            
            with open(filepath, 'wb') as f:
                f.write(response.content)
            return filepath
    except Exception as e:
        print(f"下载图片失败: {e}")
    return None
```

#### 4.2 图片提取逻辑

```python
def extract_images(self, note_img_dir):
    """从页面提取图片"""
    images = []
    img_selectors = [
        ".swiper-slide img",
        ".note-image img",
        "[class*='image'] img",
        "img[src*='spectrum']",
        "img[src*='xiaohongshu']"
    ]
    
    seen_urls = set()
    for img_sel in img_selectors:
        img_elements = self.driver.find_elements(By.CSS_SELECTOR, img_sel)
        for img in img_elements:
            src = img.get_attribute('src')
            if src and src.startswith('http') and src not in seen_urls:
                seen_urls.add(src)
                # 过滤头像等小图
                if 'avatar' not in src.lower() and 'profile' not in src.lower():
                    images.append(src)
    
    return images
```

---

### 五、Word 文档生成

#### 5.1 基础文档结构

```python
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_detailed_document(self, detailed_data):
    """创建包含详细内容的 Word 文档"""
    doc = Document()
    
    # 设置中文字体
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Microsoft YaHei"
    font.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    font.size = Pt(10.5)
    
    # 添加标题
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("TikTok Shop 海外运营岗位面经整理")
    run.font.name = "Microsoft YaHei"
    run.element.rPr.rFonts.set(qn("w:eastAsia"), "Microsoft YaHei")
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 51, 102)
    
    # ... 添加内容
    
    doc.save("output.docx")
```

#### 5.2 插入图片

```python
# 添加图片到文档
if item.get('images'):
    for i, img_path in enumerate(item['images'][:5], 1):
        if os.path.exists(img_path):
            # 添加图片说明
            p = doc.add_paragraph()
            run = p.add_run(f"图片 {i}:")
            
            # 插入图片（限制宽度）
            doc.add_picture(img_path, width=Inches(5))
```

#### 5.3 断点保护

```python
# 每处理10条保存一次，防止数据丢失
if idx % 10 == 0:
    temp_filename = "TikTok_Shop_面经详细版_temp.docx"
    doc.save(temp_filename)
    print(f"已保存临时文件: {temp_filename}")
```

---

### 六、反爬虫策略

#### 6.1 已实现的策略

1. **User-Agent 伪装**
   ```python
   options.add_argument('user-agent=Mozilla/5.0...')
   ```

2. **隐藏自动化特征**
   ```python
   options.add_argument('--disable-blink-features=AutomationControlled')
   options.add_experimental_option('excludeSwitches', ['enable-automation'])
   ```

3. **请求间隔**
   ```python
   time.sleep(2)  # 每次请求后等待
   ```

4. **滚动模拟真人行为**
   ```python
   for _ in range(3):
       self.driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
       time.sleep(1)
   ```

5. **使用登录态**
   - 手动登录后保存用户数据目录
   - 后续运行自动保持登录状态

---

## 输出示例

### Word 文档结构

```
标题：TikTok Shop 海外运营岗位面经整理
副标题：来源：小红书 | 整理时间：2026年3月16日

目录
1. 字节国际化电商运营实习｜五轮面经（已offer）...
2. TikTok Shop 商家内容实习生面经（已offer）...
...

【第1条】字节国际化电商运营实习｜五轮面经（已offer）
作者：小红书用户 | 发布时间：2025-01-15 | 点赞：1.2k | 收藏：856
原文链接：https://www.xiaohongshu.com/explore/xxx

【面经内容】
一面：
1. 自我介绍
2. 为什么选择 TikTok Shop？
...

【图片内容（共3张）】
图片 1:
[图片显示]

──────────────────────────────────────────────────
```

---

## 注意事项

1. **遵守网站规则**：爬虫应遵守 robots.txt 和网站使用条款
2. **合理频率**：避免高频请求，建议每次请求间隔 2-3 秒
3. **数据安全**：不要公开分享爬取的内容，仅供个人学习使用
4. **账号安全**：使用独立的浏览器配置文件，避免影响日常使用

## License

MIT License

## 贡献

欢迎提交 Issue 和 Pull Request！
