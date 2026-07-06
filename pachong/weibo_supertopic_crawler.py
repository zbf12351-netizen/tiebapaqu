# -*- coding: utf-8 -*-
"""
微博超话数据导出工具
功能：爬取微博超话数据并导出为 Excel
"""

import json
import os
import re
import time
import requests
from datetime import datetime, timedelta
from typing import List, Dict, Optional


def clean_weibo_content(content: str) -> str:
    """清理微博内容"""
    if not content:
        return ''

    # 移除所有HTML标签（如 <a href="...">...</a>）
    content = re.sub(r'<[^>]+>', '', content)

    # 清理HTML实体
    content = content.replace('&nbsp;', ' ')
    content = content.replace('&amp;', '&')
    content = content.replace('&#10;', '\n')
    content = content.replace('&lt;', '<')
    content = content.replace('&gt;', '>')
    content = content.replace('&quot;', '"')

    # 移除多余空白
    content = re.sub(r'\s+', ' ', content)
    content = content.strip()

    # 移除话题符号中的多余空格
    content = re.sub(r'#\s+', '#', content)
    content = re.sub(r'\s+#', '#', content)

    # 移除@用户后的多余空格
    content = re.sub(r'@\w+\s+', '@', content)

    # 移除视频/图片链接文本
    # 格式如: L用户名的微博视频, L用户名123的微博视频
    content = re.sub(r'L[\w\u4e00-\u9fa5]+的微博视频', '', content)
    content = re.sub(r'L[\w\u4e00-\u9fa5]+的微博文章', '', content)
    content = re.sub(r'O微博\s*$', '', content)

    # 移除多余空格
    content = re.sub(r'\s+', ' ', content)

    if len(content) > 2000:
        content = content[:2000] + '...'

    return content.strip()


def export_to_excel(data: List[Dict], output_file: str):
    """导出为 Excel"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "微博超话数据"

    header_font = Font(bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    cell_align = Alignment(horizontal="left", vertical="top", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )

    headers = ["序号", "内容", "作者", "发布时间", "转发数", "评论数", "点赞数", "链接"]

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    for row_idx, post in enumerate(data, 2):
        content = clean_weibo_content(post.get('content', ''))

        ws.cell(row=row_idx, column=1, value=row_idx - 1)
        ws.cell(row=row_idx, column=2, value=content)
        ws.cell(row=row_idx, column=3, value=post.get('author', '未知') or '未知')
        ws.cell(row=row_idx, column=4, value=post.get('created_at', ''))
        ws.cell(row=row_idx, column=5, value=post.get('repost_num', 0))
        ws.cell(row=row_idx, column=6, value=post.get('comment_num', 0))
        ws.cell(row=row_idx, column=7, value=post.get('like_num', 0))
        ws.cell(row=row_idx, column=8, value=post.get('url', ''))

        for col in range(1, 9):
            cell = ws.cell(row=row_idx, column=col)
            cell.alignment = cell_align
            cell.border = thin_border

    widths = [6, 80, 20, 20, 10, 10, 10, 50]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[1].height = 25
    for row_idx in range(2, len(data) + 2):
        ws.row_dimensions[row_idx].height = 60

    wb.save(output_file)
    print(f"Excel 已保存: {output_file}")


class WeiboSuperTopicCrawler:
    """微博超话爬虫"""

    def __init__(self, super_topic_name: str):
        self.super_topic_name = super_topic_name
        self.posts = []
        self.SUPER_TOPIC_FILE = os.path.join('data', 'weibo_supertopic_posts.json')
        self.custom_url = None  # 自定义URL
        self._url_containerid = None  # 从URL解析出的containerid

    def set_url(self, url: str):
        """设置自定义URL，并尝试从中解析超话名称"""
        self.custom_url = url
        # 尝试从URL的q参数中提取话题名称
        q_match = re.search(r'q%3D%23([^%]+)%23|q%3D([^&]+)', url)
        if q_match:
            topic = (q_match.group(1) or q_match.group(2))
            self.super_topic_name = urllib.parse.unquote(topic)
            self._topic_encoded = urllib.parse.quote(self.super_topic_name)
        self._url_containerid = None

    def _parse_weibo_time(self, time_str: str) -> str:
        """解析微博时间格式"""
        if not time_str:
            return ''

        # 移除"来自"及之后的来源信息
        time_str = re.sub(r'\s*来自.*$', '', time_str)
        time_str = time_str.strip()

        if not time_str:
            return ''

        now = datetime.now()
        today = datetime(now.year, now.month, now.day)

        # 处理相对时间
        if '分钟前' in time_str:
            mins_match = re.search(r'(\d+)', time_str)
            if mins_match:
                mins = int(mins_match.group(1))
                dt = now - timedelta(minutes=mins)
                return dt.strftime('%Y-%m-%d %H:%M')
        elif '小时前' in time_str:
            hours_match = re.search(r'(\d+)', time_str)
            if hours_match:
                hours = int(hours_match.group(1))
                dt = now - timedelta(hours=hours)
                return dt.strftime('%Y-%m-%d %H:%M')
        elif '今天' in time_str:
            match = re.search(r'今天\s*(\d{1,2}:\d{2})', time_str)
            if match:
                return f"{now.year}-{now.month:02d}-{now.day:02d} {match.group(1)}"
            # 简单的时间格式今天xx:xx
            match = re.search(r'^(\d{1,2}:\d{2})', time_str)
            if match:
                return f"{now.year}-{now.month:02d}-{now.day:02d} {match.group(1)}"
        elif '昨天' in time_str:
            yesterday = today - timedelta(days=1)
            match = re.search(r'昨天\s*(\d{1,2}:\d{2})', time_str)
            if match:
                return f"{yesterday.year}-{yesterday.month:02d}-{yesterday.day:02d} {match.group(1)}"
        elif '前天' in time_str:
            day_before_yesterday = today - timedelta(days=2)
            match = re.search(r'前天\s*(\d{1,2}:\d{2})', time_str)
            if match:
                return f"{day_before_yesterday.year}-{day_before_yesterday.month:02d}-{day_before_yesterday.day:02d} {match.group(1)}"

        # 处理标准格式: 2026年05月06日 12:30
        match = re.search(r'(\d{4})年(\d{1,2})月(\d{1,2})日\s*(\d{1,2}:\d{2})', time_str)
        if match:
            return f"{match.group(1)}-{match.group(2).zfill(2)}-{match.group(3).zfill(2)} {match.group(4)}"

        # 处理短格式: 05月06日 12:30 (视为今年)
        match = re.search(r'(\d{1,2})月(\d{1,2})日\s*(\d{1,2}:\d{2})', time_str)
        if match:
            return f"{now.year}-{match.group(1).zfill(2)}-{match.group(2).zfill(2)} {match.group(3)}"

        # 处理只有时间的情况: 12:30 或 :30 (视为今天)
        match = re.search(r'^(\d{1,2}:\d{2})', time_str)
        if match:
            return f"{now.year}-{now.month:02d}-{now.day:02d} {match.group(1)}"
        # 处理 :30 这种格式（缺少小时前面的0）
        match = re.search(r'^:(\d{2})', time_str)
        if match:
            # 默认认为是00:xx
            return f"{now.year}-{now.month:02d}-{now.day:02d} 00:{match.group(1)}"

        return time_str

    def _parse_numbers(self, num_str: str) -> int:
        """解析数字（支持 W/万）"""
        if not num_str or num_str == '转发' or num_str == '评论' or num_str == '赞':
            return 0

        num_str = num_str.strip()
        if 'W' in num_str or '万' in num_str:
            try:
                return int(float(num_str.replace('W', '').replace('万', '')) * 10000)
            except:
                return 0
        try:
            return int(num_str)
        except:
            return 0

    def _extract_posts_from_html(self, html: str) -> List[Dict]:
        """从HTML中提取帖子数据"""
        posts = []

        # 微博卡片正则匹配
        pattern = r'<div class="card-feed".*?>(.*?)</div>\s*</div>'
        cards = re.findall(pattern, html, re.DOTALL)

        for card in cards:
            try:
                post = {}

                # 提取内容
                content_match = re.search(r'<p class="txt">(.*?)</p>', card, re.DOTALL)
                if content_match:
                    content = content_match.group(1)
                    # 移除HTML标签
                    content = re.sub(r'<[^>]+>', '', content)
                    content = re.sub(r'&nbsp;', ' ', content)
                    content = re.sub(r'&amp;', '&', content)
                    content = re.sub(r'&#10;', '\n', content)
                    post['content'] = content.strip()

                # 提取作者
                author_match = re.search(r'<a class="name"[^>]*>(.*?)</a>', card)
                if author_match:
                    post['author'] = author_match.group(1).strip()

                # 提取时间
                time_match = re.search(r'<a class="time".*?>(.*?)</a>', card)
                if time_match:
                    post['created_at'] = self._parse_weibo_time(time_match.group(1).strip())

                # 提取互动数据
                action_match = re.search(r'<div class="card-act">(.*?)</div>', card, re.DOTALL)
                if action_match:
                    action_html = action_match.group(1)

                    repost_match = re.search(r'转发\s*(\d+|W|万)', action_html)
                    if repost_match:
                        post['repost_num'] = self._parse_numbers(repost_match.group(1))
                    else:
                        post['repost_num'] = 0

                    comment_match = re.search(r'评论\s*(\d+|W|万)', action_html)
                    if comment_match:
                        post['comment_num'] = self._parse_numbers(comment_match.group(1))
                    else:
                        post['comment_num'] = 0

                    like_match = re.search(r'赞\s*(\d+|W|万)', action_html)
                    if like_match:
                        post['like_num'] = self._parse_numbers(like_match.group(1))
                    else:
                        post['like_num'] = 0

                # 提取图片
                images = re.findall(r'<img src="([^"]+)"', card)
                post['images'] = images

                # 提取链接
                link_match = re.search(r'href="(/comment/[^"]+)"', card)
                if link_match:
                    post['url'] = 'https://weibo.com' + link_match.group(1)

                if post.get('content'):
                    posts.append(post)

            except Exception as e:
                continue

        return posts

    def _load_cookies(self) -> str:
        """从文件加载Cookie"""
        cookie_file = os.path.join('data', 'weibo_cookies.json')

        print(f"尝试读取Cookie文件: {os.path.abspath(cookie_file)}")

        if os.path.exists(cookie_file):
            try:
                with open(cookie_file, 'r', encoding='utf-8') as f:
                    cookie_data = json.load(f)

                    # cookie_data 格式: {"cookies": [...], "domain": "...", "timestamp": ...}
                    # 每个 cookie 格式: {"name": "xxx", "value": "xxx", ...}
                    cookie_list = cookie_data.get('cookies', [])

                    if cookie_list:
                        # 将 cookie 列表转换为 Cookie 字符串
                        cookie_str = '; '.join([f"{c['name']}={c['value']}" for c in cookie_list if c.get('name') and c.get('value')])
                        print(f"已从 {cookie_file} 加载 {len(cookie_list)} 个Cookie")
                        return cookie_str
                    else:
                        print("Cookie文件中没有找到有效的cookies")
            except json.JSONDecodeError as e:
                print(f"Cookie文件格式错误: {e}")
            except Exception as e:
                print(f"读取Cookie文件失败: {e}")

        # 文件不存在或读取失败，提示用户输入
        print("未找到Cookie文件，请手动输入Cookie")
        return input("请输入微博Cookie（从浏览器开发者工具复制）: ").strip()

    def crawl_with_browser(self, max_count: int = 50) -> List[Dict]:
        """使用浏览器方式爬取"""
        try:
            from selenium import webdriver
            from selenium.webdriver.edge.options import Options
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support.ui import WebDriverWait
            from selenium.webdriver.support import expected_conditions as EC
        except ImportError:
            print("请先安装 selenium: pip install selenium")
            return []

        posts = []
        driver = None

        try:
            options = Options()
            options.add_argument('--disable-blink-features=AutomationControlled')
            options.add_argument('--window-size=1920,1080')
            options.add_experimental_option('excludeSwitches', ['enable-logging'])
            options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36 Edg/120.0.0.0')

            print("正在启动浏览器获取Cookie...")
            service = None
            try:
                from selenium.webdriver.edge.service import Service as EdgeService
                service = EdgeService(log_path=os.devnull)
            except Exception:
                pass
            driver = webdriver.Edge(options=options, service=service)

            # 打开微博获取Cookie
            print("打开微博首页...")
            driver.get("https://weibo.com")
            time.sleep(3)

            print("\n" + "=" * 50)
            print("请在浏览器中登录微博账号")
            print("登录完成后按回车继续...")
            print("=" * 50)
            input()

            # 获取Cookie
            cookies = driver.get_cookies()
            cookie_str = '; '.join([f"{c['name']}={c['value']}" for c in cookies])
            print(f"获取到 {len(cookies)} 个Cookie")

            # 获取containerid和话题名
            containerid = None
            topic = ""

            if self.custom_url:
                url = self.custom_url
                if 'weibo.com/p/' in url:
                    match = re.search(r'weibo\.com/p/([^/\?]+)', url)
                    if match:
                        containerid = match.group(1)
                elif 's.weibo.com' in url:
                    match = re.search(r'q=([^&]+)', url)
                    if match:
                        topic = match.group(1).replace('%23', '#').replace('#', '')
            else:
                topic = input("\n请输入要爬取的超话名称（如：清华大学）: ").strip()
                if not topic:
                    print("未输入超话名称")
                    return []

            if not containerid:
                containerid = f"100103type%3D1%26q%3D%23{urllib.parse.quote(topic)}%23"

            self._topic_encoded = urllib.parse.quote(topic) if topic else ""

            # 在浏览器中直接执行JavaScript获取API数据
            print(f"\n使用浏览器JS获取数据，超话: {topic or containerid[:30]}...")

            # 先打开超话页面
            if topic:
                search_url = f"https://s.weibo.com/weibo?q=%23{topic}%23&Refer=index"
            else:
                search_url = f"https://weibo.com/p/{containerid}/super_index"

            print(f"打开页面: {search_url}")
            driver.get(search_url)
            time.sleep(3)

            # 通过浏览器执行JS获取API数据
            posts = self._crawl_by_browser_js(driver, topic, max_count)

            driver.quit()
            driver = None

            # 统计
            if posts:
                total_repost = sum(p.get('repost_num', 0) for p in posts)
                total_comment = sum(p.get('comment_num', 0) for p in posts)
                total_like = sum(p.get('like_num', 0) for p in posts)
                print(f"\n互动数据统计 - 转发: {total_repost}, 评论: {total_comment}, 点赞: {total_like}")

            return posts

        except Exception as e:
            print(f"爬取出错: {e}")
            import traceback
            traceback.print_exc()
        finally:
            if driver:
                driver.quit()

        return []

    def _crawl_by_api(self, cookie: str, containerid: str, max_count: int) -> List[Dict]:
        """通过微博API获取超话数据 - 尝试多种API"""
        posts = []
        page = 1
        topic_name = containerid.replace('100103type%3D1%26q%3D%23', '').replace('%23', '')

        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36 Edg/120.0.0.0',
            'Cookie': cookie,
            'Referer': 'https://weibo.com/',
            'Accept': 'application/json, text/plain, */*',
            'X-Requested-With': 'XMLHttpRequest'
        }

        print(f"\n开始API爬取，目标: {max_count} 条...")

        # API列表
        apis = [
            lambda p: f"https://s.weibo.com/ajax/feed/get?containerid=100103type%3D1%26q%3D%23{topic_name}%23&page={p}&page_size=20",
            lambda p: f"https://m.weibo.cn/api/container/getIndex?containerid=100103type%3D1%26q%3D%23{topic_name}%23&page={p}",
        ]

        used_api = 0
        while len(posts) < max_count and page <= 50 and used_api < len(apis):
            try:
                url = apis[used_api](page)
                print(f"  [API{used_api+1}] 请求第 {page} 页...")

                resp = requests.get(url, headers=headers, timeout=15)
                print(f"  响应状态: {resp.status_code}, 内容长度: {len(resp.text)}")

                if resp.status_code != 200 or len(resp.text) < 50:
                    used_api += 1
                    page = 1
                    continue

                try:
                    data = resp.json()
                except:
                    print(f"  返回不是JSON，打印前100字符: {resp.text[:100]}")
                    used_api += 1
                    page = 1
                    continue

                # 检查返回
                if isinstance(data, dict):
                    if data.get('ok') == -100:
                        used_api += 1
                        page = 1
                        continue

                # 解析数据
                cards = []
                if isinstance(data, dict):
                    if 'data' in data:
                        d = data['data']
                        if isinstance(d, dict):
                            cards = d.get('cards', []) or d.get('cardList', []) or d.get('cardGroup', [])
                        elif isinstance(d, list):
                            cards = d
                elif isinstance(data, list):
                    cards = data

                if not cards:
                    page += 1
                    continue

                card_count = 0
                for card in cards:
                    mblog = None
                    if isinstance(card, dict):
                        if 'mblog' in card:
                            mblog = card['mblog']
                        elif 'text' in card:
                            mblog = card

                    if mblog:
                        text = mblog.get('text', '')
                        text_clean = clean_weibo_content(text)

                        if len(text_clean) < 5:
                            continue

                        post = {
                            'content': text_clean,
                            'author': mblog.get('user', {}).get('screen_name', mblog.get('name', '未知')),
                            'created_at': self._parse_weibo_time(mblog.get('created_at', '')),
                            'repost_num': mblog.get('reposts_count', 0),
                            'comment_num': mblog.get('comments_count', 0),
                            'like_num': mblog.get('attitudes_count', 0),
                            'images': [],
                            'url': f"https://weibo.com/{mblog.get('user', {}).get('id', '')}/{mblog.get('id', '')}",
                            'mid': mblog.get('id', '')
                        }

                        posts.append(post)
                        card_count += 1

                print(f"  第 {page} 页获取 {card_count} 条，当前共 {len(posts)} 条")

                if card_count == 0 and page > 1:
                    break

                page += 1
                time.sleep(1)

            except requests.exceptions.RequestException as e:
                print(f"  网络错误: {e}")
                time.sleep(3)
                continue
            except Exception as e:
                print(f"  解析错误: {e}")
                time.sleep(2)
                continue

        print(f"\nAPI爬取完成，共获取 {len(posts)} 条数据")
        return posts[:max_count]

    def _crawl_by_browser_js(self, driver, topic: str, max_count: int) -> List[Dict]:
        """通过浏览器执行JS获取API数据（更难被检测）"""
        posts = []
        import sys

        print(f"\n通过浏览器JS获取数据，目标: {max_count} 条...", flush=True)

        # 直接从页面DOM提取微博数据（微博页面通过JS渲染）
        for scroll in range(1, 20):
            print(f"滚动 {scroll} 开始...", flush=True)

            # 提取当前可见的微博 - 简化版JS
            js_code = """
            (function() {
                var selectors = [
                    '[action-type="feed_list_item"]',
                    '.card-feed',
                    '.m-textbox',
                    '.WB_feed'
                ];
                var items = [];
                for (var i = 0; i < selectors.length; i++) {
                    items = document.querySelectorAll(selectors[i]);
                    if (items.length > 0) break;
                }
                return JSON.stringify({
                    selector: selectors[i] || 'none',
                    count: items.length,
                    bodyLen: document.body.innerText.length
                });
            })()
            """

            try:
                result = driver.execute_script(js_code)
                print(f"  JS结果: {result}", flush=True)
            except Exception as e:
                print(f"  JS执行出错: {e}", flush=True)

            # 滚动页面
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(2)

            if len(posts) >= max_count:
                break

        print(f"JS获取完成，共 {len(posts)} 条数据", flush=True)
        return posts[:max_count]

    def _crawl_mobile(self, driver, max_count: int) -> List[Dict]:
        """移动端微博爬取 - 通过滚动和翻页"""
        posts = []
        seen_mids = set()
        scroll_count = 0
        max_scrolls = 100

        print(f"\n开始移动端爬取，目标: {max_count} 条...")

        while len(posts) < max_count and scroll_count < max_scrolls:
            scroll_count += 1

            try:
                # 提取当前页面的微博
                page_posts = self._extract_mobile_posts(driver)

                new_count = 0
                for p in page_posts:
                    mid = p.get('mid', '') or (p.get('url', '').split('/')[-1] if p.get('url') else '')
                    if mid and mid not in seen_mids:
                        seen_mids.add(mid)
                        posts.append(p)
                        new_count += 1
                    elif not mid:
                        content_key = p.get('content', '')[:30]
                        if content_key and content_key not in seen_mids:
                            seen_mids.add(content_key)
                            posts.append(p)
                            new_count += 1

                if new_count > 0:
                    print(f"  滚动 {scroll_count}: 当前 {len(posts)} 条，新增 {new_count} 条")
                else:
                    print(f"  滚动 {scroll_count}: 没有新数据")

                # 滚动加载
                driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                time.sleep(1.5)

                # 如果多次没有新数据，尝试翻页
                if new_count == 0 and scroll_count % 5 == 0:
                    self._click_mobile_next(driver)

            except Exception as e:
                print(f"  滚动 {scroll_count} 出错: {e}")
                continue

        return posts

    def _extract_mobile_posts(self, driver) -> List[Dict]:
        """从移动端页面提取微博"""
        from selenium.webdriver.common.by import By

        posts = []

        try:
            # 移动端微博选择器
            selectors = [
                '.card-child',           # 移动端微博卡片
                '.item-content',         # 内容项
                '[class*="card"]',       # 卡片类
                '[class*="m-blog"]',     # 移动端博客
            ]

            items = []
            for sel in selectors:
                try:
                    items = driver.find_elements(By.CSS_SELECTOR, sel)
                    if items and len(items) > 0:
                        print(f"  移动端选择器: {sel}, 找到 {len(items)} 条")
                        break
                except:
                    continue

            for item in items:
                try:
                    post = {}

                    # 提取内容
                    content = ''
                    for cs in ['[class*="txt"]', '[class*="text"]', '.s-text', '.content']:
                        try:
                            elems = item.find_elements(By.CSS_SELECTOR, cs)
                            if elems:
                                content = elems[0].text.strip()
                                if content:
                                    break
                        except:
                            continue

                    # 提取作者
                    author = ''
                    for cs in ['[class*="name"]', '[class*="user"]', '.m-text', '.name']:
                        try:
                            elems = item.find_elements(By.CSS_SELECTOR, cs)
                            if elems:
                                author = elems[0].text.strip()
                                if author:
                                    break
                        except:
                            continue

                    # 提取时间
                    time_str = ''
                    for cs in ['[class*="time"]', '[class*="date"]', '.time']:
                        try:
                            elems = item.find_elements(By.CSS_SELECTOR, cs)
                            if elems:
                                time_str = elems[0].text.strip()
                                if time_str:
                                    break
                        except:
                            continue

                    # 提取互动数据
                    item_html = item.get_attribute('outerHTML') or ''

                    # 转发数
                    repost_match = re.search(r'转发[^\d]*(\d+)', item_html)
                    repost_num = int(repost_match.group(1)) if repost_match else 0

                    # 评论数
                    comment_match = re.search(r'评论[^\d]*(\d+)', item_html)
                    comment_num = int(comment_match.group(1)) if comment_match else 0

                    # 点赞数
                    like_match = re.search(r'(\d+)\s*赞|赞\s*(\d+)', item_html)
                    if like_match:
                        like_num = int(like_match.group(1) or like_match.group(2))
                    else:
                        like_num = 0

                    # 过滤垃圾数据：太短的内容（可能是超话标签）
                    if len(content) < 5:
                        continue

                    post = {
                        'content': clean_weibo_content(content),
                        'author': author or '未知',
                        'created_at': self._parse_weibo_time(time_str),
                        'repost_num': repost_num,
                        'comment_num': comment_num,
                        'like_num': like_num,
                        'images': [],
                        'url': '',
                        'mid': ''
                    }

                    posts.append(post)

                except:
                    continue

        except Exception as e:
            print(f"  提取移动端内容出错: {e}")

        return posts

    def _click_mobile_next(self, driver) -> bool:
        """移动端翻页"""
        from selenium.webdriver.common.by import By

        selectors = [
            ("//a[contains(text(), '下一页')]", "下一页文本"),
            ("//a[contains(text(), '更多')]", "更多文本"),
            ("//button[contains(text(), '加载')]", "加载按钮"),
        ]

        for selector, desc in selectors:
            try:
                elements = driver.find_elements(By.XPATH, selector)
                for el in elements:
                    if el.is_displayed() and el.is_enabled():
                        el.click()
                        time.sleep(2)
                        return True
            except:
                continue

        return False

    def _wait_for_feed_loaded(self, driver, timeout: int = 10) -> bool:
        """等待微博内容加载完成，返回是否加载成功"""
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        selectors = [
            '[action-type="feed_list_item"]',
            '.card-feed',
            '.wb-item',
            '.m-cell',
        ]

        for sel in selectors:
            try:
                WebDriverWait(driver, timeout).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, sel))
                )
                return True
            except Exception:
                continue
        return False

    def _crawl_with_pagination(self, driver, max_count: int, topic_encoded: str = None) -> List[Dict]:
        """分页爬取多个页面 - 使用滚动、点击下一页按钮、URL翻页"""
        posts = []
        seen_mids = set()  # 使用mid去重，更准确
        page_num = 1       # 当前页码

        print(f"\n开始爬取，目标: {max_count} 条...")

        empty_count = 0   # 连续空页面计数
        scroll_count = 0
        max_scrolls = 200  # 最大滚动次数
        current_url = driver.current_url

        while len(posts) < max_count and scroll_count < max_scrolls:
            scroll_count += 1

            try:
                # 提取当前页面所有微博（调试模式保存页面HTML）
                dom_posts = self._extract_from_dom(driver, debug=(empty_count >= 1))

                # 使用mid去重（更准确）
                new_count = 0
                skipped_no_mid = 0
                for p in dom_posts:
                    # 优先用mid字段，其次从url提取
                    mid = p.get('mid', '') or (p.get('url', '').split('/')[-1] if p.get('url') else '')
                    if mid and mid not in seen_mids:
                        seen_mids.add(mid)
                        posts.append(p)
                        new_count += 1
                    elif not mid:
                        # 没有mid时用内容前30字符做兜底去重
                        content_key = p.get('content', '')[:30]
                        if content_key and content_key not in seen_mids:
                            seen_mids.add(content_key)
                            posts.append(p)
                            new_count += 1
                        else:
                            skipped_no_mid += 1

                if new_count > 0:
                    print(f"  滚动 {scroll_count}: 当前 {len(posts)} 条，新增 {new_count} 条", end='')
                    if skipped_no_mid > 0:
                        print(f" (无mid兜底保留 {skipped_no_mid} 条)", end='')
                    print()
                    empty_count = 0
                else:
                    empty_count += 1
                    print(f"  滚动 {scroll_count}: 没有新数据 (连续{empty_count}次)")

                # 如果滚动后没有新数据，尝试翻页
                if empty_count >= 1:
                    # 尝试点击下一页按钮
                    clicked = self._click_next_page(driver)
                    if clicked:
                        page_num += 1
                        print(f"  已翻到第 {page_num} 页，等待内容加载...")
                        time.sleep(2)
                        self._wait_for_feed_loaded(driver, timeout=8)
                    else:
                        # 尝试URL翻页
                        url_paged = self._navigate_by_url(driver, page_num, topic_encoded)
                        if url_paged:
                            page_num += 1
                            print(f"  URL翻页成功，当前第 {page_num} 页，等待内容加载...")
                            self._wait_for_feed_loaded(driver, timeout=8)
                        else:
                            print(f"  无法翻页，已到达最后一页")
                            empty_count = 5  # 触发停止

                # 滚动加载更多内容
                driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
                time.sleep(2)

                # 如果连续8次没有新数据，停止
                if empty_count >= 8:
                    print(f"  连续{empty_count}次没有新数据，停止爬取")
                    break

            except Exception as e:
                print(f"  第 {scroll_count} 次滚动出错: {e}")
                continue

        return posts

    def _click_next_page(self, driver) -> bool:
        """尝试点击下一页按钮"""
        # 尝试多种选择器找到下一页按钮
        selectors = [
            # 微博新版页面（最常用）
            ("//a[contains(@class, 'next')]", "class包含next"),
            ("//a[contains(text(), '下一页')]", "文本为下一页"),
            ("//span[contains(@class, 'next')]", "span标签class包含next"),
            # 微博旧版/移动端兼容
            ("//a[@action-type='next']", "action-type为next"),
            ("//a[@action-type='fl_next']", "action-type为fl_next"),
            ("//div[contains(@class, 'page')]//a[last()]", "page容器内最后一个a标签"),
            ("//ul[contains(@class, 'page')]//li[last()]/a", "page列表最后一个li的a"),
            # 微博搜索结果页
            ("//a[contains(@class, 'page')][contains(@href, 'page')]", "class含page且href含page"),
            ("//a[contains(@class, 'W_btn_c')]", "微博圆角按钮"),
            ("//a[@node-type='next']", "node-type为next"),
            # 通用分页
            ("//button[contains(text(), '下一页')]", "button标签下一页"),
            ("//*[contains(@class, 'next') and not(contains(@class, 'prev'))]", "class含next不含prev"),
        ]

        for selector, desc in selectors:
            try:
                elements = driver.find_elements(By.XPATH, selector)
                for el in elements:
                    try:
                        # 检查是否可见
                        if not el.is_displayed() or not el.is_enabled():
                            continue

                        # 检查按钮文本
                        text = el.text.strip()
                        class_name = el.get_attribute('class') or ''
                        href = el.get_attribute('href') or ''

                        # 判断是否为下一页按钮
                        is_next = (
                            '下一页' in text or
                            '下一' in text or
                            'next' in text.lower() or
                            'next' in class_name.lower()
                        )

                        # 排除"上一页"按钮
                        is_prev = 'prev' in text.lower() or 'prev' in class_name.lower()
                        if is_prev:
                            continue

                        if is_next:
                            # 优先使用 href 跳转，避免点击失效
                            if href and href != 'javascript:void(0);' and href != '#':
                                driver.get(href)
                                return True
                            else:
                                driver.execute_script("arguments[0].click();", el)
                                return True
                    except Exception:
                        continue
            except Exception:
                continue

        return False

    def _navigate_by_url(self, driver, current_page: int, topic_encoded: str = None) -> bool:
        """通过URL直接翻页（备选方案）"""
        url = driver.current_url

        # 方案1：s.weibo.com 搜索结果页，page参数
        if 's.weibo.com' in url:
            import urllib.parse
            # 移除旧的page参数
            parsed = list(urllib.parse.urlparse(url))
            query = urllib.parse.parse_qs(parsed[4])
            if 'page' in query:
                del query['page']
            # 重新构建查询字符串
            parsed[4] = urllib.parse.urlencode(query, doseq=True)
            # 设置新页码
            parsed[4] = parsed[4] + f"&page={current_page + 1}" if parsed[4] else f"page={current_page + 1}"
            new_url = urllib.parse.urlunparse(parsed)
            driver.get(new_url)
            return True

        # 方案2：weibo.com/u/ 用户主页，有page参数
        if 'weibo.com/u/' in url or 'weibo.com/' in url:
            import re
            # 检查URL是否已有page参数
            if 'page=' in url:
                new_url = re.sub(r'page=\d+', f'page={current_page + 1}', url)
            else:
                separator = '&' if '?' in url else '?'
                new_url = f"{url}{separator}page={current_page + 1}"
            driver.get(new_url)
            return True

        # 方案3：从自定义URL解析containerid进行API翻页
        if topic_encoded:
            try:
                clean_topic = topic_encoded.replace('%23', '').replace('#', '')
                containerid = f"100103type%3D1%26q%3D%23{clean_topic}%23"
                # 尝试访问移动端API
                api_url = f"https://m.weibo.cn/api/container/getIndex?containerid={containerid}&page_type=1&page={current_page + 1}"
                driver.get(api_url)
                return True
            except Exception:
                pass

        return False

    def _parse_browser_html(self, html_content: str) -> List[Dict]:
        """解析浏览器返回的HTML内容"""
        posts = []
        import re
        from html import unescape

        # 清理HTML
        html_content = unescape(html_content)

        # 解析每条微博卡片
        card_pattern = r'<div class="card-feed.*?(?=<div class="card-feed|<\/div>\s*<div class="card-comment|$)'
        cards = re.findall(card_pattern, html_content, re.DOTALL)

        for card in cards:
            post = {
                'content': '',
                'author': '',
                'created_at': '',
                'repost_num': 0,
                'comment_num': 0,
                'like_num': 0,
                'images': [],
                'url': ''
            }

            # 提取作者
            author_match = re.search(r'nick-name="([^"]+)"', card)
            if author_match:
                post['author'] = author_match.group(1)

            # 提取内容
            content_match = re.search(r'<div class="WB_text.*?>(.*?)</div>', card, re.DOTALL)
            if content_match:
                content = re.sub(r'<.*?>', '', content_match.group(1))
                post['content'] = clean_weibo_content(content)

            # 提取时间并解析
            time_match = re.search(r'<a class="time".*?>(.*?)</a>', card)
            if time_match:
                raw_time = time_match.group(1).strip()
                post['created_at'] = self._parse_weibo_time(raw_time)

            # 提取转发数 - 尝试多种模式
            repost_match = re.search(r'转发\s*(\d+)', card)
            if repost_match:
                post['repost_num'] = int(repost_match.group(1))

            # 提取评论数
            comment_match = re.search(r'评论\s*(\d+)', card)
            if comment_match:
                post['comment_num'] = int(comment_match.group(1))

            # 提取点赞数 - 尝试多种模式
            # 模式1: <em>123</em>赞
            like_match = re.search(r'<em>(\d+)<\/em>\s*赞', card)
            if like_match:
                post['like_num'] = int(like_match.group(1))
            else:
                # 模式2: 赞<em>123</em>
                like_match2 = re.search(r'赞\s*<em>(\d+)<\/em>', card)
                if like_match2:
                    post['like_num'] = int(like_match2.group(1))
                else:
                    # 模式3: data="123" 在赞相关元素中
                    like_match3 = re.search(r'赞[^>]*?data[^>]*?(\d+)', card)
                    if like_match3:
                        post['like_num'] = int(like_match3.group(1))

            # 提取图片
            images = re.findall(r'<img src="([^"]*photo[^"]*)"', card)
            post['images'] = [img for img in images if img.startswith('http')]

            # 提取链接
            link_match = re.search(r'href="([^"]*weibo\.com[^"]*)"', card)
            if link_match:
                url = link_match.group(1)
                if not url.startswith('http'):
                    url = 'https:' + url
                post['url'] = url

            if post['content'] and post['author']:
                posts.append(post)

        return posts

    def _parse_mblog_json(self, json_str: str) -> List[Dict]:
        """解析移动端mblog JSON数据"""
        posts = []
        import json as json_module
        import re

        try:
            data = json_module.loads(json_str)
            if not isinstance(data, list):
                return posts

            for item in data:
                if not isinstance(item, dict):
                    continue

                mblog = item.get('mblog', {})
                if not mblog:
                    continue

                post = {
                    'content': '',
                    'author': '',
                    'created_at': '',
                    'repost_num': 0,
                    'comment_num': 0,
                    'like_num': 0,
                    'images': [],
                    'url': ''
                }

                # 提取作者
                user = mblog.get('user', {})
                post['author'] = user.get('screen_name', '')

                # 提取内容
                post['content'] = mblog.get('text', '')

                # 提取时间
                post['created_at'] = mblog.get('created_at', '')

                # 提取互动数据
                post['repost_num'] = mblog.get('reposts_count', 0)
                post['comment_num'] = mblog.get('comments_count', 0)
                post['like_num'] = mblog.get('attitudes_count', 0)

                # 提取图片
                pics = mblog.get('pics', [])
                post['images'] = [p.get('url', '') for p in pics if isinstance(p, dict)]

                # 提取URL
                mid = mblog.get('id', '')
                if mid:
                    post['url'] = f"https://weibo.com/{user.get('id', '')}/{mid}"

                if post['content'] and post['author']:
                    posts.append(post)

        except Exception as e:
            print(f"  JSON解析错误: {e}")

        return posts

    def _extract_from_dom(self, driver, debug: bool = False) -> List[Dict]:
        """从DOM中提取微博数据"""
        from selenium.webdriver.common.by import By

        posts = []

        try:
            # 方案1: 尝试从页面源码中提取预加载的 JSON 数据
            try:
                page_source = driver.page_source
                # 查找微博预加载数据
                json_matches = re.findall(r'"mblog[^"]*":\s*\{[^}]+\}', page_source)
                if json_matches:
                    print(f"  从预加载数据中发现 {len(json_matches)} 条微博")
            except:
                pass

            # 方案2: 尝试多种微博选择器 - 更精确
            selectors = [
                '[class*="woo-panel-item"]',      # 新版微博条目
                '[class*="feed-list"]',            # feed列表
                '[class*="mblog"]',                # mblog类
                '[class*="m-cell"]',              # 移动端cell
                '[class*="item-cur"]',            # 当前条目
                '.card',                           # 旧版卡片
            ]

            feed_items = []
            used_selector = None
            for sel in selectors:
                try:
                    items = driver.find_elements(By.CSS_SELECTOR, sel)
                    if items and len(items) > 0:
                        # 过滤太小的元素，并检查是否有实际文本内容
                        real_items = []
                        for item in items:
                            try:
                                height = item.size.get('height', 0)
                                if height > 80:  # 微博条目应该有足够高度
                                    text = item.text.strip()
                                    # 必须包含微博相关关键词
                                    if len(text) > 20 and any(k in text for k in ['转发', '评论', '赞', '微博', '超话']):
                                        real_items.append(item)
                            except:
                                continue
                        if real_items:
                            feed_items = real_items
                            used_selector = sel
                            print(f"  使用选择器: {sel}, 找到 {len(real_items)} 条")
                            break
                except:
                    continue

            # 如果还是没找到，使用宽泛搜索
            if not feed_items:
                try:
                    all_divs = driver.find_elements(By.CSS_SELECTOR, 'div[class*=""]')
                    for div in all_divs:
                        try:
                            text = div.text.strip()
                            if len(text) > 50 and '转发' in text:  # 包含转发/评论/赞的div
                                if div not in feed_items:
                                    feed_items.append(div)
                        except:
                            continue
                    if feed_items:
                        print(f"  宽泛搜索找到 {len(feed_items)} 条")
                        used_selector = "wide-search"
                except:
                    pass

            print(f"  找到 {len(feed_items)} 条微博...")

            # 调试模式：保存整个微博列表的HTML
            if debug or len(feed_items) == 0:
                debug_file = os.path.join('data', 'debug_page.html')
                os.makedirs('data', exist_ok=True)
                try:
                    page_html = driver.page_source
                    with open(debug_file, 'w', encoding='utf-8') as f:
                        f.write(page_html)
                    print(f"  [调试] 已保存页面HTML到: {debug_file}")
                    print(f"  [调试] 页面标题: {driver.title}")
                    print(f"  [调试] 当前URL: {driver.current_url}")
                except Exception as e:
                    print(f"  [调试] 保存HTML失败: {e}")

            for idx, item in enumerate(feed_items):
                try:
                    # 调试：保存第一条微博的HTML结构
                    if debug and idx == 0:
                        html = item.get_attribute('outerHTML')
                        debug_file = os.path.join('data', 'debug_weibo.html')
                        os.makedirs('data', exist_ok=True)
                        with open(debug_file, 'w', encoding='utf-8') as f:
                            f.write(html)
                        print(f"  [调试] 已保存第一条微博HTML到: {debug_file}")

                    # 提取内容 - 多种选择器，优先取innerHTML以防文本为空
                    content = ''
                    raw_html = ''
                    for cs in ['[class*="text"]', '[class*="content"]', '[class*="desc"]', '.txt', '.content']:
                        try:
                            elems = item.find_elements(By.CSS_SELECTOR, cs)
                            if elems:
                                raw_html = elems[0].get_attribute('innerHTML') or ''
                                content = re.sub(r'<[^>]+>', '', raw_html)
                                content = content.strip()
                                if content:
                                    break
                        except:
                            continue

                    # 提取作者
                    author = ''
                    for cs in ['[class*="name"]', '[class*="nick"]', '[class*="user"]', '.name', '.nick-name']:
                        try:
                            elems = item.find_elements(By.CSS_SELECTOR, cs)
                            if elems:
                                author = elems[0].text.strip()
                                if author:
                                    break
                        except:
                            continue

                    # 提取时间
                    time_str = ''
                    for cs in ['[class*="time"]', '[class*="date"]', '.time', '.from', '.WB_from']:
                        try:
                            elems = item.find_elements(By.CSS_SELECTOR, cs)
                            if elems:
                                time_str = elems[0].text.strip()
                                if time_str:
                                    break
                        except:
                            continue

                    # 提取互动数据 - 先触发悬停加载
                    repost_num = 0
                    comment_num = 0
                    like_num = 0

                    try:
                        # 鼠标悬停触发JS加载互动数据
                        from selenium.webdriver.common.action_chains import ActionChains
                        ActionChains(driver).move_to_element(item).perform()
                        time.sleep(0.3)

                        # 重新获取HTML
                        item_html = item.get_attribute('outerHTML') or ''

                        # 尝试多种模式匹配数字
                        # 模式1: 查找所有em标签中的数字
                        em_matches = re.findall(r'<em[^>]*>\s*(\d+)\s*</em>', item_html)
                        if em_matches:
                            # 通常顺序是转发、评论、点赞
                            for i, num_str in enumerate(em_matches[:3]):
                                num = int(num_str)
                                if i == 0:
                                    repost_num = num
                                elif i == 1:
                                    comment_num = num
                                elif i == 2:
                                    like_num = num

                        # 模式2: 查找包含"转发"、"评论"、"赞"附近的数字
                        for action_type in ['转发', '评论', '赞']:
                            pattern = rf'{action_type}\s*<[^>]*>\s*(\d+)|{action_type}\s*(\d+)'
                            match = re.search(pattern, item_html)
                            if match:
                                num = int(match.group(1) or match.group(2))
                                if action_type == '转发' and repost_num == 0:
                                    repost_num = num
                                elif action_type == '评论' and comment_num == 0:
                                    comment_num = num
                                elif action_type == '赞' and like_num == 0:
                                    like_num = num

                    except Exception as e:
                        pass

                    # 提取图片
                    images = []
                    for img_cs in ['img[src*="photo"]', '.WB_pic img', '[type="image"]']:
                        imgs = item.find_elements(By.CSS_SELECTOR, img_cs)
                        for img in imgs:
                            src = img.get_attribute('src') or img.get_attribute('lazy-src')
                            if src and src not in images:
                                images.append(src)

                    # 提取微博链接 - 多种方式
                    url = ''
                    data_mid = ''
                    # 方式0：直接从元素属性取data-mid（最可靠）
                    data_mid = item.get_attribute('data-mid') or item.get_attribute('mid') or ''
                    # 方式1：从a标签href中提取
                    for link_cs in ['a[href*="/weibo.com/"]', '.WB_text a[href*="weibo"]', 'a[node-type="feed_list_content"]']:
                        links = item.find_elements(By.CSS_SELECTOR, link_cs)
                        for link in links:
                            href = link.get_attribute('href')
                            if href and '/weibo.com/' in href:
                                path = href.split('/weibo.com/')[-1]
                                if path and path != '#':
                                    url = href if href.startswith('http') else 'https://weibo.com/' + path
                                    # 如果有URL但没有data_mid，从URL里取mid
                                    if not data_mid and len(path.split('/')) >= 2:
                                        data_mid = path.split('/')[-1]
                                    break
                        if url:
                            break
                    # 方式2：从data-mid等属性提取（兜底）
                    if not data_mid:
                        data_mid = item.get_attribute('data-mid') or item.get_attribute('mid') or ''
                    if not url and data_mid:
                        uid = item.get_attribute('data-uid') or item.get_attribute('uid') or ''
                        url = f"https://weibo.com/{uid}/{data_mid}"

                    # 清理后的内容（用于判断是否有效）
                    cleaned = clean_weibo_content(content)

                    # 严格过滤：有实际内容才保留
                    # 内容必须非空且长度>=2，排除纯符号/空白
                    has_real_content = len(cleaned) >= 2 and not re.fullmatch(r'[\s@#：:/.·～~]+', cleaned)
                    has_url = bool(url) and url != 'https://weibo.com//'

                    if has_real_content or (has_url and len(cleaned) >= 1):
                        posts.append({
                            'content': cleaned if has_real_content else '',
                            'author': author or '未知',
                            'created_at': self._parse_weibo_time(time_str),
                            'repost_num': repost_num,
                            'comment_num': comment_num,
                            'like_num': like_num,
                            'images': images,
                            'url': url if has_url else '',
                            'mid': data_mid,  # 保存mid用于去重
                        })
                except Exception as e:
                    continue

        except Exception as e:
            print(f"DOM提取出错: {e}")

        return posts

    def _clean_content(self, content: str) -> str:
        """清理微博内容"""
        if not content:
            return ''
        import re
        content = re.sub(r'\s+', ' ', content)
        return content.strip()

    def crawl_with_api(self, max_count: int = 50) -> List[Dict]:
        """使用API方式爬取超话数据（需要Cookie）"""
        posts = []
        containerid = None
        since_id = None

        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
            'Cookie': self._load_cookies(),
            'Referer': 'https://m.weibo.cn/',
            'Accept': 'application/json, text/plain, */*'
        }

        # 先获取超话containerid
        search_url = f"https://m.weibo.cn/api/container/getIndex?type=htag&containerid=100103type%3D1%26q%3D{self.super_topic_name}&title={self.super_topic_name}"
        try:
            resp = requests.get(search_url, headers=headers, timeout=10)
            print(f"搜索API状态码: {resp.status_code}")
            if resp.status_code != 200:
                print(f"响应内容: {resp.text[:500]}")
            else:
                print(f"响应内容前200字符: {resp.text[:200]}")
            data = resp.json()
            if data.get('data'):
                cards = data['data'].get('cards', [])
                for card in cards:
                    if card.get('card_type') == 11:
                        card_group = card.get('card_group', [])
                        for cg in card_group:
                            if cg.get('card_type') == 8:
                                containerid = cg.get('containerid', '')
                                break
        except Exception as e:
            print(f"获取超话ID失败: {e}")
            return posts

        if not containerid:
            # 尝试直接搜索
            containerid = f"100103type%3D1%26q%3D{self.super_topic_name}"

        # 分页获取数据
        page = 1
        while len(posts) < max_count:
            url = f"https://m.weibo.cn/api/container/getIndex?containerid={containerid}&page_type=1&page={page}"
            if since_id:
                url += f"&since_id={since_id}"

            try:
                resp = requests.get(url, headers=headers, timeout=10)
                data = resp.json()

                if not data.get('data') or not data['data'].get('cards'):
                    break

                cards = data['data']['cards']
                for card in cards:
                    if card.get('card_type') == 9:
                        mblog = card.get('mblog', {})

                        # 获取原始内容
                        raw_content = mblog.get('text', '')

                        # 获取原始时间
                        raw_time = mblog.get('created_at', '')

                        post = {
                            'content': clean_weibo_content(raw_content),
                            'author': mblog.get('user', {}).get('screen_name', ''),
                            'created_at': self._parse_weibo_time(raw_time),
                            'repost_num': mblog.get('reposts_count', 0),
                            'comment_num': mblog.get('comments_count', 0),
                            'like_num': mblog.get('attitudes_count', 0),
                            'images': [img['large']['url'] for img in mblog.get('pics', []) if img.get('large')],
                            'url': f"https://weibo.com/{mblog.get('user', {}).get('id', '')}/{mblog.get('bid', '')}"
                        }
                        posts.append(post)

                        if len(posts) >= max_count:
                            break

                # 更新since_id
                if data['data'].get('cardlistInfo', {}).get('since_id'):
                    since_id = data['data']['cardlistInfo']['since_id']
                else:
                    break

                page += 1
                time.sleep(1)

            except Exception as e:
                print(f"请求失败: {e}")
                break

    def crawl(self, max_count: int = 50, custom_url: str = None):
        """爬取超话数据

        Args:
            max_count: 最大爬取数量
            custom_url: 自定义URL（可选）
        """
        print(f"微博超话数据爬虫")
        print("=" * 50)

        if custom_url:
            self.set_url(custom_url)
        else:
            print("\n请输入微博链接:")
            url = input("  > ").strip()
            if url:
                self.set_url(url)

        print("\n正在使用浏览器方式爬取...")
        print("请在打开的浏览器中完成微博登录...")
        self.posts = self.crawl_with_browser(max_count)

        if self.posts:
            self._save_to_file()
            self._export_to_excel()
            print(f"\n爬取完成，共获取 {len(self.posts)} 条数据")
        else:
            print("\n爬取失败，请重试")

    def _save_to_file(self):
        """保存到JSON文件"""
        os.makedirs('data', exist_ok=True)

        existing = []
        if os.path.exists(self.SUPER_TOPIC_FILE):
            with open(self.SUPER_TOPIC_FILE, 'r', encoding='utf-8') as f:
                existing = json.load(f)

        # 去重（根据URL）
        existing_urls = {p.get('url') for p in existing}
        new_posts = [p for p in self.posts if p.get('url') not in existing_urls]

        all_posts = new_posts + existing

        with open(self.SUPER_TOPIC_FILE, 'w', encoding='utf-8') as f:
            json.dump(all_posts, f, ensure_ascii=False, indent=2)

        print(f"已保存: {self.SUPER_TOPIC_FILE}")

    def _export_to_excel(self):
        """导出为Excel"""
        os.makedirs('data', exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = os.path.join('data', f'weibo_supertopic_{timestamp}.xlsx')
        export_to_excel(self.posts, output_file)


def main():
    """主函数"""
    print("=" * 50)
    print("微博超话数据爬虫")
    print("=" * 50)
    print()

    # ========== 修改这里 ==========
    max_count = 100   # 改成你要爬取的数量
    # =============================

    crawler = WeiboSuperTopicCrawler("微博数据")

    # 链接方式
    url = input("请输入微博超话链接: ").strip()
    if not url:
        print("未输入链接，退出")
        return

    print("\n正在使用浏览器方式爬取...")
    print("请在打开的浏览器中完成微博登录...")
    crawler.set_url(url)
    crawler.posts = crawler.crawl_with_browser(max_count)

    print("\n数据统计:")
    print(f"  总帖子数: {len(crawler.posts)}")

    # 统计互动数据
    if crawler.posts:
        total_repost = sum(p.get('repost_num', 0) for p in crawler.posts)
        total_comment = sum(p.get('comment_num', 0) for p in crawler.posts)
        total_like = sum(p.get('like_num', 0) for p in crawler.posts)
        print(f"  总转发数: {total_repost}")
        print(f"  总评论数: {total_comment}")
        print(f"  总点赞数: {total_like}")

        # 导出数据
        print("\n正在保存数据...")
        crawler._save_to_file()
        crawler._export_to_excel()
        print("数据已保存!")


if __name__ == '__main__':
    main()
