# -*- coding: utf-8 -*-
"""
百度贴吧爬虫 - Selenium版本
需要安装: pip install selenium
"""

import json
import time
import random
import os
import re
import hashlib
from datetime import datetime
from typing import List, Dict

try:
    from selenium import webdriver
    from selenium.webdriver.edge.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.edge.service import Service
except ImportError:
    print("请先安装 selenium: pip install selenium")
    exit(1)


class TiebaCrawler:
    """贴吧爬虫"""

    MIN_DELAY = 2
    MAX_DELAY = 4
    DATA_DIR = 'data'
    POSTS_FILE = os.path.join(DATA_DIR, 'tieba_posts.json')

    def __init__(self, forum_name: str):
        self.forum_name = forum_name
        self.forum_code = self._encode_forum_name(forum_name)
        self.driver = None

    def _encode_forum_name(self, name: str) -> str:
        import urllib.parse
        return urllib.parse.quote(name)

    def _random_delay(self):
        delay = random.uniform(self.MIN_DELAY, self.MAX_DELAY)
        print(f"    等待 {delay:.1f} 秒...")
        time.sleep(delay)

    def _generate_id(self, tid: str) -> str:
        return hashlib.md5(tid.encode()).hexdigest()[:16]

    def _init_driver(self):
        if self.driver:
            return

        options = Options()
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument('--accept-lang=zh-CN,zh')
        options.add_argument('--window-size=1920,1080')
        options.add_argument('--disable-gpu')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-extensions')
        options.add_argument('--disable-webrtc')
        options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36 Edg/120.0.0.0')

        # Selenium 4.6+ 内置驱动管理器，会自动下载匹配的驱动
        self.driver = webdriver.Edge(options=options)

        self.driver.execute_cdp_cmd('Page.addScriptToEvaluateOnNewDocument', {
            'source': '''
                Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
                Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3]});
                Object.defineProperty(navigator, 'languages', {get: () => ['zh-CN', 'zh']});
            '''
        })

    def _wait_for_element(self, selector, timeout=10):
        """等待元素出现"""
        try:
            WebDriverWait(self.driver, timeout).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, selector))
            )
            return True
        except:
            return False

    def _scroll_page(self, times=3):
        """滚动页面"""
        for _ in range(times):
            self.driver.execute_script("window.scrollBy(0, 500);")
            time.sleep(0.3)
        self.driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(0.5)

    def _check_verification(self) -> bool:
        """检测验证"""
        try:
            title = self.driver.title
            if '验证' in title or '安全验证' in title:
                return True
            page_text = self.driver.page_source
            if '百度安全验证' in page_text or 'captcha' in page_text.lower():
                return True
            return False
        except:
            return False

    def _wait_manual_verify(self):
        """等待手动验证"""
        print("\n" + "=" * 50)
        print("检测到验证，请在浏览器中完成验证")
        print("完成后按回车继续...")
        print("=" * 50)
        input()
        time.sleep(2)

    def _clean_text(self, text: str) -> str:
        if not text:
            return ''
        text = re.sub(r'\s+', ' ', text)
        return text.strip()

    def _clean_title(self, title: str) -> tuple:
        """清理标题，返回 (清理后的标题, 作者名)"""
        author = ''

        if not title:
            return title, author

        # 提取作者名 - 格式: "用户名 回复于XX分钟前" 或 "用户名 园区 回复于..."
        author_match = re.match(r'^([\u4e00-\u9fa5a-zA-Z0-9_]{2,15})\s*(?:[\u4e00-\u9fa5]{2,4}园)?\s*回复于\d+', title)
        if author_match:
            author = author_match.group(1)

        # 移除"回复于XX分钟前/小时前/天前"等前缀
        title = re.sub(r'^.*?回复于\d+[分钟小时天月年前]+\s*', '', title)
        title = re.sub(r'^(贴吧SVIP|贴吧成长等级)\s*', '', title)
        # 移除"园区"后缀
        title = re.sub(r'[\u4e00-\u9fa5]{2,4}园\s*$', '', title)

        return self._clean_text(title), author

    def crawl_forum_list(self, page: int = 1) -> List[Dict]:
        """爬取帖子列表"""
        pn = (page - 1) * 50
        url = f"https://tieba.baidu.com/f?kw={self.forum_code}&pn={pn}"

        print(f"打开: {url}")
        self.driver.get(url)

        # 等待页面加载
        time.sleep(3)
        self._scroll_page()

        # 检查验证
        if self._check_verification():
            self._wait_manual_verify()

        posts = []
        html = self.driver.page_source

        # 尝试从JSON提取
        try:
            # 查找包含thread_list的script
            match = re.search(r'var\s+forumConfig\s*=\s*(\{.*?\})\s*;', html, re.DOTALL)
            if match:
                try:
                    config = json.loads(match.group(1))
                    if 'thread_list' in config:
                        for t in config['thread_list']:
                            tid = str(t.get('id', ''))
                            title = t.get('title', '') or t.get('thread_title', '') or ''
                            author = ''
                            if isinstance(t.get('author'), dict):
                                author = t['author'].get('user_name', '')
                            else:
                                author = t.get('author_name', '') or t.get('author', '')

                            # 如果JSON中没有作者，从标题提取
                            if not author:
                                clean_title, author = self._clean_title(title)
                            else:
                                clean_title = self._clean_title(title)

                            reply_num = int(t.get('reply_num', 0) or 0)

                            if tid and title:
                                posts.append({
                                    'tid': tid,
                                    'title': clean_title[:200],
                                    'author': author,
                                    'reply_num': reply_num,
                                    'url': f"https://tieba.baidu.com/p/{tid}"
                                })
                except json.JSONDecodeError:
                    pass
        except:
            pass

        # DOM备选方案
        if not posts:
            links = self.driver.find_elements(By.CSS_SELECTOR, "a[href*='/p/']")
            for link in links:
                try:
                    href = link.get_attribute('href')
                    title = link.text.strip()
                    if href and title and len(title) > 5:
                        tid_match = re.search(r'/p/(\d+)', href)
                        if tid_match:
                            clean_title, author = self._clean_title(title)
                            posts.append({
                                'tid': tid_match.group(1),
                                'title': clean_title[:200],
                                'author': author,
                                'reply_num': 0,
                                'url': href.split('?')[0]
                            })
                except:
                    pass

        # 去重
        seen = set()
        unique = []
        for p in posts:
            if p['tid'] not in seen:
                seen.add(p['tid'])
                unique.append(p)
        posts = unique

        print(f"    提取到 {len(posts)} 个帖子")
        return posts[:50]

    def crawl_post_detail(self, url: str) -> Dict:
        """爬取详情页"""
        print(f"    请求详情: {url}")
        self.driver.get(url)

        # 等待页面加载
        time.sleep(3)
        self._scroll_page()

        if self._check_verification():
            self._wait_manual_verify()

        detail = {
            'title': '',
            'content': '',
            'author': '',
            'created_at': '',
            'ip_location': '',
            'like_num': 0,
            'reply_num': 0,
            'collect_num': 0,
            'share_num': 0,
        }

        html = self.driver.page_source

        # 尝试从JSON提取 - 多种数据格式
        json_patterns = [
            # 格式1: var pageData = {...}
            r'var\s+pageData\s*=\s*(\{.*?\})\s*</script>',
            # 格式2: window.__INITIAL_STATE__
            r'window\.__INITIAL_STATE__\s*=\s*(\{.*?\}\s*)\s*;',
            # 格式3: 直接在script中的JSON对象
            r'<script[^>]*>\s*(\{[^<]*\})\s*</script>',
        ]

        for pattern in json_patterns:
            matches = re.findall(pattern, html, re.DOTALL)
            for match in matches:
                try:
                    data = json.loads(match)
                    self._extract_from_json(data, detail)
                    break
                except:
                    # 尝试提取单个字段
                    pass

        # 直接正则提取各种字段
        # 作者
        if not detail['author']:
            for p in [r'"author_name"\s*:\s*"([^"]+)"', r'"user_name"\s*:\s*"([^"]+)"']:
                m = re.search(p, html)
                if m:
                    detail['author'] = m.group(1)
                    break

        # 标题
        if not detail['title']:
            m = re.search(r'"title"\s*:\s*"([^"]{3,300})"', html)
            if m:
                detail['title'] = m.group(1)

        # 时间
        if not detail['created_at']:
            for p in [r'"time"\s*:\s*"([^"]+)"', r'"create_time"\s*:\s*"([^"]+)"', r'"first_post_time"\s*:\s*"([^"]+)"']:
                m = re.search(p, html)
                if m:
                    detail['created_at'] = m.group(1)[:10]
                    break

        # IP归属地
        if not detail['ip_location']:
            for p in [r'"ip_location_name"\s*:\s*"([^"]+)"', r'"locate_string"\s*:\s*"([^"]+)"', r'"ip\s*:\s*"([^"]+)"']:
                m = re.search(p, html)
                if m:
                    detail['ip_location'] = m.group(1)
                    break

        # 点赞数
        if detail['like_num'] == 0:
            for p in [r'"agree_num"\s*:\s*(\d+)', r'"support_num"\s*:\s*(\d+)', r'"like_num"\s*:\s*(\d+)']:
                m = re.search(p, html)
                if m:
                    detail['like_num'] = int(m.group(1))
                    break

        # 回复数
        if detail['reply_num'] == 0:
            for p in [r'"comment_num"\s*:\s*(\d+)', r'"reply_num"\s*:\s*(\d+)', r'"post_num"\s*:\s*(\d+)']:
                m = re.search(p, html)
                if m:
                    detail['reply_num'] = int(m.group(1))
                    break

        # 收藏数
        for p in [r'"collect_num"\s*:\s*(\d+)', r'"store_num"\s*:\s*(\d+)']:
            m = re.search(p, html)
            if m:
                detail['collect_num'] = int(m.group(1))
                break

        # 转发数
        for p in [r'"share_num"\s*:\s*(\d+)', r'"forward_num"\s*:\s*(\d+)']:
            m = re.search(p, html)
            if m:
                detail['share_num'] = int(m.group(1))
                break

        # 从DOM提取内容 - 多种选择器
        if not detail['content']:
            selectors = [
                ".d_post_content",
                ".p_post_content",
                ".content",
                "[class*='content']",
                "#j_post_content",
                ".post_bodya",
            ]
            for selector in selectors:
                try:
                    elems = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    for elem in elems:
                        text = elem.text.strip()
                        # 过滤掉太短的内容和纯数字
                        if len(text) > 20 and not text.isdigit():
                            detail['content'] = self._clean_text(text)
                            break
                    if detail['content']:
                        break
                except:
                    
                    pass

        # 如果还是空的，尝试获取第一个段落的文字
        if not detail['content']:
            try:
                all_text = self.driver.find_element(By.TAG_NAME, "body").text
                # 找到正文部分（通常在"楼"或"发表"之后）
                match = re.search(r'(?:发表[于]?\s*|\d+楼[：:]\s*)(.{50,500})', all_text)
                if match:
                    detail['content'] = self._clean_text(match.group(1))
            except:
                pass

        return detail

    def _extract_from_json(self, data, detail):
        """从JSON对象提取数据"""
        if isinstance(data, dict):
            # 递归检查嵌套结构
            if 'author_name' in data and not detail['author']:
                detail['author'] = data['author_name']
            elif 'user_name' in data and not detail['author']:
                detail['author'] = data['user_name']

            if 'title' in data and not detail['title']:
                detail['title'] = data['title']

            if 'time' in data and not detail['created_at']:
                detail['created_at'] = str(data['time'])[:10]
            elif 'create_time' in data and not detail['created_at']:
                detail['created_at'] = str(data['create_time'])[:10]

            if 'ip_location_name' in data and not detail['ip_location']:
                detail['ip_location'] = data['ip_location_name']

            if 'agree_num' in data and detail['like_num'] == 0:
                detail['like_num'] = int(data['agree_num'] or 0)
            elif 'support_num' in data and detail['like_num'] == 0:
                detail['like_num'] = int(data['support_num'] or 0)

            if 'comment_num' in data and detail['reply_num'] == 0:
                detail['reply_num'] = int(data['comment_num'] or 0)
            elif 'reply_num' in data and detail['reply_num'] == 0:
                detail['reply_num'] = int(data['reply_num'] or 0)

            if 'content' in data and not detail['content']:
                detail['content'] = data['content']
            elif 'text' in data and not detail['content']:
                detail['content'] = data['text']

            # 递归处理嵌套
            for key in ['post', 'thread', 'forum', 'author', 'common', 'resource']:
                if key in data and isinstance(data[key], dict):
                    self._extract_from_json(data[key], detail)
        elif isinstance(data, list):
            for item in data:
                self._extract_from_json(item, detail)

    def crawl(self, max_pages: int = 5) -> List[Dict]:
        """爬取"""
        print("=" * 50)
        print(f"贴吧爬虫 - {self.forum_name}")
        print("=" * 50)

        all_posts = []
        seen_tids = set()

        try:
            self._init_driver()

            for page in range(1, max_pages + 1):
                print(f"\n--- 第 {page} 页 ---")

                posts = self.crawl_forum_list(page)
                if not posts:
                    print("  无数据")
                    continue

                for post in posts:
                    if post['tid'] in seen_tids:
                        continue
                    seen_tids.add(post['tid'])

                    detail = self.crawl_post_detail(post['url'])

                    full_post = {
                        'tid': self._generate_id(post['tid']),
                        'raw_tid': post['tid'],
                        'title': post['title'] or self._clean_title(detail.get('title', '')),
                        'author': post['author'] or detail.get('author', ''),
                        'content': detail.get('content', ''),
                        'created_at': detail.get('created_at', ''),
                        'ip_location': detail.get('ip_location', ''),
                        'reply_num': post['reply_num'] or detail.get('reply_num', 0),
                        'like_num': detail.get('like_num', 0),
                        'collect_num': detail.get('collect_num', 0),
                        'share_num': detail.get('share_num', 0),
                        'url': post['url'],
                        'comments': [],
                        'crawled_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    }

                    all_posts.append(full_post)
                    author_show = full_post['author'] or '未知'
                    like = full_post['like_num']
                    print(f"    [OK] {full_post['title'][:20]}... | {author_show} | 赞:{like} 回复:{full_post['reply_num']}")

                    self._random_delay()

                if page < max_pages:
                    self._random_delay()

        except Exception as e:
            print(f"错误: {e}")
            import traceback
            traceback.print_exc()
        finally:
            if self.driver:
                self.driver.quit()
                self.driver = None

        if all_posts:
            self._save_results(all_posts)

        print(f"\n爬取完成! 共 {len(all_posts)} 条")
        return all_posts

    def _save_results(self, posts: List[Dict]):
        """保存"""
        os.makedirs(self.DATA_DIR, exist_ok=True)

        existing = []
        if os.path.exists(self.POSTS_FILE):
            try:
                with open(self.POSTS_FILE, 'r', encoding='utf-8') as f:
                    existing = json.load(f)
            except:
                pass

        seen = set(p['tid'] for p in existing)
        new_posts = [p for p in posts if p['tid'] not in seen]
        all_posts = new_posts + existing

        with open(self.POSTS_FILE, 'w', encoding='utf-8') as f:
            json.dump(all_posts, f, ensure_ascii=False, indent=2)

        print(f"\n已保存: {self.POSTS_FILE}")


def main():
    """主函数"""
    crawler = TiebaCrawler("清华大学")
    crawler.crawl(max_pages=1000)


if __name__ == '__main__':
    main()
