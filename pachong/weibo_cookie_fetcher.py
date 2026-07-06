# -*- coding: utf-8 -*-
"""
微博Cookie自动获取工具
使用Selenium自动扫码登录微博并获取Cookie
"""

import json
import os
import time
from selenium import webdriver
from selenium.webdriver.edge.options import Options


def main():
    print("=" * 50)
    print("微博Cookie获取工具")
    print("=" * 50)

    # 设置浏览器 - 添加反检测配置
    options = Options()
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.add_argument('--window-size=800,700')
    options.add_argument('--disable-notifications')
    options.add_argument('--log-level=3')
    options.add_argument('--disable-logging')

    print("正在启动Edge浏览器...")
    driver = webdriver.Edge(options=options)

    # 移除webdriver属性
    driver.execute_cdp_cmd('Page.addScriptToEvaluateOnNewDocument', {
        'source': 'Object.defineProperty(navigator, "webdriver", {get: () => undefined})'
    })

    # 打开微博移动端登录页面（直接用移动站，与爬虫接口一致）
    print("正在打开微博移动端登录页面...")
    driver.get('https://m.weibo.cn/login')
    time.sleep(2)

    # 等待用户手动登录
    print("\n" + "=" * 50)
    print("请在浏览器中手动登录微博（使用手机验证码登录更稳定）")
    print("登录完成后，关闭窗口，然后按回车继续...")
    print("=" * 50)

    input()  # 等待用户按回车

    # 登录后访问主页确认Cookie完整
    print("\n正在访问主页确认Cookie...")
    driver.get('https://m.weibo.cn/')
    time.sleep(3)

    # 获取Cookie
    print("\n正在获取Cookie...")
    cookies = driver.get_cookies()

    # 保存完整Cookie信息
    os.makedirs('data', exist_ok=True)
    cookie_file = 'data/weibo_cookies.json'

    # 保存为可复用的格式（包含完整信息）
    cookie_data = {
        'cookies': cookies,
        'domain': '.m.weibo.cn',
        'timestamp': int(time.time())
    }

    with open(cookie_file, 'w', encoding='utf-8') as f:
        json.dump(cookie_data, f, ensure_ascii=False, indent=2)
    print(f"\n成功获取 {len(cookies)} 个Cookie")
    print(f"Cookie已保存到: {cookie_file}")

    # 关闭浏览器
    driver.quit()
    print("\n完成！")


if __name__ == '__main__':
    main()



