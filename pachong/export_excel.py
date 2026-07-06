# -*- coding: utf-8 -*-
"""
贴吧数据导出工具
功能：将 JSON 数据导出为 Excel
"""

import json
import os
import re
from datetime import datetime


def clean_content(content: str) -> str:
    """清理帖子内容"""
    if not content:
        return ''

    main_content_match = re.search(
        r'关注\s+(.+?)\s*全部回复',
        content,
        re.DOTALL
    )

    if main_content_match:
        content = main_content_match.group(1).strip()

        parts = content.split()
        if not parts:
            content = ''
        else:
            end_idx = len(parts)
            for i in range(len(parts) - 1, -1, -1):
                p = parts[i]
                if p.isdigit():
                    continue
                elif p in ('转发', '回复', '收藏', '点赞'):
                    has_stats_after = False
                    for j in range(i+1, len(parts)):
                        if parts[j] in ('转发', '回复', '收藏', '点赞'):
                            has_stats_after = True
                            break
                        elif parts[j].isdigit():
                            has_stats_after = True
                            break
                        else:
                            break
                    if has_stats_after:
                        continue
                    elif i == len(parts) - 1:
                        continue
                    else:
                        end_idx = i + 1
                        break
                else:
                    if i < len(parts) - 1:
                        rest = parts[i+1:]
                        stat_count = 0
                        j = 0
                        while j < len(rest):
                            if rest[j] in ('转发', '回复', '收藏', '点赞'):
                                if j+1 < len(rest) and rest[j+1].isdigit():
                                    stat_count += 2
                                    j += 2
                                else:
                                    stat_count += 1
                                    j += 1
                            elif rest[j].isdigit():
                                stat_count += 1
                                j += 1
                            else:
                                break
                        if stat_count > 0:
                            end_idx = i + 1
                            break
                    end_idx = i + 1
                    break

            content = ' '.join(parts[:end_idx])

    else:
        content = re.sub(r'^.+?关注\s+', '', content, count=1, flags=re.DOTALL)
        content = re.sub(r'\s+全部回复.*$', '', content)

    content = re.sub(r'\s*第\d+楼\s+[\S]+.*?(?=第\d+楼|广告|百度版权|$)', '', content, flags=re.DOTALL)

    noise_patterns = [
        r'首页\s*我的\s*大家都在逛.*?(?=关注)',
        r'关注\s*\d+\.?\d*[W万]',
        r'本吧是.*?贴吧',
        r'自强不息，厚德载物',
        r'百度版权声明.*?举报电话',
        r'贴吧协议.*?举报电话',
        r'信息网络传播视听节目许可证',
        r'建吧日期.*?',
        r'清华大学\s*吧\s*关注.*?去看看',
        r'本吧热议话题.*?去看看',
        r'进吧看看',
        r'只看楼主.*?正序.*?倒序',
        r'正序\s*倒序',
        r'热门\s*正序\s*倒序',
        r'发贴\s*千百度\s*文明第一步',
        r'贴吧成长等级.*?本吧头衔',
        r'展开\s*\d+\s*条回复',
        r'已加载全部评论',
        r'广告.*?随便爆',
        r'奇迹MU.*?广告',
        r'别让楼主寂寞太久哦\s*~?',
        r'\d+回复\s*$',
        r'\d+W贴子\d+W关注',
        r'——\s*清华大学\s*吧',
        r'建吧日期.*',
        r'(?:^|\s)(转发|回复|点赞|收藏)(?:\s+(?=转发|回复|点赞|收藏)|\s*$|\s+(?=\d+\s*全部回复))',
    ]

    for pattern in noise_patterns:
        content = re.sub(pattern, ' ', content, flags=re.DOTALL)

    content = re.sub(r'\s+', ' ', content)
    content = content.strip()

    if len(content) > 2000:
        content = content[:2000] + '...'

    return content


def extract_post_stats(content: str) -> dict:
    """从内容中提取帖子统计数据"""
    stats = {
        'created_at': '',
        'ip_location': '',
        'reply_num': 0,
        'like_num': 0,
        'collect_num': 0,
        'share_num': 0,
    }

    if not content:
        return stats

    # 提取日期和IP
    date_ip_pattern = re.search(
        r'(?:[\u4e00-\u9fa5a-zA-Z0-9_]{2,15}\s+)?'
        r'(?P<date>20\d{2}[-/]\d{1,2}[-/]\d{1,2}|0\d{1}[-/]\d{1,2})'
        r'\s+(?P<ip_location>[\u4e00-\u9fa5]{2,6}(?:省|市|自治区)?)'
        r'\s+关注',
        content
    )
    if not date_ip_pattern:
        date_ip_pattern = re.search(
            r'(?P<author>[\u4e00-\u9fa5a-zA-Z0-9_]{2,15})\s+'
            r'(?P<date>\d{1,2}[-/]\d{1,2})\s+'
            r'(?P<ip_location>[\u4e00-\u9fa5]{2,6}(?:省|市|自治区)?)'
            r'\s+关注',
            content
        )

    if date_ip_pattern:
        date_str = date_ip_pattern.group('date')
        stats['ip_location'] = date_ip_pattern.group('ip_location')

        if '-' in date_str:
            parts = date_str.split('-')
            if len(parts[0]) == 4:
                stats['created_at'] = date_str
            else:
                stats['created_at'] = f"2026-{parts[0]}-{parts[1]}"

    # 提取全部回复数
    reply_match = re.search(r'全部回复\s*\((\d+)\)', content)
    if reply_match:
        stats['reply_num'] = int(reply_match.group(1))

    # 在"全部回复"之前的区域查找帖子统计数字
    # 格式: 帖子内容 -> 转发 -> 回复 -> 点赞 -> 收藏 -> 全部回复
    # 或者: 帖子内容 -> 数字 -> 数字 -> 数字 -> 全部回复
    all_reply_match = re.search(r'全部回复', content)
    if all_reply_match:
        before_all_reply = content[:all_reply_match.start()]

        # 找最后几个连续的数字（紧跟在内容后面）
        # 先去掉"关注"之后的部分
        if '关注' in before_all_reply:
            after_focus = before_all_reply.split('关注')[-1]
            # 在关注后面找数字序列
            nums = re.findall(r'(?<!\w)(\d+(?:\.\d+)?[W万]?)(?!\d)', after_focus)

            def parse_num(s):
                # 跳过日期格式（如 2025.12）或版本号
                if re.match(r'^\d{4}[.-]\d{1,2}$', s):
                    return 0
                if s.endswith(('W', '万')):
                    return int(float(s[:-1]) * 10000)
                try:
                    return int(float(s))
                except:
                    return 0

            if len(nums) >= 4:
                stats['share_num'] = parse_num(nums[-4])
                stats['reply_num'] = parse_num(nums[-3])
                stats['like_num'] = parse_num(nums[-2])
                stats['collect_num'] = parse_num(nums[-1])
            elif len(nums) == 3:
                stats['reply_num'] = parse_num(nums[-3])
                stats['like_num'] = parse_num(nums[-2])
                stats['collect_num'] = parse_num(nums[-1])
            elif len(nums) == 2:
                stats['reply_num'] = parse_num(nums[-2])
                stats['like_num'] = parse_num(nums[-1])
            elif len(nums) == 1:
                stats['reply_num'] = parse_num(nums[-1])

    return stats


def clean_title(title: str) -> str:
    """清理标题"""
    if not title:
        return ''

    for p in [
        r'^(贴吧SVIP|贴吧成长等级)\s*',
        r'^.*?回复于\d+[分钟小时天月年前]+\s*',
        r'^[\u4e00-\u9fa5]{2,4}园\s*',
        r'^[a-zA-Z0-9_]{3,20}\s+',
    ]:
        title = re.sub(p, '', title)

    return title.strip()


def export_to_excel(data: list, output_file: str):
    """导出为Excel"""
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "贴吧数据"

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

    headers = ["序号", "标题", "作者", "内容", "发布时间", "IP属地",
               "回复数", "点赞数", "收藏数", "分享数", "链接", "评论数", "爬取时间"]

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    for row_idx, post in enumerate(data, 2):
        content = clean_content(post.get('content', ''))
        stats = extract_post_stats(post.get('content', ''))

        created_at = stats.get('created_at', '') or post.get('created_at', '')
        ip_location = stats.get('ip_location', '') or post.get('ip_location', '')
        reply_num = stats.get('reply_num', 0) or post.get('reply_num', 0)
        like_num = stats.get('like_num', 0) or post.get('like_num', 0)
        collect_num = stats.get('collect_num', 0) or post.get('collect_num', 0)
        share_num = stats.get('share_num', 0) or post.get('share_num', 0)

        ws.cell(row=row_idx, column=1, value=row_idx - 1)
        ws.cell(row=row_idx, column=2, value=clean_title(post.get('title', '')))
        ws.cell(row=row_idx, column=3, value=post.get('author', '未知') or '未知')
        ws.cell(row=row_idx, column=4, value=content)
        ws.cell(row=row_idx, column=5, value=created_at)
        ws.cell(row=row_idx, column=6, value=ip_location)
        ws.cell(row=row_idx, column=7, value=reply_num)
        ws.cell(row=row_idx, column=8, value=like_num)
        ws.cell(row=row_idx, column=9, value=collect_num)
        ws.cell(row=row_idx, column=10, value=share_num)
        ws.cell(row=row_idx, column=11, value=post.get('url', ''))
        ws.cell(row=row_idx, column=12, value=reply_num)  # 评论数用回复数
        ws.cell(row=row_idx, column=13, value=post.get('crawled_at', ''))

        for col in range(1, 14):
            cell = ws.cell(row=row_idx, column=col)
            cell.alignment = cell_align
            cell.border = thin_border

    widths = [6, 50, 15, 80, 12, 10, 8, 8, 8, 8, 50, 8, 20]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[1].height = 25
    for row_idx in range(2, len(data) + 2):
        ws.row_dimensions[row_idx].height = 60

    wb.save(output_file)
    print(f"Excel 已保存: {output_file}")


def main():
    print("=" * 50)
    print("贴吧数据导出工具")
    print("=" * 50)

    json_file = os.path.join('data', 'tieba_posts.json')

    if not os.path.exists(json_file):
        print(f"文件不存在: {json_file}")
        return

    with open(json_file, 'r', encoding='utf-8') as f:
        data = json.load(f)

    print(f"已加载 {len(data)} 条帖子")

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = os.path.join('data', f'tieba_export_{timestamp}.xlsx')

    export_to_excel(data, output_file)

    print("\n数据统计:")
    print(f"  总帖子数: {len(data)}")


if __name__ == '__main__':
    main()
