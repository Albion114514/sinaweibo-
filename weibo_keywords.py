#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
微博关键词爬虫（整合评论功能）
功能：输入关键词，搜索相关微博并保存为CSV、JSON、XLSX文件，包含评论数据
"""

import re
import time
import random
import json
import csv
import logging
import sys
import os
from datetime import datetime, timedelta
from typing import Dict, List, Any, Optional

import requests
import openpyxl  # 用于处理xlsx文件
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)]
)
logger = logging.getLogger(__name__)


class WeiboCrawler:
    BASE_URL = "https://m.weibo.cn"

    def __init__(self):
        self.session = requests.Session()
        self._setup_session()
        self._setup_retry_strategy()

        # 爬虫配置
        self.request_delay = [3, 6]  # 随机延迟范围(秒)
        self.timeout = 20
        self.max_pages = 5  # 默认最大页数
        self.max_comment_pages = 3  # 评论最大页数（从配置中读取）
        self.crawl_comments = True  # 是否爬取评论

    def _setup_session(self):
        """设置会话"""
        # 配置重试策略
        retry_strategy = Retry(
            total=3,
            status_forcelist=[429, 500, 502, 503, 504],
            allowed_methods=["GET"],
            backoff_factor=1
        )
        adapter = HTTPAdapter(max_retries=retry_strategy)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

        # 设置请求头
        headers = {
            "User-Agent": "Mozilla/5.0 (iPhone; CPU iPhone OS 15_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/15.0 Mobile/15E148 Safari/604.1",
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
            "Accept-Encoding": "gzip, deflate, br",
            "Referer": "https://m.weibo.cn/search?containerid=100103type%3D1%26q%3D%E5%BE%AE%E5%8D%9A",
            "X-Requested-With": "XMLHttpRequest",
            "Connection": "keep-alive",
            "Sec-Fetch-Dest": "empty",
            "Sec-Fetch-Mode": "cors",
            "Sec-Fetch-Site": "same-origin"
        }
        self.session.headers.update(headers)

        # 设置Cookie
        self.session.cookies.update({
            'SUB': '_2A25IUUZ5DeRhGeFG6VQX9CzJwz2IHXVqBp5HrDV8PUNbmtANLWbEkW9NQxTGwjXvH7YyP-Jv9_sL0Y9L7-2mTkGc'
        })

    def _setup_retry_strategy(self):
        """设置重试策略"""
        pass  # 已经在_setup_session中配置

    @staticmethod
    def parse_time(time_str: str) -> int:
        """解析时间字符串为时间戳"""
        try:
            now = datetime.now()
            if "刚刚" in time_str:
                return int(now.timestamp())
            minute_match = re.search(r"(\d+)\s*分钟前", time_str)
            if minute_match:
                return int((now - timedelta(minutes=int(minute_match.group(1)))).timestamp())
            hour_match = re.search(r"(\d+)\s*小时前", time_str)
            if hour_match:
                return int((now - timedelta(hours=int(hour_match.group(1)))).timestamp())
            yesterday_match = re.search(r"昨天\s*(\d{1,2}):(\d{1,2})", time_str)
            if yesterday_match:
                hour, minute = map(int, yesterday_match.groups())
                yesterday = now - timedelta(days=1)
                return int(yesterday.replace(hour=hour, minute=minute, second=0, microsecond=0).timestamp())

            # 尝试标准格式
            for fmt in ("%Y-%m-%d %H:%M", "%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%a %b %d %H:%M:%S %z %Y"):
                try:
                    dt = datetime.strptime(time_str, fmt)
                    if dt.year == 1900:  # 如果没有年份信息，使用当前年份
                        dt = dt.replace(year=now.year)
                    return int(dt.timestamp())
                except:
                    continue
            return int(now.timestamp())
        except:
            return int(time.time())

    def search_weibo(self, keyword: str, max_pages: Optional[int] = None) -> List[Dict[str, Any]]:
        """搜索关键词相关的微博"""
        max_pages = max_pages or self.max_pages
        results = []

        for page in range(1, max_pages + 1):
            logger.info(f"搜索关键词: {keyword}, 第 {page}/{max_pages} 页")

            try:
                # 使用更简单的API接口
                url = f"{self.BASE_URL}/api/container/getIndex"
                params = {
                    "containerid": f"100103type=1&q={keyword}",
                    "page_type": "searchall",
                    "page": page,
                    "count": 10  # 每页数量
                }

                # 添加随机延迟
                delay = random.uniform(*self.request_delay)
                time.sleep(delay)

                response = self.session.get(url, params=params, timeout=self.timeout)

                if response.status_code == 432:
                    logger.warning(f"触发反爬机制 (432)，等待后重试...")
                    time.sleep(10)
                    continue
                elif response.status_code != 200:
                    logger.warning(f"请求失败，状态码: {response.status_code}")
                    break

                data = response.json()
                if data.get("ok") != 1:
                    logger.warning(f"接口返回错误: {data.get('msg', '未知错误')}")
                    # 检查是否有数据
                    if not data.get("data", {}).get("cards"):
                        break
                    # 继续处理，即使ok不为1

                cards = data.get("data", {}).get("cards", [])
                if not cards:
                    logger.info("该页无数据，停止搜索")
                    break

                page_results = 0
                for card in cards:
                    if card.get("card_type") != 9:  # 9 是微博内容类型
                        continue

                    mblog = card.get("mblog", {})
                    weibo_id = mblog.get("id")
                    if not weibo_id:
                        continue

                    # 解析微博内容
                    text = re.sub(r"<[^>]+>", "", mblog.get("text", ""))  # 去除HTML标签

                    # 解析图片
                    pics = []
                    pic_infos = mblog.get("pic_infos", {})
                    for info in pic_infos.values():
                        if "url" in info:
                            pics.append(info["url"])

                    # 解析用户信息
                    user = mblog.get("user", {})

                    weibo_data = {
                        "关键词": keyword,
                        "微博ID": weibo_id,
                        "微博内容": text,
                        "图片链接": ", ".join(pics) if pics else "",
                        "发布时间": mblog.get("created_at", ""),
                        "时间戳": self.parse_time(mblog.get("created_at", "")),
                        "用户名": user.get("screen_name", ""),
                        "用户ID": user.get("id", ""),
                        "转发数": mblog.get("reposts_count", 0),
                        "评论数": mblog.get("comments_count", 0),
                        "点赞数": mblog.get("attitudes_count", 0),
                        "来源": mblog.get("source", "")
                    }

                    # 爬取评论（如果启用）
                    if self.crawl_comments and weibo_data["评论数"] > 0 and weibo_data["评论数"] < 100:  # 限制评论数避免过多请求
                        try:
                            comments = self.get_comments(weibo_id, text)
                            weibo_data["评论数据"] = comments
                            logger.info(f"    获取到 {len(comments)} 条评论")
                        except Exception as e:
                            logger.warning(f"获取评论失败: {str(e)}")
                            weibo_data["评论数据"] = []
                    else:
                        weibo_data["评论数据"] = []

                    results.append(weibo_data)
                    page_results += 1

                logger.info(f"第 {page} 页获取到 {page_results} 条微博")

                if page_results == 0:
                    logger.info("该页无有效微博数据，停止搜索")
                    break

            except requests.exceptions.RequestException as e:
                logger.error(f"网络请求出错: {str(e)}")
                break
            except Exception as e:
                logger.error(f"搜索出错: {str(e)}")
                break

        return results

    def get_comments(self, weibo_id: str, weibo_content: str) -> List[Dict[str, Any]]:
        """获取微博评论"""
        comments = []
        max_id = None

        for page in range(1, self.max_comment_pages + 1):
            try:
                url = f"{self.BASE_URL}/comments/hotflow"
                params = {
                    "id": weibo_id,
                    "mid": weibo_id,
                    "max_id_type": 0
                }
                if max_id:
                    params["max_id"] = max_id

                # 评论请求延迟
                time.sleep(random.uniform(2, 4))

                response = self.session.get(url, params=params, timeout=self.timeout)

                if response.status_code != 200:
                    logger.warning(f"评论请求失败，状态码: {response.status_code}")
                    break

                data = response.json()
                if data.get("ok") != 1:
                    break

                comment_data = data.get("data", {})
                comment_list = comment_data.get("data", [])

                for comment in comment_list:
                    # 清理评论内容
                    comment_text = re.sub(r"<[^>]+>", "", comment.get("text", ""))

                    comments.append({
                        "评论ID": comment.get("id", ""),
                        "评论内容": comment_text,
                        "评论用户": comment.get("user", {}).get("screen_name", ""),
                        "评论时间": comment.get("created_at", ""),
                        "评论时间戳": self.parse_time(comment.get("created_at", "")),
                        "对应微博内容": weibo_content[:100] + "..." if len(weibo_content) > 100 else weibo_content
                    })

                max_id = comment_data.get("max_id")
                if not max_id or max_id == 0:
                    break

            except Exception as e:
                logger.warning(f"获取评论出错: {str(e)}")
                break

        return comments


class FileExporter:
    """文件导出工具类"""

    def __init__(self, output_dir: str):
        self.output_dir = output_dir
        self._ensure_output_dir()

    def _ensure_output_dir(self):
        """确保输出目录存在"""
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)
            logger.info(f"创建输出目录: {self.output_dir}")

    def save_to_json(self, data: List[Dict], filename: str):
        """保存为JSON文件"""
        try:
            filepath = os.path.join(self.output_dir, filename)
            with open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            logger.info(f"已保存JSON文件: {filepath}")
        except Exception as e:
            logger.error(f"保存JSON失败: {str(e)}")

    def save_to_csv(self, data: List[Dict], filename: str):
        """保存为CSV文件"""
        if not data:
            logger.warning("无数据可保存")
            return

        try:
            filepath = os.path.join(self.output_dir, filename)
            with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)

                # 写入微博数据表头
                weibo_headers = [
                    "关键词", "微博ID", "微博内容", "图片链接", "发布时间",
                    "时间戳", "用户名", "用户ID", "转发数", "评论数",
                    "点赞数", "来源"
                ]
                writer.writerow(["=== 微博数据 ==="])
                writer.writerow(weibo_headers)

                # 按关键词分组写入数据
                current_keyword = ""
                for item in data:
                    if item["关键词"] != current_keyword:
                        current_keyword = item["关键词"]
                        writer.writerow([f"关键词: {current_keyword}"])

                    # 写入微博数据
                    row = [
                        item.get("关键词", ""),
                        item.get("微博ID", ""),
                        item.get("微博内容", ""),
                        item.get("图片链接", ""),
                        item.get("发布时间", ""),
                        item.get("时间戳", ""),
                        item.get("用户名", ""),
                        item.get("用户ID", ""),
                        item.get("转发数", ""),
                        item.get("评论数", ""),
                        item.get("点赞数", ""),
                        item.get("来源", "")
                    ]
                    writer.writerow(row)

                # 写入评论数据表头
                writer.writerow([])
                writer.writerow(["=== 评论数据 ==="])
                comment_headers = [
                    "关键词", "微博ID", "对应微博内容", "评论ID", "评论内容",
                    "评论用户", "评论时间", "评论时间戳"
                ]
                writer.writerow(comment_headers)

                # 写入评论数据
                current_keyword = ""
                comment_count = 0
                for item in data:
                    if item["关键词"] != current_keyword:
                        current_keyword = item["关键词"]
                        writer.writerow([f"关键词: {current_keyword}"])

                    comments = item.get("评论数据", [])
                    for comment in comments:
                        comment_row = [
                            item.get("关键词", ""),
                            item.get("微博ID", ""),
                            comment.get("对应微博内容", ""),
                            comment.get("评论ID", ""),
                            comment.get("评论内容", ""),
                            comment.get("评论用户", ""),
                            comment.get("评论时间", ""),
                            comment.get("评论时间戳", "")
                        ]
                        writer.writerow(comment_row)
                        comment_count += 1

            logger.info(f"已保存CSV文件: {filepath}，包含 {comment_count} 条评论")
        except Exception as e:
            logger.error(f"保存CSV失败: {str(e)}")

    def save_to_xlsx(self, data: List[Dict], filename: str):
        """保存为XLSX文件"""
        if not data:
            logger.warning("无数据可保存")
            return

        try:
            filepath = os.path.join(self.output_dir, filename)
            workbook = openpyxl.Workbook()

            # 微博数据工作表
            weibo_sheet = workbook.active
            weibo_sheet.title = "微博数据"

            # 微博数据表头
            weibo_headers = [
                "关键词", "微博ID", "微博内容", "图片链接", "发布时间",
                "时间戳", "用户名", "用户ID", "转发数", "评论数",
                "点赞数", "来源"
            ]
            for col, header in enumerate(weibo_headers, 1):
                weibo_sheet.cell(row=1, column=col, value=header)

            # 写入微博数据
            row = 2
            for item in data:
                weibo_sheet.cell(row=row, column=1, value=item.get("关键词", ""))
                weibo_sheet.cell(row=row, column=2, value=item.get("微博ID", ""))
                weibo_sheet.cell(row=row, column=3, value=item.get("微博内容", ""))
                weibo_sheet.cell(row=row, column=4, value=item.get("图片链接", ""))
                weibo_sheet.cell(row=row, column=5, value=item.get("发布时间", ""))
                weibo_sheet.cell(row=row, column=6, value=item.get("时间戳", ""))
                weibo_sheet.cell(row=row, column=7, value=item.get("用户名", ""))
                weibo_sheet.cell(row=row, column=8, value=item.get("用户ID", ""))
                weibo_sheet.cell(row=row, column=9, value=item.get("转发数", ""))
                weibo_sheet.cell(row=row, column=10, value=item.get("评论数", ""))
                weibo_sheet.cell(row=row, column=11, value=item.get("点赞数", ""))
                weibo_sheet.cell(row=row, column=12, value=item.get("来源", ""))
                row += 1

            # 评论数据工作表
            comment_sheet = workbook.create_sheet(title="评论数据")

            # 评论数据表头
            comment_headers = [
                "关键词", "微博ID", "对应微博内容", "评论ID", "评论内容",
                "评论用户", "评论时间", "评论时间戳"
            ]
            for col, header in enumerate(comment_headers, 1):
                comment_sheet.cell(row=1, column=col, value=header)

            # 写入评论数据
            row = 2
            comment_count = 0
            for item in data:
                comments = item.get("评论数据", [])
                for comment in comments:
                    comment_sheet.cell(row=row, column=1, value=item.get("关键词", ""))
                    comment_sheet.cell(row=row, column=2, value=item.get("微博ID", ""))
                    comment_sheet.cell(row=row, column=3, value=comment.get("对应微博内容", ""))
                    comment_sheet.cell(row=row, column=4, value=comment.get("评论ID", ""))
                    comment_sheet.cell(row=row, column=5, value=comment.get("评论内容", ""))
                    comment_sheet.cell(row=row, column=6, value=comment.get("评论用户", ""))
                    comment_sheet.cell(row=row, column=7, value=comment.get("评论时间", ""))
                    comment_sheet.cell(row=row, column=8, value=comment.get("评论时间戳", ""))
                    row += 1
                    comment_count += 1

            workbook.save(filepath)
            logger.info(f"已保存XLSX文件: {filepath}，包含 {comment_count} 条评论")
        except Exception as e:
            logger.error(f"保存XLSX失败: {str(e)}")


def main():
    print("=" * 50)
    print("          微博关键词爬虫工具（含评论功能）          ")
    print("=" * 50)

    # 获取用户输入的关键词
    print("\n请输入要搜索的关键词（多个关键词请用逗号分隔）:")
    keywords_input = input("> ").strip()
    if not keywords_input:
        print("错误：关键词不能为空！")
        return

    keywords = [kw.strip() for kw in keywords_input.split(',') if kw.strip()]

    # 获取用户输入的最大页数
    try:
        print("\n请输入要爬取的最大页数（默认2页）:")
        max_pages_input = input("> ").strip()
        max_pages = int(max_pages_input) if max_pages_input else 2
        if max_pages < 1:
            raise ValueError
    except ValueError:
        print("无效输入，使用默认值2页")
        max_pages = 2

    # 是否爬取评论
    print("\n是否爬取评论？(y/n，默认y):")
    crawl_comments_input = input("> ").strip().lower()
    crawl_comments = crawl_comments_input != 'n'

    # 创建输出文件夹
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    folder_name = f"weibo_results_{timestamp}"

    # 获取当前脚本所在目录
    current_dir = os.path.dirname(os.path.abspath(__file__))
    output_dir = os.path.join(current_dir, folder_name)

    # 初始化爬虫和导出工具
    crawler = WeiboCrawler()
    crawler.crawl_comments = crawl_comments
    crawler.max_pages = max_pages

    exporter = FileExporter(output_dir)

    # 开始爬取
    all_results = []
    total_comments = 0

    for keyword in keywords:
        logger.info(f"\n===== 开始爬取关键词: {keyword} =====")
        results = crawler.search_weibo(keyword, max_pages)

        # 统计评论数量
        keyword_comments = sum(len(item.get("评论数据", [])) for item in results)
        total_comments += keyword_comments

        logger.info(f"关键词 {keyword} 爬取完成，共获取 {len(results)} 条微博，{keyword_comments} 条评论")
        all_results.extend(results)

    if not all_results:
        logger.info("未获取到任何数据，无需保存文件")
        return

    # 生成文件名
    base_filename = f"微博搜索结果_{timestamp}"

    # 保存为不同格式
    exporter.save_to_json(all_results, f"{base_filename}.json")
    exporter.save_to_csv(all_results, f"{base_filename}.csv")
    exporter.save_to_xlsx(all_results, f"{base_filename}.xlsx")

    print("\n" + "=" * 50)
    print("爬取和保存完成！")
    print(f"共获取 {len(all_results)} 条微博数据，{total_comments} 条评论")
    print(f"文件已保存到目录: {output_dir}")
    print(f"包含文件:")
    print(f"  - {base_filename}.json")
    print(f"  - {base_filename}.csv")
    print(f"  - {base_filename}.xlsx")


if __name__ == "__main__":
    main()