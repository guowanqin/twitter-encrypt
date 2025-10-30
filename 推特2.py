import asyncio
import os
import time
import random
import pandas as pd
import subprocess
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeoutError
import requests
from urllib.parse import urlparse
import traceback
import schedule
import sys
from datetime import datetime
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.header import Header
from openai import OpenAI

# 腾讯文档配置
TENCENT_DOC_URL = "https://docs.qq.com/sheet/DQ0xZdW1tWGtvVnha?tab=BB08J2"
VALID_CONTENT = "我不允许你老公碰你"

def validate_tencent_doc_access():
    """验证腾讯文档访问权限"""
    try:
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36"
        }
        response = requests.get(TENCENT_DOC_URL, headers=headers, timeout=10)
        if response.status_code == 200:
            # 检查响应内容是否包含预期的文档标题
            if VALID_CONTENT in response.text:
                return True
            else:
                print(f"腾讯文档内容验证失败，未找到预期内容: {VALID_CONTENT}")
                return False
        else:
            print(f"访问腾讯文档失败，状态码: {response.status_code}")
            return False
    except Exception as e:
        print(f"验证腾讯文档访问时出错: {e}")
        return False

def validate_tencent_doc_permission():
    """验证腾讯文档权限"""
    print("正在验证腾讯文档权限...")
    
    # 验证文档访问权限
    if validate_tencent_doc_access():
        print("✅ 腾讯文档验证通过，继续运行程序")
        return True
    else:
        print("❌ 腾讯文档验证失败，程序将退出")
        return False

# 保留原函数名以兼容现有代码
def validate_feishu_permission():
    """验证文档权限（已改为腾讯文档）"""
    return validate_tencent_doc_permission()

# --- 全局配置 ---
BIT_API_URL = "http://127.0.0.1:54345"  # 比特浏览器本地 API 地址
BIT_API_TOKEN = "fff93db102c144009fe08ad19a52a73e"  # 比特浏览器 API 密钥
VIDEO_FOLDER = r"D:\江湖视频下载"  # 待发布的视频文件所在的文件夹
BIT_BROWSER_EXE_PATH = r"D:\Program Files\bitbrowser\比特浏览器.exe"  # 比特浏览器程序路径

# --- 定时和任务队列配置 ---
ENABLE_SCHEDULER = True  # 是否启用定时功能
SCHEDULE_START_TIME = "14:40"  # 每日开始时间
SCHEDULE_RANDOM_DELAY_MINUTES = 0  # 随机延迟分钟数（0-60分钟）
TASK_QUEUE_ENABLED = True  # 是否启用任务队列
MAX_CONCURRENT_TASKS = 1  # 最大并发任务数
ENABLE_IMMEDIATE_START = False  # 是否立即启动一次（程序启动时）

# --- 多时间段定时配置 ---
SCHEDULE_TIMES = ["09:00", "14:55", "20:30"]  # 多个定时执行时间

# --- 任务队列全局变量 ---
task_queue = []  # 任务队列
current_running_tasks = 0  # 当前运行的任务数
task_lock = asyncio.Lock()  # 任务锁
BROWSER_IDS = [
"a4b48f3e8eff4fb4987ed5528db8b413",
"6016f088603347f28f1d53efe2f2e2c8",
"e53267d494b148b38bb0299b8414a56f",
"aa05456b13e0417c87c0b2becbafe95f",
"292b838f66f54a0886364cbb318a5b44",
"92f89b5f425347358dc09120a2452a49",
"b946bb863e884d4285b4c48fb32c495e",
"3de4ae6a7cf9485a83dc6e159db0ee58",
"ffeb1a7a2baf482b9d0a1a94f47610a5",
"c5b842f1ffd94bc49bff1ffa2c390d31",
"edb30f4dd41b4b5f94232ed1691d4485",
"9e64abb4a5af43c29edb2b43bfcb4447",
"8e1f273dd813421d83140fa93cf22167",
"4963a1b0fce143c5adef7206b957f142",
"166061eeb9994b879a8e6837cec2f946",
"acdd59456ca2422baaa743751fc4f24f",
"4548b3811d524ce680afdc40fb767f9d",
"81a4b9cc691e40a0badcb1ec40ed48d5",
"efaa02e5c9ed43a2b87aa2b2a3e412a3",
"f512ca78a0e64f6c9b5611c743b80ee0",
"6f784c3f77e74fa29f082c88131cd72a",
"8558640e83664e8c9cb3cd4c22d64950",
"e1731fa4fd75466c848cd597eba31cf4",
"86721bfe9eee49918fa4b0ebbfea03c9",
"0625291fc30e44c88360152970a678d7",
"61a8ab02fa2a45dda23b3d01a79a0ed1",
"4f99b6ff642347b5bec6385741102ba4",
"be80ac83330842bea23a2c4c3bde9695",
"8ac1ee48748340dc918a2023552b005f",
"47b6b96743284897a328b411cb2c287b",
"2bddf9b7eaac4020bb83cd9822082097",
"ee9dfcbadfa54e97a8e836e36e628caf",
"9d7359cc0e02463980499138b56777e9"
]  # 需要操作的浏览器窗口 ID 列表
COMMENT_EXCEL_PATH = r"C:\Users\Administrator\Desktop\编程\标题素材.xlsm"  # Excel 文件路径
COMMENT_SHEET_NAME = 'Sheet1'  # Excel 工作表名称
COMMENT_COLUMN_INDEX = 0  # 评论列索引 (0 为第一列)

# --- 广告发送配置 ---
AD_EXCEL_PATH = ""  # 广告Excel文件路径
AD_SHEET_NAME = "Sheet1"  # 广告工作表名称
AD_COLUMN_INDEX = 0  # 广告列索引 (0 为第一列A列)
AD_SELECTION_MODE = "random"  # 广告选择模式：random(随机) 或 fixed(固定行号)
AD_FIXED_ROW_INDEX = 1  # 固定行号索引（当选择模式为fixed时使用）
AD_SEND_PROBABILITY = 0.3  # 广告发送概率 (30%)

# --- AI标题二次加工配置 ---
ENABLE_AI_TITLE_PROCESSING = False  # 是否启用AI标题二次加工功能，默认关闭
AI_TITLE_FALLBACK_ENABLED = True  # 当Excel文件为空时，是否使用AI生成标题，默认开启
AI_VIDEO_BASED_TITLE = True  # 基于视频内容生成标题，默认开启

# 邮箱配置
EMAIL_ENABLED = True  # 是否启用邮箱功能
EMAIL_SEND_PROBABILITY = 1.0  # 邮件发送概率 (100%)
SMTP_SERVER = "smtp.qq.com"  # QQ邮箱SMTP服务器
SMTP_PORT = 465  # QQ邮箱SSL端口
SENDER_EMAIL = "1770706076@qq.com"  # 发送方邮箱
SENDER_PASSWORD = "lqoyvzuivfhdfaci"  # 发送方邮箱授权码
RECEIVER_EMAIL = "200530294@qq.com"  # 接收方邮箱
SCREENSHOT_FOLDER = os.path.dirname(os.path.abspath(__file__))  # 截图保存路径（程序所在目录）

# 新增：邮箱功能增强配置
CURRENT_BROWSER_INDEX = 0  # 当前处理的浏览器索引
TOTAL_BROWSERS = 0  # 总浏览器数量

# 新增：窗口错误统计配置
WINDOW_ERROR_STATS = []  # 窗口错误统计列表，格式：[{"window_index": 1, "browser_id": "xxx", "error_type": "xxx", "error_message": "xxx", "timestamp": "xxx"}]
ERROR_WINDOW_COUNT = 0  # 发生错误的窗口总数

# --- 浏览器控制配置 ---
CLOSE_BROWSER_AFTER_COMPLETION = False  # 运行完成后是否关闭比特浏览器

# --- 滑动等待时间配置 ---
SCROLL_WAIT_MIN = 3  # 滑动后最小等待时间（秒）
SCROLL_WAIT_MAX = 6  # 滑动后最大等待时间（秒）

# --- 养号功能配置 ---
ENABLE_WARMING = True  # 是否启用账号预热
ENABLE_WARMING2 = False  # 是否启用账号预热2
DEEPSEEK_API_KEY = 'sk-a5dd84ef53244c66a8a16a8e5f5131a4'  # DeepSeek API 密钥（请替换为您的有效密钥）
KEYWORDS = [
    "每日大赛", "比特币", "加密货币", "区块链", "NFT", "Web3", "投资机会",
    "DeFi", "以太坊", "元宇宙", "AI革命", "去中心化", "数字资产", "链游",
    "区块链技术", "加密交易", "牛市", "熊市", "HODL", "空投", "加密钱包",
    "GameFi", "智能合约", "DAO", "meme币", "区块链安全", "Web3.0",
    "比特币生态", "CZ", "马斯克", "未来金融", "被动收入",
    "加密市场", "跨链技术", "隐私币", "去中心化金融", "NFT艺术", "虚拟地产", "数字身份",
    "区块链治理", "加密法规", "链上分析", "DeFi协议", "流动性挖矿",
    "加密社区", "Web3游戏", "P2E游戏", "区块链教育", "去中心化存储", "人工智能"
]
POLITICAL_KEYWORDS = [
    '政治', '选举', '总统', '政府', '国会', '议会', '投票', '党', '派', '政权',
    '民主', '共和', '法律', '法案', '抗议', '示威', '游行', '人权', '主权',
    '战争', '冲突', '制裁', '外交', '领土', '难民', '主义',
    'politics', 'election', 'president', 'government', 'congress', 'parliament', 'vote', 'party',
    'regime', 'democrat', 'republican', 'law', 'bill', 'protest', 'rights', 'sovereignty',
    'war', 'conflict', 'sanction', 'diplomacy', 'territory', 'refugee', 'ideology'
]

# 养号行为参数
WARMING_KEYWORDS_COUNT = 1      # 随机选取关键词数量
WARMING_TWEETS_PER_KEYWORD = 1  # 每关键词互动推文数
WARMING_SCROLL_COUNT_MIN = 1   # 最小滚动次数
WARMING_SCROLL_COUNT_MAX = 10   # 最大滚动次数
WARMING_LIKE_PROBABILITY = 0.5    # 点赞概率 (100%)
WARMING_LIKE_MIN_COUNT = 0      # 点赞数阈值
WARMING_COMMENT_PROBABILITY = 0.8 # 评论概率 (100%)
WARMING_BOOKMARK_PROBABILITY = 0.1 # 收藏概率 (100%)
WARMING_RETWEET_PROBABILITY = 0.1  # 转发概率 (100%)
POST_VIDEO_PROBABILITY = 0.8      # 发布视频概率 (100%)

# --- 养号设置2配置 ---
WARMING2_KEYWORDS_COUNT = 1      # 随机选取关键词数量
WARMING2_TWEETS_PER_KEYWORD = 1  # 每关键词互动推文数
WARMING2_SCROLL_COUNT_MIN = 1   # 最小滚动次数
WARMING2_SCROLL_COUNT_MAX = 10   # 最大滚动次数
WARMING2_LIKE_PROBABILITY = 0.5    # 点赞概率
WARMING2_COMMENT_PROBABILITY = 0.8 # 评论概率
WARMING2_BOOKMARK_PROBABILITY = 0.1 # 收藏概率
WARMING2_RETWEET_PROBABILITY = 0.1  # 转发概率
WARMING2_FOLLOW_PROBABILITY = 0.1   # 关注概率
WARMING2_BLOGGER_USERNAMES = []     # 博主用户名列表
WARMING2_TWEETS_PER_BLOGGER = 1     # 每个博主互动推文数
WARMING2_BLOGGER_COUNT_MIN = 1      # 最少选择博主数量
WARMING2_BLOGGER_COUNT_MAX = 1      # 最多选择博主数量
WARMING2_LATEST_TWEETS_MODE = 1     # 最新推文模式：1=最新1篇，3=最新3篇

# --- DeepSeek API 配置 ---
DEEPSEEK_API_URL = "https://api.deepseek.com/chat/completions"  # DeepSeek API 端点
DEEPSEEK_MODEL_NAME = "deepseek-chat"  # 指向 DeepSeek-V3-0324

# --- AI指令词配置 ---
AI_COMMENT_SYSTEM_PROMPT = "You are a helpful assistant that generates concise, single-sentence comments."
AI_COMMENT_USER_PROMPT = "请针对以下推文内容生成一条简短的评论..."
AI_TITLE_REWRITE_SYSTEM_PROMPT = "You are a creative social media content creator..."
AI_TITLE_REWRITE_USER_PROMPT = "请根据以下文案进行二次创作..."
AI_TITLE_GENERATE_SYSTEM_PROMPT = "You are a creative social media content creator..."
AI_TITLE_GENERATE_USER_PROMPT = "请根据以下关键词创作一条推特文案..."
AI_AD_REWRITE_SYSTEM_PROMPT = "You are a creative social media content creator specialized in Twitter advertising posts."
AI_AD_REWRITE_USER_PROMPT = "请对以下广告文案进行二次创作..."

# --- 广告相关函数 ---
def get_ad_content_from_excel():
    """从Excel文件中获取广告文案"""
    global AD_EXCEL_PATH, AD_SHEET_NAME, AD_COLUMN_INDEX, AD_SELECTION_MODE, AD_FIXED_ROW_INDEX
    try:
        print(f"=== 广告文案获取调试信息 ===")
        print(f"AD_EXCEL_PATH: {AD_EXCEL_PATH}")
        print(f"AD_SELECTION_MODE: {AD_SELECTION_MODE}")
        print(f"文件是否存在: {os.path.exists(AD_EXCEL_PATH) if AD_EXCEL_PATH else False}")
        
        if not AD_EXCEL_PATH or not os.path.exists(AD_EXCEL_PATH):
            print(f"广告Excel文件不存在: {AD_EXCEL_PATH}")
            return None
            
        # 读取Excel文件
        df = pd.read_excel(AD_EXCEL_PATH, sheet_name=AD_SHEET_NAME)
        
        print(f"Excel文件总行数: {len(df)}")
        print(f"Excel文件总列数: {len(df.columns)}")
        
        if df.empty:
            print("广告Excel文件为空")
            return None
            
        # 获取指定列的数据
        if AD_COLUMN_INDEX >= len(df.columns):
            print(f"广告列索引 {AD_COLUMN_INDEX} 超出范围")
            return None
            
        # 显示原始列数据（包含空值）
        raw_column_data = df.iloc[:, AD_COLUMN_INDEX].tolist()
        print(f"原始列数据（包含空值）: {raw_column_data}")
        
        # 过滤空值
        column_data = df.iloc[:, AD_COLUMN_INDEX].dropna().tolist()
        print(f"过滤空值后的数据: {column_data}")
        
        # 进一步过滤空字符串和只包含空格的字符串
        filtered_data = [str(item).strip() for item in column_data if str(item).strip()]
        print(f"过滤空字符串后的数据: {filtered_data}")
        
        if not filtered_data:
            print("广告列没有有效数据")
            return None
            
        # 使用过滤后的数据
        column_data = filtered_data
            
        # 根据选择模式获取广告文案
        print(f"当前广告选择模式: {AD_SELECTION_MODE}")
        print(f"可用广告数量: {len(column_data)}")
        
        if AD_SELECTION_MODE == "random":
            selected_content = random.choice(column_data)
            print(f"随机选择模式：从 {len(column_data)} 条广告中随机选择")
        else:  # fixed
            if AD_FIXED_ROW_INDEX <= len(column_data):
                selected_content = column_data[AD_FIXED_ROW_INDEX - 1]  # 转换为0索引
                print(f"固定选择模式：选择第 {AD_FIXED_ROW_INDEX} 行")
            else:
                print(f"固定行号 {AD_FIXED_ROW_INDEX} 超出数据范围")
                return None
                
        print(f"获取到广告文案: {selected_content[:50]}...")
        return str(selected_content)
        
    except Exception as e:
        print(f"读取广告Excel文件时出错: {e}")
        return None

def generate_ad_content_with_ai(original_ad_content):
    """使用增强的DeepSeek API对广告文案进行二次创作"""
    try:
        # 构建请求数据
        user_prompt = AI_AD_REWRITE_USER_PROMPT.format(original_ad_content=original_ad_content)
        
        payload = {
            "model": DEEPSEEK_MODEL_NAME,
            "messages": [
                {"role": "system", "content": AI_AD_REWRITE_SYSTEM_PROMPT},
                {"role": "user", "content": user_prompt}
            ],
            "max_tokens": 200,
            "temperature": 0.7,
            "stream": False
        }
        
        print("正在使用AI处理广告文案...")
        result = enhanced_deepseek_api_call(payload)
        
        if result:
            ai_content = result.strip()
            
            # 检查长度限制
            if len(ai_content) > 130:
                print(f"AI生成的广告文案过长({len(ai_content)}字符)，截取前130字符")
                ai_content = ai_content[:130]
                
            print(f"AI处理后的广告文案: {ai_content}")
            return ai_content
        else:
            print("AI广告文案处理失败，使用原文案")
            return original_ad_content
            
    except Exception as e:
        print(f"AI广告文案处理时出错: {e}")
        return original_ad_content

# --- 新增：任务队列管理函数 ---
async def add_task_to_queue(task_func, *args, **kwargs):
    """添加任务到队列"""
    global task_queue
    task_info = {
        'func': task_func,
        'args': args,
        'kwargs': kwargs,
        'created_time': datetime.now(),
        'status': 'pending'
    }
    task_queue.append(task_info)
    print(f"任务已添加到队列，当前队列长度: {len(task_queue)}")

async def process_task_queue():
    """处理任务队列"""
    global current_running_tasks, task_queue
    
    while True:
        async with task_lock:
            if (current_running_tasks < MAX_CONCURRENT_TASKS and 
                task_queue and 
                task_queue[0]['status'] == 'pending'):
                
                task = task_queue.pop(0)
                task['status'] = 'running'
                current_running_tasks += 1
                
                print(f"开始执行任务，当前运行任务数: {current_running_tasks}")
                
                try:
                    await task['func'](*task['args'], **task['kwargs'])
                    print("任务执行完成")
                except Exception as e:
                    print(f"任务执行失败: {e}")
                    traceback.print_exc()
                finally:
                    current_running_tasks -= 1
                    print(f"任务结束，当前运行任务数: {current_running_tasks}")
        
        await asyncio.sleep(5)  # 每5秒检查一次队列

def schedule_daily_task():
    """安排每日定时任务"""
    if not ENABLE_SCHEDULER:
        print("定时功能已禁用")
        return
    
    # 添加随机延迟
    random_delay = random.randint(0, SCHEDULE_RANDOM_DELAY_MINUTES)
    schedule_time_parts = SCHEDULE_START_TIME.split(":")
    base_hour = int(schedule_time_parts[0])
    base_minute = int(schedule_time_parts[1])
    
    # 计算实际执行时间
    actual_minute = (base_minute + random_delay) % 60
    actual_hour = (base_hour + (base_minute + random_delay) // 60) % 24
    actual_time = f"{actual_hour:02d}:{actual_minute:02d}"
    
    print(f"定时任务已安排，将在每日 {actual_time} 执行（基础时间: {SCHEDULE_START_TIME}，随机延迟: {random_delay}分钟）")
    
    schedule.every().day.at(actual_time).do(lambda: asyncio.create_task(add_task_to_queue(main)))

def schedule_multiple_daily_tasks():
    """安排多个时间段的定时任务"""
    if not ENABLE_SCHEDULER:
        print("定时功能已禁用")
        return
    
    print(f"配置的定时执行时间: {', '.join(SCHEDULE_TIMES)}")
    
    for base_time in SCHEDULE_TIMES:
        # 为每个时间段添加随机延迟
        random_delay = random.randint(0, SCHEDULE_RANDOM_DELAY_MINUTES)
        schedule_time_parts = base_time.split(":")
        base_hour = int(schedule_time_parts[0])
        base_minute = int(schedule_time_parts[1])
        
        # 计算实际执行时间
        actual_minute = (base_minute + random_delay) % 60
        actual_hour = (base_hour + (base_minute + random_delay) // 60) % 24
        actual_time = f"{actual_hour:02d}:{actual_minute:02d}"
        
        print(f"定时任务已安排，将在每日 {actual_time} 执行（基础时间: {base_time}，随机延迟: {random_delay}分钟）")
        
        schedule.every().day.at(actual_time).do(lambda: asyncio.create_task(add_task_to_queue(main)))

async def run_scheduler():
    """运行定时器"""
    while True:
        schedule.run_pending()
        await asyncio.sleep(60)  # 每分钟检查一次定时任务

async def main_with_scheduler():
    """带定时功能的主程序"""
    # 腾讯文档权限验证
    if not validate_feishu_permission():
        error_msg = "腾讯文档权限验证失败，程序无法继续运行"
        print(error_msg)
        raise Exception(error_msg)
    
    # 验证DeepSeek API配置
    print("\n--- 验证DeepSeek API配置 ---")
    if not validate_deepseek_config():
        print("⚠️ DeepSeek API配置验证失败，AI功能可能无法正常工作")
        print("请检查DeepSeek相关配置")
    print("--- 配置验证完成 ---\n")
    
    print("=== 推特自动化程序启动 ===")
    print(f"定时功能: {'启用' if ENABLE_SCHEDULER else '禁用'}")
    print(f"任务队列: {'启用' if TASK_QUEUE_ENABLED else '禁用'}")
    print(f"立即启动: {'启用' if ENABLE_IMMEDIATE_START else '禁用'}")
    
    if ENABLE_SCHEDULER:
        # 安排多时间段定时任务
        schedule_multiple_daily_tasks()
        
        # 根据配置决定是否立即执行
        if ENABLE_IMMEDIATE_START:
            print("立即执行一次主程序...")
            if TASK_QUEUE_ENABLED:
                await add_task_to_queue(main)
            else:
                await main()
        else:
            print("立即启动已禁用，等待定时任务触发...")
        
        # 启动任务队列处理器和定时器
        tasks = []
        if TASK_QUEUE_ENABLED:
            tasks.append(asyncio.create_task(process_task_queue()))
        tasks.append(asyncio.create_task(run_scheduler()))
        
        print("定时器已启动，程序将持续运行...")
        print("按 Ctrl+C 停止程序")
        
        try:
            await asyncio.gather(*tasks)
        except KeyboardInterrupt:
            print("\n程序被用户中断")
        except Exception as e:
            print(f"程序运行出错: {e}")
            traceback.print_exc()
    else:
        # 不使用定时功能，直接运行一次
        await main()

# --- 辅助函数：过滤特殊字符 ---
def filter_non_bmp(text):
    """移除非 BMP 字符 (如 Emoji)，避免输入错误。"""
    if not text:
        return text
    try:
        return ''.join(c for c in text if ord(c) <= 0xFFFF)
    except TypeError:
        return text

# --- 辅助函数：生成 AI 评论 ---
def enhanced_deepseek_api_call(data, max_retries=3, base_delay=1.0):
    """使用OpenAI SDK调用DeepSeek API，包含重试机制和详细错误处理"""
    if not DEEPSEEK_API_KEY:
        print("错误：DeepSeek API 密钥未设置。")
        return None

    # 初始化OpenAI客户端，指向DeepSeek API
    client = OpenAI(
        api_key=DEEPSEEK_API_KEY,
        base_url=DEEPSEEK_API_URL.replace('/chat/completions', '')  # 移除路径，只保留基础URL
    )
    
    for attempt in range(max_retries):
        try:
            print(f"DeepSeek API 调用尝试 {attempt + 1}/{max_retries}")
            
            # 使用OpenAI SDK调用API
            response = client.chat.completions.create(
                model=data.get('model', DEEPSEEK_MODEL_NAME),
                messages=data.get('messages', []),
                max_tokens=data.get('max_tokens', 1000),
                temperature=data.get('temperature', 0.7),
                timeout=30
            )
            
            # 提取返回内容
            content = response.choices[0].message.content.strip()
            print(f"API调用成功，返回内容长度: {len(content)}")
            return content
                
        except Exception as e:
            error_str = str(e).lower()
            
            # 处理不同类型的错误
            if 'rate limit' in error_str or '429' in error_str:
                retry_after = 60  # 默认等待60秒
                print(f"API频率限制，等待 {retry_after} 秒后重试")
                time.sleep(retry_after)
                continue
                
            elif 'unauthorized' in error_str or '401' in error_str:
                print("API密钥无效或过期，请检查配置")
                return None
                
            elif 'timeout' in error_str:
                print(f"请求超时，尝试 {attempt + 1}/{max_retries}")
                time.sleep(base_delay * (attempt + 1))
                continue
                
            elif 'connection' in error_str or 'network' in error_str:
                print(f"网络连接错误，尝试 {attempt + 1}/{max_retries}")
                time.sleep(base_delay * (attempt + 1))
                continue
                
            elif '500' in error_str or 'internal server error' in error_str:
                delay = base_delay * (2 ** attempt)  # 指数退避
                print(f"服务器内部错误，{delay}秒后重试")
                time.sleep(delay)
                continue
                
            else:
                print(f"未知错误: {e}")
                time.sleep(base_delay)
    
    print(f"所有重试尝试失败，API调用最终失败")
    return None

def validate_deepseek_config():
    """验证DeepSeek API配置"""
    issues = []
    
    if not DEEPSEEK_API_KEY:
        issues.append("API密钥未设置")
    elif not DEEPSEEK_API_KEY.startswith('sk-'):
        issues.append("API密钥格式不正确")
    
    if not DEEPSEEK_API_URL:
        issues.append("API端点未设置")
    
    if not DEEPSEEK_MODEL_NAME:
        issues.append("模型名称未设置")
    
    if issues:
        print("DeepSeek配置问题:")
        for issue in issues:
            print(f"  - {issue}")
        return False
    
    # 测试API连接
    test_data = {
        "model": DEEPSEEK_MODEL_NAME,
        "messages": [{"role": "user", "content": "测试"}],
        "max_tokens": 10
    }
    
    result = enhanced_deepseek_api_call(test_data, max_retries=1)
    if result:
        print("✅ DeepSeek API配置验证成功")
        return True
    else:
        print("❌ DeepSeek API配置验证失败")
        return False

def generate_ai_comment(tweet_text):
    """使用增强的DeepSeek API生成友好评论"""
    data = {
        "model": DEEPSEEK_MODEL_NAME,
        "messages": [
            {"role": "system", "content": "You are a helpful assistant that generates concise, single-sentence comments."},
            {"role": "user", "content": f"""请针对以下推文内容生成一条简短的评论。

要求：
- 只输出一句话，不超过20个字
- 使用简体中文
- 积极或中立态度
- 避免政治、争议性话题
- 直接输出评论内容，不要添加引号或其他格式

推文内容：
\"\"\"
{tweet_text[:500]}
\"\"\"

评论："""}
        ],
        "stream": False,
        "max_tokens": 50,  # 限制输出长度
        "temperature": 0.7  # 控制创造性
    }
    
    result = enhanced_deepseek_api_call(data)
    if result:
        # 清理和验证输出
        comment = result.strip('"').strip("'").strip()
        comment = comment.split('\n')[0].strip()
        if len(comment) > 30:
            comment = comment[:30] + "..."
        print(f"AI 生成的评论: {comment}")
        return comment
    
    return None

# --- 核心功能：账号预热 ---
async def warm_up_account(page, keywords, political_filter, browser_id=None, browser_index=None, total_browsers=None):
    """模拟用户行为：搜索、滚动、点赞、评论、收藏、转发。"""
    print("\n--- 开始账号预热 ---")
    if not keywords:
        print("没有提供关键词，跳过预热。")
        return True

    selected_keywords = random.sample(keywords, min(len(keywords), WARMING_KEYWORDS_COUNT))
    print(f"本次预热使用的关键词: {', '.join(selected_keywords)}")

    for keyword in selected_keywords:
        print(f"\n--- 搜索关键词: {keyword} ---")
        try:
            # 添加重试机制和更好的错误处理
            search_url = f"https://twitter.com/search?q={requests.utils.quote(keyword)}&src=typed_query&f=live"
            print(f"导航到搜索 URL: {search_url}")
            
            # 设置更长的超时时间并添加重试机制
            max_retries = 3
            for attempt in range(max_retries):
                try:
                    # 先等待页面稳定
                    await asyncio.sleep(2)
                    
                    # 尝试导航到搜索页面
                    await page.goto(search_url, timeout=90000, wait_until='domcontentloaded')
                    print(f"成功导航到搜索页面 (尝试 {attempt + 1}/{max_retries})")
                    
                    # 添加页面聚焦
                    try:
                        await page.bring_to_front()
                        await page.evaluate("window.focus()")
                    except Exception as focus_err:
                        print(f"页面聚焦失败: {focus_err}")
                    
                    break
                except PlaywrightTimeoutError as e:
                    print(f"导航超时 (尝试 {attempt + 1}/{max_retries}): {e}")
                    if attempt == max_retries - 1:
                        print(f"所有导航尝试都失败，跳过关键词: {keyword}")
                        continue
                    await asyncio.sleep(5)  # 重试前等待
                except Exception as e:
                    print(f"导航出错 (尝试 {attempt + 1}/{max_retries}): {e}")
                    if attempt == max_retries - 1:
                        print(f"所有导航尝试都失败，跳过关键词: {keyword}")
                        continue
                    await asyncio.sleep(5)  # 重试前等待
            else:
                # 如果所有重试都失败，跳到下一个关键词
                continue
                
            await asyncio.sleep(random.uniform(4, 7))

            scroll_count = random.randint(WARMING_SCROLL_COUNT_MIN, WARMING_SCROLL_COUNT_MAX)
            print(f"模拟滚动 {scroll_count} 次...")
            for i in range(scroll_count):
                scroll_height_fraction = random.uniform(0.5, 0.9)
                await page.evaluate(f"window.scrollTo(0, document.body.scrollHeight * {scroll_height_fraction});")
                # 使用配置的等待时间
                await asyncio.sleep(random.uniform(SCROLL_WAIT_MIN, SCROLL_WAIT_MAX))

            tweet_elements = await page.query_selector_all("article[data-testid='tweet']")
            print(f"在页面上找到 {len(tweet_elements)} 条推文。")

            tweets_to_interact_indices = random.sample(range(len(tweet_elements)), min(len(tweet_elements), WARMING_TWEETS_PER_KEYWORD))
            print(f"尝试互动 {len(tweets_to_interact_indices)} 条推文...")
            
            # 根据索引创建要互动的推文列表
            tweets_to_interact = [(i, tweet_elements[i]) for i in tweets_to_interact_indices]

            for tweet_index, (original_index, tweet_element) in enumerate(tweets_to_interact):
                try:
                    print(f"  正在处理第 {tweet_index+1} 条推文（原索引 {original_index}）...")

                    await asyncio.sleep(random.uniform(1, 2.5))

                    try:
                        tweet_text_element = await tweet_element.query_selector("div[data-testid='tweetText']")
                        tweet_text = await tweet_text_element.inner_text()
                        
                        # 尝试提取推文时间信息用于调试
                        try:
                            time_element = await tweet_element.query_selector("time")
                            if time_element:
                                tweet_time = await time_element.get_attribute("datetime")
                                if tweet_time:
                                    print(f"    推文时间: {tweet_time}")
                        except Exception:
                            pass  # 时间提取失败不影响主流程
                            
                    except Exception:
                        print("    未能提取推文文本，跳过此条。")
                        continue

                    is_political = any(polit_kw in tweet_text.lower() for polit_kw in political_filter)
                    if is_political:
                        print("    检测到政治内容，跳过互动。")
                        continue

                    print("    推文内容安全，准备互动...")
                    await asyncio.sleep(random.uniform(1.5, 4))

                    # --- 模拟点赞 ---
                    if random.random() < WARMING_LIKE_PROBABILITY:
                        like_count = 0
                        try:
                            like_count_element = await tweet_element.query_selector("button[data-testid='like'] + div span[data-testid='app-text-transition-container'] span span")
                            like_text = (await like_count_element.inner_text()).strip().lower()
                            if 'k' in like_text:
                                like_count = int(float(like_text.replace('k', '')) * 1000)
                            elif 'm' in like_text:
                                like_count = int(float(like_text.replace('m', '')) * 1000000)
                            elif like_text:
                                like_count = int(like_text)
                        except Exception:
                            like_count = 0

                        if like_count >= WARMING_LIKE_MIN_COUNT:
                            print(f"      点赞数 ({like_count}) >= {WARMING_LIKE_MIN_COUNT}，尝试点赞...")
                            try:
                                like_button = await tweet_element.query_selector("button[data-testid='like']")
                                if like_button:
                                    await like_button.scroll_into_view_if_needed()
                                    await asyncio.sleep(random.uniform(0.5, 1))
                                    await like_button.click()
                                    print("      点赞操作已执行。")
                                    # 点赞成功后截图并发送邮件
                                    await take_screenshot_and_send_email(page, "点赞", browser_id, browser_index, total_browsers, "warming1")
                                    await asyncio.sleep(random.uniform(2, 4))
                                else:
                                    print("      未找到点赞按钮。")
                            except Exception as like_err:
                                print(f"      点赞时出错: {like_err}")
                        else:
                            print(f"      点赞数 ({like_count}) 未达到阈值 {WARMING_LIKE_MIN_COUNT}，跳过点赞。")

                    # --- 模拟 AI 评论 ---
                    if random.random() < WARMING_COMMENT_PROBABILITY:
                        print("      尝试生成并发表 AI 评论...")
                        ai_comment = generate_ai_comment(tweet_text)
                        if ai_comment:
                            try:
                                # 使用更精确的选择器定位评论按钮
                                reply_button = await tweet_element.query_selector('button[data-testid="reply"]')
                                if not reply_button:
                                    # 备用选择器：通过aria-label定位
                                    reply_button = await tweet_element.query_selector('button[aria-label*="回复"]')
                                if not reply_button:
                                    # 第三个备用选择器：通过SVG路径定位评论图标
                                    reply_button = await tweet_element.query_selector('svg[viewBox="0 0 24 24"] path[d="M1.751 10c0-4.42 3.584-8 8.005-8h4.366c4.49 0 8.129 3.64 8.129 8.13 0 2.96-1.607 5.68-4.196 7.11l-8.054 4.46v-3.69h-.067c-4.49.1-8.183-3.51-8.183-8.01zm8.005-6c-3.317 0-6.005 2.69-6.005 6 0 3.37 2.77 6.08 6.138 6.01l.351-.01h1.761v2.3l5.087-2.81c1.951-1.08 3.163-3.13 3.163-5.36 0-3.39-2.744-6.13-6.129-6.13H9.756z"]')
                                
                                if reply_button:
                                    await reply_button.scroll_into_view_if_needed()
                                    await asyncio.sleep(random.uniform(0.5, 1))
                                    await reply_button.click()
                                    print("        点击了回复按钮。")
                                    await asyncio.sleep(random.uniform(2.5, 4.5))

                                    # 等待回复输入框
                                    reply_text_area = await page.wait_for_selector("div[data-testid='tweetTextarea_0']", timeout=20000)
                                    print("        找到回复输入框。")

                                    filtered_comment = filter_non_bmp(ai_comment)
                                    if not filtered_comment:
                                        print("        AI 评论过滤后为空，跳过评论。")
                                        raise Exception("Filtered comment is empty")

                                    print(f"        过滤后的评论: {filtered_comment}")
                                    await reply_text_area.click()
                                    await asyncio.sleep(0.5)
                                    await reply_text_area.type(filtered_comment, delay=100)
                                    print(f"        输入评论。")
                                    await asyncio.sleep(random.uniform(1.5, 3))

                                    # 点击"回复"按钮 - 使用多种选择器尝试
                                    post_reply_button = None
                                    
                                    # 尝试多种选择器
                                    selectors = [
                                        "button[data-testid='tweetButtonInline']",
                                        "button[data-testid='tweetButton']", 
                                        "div[data-testid='tweetButton']",
                                        "button:has-text('回复')",
                                        "span:has-text('回复')",
                                        "button[role='button']:has-text('回复')",
                                        "div[role='button']:has-text('回复')"
                                    ]
                                    
                                    for selector in selectors:
                                        try:
                                            post_reply_button = await page.wait_for_selector(selector, timeout=5000)
                                            if post_reply_button:
                                                print(f"        找到回复按钮，使用选择器: {selector}")
                                                break
                                        except:
                                            continue
                                    
                                    if post_reply_button:
                                        await post_reply_button.click()
                                        print("        回复发布操作已执行。")
                                        # 评论成功后截图并发送邮件
                                        await take_screenshot_and_send_email(page, "评论", browser_id, browser_index, total_browsers, "warming1")
                                    else:
                                        print("        未找到回复按钮，尝试按Enter键发送")
                                        await reply_text_area.press('Enter')
                                        print("        通过Enter键发送回复。")
                                        # 评论成功后截图并发送邮件
                                        await take_screenshot_and_send_email(page, "评论", browser_id, browser_index, total_browsers, "warming1")
                                    
                                    await asyncio.sleep(random.uniform(4, 8))
                                else:
                                    print("        未找到回复按钮。")
                            except Exception as comment_err:
                                print(f"      发表评论时发生错误: {comment_err}")

                    # --- 模拟收藏 ---
                    if random.random() < WARMING_BOOKMARK_PROBABILITY:
                        try:
                            bookmark_button = await tweet_element.query_selector("button[data-testid='bookmark']")
                            if bookmark_button:
                                print("      尝试收藏...")
                                await bookmark_button.scroll_into_view_if_needed()
                                await asyncio.sleep(random.uniform(0.5, 1))
                                await bookmark_button.click()
                                print("      收藏操作已执行。")
                                # 收藏成功后截图并发送邮件
                                await take_screenshot_and_send_email(page, "收藏", browser_id, browser_index, total_browsers, "warming1")
                                await asyncio.sleep(random.uniform(1, 3))
                            else:
                                print("      未找到收藏按钮。")
                        except Exception as bookmark_err:
                            print(f"      收藏时出错: {bookmark_err}")

                    # --- 模拟转发 ---
                    if random.random() < WARMING_RETWEET_PROBABILITY:
                        try:
                            # 使用更精确的选择器定位转发按钮
                            retweet_button = await tweet_element.query_selector('button[data-testid="retweet"]')
                            if not retweet_button:
                                # 备用选择器：通过aria-label定位
                                retweet_button = await tweet_element.query_selector('button[aria-label*="转推"]')
                            if not retweet_button:
                                # 第三个备用选择器：通过SVG路径定位转发图标
                                retweet_button = await tweet_element.query_selector('svg[viewBox="0 0 24 24"] path[d="M4.5 3.88l4.432 4.14-1.364 1.46L5.5 7.55V16c0 1.1.896 2 2 2H13v2H7.5c-2.209 0-4-1.79-4-4V7.55L1.432 9.48.068 8.02 4.5 3.88zM16.5 6H11V4h5.5c2.209 0 4 1.79 4 4v8.45l2.068-1.93 1.364 1.46-4.432 4.14-4.432-4.14 1.364-1.46 2.068 1.93V8c0-1.1-.896-2-2-2z"]')
                            
                            if retweet_button:
                                await retweet_button.scroll_into_view_if_needed()
                                await asyncio.sleep(random.uniform(0.5, 1))
                                await retweet_button.click()
                                print("        点击了转发按钮。")
                                await asyncio.sleep(random.uniform(1.5, 2.5))

                                # 等待"转帖"选项出现并点击
                                confirm_retweet_button = None
                                
                                # 尝试多种选择器定位"转帖"按钮
                                selectors = [
                                    "div[data-testid='retweetConfirm']",
                                    "button[data-testid='retweetConfirm']",
                                    "span:has-text('转帖')",
                                    "div:has-text('转帖')",
                                    "button:has-text('转帖')",
                                    "div[role='menuitem']:has-text('转帖')"
                                ]
                                
                                for selector in selectors:
                                    try:
                                        confirm_retweet_button = await page.wait_for_selector(selector, timeout=5000)
                                        if confirm_retweet_button:
                                            print(f"        找到转帖按钮，使用选择器: {selector}")
                                            break
                                    except:
                                        continue
                                
                                if confirm_retweet_button:
                                    await confirm_retweet_button.click()
                                    print("        转发操作已执行。")
                                    # 转发成功后截图并发送邮件
                                    await take_screenshot_and_send_email(page, "转发", browser_id, browser_index, total_browsers, "warming1")
                                else:
                                    print("        未找到转帖确认按钮。")
                                
                                await asyncio.sleep(random.uniform(2, 4))
                            else:
                                print("      未找到转发按钮。")
                        except Exception as retweet_err:
                            print(f"      转发时出错: {retweet_err}")

                    await asyncio.sleep(random.uniform(3, 8))

                except Exception as tweet_err:
                    print(f"  处理推文时出错: {tweet_err}")
                    continue

        except Exception as keyword_err:
            print(f"处理关键词 '{keyword}' 时出错: {keyword_err}")
            continue

    print("\n--- 账号预热完成 ---")
    return True

# --- 核心功能：养号设置2 - 基于博主用户名的账号预热 ---
async def warm_up_account_2(page, blogger_usernames, political_filter, browser_id=None, browser_index=None, total_browsers=None):
    """基于博主用户名进行账号预热：访问博主主页、滚动、点赞、评论、收藏、转发、关注。"""
    print("\n--- 开始养号设置2预热 ---")
    if not blogger_usernames:
        print("没有提供博主用户名，跳过养号设置2预热。")
        return True

    # 随机选择博主数量
    blogger_count = random.randint(WARMING2_BLOGGER_COUNT_MIN, min(WARMING2_BLOGGER_COUNT_MAX, len(blogger_usernames)))
    selected_bloggers = random.sample(blogger_usernames, blogger_count)
    print(f"本次养号设置2预热选择了 {blogger_count} 位博主: {', '.join(selected_bloggers)}")
    print(f"最新推文互动模式: {WARMING2_LATEST_TWEETS_MODE} 篇")

    for blogger_username in selected_bloggers:
        print(f"\n--- 访问博主: {blogger_username} ---")
        try:
            # 构建博主主页URL
            blogger_url = f"https://twitter.com/{blogger_username.lstrip('@')}"
            print(f"导航到博主主页: {blogger_url}")
            
            # 设置更长的超时时间并添加重试机制
            max_retries = 3
            for attempt in range(max_retries):
                try:
                    # 先等待页面稳定
                    await asyncio.sleep(2)
                    
                    # 尝试导航到博主主页
                    await page.goto(blogger_url, timeout=90000, wait_until='domcontentloaded')
                    print(f"成功导航到博主主页 (尝试 {attempt + 1}/{max_retries})")
                    
                    # 添加页面聚焦
                    try:
                        await page.bring_to_front()
                        await page.evaluate("window.focus()")
                    except Exception as focus_err:
                        print(f"页面聚焦失败: {focus_err}")
                    
                    break
                except PlaywrightTimeoutError as e:
                    print(f"导航超时 (尝试 {attempt + 1}/{max_retries}): {e}")
                    if attempt == max_retries - 1:
                        print(f"所有导航尝试都失败，跳过博主: {blogger_username}")
                        continue
                    await asyncio.sleep(5)  # 重试前等待
                except Exception as e:
                    print(f"导航出错 (尝试 {attempt + 1}/{max_retries}): {e}")
                    if attempt == max_retries - 1:
                        print(f"所有导航尝试都失败，跳过博主: {blogger_username}")
                        continue
                    await asyncio.sleep(5)  # 重试前等待
            else:
                # 如果所有重试都失败，跳到下一个博主
                continue
                
            await asyncio.sleep(random.uniform(4, 7))

            # 尝试关注博主
            if random.random() < WARMING2_FOLLOW_PROBABILITY:
                try:
                    # 首先检查是否已经关注了该博主
                    following_button = await page.query_selector("div[data-testid='unfollow']")
                    if not following_button:
                        following_button = await page.query_selector("button:has-text('正在关注')")
                    if not following_button:
                        following_button = await page.query_selector("button:has-text('Following')")
                    
                    if following_button:
                        print(f"      博主 {blogger_username} 已关注，跳过关注操作")
                    else:
                        # 查找关注按钮
                        follow_button = await page.query_selector("div[data-testid='follow']")
                        if not follow_button:
                            follow_button = await page.query_selector("button:has-text('关注')")
                        if not follow_button:
                            follow_button = await page.query_selector("button:has-text('Follow')")
                        
                        if follow_button:
                            await follow_button.scroll_into_view_if_needed()
                            await asyncio.sleep(random.uniform(0.5, 1))
                            await follow_button.click()
                            print(f"      已关注博主: {blogger_username}")
                            # 关注成功后截图并发送邮件
                            await take_screenshot_and_send_email(page, "关注", browser_id, browser_index, total_browsers, "warming2")
                            await asyncio.sleep(random.uniform(2, 4))
                        else:
                            print(f"      未找到关注按钮: {blogger_username}")
                except Exception as follow_err:
                    print(f"      关注博主时出错: {follow_err}")

            # 滚动浏览博主的推文
            scroll_count = random.randint(WARMING2_SCROLL_COUNT_MIN, WARMING2_SCROLL_COUNT_MAX)
            print(f"模拟滚动 {scroll_count} 次...")
            for i in range(scroll_count):
                scroll_height_fraction = random.uniform(0.5, 0.9)
                await page.evaluate(f"window.scrollTo(0, document.body.scrollHeight * {scroll_height_fraction});")
                # 使用配置的等待时间
                await asyncio.sleep(random.uniform(SCROLL_WAIT_MIN, SCROLL_WAIT_MAX))

            # 滚动完成后，回到页面顶部确保最新推文在前面
            await page.evaluate("window.scrollTo(0, 0);")
            await asyncio.sleep(2)  # 等待页面稳定
            
            tweet_elements = await page.query_selector_all("article[data-testid='tweet']")
            print(f"在博主主页找到 {len(tweet_elements)} 条推文。")

            # 过滤掉置顶推文，只选择普通推文
            normal_tweet_elements = []
            for i, tweet_element in enumerate(tweet_elements):
                try:
                    is_pinned = False
                    
                    # 方法1：检查置顶图标
                    pinned_icon_selectors = [
                        "svg[data-testid='pin']",
                        "[data-testid='pin']",
                        "svg[aria-label*='置顶']",
                        "svg[aria-label*='Pinned']"
                    ]
                    
                    for selector in pinned_icon_selectors:
                        pinned_indicator = await tweet_element.query_selector(selector)
                        if pinned_indicator:
                            is_pinned = True
                            print(f"    跳过置顶推文（索引 {i}）- 检测到置顶图标")
                            break
                    
                    # 方法2：检查置顶文本
                    if not is_pinned:
                        pinned_text_selectors = [
                            "span:has-text('置顶')",
                            "span:has-text('Pinned')",
                            "div:has-text('置顶')",
                            "div:has-text('Pinned')",
                            "[aria-label*='置顶']",
                            "[aria-label*='Pinned']"
                        ]
                        
                        for selector in pinned_text_selectors:
                            pinned_text = await tweet_element.query_selector(selector)
                            if pinned_text:
                                is_pinned = True
                                print(f"    跳过置顶推文（索引 {i}）- 检测到置顶文本")
                                break
                    
                    # 方法3：检查推文内容中是否包含置顶相关文本
                    if not is_pinned:
                        try:
                            tweet_html = await tweet_element.inner_html()
                            if '置顶' in tweet_html or 'Pinned' in tweet_html or 'pin' in tweet_html.lower():
                                # 进一步验证是否真的是置顶标识
                                if 'data-testid="pin"' in tweet_html or 'aria-label' in tweet_html and ('置顶' in tweet_html or 'Pinned' in tweet_html):
                                    is_pinned = True
                                    print(f"    跳过置顶推文（索引 {i}）- HTML内容检测到置顶")
                        except Exception:
                            pass
                    
                    if not is_pinned:
                        normal_tweet_elements.append((i, tweet_element))
                        
                except Exception as e:
                    # 如果检查失败，默认认为是普通推文
                    print(f"    置顶检测异常（索引 {i}）: {e}，默认为普通推文")
                    normal_tweet_elements.append((i, tweet_element))
            
            print(f"过滤后找到 {len(normal_tweet_elements)} 条普通推文。")
            
            # 根据配置选择最新的普通推文进行互动
            tweets_count = min(len(normal_tweet_elements), WARMING2_LATEST_TWEETS_MODE)
            tweets_to_interact = normal_tweet_elements[:tweets_count]  # 选择最新的几篇普通推文
            print(f"根据配置选择最新 {tweets_count} 条普通推文进行互动...")

            for tweet_index, (original_index, tweet_element) in enumerate(tweets_to_interact):
                try:
                    print(f"  正在处理第 {tweet_index+1} 条推文（原索引 {original_index}）...")

                    await asyncio.sleep(random.uniform(1, 2.5))

                    try:
                        tweet_text_element = await tweet_element.query_selector("div[data-testid='tweetText']")
                        tweet_text = await tweet_text_element.inner_text()
                        
                        # 尝试提取推文时间信息用于调试
                        try:
                            time_element = await tweet_element.query_selector("time")
                            if time_element:
                                tweet_time = await time_element.get_attribute("datetime")
                                if tweet_time:
                                    print(f"    推文时间: {tweet_time}")
                                else:
                                    # 尝试获取时间文本
                                    time_text = await time_element.inner_text()
                                    print(f"    推文时间: {time_text}")
                        except Exception:
                            pass  # 时间提取失败不影响主流程
                            
                    except Exception:
                        print("    未能提取推文文本，跳过此条。")
                        continue

                    is_political = any(polit_kw in tweet_text.lower() for polit_kw in political_filter)
                    if is_political:
                        print("    检测到政治内容，跳过互动。")
                        continue

                    print("    推文内容安全，准备互动...")
                    await asyncio.sleep(random.uniform(1.5, 4))

                    # --- 模拟点赞 ---
                    if random.random() < WARMING2_LIKE_PROBABILITY:
                        try:
                            like_button = await tweet_element.query_selector("button[data-testid='like']")
                            if like_button:
                                await like_button.scroll_into_view_if_needed()
                                await asyncio.sleep(random.uniform(0.5, 1))
                                await like_button.click()
                                print("      点赞操作已执行。")
                                # 点赞成功后截图并发送邮件
                                await take_screenshot_and_send_email(page, "点赞", browser_id, browser_index, total_browsers, "warming2")
                                await asyncio.sleep(random.uniform(2, 4))
                            else:
                                print("      未找到点赞按钮。")
                        except Exception as like_err:
                            print(f"      点赞时出错: {like_err}")

                    # --- 模拟 AI 评论 ---
                    if random.random() < WARMING2_COMMENT_PROBABILITY:
                        print("      尝试生成并发表 AI 评论...")
                        ai_comment = generate_ai_comment(tweet_text)
                        if ai_comment:
                            try:
                                # 使用更精确的选择器定位评论按钮
                                reply_button = await tweet_element.query_selector('button[data-testid="reply"]')
                                if not reply_button:
                                    # 备用选择器：通过aria-label定位
                                    reply_button = await tweet_element.query_selector('button[aria-label*="回复"]')
                                
                                if reply_button:
                                    await reply_button.scroll_into_view_if_needed()
                                    await asyncio.sleep(random.uniform(0.5, 1))
                                    await reply_button.click()
                                    print("        点击了回复按钮。")
                                    await asyncio.sleep(random.uniform(2.5, 4.5))

                                    # 等待回复输入框
                                    reply_text_area = await page.wait_for_selector("div[data-testid='tweetTextarea_0']", timeout=20000)
                                    print("        找到回复输入框。")

                                    filtered_comment = filter_non_bmp(ai_comment)
                                    if not filtered_comment:
                                        print("        AI 评论过滤后为空，跳过评论。")
                                        raise Exception("Filtered comment is empty")

                                    print(f"        过滤后的评论: {filtered_comment}")
                                    await reply_text_area.click()
                                    await asyncio.sleep(0.5)
                                    await reply_text_area.type(filtered_comment, delay=100)
                                    print(f"        输入评论。")
                                    await asyncio.sleep(random.uniform(1.5, 3))

                                    # 点击"回复"按钮 - 使用多种选择器尝试
                                    post_reply_button = None
                                    
                                    # 尝试多种选择器
                                    selectors = [
                                        "button[data-testid='tweetButtonInline']",
                                        "button[data-testid='tweetButton']", 
                                        "div[data-testid='tweetButton']",
                                        "button:has-text('回复')",
                                        "span:has-text('回复')",
                                        "button[role='button']:has-text('回复')",
                                        "div[role='button']:has-text('回复')"
                                    ]
                                    
                                    for selector in selectors:
                                        try:
                                            post_reply_button = await page.wait_for_selector(selector, timeout=5000)
                                            if post_reply_button:
                                                print(f"        找到回复按钮，使用选择器: {selector}")
                                                break
                                        except:
                                            continue
                                    
                                    if post_reply_button:
                                        await post_reply_button.click()
                                        print("        回复发布操作已执行。")
                                        # 评论成功后截图并发送邮件
                                        await take_screenshot_and_send_email(page, "评论", browser_id, browser_index, total_browsers, "warming2")
                                    else:
                                        print("        未找到回复按钮，尝试按Enter键发送")
                                        await reply_text_area.press('Enter')
                                        print("        通过Enter键发送回复。")
                                        # 评论成功后截图并发送邮件
                                        await take_screenshot_and_send_email(page, "评论", browser_id, browser_index, total_browsers, "warming2")
                                    
                                    await asyncio.sleep(random.uniform(4, 8))
                                else:
                                    print("        未找到回复按钮。")
                            except Exception as comment_err:
                                print(f"      发表评论时发生错误: {comment_err}")

                    # --- 模拟收藏 ---
                    if random.random() < WARMING2_BOOKMARK_PROBABILITY:
                        try:
                            bookmark_button = await tweet_element.query_selector("button[data-testid='bookmark']")
                            if bookmark_button:
                                print("      尝试收藏...")
                                await bookmark_button.scroll_into_view_if_needed()
                                await asyncio.sleep(random.uniform(0.5, 1))
                                await bookmark_button.click()
                                print("      收藏操作已执行。")
                                # 收藏成功后截图并发送邮件
                                await take_screenshot_and_send_email(page, "收藏", browser_id, browser_index, total_browsers, "warming2")
                                await asyncio.sleep(random.uniform(1, 3))
                            else:
                                print("      未找到收藏按钮。")
                        except Exception as bookmark_err:
                            print(f"      收藏时出错: {bookmark_err}")

                    # --- 模拟转发 ---
                    if random.random() < WARMING2_RETWEET_PROBABILITY:
                        try:
                            # 使用更精确的选择器定位转发按钮
                            retweet_button = await tweet_element.query_selector('button[data-testid="retweet"]')
                            if not retweet_button:
                                # 备用选择器：通过aria-label定位
                                retweet_button = await tweet_element.query_selector('button[aria-label*="转推"]')
                            
                            if retweet_button:
                                await retweet_button.scroll_into_view_if_needed()
                                await asyncio.sleep(random.uniform(0.5, 1))
                                await retweet_button.click()
                                print("        点击了转发按钮。")
                                await asyncio.sleep(random.uniform(1.5, 2.5))

                                # 等待"转帖"选项出现并点击
                                confirm_retweet_button = None
                                
                                # 尝试多种选择器定位"转帖"按钮
                                selectors = [
                                    "div[data-testid='retweetConfirm']",
                                    "button[data-testid='retweetConfirm']",
                                    "span:has-text('转帖')",
                                    "div:has-text('转帖')",
                                    "button:has-text('转帖')",
                                    "div[role='menuitem']:has-text('转帖')"
                                ]
                                
                                for selector in selectors:
                                    try:
                                        confirm_retweet_button = await page.wait_for_selector(selector, timeout=5000)
                                        if confirm_retweet_button:
                                            print(f"        找到转帖按钮，使用选择器: {selector}")
                                            break
                                    except:
                                        continue
                                
                                if confirm_retweet_button:
                                    await confirm_retweet_button.click()
                                    print("        转发操作已执行。")
                                    # 转发成功后截图并发送邮件
                                    await take_screenshot_and_send_email(page, "转发", browser_id, browser_index, total_browsers, "warming2")
                                else:
                                    print("        未找到转帖确认按钮。")
                                
                                await asyncio.sleep(random.uniform(2, 4))
                            else:
                                print("      未找到转发按钮。")
                        except Exception as retweet_err:
                            print(f"      转发时出错: {retweet_err}")

                    await asyncio.sleep(random.uniform(3, 8))

                except Exception as tweet_err:
                    print(f"  处理推文时出错: {tweet_err}")
                    continue

        except Exception as blogger_err:
            print(f"处理博主 '{blogger_username}' 时出错: {blogger_err}")
            continue

    print("\n--- 养号设置2预热完成 ---")
    return True

# --- 邮箱功能函数 ---
def send_email_with_screenshot(screenshot_path, action_type, browser_id=None, browser_index=None, total_browsers=None):
    """发送包含截图的邮件"""
    try:
        # 创建邮件对象
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = RECEIVER_EMAIL
        
        # 根据是否有浏览器信息设置不同的邮件主题和内容
        if browser_id and browser_index is not None and total_browsers is not None:
            msg['Subject'] = Header(f"推特{action_type}操作成功通知 - 窗口{browser_index+1}/{total_browsers}", 'utf-8')
            
            # 邮件正文
            body = f"""
推特自动化操作成功通知

操作类型：{action_type}
操作时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
浏览器ID：{browser_id}
当前窗口：第{browser_index+1}个窗口（共{total_browsers}个窗口）
进度：{browser_index+1}/{total_browsers} ({((browser_index+1)/total_browsers*100):.1f}%)

请查看附件中的截图。

此邮件由推特自动化程序自动发送。
            """
        else:
            msg['Subject'] = Header(f"推特{action_type}操作通知", 'utf-8')
            body = f"""
推特自动化操作通知

操作类型：{action_type}
操作时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

请查看附件中的截图。

此邮件由推特自动化程序自动发送。
            """
            
        msg.attach(MIMEText(body, 'plain', 'utf-8'))
        
        # 添加截图附件
        if screenshot_path and os.path.exists(screenshot_path):
            with open(screenshot_path, 'rb') as f:
                img_data = f.read()
                image = MIMEImage(img_data)
                image.add_header('Content-Disposition', 'attachment', filename=os.path.basename(screenshot_path))
                msg.attach(image)
        
        # 发送邮件
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, RECEIVER_EMAIL, msg.as_string())
        server.quit()
        
        if browser_id:
            print(f"邮件发送成功：{action_type}操作截图已发送到 {RECEIVER_EMAIL}（浏览器ID: {browser_id}，第{browser_index+1}个窗口）")
        else:
            print(f"邮件发送成功：{action_type}通知已发送到 {RECEIVER_EMAIL}")
        
        # 删除截图文件
        if screenshot_path:
            try:
                os.remove(screenshot_path)
                print(f"截图文件已删除：{screenshot_path}")
            except Exception as e:
                print(f"删除截图文件失败：{e}")
                
        return True
        
    except Exception as e:
        print(f"发送邮件失败：{e}")
        return False

async def take_screenshot_and_send_email(page, action_type, browser_id=None, browser_index=None, total_browsers=None, email_type="general"):
    """截图并发送邮件"""
    # 统一使用邮件发送概率
    if not EMAIL_ENABLED or random.random() > EMAIL_SEND_PROBABILITY:
        return
    
    try:
        # 生成截图文件名
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        if browser_id:
            screenshot_filename = f"twitter_{action_type}_{browser_id}_{timestamp}.png"
        else:
            screenshot_filename = f"twitter_{action_type}_{timestamp}.png"
        screenshot_path = os.path.join(SCREENSHOT_FOLDER, screenshot_filename)
        
        # 截图（限制尺寸：宽度最大1134px，高度最大756px）
        await page.screenshot(
            path=screenshot_path,
            clip={'x': 0, 'y': 0, 'width': 1134, 'height': 756}
        )
        print(f"截图已保存：{screenshot_path}")
        
        # 发送邮件
        send_email_with_screenshot(screenshot_path, action_type, browser_id, browser_index, total_browsers)
        
    except Exception as e:
        print(f"截图或发送邮件失败：{e}")

def send_completion_email(total_browsers, processed_count, success_count):
    """发送运行完成通知邮件（100%触发）"""
    try:
        global WINDOW_ERROR_STATS, ERROR_WINDOW_COUNT
        
        # 创建邮件对象
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = RECEIVER_EMAIL
        msg['Subject'] = Header("推特自动化程序运行完成通知", 'utf-8')
        
        # 计算成功率
        success_rate = (success_count / processed_count * 100) if processed_count > 0 else 0
        error_count = processed_count - success_count
        
        # 构建错误统计信息
        error_summary = ""
        if ERROR_WINDOW_COUNT > 0:
            error_summary = f"""

{'='*50}
窗口错误统计汇总
{'='*50}
发生错误的窗口总数：{ERROR_WINDOW_COUNT}
错误窗口详情：
"""
            for i, error in enumerate(WINDOW_ERROR_STATS, 1):
                error_summary += f"""
{i}. 窗口序号：{error['window_index']}
   浏览器ID：{error['browser_id']}
   错误类型：{error['error_type']}
   错误信息：{error['error_message']}
   发生时间：{error['timestamp']}
"""
        else:
            error_summary = f"""

{'='*50}
窗口错误统计汇总
{'='*50}
✅ 本次运行无窗口错误！所有窗口运行正常。
"""
        
        # 邮件正文
        body = f"""
推特自动化程序运行完成通知

运行完成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
总浏览器窗口数：{total_browsers}
实际处理窗口数：{processed_count}
成功操作窗口数：{success_count}
发生错误窗口数：{error_count}
成功率：{success_rate:.1f}%{error_summary}

{'='*50}
本次运行已完成！
{'='*50}

此邮件由推特自动化程序自动发送。
        """
        
        msg.attach(MIMEText(body, 'plain', 'utf-8'))
        
        # 发送邮件
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, RECEIVER_EMAIL, msg.as_string())
        server.quit()
        
        print(f"运行完成通知邮件发送成功：已发送到 {RECEIVER_EMAIL}")
        return True
        
    except Exception as e:
        print(f"发送运行完成通知邮件失败：{e}")
        return False

def send_warning_email(subject, message):
    """发送警告邮件（100%触发，不受概率影响）"""
    try:
        # 创建邮件对象
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = RECEIVER_EMAIL
        msg['Subject'] = Header(subject, 'utf-8')
        
        # 邮件正文
        body = f"""
{message}

发送时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

{'='*50}
此邮件由推特自动化程序自动发送。
{'='*50}
        """
        
        msg.attach(MIMEText(body, 'plain', 'utf-8'))
        
        # 发送邮件
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, RECEIVER_EMAIL, msg.as_string())
        server.quit()
        
        print(f"警告邮件发送成功：{subject}")
        return True
        
    except Exception as e:
        print(f"发送警告邮件失败：{e}")
        return False

def record_window_error(browser_id, browser_index, error_type, error_message):
    """记录窗口错误信息到全局统计列表"""
    global WINDOW_ERROR_STATS, ERROR_WINDOW_COUNT
    
    error_record = {
        "window_index": browser_index + 1,  # 窗口序号从1开始
        "browser_id": browser_id,
        "error_type": error_type,
        "error_message": error_message,
        "timestamp": datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }
    
    WINDOW_ERROR_STATS.append(error_record)
    ERROR_WINDOW_COUNT += 1
    
    print(f"已记录窗口错误：窗口{browser_index + 1} - {error_type}: {error_message}")

def send_error_email(error_message, error_details="", browser_id=None, browser_index=None, total_browsers=None):
    """发送错误邮件（100%触发，不受概率影响）"""
    try:
        # 记录错误到统计列表
        if browser_id and browser_index is not None:
            record_window_error(browser_id, browser_index, "运行错误", error_message)
        
        # 创建邮件对象
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = RECEIVER_EMAIL
        msg['Subject'] = Header("推特自动化程序运行错误通知", 'utf-8')
        
        # 构建窗口信息
        window_info = ""
        if browser_id and browser_index is not None and total_browsers is not None:
            window_info = f"\n窗口信息：\n- 浏览器ID：{browser_id}\n- 窗口序号：第 {browser_index + 1} 个，共 {total_browsers} 个\n"
        
        # 邮件正文
        body = f"""
推特自动化程序运行错误通知

错误信息：{error_message}
{window_info}
详细信息：
{error_details}

发生时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

{'='*50}
请检查程序运行状态！
{'='*50}

此邮件由推特自动化程序自动发送。
        """
        
        msg.attach(MIMEText(body, 'plain', 'utf-8'))
        
        # 发送邮件
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT)
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, RECEIVER_EMAIL, msg.as_string())
        server.quit()
        
        print(f"错误通知邮件发送成功：已发送到 {RECEIVER_EMAIL}")
        return True
        
    except Exception as e:
        print(f"发送错误通知邮件失败：{e}")
        return False

# --- 辅助函数：获取视频文件列表 ---
def get_video_files(folder_path):
    """获取文件夹下所有支持格式的视频文件，按修改时间排序。"""
    supported_formats = ('.mp4', '.mov', '.avi', '.wmv', '.mkv', '.flv')
    video_files = []
    try:
        file_list = sorted(
            [f for f in os.listdir(folder_path) if f.lower().endswith(supported_formats)],
            key=lambda x: os.path.getmtime(os.path.join(folder_path, x))
        )
        for filename in file_list:
            video_files.append(os.path.join(folder_path, filename))
    except FileNotFoundError:
        print(f"错误：找不到视频文件夹 {folder_path}")
    except Exception as e:
        print(f"错误：读取视频文件夹时出错: {e}")
    return video_files

# --- 辅助函数：通过比特浏览器 API 打开浏览器窗口 ---
def open_browser(browser_id):
    """调用比特浏览器 API 打开浏览器，返回 ChromeDriver 路径和调试地址。"""
    url = f"{BIT_API_URL}/browser/open"
    headers = {
        "X-API-KEY": BIT_API_TOKEN,
        "Content-Type": "application/json"
    }
    data = {"id": browser_id}
    try:
        response = requests.post(url, headers=headers, json=data, timeout=60)
        response.raise_for_status()
        result = response.json()

        if result.get("success") and result.get("data"):
            driver_path = result["data"].get("driver")
            ws_endpoint = result["data"].get("ws")
            http_endpoint = result["data"].get("http")

            debugger_address = http_endpoint
            if not debugger_address and ws_endpoint:
                try:
                    parsed_url = urlparse(ws_endpoint)
                    if parsed_url.hostname and parsed_url.port:
                        debugger_address = f"{parsed_url.hostname}:{parsed_url.port}"
                        print(f"注意：未找到 'http' 地址，已从 'ws' 地址解析调试地址: {debugger_address}")
                    else:
                        print(f"错误：无法从 WebSocket 端点 '{ws_endpoint}' 解析主机名或端口。")
                        return None, None, None
                except Exception as parse_err:
                    print(f"错误：解析 WebSocket 地址 '{ws_endpoint}' 时出错: {parse_err}")
                    return None, None, None

            if driver_path and debugger_address:
                print(f"成功打开浏览器 ID: {browser_id}")
                print(f"  ChromeDriver 路径: {driver_path}")
                print(f"  调试地址 (Debugger Address): {debugger_address}")
                if not os.path.exists(driver_path):
                    print(f"警告：API 返回的 ChromeDriver 路径不存在: {driver_path}")
                return driver_path, debugger_address, ws_endpoint
            else:
                missing = [f"'{field}'" for field, val in [("driver", driver_path), ("调试地址", debugger_address)] if not val]
                print(f"错误：API 响应缺少必要字段: {', '.join(missing)}。API 响应: {result}")
                return None, None, None
        else:
            print(f"错误：打开浏览器 {browser_id} 失败。API 响应: {result}")
            return None, None, None
    except requests.exceptions.RequestException as e:
        print(f"错误：调用比特浏览器 API 时出错 ({browser_id}): {e}")
        return None, None, None
    except Exception as e:
        print(f"错误：处理 API 响应时出错 ({browser_id}): {e}")
        return None, None, None

# --- 核心功能：发布推特视频 ---
async def post_twitter_video(page, video_path, tweet_text, browser_id=None, browser_index=None, total_browsers=None):
    """在 Twitter 上发布视频。"""
    try:
        print(f"\n--- 开始发布视频: {os.path.basename(video_path)} ---")
        await page.goto("https://twitter.com/compose/tweet", timeout=60000)
        
        # 添加页面聚焦
        try:
            await page.bring_to_front()
            await page.evaluate("window.focus()")
            print("发布页面已聚焦。")
        except Exception as focus_err:
            print(f"发布页面聚焦失败: {focus_err}")
        
        await asyncio.sleep(random.uniform(2, 4))

        # 等待媒体上传按钮
        media_button_selector = "input[data-testid='fileInput']"
        await page.wait_for_selector(media_button_selector, timeout=30000)
        print(f"找到媒体上传按钮，上传视频: {video_path}")
        await page.set_input_files(media_button_selector, video_path)
        print("视频文件路径已发送给 input 元素。")

        print("等待视频上传...")
        upload_wait_time = random.uniform(55, 65)  # 55-65秒随机
        print(f"等待 {upload_wait_time:.1f} 秒...")
        await asyncio.sleep(upload_wait_time)
        print("视频上传等待结束，尝试继续操作。")
        
        # 处理可能出现的"知道了"弹窗 - 多个备选方案
        print("检查并处理可能的'知道了'弹窗...")
        popup_handled = False
        
        # 方案1：根据用户提供的具体HTML结构查找
        try:
            popup_selector_1 = 'div[data-label-id="0"] span:has-text("知道了")'
            popup_element = await page.wait_for_selector(popup_selector_1, timeout=3000)
            if popup_element:
                await popup_element.click()
                print("方案1：成功点击'知道了'按钮（精确HTML结构匹配）")
                popup_handled = True
        except Exception as e:
            print(f"方案1失败: {e}")
        
        # 方案2：通过CSS类名查找
        if not popup_handled:
            try:
                popup_selector_2 = 'div.css-146c3p1 span:has-text("知道了")'
                popup_element = await page.wait_for_selector(popup_selector_2, timeout=3000)
                if popup_element:
                    await popup_element.click()
                    print("方案2：成功点击'知道了'按钮（CSS类名匹配）")
                    popup_handled = True
            except Exception as e:
                print(f"方案2失败: {e}")
        
        # 方案3：通过文本内容查找（最通用）
        if not popup_handled:
            try:
                popup_selector_3 = 'span:has-text("知道了")'
                popup_element = await page.wait_for_selector(popup_selector_3, timeout=3000)
                if popup_element:
                    await popup_element.click()
                    print("方案3：成功点击'知道了'按钮（文本内容匹配）")
                    popup_handled = True
            except Exception as e:
                print(f"方案3失败: {e}")
        
        # 方案4：通过按钮角色查找
        if not popup_handled:
            try:
                popup_selector_4 = 'button:has-text("知道了")'
                popup_element = await page.wait_for_selector(popup_selector_4, timeout=3000)
                if popup_element:
                    await popup_element.click()
                    print("方案4：成功点击'知道了'按钮（按钮角色匹配）")
                    popup_handled = True
            except Exception as e:
                print(f"方案4失败: {e}")
        
        # 方案5：通过div角色查找
        if not popup_handled:
            try:
                popup_selector_5 = 'div[role="button"]:has-text("知道了")'
                popup_element = await page.wait_for_selector(popup_selector_5, timeout=3000)
                if popup_element:
                    await popup_element.click()
                    print("方案5：成功点击'知道了'按钮（div按钮角色匹配）")
                    popup_handled = True
            except Exception as e:
                print(f"方案5失败: {e}")
        
        # 方案6：使用JavaScript强制查找和点击
        if not popup_handled:
            try:
                js_click_result = await page.evaluate("""
                    () => {
                        // 查找包含"知道了"文本的所有元素
                        const elements = Array.from(document.querySelectorAll('*')).filter(el => 
                            el.textContent && el.textContent.trim() === '知道了'
                        );
                        
                        if (elements.length > 0) {
                            // 点击第一个找到的元素
                            elements[0].click();
                            return true;
                        }
                        return false;
                    }
                """)
                
                if js_click_result:
                    print("方案6：成功通过JavaScript点击'知道了'按钮")
                    popup_handled = True
                else:
                    print("方案6：JavaScript未找到'知道了'按钮")
            except Exception as e:
                print(f"方案6失败: {e}")
        
        # 方案7：模糊匹配包含"知道"的元素
        if not popup_handled:
            try:
                popup_selector_7 = '*:has-text("知道")'
                popup_elements = await page.query_selector_all(popup_selector_7)
                for element in popup_elements:
                    try:
                        text_content = await element.text_content()
                        if text_content and "知道了" in text_content:
                            await element.click()
                            print("方案7：成功点击'知道了'按钮（模糊文本匹配）")
                            popup_handled = True
                            break
                    except:
                        continue
            except Exception as e:
                print(f"方案7失败: {e}")
        

        
        if popup_handled:
            print("'知道了'弹窗处理完成，继续视频发布流程")
            await asyncio.sleep(random.uniform(1, 2))  # 等待弹窗关闭
        else:
            print("未检测到'知道了'弹窗，或所有处理方案均失败，继续正常流程")

        if tweet_text:
            text_area_selector = "div[data-testid='tweetTextarea_0']"
            await page.wait_for_selector(text_area_selector, timeout=30000)
            await page.click(text_area_selector)
            await asyncio.sleep(random.uniform(0.5, 1.5))
            await page.type(text_area_selector, tweet_text, delay=100)
            print("推文内容已输入。")
            await asyncio.sleep(random.uniform(1, 2.5))

        # 尝试多种发布方法
        publish_success = False
        
        # 方法1：尝试点击发布按钮
        try:
            print("尝试方法1：点击发布按钮...")
            post_button_selector = "button[data-testid='tweetButton']"
            await page.wait_for_selector(post_button_selector, timeout=30000)
            
            # 尝试滚动到按钮位置
            post_button = await page.query_selector(post_button_selector)
            if post_button:
                await post_button.scroll_into_view_if_needed()
                await asyncio.sleep(1)
                
                # 尝试使用JavaScript点击
                try:
                    await page.evaluate("document.querySelector('button[data-testid=\"tweetButton\"]').click()")
                    print("通过JavaScript点击发布按钮成功。")
                    publish_success = True
                except Exception as js_err:
                    print(f"JavaScript点击失败: {js_err}")
                    
                    # 如果JavaScript点击失败，尝试普通点击
                    try:
                        await post_button.click(force=True)
                        print("通过force点击发布按钮成功。")
                        publish_success = True
                    except Exception as force_err:
                        print(f"force点击也失败: {force_err}")
            
        except Exception as click_err:
            print(f"点击发布按钮方法失败: {click_err}")
        
        # 方法2：如果点击失败，使用CTRL+Enter快捷键
        if not publish_success:
            try:
                print("尝试方法2：使用CTRL+Enter快捷键发布...")
                
                # 确保焦点在文本区域
                text_area_selector = "div[data-testid='tweetTextarea_0']"
                text_area = await page.query_selector(text_area_selector)
                if text_area:
                    await text_area.click()
                    await asyncio.sleep(0.5)
                    
                    # 使用CTRL+Enter快捷键
                    await page.keyboard.press('Control+Enter')
                    print("CTRL+Enter快捷键已执行。")
                    publish_success = True
                else:
                    print("未找到文本区域，无法使用快捷键。")
                    
            except Exception as shortcut_err:
                print(f"快捷键发布方法失败: {shortcut_err}")
        
        # 方法3：如果快捷键也失败，尝试其他选择器
        if not publish_success:
            try:
                print("尝试方法3：使用备用选择器...")
                
                # 尝试其他可能的发布按钮选择器
                alternative_selectors = [
                    "div[data-testid='tweetButton']",
                    "button[role='button']:has-text('发布')",
                    "button[role='button']:has-text('Post')",
                    "span:has-text('发布')",
                    "span:has-text('Post')"
                ]
                
                for selector in alternative_selectors:
                    try:
                        element = await page.wait_for_selector(selector, timeout=5000)
                        if element:
                            await element.click()
                            print(f"通过备用选择器 {selector} 点击成功。")
                            publish_success = True
                            break
                    except:
                        continue
                        
            except Exception as alt_err:
                print(f"备用选择器方法失败: {alt_err}")
        
        if publish_success:
            print("推文发布操作已执行。")
            # 发布视频成功后立即截图并发送邮件
            await take_screenshot_and_send_email(page, "发布视频", browser_id, browser_index, total_browsers)
            
            # 发布成功后关闭当前标签页
            try:
                await close_current_tab_with_shortcut(page)
                print("已使用快捷键关闭当前标签页")
            except Exception as close_err:
                print(f"关闭当前标签页失败: {close_err}")
            
            await asyncio.sleep(random.uniform(15, 25))
            return True
        else:
            print("所有发布方法都失败了。")
            return False
            
    except PlaywrightTimeoutError as e:
        print(f"错误：发布视频操作超时。 {e}")
        return False
    except Exception as e:
        print(f"错误：发布 Twitter 视频时发生未知错误: {e}")
        return False

async def post_twitter_ad(page, ad_content, browser_id, browser_index, total_browsers):
    """在 Twitter 上发布广告文案。"""
    try:
        print(f"\n--- 开始发布广告文案 ---")
        print(f"广告内容: {ad_content[:100]}...")
        
        # 方法1：直接导航到撰写推文页面（增加重试机制）
        compose_success = False
        for attempt in range(3):  # 最多重试3次
            try:
                print(f"正在导航到撰写推文页面... (尝试 {attempt + 1}/3)")
                await page.goto("https://x.com/compose/post", wait_until="domcontentloaded", timeout=60000)  # 增加超时时间到60秒
                print("成功进入撰写推文页面")
                await asyncio.sleep(random.uniform(2, 4))
                compose_success = True
                break
            except Exception as e:
                print(f"直接导航到撰写页面失败 (尝试 {attempt + 1}/3): {e}")
                if attempt < 2:  # 如果不是最后一次尝试
                    print("等待5秒后重试...")
                    await asyncio.sleep(5)
        
        # 方法2：如果直接导航失败，尝试首页+快捷键N（增加重试机制）
        if not compose_success:
            for attempt in range(3):  # 最多重试3次
                try:
                    print(f"正在导航到Twitter首页... (尝试 {attempt + 1}/3)")
                    await page.goto("https://twitter.com/home", wait_until="domcontentloaded", timeout=60000)  # 增加超时时间到60秒
                    print("成功进入Twitter首页，使用快捷键N打开撰写框")
                    await asyncio.sleep(random.uniform(2, 3))
                    
                    # 使用快捷键N打开撰写推文框
                    await page.keyboard.press('n')
                    await asyncio.sleep(random.uniform(1, 2))
                    print("已按下快捷键N")
                    compose_success = True
                    break
                except Exception as e:
                    print(f"首页+快捷键方法失败 (尝试 {attempt + 1}/3): {e}")
                    if attempt < 2:  # 如果不是最后一次尝试
                        print("等待5秒后重试...")
                        await asyncio.sleep(5)
        
        # 方法3：如果前两种方法都失败，尝试刷新当前页面并使用快捷键
        if not compose_success:
            try:
                print("尝试刷新当前页面并使用快捷键...")
                await page.reload(wait_until="domcontentloaded", timeout=60000)
                await asyncio.sleep(random.uniform(2, 3))
                await page.keyboard.press('n')
                await asyncio.sleep(random.uniform(1, 2))
                print("页面刷新+快捷键方法执行完成")
                compose_success = True
            except Exception as e:
                print(f"页面刷新+快捷键方法失败: {e}")
        
        # 方法4：如果所有导航方法都失败，尝试直接在当前页面查找输入框
        if not compose_success:
            try:
                print("尝试在当前页面直接查找推文输入框...")
                # 检查当前页面是否已经有输入框
                current_url = page.url
                print(f"当前页面URL: {current_url}")
                
                # 如果当前页面包含twitter/x域名，尝试直接查找输入框
                if "twitter.com" in current_url or "x.com" in current_url:
                    # 尝试使用快捷键打开撰写框
                    await page.keyboard.press('n')
                    await asyncio.sleep(random.uniform(2, 3))
                    print("在当前页面使用快捷键N")
                    compose_success = True
                else:
                    print("当前页面不是Twitter页面，无法继续")
            except Exception as e:
                print(f"当前页面查找方法失败: {e}")
        
        if not compose_success:
            print("所有导航方法都失败了，可能是网络连接问题")
            print("建议检查：1. 网络连接 2. 代理设置 3. Twitter是否可正常访问")
            return False
        
        await asyncio.sleep(random.uniform(1, 2))
        
        # 添加页面聚焦 - 参考视频发布的成功方法
        try:
            await page.bring_to_front()
            await page.evaluate("window.focus()")
            print("广告发布页面已聚焦。")
        except Exception as focus_err:
            print(f"广告发布页面聚焦失败: {focus_err}")
        
        await asyncio.sleep(random.uniform(1, 2))
        
        # 查找并点击撰写推文的文本框 - 使用多种选择器尝试
        text_area = None
        text_area_selectors = [
             'div[data-testid="tweetTextarea_0"]',  # 原始选择器
             'div[data-offset-key*="-0-0"][class*="public-DraftStyleDefault-block"]',  # 用户提供的结构
             'div[contenteditable="true"][data-testid="tweetTextarea_0"]',  # 可编辑文本区域
             'div[role="textbox"][data-testid="tweetTextarea_0"]',  # 文本框角色
             'div[data-testid="tweetTextarea_0"] div[data-offset-key]',  # 嵌套结构
             'div.public-DraftStyleDefault-block',  # 类名选择器
             '[data-testid="tweetTextarea_0"]',  # 通用testid选择器
             'div[contenteditable="true"]',  # 任何可编辑div
             'div[role="textbox"]',  # 任何文本框角色
             'textarea',  # 标准文本区域
             'div[data-testid*="tweet"][contenteditable="true"]',  # 包含tweet的可编辑元素
             'div[aria-label*="推文"]',  # 中文推文标签
             'div[aria-label*="Tweet"]'  # 英文推文标签
         ]
        
        print("尝试定位推文输入框...")
        for i, selector in enumerate(text_area_selectors):
            try:
                print(f"尝试选择器 {i+1}: {selector}")
                text_area = await page.wait_for_selector(selector, timeout=8000)
                if text_area:
                    print(f"成功找到输入框，使用选择器: {selector}")
                    break
            except Exception as e:
                print(f"选择器 {selector} 失败: {e}")
                continue
        
        if text_area:
            # 尝试点击输入框
            try:
                await text_area.click()
                print("成功点击输入框")
            except Exception as e:
                print(f"点击输入框失败，尝试聚焦: {e}")
                try:
                    await text_area.focus()
                    print("成功聚焦输入框")
                except Exception as focus_err:
                    print(f"聚焦输入框也失败: {focus_err}")
            
            await asyncio.sleep(random.uniform(1, 2))
            
            # 输入广告文案 - 参考视频发布的成功方法
            input_success = False
            
            # 方法1：使用与视频发布相同的方法 - page.type()
            try:
                # 先点击输入框确保聚焦
                await text_area.click()
                await asyncio.sleep(random.uniform(0.5, 1.5))
                
                # 使用page.type方法，参考视频发布的成功实现
                text_area_selector = None
                # 获取当前成功的选择器
                for selector in text_area_selectors:
                    try:
                        if await page.query_selector(selector):
                            text_area_selector = selector
                            break
                    except:
                        continue
                
                if text_area_selector:
                    await page.type(text_area_selector, ad_content, delay=100)
                    print("使用page.type方法输入文案成功（参考视频发布方法）")
                    input_success = True
                else:
                    print("无法获取有效的选择器用于page.type")
            except Exception as e:
                print(f"page.type方法失败: {e}")
            
            # 方法2：如果page.type失败，尝试element.type方法
            if not input_success:
                try:
                    await text_area.clear()
                    await text_area.type(ad_content, delay=100)
                    print("使用element.type方法输入文案成功")
                    input_success = True
                except Exception as e:
                    print(f"element.type方法失败: {e}")
            
            # 方法3：使用fill方法作为备用
            if not input_success:
                try:
                    await text_area.fill(ad_content)
                    print("使用fill方法输入文案成功")
                    input_success = True
                except Exception as e:
                    print(f"fill方法失败: {e}")
            
            # 方法4：使用键盘输入
            if not input_success:
                try:
                    await page.keyboard.press('Control+a')  # 全选
                    await asyncio.sleep(0.5)
                    await page.keyboard.type(ad_content)
                    print("使用键盘输入文案成功")
                    input_success = True
                except Exception as e:
                    print(f"键盘输入方法失败: {e}")
            
            if not input_success:
                print("所有输入方法都失败了")
                return False
               
            await asyncio.sleep(random.uniform(2, 4))
            
            print("广告文案已输入，准备发布...")
            
            # 发布广告
            publish_success = False
            
            # 方法1：尝试标准发布按钮
            try:
                publish_button = await page.wait_for_selector('button[data-testid="tweetButtonInline"]', timeout=10000)
                if publish_button:
                    await publish_button.click()
                    print("通过标准发布按钮点击成功。")
                    publish_success = True
            except Exception as e:
                print(f"标准发布按钮方法失败: {e}")
            
            # 方法2：如果标准按钮失败，尝试快捷键
            if not publish_success:
                try:
                    print("尝试使用快捷键 Ctrl+Enter 发布...")
                    await page.keyboard.press('Control+Enter')
                    await asyncio.sleep(2)
                    publish_success = True
                except Exception as shortcut_err:
                    print(f"快捷键发布方法失败: {shortcut_err}")
            
            # 方法3：备用选择器
            if not publish_success:
                try:
                    print("尝试备用选择器...")
                    alternative_selectors = [
                        "div[data-testid='tweetButton']",
                        "button[role='button']:has-text('发布')",
                        "button[role='button']:has-text('Post')",
                        "span:has-text('发布')",
                        "span:has-text('Post')"
                    ]
                    
                    for selector in alternative_selectors:
                        try:
                            element = await page.wait_for_selector(selector, timeout=5000)
                            if element:
                                await element.click()
                                print(f"通过备用选择器 {selector} 点击成功。")
                                publish_success = True
                                break
                        except:
                            continue
                except Exception as alt_err:
                    print(f"备用选择器方法失败: {alt_err}")
            
            if publish_success:
                print("广告发布操作已执行，验证发布状态...")
                
                # 等待一下让页面响应
                await asyncio.sleep(3)
                
                # 验证发布是否成功 - 检查是否还有输入框内容或出现成功提示
                try:
                    # 检查输入框是否已清空（发布成功的标志）
                    current_text_area = await page.query_selector('div[data-testid="tweetTextarea_0"]')
                    if current_text_area:
                        content = await current_text_area.inner_text()
                        if not content.strip():  # 输入框已清空
                            print("验证成功：输入框已清空，广告发布成功")
                        else:
                            print(f"警告：输入框仍有内容，可能发布失败: {content[:50]}...")
                    
                    # 广告发布成功后截图并发送邮件
                    await take_screenshot_and_send_email(page, "发布广告", browser_id, browser_index, total_browsers)
                    
                    # 发布成功后关闭当前标签页
                    try:
                        await close_current_tab_with_shortcut(page)
                        print("已使用快捷键关闭当前标签页")
                    except Exception as close_err:
                        print(f"关闭当前标签页失败: {close_err}")
                    
                    await asyncio.sleep(random.uniform(10, 20))
                    return True
                except Exception as verify_err:
                    print(f"验证发布状态时出错: {verify_err}")
                    # 即使验证失败，仍然认为发布成功（因为点击操作已执行）
                    await take_screenshot_and_send_email(page, "发布广告", browser_id, browser_index, total_browsers)
                    
                    # 发布成功后关闭当前标签页
                    try:
                        await close_current_tab_with_shortcut(page)
                        print("已使用快捷键关闭当前标签页")
                    except Exception as close_err:
                        print(f"关闭当前标签页失败: {close_err}")
                    
                    await asyncio.sleep(random.uniform(10, 20))
                    return True
            else:
                print("所有广告发布方法都失败了。")
                return False
        else:
            print("未找到文本输入区域，尝试刷新页面重试...")
            try:
                await page.reload(wait_until="networkidle", timeout=30000)
                await asyncio.sleep(random.uniform(2, 4))
                
                # 重新尝试定位输入框
                for i, selector in enumerate(text_area_selectors[:3]):  # 只尝试前3个最可能的选择器
                    try:
                        print(f"刷新后重试选择器: {selector}")
                        text_area = await page.wait_for_selector(selector, timeout=5000)
                        if text_area:
                            print(f"刷新后成功找到输入框: {selector}")
                            await text_area.click()
                            await asyncio.sleep(1)
                            await text_area.fill(ad_content)
                            print("刷新后成功输入文案")
                            break
                    except Exception as e:
                        print(f"刷新后选择器 {selector} 仍然失败: {e}")
                        continue
                else:
                    print("刷新后仍然无法找到输入框")
                    return False
            except Exception as refresh_err:
                print(f"页面刷新失败: {refresh_err}")
                return False
            
    except PlaywrightTimeoutError as e:
        print(f"错误：发布广告操作超时。 {e}")
        return False
    except Exception as e:
        print(f"错误：发布 Twitter 广告时发生未知错误: {e}")
        traceback.print_exc()
        return False

# --- 辅助函数：关闭浏览器中的网页 ---
async def close_current_tab_with_shortcut(page):
    """使用快捷键 Ctrl+W 关闭当前网页标签。"""
    print("--- 尝试使用快捷键关闭当前网页标签 ---")
    try:
        # 使用 Ctrl+W 快捷键关闭当前标签页
        await page.keyboard.press('Control+w')
        print("已执行 Ctrl+W 快捷键关闭当前标签页")
        await asyncio.sleep(1)  # 等待标签页关闭
        return True
    except Exception as e:
        print(f"使用快捷键关闭标签页时出错: {e}")
        return False

async def close_browser_tabs(browser_id):
    """已移除关闭网页标签的API调用，因为该API返回404错误。"""
    print(f"--- 跳过关闭浏览器 {browser_id} 中的网页标签（API不可用）---")
    # 注意：关闭网页标签的API已被移除，因为返回404错误
    # 现在只使用快捷键方式关闭当前标签页
    return True

# --- 辅助函数：通过比特浏览器 API 关闭浏览器窗口 ---
async def close_browser(browser_id):
    """调用比特浏览器 API 关闭指定浏览器窗口。"""
    print(f"--- 尝试通过 API 关闭浏览器 ID: {browser_id} ---")
    
    # 注意：已移除关闭网页标签的API调用，因为该API返回404错误
    # 直接关闭浏览器窗口
    url = f"{BIT_API_URL}/browser/close"
    headers = {
        "X-API-KEY": BIT_API_TOKEN,
        "Content-Type": "application/json"
    }
    data = {"id": browser_id}
    try:
        response = requests.post(url, headers=headers, json=data, timeout=30)
        response.raise_for_status()
        result = response.json()

        if result.get("success"):
            print(f"成功发送关闭命令给浏览器 ID: {browser_id}。")
        else:
            print(f"警告：关闭浏览器 {browser_id} 的 API 命令可能未成功执行。API 响应: {result}")
        return True
    except requests.exceptions.RequestException as e:
        print(f"错误：调用比特浏览器关闭 API 时出错 ({browser_id}): {e}")
        return False
    except Exception as e:
        print(f"错误：处理关闭 API 响应时出错 ({browser_id}): {e}")
        return False

# --- 辅助函数：检查并启动比特浏览器 ---
def check_and_start_bitbrowser():
    """检查比特浏览器 API，若不可访问则尝试启动。"""
    print("--- 正在检查比特浏览器状态 ---")
    api_check_url = BIT_API_URL + "/"
    try:
        response = requests.get(api_check_url, timeout=5)
        print(f"比特浏览器 API 响应状态码: {response.status_code}. API 似乎已在运行。")
        return True
    except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
        print(f"无法连接到比特浏览器 API ({api_check_url}): {e}")
        print("尝试启动比特浏览器...")

        if not os.path.exists(BIT_BROWSER_EXE_PATH):
            print(f"错误：比特浏览器可执行文件未找到: {BIT_BROWSER_EXE_PATH}")
            print("请确保路径正确，或手动启动比特浏览器。")
            return False

        try:
            subprocess.Popen([BIT_BROWSER_EXE_PATH])
            print(f"已尝试启动比特浏览器: {BIT_BROWSER_EXE_PATH}")
            print("等待 60 秒让比特浏览器加载...")
            time.sleep(60)
            print("等待结束。假设比特浏览器已成功启动，继续执行脚本。")
            return True
        except Exception as start_err:
            print(f"启动比特浏览器时出错: {start_err}")
            return False

def update_config(config_dict):
    """更新全局配置"""
    global VIDEO_FOLDER, COMMENT_EXCEL_PATH, COMMENT_SHEET_NAME, COMMENT_COLUMN_INDEX
    global BIT_BROWSER_EXE_PATH, BROWSER_IDS, ENABLE_WARMING, ENABLE_WARMING2, DEEPSEEK_API_KEY
    global WARMING_KEYWORDS_COUNT, WARMING_TWEETS_PER_KEYWORD, WARMING_SCROLL_COUNT_MIN
    global WARMING_SCROLL_COUNT_MAX, WARMING_LIKE_PROBABILITY, WARMING_LIKE_MIN_COUNT
    global WARMING_COMMENT_PROBABILITY, WARMING_BOOKMARK_PROBABILITY, WARMING_RETWEET_PROBABILITY
    global POST_VIDEO_PROBABILITY, KEYWORDS, POLITICAL_KEYWORDS
    global WARMING2_KEYWORDS_COUNT, WARMING2_TWEETS_PER_KEYWORD, WARMING2_SCROLL_COUNT_MIN
    global WARMING2_SCROLL_COUNT_MAX, WARMING2_LIKE_PROBABILITY, WARMING2_COMMENT_PROBABILITY
    global WARMING2_BOOKMARK_PROBABILITY, WARMING2_RETWEET_PROBABILITY, WARMING2_FOLLOW_PROBABILITY
    global WARMING2_BLOGGER_USERNAMES, WARMING2_TWEETS_PER_BLOGGER
    global WARMING2_BLOGGER_COUNT_MIN, WARMING2_BLOGGER_COUNT_MAX, WARMING2_LATEST_TWEETS_MODE
    global ENABLE_AI_TITLE_PROCESSING, AI_TITLE_FALLBACK_ENABLED, AI_VIDEO_BASED_TITLE
    # 新增全局变量
    global EMAIL_ENABLED, EMAIL_SEND_PROBABILITY
    global SMTP_SERVER, SMTP_PORT, SENDER_EMAIL, SENDER_PASSWORD, RECEIVER_EMAIL
    global ENABLE_SCHEDULER, ENABLE_IMMEDIATE_START, SCHEDULE_TIMES, SCHEDULE_RANDOM_DELAY_MINUTES
    global CLOSE_BROWSER_AFTER_COMPLETION, SCROLL_WAIT_MIN, SCROLL_WAIT_MAX
    # 添加缺少的全局变量声明
    global BIT_API_URL, BIT_API_TOKEN, DEEPSEEK_API_URL, DEEPSEEK_MODEL_NAME
    global AI_COMMENT_SYSTEM_PROMPT, AI_COMMENT_USER_PROMPT
    global AI_TITLE_REWRITE_SYSTEM_PROMPT, AI_TITLE_REWRITE_USER_PROMPT
    global AI_TITLE_GENERATE_SYSTEM_PROMPT, AI_TITLE_GENERATE_USER_PROMPT
    global AI_AD_REWRITE_SYSTEM_PROMPT, AI_AD_REWRITE_USER_PROMPT
    global AD_EXCEL_PATH, AD_SHEET_NAME, AD_COLUMN_INDEX, AD_SELECTION_MODE, AD_FIXED_ROW_INDEX, AD_SEND_PROBABILITY
    global SCREENSHOT_FOLDER

    VIDEO_FOLDER = config_dict.get("VIDEO_FOLDER", VIDEO_FOLDER)
    COMMENT_EXCEL_PATH = config_dict.get("COMMENT_EXCEL_PATH", COMMENT_EXCEL_PATH)
    COMMENT_SHEET_NAME = config_dict.get("COMMENT_SHEET_NAME", COMMENT_SHEET_NAME)
    COMMENT_COLUMN_INDEX = config_dict.get("COMMENT_COLUMN_INDEX", COMMENT_COLUMN_INDEX)
    BIT_BROWSER_EXE_PATH = config_dict.get("BIT_BROWSER_EXE_PATH", BIT_BROWSER_EXE_PATH)
    BROWSER_IDS = config_dict.get("BROWSER_IDS", BROWSER_IDS)
    ENABLE_WARMING = config_dict.get("ENABLE_WARMING", ENABLE_WARMING)
    ENABLE_WARMING2 = config_dict.get("ENABLE_WARMING2", ENABLE_WARMING2)
    DEEPSEEK_API_KEY = config_dict.get("DEEPSEEK_API_KEY", DEEPSEEK_API_KEY)
    WARMING_KEYWORDS_COUNT = config_dict.get("WARMING_KEYWORDS_COUNT", WARMING_KEYWORDS_COUNT)
    WARMING_TWEETS_PER_KEYWORD = config_dict.get("WARMING_TWEETS_PER_KEYWORD", WARMING_TWEETS_PER_KEYWORD)
    WARMING_SCROLL_COUNT_MIN = config_dict.get("WARMING_SCROLL_COUNT_MIN", WARMING_SCROLL_COUNT_MIN)
    WARMING_SCROLL_COUNT_MAX = config_dict.get("WARMING_SCROLL_COUNT_MAX", WARMING_SCROLL_COUNT_MAX)
    WARMING_LIKE_PROBABILITY = config_dict.get("WARMING_LIKE_PROBABILITY", WARMING_LIKE_PROBABILITY)
    WARMING_LIKE_MIN_COUNT = config_dict.get("WARMING_LIKE_MIN_COUNT", WARMING_LIKE_MIN_COUNT)
    WARMING_COMMENT_PROBABILITY = config_dict.get("WARMING_COMMENT_PROBABILITY", WARMING_COMMENT_PROBABILITY)
    WARMING_BOOKMARK_PROBABILITY = config_dict.get("WARMING_BOOKMARK_PROBABILITY", WARMING_BOOKMARK_PROBABILITY)
    WARMING_RETWEET_PROBABILITY = config_dict.get("WARMING_RETWEET_PROBABILITY", WARMING_RETWEET_PROBABILITY)
    POST_VIDEO_PROBABILITY = config_dict.get("POST_VIDEO_PROBABILITY", POST_VIDEO_PROBABILITY)
    KEYWORDS = config_dict.get("KEYWORDS", KEYWORDS)
    POLITICAL_KEYWORDS = config_dict.get("POLITICAL_KEYWORDS", POLITICAL_KEYWORDS)
    
    # 养号设置2配置更新
    WARMING2_KEYWORDS_COUNT = config_dict.get("WARMING2_KEYWORDS_COUNT", WARMING2_KEYWORDS_COUNT)
    WARMING2_TWEETS_PER_KEYWORD = config_dict.get("WARMING2_TWEETS_PER_KEYWORD", WARMING2_TWEETS_PER_KEYWORD)
    WARMING2_SCROLL_COUNT_MIN = config_dict.get("WARMING2_SCROLL_COUNT_MIN", WARMING2_SCROLL_COUNT_MIN)
    WARMING2_SCROLL_COUNT_MAX = config_dict.get("WARMING2_SCROLL_COUNT_MAX", WARMING2_SCROLL_COUNT_MAX)
    WARMING2_LIKE_PROBABILITY = config_dict.get("WARMING2_LIKE_PROBABILITY", WARMING2_LIKE_PROBABILITY)
    WARMING2_COMMENT_PROBABILITY = config_dict.get("WARMING2_COMMENT_PROBABILITY", WARMING2_COMMENT_PROBABILITY)
    WARMING2_BOOKMARK_PROBABILITY = config_dict.get("WARMING2_BOOKMARK_PROBABILITY", WARMING2_BOOKMARK_PROBABILITY)
    WARMING2_RETWEET_PROBABILITY = config_dict.get("WARMING2_RETWEET_PROBABILITY", WARMING2_RETWEET_PROBABILITY)
    WARMING2_FOLLOW_PROBABILITY = config_dict.get("WARMING2_FOLLOW_PROBABILITY", WARMING2_FOLLOW_PROBABILITY)
    WARMING2_BLOGGER_USERNAMES = config_dict.get("WARMING2_BLOGGER_USERNAMES", WARMING2_BLOGGER_USERNAMES)
    WARMING2_TWEETS_PER_BLOGGER = config_dict.get("WARMING2_TWEETS_PER_BLOGGER", WARMING2_TWEETS_PER_BLOGGER)
    WARMING2_BLOGGER_COUNT_MIN = config_dict.get("WARMING2_BLOGGER_COUNT_MIN", WARMING2_BLOGGER_COUNT_MIN)
    WARMING2_BLOGGER_COUNT_MAX = config_dict.get("WARMING2_BLOGGER_COUNT_MAX", WARMING2_BLOGGER_COUNT_MAX)
    WARMING2_LATEST_TWEETS_MODE = config_dict.get("WARMING2_LATEST_TWEETS_MODE", WARMING2_LATEST_TWEETS_MODE)
    
    ENABLE_AI_TITLE_PROCESSING = config_dict.get("ENABLE_AI_TITLE_PROCESSING", ENABLE_AI_TITLE_PROCESSING)
    AI_TITLE_FALLBACK_ENABLED = config_dict.get("AI_TITLE_FALLBACK_ENABLED", AI_TITLE_FALLBACK_ENABLED)
    AI_VIDEO_BASED_TITLE = config_dict.get("AI_VIDEO_BASED_TITLE", AI_VIDEO_BASED_TITLE)
    
    # 新增配置更新
    EMAIL_ENABLED = config_dict.get("EMAIL_ENABLED", EMAIL_ENABLED)
    EMAIL_SEND_PROBABILITY = config_dict.get("EMAIL_SEND_PROBABILITY", EMAIL_SEND_PROBABILITY)
    SMTP_SERVER = config_dict.get("SMTP_SERVER", SMTP_SERVER)
    SMTP_PORT = config_dict.get("SMTP_PORT", SMTP_PORT)
    SENDER_EMAIL = config_dict.get("SENDER_EMAIL", SENDER_EMAIL)
    SENDER_PASSWORD = config_dict.get("SENDER_PASSWORD", SENDER_PASSWORD)
    RECEIVER_EMAIL = config_dict.get("RECEIVER_EMAIL", RECEIVER_EMAIL)
    
    ENABLE_SCHEDULER = config_dict.get("ENABLE_SCHEDULER", ENABLE_SCHEDULER)
    ENABLE_IMMEDIATE_START = config_dict.get("ENABLE_IMMEDIATE_START", ENABLE_IMMEDIATE_START)
    SCHEDULE_TIMES = config_dict.get("SCHEDULE_TIMES", SCHEDULE_TIMES)
    SCHEDULE_RANDOM_DELAY_MINUTES = config_dict.get("SCHEDULE_RANDOM_DELAY_MINUTES", SCHEDULE_RANDOM_DELAY_MINUTES)
    
    CLOSE_BROWSER_AFTER_COMPLETION = config_dict.get("CLOSE_BROWSER_AFTER_COMPLETION", False)
    SCROLL_WAIT_MIN = config_dict.get("SCROLL_WAIT_MIN", 3)
    SCROLL_WAIT_MAX = config_dict.get("SCROLL_WAIT_MAX", 6)
    
    # 添加缺少的配置更新
    BIT_API_URL = config_dict.get("BIT_API_URL", BIT_API_URL)
    BIT_API_TOKEN = config_dict.get("BIT_API_TOKEN", BIT_API_TOKEN)
    DEEPSEEK_API_URL = config_dict.get("DEEPSEEK_API_URL", DEEPSEEK_API_URL)
    DEEPSEEK_MODEL_NAME = config_dict.get("DEEPSEEK_MODEL_NAME", DEEPSEEK_MODEL_NAME)
    
    # AI指令词配置更新
    AI_COMMENT_SYSTEM_PROMPT = config_dict.get("AI_COMMENT_SYSTEM_PROMPT", "You are a helpful assistant that generates concise, single-sentence comments.")
    AI_COMMENT_USER_PROMPT = config_dict.get("AI_COMMENT_USER_PROMPT", "请针对以下推文内容生成一条简短的评论...")
    AI_TITLE_REWRITE_SYSTEM_PROMPT = config_dict.get("AI_TITLE_REWRITE_SYSTEM_PROMPT", "You are a creative social media content creator...")
    AI_TITLE_REWRITE_USER_PROMPT = config_dict.get("AI_TITLE_REWRITE_USER_PROMPT", "请根据以下文案进行二次创作...")
    AI_TITLE_GENERATE_SYSTEM_PROMPT = config_dict.get("AI_TITLE_GENERATE_SYSTEM_PROMPT", "You are a creative social media content creator...")
    AI_TITLE_GENERATE_USER_PROMPT = config_dict.get("AI_TITLE_GENERATE_USER_PROMPT", "请根据以下关键词创作一条推特文案...")
    
    # 广告AI指令词配置更新
    AI_AD_REWRITE_SYSTEM_PROMPT = config_dict.get("AI_AD_REWRITE_SYSTEM_PROMPT", "You are a creative social media content creator specialized in Twitter advertising posts.")
    AI_AD_REWRITE_USER_PROMPT = config_dict.get("AI_AD_REWRITE_USER_PROMPT", "请对以下广告文案进行二次创作...")
    
    # 广告配置更新
    AD_EXCEL_PATH = config_dict.get("AD_EXCEL_PATH", AD_EXCEL_PATH)
    AD_SHEET_NAME = config_dict.get("AD_SHEET_NAME", AD_SHEET_NAME)
    AD_COLUMN_INDEX = config_dict.get("AD_COLUMN_INDEX", AD_COLUMN_INDEX)
    AD_SELECTION_MODE = config_dict.get("AD_SELECTION_MODE", AD_SELECTION_MODE)
    AD_FIXED_ROW_INDEX = config_dict.get("AD_FIXED_ROW_INDEX", AD_FIXED_ROW_INDEX)
    AD_SEND_PROBABILITY = config_dict.get("AD_SEND_PROBABILITY", AD_SEND_PROBABILITY)
    
    SCREENSHOT_FOLDER = config_dict.get("SCREENSHOT_FOLDER", SCREENSHOT_FOLDER)

async def main(config_dict=None):
    """运行主程序，可选接收配置字典"""
    # 初始化错误统计变量
    global WINDOW_ERROR_STATS, ERROR_WINDOW_COUNT
    WINDOW_ERROR_STATS = []  # 重置错误统计列表
    ERROR_WINDOW_COUNT = 0   # 重置错误计数
    print("已初始化窗口错误统计系统")
    
    # 腾讯文档权限验证
    if not validate_feishu_permission():
        error_msg = "腾讯文档权限验证失败，程序无法继续运行"
        print(error_msg)
        raise Exception(error_msg)
    
    if config_dict:
        update_config(config_dict)

    if not check_and_start_bitbrowser():
        print("\n错误：无法启动或连接到比特浏览器。请检查配置或手动启动。脚本将退出。")
        return

    comment_list = []
    try:
        print(f"正在从 {COMMENT_EXCEL_PATH} 加载评论...")
        print(f"=== Excel读取调试信息 ===")
        print(f"文件路径: {COMMENT_EXCEL_PATH}")
        print(f"工作表名称: {COMMENT_SHEET_NAME}")
        print(f"列索引: {COMMENT_COLUMN_INDEX}")
        print(f"文件是否存在: {os.path.exists(COMMENT_EXCEL_PATH)}")
        
        # 首先读取整个Excel文件以获取完整信息
        df_full = pd.read_excel(COMMENT_EXCEL_PATH, sheet_name=COMMENT_SHEET_NAME, header=None)
        print(f"Excel文件总行数: {len(df_full)}")
        print(f"Excel文件总列数: {len(df_full.columns)}")
        
        # 检查列索引是否有效
        if COMMENT_COLUMN_INDEX >= len(df_full.columns):
            print(f"错误：列索引 {COMMENT_COLUMN_INDEX} 超出范围（总列数: {len(df_full.columns)}）")
            return
        
        # 获取指定列的所有数据
        target_column = df_full.iloc[:, COMMENT_COLUMN_INDEX]
        print(f"目标列总行数: {len(target_column)}")
        print(f"目标列非空行数: {target_column.notna().sum()}")
        print(f"目标列空值行数: {target_column.isna().sum()}")
        
        # 改进的数据处理方法 - 更宽松的数据提取
        comment_list = []
        skipped_empty = 0
        skipped_na = 0
        skipped_invalid = 0
        
        for i, item in enumerate(target_column):
            # 更宽松的非空检查
            if pd.notna(item) and item is not None:
                # 转换为字符串并清理
                str_item = str(item).strip()
                
                # 过滤掉明显无效的数据
                if (str_item and 
                    str_item.lower() not in ['nan', 'none', 'null', '#n/a', '#value!', '#ref!'] and
                    len(str_item) > 0):
                    comment_list.append(str_item)
                else:
                    skipped_invalid += 1
                    if i < 5:  # 只显示前5个无效数据的调试信息
                        print(f"跳过无效数据，行 {i+1}: {repr(item)} -> {repr(str_item)}")
            else:
                skipped_na += 1
                if i < 5:  # 只显示前5个空值的调试信息
                    print(f"跳过空值，行 {i+1}: {repr(item)}")
        
        # 额外尝试：如果结果仍然不理想，尝试更激进的方法
        if len(comment_list) < 50:  # 如果少于50条，可能有问题
            print(f"\n警告：评论数量较少({len(comment_list)}条)，尝试更宽松的提取方法...")
            
            # 重新尝试，几乎不过滤任何数据
            alternative_list = []
            for i, item in enumerate(target_column):
                if item is not None and not pd.isna(item):
                    str_item = str(item).strip()
                    if len(str_item) >= 1:  # 只要有至少1个字符就保留
                        alternative_list.append(str_item)
            
            if len(alternative_list) > len(comment_list):
                print(f"宽松方法找到 {len(alternative_list)} 条数据，采用宽松方法结果")
                comment_list = alternative_list
                skipped_invalid = len(target_column) - len(alternative_list) - skipped_na
        
        print(f"处理结果统计:")
        print(f"- 有效评论: {len(comment_list)} 条")
        print(f"- 跳过空值: {skipped_na} 条")
        print(f"- 跳过空字符串: {skipped_empty} 条")
        print(f"- 总处理行数: {len(target_column)} 行")
        
        if comment_list:
            print(f"成功加载 {len(comment_list)} 条评论。")
            # 显示前3条评论作为验证
            print("前3条评论预览:")
            for i, comment in enumerate(comment_list[:3]):
                preview = comment[:50] + "..." if len(comment) > 50 else comment
                print(f"  {i+1}: {preview}")
        else:
            print(f"警告：未能从 Excel 文件中加载任何评论。")
            
    except FileNotFoundError:
        print(f"错误：找不到评论 Excel 文件: {COMMENT_EXCEL_PATH}。")
    except ImportError:
        print("错误：需要安装 pandas 和 openpyxl。请运行 'pip install pandas openpyxl'。")
        return
    except Exception as e:
        print(f"错误：加载评论 Excel 文件时出错: {e}。")
        import traceback
        traceback.print_exc()

    initial_video_files = get_video_files(VIDEO_FOLDER)
    video_count = len(initial_video_files)
    
    # 检查视频文件数量并发送相应邮件
    if video_count == 0:
        print("错误：视频文件夹为空或无法访问，跳过本次运行。")
        send_warning_email("视频文件夹为空警告", f"视频文件夹 {VIDEO_FOLDER} 中没有找到任何视频文件，本次运行已跳过。")
        return
    elif video_count < 10:
        print(f"警告：视频文件数量较少（{video_count}个），发送警告邮件。")
        send_warning_email("视频文件数量不足警告", f"视频文件夹 {VIDEO_FOLDER} 中仅有 {video_count} 个视频文件（少于10个），请及时补充视频文件。")

    print(f"找到 {len(initial_video_files)} 个视频文件待处理。")
    print(f"将尝试为 {len(BROWSER_IDS)} 个浏览器配置文件发布推文。")

    videos_to_process = list(initial_video_files)
    processed_browser_count = 0
    success_count = 0  # 成功操作的浏览器数量
    total_browsers = len(BROWSER_IDS)  # 总浏览器数量

    async with async_playwright() as p:
        while processed_browser_count < len(BROWSER_IDS) and videos_to_process:
            browser_id = BROWSER_IDS[processed_browser_count]
            current_browser_index = processed_browser_count  # 当前浏览器索引

            if not videos_to_process:
                print("警告：没有更多视频可供发布。")
                break

            current_video = videos_to_process[0]

            print(f"\n{'='*10} 处理浏览器 ID: {browser_id} (第 {processed_browser_count + 1} 个，共 {total_browsers} 个) {'='*10}")
            print(f"准备处理视频: {current_video}")

            # 处理标题逻辑
            selected_comment = ""
            if comment_list:
                original_comment = random.choice(comment_list)
                print(f"从Excel选择的原始标题: {original_comment}")
                # 使用AI二次加工标题
                selected_comment = process_title_with_ai(original_comment)
            else:
                print("评论列表为空...")
                # Excel文件为空时的处理
                if ENABLE_AI_TITLE_PROCESSING and AI_TITLE_FALLBACK_ENABLED:
                    print("尝试使用AI根据关键词生成标题...")
                    selected_comment = generate_ai_title_from_keywords()
                    if not selected_comment:
                        selected_comment = ""
                        print("AI生成标题失败，视频将不使用标题发布。")
                elif not ENABLE_AI_TITLE_PROCESSING and AI_VIDEO_BASED_TITLE:
                    print("尝试使用AI根据视频内容生成标题...")
                    selected_comment = generate_ai_title_from_video_filename(current_video)
                    if not selected_comment:
                        selected_comment = ""
                        print("基于视频文件名生成标题失败，视频将不使用标题发布。")
                else:
                    selected_comment = ""
                    print("AI标题生成功能已关闭，视频将不使用标题发布。")
            
            print(f"最终使用的标题: {selected_comment if selected_comment else '(无标题)'}")

            chromedriver_path, debugger_address, ws_endpoint = open_browser(browser_id)

            if chromedriver_path and debugger_address:
                if not os.path.exists(chromedriver_path):
                    print(f"错误：ChromeDriver 路径不存在: {chromedriver_path}。跳过此浏览器。")
                    processed_browser_count += 1
                    continue

                browser = None
                page = None
                post_attempted = False
                post_successful = False
                try:
                    browser = await p.chromium.connect_over_cdp(f"http://{debugger_address}")
                    context = browser.contexts[0]
                    page = context.pages[0]
                    print("成功连接到已打开的浏览器实例。")
                    
                    # 添加窗口聚焦功能
                    try:
                        await page.bring_to_front()
                        await page.evaluate("window.focus()")
                        print("已将浏览器窗口置于前台。")
                    except Exception as focus_err:
                        print(f"窗口聚焦失败，但不影响后续操作: {focus_err}")

                    # 养号设置1逻辑
                    if ENABLE_WARMING:
                        print("=== 执行养号设置1 ===")
                        warm_up_successful = await warm_up_account(page, KEYWORDS, POLITICAL_KEYWORDS, browser_id, current_browser_index, total_browsers)
                        if not warm_up_successful:
                            print("警告：账号预热过程中出现问题，但仍将继续尝试发布视频。")
                        
                        # 养号设置1启用时才执行发视频和发广告
                        if random.random() < POST_VIDEO_PROBABILITY:
                            print(f"概率命中 ({POST_VIDEO_PROBABILITY*100}%)，尝试发布视频...")
                            post_attempted = True
                            if await post_twitter_video(page, current_video, selected_comment, browser_id, current_browser_index, total_browsers):
                                print(f"成功为浏览器 {browser_id} 发布视频 {os.path.basename(current_video)}。")
                                post_successful = True
                                success_count += 1
                                try:
                                    os.remove(current_video)
                                    print(f"成功删除本地视频文件: {current_video}")
                                except Exception as e:
                                    print(f"错误：删除视频文件 {current_video} 时出错: {e}")
                                videos_to_process.pop(0)
                                sleep_time = random.uniform(1, 10)
                                print(f"等待 {sleep_time:.1f} 秒后处理下一个...")
                                await asyncio.sleep(sleep_time)
                            else:
                                error_msg = f"浏览器 {browser_id} 发布视频 {os.path.basename(current_video)} 失败"
                                print(f"未能为浏览器 {browser_id} 发布视频 {os.path.basename(current_video)}。")
                                # 发送视频发布失败的错误邮件
                                send_error_email("视频发布失败", f"{error_msg}\n\n视频文件：{current_video}\n调试地址：{debugger_address}", browser_id, current_browser_index, total_browsers)
                                await asyncio.sleep(random.uniform(20, 40))
                        else:
                            print(f"根据概率 ({POST_VIDEO_PROBABILITY*100}%)，本次跳过发布视频操作。")
                            post_attempted = True
                            await asyncio.sleep(random.uniform(10, 20))
                        
                        # 广告发送逻辑
                        if random.random() < AD_SEND_PROBABILITY:
                            print(f"广告发送概率命中 ({AD_SEND_PROBABILITY*100}%)，尝试发送广告...")
                            ad_content = get_ad_content_from_excel()
                            if ad_content:
                                # 使用AI对广告文案进行二次创作
                                processed_ad_content = generate_ad_content_with_ai(ad_content)
                                if await post_twitter_ad(page, processed_ad_content, browser_id, current_browser_index, total_browsers):
                                    print(f"成功为浏览器 {browser_id} 发送广告。")
                                else:
                                    print(f"浏览器 {browser_id} 发送广告失败。")
                            else:
                                print("无法获取广告文案，跳过广告发送。")
                            await asyncio.sleep(random.uniform(5, 15))
                        else:
                            print(f"根据概率 ({AD_SEND_PROBABILITY*100}%)，本次跳过广告发送操作。")
                    else:
                        print("养号设置1已禁用，跳过所有相关操作（点赞、评论、收藏、转发、发视频、发广告）。")
                    
                    # 养号设置2逻辑
                    if ENABLE_WARMING2:
                        print("=== 执行养号设置2 ===")
                        if WARMING2_BLOGGER_USERNAMES:
                            warm_up_2_successful = await warm_up_account_2(page, WARMING2_BLOGGER_USERNAMES, POLITICAL_KEYWORDS, browser_id, current_browser_index, total_browsers)
                            if not warm_up_2_successful:
                                print("警告：养号设置2过程中出现问题。")
                        else:
                            print("警告：养号设置2已启用，但博主用户名列表为空，跳过执行。")
                        await asyncio.sleep(random.uniform(5, 10))
                    else:
                        print("养号设置2已禁用。")

                except Exception as e:
                    error_msg = f"在处理浏览器 {browser_id} 时发生意外错误 (地址: {debugger_address}): {e}"
                    print(f"错误：{error_msg}")
                    traceback.print_exc()
                    # 发送错误通知邮件
                    send_error_email(f"浏览器 {browser_id} 处理失败", f"{error_msg}\n\n错误详情：\n{traceback.format_exc()}", browser_id, current_browser_index, total_browsers)
                    await asyncio.sleep(random.uniform(10, 20))
                finally:
                    if browser:
                        await browser.close()
                        print(f"已断开与浏览器 {browser_id} 的 Playwright 连接。")
                    await close_browser(browser_id)
                    await asyncio.sleep(random.uniform(5, 10))
            else:
                print(f"跳过浏览器 ID: {browser_id}，因无法打开或获取信息。")
                await asyncio.sleep(random.uniform(2, 5))

            processed_browser_count += 1

    print("\n--- 所有浏览器处理完毕或视频已发完 ---")
    if videos_to_process:
        print(f"警告：仍有 {len(videos_to_process)} 个视频未发布。")
    
    # 发送运行完成通知邮件（100%触发）
    print("\n--- 发送运行完成通知邮件 ---")
    send_completion_email(total_browsers, processed_browser_count, success_count)
    
    # 根据配置决定是否关闭所有浏览器窗口
    if CLOSE_BROWSER_AFTER_COMPLETION:
        print("\n=== 运行完成，正在关闭所有比特浏览器窗口 ===")
        for browser_id in BROWSER_IDS:
            try:
                await close_browser(browser_id)
                await asyncio.sleep(1)  # 给每个关闭操作一些时间
            except Exception as e:
                print(f"关闭浏览器 {browser_id} 时出错: {e}")
        print("所有浏览器窗口关闭完成")

# --- 辅助函数：AI标题二次加工 ---
def generate_ai_title_from_content(original_content):
    """使用增强的DeepSeek API对现有文案进行二次创作"""
    data = {
        "model": DEEPSEEK_MODEL_NAME,
        "messages": [
            {"role": "system", "content": "You are a creative social media content creator specialized in Twitter posts."},
            {"role": "user", "content": f"""请根据以下文案进行二次创作，要求：

- 保持原意但增加创新和吸引力
- 符合推特平台用户喜爱的风格
- 适度聊骚、擦边，但不违规
- 原创度控制在10%左右（即大部分保持原意，小幅创新）
- 长度控制在280字符以内
- 使用简体中文
- 直接输出创作后的文案，不要添加引号或其他格式

原文案：
{original_content}

创作后的文案："""}
        ],
        "stream": False,
        "max_tokens": 300,
        "temperature": 0.8
    }
    
    result = enhanced_deepseek_api_call(data)
    if result:
        # 清理输出格式
        processed_title = result.strip('"').strip("'").strip()
        # 限制长度
        if len(processed_title) > 280:
            processed_title = processed_title[:277] + "..."
        
        print(f"AI二次加工后的标题: {processed_title}")
        return processed_title
    
    return None

def generate_ai_title_from_keywords():
    """使用增强的DeepSeek API根据关键词生成原创标题"""
    # 从关键词列表中随机选择几个
    selected_keywords = random.sample(KEYWORDS, min(3, len(KEYWORDS)))
    keywords_text = "、".join(selected_keywords)
    
    data = {
        "model": DEEPSEEK_MODEL_NAME,
        "messages": [
            {"role": "system", "content": "You are a creative social media content creator specialized in Twitter posts about cryptocurrency and blockchain."},
            {"role": "user", "content": f"""请根据以下关键词创作一条推特文案：

关键词：{keywords_text}

要求：
- 有创新和吸引力
- 符合推特平台用户喜爱的风格
- 适度聊骚、擦边，但不违规
- 长度控制在30字符以内
- 使用简体中文
- 内容要有趣、有价值或有争议性（正面争议）
- 直接输出文案，不要添加引号或其他格式

文案："""}
        ],
        "stream": False,
        "max_tokens": 100,
        "temperature": 0.9
    }
    
    result = enhanced_deepseek_api_call(data)
    if result:
        # 清理输出格式
        generated_title = result.strip('"').strip("'").strip()
        # 限制长度
        if len(generated_title) > 280:
            generated_title = generated_title[:277] + "..."
        
        print(f"AI生成的原创标题: {generated_title}")
        return generated_title
    
    return None

def generate_ai_title_from_video_filename(video_path):
    """使用增强的DeepSeek API根据视频文件名生成相关标题"""
    # 提取视频文件名（不含扩展名）
    video_filename = os.path.splitext(os.path.basename(video_path))[0]
    
    data = {
        "model": DEEPSEEK_MODEL_NAME,
        "messages": [
            {"role": "system", "content": "You are a creative social media content creator specialized in Twitter posts about cryptocurrency and blockchain."},
            {"role": "user", "content": f"""请根据以下视频文件名创作一条推特文案：

视频文件名：{video_filename}

要求：
- 根据文件名推测视频内容主题
- 有创新和吸引力
- 符合推特平台用户喜爱的风格
- 适度聊骚、擦边，但不违规
- 长度控制在30字符以内
- 使用简体中文
- 内容要有趣、有价值或有争议性（正面争议）
- 直接输出文案，不要添加引号或其他格式

文案："""}
        ],
        "stream": False,
        "max_tokens": 100,
        "temperature": 0.9
    }
    
    result = enhanced_deepseek_api_call(data)
    if result:
        # 清理输出格式
        generated_title = result.strip('"').strip("'").strip()
        # 限制长度
        if len(generated_title) > 280:
            generated_title = generated_title[:277] + "..."
        
        print(f"AI根据视频文件名生成的标题: {generated_title}")
        return generated_title
    
    return None

def process_title_with_ai(original_title):
    """处理标题的主函数，根据配置决定是否使用AI二次加工。"""
    # 如果AI标题处理功能未启用，直接返回原标题
    if not ENABLE_AI_TITLE_PROCESSING:
        print("AI标题二次加工功能已关闭，使用原标题。")
        return original_title
    
    # 如果原标题为空或无效
    if not original_title or not original_title.strip():
        if AI_TITLE_FALLBACK_ENABLED:
            print("原标题为空，尝试使用AI生成新标题...")
            return generate_ai_title_from_keywords()
        else:
            print("原标题为空且AI生成功能已关闭，返回空标题。")
            return ""
    
    # 对现有标题进行AI二次加工
    print(f"原标题: {original_title}")
    processed_title = generate_ai_title_from_content(original_title)
    
    # 如果AI处理失败，返回原标题
    if processed_title is None:
        print("AI二次加工失败，使用原标题。")
        return original_title
    
    return processed_title

# --- 主程序入口 ---
if __name__ == "__main__":
    # 使用带定时功能的主程序
    asyncio.run(main_with_scheduler())