#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""GetQzonehistory 跨平台维护版。

基于 LibraHp/GetQzonehistory（GPL-3.0）归档前最后一个代码提交 09545cb。
支持 Windows / macOS / Linux / Termux。
"""

from __future__ import annotations

import argparse
import ast
import configparser
import html as html_lib
import json
import os
import re
import shutil
import subprocess
import sys
import time

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from PIL import Image
from tqdm import tqdm

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BASE_DIR, 'config.ini')
IS_WINDOWS = os.name == 'nt'
IS_TERMUX = bool(os.environ.get('TERMUX_VERSION')) or 'com.termux' in os.environ.get('PREFIX', '')
RESAMPLE_BOX = getattr(getattr(Image, 'Resampling', Image), 'BOX')

FEED_URL = 'https://user.qzone.qq.com/proxy/domain/ic2.qzone.qq.com/cgi-bin/feeds/feeds2_html_pav_all'
OWN_URL = 'https://user.qzone.qq.com/proxy/domain/taotao.qq.com/cgi-bin/emotion_cgi_msglist_v6'
QR_URL = ('https://ssl.ptlogin2.qq.com/ptqrshow?appid=549000912&e=2&l=M&s=3&d=72&v=4'
          '&t=0.8692955245720428&daid=5&pt_3rd_aid=0')

HEADERS = {
    'authority': 'user.qzone.qq.com',
    'accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,'
              'application/signed-exchange;v=b3;q=0.7',
    'accept-language': 'zh-CN,zh;q=0.9,en;q=0.8,en-GB;q=0.7,en-US;q=0.6',
    'cache-control': 'no-cache',
    'pragma': 'no-cache',
    'sec-ch-ua': '"Not A(Brand";v="99", "Microsoft Edge";v="121", "Chromium";v="121"',
    'sec-ch-ua-mobile': '?0',
    'sec-ch-ua-platform': '"Windows"',
    'sec-fetch-dest': 'document',
    'sec-fetch-mode': 'navigate',
    'sec-fetch-site': 'none',
    'sec-fetch-user': '?1',
    'upgrade-insecure-requests': '1',
    'user-agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) '
                  'Chrome/121.0.0.0 Safari/537.36 Edg/121.0.0.0',
}
QR_HEADERS = {'user-agent': HEADERS['user-agent']}

# 登录后的全局会话状态
COOKIES = {}
G_TK = 0
UIN = ''
NICKNAME = ''

_ILLEGAL_XML_RE = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


# ---------------------------------------------------------------------------
# 通用工具
# ---------------------------------------------------------------------------

def now():
    return time.strftime('%H:%M:%S')


def setup_console():
    """尽量把控制台切到 UTF-8，避免 Windows 下打印二维码时编码报错。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except (AttributeError, ValueError):
            pass


def _load_paths():
    config = configparser.ConfigParser()
    config.read(CONFIG_FILE, encoding='utf-8')
    defaults = {
        'temp': './resource/temp/',
        'user': './resource/user/',
        'result': './resource/result/',
    }

    def resolve(key):
        raw = config.get('File', key, fallback=defaults[key]) if config.has_section('File') else defaults[key]
        raw = os.path.expanduser(raw.strip())
        return raw if os.path.isabs(raw) else os.path.normpath(os.path.join(BASE_DIR, raw))

    return resolve('temp'), resolve('user'), resolve('result')


TEMP_DIR, USER_DIR, RESULT_DIR = _load_paths()


def init_dirs():
    for path in (TEMP_DIR, USER_DIR, RESULT_DIR):
        os.makedirs(path, exist_ok=True)


def print_banner():
    print('=' * 64)
    print('GetQzonehistory 跨平台版')
    print('原项目: https://github.com/LibraHp/GetQzonehistory')
    print('本仓库: https://github.com/mastoneer/GetQzonehistory')
    print('=' * 64)


# ---------------------------------------------------------------------------
# 登录
# ---------------------------------------------------------------------------

def bkn(p_skey):
    """根据 p_skey 计算 g_tk。"""
    t, n, o = 5381, 0, len(p_skey)
    while n < o:
        t += (t << 5) + ord(p_skey[n])
        n += 1
    return t & 2147483647


def ptqrToken(qrsig):
    """根据 qrsig 计算 ptqrtoken。"""
    n, i, e = len(qrsig), 0, 0
    while n > i:
        e += (e << 5) + ord(qrsig[i])
        i += 1
    return 2147483647 & e


def get_login_user_info():
    """获取当前登录用户的昵称等信息。"""
    response = requests.get(
        'https://r.qzone.qq.com/fcg-bin/cgi_get_portrait.fcg?g_tk=' + str(G_TK) + '&uins=' + UIN,
        headers=HEADERS,
        cookies=COOKIES,
        timeout=(5, 15),
    )
    response.raise_for_status()
    info = response.content.decode('GBK').strip()
    # portraitCallBack({...});
    info = re.sub(r'^[^(]*\(', '', info, count=1)
    info = re.sub(r'\);?\s*$', '', info)
    return json.loads(info)


def init_session(cookie_dict):
    """用 Cookie 初始化全局会话，并校验登录状态。"""
    global COOKIES, G_TK, UIN, NICKNAME
    if not isinstance(cookie_dict, dict):
        raise ValueError('Cookie 数据格式不正确')
    p_skey = cookie_dict.get('p_skey')
    raw_uin = cookie_dict.get('uin')
    if not p_skey or not raw_uin:
        raise ValueError('Cookie 中缺少 p_skey 或 uin')

    COOKIES = cookie_dict
    G_TK = bkn(p_skey)
    UIN = re.sub(r'^o0*', '', raw_uin)
    info = get_login_user_info()
    entry = info.get(UIN)
    if not entry or len(entry) < 7:
        raise ValueError('无法获取用户信息')
    NICKNAME = entry[6]
    print(f'用户<{UIN}>,<{NICKNAME}>登录成功')


def save_user(cookie_dict):
    """把登录 Cookie 以 JSON 保存到 resource/user/。"""
    uin_key = cookie_dict.get('uin') or 'unknown'
    safe = re.sub(r'[^0-9A-Za-z_.-]', '_', uin_key)
    path = os.path.join(USER_DIR, safe)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(cookie_dict, f, ensure_ascii=False)
    print(f'登录信息已保存: {path}')


def load_cookie_file(path):
    """读取 Cookie 文件，兼容旧版的 Python dict 文本格式。"""
    with open(path, 'r', encoding='utf-8') as f:
        text = f.read().strip()
    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        data = ast.literal_eval(text)
    if not isinstance(data, dict):
        raise ValueError('Cookie 文件格式不正确')
    return data


def list_saved_users():
    if not os.path.isdir(USER_DIR):
        return []
    return sorted(
        name for name in os.listdir(USER_DIR)
        if os.path.isfile(os.path.join(USER_DIR, name))
    )


def choose_saved_user(preferred=None):
    """返回选中的 Cookie 文件路径；返回 None 表示需要重新扫码。"""
    files = list_saved_users()
    if not files:
        return None

    if preferred:
        digits = re.sub(r'\D', '', preferred)
        for name in files:
            if name == preferred or (digits and re.sub(r'\D', '', name) == digits):
                return os.path.join(USER_DIR, name)
        print(f'未找到账号 {preferred} 的登录信息')

    print('已登录用户列表:')
    for i, name in enumerate(files, 1):
        print(f'{i}. {name}')

    while True:
        try:
            choice = input('请选择要登录的用户序号，重新登录输入0: ').strip()
        except EOFError:
            if len(files) == 1:
                print(f'非交互模式，自动选择 {files[0]}')
                return os.path.join(USER_DIR, files[0])
            return None
        if not choice.isdigit():
            print('无效的选择，请重新输入。')
            continue
        number = int(choice)
        if number == 0:
            return None
        if 1 <= number <= len(files):
            return os.path.join(USER_DIR, files[number - 1])
        print('无效的选择，请重新输入。')


# ---------------------------------------------------------------------------
# 二维码显示（不依赖 pyzbar / zxing，可直接在 Termux 使用）
# ---------------------------------------------------------------------------

def _detect_module_size(image):
    """检测二维码每个模块的像素边长（辅助把 PNG 精确缩放到模块网格）。"""
    width, height = image.size
    if width != height:
        return None
    pixels = image.load()

    def gcd(a, b):
        while b:
            a, b = b, a % b
        return a

    result = 0
    for y in range(height):
        previous = pixels[0, y]
        run = 1
        for x in range(1, width):
            value = pixels[x, y]
            if value == previous:
                run += 1
            else:
                if 0 < run < width:
                    result = run if result == 0 else gcd(result, run)
                previous = value
                run = 1
        if 0 < run < width:
            result = run if result == 0 else gcd(result, run)

    if result > 1 and width % result == 0 and height % result == 0:
        return result
    return None


def print_qr_ascii(path, out=None, ascii_only=None):
    """把二维码 PNG 渲染成终端字符画（默认按深色终端反色）。"""
    if out is None:
        out = sys.stdout
    if ascii_only is None:
        ascii_only = IS_WINDOWS

    try:
        source = Image.open(path).convert('L')
        width, height = source.size

        binary = source.point(lambda p: 255 if p >= 128 else 0, '1')
        module = _detect_module_size(binary)
        if module:
            small = source.resize((width // module, height // module), RESAMPLE_BOX)
        elif width != 37:
            small = source.resize((37, 37), RESAMPLE_BOX)
        else:
            small = source
        small = small.point(lambda p: 255 if p >= 128 else 0)
        width, height = small.size
        pixels = small.load()

        if ascii_only:
            # Windows 旧控制台：用 ## 表示浅色模块，兼容性最好
            for y in range(height):
                row = []
                for x in range(width):
                    row.append('##' if pixels[x, y] != 0 else '  ')
                out.write(''.join(row) + '\n')
        else:
            # 深色终端：浅色模块用半块字符表示，视觉效果接近白底黑码
            for y in range(0, height, 2):
                row = []
                for x in range(width):
                    top_dark = pixels[x, y] == 0
                    bottom_dark = y + 1 < height and pixels[x, y + 1] == 0
                    if top_dark and bottom_dark:
                        row.append(' ')
                    elif top_dark:
                        row.append('▄')
                    elif bottom_dark:
                        row.append('▀')
                    else:
                        row.append('█')
                out.write(''.join(row) + '\n')
        out.flush()
    except Exception as exc:  # 渲染失败不影响登录流程
        print(f'终端二维码渲染失败: {exc}', file=sys.stderr)
        print(f'请直接打开二维码文件扫码: {path}', file=sys.stderr)


def get_qr():
    """获取登录二维码，打印到终端并返回 qrsig。"""
    last_error = None
    for _ in range(3):
        try:
            response = requests.get(QR_URL, headers=QR_HEADERS, timeout=(5, 15))
            qrsig = response.cookies.get('qrsig')
            if qrsig and len(response.content) > 100:
                qr_path = os.path.join(TEMP_DIR, 'QR.png')
                with open(qr_path, 'wb') as f:
                    f.write(response.content)
                print(f'{now()} 登录二维码获取成功')
                print_qr_ascii(qr_path)
                print(f'二维码文件: {qr_path}')
                open_file(qr_path)
                return qrsig
            last_error = '响应中没有 qrsig'
        except requests.RequestException as exc:
            last_error = str(exc)
        time.sleep(2)
    raise RuntimeError(f'获取登录二维码失败: {last_error}')


def login_with_qr():
    """扫码登录，返回 Cookie 字典。"""
    qrsig = get_qr()
    ptqrtoken = ptqrToken(qrsig)
    print('请使用手机 QQ 扫描二维码，并在手机上确认登录...')

    while True:
        url = ('https://ssl.ptlogin2.qq.com/ptqrlogin?u1=https%3A%2F%2Fqzs.qq.com%2Fqzone%2Fv5%2Floginsucc.html'
               '%3Fpara%3Dizone&ptqrtoken=' + str(ptqrtoken) + '&ptredirect=0&h=1&t=1&g=1&from_ui=1&ptlang=2052'
               '&action=0-0-' + str(time.time()) + '&js_ver=20032614&js_type=1&login_sig=&pt_uistyle=40'
               '&aid=549000912&daid=5&')
        try:
            response = requests.get(url, cookies={'qrsig': qrsig}, timeout=(5, 15))
        except requests.RequestException as exc:
            print(f'{now()} 网络异常: {exc}')
            time.sleep(3)
            continue

        text = response.text
        if '二维码未失效' in text:
            pass
        elif '二维码认证中' in text:
            print(f'{now()} 二维码认证中...')
        elif '二维码已失效' in text:
            print(f'{now()} 二维码已失效，正在刷新...')
            qrsig = get_qr()
            ptqrtoken = ptqrToken(qrsig)
            continue
        else:
            cookies = requests.utils.dict_from_cookiejar(response.cookies)
            login_uin = cookies.get('uin')
            matches = re.findall(r'ptsigx=(.*?)&', text)
            if not login_uin or not matches:
                print(f'{now()} 登录响应异常，请重试')
                time.sleep(3)
                continue

            sigx = matches[0]
            url = ('https://ptlogin2.qzone.qq.com/check_sig?pttype=1&uin=' + login_uin +
                   '&service=ptqrlogin&nodirect=0&ptsigx=' + sigx +
                   '&s_url=https%3A%2F%2Fqzs.qq.com%2Fqzone%2Fv5%2Floginsucc.html%3Fpara%3Dizone'
                   '&f_url=&ptlang=2052&ptredirect=100&aid=549000912&daid=5&j_later=0&low_login_hour=0'
                   '&regmaster=0&pt_login_type=3&pt_aid=0&pt_aaid=16&pt_light=0&pt_3rd_aid=0')
            try:
                response = requests.get(url, cookies=cookies, allow_redirects=False, timeout=(5, 15))
                target_cookies = requests.utils.dict_from_cookiejar(response.cookies)
            except requests.RequestException as exc:
                print(f'{now()} 登录跳转失败: {exc}')
                time.sleep(3)
                continue

            if not target_cookies.get('p_skey'):
                print(f'{now()} 未获取到 p_skey，请重试')
                time.sleep(3)
                continue

            print(f'{now()} 登录成功')
            save_user(target_cookies)
            return target_cookies

        time.sleep(3)


def acquire_cookies(preferred_user=None):
    """优先复用已保存的 Cookie，失效时回退到扫码登录。"""
    path = choose_saved_user(preferred_user)
    if path:
        try:
            data = load_cookie_file(path)
            init_session(data)
            return data
        except Exception as exc:
            print(f'已保存的登录状态不可用: {exc}')
            print('需要重新扫码登录')

    data = login_with_qr()
    init_session(data)
    return data


# ---------------------------------------------------------------------------
# 抓取与解析
# ---------------------------------------------------------------------------

def get_message(offset, count):
    """请求一页历史消息；失败返回 None。"""
    params = {
        'uin': UIN,
        'begin_time': '0',
        'end_time': '0',
        'getappnotification': '1',
        'getnotifi': '1',
        'has_get_key': '0',
        'offset': offset,
        'set': '0',
        'count': count,
        'useutf8': '1',
        'outputhtmlfeed': '1',
        'scope': '1',
        'format': 'jsonp',
        'g_tk': [G_TK, G_TK],
    }
    try:
        return requests.get(FEED_URL, params=params, cookies=COOKIES, headers=HEADERS, timeout=(5, 12))
    except requests.RequestException as exc:
        print(f'\n{now()} 请求失败: {exc}')
        return None


def replace_multiple_spaces(text):
    return re.sub(r'\s+', ' ', text)


def _extract_html_payload(source):
    marker = "html:'"
    start = source.find(marker)
    if start == -1:
        return source
    start += len(marker)
    end = source.find("',opuin", start)
    if end != -1:
        return source[start:end]
    # 兼容旧响应：末尾固定附带 ',opuin...' 等元信息
    return source[start:-37]


def process_old_html(message):
    """把 QQ 返回的 JS 转义 HTML 还原成可解析的 HTML。"""
    def replace_hex(match):
        return bytes(match.group(0), 'utf-8').decode('unicode_escape')

    text = re.sub(r'\\x[0-9a-fA-F]{2}', replace_hex, message)
    text = _extract_html_payload(text)
    # \uXXXX 转义
    text = re.sub(r'\\u([0-9a-fA-F]{4})', lambda m: chr(int(m.group(1), 16)), text)
    # HTML 缩进里的 \t/\r/\n 先还原为空白，避免退化成字母 t
    text = text.replace('\\t', ' ').replace('\\r', ' ').replace('\\n', ' ')
    return replace_multiple_spaces(text).replace('\\', '')


def fetch_messages(args):
    """顺序分页抓取，返回 (消息列表, 好友列表)。"""
    texts = []
    all_friends = []
    seen_texts = set()
    seen_friends = set()
    empty_pages = 0
    stale_pages = 0

    pbar = tqdm(total=args.max_pages, desc='Progress', unit='100条', dynamic_ncols=True)
    try:
        for index in range(args.max_pages):
            response = get_message(index * 100, 100)
            if response is None:
                print('\n请求超时，已保存当前数据，请稍后重试')
                break
            if response.status_code != 200 or 'waf.tencent.com' in response.text:
                print(f'\n第 {index + 1} 页被腾讯风控拦截（HTTP {response.status_code}），已保存当前数据')
                print('请等待 10~30 分钟后重新运行（可用 --user 指定已保存账号）')
                break

            html = process_old_html(response.text)
            soup = BeautifulSoup(html, 'html.parser')
            page_items = 0
            new_items = 0

            for element in soup.find_all('li', class_='f-single'):
                page_items += 1

                friend_element = element.find('a', class_='f-name')
                if friend_element is not None:
                    friend_name = friend_element.get_text().strip()
                    link = friend_element.get('link') or ''
                    friend_qq = link[len('nameCard_'):] if link.startswith('nameCard_') else link
                    friend_link = friend_element.get('href')
                    if friend_qq and friend_qq not in seen_friends:
                        seen_friends.add(friend_qq)
                        all_friends.append([friend_name, friend_qq, friend_link])

                time_element = element.find('div', class_='info-detail')
                text_element = element.find('p', class_='txt-box-title')
                img_element = element.find('a', class_='img-item')
                if time_element is None or text_element is None:
                    continue

                put_time = time_element.get_text().replace('\xa0', ' ').strip()
                content = text_element.get_text().replace('\xa0', ' ').strip()
                image_url = None
                if img_element is not None:
                    img_tag = img_element.find('img')
                    if img_tag is not None:
                        image_url = img_tag.get('src')

                if content and content not in seen_texts:
                    seen_texts.add(content)
                    texts.append([put_time, content, image_url])
                    new_items += 1

            pbar.update(1)
            if page_items == 0:
                empty_pages += 1
                stale_pages = 0
                if empty_pages >= 3:
                    break
            else:
                empty_pages = 0
                if new_items == 0:
                    stale_pages += 1
                    if stale_pages >= 3:
                        print('\n连续多页没有新内容，停止抓取（接口可能已返回重复数据）')
                        break
                else:
                    stale_pages = 0
            time.sleep(max(0, args.delay))
    except KeyboardInterrupt:
        print('\n已中断，正在保存已抓取的数据...')
    finally:
        pbar.close()

    return texts, all_friends


# ---------------------------------------------------------------------------
# 只导出本人说说（「我的说说」接口，包含私密说说）
# ---------------------------------------------------------------------------

def get_own_page(pos, num=20):
    """请求一页「我的说说」；失败返回 None。"""
    params = {
        'uin': UIN,
        'ftype': '0',
        'sort': '0',
        'pos': str(pos),
        'num': str(num),
        'replynum': '100',
        'g_tk': G_TK,
        'callback': '_preloadCallback',
        'code_version': '1',
        'format': 'jsonp',
        'need_private_comment': '1',
    }
    try:
        response = requests.get(OWN_URL, params=params, cookies=COOKIES, headers=HEADERS, timeout=(5, 20))
    except requests.RequestException as exc:
        print(f'\n{now()} 请求失败: {exc}')
        return None
    if response.status_code != 200 or 'waf.tencent.com' in response.text:
        print(f'\n第 {pos // num + 1} 页被腾讯风控拦截（HTTP {response.status_code}），已保存当前数据')
        print('请等待 10~30 分钟后重新运行（可用 --user 指定已保存账号）')
        return None
    match = re.search(r'_preloadCallback\((.*)\);?\s*$', response.text, re.S)
    if not match:
        print('\n「我的说说」接口返回格式异常，已保存当前数据')
        return None
    try:
        data = json.loads(match.group(1))
    except json.JSONDecodeError as exc:
        print(f'\n解析接口数据失败: {exc}')
        return None
    if data.get('code') not in (0, None):
        print(f'\n接口返回错误: {data.get("message") or data.get("code")}')
        return None
    return data


def clean_qzone_text(text):
    if text is None:
        return ''
    text = html_lib.unescape(str(text))
    return text.replace('\u200b', '').replace('\xa0', ' ').strip()


def parse_own_item(item):
    """把「我的说说」接口的单条数据转换成导出用的结构。"""
    created = item.get('created_time')
    if isinstance(created, (int, float)) and created > 0:
        moment = time.localtime(int(created))
        when = (f'{moment.tm_year}年{moment.tm_mon}月{moment.tm_mday}日 '
                f'{moment.tm_hour:02d}:{moment.tm_min:02d}')
    else:
        when = str(item.get('createTime') or '')

    content = clean_qzone_text(item.get('content'))

    images = []
    for pic in item.get('pic') or []:
        url = pic.get('url1') or pic.get('url2') or pic.get('url3') or pic.get('smallurl')
        if url and url not in images:
            images.append(url)

    videos = []
    for video in item.get('video') or []:
        url = video.get('url3') or video.get('url2') or video.get('url1')
        if url and '/404_' not in url and url not in videos:
            videos.append(url)
        cover = video.get('pic_url')
        if cover and cover not in images:
            images.append(cover)

    repost = ''
    rt = item.get('rt_con')
    if isinstance(rt, str) and rt.strip():
        try:
            rt = ast.literal_eval(rt)
        except (ValueError, SyntaxError):
            rt = None
    if isinstance(rt, dict):
        repost = clean_qzone_text(rt.get('content'))

    if repost:
        kind = '转发'
    elif videos:
        kind = '视频'
    else:
        kind = '说说'

    return {
        'tid': item.get('tid') or '',
        'time': when,
        'content': content,
        'images': images,
        'videos': videos,
        'type': kind,
        'source': str(item.get('source_name') or ''),
        'secret': '是' if item.get('secret') else '否',
        'repost': repost,
    }


def fetch_own_messages(args):
    """分页抓取当前账号自己发布的全部说说。"""
    items = []
    seen_tids = set()
    pos = 0
    total = None
    empty_pages = 0
    stale_pages = 0
    page = 0
    pbar = None

    try:
        while page < args.max_pages:
            data = get_own_page(pos, 20)
            if data is None:
                break

            if total is None:
                total = int(data.get('total') or 0)
                pbar = tqdm(total=max(1, (total + 19) // 20), desc='我的说说',
                            unit='页', dynamic_ncols=True)

            messages = data.get('msglist') or []
            new_items = 0
            for item in messages:
                tid = item.get('tid') or ''
                if tid and tid in seen_tids:
                    continue
                parsed = parse_own_item(item)
                if parsed['tid']:
                    seen_tids.add(parsed['tid'])
                items.append(parsed)
                new_items += 1

            page += 1
            if pbar is not None:
                pbar.update(1)

            if not messages:
                empty_pages += 1
                if empty_pages >= 2:
                    break
            else:
                empty_pages = 0
                if new_items == 0:
                    stale_pages += 1
                    if stale_pages >= 3:
                        print('\n连续多页没有新内容，停止抓取（接口可能已返回重复数据）')
                        break
                else:
                    stale_pages = 0

            pos += len(messages) if messages else 20
            if total and pos >= total:
                break
            time.sleep(max(0, args.delay))
    except KeyboardInterrupt:
        print('\n已中断，正在保存已抓取的数据...')
    finally:
        if pbar is not None:
            pbar.close()

    return items


def download_own_images(items, pic_dir):
    downloaded = set()
    count = 0
    for index, item in enumerate(tqdm(items, desc='下载图片', unit='条', dynamic_ncols=True), 1):
        for number, url in enumerate(item.get('images') or [], 1):
            if not url or url in downloaded:
                continue
            downloaded.add(url)
            try:
                response = requests.get(url, timeout=(5, 20))
            except requests.RequestException:
                continue
            if response.status_code != 200 or not response.content:
                continue
            extension = guess_extension(response.headers.get('content-type', ''), url)
            base = safe_filename(item.get('content') or item.get('time'))[:30] or 'image'
            filename = f'{index:04d}_{number}_{base}{extension}'
            try:
                with open(os.path.join(pic_dir, filename), 'wb') as f:
                    f.write(response.content)
                count += 1
            except OSError as exc:
                print(f'保存图片失败: {exc}')
    print(f'图片保存完成: {count} 张')


def save_own_data(items, args):
    user_save_path = os.path.join(RESULT_DIR, UIN)
    pic_save_path = os.path.join(user_save_path, 'pic_own')
    os.makedirs(pic_save_path, exist_ok=True)

    headers = ['时间', '内容', '图片链接', '视频链接', '类型', '来源', '私密', '转发原内容']
    rows = [
        [
            item['time'],
            item['content'],
            '\n'.join(item['images']),
            '\n'.join(item['videos']),
            item['type'],
            item['source'],
            item['secret'],
            item['repost'],
        ]
        for item in items
    ]
    write_xlsx(os.path.join(user_save_path, f'{UIN}_我的说说.xlsx'), headers, rows)
    with open(os.path.join(user_save_path, f'{UIN}_我的说说.json'), 'w', encoding='utf-8') as f:
        json.dump(items, f, ensure_ascii=False, indent=2)

    download_own_images(items, pic_save_path)

    print('')
    print(f'导出成功，请查看 {user_save_path}')
    print(f'共导出 {len(items)} 条本人说说')
    if items:
        print(f'最早的一条发布在 {items[-1]["time"]}')
    print(f'私密说说 {sum(1 for item in items if item["secret"] == "是")} 条')
    print(f'转发 {sum(1 for item in items if item["type"] == "转发")} 条')
    print(f'视频 {sum(1 for item in items if item["type"] == "视频")} 条')
    print(f'图片列表共有 {len(os.listdir(pic_save_path))} 张图片')

    finish_output(user_save_path, args)


# ---------------------------------------------------------------------------
# 导出
# ---------------------------------------------------------------------------

def clean_cell(value):
    """清理 Excel 不允许的字符，并防止以 = 开头的文本被当成公式。"""
    if value is None:
        return ''
    if isinstance(value, str):
        value = _ILLEGAL_XML_RE.sub('', value)
        if value.startswith('='):
            value = "'" + value
        if len(value) > 32767:
            value = value[:32767]
    return value


def write_xlsx(path, headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = '数据'
    ws.append(headers)
    for row in rows:
        ws.append([clean_cell(value) for value in row])
    ws.freeze_panes = 'A2'
    wb.save(path)


def safe_filename(name):
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', '_', name or '')
    return name.strip(' .')[:80]


def guess_extension(content_type, url):
    content_type = (content_type or '').lower()
    for key, extension in (
        ('image/jpeg', '.jpg'),
        ('image/jpg', '.jpg'),
        ('image/png', '.png'),
        ('image/gif', '.gif'),
        ('image/webp', '.webp'),
        ('image/bmp', '.bmp'),
    ):
        if key in content_type:
            return extension
    path = url.split('?', 1)[0].lower()
    for extension in ('.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp'):
        if path.endswith(extension):
            return '.jpg' if extension == '.jpeg' else extension
    return '.jpg'


def download_images(texts, pic_dir):
    downloaded = set()
    count = 0
    for index, (_, content, link) in enumerate(texts, 1):
        if not link or not isinstance(link, str) or not link.startswith('http') or link in downloaded:
            continue
        downloaded.add(link)
        try:
            response = requests.get(link, timeout=(5, 20))
        except requests.RequestException:
            continue
        if response.status_code != 200 or not response.content:
            continue
        extension = guess_extension(response.headers.get('content-type', ''), link)
        base = safe_filename(content)[:40] or 'image'
        filename = f'{index:04d}_{base}{extension}'
        try:
            with open(os.path.join(pic_dir, filename), 'wb') as f:
                f.write(response.content)
            count += 1
        except OSError as exc:
            print(f'保存图片失败: {exc}')
    print(f'图片保存完成: {count} 张')


def classify(texts, nickname):
    user_message, forward_message, leave_message, other_message = [], [], [], []
    for item in texts:
        content = item[1]
        if nickname and nickname in content:
            if '留言' in content:
                leave_message.append(item)
            elif '转发' in content:
                forward_message.append(item)
            else:
                user_message.append(item)
        else:
            other_message.append(item)
    return user_message, forward_message, leave_message, other_message


def save_data(texts, all_friends, args):
    user_save_path = os.path.join(RESULT_DIR, UIN)
    pic_save_path = os.path.join(user_save_path, 'pic')
    os.makedirs(pic_save_path, exist_ok=True)

    user_message, forward_message, leave_message, other_message = classify(texts, NICKNAME)
    headers = ['时间', '内容', '图片链接']
    write_xlsx(os.path.join(user_save_path, f'{UIN}_全部列表.xlsx'), headers, texts)
    write_xlsx(os.path.join(user_save_path, f'{UIN}_好友列表.xlsx'), ['昵称', 'QQ', '空间主页'], all_friends)
    write_xlsx(os.path.join(user_save_path, f'{UIN}_说说列表.xlsx'), headers, user_message)
    write_xlsx(os.path.join(user_save_path, f'{UIN}_转发列表.xlsx'), headers, forward_message)
    write_xlsx(os.path.join(user_save_path, f'{UIN}_留言列表.xlsx'), headers, leave_message)
    write_xlsx(os.path.join(user_save_path, f'{UIN}_其他列表.xlsx'), headers, other_message)

    download_images(texts, pic_save_path)

    print('')
    print(f'导出成功，请查看 {user_save_path}')
    print(f'共有 {len(texts)} 条消息')
    if texts:
        print(f'最早的一条说说发布在 {texts[-1][0]}')
    print(f'好友列表共有 {len(all_friends)} 个好友')
    print(f'说说列表共有 {len(user_message)} 条说说')
    print(f'转发列表共有 {len(forward_message)} 条转发')
    print(f'留言列表共有 {len(leave_message)} 条留言')
    print(f'其他列表共有 {len(other_message)} 条内容')
    print(f'图片列表共有 {len(os.listdir(pic_save_path))} 张图片')

    finish_output(user_save_path, args)

# ---------------------------------------------------------------------------
# 平台适配
# ---------------------------------------------------------------------------

def open_file(path):
    """用系统默认程序打开文件或目录；失败静默忽略。"""
    if not os.path.exists(path):
        return
    try:
        if IS_WINDOWS:
            os.startfile(path)  # type: ignore[attr-defined]
        elif IS_TERMUX:
            if shutil.which('termux-open'):
                subprocess.Popen(['termux-open', path],
                                 stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        elif sys.platform == 'darwin':
            subprocess.Popen(['open', path],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        elif shutil.which('xdg-open'):
            subprocess.Popen(['xdg-open', path],
                             stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass


def finish_output(folder, args):
    if not args.no_open and not IS_TERMUX:
        open_file(folder)
    if IS_WINDOWS and sys.stdin.isatty():
        input('按回车键退出...')


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------

def parse_args(argv=None):
    parser = argparse.ArgumentParser(
        description='GetQzonehistory 跨平台版：导出 QQ 空间历史说说、转发、留言和好友列表')
    parser.add_argument('--user', help='使用已保存账号（QQ号或 resource/user 下的文件名），跳过选择提示')
    parser.add_argument('--only-me', action='store_true',
                        help='只导出你自己发布的说说（使用「我的说说」接口，包含私密说说）')
    parser.add_argument('--delay', type=float, default=1.2, help='分页请求间隔秒数（默认 1.2）')
    parser.add_argument('--max-pages', type=int, default=100, help='最多抓取页数（默认 100）')
    parser.add_argument('--no-open', action='store_true', help='导出后不自动打开结果目录')
    parser.add_argument('--version', action='version', version='GetQzonehistory 跨平台版 1.1')
    return parser.parse_args(argv)


def run(argv=None):
    setup_console()
    args = parse_args(argv)
    print_banner()
    init_dirs()
    try:
        acquire_cookies(args.user)
        if args.only_me:
            items = fetch_own_messages(args)
            if items:
                save_own_data(items, args)
            else:
                print('没有抓取到任何本人说说（可能触发风控、登录已失效，或账号没有说说）。')
        else:
            texts, all_friends = fetch_messages(args)
            if texts:
                save_data(texts, all_friends, args)
            else:
                print('没有抓取到任何内容（可能触发风控、账号没有可见说说，或登录已失效）。')
    except KeyboardInterrupt:
        print('\n已取消')
        return 130
    except requests.RequestException as exc:
        print(f'网络请求失败: {exc}')
        return 1
    except Exception as exc:
        print(f'发生异常: {exc}')
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(run())
