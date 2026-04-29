"""
旅行地点推荐系统 - Flask后端
高德地图API + 阿里云通义千问
"""

from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
import requests
import json
import pandas as pd
import math
import time
from concurrent.futures import ThreadPoolExecutor
from bs4 import BeautifulSoup
from urllib.parse import urlparse

app = Flask(__name__, static_folder='.', static_url_path='')
CORS(app)

# ==================== 配置 ====================
import os
_BASE_DIR = os.path.dirname(os.path.abspath(__file__))
AMAP_KEY = '8989c6e788f7d01918cc15b1a4fefbd3'
DASHSCOPE_KEY = 'sk-c34dd44b092c4351bf8d71e78c2fe16c'
AMAP_BASE_URL = 'https://restapi.amap.com/v3'
DASHSCOPE_URL = 'https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions'
TRAVEL_DATA_FILE = os.path.join(_BASE_DIR, '旅游景点.xlsx')

# ==================== 全局状态 ====================
travel_df = None
_image_cache = {}
_executor = ThreadPoolExecutor(max_workers=5)

# ==================== 景点分类 ====================
# 精简为8大类，关键词严格互斥，长词优先

# 高优先级分类（先检查，一旦命中直接返回）
_PRIORITY_CATEGORIES = {}

# 普通分类（按得分匹配，关键词严格互斥）
CATEGORY_KEYWORDS = {
    '人文古迹': ['古城', '古镇', '古街', '古建筑', '古塔', '故居', '遗址',
                 '古墓', '石窟', '长城', '城墙', '古道', '书院', '牌坊',
                 '祠堂', '楼阁', '古堡', '皇陵', '名楼', '名阁',
                 '历史街区', '文化名镇', '文明古城',
                 '寺庙', '道观', '教堂', '清真寺', '佛寺', '佛堂', '庵', '寺院',
                 '佛教', '道教', '伊斯兰教', '基督教', '藏传', '喇嘛', '祈福',
                 '宗教', '烧香', '拜佛', '诵经', '祭祀'],
    '博物馆展览': ['博物馆', '展览馆', '纪念馆', '科技馆', '美术馆', '海洋馆',
                   '天文馆', '恐龙馆', '化石馆', '历史馆', '文化馆', '陈列馆',
                   '非遗馆', '规划馆', '民俗馆'],
    '主题乐园': ['乐园', '欢乐谷', '迪士尼', '方特', '海洋公园',
                 '水上乐园', '嘉年华', '主题公园', '游乐园', '游乐场',
                 '亲子乐园', '儿童乐园', '卡通城', '动漫城', '冰雪世界'],
    '自然风光': ['山峰', '山脉', '湖泊', '江河', '溪流', '瀑布', '峡谷', '溶洞',
                 '温泉', '草原', '沙漠', '戈壁', '冰川', '火山', '地质公园',
                 '自然保护区', '梯田', '花海', '红叶', '雪山', '日出', '日落',
                 '海滩', '沙滩', '海岛', '海岸', '海滨浴场', '渔村',
                 '观景台', '玻璃栈道', '云海'],
    '公园广场': ['公园', '人民广场', '中央广场', '城市广场', '森林公园',
                 '湿地公园', '滨江公园', '海滨公园', '植物园', '动物园',
                 '烈士陵园', '街心公园'],
    '购物美食': ['夜市', '小吃街', '美食街', '商业街', '步行街',
                 '免税店', '奥特莱斯', '集市', '美食广场'],
}

CATEGORY_ICONS = {
    '自然风光': '🏔️', '人文古迹': '🏛️', '博物馆展览': '🏛️', '主题乐园': '🎢',
    '公园广场': '🌳', '购物美食': '🛒', '其他景点': '📍'
}

# QA问题解析用的分类关键词（面向自然语言提问，与分类关键词不同）
QA_CATEGORY_KEYWORDS = {
    '自然风光': ['自然', '风景', '山水', '登山', '海边', '海滩', '海岛'],
    '人文古迹': ['历史', '文化', '古迹', '古镇', '古城', '老街', '寺庙', '宗教', '祈福', '道观', '教堂', '佛'],
    '博物馆展览': ['博物馆', '展览', '科技馆'],
    '主题乐园': ['乐园', '游乐', '欢乐谷', '游乐场', '亲子', '儿童'],
    '公园广场': ['公园', '园林', '广场'],
    '购物美食': ['美食', '小吃', '夜市', '购物', '商业街'],
}

# ==================== 工具函数 ====================

def clean_value(val):
    """清理值中的NaN和Inf"""
    if val is None or val == '':
        return ''
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return 0
    return val


def extract_city(region):
    """从 省/市/区 列提取真实城市名（如 '上海·上海·浦东新区' → '上海'）"""
    if pd.isna(region):
        return ''
    parts = str(region).split('·')
    return parts[1] if len(parts) >= 2 else parts[0]


def get_category_for_spot(name, intro=''):
    """根据名称判断景点分类（只用名称，不用简介，避免简介干扰）"""
    name_l = name.lower()

    # 遍历所有分类，名称匹配得分
    name_scores = {}
    for category, keywords in CATEGORY_KEYWORDS.items():
        score = sum(1 for kw in keywords if kw in name_l)
        if score > 0:
            name_scores[category] = score

    if name_scores:
        max_score = max(name_scores.values())
        winners = [c for c, s in name_scores.items() if s == max_score]
        if len(winners) == 1:
            return winners[0]
        # 多个分类同分时，取第一个（按定义顺序）
        for cat in CATEGORY_KEYWORDS:
            if cat in winners:
                return cat

    return '其他景点'


def get_category_icon(category):
    return CATEGORY_ICONS.get(category, '📍')


def format_price(p):
    return '¥0/待定' if p == 0 else f'¥{p}'


def safe_float(val, default=0):
    """安全转换为float"""
    try:
        return float(val) if pd.notna(val) else default
    except (ValueError, TypeError):
        return default


# ==================== 数据加载 ====================

_CATEGORY_CACHE_FILE = os.path.join(_BASE_DIR, '_category_cache.json')
_category_cache = None  # 全局缓存
_category_cache_ready = False


def _load_category_cache():
    """加载景点分类缓存（高德type → 分类）"""
    global _category_cache
    if _category_cache is not None:
        return _category_cache
    try:
        if os.path.exists(_CATEGORY_CACHE_FILE):
            with open(_CATEGORY_CACHE_FILE, 'r', encoding='utf-8') as f:
                _category_cache = json.load(f)
    except Exception:
        pass
    if _category_cache is None:
        _category_cache = {}
    return _category_cache


def _save_category_cache(cache):
    """保存分类缓存"""
    try:
        with open(_CATEGORY_CACHE_FILE, 'w', encoding='utf-8') as f:
            json.dump(cache, f, ensure_ascii=False)
    except Exception:
        pass


def _fetch_amap_type(name, city=''):
    """通过高德API查询景点真实type"""
    try:
        resp = requests.get(f"{AMAP_BASE_URL}/place/text", params={
            'key': AMAP_KEY, 'keywords': name,
            'city': city or '全国', 'citylimit': bool(city),
            'offset': 1, 'extensions': 'base'
        }, timeout=8)
        data = resp.json()
        if data.get('pois'):
            poi = data['pois'][0]
            poi_name = poi.get('name', '')
            if name in poi_name or poi_name in name:
                return poi.get('type', '')
    except Exception:
        pass
    return ''


def _async_build_category_cache(df):
    """后台异步构建分类缓存"""
    global _category_cache, _category_cache_ready
    cache = _load_category_cache()
    all_kws = set()
    for kws in _PRIORITY_CATEGORIES.values():
        all_kws.update(kws)
    for kws in CATEGORY_KEYWORDS.values():
        all_kws.update(kws)

    needs_lookup = []
    for _, row in df.iterrows():
        name = str(row.get('名称', ''))
        if name in cache:
            continue
        if not any(kw in name for kw in all_kws):
            needs_lookup.append((name, str(row.get('城市', ''))))

    if not needs_lookup:
        _category_cache_ready = True
        return

    print(f"[Category] 后台构建分类缓存，需查 {len(needs_lookup)} 个景点...")
    for i, (name, city) in enumerate(needs_lookup):
        poi_type = _fetch_amap_type(name, city)
        if poi_type:
            cache[name] = poi_type
        # 每100个保存一次
        if (i + 1) % 100 == 0:
            _save_category_cache(cache)
            print(f"[Category] 进度 {i+1}/{len(needs_lookup)}")
        time.sleep(0.1)

    _category_cache = cache
    _save_category_cache(cache)
    _category_cache_ready = True
    print(f"[Category] 缓存构建完成，共 {len(cache)} 条")

    # 缓存构建完成后，刷新travel_df的分类列
    global travel_df
    if travel_df is not None and not travel_df.empty:
        travel_df['分类'] = travel_df.apply(
            lambda row: _classify_spot(str(row.get('名称', '')), str(row.get('简介', ''))),
            axis=1
        )
        print("[Category] travel_df 分类已刷新")


def _classify_spot(name, intro=''):
    """分类单个景点：优先高德缓存，其次关键词匹配"""
    cache = _load_category_cache()
    if name in cache:
        return _amap_type_to_category(cache[name], name)
    return get_category_for_spot(name, intro)


def load_travel_data():
    """加载旅行数据（带缓存，预计算城市和分类列）"""
    global travel_df
    if travel_df is not None:
        return travel_df

    try:
        travel_df = pd.read_excel(TRAVEL_DATA_FILE)
        travel_df = travel_df.drop('Unnamed: 0', axis=1, errors='ignore')
        travel_df['评分'] = pd.to_numeric(travel_df['评分'], errors='coerce').fillna(0)
        travel_df['价格'] = pd.to_numeric(travel_df['价格'], errors='coerce').fillna(0)
        travel_df['_city'] = travel_df['省/市/区'].apply(extract_city)

        # 用关键词匹配分类
        travel_df['分类'] = travel_df.apply(
            lambda row: get_category_for_spot(str(row.get('名称', '')), str(row.get('简介', ''))),
            axis=1
        )

        # 后台异步用高德构建缓存，完成后刷新分类（不阻塞当前请求）
        _executor.submit(_async_build_category_cache, travel_df.copy())

        print(f"[Travel] Loaded {len(travel_df)} spots, cities: {travel_df['_city'].nunique()}")
    except Exception as e:
        print(f"[Travel] Failed to load: {e}")
        travel_df = pd.DataFrame()
    return travel_df


# ==================== 高德API ====================

def get_spot_image_from_amap(name, city=''):
    """通过高德API获取景点图片（带缓存）"""
    cache_key = f"{name}_{city}"
    if cache_key in _image_cache:
        return _image_cache[cache_key]

    try:
        resp = requests.get(f"{AMAP_BASE_URL}/place/text", params={
            'key': AMAP_KEY, 'keywords': name,
            'city': city or '全国', 'citylimit': bool(city),
            'offset': 1, 'extensions': 'all'
        }, timeout=8)
        data = resp.json()

        if data.get('status') == '1' and data.get('pois'):
            for poi in data['pois']:
                poi_name = poi.get('name', '')
                if name in poi_name or poi_name in name:
                    photos = poi.get('photos', [])
                    if photos and photos[0].get('url'):
                        _image_cache[cache_key] = photos[0]['url']
                        return _image_cache[cache_key]
    except Exception as e:
        print(f"[Image] Error for {name}: {e}")

    _image_cache[cache_key] = None
    return None


def get_weather_from_amap(city):
    """获取城市天气"""
    try:
        resp = requests.get(f"{AMAP_BASE_URL}/weather/weatherInfo", params={
            'key': AMAP_KEY, 'city': city, 'extensions': 'base'
        }, timeout=10)
        data = resp.json()
        if data.get('status') == '1' and data.get('lives'):
            return data['lives'][0]
    except Exception as e:
        print(f"[Weather] Error: {e}")
    return None


def match_local_spot(df, name):
    """在本地数据中模糊匹配景点"""
    if df.empty or not name:
        return None
    core = name.split('(')[0].split('（')[0]
    matches = df[df['名称'].str.contains(core, na=False, case=False)]
    return matches.iloc[0] if not matches.empty else None


def build_poi_item(poi, df):
    """从高德POI构建景点数据，并尝试用本地数据增强"""
    name = poi.get('name', '')
    location = poi.get('location', '').split(',')
    lat = float(location[1]) if len(location) == 2 else 0
    lng = float(location[0]) if len(location) == 2 else 0
    local = match_local_spot(df, name)

    # 价格
    cost = poi.get('biz_ext', {}).get('cost')
    if isinstance(cost, list):
        cost = cost[0] if cost else None
    price = safe_float(local['价格']) if local is not None else (safe_float(cost) if cost else 0)

    # 评分
    rating = poi.get('biz_ext', {}).get('rating', '')
    if not rating and local is not None:
        r = safe_float(local['评分'], default=-1)
        rating = r if r > 0 else ''

    return {
        'id': poi.get('id', ''),
        'name': name,
        'address': poi.get('address', '地址未知'),
        'location': {'lat': lat, 'lng': lng},
        'tel': poi.get('tel', ''),
        'type': poi.get('type', ''),
        'typecode': poi.get('typecode', ''),
        'city': poi.get('cityname', ''),
        'district': poi.get('adname', ''),
        'rating': rating,
        'star': str(local['星级']) if local is not None and pd.notna(local.get('星级')) else '',
        'price': price,
        'sales': safe_int(local.get('销量', 0)) if local is not None else 0,
        'intro': str(local['简介']) if local is not None and pd.notna(local.get('简介')) else '',
        'openingHours': poi.get('opening_hours', ''),
        'photos': [p.get('url', '') for p in poi.get('photos', [])[:3]]
    }


def safe_int(val, default=0):
    try:
        return int(val) if pd.notna(val) else default
    except (ValueError, TypeError):
        return default


# ==================== 网络评论搜索（Bing精确搜索+相关性过滤） ====================

_BROWSER_HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Accept-Language': 'zh-CN,zh;q=0.9,en;q=0.8',
    'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8',
}

_REVIEW_SOURCES = {
    'mafengwo.cn': '马蜂窝', 'ctrip.com': '携程', 'qunar.com': '去哪儿',
    'dianping.com': '大众点评', 'xiaohongshu.com': '小红书', 'zhihu.com': '知乎',
    'bilibili.com': 'B站', 'weibo.com': '微博', 'toutiao.com': '头条',
    'douyin.com': '抖音', '163.com': '网易', 'sohu.com': '搜狐',
    'sina.com.cn': '新浪', 'baidu.com': '百度知道',
}


def _extract_source(url):
    """从URL提取来源网站名"""
    try:
        netloc = urlparse(url).netloc.lower()
        for domain, name in _REVIEW_SOURCES.items():
            if domain in netloc:
                return name
        return netloc.replace('www.', '').split('.')[0]
    except Exception:
        return '未知来源'


def _is_relevant(content, name, city=''):
    """检查评论内容是否与景点相关（景点名必须出现在内容中）"""
    if not content or not name:
        return False
    # 景点名核心部分（去掉括号内容）
    core_name = name.split('(')[0].split('（')[0].strip()
    if len(core_name) < 2:
        return True
    return core_name in content or (city and city in content and any(
        w in content for w in ['推荐', '不错', '值得一去', '好玩', '很美', '体验', '风景']
    ))


def _score_relevance(result, name, city=''):
    """计算搜索结果的相关性得分（越高越相关）"""
    score = 0
    content = result.get('content', '')
    title = result.get('title', '')
    source = result.get('source', '')
    combined = f"{title} {content}"

    # 景点名完整匹配 +10
    if name in combined:
        score += 10
    # 景点名核心部分匹配 +5
    core = name.split('(')[0].split('（')[0].strip()
    if len(core) >= 2 and core in combined:
        score += 5
    # 城市匹配 +3
    if city and city in combined:
        score += 3
    # 评论关键词加分
    review_kws = ['评价', '点评', '评论', '怎么样', '好不好', '推荐', '值得',
                  '攻略', '体验', '门票', '人很多', '很美', '好玩', '风景', '景色']
    for kw in review_kws:
        if kw in combined:
            score += 2
    # 高质量来源加分
    quality_sources = ['大众点评', '携程', '马蜂窝', '去哪儿', '小红书', '知乎']
    if source in quality_sources:
        score += 3
    # 内容长度适中加分（太短或太长都不好）
    if 30 < len(content) < 300:
        score += 2
    return score


def _search_bing_reviews(query, name, city=''):
    """通过Bing搜索获取评论摘要，自动过滤不相关结果"""
    try:
        resp = requests.get('https://cn.bing.com/search', params={
            'q': query, 'count': 10, 'setlang': 'zh-CN'
        }, headers=_BROWSER_HEADERS, timeout=10)
        resp.encoding = 'utf-8'
        soup = BeautifulSoup(resp.text, 'html.parser')

        results = []
        for item in soup.select('li.b_algo'):
            link = item.select_one('h2 a')
            snippet = item.select_one('.b_caption p') or item.select_one('p')
            if not link:
                continue
            url = link.get('href', '')
            title_text = link.get_text(strip=True)
            text = snippet.get_text(strip=True) if snippet else ''
            if not url or len(text) < 15:
                continue

            # 相关性检查：景点名必须出现在标题或摘要中
            if not _is_relevant(f"{title_text} {text}", name, city):
                continue

            results.append({
                'user': '网友', 'content': text, 'date': '',
                'score': '', 'source': _extract_source(url),
                'source_url': url, 'title': title_text
            })
        return results
    except Exception as e:
        print(f"[Reviews] Bing search error: {e}")
        return []


def search_real_reviews(name, city=''):
    """根据景点名搜索真实用户评价，返回5条最相关的"""
    all_reviews = []
    seen_texts = set()
    seen_urls = set()

    # 构建搜索词：景点名 + 城市 + 评价关键词
    base = name
    if city:
        base = f"{name} {city}"

    queries = [
        f'{base} 评价',
        f'{base} 评论',
        f'{base} 点评',
    ]

    for query in queries:
        for r in _search_bing_reviews(query, name, city):
            key = r['content'][:40]
            url = r['source_url']
            if key in seen_texts or url in seen_urls:
                continue
            seen_texts.add(key)
            seen_urls.add(url)
            all_reviews.append(r)

    # 按相关性排序，返回最相关的5条
    all_reviews.sort(key=lambda r: _score_relevance(r, name, city), reverse=True)
    return all_reviews[:5]


# ==================== 路由 ====================

@app.route('/')
def index():
    return send_from_directory('.', 'index.html')


@app.route('/api/travel/cities')
def get_travel_cities():
    """获取支持的城市列表"""
    df = load_travel_data()
    if df.empty:
        return jsonify({'success': False, 'error': '数据加载失败'})
    cities = sorted(df['_city'].replace('', pd.NA).dropna().unique().tolist())
    return jsonify({'success': True, 'data': cities})


@app.route('/api/travel/categories')
def get_travel_categories():
    """获取景点分类列表"""
    df = load_travel_data()
    if df.empty:
        return jsonify({'success': False, 'error': '数据加载失败'})
    counts = df['分类'].value_counts()
    categories = [
        {'name': cat, 'count': int(cnt), 'icon': get_category_icon(cat)}
        for cat, cnt in counts.items()
    ]
    categories.sort(key=lambda x: -x['count'])
    return jsonify({'success': True, 'data': categories})


def _fetch_amap_spots(keywords, city='', offset=20):
    """调用高德API搜索景区景点（只搜景区，排除酒店/售票处等）"""
    # 高德景区相关类型编码，只搜这些
    # 110100风景名胜 110101旅游景点 110102世界遗产 110103自然保护区 110104森林公园
    # 110200科教文化服务 110202博物馆 110203科技馆 110204展览馆 110205美术馆
    # 110300休闲游乐 110301公园广场 110302游乐园 110303动植物园 110304水上乐园
    # 110400宗教设施 110401寺庙 110402教堂 110403清真寺
    scenic_types = '110100|110200|110300|110400'
    
    try:
        resp = requests.get(f"{AMAP_BASE_URL}/place/text", params={
            'key': AMAP_KEY, 'keywords': keywords,
            'types': scenic_types,
            'city': city or '全国', 'citylimit': bool(city),
            'offset': offset, 'extensions': 'all'
        }, timeout=10)
        data = resp.json()
        if data.get('status') == '1' and data.get('pois'):
            return data['pois']
    except Exception as e:
        print(f"[AMAP] Search error: {e}")
    return []


# 非景区黑名单关键词
_AMAP_BLACKLIST = [
    '售票', '票务', '售票处', '检票', '入口', '停车场', '停车场出入口',
    '酒店', '宾馆', '民宿', '旅馆', '客栈', '公寓', '旅社', '招待所',
    '餐厅', '饭店', '饭馆', '快餐', '小吃', '奶茶', '咖啡', '烧烤',
    '商店', '超市', '便利店', '驿站', '游客中心', '服务区', '卫生间',
    '厕所', '充电桩', '加油站', '公交', '地铁站', '火车站', '机场',
    '银行', 'ATM', '医院', '诊所', '药店', '学校', '培训',
    '物业', '小区', '社区', '居委会', '派出所',
]


def _is_scenic_poi(poi):
    """判断高德POI是否是真正的景区（过滤售票处、酒店等）"""
    name = poi.get('name', '')
    poi_type = poi.get('type', '')
    
    # 检查黑名单
    for kw in _AMAP_BLACKLIST:
        if kw in name:
            return False
    
    # 高德一级分类黑名单
    blocked_top_types = {'住宿服务', '餐饮服务', '购物服务', '生活服务',
                         '商务住宅', '交通设施服务', '医疗保健服务',
                         '政府机构及社会团体', '公司企业', '金融保险服务',
                         '汽车服务', '汽车维修', '摩托车服务', '宠物服务',
                         '体育休闲服务'}
    top_type = poi_type.split(';')[0].strip() if poi_type else ''
    if top_type in blocked_top_types:
        return False
    
    return True


def _amap_type_to_category(poi_type, name=''):
    """将高德POI type字段映射到本地分类体系
    
    高德type格式: "一级分类;二级分类;三级分类"
    例如: "风景名胜;旅游景点;博物馆", "科教文化服务;博物馆;美术馆"
    """
    if not poi_type:
        return get_category_for_spot(name)
    
    parts = [p.strip() for p in poi_type.split(';') if p.strip()]
    full = ''.join(parts)
    
    # 高德二级/三级分类 → 本地分类映射（统一为8大类）
    amap_category_map = {
        # 自然风光（合并原自然景观+海滨海岛+观光体验）
        '风景名胜': '自然风光', '旅游景点': '自然风光', '山': '自然风光', '山峰': '自然风光',
        '湖泊': '自然风光', '水库': '自然风光', '河流': '自然风光', '瀑布': '自然风光',
        '森林': '自然风光', '湿地': '自然风光', '草原': '自然风光', '沙漠': '自然风光',
        '溶洞': '自然风光', '峡谷': '自然风光', '地质公园': '自然风光', '温泉': '自然风光',
        '海滩': '自然风光', '海岛': '自然风光', '海滨浴场': '自然风光', '海岸线': '自然风光',
        '国家级景点': '自然风光', '世界遗产': '自然风光', '自然保护区': '自然风光',
        '观景台': '自然风光', '索道': '自然风光', '缆车': '自然风光',
        '玻璃栈道': '自然风光', '摩天轮': '主题乐园', '观光塔': '自然风光',
        
        # 人文古迹
        '古镇': '人文古迹', '古城': '人文古迹', '古村': '人文古迹', '古街': '人文古迹',
        '寺庙': '人文古迹', '教堂': '人文古迹', '清真寺': '人文古迹', '道观': '人文古迹',
        '陵园': '人文古迹', '故居': '人文古迹', '遗址': '人文古迹', '古塔': '人文古迹',
        '城墙': '人文古迹', '长城': '人文古迹', '石窟': '人文古迹', '牌坊': '人文古迹',
        '文物古迹': '人文古迹', '历史文化街区': '人文古迹', '名村': '人文古迹',
        
        # 博物馆展览
        '博物馆': '博物馆展览', '展览馆': '博物馆展览', '纪念馆': '博物馆展览',
        '科技馆': '博物馆展览', '美术馆': '博物馆展览', '天文馆': '博物馆展览',
        '海洋馆': '博物馆展览', '文化馆': '博物馆展览', '展览': '博物馆展览',
        '陈列馆': '博物馆展览', '水族馆': '博物馆展览',
        
        # 主题乐园（合并原亲子乐园）
        '主题乐园': '主题乐园', '游乐园': '主题乐园', '水上乐园': '主题乐园',
        '欢乐谷': '主题乐园', '迪士尼': '主题乐园', '方特': '主题乐园',
        '儿童乐园': '主题乐园', '亲子乐园': '主题乐园',
        
        # 公园广场
        '公园': '公园广场', '广场': '公园广场', '城市广场': '公园广场',
        '森林公园': '公园广场', '湿地公园': '公园广场', '城市公园': '公园广场',
        '植物园': '公园广场', '动物园': '公园广场',
        
        # 购物美食
        '商业街': '购物美食', '步行街': '购物美食', '购物中心': '购物美食',
        '小吃街': '购物美食', '美食街': '购物美食', '夜市': '购物美食',
        '免税店': '购物美食', '市场': '购物美食',
    }
    
    # 从三级到一级依次匹配，越细越优先
    for part in reversed(parts):
        for amap_type, local_cat in amap_category_map.items():
            if amap_type in part:
                return local_cat
    
    # 高德一级分类兜底映射
    amap_top_map = {
        '风景名胜': '自然风光', '科教文化服务': '博物馆展览', '体育休闲服务': '公园广场',
        '住宿服务': '其他景点', '餐饮服务': '购物美食', '购物服务': '购物美食',
        '生活服务': '其他景点', '商务住宅': '其他景点', '交通设施服务': '其他景点',
        '医疗保健服务': '其他景点', '政府机构及社会团体': '其他景点',
        '公司企业': '其他景点', '金融保险服务': '其他景点',
    }
    if parts[0] in amap_top_map:
        return amap_top_map[parts[0]]
    
    # 最终兜底：用名称关键词匹配
    return get_category_for_spot(name)


def _poi_to_local_format(poi, df):
    """将高德POI转换为与本地数据一致的中文字段格式"""
    name = poi.get('name', '')
    local = match_local_spot(df, name)

    # 评分：优先高德，回退本地
    rating = poi.get('biz_ext', {}).get('rating', '')
    if not rating and local is not None:
        r = safe_float(local['评分'], default=-1)
        rating = r if r > 0 else ''

    # 价格
    cost = poi.get('biz_ext', {}).get('cost')
    if isinstance(cost, list):
        cost = cost[0] if cost else None
    price = safe_float(local['价格']) if local is not None else (safe_float(cost) if cost else 0)

    # 分类：优先本地数据，否则用高德type精确映射
    poi_type = poi.get('type', '')
    intro = str(local['简介']) if local is not None and pd.notna(local.get('简介')) else poi_type.split(';')[-1] if poi_type else ''
    if local is not None and pd.notna(local.get('分类')):
        category = str(local['分类'])
    else:
        category = _amap_type_to_category(poi_type, name)

    return {
        '名称': name,
        '评分': safe_float(rating) if rating else 0,
        '价格': price,
        '星级': str(local['星级']) if local is not None and pd.notna(local.get('星级')) else '',
        '省/市/区': str(local['省/市/区']) if local is not None and pd.notna(local.get('省/市/区')) else f"{poi.get('cityname', '')}·{poi.get('cityname', '')}·{poi.get('adname', '')}",
        '简介': intro,
        '具体地址': poi.get('address', '地址未知'),
        '是否免费': bool(local['是否免费']) if local is not None and pd.notna(local.get('是否免费')) else (price == 0),
        '销量': safe_int(local.get('销量', 0)) if local is not None else 0,
        '城市': poi.get('cityname', ''),
        '_city': poi.get('cityname', ''),
        '分类': category,
        '分类图标': get_category_icon(category),
        '图片': '',
        '来源': '高德API',
        '高德ID': poi.get('id', ''),
    }


@app.route('/api/travel/spots')
def get_travel_spots():
    """获取景点列表 - 本地数据优先，不足时用高德API补充"""
    df = load_travel_data()

    city = request.args.get('city', '')
    keyword = request.args.get('keyword', '')
    category = request.args.get('category', '')
    free_only = request.args.get('free', 'false').lower() == 'true'
    min_rating = request.args.get('minRating', type=float, default=0)
    max_price = request.args.get('maxPrice', type=float, default=None)
    limit = int(request.args.get('limit', 50))

    # ---- Step 1: 本地数据筛选 ----
    local_spots = []
    if not df.empty:
        result = df.copy()
        if city:
            result = result[result['_city'].str.contains(city, na=False)]
        if keyword:
            result = result[
                result['名称'].str.contains(keyword, na=False, case=False) |
                result['简介'].str.contains(keyword, na=False, case=False)
            ]
        if category:
            result = result[result['分类'] == category]
        if free_only:
            result = result[result['是否免费'] == True]
        if min_rating > 0:
            result = result[result['评分'] >= min_rating]
        if max_price is not None and max_price > 0:
            result = result[result['价格'] <= max_price]

        result = result.sort_values('评分', ascending=False).head(limit)
        for _, row in result.iterrows():
            spot = {k: clean_value(v) for k, v in row.to_dict().items()}
            spot['分类'] = row.get('分类', '其他景点')
            spot['分类图标'] = get_category_icon(row.get('分类', '其他景点'))
            spot['图片'] = ''
            spot['来源'] = '本地数据'
            local_spots.append(spot)

    # ---- Step 2: 本地数据不足时，用高德API补充 ----
    amap_spots = []
    if len(local_spots) < limit and (city or keyword):
        search_kw = keyword if keyword else '景点'
        amap_pois = _fetch_amap_spots(search_kw, city, offset=limit)

        # 获取本地已有景点名（用于去重）
        local_names = set()
        for s in local_spots:
            n = s['名称']
            local_names.add(n)
            # 也加入核心名去重
            core = n.split('(')[0].split('（')[0].strip()
            if len(core) >= 2:
                local_names.add(core)

        for poi in amap_pois:
            if len(local_spots) + len(amap_spots) >= limit:
                break
            poi_name = poi.get('name', '')
            poi_core = poi_name.split('(')[0].split('（')[0].strip()

            # 过滤非景区POI
            if not _is_scenic_poi(poi):
                continue

            # 去重：核心名已存在则跳过
            if poi_name in local_names or poi_core in local_names:
                continue
            if len(poi_core) >= 2:
                local_names.add(poi_core)

            spot = _poi_to_local_format(poi, df)

            # 价格过滤
            if max_price is not None and max_price > 0 and spot['价格'] > max_price:
                continue
            if min_rating > 0 and spot['评分'] < min_rating:
                continue

            amap_spots.append(spot)

    # ---- Step 3: 合并返回 ----
    all_spots = local_spots + amap_spots

    return jsonify({
        'success': True, 'data': all_spots, 'total': len(all_spots),
        'local_count': len(local_spots),
        'amap_count': len(amap_spots),
        'filters': {
            'city': city, 'keyword': keyword, 'category': category,
            'freeOnly': free_only, 'minRating': min_rating, 'maxPrice': max_price
        }
    })


@app.route('/api/travel/spots/images')
def get_spots_images():
    """批量获取景点图片（前端异步调用）"""
    names_json = request.args.get('names', '[]')
    cities_json = request.args.get('cities', '[]')
    try:
        names = json.loads(names_json)
        cities = json.loads(cities_json)
    except Exception:
        return jsonify({'success': False, 'error': '参数格式错误'})

    images = {}
    for i, name in enumerate(names[:20]):
        if name:
            city = cities[i] if i < len(cities) else ''
            url = get_spot_image_from_amap(name, city)
            images[name] = url or ''

    return jsonify({'success': True, 'data': images})


@app.route('/api/travel/weather')
def get_travel_weather():
    """获取城市天气"""
    city = request.args.get('city', '')
    if not city:
        return jsonify({'success': False, 'error': '请提供城市名称'})

    try:
        resp = requests.get(f"{AMAP_BASE_URL}/weather/weatherInfo", params={
            'key': AMAP_KEY, 'city': city, 'extensions': 'base'
        }, timeout=10)
        data = resp.json()

        if data.get('status') == '1' and data.get('lives'):
            live = data['lives'][0]
            return jsonify({
                'success': True,
                'data': {
                    'weather': live.get('weather', ''),
                    'temperature': live.get('temperature', ''),
                    'wind': live.get('winddirection', ''),
                    'humidity': live.get('humidity', ''),
                    'city': live.get('city', '')
                }
            })
        return jsonify({'success': False, 'error': data.get('info', '未找到天气信息')})
    except requests.exceptions.Timeout:
        return jsonify({'success': False, 'error': '天气查询超时'})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/travel/poi')
def search_poi():
    """POI搜索 - 使用高德API搜索景点并结合本地数据增强"""
    df = load_travel_data()
    keywords = request.args.get('keywords', '')
    city = request.args.get('city', '')
    limit = int(request.args.get('limit', 30))

    if not keywords and not city:
        return jsonify({'success': False, 'error': '请提供关键词或城市名称'})

    try:
        all_pois = []
        if not keywords:
            # 无关键词时搜索多种景点类型
            spot_types = ['风景名胜', '公园', '寺庙', '博物馆', '古镇', '海滩',
                          '自然保护区', '动物园']
            for spot_type in spot_types:
                try:
                    resp = requests.get(f"{AMAP_BASE_URL}/place/text", params={
                        'key': AMAP_KEY, 'keywords': spot_type,
                        'city': city or '全国', 'citylimit': bool(city),
                        'offset': 20, 'extensions': 'all'
                    }, timeout=10)
                    data = resp.json()
                    if data.get('status') == '1' and data.get('pois'):
                        all_pois.extend(data['pois'])
                except Exception:
                    continue
        else:
            resp = requests.get(f"{AMAP_BASE_URL}/place/text", params={
                'key': AMAP_KEY, 'keywords': keywords,
                'city': city or '全国', 'citylimit': bool(city),
                'offset': limit, 'extensions': 'all'
            }, timeout=15)
            data = resp.json()
            if data.get('status') == '1' and data.get('pois'):
                all_pois = data['pois']

        # 去重
        seen = set()
        unique_pois = []
        for poi in all_pois:
            pid = poi.get('id')
            if pid and pid not in seen:
                seen.add(pid)
                unique_pois.append(poi)

        pois = [build_poi_item(poi, df) for poi in unique_pois[:limit]]

        return jsonify({
            'success': True, 'data': pois,
            'total': len(unique_pois), 'page': 1, 'limit': limit
        })

    except Exception as e:
        print(f"[POI] Error: {e}")
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/travel/ask', methods=['POST'])
def travel_qa():
    """旅行问答 - 结合高德API和本地数据进行推荐"""
    question = request.json.get('question', '')
    if not question:
        return jsonify({'success': False, 'error': '请输入问题'})

    df = load_travel_data()
    if df.empty:
        return jsonify({'success': False, 'error': '数据加载失败'})

    q = question.lower()

    # 解析城市
    city = None
    for c in df['_city'].dropna().unique():
        if c and (c in question or c.lower() in q):
            city = c
            break

    # 解析分类偏好
    target_category = None
    for cat, kws in QA_CATEGORY_KEYWORDS.items():
        if any(kw in q for kw in kws):
            target_category = cat
            break

    # 解析搜索关键词
    search_keywords = []
    kw_map = {'公园': '公园', '博物馆': '博物馆', '寺庙': '寺庙', '古镇': '古镇',
              '海滩': '海滩', '山': '山', '乐园': '乐园', '动物园': '动物'}
    for kw, key in kw_map.items():
        if any(k in q for k in [kw] + QA_CATEGORY_KEYWORDS.get(
            {'公园': '公园广场', '博物馆': '博物馆展览', '寺庙': '人文古迹',
             '古镇': '人文古迹', '海滩': '自然风光', '山': '自然风光',
             '乐园': '主题乐园', '动物园': '主题乐园'}.get(kw, ''), [])):
            search_keywords.append(key)

    free_only = '免费' in question or '不要钱' in q

    # 获取天气
    weather_text = ''
    if city:
        live = get_weather_from_amap(city)
        if live:
            weather_text = (f"🌤️ {live.get('city', city)}当前天气: "
                            f"{live.get('weather', '未知')} {live.get('temperature', '--')}°C，"
                            f"风向{live.get('winddirection', '未知')}，湿度{live.get('humidity', '--')}%。")
    if not weather_text:
        weather_text = '(未获取到天气信息)'

    # 高德API搜索景点
    amap_spots = []
    try:
        skw = ' '.join(search_keywords) if search_keywords else '景点'
        resp = requests.get(f"{AMAP_BASE_URL}/place/text", params={
            'key': AMAP_KEY, 'keywords': skw,
            'city': city or '全国', 'citylimit': bool(city),
            'offset': 10, 'extensions': 'all'
        }, timeout=15)
        data = resp.json()
        if data.get('status') == '1' and data.get('pois'):
            for poi in data['pois'][:10]:
                name = poi.get('name', '')
                local = match_local_spot(df, name)
                rating = poi.get('biz_ext', {}).get('rating', '')
                if not rating and local is not None:
                    r = safe_float(local['评分'], default=-1)
                    rating = r if r > 0 else ''
                amap_spots.append({
                    'name': name,
                    'address': poi.get('address', '地址未知'),
                    'type': poi.get('type', '').split(';')[0],
                    'rating': rating,
                    'price': safe_float(local['价格']) if local is not None else 0,
                    'photos': [p.get('url', '') for p in poi.get('photos', [])[:2]],
                    'district': poi.get('adname', ''),
                    'intro': str(local['简介']) if local is not None and pd.notna(local.get('简介')) else '',
                    'star': str(local['星级']) if local is not None and pd.notna(local.get('星级')) else ''
                })
    except Exception as e:
        print(f"[QA] Amap Error: {e}")

    # 本地数据库搜索
    result = df.copy()
    if city:
        result = result[result['_city'].str.contains(city, na=False)]
    for kw in search_keywords:
        result = result[
            result['名称'].str.contains(kw, na=False, case=False) |
            result['简介'].str.contains(kw, na=False, case=False)
        ]
    if free_only:
        result = result[result['是否免费'] == True]
    if target_category:
        result = result[result['分类'] == target_category]
    result = result.sort_values('评分', ascending=False).head(10)

    # 合并去重
    amap_names = {s['name'] for s in amap_spots}
    for _, row in result.iterrows():
        name = row.get('名称', '')
        if name and name not in amap_names:
            cat = row.get('分类', '其他景点')
            amap_spots.append({
                'name': name, 'address': row.get('具体地址', '地址未知'),
                'type': '', 'category': cat, 'categoryIcon': get_category_icon(cat),
                'rating': row.get('评分', ''), 'price': row.get('价格', 0),
                'photos': [], 'district': row.get('省/市/区', ''),
                'intro': str(row.get('简介', '')), 'star': str(row.get('星级', ''))
            })

    spots_text = '\n'.join([
        f"【{s['name']}】{s.get('categoryIcon', '')}{s.get('category', '景点')} "
        f"| 评分:{s.get('rating') or '无'}分 | 人均:{format_price(s.get('price', 0))} "
        f"| {s.get('star', '') or ''} | {s.get('district', '')}"
        for s in amap_spots[:10]
    ]) if amap_spots else "暂无相关景点"

    system_prompt = """你是一个热情专业的旅行规划师，擅长根据用户需求推荐旅游景点。
请用亲切、口语化的方式回答，像朋友聊天一样。
你拥有高德地图API获取的实时景点数据，以及本地景点的详细信息。
请结合这些数据给出个性化推荐，包括：
1. 对用户需求的理解
2. 具体景点推荐
3. 每个景点的亮点和特色
4. 实用小贴士
5. 根据天气给出穿衣/行程建议
6. 适当的幽默和emoji让内容更生动
请优先推荐数据中的景点。"""

    user_prompt = f"""用户问题: {question}\n\n天气: {weather_text}

搜索到的景点信息（共{len(amap_spots)}个）:
{spots_text}

请根据以上信息给出贴心、实用的旅行建议。如果数据不足，可以结合你的知识补充。回答要有条理，使用emoji让内容更生动。"""

    try:
        headers = {'Content-Type': 'application/json', 'Authorization': f'Bearer {DASHSCOPE_KEY}'}
        payload = {
            'model': 'qwen-plus',
            'messages': [
                {'role': 'system', 'content': system_prompt},
                {'role': 'user', 'content': user_prompt}
            ],
            'temperature': 0.8,
            'max_tokens': 1200
        }
        resp = requests.post(DASHSCOPE_URL, headers=headers, json=payload, timeout=120)
        result_data = resp.json()

        if result_data.get('choices'):
            answer = result_data['choices'][0]['message']['content']
            return jsonify({'success': True, 'answer': answer})
        elif result_data.get('error'):
            return jsonify({'success': False, 'error': result_data['error'].get('message', 'API调用失败')})
        return jsonify({'success': False, 'error': '未知错误'})
    except requests.exceptions.Timeout:
        return jsonify({'success': False, 'error': 'AI响应超时，请重试'})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})


@app.route('/api/travel/fetch-page')
def fetch_page_content():
    """抓取网页正文内容供内嵌查看"""
    url = request.args.get('url', '').strip()
    if not url:
        return jsonify({'success': False, 'error': '缺少URL'})

    if not url.startswith('http'):
        url = 'https://' + url

    try:
        resp = requests.get(url, headers=_BROWSER_HEADERS, timeout=10)
        resp.encoding = resp.apparent_encoding or 'utf-8'
        soup = BeautifulSoup(resp.text, 'html.parser')

        # 提取标题
        title = soup.title.get_text(strip=True) if soup.title else ''

        # 移除无用标签
        for tag in soup(['script', 'style', 'nav', 'header', 'footer', 'aside', 'iframe', 'noscript']):
            tag.decompose()

        # 尝试提取正文（优先<article>，其次最大文本块）
        article = soup.find('article')
        if article:
            body_el = article
        else:
            # 找文本量最大的 <div>
            candidates = soup.find_all(['div', 'main', 'section'])
            body_el = max(candidates, key=lambda el: len(el.get_text(strip=True))) if candidates else soup.find('body', soup.body)

        if not body_el:
            return jsonify({'success': False, 'error': '无法提取页面内容'})

        # 提取段落
        paragraphs = []
        for el in body_el.find_all(['p', 'h1', 'h2', 'h3', 'h4']):
            text = el.get_text(strip=True)
            if len(text) > 10:
                tag = el.name if el.name in ('h1', 'h2', 'h3', 'h4') else 'p'
                paragraphs.append({'tag': tag, 'text': text})

        if not paragraphs:
            # fallback: 用整个body的文本
            text = body_el.get_text('\n', strip=True)
            paragraphs = [{'tag': 'p', 'text': t} for t in text.split('\n') if len(t) > 10]

        return jsonify({
            'success': True,
            'data': {
                'title': title,
                'url': url,
                'paragraphs': paragraphs[:80]
            }
        })
    except requests.exceptions.Timeout:
        return jsonify({'success': False, 'error': '页面加载超时'})
    except Exception as e:
        return jsonify({'success': False, 'error': f'抓取失败: {str(e)}'})


@app.route('/api/travel/reviews')
def get_spot_reviews():
    """搜索景点真实用户评论"""
    name = request.args.get('name', '').strip()
    city = request.args.get('city', '').strip()

    if not name:
        return jsonify({'success': False, 'error': '请提供景点名称'})

    reviews = search_real_reviews(name, city)

    return jsonify({
        'success': True,
        'data': {
            'spot_name': name,
            'city': city,
            'reviews': reviews,
            'total': len(reviews)
        }
    })


if __name__ == '__main__':
    import sys, io
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')
    print('=' * 50)
    print('  Travel Destination Recommender System')
    print('=' * 50)
    print(f'  AMAP Key: {AMAP_KEY[:10]}...')
    print(f'  DashScope Key: {DASHSCOPE_KEY[:10]}...')
    print(f'  Visit: http://localhost:5000')
    print('=' * 50)
    app.run(host='0.0.0.0', port=5000, debug=True)
