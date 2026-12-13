# -*- coding: utf-8 -*-
"""Runtime namespace for the fertilizer decision platform.

The former notebook exec-string modules are maintained here as ordinary Python
source so their functions share one explicit namespace.
"""
from fertilizer_app_main import *

def identify_farm(doc):
    import re
    for p in doc.paragraphs:
        m = re.fullmatch(r'\s*事\s*業\s*[：:]\s*(.+?(?:畜牧場|牧場))\s*', p.text)
        if m: return m.group(1).strip()
    for p in doc.paragraphs:
        m = re.fullmatch(r'\s*[-－]\s*(.+?(?:畜牧場|牧場))\s*', p.text)
        if m:
            name = re.sub(r'^(?:高雄|台南|臺南|雲林|屏東|嘉義|彰化|台中|臺中|桃園|新竹|苗栗|南投|宜蘭|花蓮|台東|臺東|台北|臺北|新北|基隆|澎湖|金門|連江)(?:縣|市)?\s+', '', m.group(1)).strip()
            return name
    raise ValueError('無法辨識畜牧場名稱')

# ==========================================
# 第二部分：上傳及解析肥分計畫書
# ==========================================

import re
import math
import io
import pandas as pd
import matplotlib.pyplot as plt


from IPython.display import display, clear_output
from docx import Document





# ==========================================
# 1. 數值轉換函數
# ==========================================

def num(s):
    s = str(s).replace(',', '').strip()

    if not re.fullmatch(r'\d+(?:\.\d+)?', s):
        raise ValueError('無法辨識數值：' + s)

    return float(s)


# ==========================================
# 2. Word 計畫書解析函數
# ==========================================

def parse(doc):

    tables = [
        [[c.text.strip() for c in r.cells]
         for r in t.rows]
        for t in doc.tables
    ]

    text = '\n'.join(p.text for p in doc.paragraphs)

    farm = identify_farm(doc)

    chem = {}
    lands = {}
    crops = []
    detail = []
    ranges = []
    limits = {}

    for t in tables:

        # 擷取沼液檢測數值
        for i, r in enumerate(t):

            if (
                r[0] == '檢測值'
                and i >= 2
                and 'TN' in ' '.join(t[i-2])
            ):

                for key, val in zip(
                    ['pH', 'EC', 'TN', 'TP', 'Cu', 'Zn'],
                    r[1:]
                ):

                    try:
                        chem[key] = num(val.split('(')[0])

                    except ValueError:
                        chem[key] = None

        h = ' '.join(t[0])

        # 擷取各筆農地資料
        if '地號' in h and '質地' in h:

            for r in t[1:]:

                if r[0].startswith('施灌面積'):
                    continue

                lands[r[0]] = {
                    '地號': r[4],
                    '面積': num(r[5]),
                    '作物': r[8],
                    '土壤': r[9],
                    '縣市': r[1]
                }

        # 擷取各類作物施灌總量
        if '施灌作物別' in h and '總施灌量' in h:

            for r in t[1:]:

                if r[0] == '總計':
                    continue

                crops.append((
                    r[1],
                    num(r[2]),
                    num(r[3])
                ))

        # 擷取各作物施灌明細
        if '每年總' in h and '次數' in h:
            detail.append(t[2:-1])

        # 擷取表二歷史數值級距
        if (
            '氫離子' in h
            and any('0-25%' in r[0] for r in t)
        ):
            ranges = t

        # 擷取土壤質地及參考施灌深度
        if t[0] == ['土壤質地', '本案施灌地', '施灌深度']:

            for r in t[1:]:

                m = re.search(
                    r'(\d+(?:\.\d+)?)公分',
                    r[2]
                )

                if m:
                    limits[r[0]] = float(m.group(1)) * 10


    # ==========================================
    # 3. 資料完整性檢查
    # ==========================================

    if not lands or not crops or len(crops) != len(detail):

        raise ValueError(
            '農地表、作物總表或施灌明細表格式不符，'
            '請核對原始 Word 計畫書。'
        )


    # ==========================================
    # 4. 整合各筆農地與作物資料
    # ==========================================

    rows = []

    for (crop, a, v), rs in zip(crops, detail):

        for r in rs:

            if r[0] not in lands:

                raise ValueError(
                    '農地編號無法配對：' + r[0]
                )

            l = lands[r[0]]

            if (
                abs(num(r[4]) - l['面積']) > 0.00001
                or crop not in l['作物']
            ):

                print(
                    '警告：作物或面積配對不一致',
                    r[0], crop, r[4], l
                )

            rows.append({
                'ID': r[0],
                'crop': crop,
                'area': l['面積'],
                'soil': l['土壤'],
                'land': l['地號'],
                'tons': num(r[10]),
                'period': int(num(r[9])),
                'events': int(num(r[8]))
            })

    df = pd.DataFrame(rows)

    # 驗算施灌明細與總表
    if abs(df.tons.sum() - sum(c[2] for c in crops)) > 1:

        raise ValueError(
            '明細與總表施灌量不一致'
        )

    return farm, chem, lands, df, ranges, limits, crops


# ==========================================
# 5. 使用者上傳肥分計畫書
# ==========================================

print('請上傳第一部分生成的肥分計畫書（.docx）')

# ==========================================
# 網頁版肥分計畫書讀取函數
# ==========================================

def load_plan(file_path):

    global farm, chem, lands
    global base, ranges, limits, crops
    global source, original_chem, chem_records

    if file_path is None:
        raise ValueError('請先上傳肥分計畫書')

    source = os.path.basename(file_path)

    doc = Document(file_path)

    (
        farm,
        chem,
        lands,
        base,
        ranges,
        limits,
        crops
    ) = parse(doc)

    original_chem = chem.copy()

    chem_records = pd.DataFrame([
        {
            '檢測紀錄': '原始肥分計畫書',
            **original_chem
        }
    ])

    return farm, chem, lands, base


print('肥分計畫書讀取模組已載入')

# ==========================================
# 第三部分：網頁參數設定
# ==========================================

web_scenario = None
web_config = None

CHEM_KEYS = ['pH', 'EC', 'TN', 'TP', 'Cu', 'Zn']

# ==========================================
# 1. 建立初始農地設定表
# ==========================================

def prepare_web_land():

    df = base.copy().reset_index(drop=True)

    df['row_id'] = np.arange(1, len(df) + 1)

    df['base_events'] = 0
    df['top_events'] = df['events']
    df['mix'] = 1.0

    df['depth_limit'] = (
        df['soil'].map(limits).fillna(0)
    )

    return df[[
        'row_id',
        'ID',
        'crop',
        'area',
        'land',
        'soil',
        'tons',
        'period',
        'events',
        'base_events',
        'top_events',
        'mix',
        'depth_limit'
    ]]


# ==========================================
# 2. 建立土壤監測設定表
# ==========================================

def prepare_web_soil():

    records = []

    for land_id in lands:

        records.append({
            'ID': land_id,
            'point': '',
            'date': '',
            'limit_source': '',
            'Cu': np.nan,
            'Zn': np.nan,
            'EC': np.nan,
            'Cu_limit': np.nan,
            'Zn_limit': np.nan,
            'EC_limit': np.nan
        })

    return pd.DataFrame(records)


# ==========================================
# 3. 處理選填數值
# ==========================================

def optional_value(value):

    if value is None:
        return None

    if str(value).strip() == '':
        return None

    if pd.isna(value):
        return None

    value = float(value)

    if not np.isfinite(value) or value < 0:
        raise ValueError('數值必須為有限非負數')

    return value


# ==========================================
# 4. 儲存網頁參數
# ==========================================

def save_web_settings(
    land_df,
    soil_df,
    county,
    animal,
    treatment,
    density,
    ph,
    ec,
    tn,
    tp,
    cu,
    zn,
    supply_mode,
    daily_wastewater,
    annual_wastewater,
    operation_days,
    available_ratio,
    storage_capacity,
    initial_storage,
    truck_capacity,
    truck_count,
    work_days,
    transport_period,
    transport_mode,
    show_ranges
):

    global web_scenario, web_config

    df = pd.DataFrame(land_df).copy()

    numeric_columns = [
        'area',
        'tons',
        'period',
        'events',
        'base_events',
        'mix',
        'depth_limit'
    ]

    for col in numeric_columns:

        df[col] = pd.to_numeric(
            df[col],
            errors='raise'
        )

        if not np.isfinite(df[col]).all():
            raise ValueError(f'{col} 存在無效數值')

    if (df['area'] <= 0).any():
        raise ValueError('農地面積必須大於零')

    if (df['tons'] < 0).any():
        raise ValueError('施灌量不可為負數')

    for col in ['period', 'events']:

        if (df[col] < 1).any():
            raise ValueError(f'{col} 必須大於零')

        if (df[col] % 1 != 0).any():
            raise ValueError(f'{col} 必須為整數')

    if (
        (df['base_events'] < 0).any()
        or (df['base_events'] % 1 != 0).any()
        or (df['base_events'] > df['events']).any()
    ):
        raise ValueError('基肥次數設定錯誤')

    if (
        (df['mix'] < 0).any()
        or (df['depth_limit'] < 0).any()
    ):
        raise ValueError('混水比例及深度不可為負數')

    df['top_events'] = (
        df['events'] - df['base_events']
    )

    # 核對農地明細身分及面積

    original = prepare_web_land()

    if len(df) != len(original):
        raise ValueError('不可任意新增或刪除農地明細')

    for col in ['row_id', 'ID', 'crop', 'land']:

        if (
            df[col].astype(str).tolist()
            != original[col].astype(str).tolist()
        ):
            raise ValueError(f'不可修改原始欄位：{col}')

    if not np.allclose(
        df['area'],
        original['area']
    ):
        raise ValueError('不可修改原始農地面積')

    chemistry = dict(zip(
        CHEM_KEYS,
        [
            optional_value(ph),
            optional_value(ec),
            optional_value(tn),
            optional_value(tp),
            optional_value(cu),
            optional_value(zn)
        ]
    ))

    if chemistry['pH'] is not None:

        if not 0 <= chemistry['pH'] <= 14:
            raise ValueError('pH 必須介於0至14')

    if density <= 0 or (transport_mode != '不進行車輛載運分析' and (truck_capacity is None or truck_capacity <= 0)):
        raise ValueError('密度及載重必須大於零')

    if not 0 <= available_ratio <= 100:
        raise ValueError('可供施灌比例必須介於0至100%')

    for value, name, maximum in [
        (operation_days, '運作天數', 366),
        *(([(work_days, '載運作業天數', 366), (truck_count, '車輛數量', None)]) if transport_mode != '不進行車輛載運分析' else [])
    ]:

        if value is None or value < 1 or value % 1 != 0:
            raise ValueError(f'{name}必須為正整數')

        if maximum and value > maximum:
            raise ValueError(f'{name}超過合理範圍')

    daily = optional_value(daily_wastewater)
    annual = optional_value(annual_wastewater)

    if supply_mode == '每日廢水產生量':

        annual = (
            daily * operation_days
            if daily is not None else None
        )

    elif supply_mode == '尚無資料':

        annual = None
        daily = None

    else:

        daily = None

    soil_df = pd.DataFrame(soil_df).copy()

    if soil_df['ID'].astype(str).tolist() != (
        prepare_web_soil()['ID'].astype(str).tolist()
    ):
        raise ValueError('土壤監測農地編號不一致')

    for col in [
        'Cu', 'Zn', 'EC',
        'Cu_limit', 'Zn_limit', 'EC_limit'
    ]:

        soil_df[col] = soil_df[col].apply(
            lambda x: optional_value(x)
        )

    web_scenario = df

    web_config = {
        'county': county,
        'animal': animal,
        'treatment': treatment,

        'description':
            f'本場畜牧種類為{animal}，'
            f'處理方式為{treatment}。',

        'density': float(density),

        'chemistry': chemistry,
        'chemistry_record': '網頁輸入檢測值',

        'supply_mode': supply_mode,
        'daily_wastewater': daily,
        'annual_wastewater': annual,
        'operation_days': int(operation_days),
        'available_ratio': float(available_ratio),

        'storage_capacity':
            optional_value(storage_capacity),

        'initial_storage':
            optional_value(initial_storage),

        'truck_capacity': float(truck_capacity) if transport_mode != '不進行車輛載運分析' else None,
        'truck_count': int(truck_count) if transport_mode != '不進行車輛載運分析' else None,
        'work_days': int(work_days) if transport_mode != '不進行車輛載運分析' else None,

        'transport_period': transport_period,
        'transport_mode': transport_mode,

        'soil_monitoring': soil_df,
        'show_ranges': show_ranges
    }

    return '參數儲存成功'


# ==========================================
# 5. 提供第四部分使用的設定函數
# ==========================================

def get_settings():

    if web_scenario is None or web_config is None:

        raise ValueError('請先完成網頁參數設定')

    return (
        web_scenario.copy(deep=True),
        copy.deepcopy(web_config)
    )


print('網頁參數設定模組已載入')

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
import math
import os

from IPython.display import display, clear_output



# ==========================================
# 1. 中文圖表設定
# ==========================================

font_path = (
    '/usr/share/fonts/opentype/noto/'
    'NotoSansCJK-Regular.ttc'
)

if os.path.exists(font_path):

    fm.fontManager.addfont(font_path)

    plt.rcParams['font.family'] = (
        fm.FontProperties(
            fname=font_path
        ).get_name()
    )

plt.rcParams['axes.unicode_minus'] = False
plt.rcParams['figure.dpi'] = 120

GREEN = '#438B76'
BLUE = '#6486AF'
ORANGE = '#D99A56'
RED = '#C65D57'
GRAY = '#A8ADB3'

results = {}


# ==========================================
# 2. 共用數值處理函數
# ==========================================

def safe_divide(a, b):

    if pd.isna(a) or pd.isna(b) or b <= 0:
        return np.nan

    return a / b


def safe_sum(series):

    # 任何一筆缺值時，不將缺值當成0

    if series.isna().any():
        return np.nan

    return series.sum()


def fmt(value, digits=2):

    if pd.isna(value):
        return '資料不足'

    return f'{value:,.{digits}f}'


def percentage_change(old, new):

    if pd.isna(old) or pd.isna(new) or old == 0:
        return np.nan

    return (new - old) / old * 100


# ==========================================
# 3. 原始方案資料整理
# ==========================================

def prepare_original():

    original = base.copy().reset_index(drop=True)

    original['row_id'] = (
        np.arange(len(original)) + 1
    )

    # 原始混水比例暫採1：1
    original['mix'] = 1.0

    # 原始基肥次數尚未確認
    original['base_events'] = np.nan
    original['top_events'] = np.nan

    original['depth_limit'] = (
        original['soil']
        .map(limits)
        .fillna(0)
    )

    return original


# ==========================================
# 4. 施灌過程與水力負荷計算
# ==========================================

def calculate_irrigation(
    df,
    config,
    chemistry
):

    df = df.copy()

    density_value = config['density']

    if density_value <= 0:
        raise ValueError('沼液密度必須大於0')

    required = [
        'area', 'tons',
        'period', 'events',
        'mix', 'depth_limit'
    ]

    for column in required:

        df[column] = pd.to_numeric(
            df[column],
            errors='raise'
        )

        if not np.isfinite(df[column]).all():

            raise ValueError(
                f'{column}包含無效數值'
            )

    if (df['area'] <= 0).any():
        raise ValueError('農地面積必須大於0')

    if (df['tons'] < 0).any():
        raise ValueError('施灌量不可為負值')

    if (
        (df['period'] <= 0).any()
        or (df['events'] <= 0).any()
    ):

        raise ValueError(
            '期數及施灌次數必須大於0'
        )

    # 面積換算

    df['area_m2'] = (
        df['area'] * 10000
    )

    # 年度施灌次數

    df['annual_events'] = (
        df['period'] * df['events']
    )

    # 沼液重量換算體積

    df['volume'] = (
        df['tons'] / density_value
    )

    # 每期施灌量

    df['period_volume'] = (
        df['volume'] / df['period']
    )

    # 單次施灌量

    df['event_volume'] = (
        df['volume'] / df['annual_events']
    )

    # 混水量

    df['water_volume'] = (
        df['volume'] * df['mix']
    )

    # 混水後總體積

    df['mixed_volume'] = (
        df['volume'] + df['water_volume']
    )

    # 單次混水後體積

    df['event_mixed_volume'] = (
        df['mixed_volume']
        / df['annual_events']
    )

    # 年度施灌深度

    df['annual_depth'] = (
        df['mixed_volume']
        / df['area_m2']
        * 1000
    )

    # 單次施灌深度

    df['event_depth'] = (
        df['event_mixed_volume']
        / df['area_m2']
        * 1000
    )

    # ======================================
    # 基肥及追肥次數與施灌量
    # ======================================

    df['annual_base_events'] = (
        df['base_events'] * df['period']
    )

    df['annual_top_events'] = (
        df['top_events'] * df['period']
    )

    # 暫採每次施灌量平均分配

    df['base_volume'] = (
        df['annual_base_events']
        * df['event_volume']
    )

    df['top_volume'] = (
        df['annual_top_events']
        * df['event_volume']
    )

    # ======================================
    # 最低施灌次數
    # ======================================

    df['min_events'] = np.nan

    df['min_events_per_period'] = np.nan

    df['depth_status'] = (
        '未設定深度上限'
    )

    for i, row in df.iterrows():

        limit = row['depth_limit']

        if limit <= 0:
            continue

        minimum = math.ceil(
            row['annual_depth'] / limit
        )

        minimum_per_period = math.ceil(
            minimum / row['period']
        )

        df.loc[i, 'min_events'] = minimum

        df.loc[i, 'min_events_per_period'] = (
            minimum_per_period
        )

        if row['event_depth'] > limit + 1e-9:

            df.loc[i, 'depth_status'] = (
                '超過設定深度'
            )

        else:

            df.loc[i, 'depth_status'] = (
                '符合設定深度'
            )

    # ======================================
    # 氮磷與重金屬質量負荷
    # ======================================

    for pollutant in [
        'TN', 'TP', 'Cu', 'Zn'
    ]:

        concentration = chemistry.get(
            pollutant
        )

        if (
            concentration is None
            or pd.isna(concentration)
        ):

            df[f'{pollutant}_load'] = np.nan

            df[f'{pollutant}_area_load'] = np.nan

            df[f'{pollutant}_event_load'] = np.nan

            continue

        # mg/L × m³ ÷1000 = kg

        df[f'{pollutant}_load'] = (

            concentration
            * df['volume']
            / 1000

        )

        df[f'{pollutant}_area_load'] = (

            df[f'{pollutant}_load']
            / df['area']

        )

        df[f'{pollutant}_event_load'] = (

            df[f'{pollutant}_load']
            / df['annual_events']

        )

    # 總磷換算五氧化二磷當量

    df['P2O5_load'] = (
        df['TP_load'] * 2.291
    )

    return df


# ==========================================
# 5. 各筆農地年度負荷加總
# ==========================================

def summarize_land(df):

    rows = []

    for land_id, group in df.groupby(
        'ID',
        sort=False
    ):

        if land_id not in lands:

            raise ValueError(
                f'找不到農地編號：{land_id}'
            )

        # 同一農地可能有不同作物
        # 面積不可重複加總

        area = float(
            lands[land_id]['面積']
        )

        if area <= 0:
            raise ValueError('農地面積異常')

        row = {

            'ID': land_id,

            'area': area,

            'crop': '、'.join(
                group['crop']
                .astype(str)
                .unique()
            ),

            'tons': group['tons'].sum(),

            'volume': group['volume'].sum(),

            'mixed_volume': (
                group['mixed_volume'].sum()
            ),

            'annual_events': (
                group['annual_events'].sum()
            )

        }

        row['annual_depth'] = (
            row['mixed_volume']
            / (area * 10000)
            * 1000
        )

        for pollutant in [
            'TN', 'TP', 'Cu', 'Zn'
        ]:

            load = safe_sum(
                group[f'{pollutant}_load']
            )

            row[f'{pollutant}_load'] = load

            row[f'{pollutant}_area_load'] = (
                safe_divide(load, area)
            )

        rows.append(row)

    return pd.DataFrame(rows)


# ==========================================
# 6. 廢水產生量與施灌供需平衡
# ==========================================

def calculate_supply(df, config):

    demand = df['volume'].sum()

    annual_wastewater = (
        config['annual_wastewater']
    )

    ratio = config['available_ratio']

    capacity = config['storage_capacity']

    opening = config['initial_storage']

    if annual_wastewater is None:

        supply = np.nan
        balance = np.nan
        satisfaction = np.nan
        shortage = np.nan
        surplus = np.nan

        status = '缺少廢水產生量資料'

    else:

        supply = (
            annual_wastewater
            * ratio / 100
        )

        balance = supply - demand

        satisfaction = (
            safe_divide(supply, demand)
            * 100
        )

        shortage = max(
            demand - supply,
            0
        )

        surplus = max(
            supply - demand,
            0
        )

        if balance < -1e-9:

            status = '年度供應不足'

        elif balance > 1e-9:

            status = '年度供應有剩餘'

        else:

            status = '年度供需平衡'

    # ======================================
    # 納入期初存量的年度平衡
    # ======================================

    if opening is not None and pd.notna(supply):

        total_available = supply + opening

        balance_with_stock = (
            total_available - demand
        )

    else:

        total_available = np.nan
        balance_with_stock = np.nan

    # 僅能計算年度理論期末差額
    # 不能由年度總量判斷每日溢流

    if pd.isna(balance_with_stock):

        storage_status = (
            '資料不足，無法估算年度期末存量'
        )

    elif balance_with_stock < 0:

        storage_status = (
            '納入期初存量後仍有供應缺口'
        )

    elif capacity is None:

        storage_status = (
            '尚未提供貯存容量'
        )

    elif balance_with_stock > capacity:

        storage_status = (
            '理論期末剩餘量超過貯存容量，'
            '須檢討其他合法去化途徑'
        )

    else:

        storage_status = (
            '年度期末差額未超過容量，'
            '仍須以實際時程檢核貯存需求'
        )

    supply_table = pd.DataFrame({

        '分析項目': [

            '年度廢水產生量（m³）',
            '可供施灌比例（%）',
            '年度可供應沼液量（m³）',
            '年度計畫施灌需求（m³）',
            '年度供需差額（m³）',
            '年度供應缺口（m³）',
            '年度剩餘量（m³）',
            '需求滿足率（%）',
            '期初可用存量（m³）',
            '含期初存量可供應量（m³）',
            '含期初存量供需差額（m³）',
            '貯存容量（m³）',
            '年度供需判讀',
            '貯存條件判讀'

        ],

        '結果': [

            annual_wastewater,
            ratio,
            supply,
            demand,
            balance,
            shortage,
            surplus,
            satisfaction,
            opening,
            total_available,
            balance_with_stock,
            capacity,
            status,
            storage_status

        ]

    })

    return {

        'table': supply_table,

        'annual_wastewater': annual_wastewater,

        'supply': supply,

        'demand': demand,

        'balance': balance,

        'shortage': shortage,

        'surplus': surplus,

        'satisfaction': satisfaction,

        'balance_with_stock': balance_with_stock,

        'status': status,

        'storage_status': storage_status

    }


# ==========================================
# 7. 土壤污染監測與施灌條件判讀
# ==========================================

def analyze_soil(
    land_summary,
    config
):

    monitoring = (
        config['soil_monitoring']
        .copy()
    )

    rows = []

    for _, row in monitoring.iterrows():

        for pollutant in [
            'Cu', 'Zn', 'EC'
        ]:

            value = row[pollutant]

            limit = row[
                f'{pollutant}_limit'
            ]

            source_text = str(
                row['limit_source']
            ).strip()

            ratio = safe_divide(
                value,
                limit
            )

            if pd.isna(ratio):

                status = '監測值或門檻不足'

            elif not source_text:

                status = (
                    '門檻來源或檢測方法待確認'
                )

            elif ratio >= 1:

                status = (
                    '達到或超過輸入門檻'
                )

            elif ratio >= 0.8:

                status = '接近輸入門檻'

            else:

                status = '低於輸入門檻'

            rows.append({

                'ID': row['ID'],

                '監測點': row['point'],

                '監測日期': row['date'],

                '污染指標': pollutant,

                '監測值': value,

                '輸入門檻': limit,

                '門檻比值': ratio,

                '門檻使用率(%)': (
                    ratio * 100
                ),

                '判讀結果': status,

                '門檻來源及方法': source_text

            })

    soil_table = pd.DataFrame(rows)

    # ======================================
    # 各筆農地綜合判讀
    # ======================================

    summary_rows = []

    for _, land in land_summary.iterrows():

        land_id = land['ID']

        selected = soil_table[
            soil_table['ID'] == land_id
        ]

        statuses = (
            selected['判讀結果'].tolist()
        )

        if '達到或超過輸入門檻' in statuses:

            advice = (
                '優先確認適用門檻與監測結果，'
                '檢討年度施灌量及是否須暫停施灌'
            )

        elif '接近輸入門檻' in statuses:

            advice = (
                '建議加強監測並檢討年度污染物負荷'
            )

        elif (
            '監測值或門檻不足' in statuses
            or '門檻來源或檢測方法待確認' in statuses
            or not statuses
        ):

            advice = (
                '資料不足，無法完成整體污染判讀'
            )

        else:

            advice = (
                '目前監測值低於輸入門檻，'
                '仍須持續追蹤'
            )

        summary_rows.append({

            'ID': land_id,

            '年度施灌量(t)': land['tons'],

            'TN負荷(kg/ha/year)': (
                land['TN_area_load']
            ),

            'Cu負荷(kg/ha/year)': (
                land['Cu_area_load']
            ),

            'Zn負荷(kg/ha/year)': (
                land['Zn_area_load']
            ),

            '綜合判讀': advice

        })

    soil_summary = pd.DataFrame(
        summary_rows
    )

    return soil_table, soil_summary


# ==========================================
# 8. 車輛載運與物流計算
# ==========================================

def calculate_transport(df, config):
    if config["transport_mode"] == "不進行車輛載運分析":
        return dict(transport=pd.DataFrame(), event_transport=pd.DataFrame(), transport_tons=None, annual_trips=None, separate_trips=None)

    truck_capacity = config[
        'truck_capacity'
    ]

    truck_count = config[
        'truck_count'
    ]

    work_days = config[
        'work_days'
    ]

    if config['transport_mode'] == '僅載運沼液':

        transport_tons = (
            df['tons'].sum()
        )

    else:

        # 混水重量以水密度1公噸/m³估算

        transport_tons = (

            df['tons'].sum()

            + df['water_volume'].sum()

        )

    annual_trips = math.ceil(

        transport_tons
        / truck_capacity

    )

    # 各筆農地與作物施灌明細分開載運
    # 不考慮不同明細共用同一車次

    if config['transport_mode'] == '僅載運沼液':

        event_tons = (

            df['tons']
            / df['annual_events']

        )

    else:

        event_tons = (

            df['tons']
            + df['water_volume']

        ) / df['annual_events']

    event_transport = df[[
        'ID',
        'crop',
        'annual_events'
    ]].copy()

    event_transport['單次施灌載運量(t)'] = (
        event_tons
    )

    event_transport['每次最低載運趟數'] = (
        np.ceil(
            event_tons / truck_capacity
        ).astype(int)
    )

    event_transport['年度分次載運趟數'] = (

        event_transport['每次最低載運趟數']

        * event_transport['annual_events']

    )

    separate_trips = int(

        event_transport[
            '年度分次載運趟數'
        ].sum()

    )

    periods = [

        ('每作業日', work_days),

        ('每曆週', 52),

        ('每曆月', 12),

        ('每年', 1)

    ]

    rows = []

    for period_name, divisor in periods:

        rows.append({

            '載運期間': period_name,

            '平均載運量(t)': (
                transport_tons / divisor
            ),

            '理論最低平均趟數': (
                annual_trips / divisor
            ),

            '分次載運平均趟數': (
                separate_trips / divisor
            ),

            '平均每車趟數': (
                separate_trips
                / divisor
                / truck_count
            )

        })

    transport = pd.DataFrame(rows)

    return {

        'transport': transport,

        'event_transport': event_transport,

        'transport_tons': transport_tons,

        'annual_trips': annual_trips,

        'separate_trips': separate_trips

    }


# ==========================================
# 9. 原始與修改後方案比較
# ==========================================

def compare_scenarios(
    original,
    modified,
    original_land,
    modified_land
):

    rows = []

    metrics = [

        (
            '年度施灌量（公噸）',
            original['tons'].sum(),
            modified['tons'].sum()
        ),

        (
            '年度沼液體積（m³）',
            original['volume'].sum(),
            modified['volume'].sum()
        ),

        (
            '年度混水後體積（m³）',
            original['mixed_volume'].sum(),
            modified['mixed_volume'].sum()
        ),

        (
            '年度施灌明細次數合計',
            original['annual_events'].sum(),
            modified['annual_events'].sum()
        ),

        (
            '最大單次施灌深度（mm）',
            original['event_depth'].max(),
            modified['event_depth'].max()
        ),

        (
            '最大農地年度施灌深度（mm）',
            original_land['annual_depth'].max(),
            modified_land['annual_depth'].max()
        )

    ]

    for pollutant in [
        'TN', 'TP', 'Cu', 'Zn'
    ]:

        metrics.append((

            f'{pollutant}年度輸入量（kg）',

            safe_sum(
                original[f'{pollutant}_load']
            ),

            safe_sum(
                modified[f'{pollutant}_load']
            )

        ))

    for name, old, new in metrics:

        rows.append({

            '比較項目': name,

            '原始方案': old,

            '修改後方案': new,

            '變化量': new - old,

            '變化率(%)': (
                percentage_change(old, new)
            )

        })

    return pd.DataFrame(rows)


# ==========================================
# 10. 沼液檢測值變化比較
# ==========================================

def compare_chemistry(
    original_values,
    new_values
):

    rows = []

    for key in [
        'pH', 'EC', 'TN',
        'TP', 'Cu', 'Zn'
    ]:

        old = original_values.get(key)

        new = new_values.get(key)

        old = (
            np.nan if old is None else old
        )

        new = (
            np.nan if new is None else new
        )

        rows.append({

            '檢測項目': key,

            '原始檢測值': old,

            '選用檢測值': new,

            '變化量': new - old,

            # pH是對數尺度，不使用百分比變化

            '變化率(%)': (

                np.nan

                if key == 'pH'

                else percentage_change(
                    old,
                    new
                )

            )

        })

    return pd.DataFrame(rows)


# ==========================================
# 11. 歷史水質極端值檢核
# ==========================================

def analyze_outliers(config):

    rows = []

    for key in [
        'pH', 'EC', 'TN',
        'TP', 'Cu', 'Zn'
    ]:

        selected = (
            config['chemistry'].get(key)
        )

        if key not in chem_records.columns:

            values = pd.Series(
                dtype=float
            )

        else:

            values = pd.to_numeric(

                chem_records[key],

                errors='coerce'

            ).dropna()

        n = len(values)

        q1 = np.nan
        q3 = np.nan
        lower = np.nan
        upper = np.nan

        # 8筆為本系統設定的最低探索性樣本數
        # 非正式統計或法規要求

        if selected is None:

            status = '缺少選用檢測值'

        elif n < 8:

            status = (
                '歷史樣本不足，暫不判定極端值'
            )

        else:

            q1 = values.quantile(0.25)

            q3 = values.quantile(0.75)

            iqr = q3 - q1

            lower = q1 - 1.5 * iqr

            upper = q3 + 1.5 * iqr

            if iqr == 0:

                status = (
                    '歷史資料變異不足，須人工確認'
                )

            elif selected < lower or selected > upper:

                status = (
                    '統計極端值，建議複核'
                )

            else:

                status = (
                    '未超出IQR統計界線'
                )

        rows.append({

            '檢測項目': key,

            '選用檢測值': selected,

            '參考樣本數': n,

            'Q1': q1,

            'Q3': q3,

            'IQR下界': lower,

            'IQR上界': upper,

            '判讀結果': status

        })

    return pd.DataFrame(rows)


# ==========================================
# 12. 計算結果自動檢核
# ==========================================

def validate_results(
    modified,
    land_summary,
    config,
    supply_result,
    transport_result
):

    checks = []

    def add_check(
        name,
        passed,
        detail
    ):

        checks.append({

            '檢核項目': name,

            '結果': (

                '通過' if passed

                else '需確認'

            ),

            '說明': detail

        })

    # 農地面積檢核

    expected_area = sum(

        float(x['面積'])

        for x in lands.values()

    )

    add_check(

        '農地面積加總',

        np.isclose(

            land_summary['area'].sum(),

            expected_area

        ),

        '同一農地面積僅計算一次'

    )

    # 年度施灌量

    add_check(

        '年度施灌量一致性',

        np.isclose(

            modified['tons'].sum(),

            land_summary['tons'].sum()

        ),

        '農地作物明細與農地總表比較'

    )

    # 沼液體積

    add_check(

        '沼液重量與體積換算',

        np.allclose(

            modified['volume']
            * config['density'],

            modified['tons']

        ),

        '體積×密度＝重量'

    )

    # 單次施灌量

    add_check(

        '單次施灌量',

        np.allclose(

            modified['event_volume']
            * modified['annual_events'],

            modified['volume']

        ),

        '單次量×年度次數＝年度量'

    )

    # 每期施灌量

    add_check(

        '每期施灌量',

        np.allclose(

            modified['period_volume']
            * modified['period'],

            modified['volume']

        ),

        '每期量×年度期數＝年度量'

    )

    # 基肥追肥次數

    add_check(

        '基肥及追肥次數',

        np.allclose(

            modified['base_events']
            + modified['top_events'],

            modified['events']

        ),

        '基肥次數＋追肥次數＝施灌次數'

    )

    # 基肥追肥分配量

    add_check(

        '基肥及追肥施灌量',

        np.allclose(

            modified['base_volume']
            + modified['top_volume'],

            modified['volume']

        ),

        '基肥量＋追肥量＝年度沼液量'

    )

    # 混水量

    add_check(

        '混水後體積',

        np.allclose(

            modified['volume']
            + modified['water_volume'],

            modified['mixed_volume']

        ),

        '沼液體積＋水量＝混水後體積'

    )

    # 施灌深度

    add_check(

        '單次施灌深度',

        np.allclose(

            modified['event_depth']
            * modified['area_m2']
            / 1000,

            modified['event_mixed_volume']

        ),

        '深度×面積換算回體積'

    )

    # 污染物質量平衡

    for pollutant in [
        'TN', 'TP', 'Cu', 'Zn'
    ]:

        concentration = (

            config['chemistry'].get(
                pollutant
            )

        )

        if concentration is None:

            checks.append({

                '檢核項目': (
                    f'{pollutant}質量負荷'
                ),

                '結果': '資料不足',

                '說明': '缺少沼液檢測濃度'

            })

            continue

        expected_load = (

            concentration
            * modified['volume'].sum()
            / 1000

        )

        actual_load = safe_sum(

            modified[f'{pollutant}_load']

        )

        add_check(

            f'{pollutant}質量負荷',

            np.isclose(
                expected_load,
                actual_load
            ),

            '濃度×年度體積÷1000'

        )

    # 廢水供需

    checks.append({

        '檢核項目': '廢水供需平衡',

        '結果': supply_result['status'],

        '說明': (
            '供應量與施灌需求量比較'
        )

    })

    # 施灌深度

    exceed = int((

        modified['depth_status']
        == '超過設定深度'

    ).sum())

    unknown = int((

        modified['depth_status']
        == '未設定深度上限'

    ).sum())

    add_check(

        '單次施灌深度條件',

        exceed == 0 and unknown == 0,

        f'超過設定深度：{exceed}筆；'
        f'未設定深度：{unknown}筆'

    )

    if transport_result['annual_trips'] is not None:
        # 車輛載運

        add_check(

            '年度理論載運趟數',

            transport_result['annual_trips']
            == math.ceil(

                transport_result['transport_tons']
                / config['truck_capacity']

            ),

            '載運重量÷單車載重後無條件進位'

        )

    return pd.DataFrame(checks)


# ==========================================
# 13. 自動生成工程改善建議
# ==========================================

def generate_recommendations(
    modified,
    config,
    supply_result,
    soil_table,
    soil_summary,
    outlier_table,
    transport_result
):

    advice = []

    # 廢水供需

    if supply_result['status'] == '年度供應不足':

        advice.append(

            f"年度沼液供應缺口為"
            f"{supply_result['shortage']:,.2f} m³。"
            "應依實際可供應量及作物肥分需求，"
            "重新檢討施灌方案。"

        )

    elif supply_result['status'] == '年度供應有剩餘':

        advice.append(

            f"年度可供應沼液剩餘量為"
            f"{supply_result['surplus']:,.2f} m³。"
            "應確認貯存能力及其他合法去化方式，"
            "不得僅因剩餘而增加農地施灌量。"

        )

    elif supply_result['status'] == '年度供需平衡':

        advice.append(

            '年度總量供需平衡，'
            '仍須確認各月份供應及施灌時程。'

        )

    else:

        advice.append(

            '尚缺廢水產生量資料，'
            '建議取得實際操作紀錄。'

        )

    advice.append(
        supply_result['storage_status']
    )

    # 施灌深度

    exceeded = modified[

        modified['depth_status']
        == '超過設定深度'

    ]

    for _, row in exceeded.iterrows():

        advice.append(

            f"農地{row['ID']}－{row['crop']}："
            f"單次施灌深度"
            f"{row['event_depth']:.2f} mm，"
            f"超過設定值"
            f"{row['depth_limit']:.2f} mm。"
            f"若維持年度總量與平均分配假設，"
            f"每期至少需"
            f"{int(row['min_events_per_period'])}次。"
            "實際次數仍須考量土壤入滲及降雨。"

        )

    unknown = modified[

        modified['depth_status']
        == '未設定深度上限'

    ]

    if not unknown.empty:

        advice.append(

            f'共有{len(unknown)}筆施灌明細'
            '尚未設定深度上限，'
            '無法完成深度條件判讀。'

        )

    # 土壤污染

    soil_exceed = soil_table[

        soil_table['判讀結果']
        == '達到或超過輸入門檻'

    ]

    for _, row in soil_exceed.iterrows():

        advice.append(

            f"農地{row['ID']}之"
            f"{row['污染指標']}監測值"
            f"達輸入門檻的"
            f"{row['門檻使用率(%)']:.1f}%。"
            "應確認門檻適用性、監測方法及"
            "是否符合停止施灌條件。"

        )

    soil_near = soil_table[

        soil_table['判讀結果']
        == '接近輸入門檻'

    ]

    if not soil_near.empty:

        advice.append(

            f'共有{len(soil_near)}項土壤監測值'
            '達輸入門檻的80%以上但未達100%，'
            '建議加強追蹤及檢討污染物輸入量。'
            '80%為系統自訂提醒值，非法定標準。'

        )

    if soil_table['門檻比值'].isna().any():

        advice.append(

            '部分土壤監測資料或適用門檻缺漏，'
            '不得將缺值視為未受污染。'

        )

    # 水質極端值

    outliers = outlier_table[

        outlier_table['判讀結果']
        == '統計極端值，建議複核'

    ]

    for _, row in outliers.iterrows():

        advice.append(

            f"{row['檢測項目']}超出歷史資料"
            "IQR統計界線，建議核對檢測日期、"
            "單位、樣品來源及原始檢測報告。"

        )

    if transport_result['annual_trips'] is not None:
        # 車輛載運

        advice.append(

            f"年度理論最低載運需求為"
            f"{transport_result['annual_trips']}趟；"
            f"若各筆施灌明細分次獨立載運，"
            f"估算為"
            f"{transport_result['separate_trips']}趟。"
            "實際作業仍須依合法載重及排程調整。"

        )

    # 一般工程建議

    advice.extend([

        '增加施灌次數可降低平均單次水力負荷，'
        '但年度沼液量固定時，'
        '不會降低年度氮磷及重金屬輸入量。',

        '混水可降低混合液濃度，'
        '但不會減少原沼液所帶入的污染物質量，'
        '且可能增加農地水力負荷。',

        '基肥及追肥目前採平均單次施灌量分配，'
        '尚未納入不同作物生長階段的肥分需求。',

        '應持續追蹤土壤EC、銅、鋅及'
        '地下水氨氮與硝酸鹽氮。',

        '所有修改方案均須確認作物肥分需求、'
        '核准施灌量及適用法規，'
        '不得直接作為施灌核准依據。'

    ])

    return advice


# ==========================================
# 14. 圖表共用函數
# ==========================================

def finish_figure(
    fig,
    ax,
    title,
    ylabel=None
):

    ax.set_title(
        title,
        fontsize=15,
        pad=15
    )

    if ylabel:

        ax.set_ylabel(ylabel)

    ax.grid(
        axis='y',
        alpha=0.2
    )

    ax.set_axisbelow(True)

    ax.spines['top'].set_visible(False)
    ax.spines['right'].set_visible(False)

    fig.tight_layout()

    return fig


def no_data_figure(title, message):

    fig, ax = plt.subplots(
        figsize=(9, 4)
    )

    ax.axis('off')

    ax.set_title(
        title,
        fontsize=15
    )

    ax.text(

        0.5,
        0.5,

        message,

        ha='center',
        va='center',

        fontsize=13,

        transform=ax.transAxes

    )

    fig.tight_layout()

    return fig


# ==========================================
# 15. 生成12項分析圖表
# ==========================================

def create_figures(
    original,
    modified,
    land_summary,
    supply_result,
    soil_table,
    transport_result
):

    figures = []

    labels = (

        modified['ID'].astype(str)

        + '-'

        + modified['crop'].astype(str)

    ).tolist()

    x = np.arange(len(labels))

    width = 0.36

    # --------------------------------------
    # 圖1：年度施灌量比較
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(8, 5)
    )

    values = [

        original['tons'].sum(),

        modified['tons'].sum()

    ]

    bars = ax.bar(

        ['原始方案', '修改後方案'],

        values,

        color=[GRAY, GREEN],

        width=0.55

    )

    ax.bar_label(
        bars,
        fmt='%.2f'
    )

    finish_figure(

        fig, ax,

        '年度施灌量比較',

        '公噸/year'

    )

    figures.append((

        fig,

        '年度施灌量比較',

        '比較原始與修改後年度沼液投入量，'
        '作為後續肥分及污染負荷分析基礎。'

    ))

    # --------------------------------------
    # 圖2：各筆單次施灌深度
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(13, 6)
    )

    ax.bar(

        x - width / 2,

        original['event_depth'],

        width,

        label='原始方案',

        color=GRAY

    )

    ax.bar(

        x + width / 2,

        modified['event_depth'],

        width,

        label='修改後方案',

        color=GREEN

    )

    valid = (
        modified['depth_limit'] > 0
    )

    ax.scatter(

        x[valid],

        modified.loc[
            valid,
            'depth_limit'
        ],

        color=RED,

        marker='_',

        s=180,

        label='設定深度上限'

    )

    ax.set_xticks(x)

    ax.set_xticklabels(

        labels,

        rotation=65,

        ha='right'

    )

    ax.legend()

    finish_figure(

        fig, ax,

        '各筆農地作物單次施灌深度',

        'mm/次'

    )

    figures.append((

        fig,

        '單次施灌深度比較',

        '比較各筆施灌明細之平均單次深度'
        '與使用者設定上限。'

    ))

    # --------------------------------------
    # 圖3：年度施灌次數
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(13, 6)
    )

    ax.bar(

        x - width / 2,

        original['annual_events'],

        width,

        color=GRAY,

        label='原始方案'

    )

    ax.bar(

        x + width / 2,

        modified['annual_events'],

        width,

        color=BLUE,

        label='修改後方案'

    )

    ax.set_xticks(x)

    ax.set_xticklabels(

        labels,

        rotation=65,

        ha='right'

    )

    ax.legend()

    finish_figure(

        fig, ax,

        '年度施灌次數比較',

        '次/year'

    )

    figures.append((

        fig,

        '年度施灌次數比較',

        '比較期數與每期施灌次數修改後，'
        '各農地作物之年度施灌頻率變化。'

    ))

    # --------------------------------------
    # 圖4：氮磷年度輸入量
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(8, 5)
    )

    pollutants = ['TN', 'TP']

    px = np.arange(2)

    ax.bar(

        px - width / 2,

        [

            safe_sum(
                original[f'{p}_load']
            )

            for p in pollutants

        ],

        width,

        color=GRAY,

        label='原始方案'

    )

    ax.bar(

        px + width / 2,

        [

            safe_sum(
                modified[f'{p}_load']
            )

            for p in pollutants

        ],

        width,

        color=GREEN,

        label='修改後方案'

    )

    ax.set_xticks(px)

    ax.set_xticklabels(
        ['總氮 TN', '總磷 TP']
    )

    ax.legend()

    finish_figure(

        fig, ax,

        '年度氮磷輸入量',

        'kg/year'

    )

    figures.append((

        fig,

        '年度氮磷輸入量比較',

        '反映施灌量與選用沼液濃度'
        '改變後的年度肥分輸入質量。'

    ))

    # --------------------------------------
    # 圖5：重金屬年度輸入量
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(8, 5)
    )

    pollutants = ['Cu', 'Zn']

    ax.bar(

        px - width / 2,

        [

            safe_sum(
                original[f'{p}_load']
            )

            for p in pollutants

        ],

        width,

        color=GRAY,

        label='原始方案'

    )

    ax.bar(

        px + width / 2,

        [

            safe_sum(
                modified[f'{p}_load']
            )

            for p in pollutants

        ],

        width,

        color=ORANGE,

        label='修改後方案'

    )

    ax.set_xticks(px)

    ax.set_xticklabels(
        ['銅 Cu', '鋅 Zn']
    )

    ax.legend()

    finish_figure(

        fig, ax,

        '年度重金屬輸入量',

        'kg/year'

    )

    figures.append((

        fig,

        '年度重金屬輸入量比較',

        '表示沼液所帶入的銅與鋅質量，'
        '不等同於土壤實際累積濃度。'

    ))

    # --------------------------------------
    # 圖6：各筆農地單位面積氮負荷
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(11, 5)
    )

    ax.bar(

        land_summary['ID'].astype(str),

        land_summary['TN_area_load'],

        color=GREEN

    )

    ax.set_xlabel('農地編號')

    finish_figure(

        fig, ax,

        '各筆農地年度單位面積氮負荷',

        'kg/ha/year'

    )

    figures.append((

        fig,

        '各筆農地氮負荷',

        '比較不同農地承受的年度氮輸入量，'
        '不直接代表氮肥過量或不足。'

    ))

    # --------------------------------------
    # 圖7：載運需求
    # --------------------------------------

    if transport_result['annual_trips'] is not None:
        fig, ax = plt.subplots(
            figsize=(8, 5)
        )

        bars = ax.bar(

            ['年度理論最低', '各明細分次載運'],

            [

                transport_result['annual_trips'],

                transport_result['separate_trips']

            ],

            color=[BLUE, ORANGE]

        )

        ax.bar_label(bars)

        finish_figure(

            fig, ax,

            '年度載運趟數比較',

            '趟/year'

        )

        figures.append((

            fig,

            '年度載運需求比較',

            '年度理論最低趟數假設充分整合載運，'
            '分次載運則考量各施灌明細分別進位。'

        ))

    # --------------------------------------
    # 圖8：廢水供需平衡
    # --------------------------------------

    if pd.isna(supply_result['supply']):

        fig = no_data_figure(

            '年度沼液供需平衡',

            '尚未提供廢水產生量資料'

        )

    else:

        fig, ax = plt.subplots(
            figsize=(8, 5)
        )

        bars = ax.bar(

            ['可供應沼液量', '計畫施灌需求量'],

            [

                supply_result['supply'],

                supply_result['demand']

            ],

            color=[GREEN, BLUE]

        )

        ax.bar_label(
            bars,
            fmt='%.2f'
        )

        finish_figure(

            fig, ax,

            '年度沼液供需平衡',

            'm³/year'

        )

    figures.append((

        fig,

        '年度沼液供需平衡',

        '比較年度可利用沼液量與施灌需求，'
        '不包含混水需求及期初存量。'

    ))

    # --------------------------------------
    # 圖9：土壤監測門檻使用率
    # --------------------------------------

    valid_soil = soil_table.dropna(

        subset=['門檻使用率(%)']

    )

    if valid_soil.empty:

        fig = no_data_figure(

            '土壤監測門檻使用率',

            '尚無可比較的監測值及門檻'

        )

    else:

        fig, ax = plt.subplots(
            figsize=(12, 6)
        )

        soil_labels = (

            valid_soil['ID'].astype(str)

            + '-'

            + valid_soil['污染指標']

        )

        ratios = valid_soil[
            '門檻使用率(%)'
        ]

        colors = [

            RED if v >= 100

            else ORANGE if v >= 80

            else GREEN

            for v in ratios

        ]

        ax.bar(

            soil_labels,

            ratios,

            color=colors

        )

        ax.axhline(

            100,

            color=RED,

            linestyle='--',

            label='輸入門檻100%'

        )

        ax.axhline(

            80,

            color=ORANGE,

            linestyle=':',

            label='自訂提醒值80%'

        )

        ax.tick_params(
            axis='x',
            rotation=65
        )

        ax.legend()

        finish_figure(

            fig, ax,

            '土壤監測門檻使用率',

            '%'

        )

    figures.append((

        fig,

        '土壤監測門檻使用率',

        '監測值除以使用者輸入門檻。'
        '80%為自訂提醒值，並非法定標準。'
        '須確認門檻來源及檢測方法一致。'

    ))

    # --------------------------------------
    # 圖10：基肥與追肥次數
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(13, 6)
    )

    ax.bar(

        x,

        modified['annual_base_events'],

        color=ORANGE,

        label='基肥'

    )

    ax.bar(

        x,

        modified['annual_top_events'],

        bottom=modified['annual_base_events'],

        color=GREEN,

        label='追肥'

    )

    ax.set_xticks(x)

    ax.set_xticklabels(

        labels,

        rotation=65,

        ha='right'

    )

    ax.legend()

    finish_figure(

        fig, ax,

        '年度基肥與追肥次數',

        '次/year'

    )

    figures.append((

        fig,

        '年度基肥與追肥次數',

        '依使用者設定之基肥及追肥次數'
        '計算年度施灌頻率。'

    ))

    # --------------------------------------
    # 圖11：各筆農地年度水力負荷
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(11, 5)
    )

    ax.bar(

        land_summary['ID'].astype(str),

        land_summary['annual_depth'],

        color=BLUE

    )

    ax.set_xlabel('農地編號')

    finish_figure(

        fig, ax,

        '各筆農地年度累計施灌深度',

        'mm/year'

    )

    figures.append((

        fig,

        '年度水力負荷',

        '將同一農地不同作物的混水後'
        '年度施灌體積加總，再除以農地面積。'
        '不代表單次積水深度。'

    ))

    # --------------------------------------
    # 圖12：沼液及混水用量
    # --------------------------------------

    fig, ax = plt.subplots(
        figsize=(9, 5)
    )

    scenario_names = [

        '原始方案',

        '修改後方案'

    ]

    liquid = [

        original['volume'].sum(),

        modified['volume'].sum()

    ]

    water = [

        original['water_volume'].sum(),

        modified['water_volume'].sum()

    ]

    ax.bar(

        scenario_names,

        liquid,

        color=GREEN,

        label='沼液'

    )

    ax.bar(

        scenario_names,

        water,

        bottom=liquid,

        color=BLUE,

        label='混水用水'

    )

    ax.legend()

    finish_figure(

        fig, ax,

        '年度沼液及混水用量',

        'm³/year'

    )

    figures.append((

        fig,

        '年度沼液與混水用量',

        '混水會增加總施灌體積及水力負荷，'
        '但不會降低原沼液帶入的污染物質量。'

    ))

    return figures


# ==========================================
# 16. 執行所有分析
# ==========================================

def run_analysis(show=True):

    global results

    # 清除舊結果，避免錯誤時沿用舊報告

    for fig, _, _ in results.get(
        'figures',
        []
    ):

        plt.close(fig)

    results = {}

    # 取得第三個儲存格的最新設定

    scenario, config = get_settings()

    # 原始方案

    original_input = prepare_original()

    original = calculate_irrigation(

        original_input,

        config,

        original_chem

    )

    # 修改後方案

    modified = calculate_irrigation(

        scenario,

        config,

        config['chemistry']

    )

    # 農地負荷

    original_land = summarize_land(
        original
    )

    land_summary = summarize_land(
        modified
    )

    # 廢水供需

    supply_result = calculate_supply(

        modified,

        config

    )

    # 土壤污染判讀

    soil_table, soil_summary = analyze_soil(

        land_summary,

        config

    )

    # 載運分析

    transport_result = calculate_transport(

        modified,

        config

    )

    # 方案比較

    comparison = compare_scenarios(

        original,

        modified,

        original_land,

        land_summary

    )

    # 沼液水質變化

    chemistry_comparison = compare_chemistry(

        original_chem,

        config['chemistry']

    )

    # 歷史極端值

    outlier_table = analyze_outliers(
        config
    )

    # 數值檢核

    validation = validate_results(

        modified,

        land_summary,

        config,

        supply_result,

        transport_result

    )

    # 工程改善建議

    recommendations = generate_recommendations(

        modified,

        config,

        supply_result,

        soil_table,

        soil_summary,

        outlier_table,

        transport_result

    )

    # 生成圖表

    figures = create_figures(

        original,

        modified,

        land_summary,

        supply_result,

        soil_table,

        transport_result

    )

    # ======================================
    # 儲存所有結果
    # 供第五個儲存格生成Word與Excel
    # ======================================

    results = {

        'config': config,

        'original': original,

        'modified': modified,

        'original_land': original_land,

        'land_summary': land_summary,

        'comparison': comparison,

        'chemistry_comparison': (
            chemistry_comparison
        ),

        'supply': supply_result,

        'supply_table': (
            supply_result['table']
        ),

        'soil_table': soil_table,

        'soil_summary': soil_summary,

        'outlier_table': outlier_table,

        'validation': validation,

        'transport': (
            transport_result['transport']
        ),

        'event_transport': (
            transport_result['event_transport']
        ),

        'transport_tons': (
            transport_result['transport_tons']
        ),

        'annual_trips': (
            transport_result['annual_trips']
        ),

        'separate_trips': (
            transport_result['separate_trips']
        ),

        'recommendations': recommendations,

        'figures': figures

    }

    if not show:

        return results

    # ======================================
    # 顯示所有分析結果
    # ======================================

    print('=' * 65)

    print('施灌決策與環境工程分析 V2')

    print('畜牧場：', farm)

    print('=' * 65)

    print('\n【一、整體施灌方案比較】')

    display(comparison.round(4))

    print('\n【二、廢水供需平衡】')

    display(
        supply_result['table']
    )

    print('\n【三、沼液水質變化】')

    display(
        chemistry_comparison.round(4)
    )

    print('\n【四、施灌過程計算】')

    display(

        modified[[

            'ID',
            'crop',
            'area',
            'tons',
            'period',
            'events',
            'annual_events',
            'volume',
            'period_volume',
            'event_volume',
            'event_mixed_volume'

        ]].rename(columns={

            'ID': '農地編號',

            'crop': '作物',

            'area': '面積(ha)',

            'tons': '年度施灌量(t)',

            'period': '期數',

            'events': '每期次數',

            'annual_events': '年度次數',

            'volume': '年度沼液量(m³)',

            'period_volume': '每期沼液量(m³)',

            'event_volume': '單次沼液量(m³)',

            'event_mixed_volume': '單次混水後量(m³)'

        }).round(4)

    )

    print('\n【五、基肥及追肥計算】')

    display(

        modified[[

            'ID',
            'crop',
            'annual_base_events',
            'annual_top_events',
            'base_volume',
            'top_volume'

        ]].rename(columns={

            'ID': '農地編號',

            'crop': '作物',

            'annual_base_events': '年度基肥次數',

            'annual_top_events': '年度追肥次數',

            'base_volume': '年度基肥沼液量(m³)',

            'top_volume': '年度追肥沼液量(m³)'

        }).round(4)

    )

    print('\n【六、施灌深度與最低次數】')

    display(

        modified[[

            'ID',
            'crop',
            'soil',
            'event_depth',
            'depth_limit',
            'min_events',
            'min_events_per_period',
            'depth_status'

        ]].rename(columns={

            'ID': '農地編號',

            'crop': '作物',

            'soil': '土壤質地',

            'event_depth': '單次施灌深度(mm)',

            'depth_limit': '設定上限(mm)',

            'min_events': '最低年度次數',

            'min_events_per_period': '最低每期次數',

            'depth_status': '判讀結果'

        }).round(4)

    )

    print('\n【七、各筆農地污染物負荷】')

    display(

        land_summary.round(6)

    )

    print('\n【八、土壤污染監測判讀】')

    display(

        soil_table.round(4)

    )

    print('\n【九、農地綜合判讀】')

    display(

        soil_summary.round(4)

    )

    print('\n【十、車輛載運需求】')

    display(

        transport_result[
            'transport'
        ].round(2)

    )

    print('\n【十一、各筆施灌載運需求】')

    display(

        transport_result[
            'event_transport'
        ].round(2)

    )

    print('\n【十二、歷史水質極端值檢核】')

    display(

        outlier_table.round(4)

    )

    print('\n【十三、計算結果自動檢核】')

    display(validation)

    print('\n【十四、工程改善建議】')

    for i, advice in enumerate(

        recommendations,

        1

    ):

        print(f'{i}. {advice}')

    print('\n【十五、分析圖表】')

    for i, (
        fig,
        title,
        explanation
    ) in enumerate(figures, 1):

        print(f'\n圖{i}：{title}')

        display(fig)

        print('圖表說明：', explanation)

        # 避免Colab重複顯示圖表
        plt.close(fig)

    print('\n' + '=' * 65)

    print('施灌決策分析完成')

    print('已生成分析圖表：', len(figures), '張')

    print('所有結果已儲存至results')

    print('可接續生成Word及Excel報告')

    print('=' * 65)

    return results


# ==========================================
# 17. 建立分析執行按鈕
# ==========================================


# ==========================================
# 第五部分：生成施灌決策分析報告書
# ==========================================

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import datetime
from zoneinfo import ZoneInfo
from io import BytesIO


# ==========================================
# 1. 報告書基本格式
# ==========================================

def setup_document():

    report = Document()

    section = report.sections[0]

    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)

    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    # 內文字型
    for style_name in [
        'Normal', 'Title',
        'Heading 1', 'Heading 2',
        'Heading 3', 'Caption'
    ]:

        s = report.styles[style_name]

        s.font.name = 'Microsoft JhengHei'

        s.element.get_or_add_rPr().rFonts.set(
            qn('w:eastAsia'),
            'Microsoft JhengHei'
        )

    normal = report.styles['Normal']

    normal.font.size = Pt(11)

    normal.paragraph_format.line_spacing = 1.4

    normal.paragraph_format.space_after = Pt(6)

    report.styles['Heading 1'].font.color.rgb = (
        RGBColor.from_string('286B57')
    )

    report.styles['Heading 2'].font.color.rgb = (
        RGBColor.from_string('345E73')
    )

    # 頁首
    header = section.header.paragraphs[0]

    header.text = (
        f'{farm}｜施灌決策輔助系統'
    )

    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    for run in header.runs:
        run.font.size = Pt(9)

    # 頁尾及頁碼
    footer = section.footer.paragraphs[0]

    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER

    footer.add_run('施灌決策分析報告書｜第 ')

    field = OxmlElement('w:fldSimple')

    field.set(qn('w:instr'), 'PAGE')

    footer._p.append(field)

    footer.add_run(' 頁')

    return report


# ==========================================
# 2. 數值格式整理
# ==========================================

def format_value(value):

    if pd.isna(value):
        return ''

    if isinstance(
        value,
        (float, np.floating)
    ):

        return f'{value:,.6f}'.rstrip('0').rstrip('.')

    return str(value)


# ==========================================
# 3. Word 表格生成函數
# ==========================================

def add_dataframe(report, df):

    df=df.copy().replace(r'資料不足.*|未設定深度上限|缺少選用檢測值',np.nan,regex=True).dropna(axis=1,how='all')
    if df.empty: return
    table = report.add_table(
        rows=1,
        cols=len(df.columns)
    )

    table.style = 'Table Grid'

    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 表頭
    for i, column in enumerate(df.columns):

        cell = table.rows[0].cells[i]

        cell.text = str(column)

        shading = OxmlElement('w:shd')

        shading.set(
            qn('w:fill'),
            '286B57'
        )

        cell._tc.get_or_add_tcPr().append(
            shading
        )

        for p in cell.paragraphs:

            for run in p.runs:

                run.font.bold = True

                run.font.color.rgb = (
                    RGBColor(255, 255, 255)
                )

                run.font.size = Pt(9)

    # 跨頁重複表頭
    header_property = OxmlElement(
        'w:tblHeader'
    )

    table.rows[0]._tr.get_or_add_trPr().append(
        header_property
    )

    # 表格內容
    for index, (_, row) in enumerate(
        df.iterrows()
    ):

        cells = table.add_row().cells

        for i, value in enumerate(row):

            cells[i].text = format_value(value)

            if index % 2 == 0:

                shading = OxmlElement('w:shd')

                shading.set(
                    qn('w:fill'),
                    'F1F6F3'
                )

                cells[i]._tc.get_or_add_tcPr().append(
                    shading
                )

            for p in cells[i].paragraphs:

                for run in p.runs:

                    run.font.size = Pt(9)

    report.add_paragraph()

    return table


# ==========================================
# 4. 圖表及說明插入函數
# ==========================================

def add_figure(report, fig, title,
               explanation, number):

    image_stream = BytesIO()

    fig.savefig(
        image_stream,
        format='png',
        dpi=250,
        bbox_inches='tight',
        facecolor='white'
    )

    image_stream.seek(0)

    report.add_picture(
        image_stream,
        width=Inches(6.4)
    )

    report.paragraphs[-1].alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
    )

    caption = report.add_paragraph(
        f'圖 {number}　{title}'
    )

    caption.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
    )

    caption.runs[0].bold = True

    report.add_paragraph(
        '圖表說明：' + explanation
    )


# ==========================================
# 5. 生成完整報告書
# ==========================================

def generate_report(result):

    # 重新計算，確保報告使用最新資料
    results = result

    if not results:

        raise ValueError(
            '尚未取得施灌分析結果'
        )

    config = results['config']
    original = results['original']
    modified = results['modified']
    comparison = results['comparison']
    land_summary = results['land_summary']
    transport = results['transport']
    recommendations = results['recommendations']
    figures = results['figures']

    report = setup_document()

    now = datetime.now(
        ZoneInfo('Asia/Taipei')
    )

    original_tons = original['tons'].sum()

    modified_tons = modified['tons'].sum()

    total_area = sum(
        x['面積'] for x in lands.values()
    )

    change_rate = (
        (modified_tons - original_tons)
        / original_tons * 100
        if original_tons != 0
        else np.nan
    )


    # ======================================
    # 封面
    # ======================================

    report.add_paragraph('\n\n')

    title = report.add_paragraph()

    title.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
    )

    run = title.add_run(
        '施灌決策分析報告書'
    )

    run.bold = True
    run.font.size = Pt(30)

    run.font.color.rgb = (
        RGBColor.from_string('286B57')
    )

    subtitle = report.add_paragraph(
        '沼液沼渣農地施灌方案模擬與決策輔助'
    )

    subtitle.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
    )

    report.add_paragraph('\n\n')

    cover_info = [

        f'畜牧場名稱：{farm}',

        f'所在縣市：{config["county"]}',

        f'畜牧種類：{config["animal"]}',

        f'處理方式：{config["treatment"]}',

        f'報告生成日期：{now:%Y年%m月%d日}',

        '系統名稱：施灌決策輔助系統'

    ]

    for item in cover_info:

        p = report.add_paragraph(item)

        p.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER
        )

    report.add_paragraph('\n')

    p = report.add_paragraph(
        '本文件為施灌情境分析及決策輔助資料，'
        '不取代正式核准之肥分使用計畫書。'
    )

    p.alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
    )

    report.add_page_break()


    # ======================================
    # 目錄
    # ======================================

    report.add_heading('報告書目錄', level=1)

    chapters = [

        '一、執行摘要',

        '二、畜牧場與農地基本資料',

        '三、沼液水質及歷史數值級距',

        '四、施灌方案參數設定',

        '五、施灌過程及水力負荷分析',

        '六、土壤施灌深度及次數判讀',

        '七、氮磷肥分及重金屬負荷分析',

        '八、車輛載運與作業規劃',

        '九、原始方案與修改後方案比較',

        '十、分析圖表及說明',

        '十一、環境工程判讀及改善建議',

        '十二、分析假設與限制'

    ]

    if results['annual_trips'] is None: chapters.remove('八、車輛載運與作業規劃')
    if results['depth_table'].empty: chapters.remove('六、土壤施灌深度及次數判讀')
    for chapter in chapters:

        report.add_paragraph(chapter)

    report.add_page_break()


    # ======================================
    # 第一章：執行摘要
    # ======================================

    report.add_heading(
        '一、執行摘要',
        level=1
    )

    report.add_paragraph(

        f'本報告以{farm}原始肥分計畫書為基礎，'
        '透過施灌量、施灌期數、施灌頻率、'
        '土壤質地、混水比例及車輛載運條件等'
        '參數進行情境模擬與比較，'
        '提供農地施灌及作業規劃之決策參考。'

    )

    summary = pd.DataFrame({

        '項目': [

            '農地筆數',
            '農地與作物施灌明細',
            '總施灌面積（ha）',
            '原始年度施灌量（公噸）',
            '修改後年度施灌量（公噸）',
            '施灌量變化率（%）',
            '年度理論最低載運趟數',
            '超過設定深度明細筆數',
            '未設定深度明細筆數'

        ],

        '分析結果': [

            len(lands),

            len(modified),

            total_area,

            original_tons,

            modified_tons,

            change_rate,

            results['annual_trips'],

            int((
                modified['depth_status']
                == '超過設定深度'
            ).sum()),

            int((
                modified['depth_status']
                == '未設定深度上限'
            ).sum())

        ]

    })

    if results['annual_trips'] is None: summary=summary[summary['項目']!='年度理論最低載運趟數']
    summary=summary[summary['項目']!='未設定深度明細筆數']
    if results['depth_table'].empty: summary=summary[summary['項目']!='超過設定深度明細筆數']
    add_dataframe(report, summary)


    # ======================================
    # 第二章：基本資料
    # ======================================

    report.add_heading(
        '二、畜牧場與農地基本資料',
        level=1
    )

    basic = pd.DataFrame({

        '項目': [

            '畜牧場名稱',
            '所在縣市',
            '畜牧種類',
            '沼液處理方式',
            '農地筆數',
            '總施灌面積（ha）',
            '資料來源'

        ],

        '內容': [

            farm,
            config['county'],
            config['animal'],
            config['treatment'],
            len(lands),
            total_area,
            source

        ]

    })

    add_dataframe(report, basic)

    report.add_heading(
        '2.1 各筆農地基本資料',
        level=2
    )

    land_table = pd.DataFrame.from_dict(
        lands,
        orient='index'
    ).reset_index()

    land_table = land_table.rename(
        columns={
            'index': '農地編號',
            '面積': '面積（ha）'
        }
    )

    add_dataframe(report, land_table)

    report.add_heading(
        '2.2 原始作物施灌總表',
        level=2
    )

    crop_table = pd.DataFrame(

        crops,

        columns=[
            '作物種類',
            '面積（ha）',
            '年度施灌量（公噸）'
        ]

    )

    add_dataframe(report, crop_table)


    # ======================================
    # 第三章：沼液水質
    # ======================================

    report.add_heading(
        '三、沼液水質及歷史數值級距',
        level=1
    )

    chemistry = pd.DataFrame({

        '檢測項目': [
            'pH', 'EC', 'TN',
            'TP', 'Cu', 'Zn'
        ],

        '檢測數值': [

            chem.get('pH'),
            chem.get('EC'),
            chem.get('TN'),
            chem.get('TP'),
            chem.get('Cu'),
            chem.get('Zn')

        ],

        '單位': [

            '無因次',
            'μS/cm',
            'mg/L',
            'mg/L',
            'mg/L',
            'mg/L'

        ]

    })

    add_dataframe(report, chemistry)

    report.add_paragraph(

        '總氮與總磷作為肥分輸入量計算依據；'
        '銅與鋅作為重金屬輸入負荷計算依據。'
        'pH及EC則提供沼液酸鹼性與導電度資訊。'

    )

    report.add_paragraph(

        '本次模擬沿用原計畫書檢測數值，'
        '畜種、縣市及處理方式的修改'
        '不會自動改變沼液水質。'

    )

    if config['show_ranges'] and ranges:

        report.add_heading(
            '3.1 原計畫書表二歷史數值級距',
            level=2
        )

        if ranges:

            # 保留原始表格內容
            width = max(
                len(row) for row in ranges
            )

            table = report.add_table(
                rows=0,
                cols=width
            )

            table.style = 'Table Grid'

            for row in ranges:

                cells = table.add_row().cells

                for j, value in enumerate(row):

                    cells[j].text = str(value)

                    for p in cells[j].paragraphs:

                        for run in p.runs:

                            run.font.size = Pt(8)

            report.add_paragraph(

                '資料來源：原始肥分計畫書表二。'
                '歷史數值級距僅作為分布比較參考，'
                '不代表法定標準或環境安全門檻。'

            )

        else:

            report.add_paragraph(
                '原始計畫書未成功擷取歷史級距表。'
            )

    else:

        report.add_paragraph(
            '依使用者設定，本報告不呈現表二。'
        )


    # ======================================
    # 第四章：參數設定
    # ======================================

    report.add_heading(
        '四、施灌方案參數設定',
        level=1
    )

    parameters = pd.DataFrame({

        '設定項目': [

            '沼液密度（公噸/m³）',
            '單車載重（公噸）',
            '車輛數量',
            '年度作業天數',
            '載運內容',
            '載運呈現期間'

        ],

        '設定值': [

            config['density'],
            config['truck_capacity'],
            config['truck_count'],
            config['work_days'],
            config['transport_mode'],
            config['transport_period']

        ]

    })

    if results['annual_trips'] is None: parameters=parameters.iloc[:1]
    add_dataframe(report, parameters)

    parameter_columns = {

        'ID': '農地',
        'crop': '作物',
        'soil': '土壤質地',
        'tons': '年施灌量(t)',
        'period': '期數',
        'events': '每期次數',
        'mix': '混水比例1:X',
        'depth_limit': '深度上限(mm)'

    }

    add_dataframe(

        report,

        modified[list(parameter_columns)]
        .rename(columns=parameter_columns)

    )


    # ======================================
    # 第五章：水力負荷
    # ======================================

    report.add_heading(
        '五、施灌過程及水力負荷分析',
        level=1
    )

    report.add_heading(
        '5.1 計算方法',
        level=2
    )

    formulas = [

        '年度沼液體積（m³）＝'
        '年度沼液重量（公噸）÷ 沼液密度',

        '年度施灌次數＝年度期數 × 每期施灌次數',

        '每期施灌量＝年度沼液體積 ÷ 年度期數',

        '單次沼液量＝年度沼液體積 ÷ 年度施灌次數',

        '混水後體積＝沼液體積 ×（1＋混水比例）',

        '施灌深度（mm）＝'
        '施灌體積（m³）÷ 農地面積（m²）× 1000'

    ]

    for formula in formulas:

        report.add_paragraph(formula)

    report.add_heading(
        '5.2 各筆施灌量計算結果',
        level=2
    )

    hydraulic_columns = {

        'ID': '農地',
        'crop': '作物',
        'annual_events': '年次數',
        'volume': '年沼液量(m³)',
        'period_volume': '每期量(m³)',
        'event_volume': '單次量(m³)'

    }

    add_dataframe(

        report,

        modified[list(hydraulic_columns)]
        .rename(columns=hydraulic_columns)

    )

    report.add_heading(
        '5.3 混水及施灌深度',
        level=2
    )

    mixed_columns = {

        'ID': '農地',
        'crop': '作物',
        'water_volume': '年混水量(m³)',
        'mixed_volume': '年總體積(m³)',
        'event_mixed_volume': '單次混水後(m³)',
        'event_depth': '單次深度(mm)'

    }

    add_dataframe(

        report,

        modified[list(mixed_columns)]
        .rename(columns=mixed_columns)

    )

    report.add_paragraph(

        '在年度沼液投入量固定的條件下，'
        '增加施灌頻率可降低平均單次施灌量。'
        '增加混水比例則會增加施灌液總體積'
        '及農地水力負荷。'

    )


    # ======================================
    # 第六章：施灌深度判讀
    # ======================================

    if not results['depth_table'].empty:
        report.add_heading(
            '六、土壤施灌深度及次數判讀',
            level=1
        )

        report.add_paragraph(

            '最低年度施灌次數以年度混水後施灌深度'
            '除以設定的單次施灌深度上限，'
            '並無條件進位至整數。'

        )

        report.add_paragraph(

            '最低每期施灌次數則以最低年度施灌次數'
            '除以年度期數後無條件進位。'

        )

        depth_columns = {

            'ID': '農地',
            'crop': '作物',
            'event_depth': '單次深度(mm)',
            'depth_limit': '上限(mm)',
            'min_events': '最低年次數',
            'min_events_per_period': '最低每期次數',
            'depth_status': '判讀結果'

        }

        depth_table = results['depth_table'][
            list(depth_columns)
        ].copy()

        depth_table['depth_limit'] = (
            depth_table['depth_limit']
            .replace(0, np.nan)
        )

        add_dataframe(

            report,

            depth_table.rename(
                columns=depth_columns
            )

        )

        status_table = (

            results['depth_table']['depth_status']
            .value_counts()
            .rename_axis('判讀結果')
            .reset_index(name='明細筆數')

        )

        add_dataframe(report, status_table)

        report.add_paragraph(

            '本項判讀僅比較計算深度與設定深度，'
            '並未直接模擬土壤入滲速率、'
            '含水率、地表逕流及地下水污染傳輸。'

        )


    # ======================================
    # 第七章：肥分及重金屬
    # ======================================

    report.add_heading(
        '七、氮磷肥分及重金屬負荷分析',
        level=1
    )

    report.add_paragraph(

        '年度污染物輸入量（kg/year）＝'
        '檢測濃度（mg/L）×'
        '年度沼液體積（m³）÷1000。'

    )

    report.add_paragraph(

        '單位面積負荷（kg/ha/year）＝'
        '年度污染物輸入量÷農地面積（ha）。'

    )

    report.add_heading(
        '7.1 全場年度污染物輸入量',
        level=2
    )

    load_table = pd.DataFrame({

        '污染指標': [
            '總氮（TN）',
            '總磷（TP）',
            '銅（Cu）',
            '鋅（Zn）'
        ],

        '年度輸入量（kg/year）': [

            modified['TN_load'].sum(min_count=1),
            modified['TP_load'].sum(min_count=1),
            modified['Cu_load'].sum(min_count=1),
            modified['Zn_load'].sum(min_count=1)

        ]

    })

    add_dataframe(report, load_table)

    report.add_heading(
        '7.2 各筆農地年度輸入負荷',
        level=2
    )

    load_columns = {

        'ID': '農地',
        'area': '面積(ha)',
        'TN_load': '總氮(kg)',
        'TP_load': '總磷(kg)',
        'Cu_load': '銅(kg)',
        'Zn_load': '鋅(kg)'

    }

    add_dataframe(

        report,

        land_summary[list(load_columns)]
        .rename(columns=load_columns)

    )

    report.add_heading(
        '7.3 各筆農地單位面積負荷',
        level=2
    )

    area_columns = {

        'ID': '農地',
        'TN_area_load': '總氮(kg/ha)',
        'TP_area_load': '總磷(kg/ha)',
        'Cu_area_load': '銅(kg/ha)',
        'Zn_area_load': '鋅(kg/ha)'

    }

    add_dataframe(

        report,

        land_summary[list(area_columns)]
        .rename(columns=area_columns)

    )

    report.add_heading(
        '7.4 各作物單次輸入負荷',
        level=2
    )

    event_columns = {

        'ID': '農地',
        'crop': '作物',
        'TN_event_load': '總氮(kg/次)',
        'TP_event_load': '總磷(kg/次)',
        'Cu_event_load': '銅(kg/次)',
        'Zn_event_load': '鋅(kg/次)'

    }

    add_dataframe(

        report,

        modified[list(event_columns)]
        .rename(columns=event_columns)

    )

    report.add_paragraph(

        '上述數值代表沼液所帶入的物質質量，'
        '不等同於作物實際吸收量、'
        '土壤殘留量或地下水污染濃度。'

    )


    # ======================================
    # 第八章：載運規劃
    # ======================================

    if results['annual_trips'] is not None:
        report.add_heading(
            '八、車輛載運與作業規劃',
            level=1
        )

        transport_info = pd.DataFrame({

            '項目': [

                '年度載運重量（公噸）',
                '單車載重（公噸）',
                '車輛數量',
                '年度作業天數',
                '年度理論最低趟數',
                '載運內容'

            ],

            '設定及結果': [

                results['transport_tons'],
                config['truck_capacity'],
                config['truck_count'],
                config['work_days'],
                results['annual_trips'],
                config['transport_mode']

            ]

        })

        add_dataframe(report, transport_info)

        report.add_paragraph(

            '年度理論最低載運趟數＝'
            '年度載運重量÷單車載重，'
            '並無條件進位至整數。'

        )

        period_map = {

            '每日': '每作業日',
            '每週': '每曆週',
            '每月': '每曆月',
            '每年': '每年'

        }

        selected_period = period_map[
            config['transport_period']
        ]

        report.add_heading(
            '8.1 使用者指定載運期間',
            level=2
        )

        add_dataframe(

            report,

            transport[
                transport['載運期間']
                == selected_period
            ].round(2)

        )

        report.add_heading(
            '8.2 完整載運需求比較',
            level=2
        )

        add_dataframe(
            report,
            transport.round(2)
        )

        report.add_paragraph(

            '上述每日、每週及每月趟數為平均需求，'
            '不代表實際整數排班。'
            '實際載運作業仍須考量車輛合法載重、'
            '運輸距離、作業時間及農地施灌日期。'

        )


    # ======================================
    # 第九章：方案比較
    # ======================================

    report.add_heading(
        '九、原始方案與修改後方案比較',
        level=1
    )

    add_dataframe(
        report,
        comparison.round(4)
    )

    if pd.notna(change_rate):

        report.add_paragraph(

            f'修改後年度施灌量為'
            f'{modified_tons:,.2f}公噸，'
            f'相較原始方案變化'
            f'{change_rate:+.2f}%。'

        )

    report.add_paragraph(

        '在沼液濃度及密度相同的假設下，'
        '年度氮磷及重金屬負荷會隨沼液'
        '投入體積呈線性變化。'

    )


    # ======================================
    # 第十章：所有圖表及說明
    # ======================================

    report.add_page_break()

    report.add_heading(
        '十、分析圖表及說明',
        level=1
    )

    for i, (
        fig, title, explanation
    ) in enumerate(figures, 1):

        if i > 1:
            report.add_page_break()

        report.add_heading(
            f'10.{i} {title}',
            level=2
        )

        add_figure(

            report,

            fig,

            title,

            explanation,

            i

        )

        # 依實際結果增加文字判讀
        if i == 1:

            report.add_paragraph(

                f'本次方案年度施灌量由'
                f'{original_tons:,.2f}公噸'
                f'調整為{modified_tons:,.2f}公噸。'

            )

        elif i == 2:

            exceed_count = int((

                modified['depth_status']
                == '超過設定深度'

            ).sum())

            report.add_paragraph(

                f'本次共有{exceed_count}筆'
                '農地與作物明細超過設定深度。'
                '未設定上限的明細不納入符合性判定。'

            )

        elif i == 3:

            report.add_paragraph(

                '年度施灌次數為各作物施灌明細'
                '的期數與每期次數乘積，'
                '不代表全場不重複的作業日期數。'

            )

        elif i == 4:

            report.add_paragraph(

                '修改後總氮輸入量：'
                + format_value(
                    modified['TN_load']
                    .sum(min_count=1)
                )
                + ' kg/year；總磷輸入量：'
                + format_value(
                    modified['TP_load']
                    .sum(min_count=1)
                )
                + ' kg/year。'

            )

        elif i == 5:

            report.add_paragraph(

                '修改後銅輸入量：'
                + format_value(
                    modified['Cu_load']
                    .sum(min_count=1)
                )
                + ' kg/year；鋅輸入量：'
                + format_value(
                    modified['Zn_load']
                    .sum(min_count=1)
                )
                + ' kg/year。'

            )

        elif i == 6:

            valid = land_summary.dropna(
                subset=['TN_area_load']
            )

            if not valid.empty:

                highest = valid.loc[
                    valid['TN_area_load'].idxmax()
                ]

                report.add_paragraph(

                    f"本次單位面積氮負荷最高者"
                    f"為農地{highest['ID']}，"
                    f"其年度氮負荷為"
                    f"{highest['TN_area_load']:.2f}"
                    " kg/ha/year。"
                    "此結果僅代表相對負荷較高，"
                    "不代表已超過作物需求或法規標準。"

                )

        elif title == '年度載運需求比較' and results['annual_trips'] is not None:

            report.add_paragraph(

                f"依目前設定，年度理論最低"
                f"載運需求為"
                f"{results['annual_trips']}趟。"

            )


    # ======================================
    # 第十一章：改善建議
    # ======================================

    report.add_page_break()

    report.add_heading(
        '十一、環境工程判讀及改善建議',
        level=1
    )

    for i, advice in enumerate(
        recommendations, 1
    ):

        report.add_paragraph(
            f'{i}. {advice}'
        )

    report.add_heading(
        '11.1 後續環境監測建議',
        level=2
    )

    monitoring = pd.DataFrame({

        '監測對象': [

            '沼液',
            '農地土壤',
            '農地土壤',
            '地下水',
            '地下水',
            '施灌作業'

        ],

        '監測項目': [

            'pH、EC、TN、TP、Cu、Zn',

            'pH、EC及含水率',

            '銅、鋅及養分濃度',

            '氨氮及硝酸鹽氮',

            'EC及水位',

            '施灌量、日期及降雨紀錄'

        ],

        '監測目的': [

            '確認沼液水質及肥分變化',

            '評估鹽分及水力負荷',

            '追蹤長期累積情形',

            '追蹤地下水氮污染變化',

            '輔助判讀污染傳輸',

            '確認實際作業與計畫一致性'

        ]

    })

    add_dataframe(report, monitoring)

    report.add_paragraph(

        '實際監測項目、頻率及停止施灌條件，'
        '應依適用法規與核准計畫辦理。'

    )


    # ======================================
    # 第十二章：假設與限制
    # ======================================

    report.add_heading(
        '十二、分析假設與限制',
        level=1
    )

    limitations = [

        '本系統使用原始肥分計畫書所提供之資料，'
        '未重新進行實驗室水質檢測。',

        '沼液密度由使用者設定，'
        '原始與修改後方案採相同密度比較。',

        '原始方案混水比例暫採1：1。',

        '原始施灌次數暫解讀為每期施灌次數，'
        '須核對原計畫書欄位定義。',

        '各期及各次施灌量暫採平均分配，'
        '未納入作物不同生長階段之肥分需求。',

        '同一農地不同作物的年度負荷進行加總，'
        '但尚未模擬同日施灌的疊加水力負荷。',

        '尚未納入土壤入滲速率、初始含水率、'
        '降雨、蒸發散及地下水深度。',

        '尚未建立不同畜種、處理方式'
        '及各縣市沼液水質資料庫。',

        '歷史數值級距不代表法定標準，'
        '符合設定深度亦不代表環境安全。',

        '污染物輸入量不等同於土壤累積濃度，'
        '尚未納入作物吸收、淋洗及逕流等機制。',

        '載運趟數為理論最低需求，'
        '未納入實際路線、車程及排班限制。',

        '本報告僅供情境模擬與決策輔助，'
        '不得直接取代正式肥分使用計畫書'
        '或作為施灌核准依據。'

    ]

    if results['annual_trips'] is None: limitations=[x for x in limitations if not x.startswith('載運趟數')]
    for i, limitation in enumerate(
        limitations, 1
    ):

        report.add_paragraph(
            f'{i}. {limitation}'
        )

    report.add_paragraph(
        '—— 報告書結束 ——'
    )


    # ======================================
    # 6. 儲存 Word 檔案
    # ======================================

    safe_farm = re.sub(
        r'[\\/:*?"<>|]',
        '_',
        farm
    )

    output_name = (
        f'{safe_farm}_施灌決策分析報告書.docx'
    )

    output_name = os.path.join(report_dir, output_name)
    report.save(output_name)

    return output_name


# ==========================================
# 7. 建立生成及下載按鈕
# ==========================================



def write_dynamic_excel(path, result):
    from xlsxwriter.utility import xl_col_to_name
    names={'original': '原始施灌方案', 'modified': '調整後施灌方案', 'comparison': '施灌方案比較', 'land_summary': '農地施灌彙整', 'transport': '載運需求分析', 'validation': '資料檢核', 'supply_table': '廢水供需平衡', 'soil_table': '土壤監測分析', 'outlier_table': '異常值分析'}
    cfg=result['config']
    with pd.ExcelWriter(path,engine='xlsxwriter') as writer:
        book=writer.book
        book.set_calc_mode('auto')
        inputs=book.add_format({'bg_color':'#FFF2CC'})
        calc=book.add_format({'bg_color':'#E2EFDA','num_format':'0.000000'})
        params={'density':cfg['density'], **{'old_'+k:original_chem.get(k) for k in ['TN','TP','Cu','Zn']}, **{'new_'+k:cfg['chemistry'].get(k) for k in ['pH','EC','TN','TP','Cu','Zn']}, **{k:cfg.get(k) for k in ['annual_wastewater','daily_wastewater','operation_days','available_ratio','initial_storage','storage_capacity','truck_capacity','truck_count','work_days','transport_mode']}}
        if result['annual_trips'] is None:
            for key in ('truck_capacity','truck_count','work_days','transport_mode'): params.pop(key,None)
        pd.DataFrame(list(params.items()),columns=['參數','原始值']).to_excel(writer,sheet_name='原始參數',index=False)
        ps=writer.sheets['原始參數']; ps.set_column('A:A',28); ps.set_column('B:B',25,inputs)
        refs={k:"'原始參數'!$B$"+str(i+2) for i,k in enumerate(params)}
        frames={k:result[k].reset_index(drop=True) for k in ['original','modified','comparison','land_summary','supply_table','soil_table','transport','outlier_table','validation']}
        frames['原始農地彙整']=summarize_land(frames['original'])
        if not frames['outlier_table'].empty: frames['歷史檢測']=chem_records.reset_index(drop=True)
        frames['分次載運']=result['event_transport'].reset_index(drop=True)
        if result['annual_trips'] is None:
            frames.pop('transport'); frames.pop('分次載運')
        for k,df in frames.items():
            if k in ['supply_table','soil_table','outlier_table'] and df.empty: continue
            df.replace(r'資料不足.*|未設定深度上限|缺少選用檢測值|尚未提供貯存容量',np.nan,regex=True).to_excel(writer,sheet_name=names.get(k,k),index=False); sh=writer.sheets[names.get(k,k)]; sh.freeze_panes(1,0); sh.set_column(0,len(df.columns)-1,20)
        def cell(k,c,i): return xl_col_to_name(frames[k].columns.get_loc(c))+str(i+2)
        def rng(k,c): return "'"+names.get(k,k)+"'!"+cell(k,c,0)+':'+cell(k,c,len(frames[k])-1)
        def put(k,c,i,f):
            v=frames[k].iloc[i][c]; cached='' if pd.isna(v) or (isinstance(v,str) and v=='未設定深度上限') else (v.item() if hasattr(v,'item') else v)
            writer.sheets[names.get(k,k)].write_formula(i+1,frames[k].columns.get_loc(c),'='+f,calc,cached)
        def div(a,b): return f'IF(AND(ISNUMBER({a}),ISNUMBER({b}),{b}>0),{a}/{b},"")'
        def total(k,c):
            r=rng(k,c); return f'IF(COUNT({r})=ROWS({r}),SUM({r}),"")'
        for k,prefix in [('original','old_'),('modified','new_')]:
            for i in range(len(frames[k])):
                a=lambda c:cell(k,c,i)
                fs={'area_m2':a('area')+'*10000','annual_events':a('period')+'*'+a('events'),'volume':div(a('tons'),refs['density']),'period_volume':div(a('volume'),a('period')),'event_volume':div(a('volume'),a('annual_events')),'water_volume':a('volume')+'*'+a('mix'),'mixed_volume':a('volume')+'+'+a('water_volume'),'event_mixed_volume':div(a('mixed_volume'),a('annual_events')),'annual_depth':f'IF({a("area_m2")}>0,{a("mixed_volume")}/{a("area_m2")}*1000,"")','event_depth':f'IF({a("area_m2")}>0,{a("event_mixed_volume")}/{a("area_m2")}*1000,"")','annual_base_events':f'IF(ISNUMBER({a("base_events")}),{a("base_events")}*{a("period")},"")','annual_top_events':f'IF(ISNUMBER({a("top_events")}),{a("top_events")}*{a("period")},"")','base_volume':f'IF(ISNUMBER({a("annual_base_events")}),{a("annual_base_events")}*{a("event_volume")},"")','top_volume':f'IF(ISNUMBER({a("annual_top_events")}),{a("annual_top_events")}*{a("event_volume")},"")','min_events':f'IF({a("depth_limit")}>0,ROUNDUP({a("annual_depth")}/{a("depth_limit")},0),"")','min_events_per_period':f'IF(ISNUMBER({a("min_events")}),ROUNDUP({a("min_events")}/{a("period")},0),"")','depth_status':f'IF({a("depth_limit")}<=0,"",IF({a("event_depth")}>{a("depth_limit")}+0.000000001,"超過設定深度","符合設定深度"))'}
                if k=='modified': fs['top_events']=a('events')+'-'+a('base_events')
                for p in ['TN','TP','Cu','Zn']:
                    ref=refs[prefix+p]; fs[p+'_load']=f'IF(ISNUMBER({ref}),{ref}*{a("volume")}/1000,"")'; fs[p+'_area_load']=div(a(p+'_load'),a('area')); fs[p+'_event_load']=div(a(p+'_load'),a('annual_events'))
                fs['P2O5_load']=f'IF(ISNUMBER({a("TP_load")}),{a("TP_load")}*2.291,"")'
                for c,f in fs.items(): put(k,c,i,f)
        for k,src in [('land_summary','modified'),('原始農地彙整','original')]:
            for i,row in frames[k].iterrows():
                a=lambda c:cell(k,c,i)
                for c in ['tons','volume','mixed_volume','annual_events']+[p+'_load' for p in ['TN','TP','Cu','Zn']]:
                    rr=rng(src,c); ids=rng(src,'ID'); crit=a('ID'); put(k,c,i,f'IF(COUNTIFS({ids},{crit},{rr},">=0")=COUNTIF({ids},{crit}),SUMIF({ids},{crit},{rr}),"")')
                put(k,'annual_depth',i,a('mixed_volume')+'/'+a('area')+'/10')
                for p in ['TN','TP','Cu','Zn']: put(k,p+'_area_load',i,div(a(p+'_load'),a('area')))
        k='comparison'
        for i,c in enumerate(['tons','volume','mixed_volume','annual_events','event_depth','annual_depth','TN_load','TP_load','Cu_load','Zn_load']):
            for col,src in [('原始方案','original'),('修改後方案','modified')]:
                if i==5: src='原始農地彙整' if src=='original' else 'land_summary'
                put(k,col,i,'MAX('+rng(src,c)+')' if i in [4,5] else total(src,c))
            a=cell(k,'原始方案',i); b=cell(k,'修改後方案',i); d=cell(k,'變化量',i)
            put(k,'變化量',i,f'IF(AND(ISNUMBER({a}),ISNUMBER({b})),{b}-{a},"")'); put(k,'變化率(%)',i,f'IF(AND(ISNUMBER({d}),ISNUMBER({a}),{a}<>0),{d}/{a}*100,"")')
        k='soil_table'
        for i in range(len(frames[k])):
            a=lambda c:cell(k,c,i)
            put(k,'門檻比值',i,div(a('監測值'),a('輸入門檻'))); r=a('門檻比值'); put(k,'門檻使用率(%)',i,f'IF(ISNUMBER({r}),{r}*100,"")'); put(k,'判讀結果',i,f'IF(NOT(ISNUMBER({r})),"",IF({a("門檻來源及方法")}="","門檻來源或檢測方法待確認",IF({r}>=1,"達到或超過輸入門檻",IF({r}>=0.8,"接近輸入門檻","低於輸入門檻"))))')
        if not frames['supply_table'].empty:
            k='supply_table'; a=lambda i:cell(k,'結果',i)
            for i,key in [(0,'annual_wastewater'),(1,'available_ratio'),(8,'initial_storage'),(11,'storage_capacity')]:
                r=refs[key]; f=f'IF(ISNUMBER({r}),{r},"")'
                if i==0 and cfg.get('supply_mode')=='每日廢水產生量': f=f'IF(ISNUMBER({refs["daily_wastewater"]}),{refs["daily_wastewater"]}*{refs["operation_days"]},"")'
                put(k,'結果',i,f)
            for i,f in {2:f'IF(ISNUMBER({a(0)}),{a(0)}*{a(1)}/100,"")',3:total('modified','volume'),4:f'IF(ISNUMBER({a(2)}),{a(2)}-{a(3)},"")',5:f'IF(ISNUMBER({a(4)}),MAX(-{a(4)},0),"")',6:f'IF(ISNUMBER({a(4)}),MAX({a(4)},0),"")',7:f'IF(AND(ISNUMBER({a(2)}),{a(3)}>0),{a(2)}/{a(3)}*100,"")',9:f'IF(AND(ISNUMBER({a(2)}),ISNUMBER({a(8)})),{a(2)}+{a(8)},"")',10:f'IF(ISNUMBER({a(9)}),{a(9)}-{a(3)},"")',12:f'IF(NOT(ISNUMBER({a(4)})),"",IF({a(4)}<-0.000000001,"年度供應不足",IF({a(4)}>0.000000001,"年度供應有剩餘","年度供需平衡")))'}.items(): put(k,'結果',i,f)
        if result['annual_trips'] is not None:
            k='分次載運'
            for i in range(len(frames[k])):
                m=lambda c:"'調整後施灌方案'!"+cell('modified',c,i); a=lambda c:cell(k,c,i)
                put(k,'annual_events',i,m('annual_events')); put(k,'單次施灌載運量(t)',i,f'({m("tons")}+IF({refs["transport_mode"]}="僅載運沼液",0,{m("water_volume")}))/{m("annual_events")}'); put(k,'每次最低載運趟數',i,f'ROUNDUP({a("單次施灌載運量(t)")}/{refs["truck_capacity"]},0)'); put(k,'年度分次載運趟數',i,a('每次最低載運趟數')+'*'+a('annual_events'))
            k='transport'; t=f'SUM({rng("modified","tons")})+IF({refs["transport_mode"]}="僅載運沼液",0,SUM({rng("modified","water_volume")}))'; trips=f'SUM({rng("分次載運","年度分次載運趟數")})'
            for i,d in enumerate([refs['work_days'],'52','12','1']):
                for c,f in {'平均載運量(t)':f'({t})/{d}','理論最低平均趟數':f'ROUNDUP(({t})/{refs["truck_capacity"]},0)/{d}','分次載運平均趟數':f'{trips}/{d}','平均每車趟數':f'{trips}/{d}/{refs["truck_count"]}'}.items(): put(k,c,i,f)
        k='outlier_table'
        for i,row in frames[k].iterrows():
            p=row['檢測項目']; a=lambda c:cell(k,c,i); ref=refs['new_'+p]; rr=rng('歷史檢測',p)
            put(k,'選用檢測值',i,f'IF(ISNUMBER({ref}),{ref},"")'); put(k,'參考樣本數',i,f'COUNT({rr})')
            for c,q in [('Q1',1),('Q3',3)]: put(k,c,i,f'IF(AND(ISNUMBER({a("選用檢測值")}),{a("參考樣本數")}>=8),QUARTILE({rr},{q}),"")')
            for c,f in [('IQR下界',a('Q1')+'-1.5*('+a('Q3')+'-'+a('Q1')+')'),('IQR上界',a('Q3')+'+1.5*('+a('Q3')+'-'+a('Q1')+')')]: put(k,c,i,f'IF(ISNUMBER({a("Q1")}),{f},"")')
        if not result['depth_table'].empty:
            result['depth_table'][['ID','crop','event_depth','depth_limit','min_events','min_events_per_period','depth_status']].to_excel(writer,sheet_name='施灌深度判讀',index=False)
        write_monitoring_sheets(writer,result.get('monitoring_tables',{}))
        pd.DataFrame({'說明':['綠底為公式；原始參數與明細輸入可修改。','資料檢核、部分文字判讀及 Word 為生成時快照，修改後請回網站重新分析。','背景值不是當年度監測值；缺值不補零。','農地彙整面積為原始地籍面積，不重複加總作物面積。']}).to_excel(writer,sheet_name='使用說明',index=False)
        writer.sheets['使用說明'].set_column('A:A',100)
        for font_format in book.formats:
            font_format.set_font_name('DFKai-SB')

def web_run_analysis():
    t=time.perf_counter(); r=run_analysis(show=False); r=filter_analysis(r); return r,time.perf_counter()-t

def web_generate_reports(result):
    global report_dir
    t=time.perf_counter(); report_dir=tempfile.mkdtemp(dir=OUTPUT_DIR)
    word=generate_report(result)
    if result.get('monitoring_tables'): append_monitoring_word(word,result['monitoring_tables'])
    # Apply font after monitoring sections are appended, including headers and tables.
    doc=Document(word)
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    for part in [doc.part, *[p for p in doc.part.related_parts.values() if p.content_type.endswith(('header+xml','footer+xml','styles+xml'))]]:
        root=part.element
        for rpr in list(root.iter(qn('w:rPr'))):
            fonts=rpr.find(qn('w:rFonts'))
            if fonts is None:
                fonts=OxmlElement('w:rFonts'); rpr.insert(0,fonts)
            for key in list(fonts.attrib):
                if 'theme' in key.lower(): del fonts.attrib[key]
            for key in ('ascii','hAnsi','eastAsia','cs'): fonts.set(qn('w:'+key),'DFKai-SB')
        for run in root.iter(qn('w:r')):
            rpr=run.get_or_add_rPr()
            fonts=rpr.get_or_add_rFonts()
            for key in ('ascii','hAnsi','eastAsia','cs'): fonts.set(qn('w:'+key),'DFKai-SB')
    doc.save(word)
    excel=os.path.join(report_dir,'施灌決策計算表.xlsx')
    write_dynamic_excel(excel,result)
    check=pd.DataFrame({'檢核項目':['Word 檔案可讀','Excel 檔案可讀'],'結果':['通過' if Document(word).paragraphs else '待確認','通過' if pd.ExcelFile(excel).sheet_names else '待確認']})
    z=os.path.join(report_dir,'完整成果.zip')
    with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED) as f:
        for p in [word,excel]: f.write(p,os.path.basename(p))
    return word,excel,z,check,time.perf_counter()-t


# ==========================================
# 第六部分：Gradio 網頁操作介面 V4.0
# ==========================================

import gradio as gr
import pickle
import hashlib
import secrets

# ==========================================
# 1. 系統快取
# ==========================================

WEB_CACHE = {
    'key': None,
    'result': None,
    'reports': None
}


def invalidate_cache():

    WEB_CACHE.update({
        'key': None,
        'result': None,
        'reports': None
    })


def current_key():

    scenario, config = get_settings()

    payload = (
        source,
        farm,
        base,
        original_chem,
        chem_records,
        lands,
        limits,
        scenario,
        config
    )

    return hashlib.sha256(
        pickle.dumps(payload)
    ).hexdigest()


# ==========================================
# 2. 上傳肥分計畫書
# ==========================================

def upload_plan(file_path):

    global web_scenario, web_config

    invalidate_cache()

    web_scenario = None
    web_config = None

    try:

        load_plan(file_path)

        land_df = prepare_web_land()
        soil_df = prepare_web_soil()

        summary = pd.DataFrame({
            '項目': [
                '畜牧場名稱',
                '農地筆數',
                '農地總面積(ha)',
                '年度施灌量(t)'
            ],
            '數值': [
                farm,
                len(lands),
                sum(
                    float(x['面積'])
                    for x in lands.values()
                ),
                base['tons'].sum()
            ]
        })

        values = [
            optional_value(chem.get(k))
            for k in CHEM_KEYS
        ]

        return (
            f'成功讀取：{farm}',
            summary,
            land_df,
            soil_df,
            *values,
            '請確認參數後按下儲存',
            None,
            None,
            None
        )

    except Exception as e:

        raise gr.Error(str(e))


# ==========================================
# 3. 儲存參數
# ==========================================

def save_parameters(*args):

    try:

        message = save_web_settings(*args)

        return (
            message,
            None,
            None,
            None
        )

    except Exception as e:

        raise gr.Error(str(e))


# ==========================================
# 4. 分析及快取
# ==========================================

def obtain_analysis():

    key = current_key()

    if (
        WEB_CACHE['key'] == key
        and WEB_CACHE['result'] is not None
    ):

        return WEB_CACHE['result'], True, 0

    result, elapsed = web_run_analysis()

    WEB_CACHE.update({
        'key': key,
        'result': result,
        'reports': None
    })

    return result, False, elapsed


def analyze_web(*args):

    try:

        save_web_settings(*args)

        r, cached, elapsed = obtain_analysis()

        message = (
            '已使用快取分析成果'
            if cached
            else f'分析完成，耗時 {elapsed:.2f} 秒'
        )

        figures = r.get('figures', [])

        gallery = []

        for i, (fig, title, explanation) in enumerate(
            figures
        ):

            path = os.path.join(
                OUTPUT_DIR,
                f'{current_key()}_{i}.png'
            )

            if not os.path.exists(path):

                fig.savefig(
                    path,
                    dpi=150,
                    bbox_inches='tight'
                )

            gallery.append(
                (path, title)
            )

        return (
            message,
            r['comparison'],
            gr.update(value=r['supply_table'],visible=not r['supply_table'].empty),
            r['land_summary'],
            gr.update(value=r['soil_table'],visible=not r['soil_table'].empty),
            gr.update(value=r['transport'], visible=not r['transport'].empty),
            gr.update(value=r['outlier_table'],visible=not r['outlier_table'].empty),
            r['validation'],
            '\n\n'.join(
                r['recommendations']
            ),
            gallery,
            None,
            None,
            None
        )

    except Exception as e:

        raise gr.Error(str(e))


# ==========================================
# 5. 報告生成
# ==========================================

def export_web(*args):

    try:

        save_web_settings(*args)

        r, cached, elapsed = obtain_analysis()

        if WEB_CACHE['reports'] is None:

            WEB_CACHE['reports'] = (
                web_generate_reports(r)
            )

            message = '報告生成完成'

        else:

            message = '已使用既有報告成果'

        (
            word_file,
            excel_file,
            zip_file,
            check,
            report_time
        ) = WEB_CACHE['reports']

        return (
            message,
            word_file,
            excel_file,
            zip_file,
            check
        )

    except Exception as e:

        raise gr.Error(str(e))


# ==========================================
# 6. 網頁外觀
# ==========================================

CSS = """
.gradio-container {
    max-width: 1400px !important;
    margin: auto !important;
}

#system-header {
    background: #286B57;
    color: white;
    padding: 28px;
    border-radius: 15px;
    margin-bottom: 20px;
}

#system-header h1 {
    color: white;
}

footer {
    display: none !important;
}
"""


# ==========================================
# 7. 建立操作網頁
# ==========================================


