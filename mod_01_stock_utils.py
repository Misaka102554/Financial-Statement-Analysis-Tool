# mod_01_stock_utils.py
import akshare as ak
import pandas as pd
import os
import time

# 1. 获取当前脚本 (mod_01_stock_utils.py) 所在的绝对目录
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 2. 拼接出缓存文件的完整绝对路径
CACHE_FILE = os.path.join(BASE_DIR, "stock_name_code_cache.csv")

def get_stock_list(verbose: bool = True):
    """获取股票代码和名称的列表（带本地缓存机制）"""
    # 1. 如果本地有缓存文件，直接读取（极速，不消耗网络）
    if os.path.exists(CACHE_FILE):
        df = pd.read_csv(CACHE_FILE, dtype={'代码': str, 'code': str})
        return df

    # 2. 如果本地没有缓存，则调用轻量级接口获取，并保存到本地
    if verbose:
        print("首次运行，正在下载全市场股票列表并建立缓存...")
    try:
        # 注意：这里使用的是轻量级接口，只拉取代码和名称，数据量极小
        df = ak.stock_info_a_code_name()
        df.to_csv(CACHE_FILE, index=False, encoding='utf-8-sig')
        if verbose:
            print("✅ 缓存建立成功！以后查询名称将秒出结果。")
        return df
    except Exception as e:
        if verbose:
            print(f"❌ 获取股票列表失败: {e}")
        return pd.DataFrame()

def get_full_stock_code(user_input, verbose: bool = True):
    """将用户输入的6位代码或中文名称，转换为带交易所前缀的标准代码"""
    user_input = str(user_input).strip().upper()
    
    # 1. 如果是带前缀的代码
    if user_input.startswith(('SH', 'SZ', 'BJ')) and len(user_input) == 8:
        return user_input
        
    # 2. 如果是 6 位纯数字（直接本地推算，无需联网）
    if user_input.isdigit() and len(user_input) == 6:
        user_input = user_input.zfill(6)
        if user_input.startswith(('6', '9')): return f"SH{user_input}"
        elif user_input.startswith(('0', '3')): return f"SZ{user_input}"
        elif user_input.startswith(('4', '8')): return f"BJ{user_input}"
        else: return None
            
    # 3. 如果输入的是股票名称
    if verbose:
        print(f"正在查询股票名称 [{user_input}] 对应的代码...")
    
    # 获取股票列表（优先读本地缓存）
    stock_df = get_stock_list(verbose=verbose)
    if stock_df.empty:
        return None

    # 兼容不同版本的 akshare 字段名（有时叫 name，有时叫 名称）
    name_col = '名称' if '名称' in stock_df.columns else 'name'
    code_col = '代码' if '代码' in stock_df.columns else 'code'

    # 精确匹配
    result = stock_df[stock_df[name_col] == user_input]
    
    if not result.empty:
        code = str(result.iloc[0][code_col]).zfill(6)
        if verbose:
            print(f"✅ 成功匹配：{user_input} -> {code}")
        # 递归调用自身，为数字加上 SH/SZ 前缀
        return get_full_stock_code(code, verbose=verbose)
    else:
        # 模糊匹配
        fuzzy_result = stock_df[stock_df[name_col].str.contains(user_input, na=False)]
        if verbose:
            if not fuzzy_result.empty:
                print(f"⚠️ 未找到完全匹配的名称，你是否想找: {fuzzy_result[name_col].tolist()[:5]}")
            else:
                print(f"❌ 未找到包含 [{user_input}] 的股票名称。")
        return None