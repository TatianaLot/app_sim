import streamlit as st  # <--- НОВОЕ: Библиотека интерфейса
import pandas as pd
import numpy as np
import requests         # <--- НОВОЕ: Для скачивания с Яндекс.Диска
from urllib.parse import urlencode
import io
import time
import matplotlib.pyplot as plt # <--- НОВОЕ: Для графиков
import seaborn as sns           # <--- НОВОЕ: Для красивых графиков
from typing import List, Optional, Dict
from scipy.stats import genpareto
from PIL import Image # Нужно добавить этот импорт в начало файла

image = Image.open("foto.jpg") # Имя вашего файла




def load_excel_from_yandex(public_key):
    base_url = 'https://cloud-api.yandex.net/v1/disk/public/resources/download?'
    final_url = base_url + urlencode(dict(public_key=public_key))

    try:
        response = requests.get(final_url)
        response.raise_for_status()
        download_url = response.json()['href']

        download_response = requests.get(download_url)
        download_response.raise_for_status()

        return pd.read_excel(io.BytesIO(download_response.content))
    except Exception as e:
        print(f"Ошибка загрузки файла: {e}")
        return None

def clean_num_val(val):
    """Аналог cleanNumber из JS"""
    if pd.isna(val) or val == "" or val is None:
        return None
    s = str(val).replace(' ', '').replace('\u00A0', '').replace('%', '').replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None

def normalize_str(s):
    """Аналог normalize из JS"""
    if pd.isna(s): return ""
    return str(s).strip().lower()

def parse_products_from_excel(df):
    # 1. Приводим заголовки к нижнему регистру
    df.columns = [str(c).lower().strip() for c in df.columns]

    # 2. Определяем колонку с названиями параметров (обычно 'field' или первая)
    field_col = 'field' if 'field' in df.columns else df.columns[0]

    # 3. Ищем пары колонок (Value, Share)
    # Логика: ищем колонки, начинающиеся на 'value_' или 'val_'
    # И предполагаем, что следующая за ней колонка — это 'share_'
    product_pairs = []

    cols = list(df.columns)
    # Пропускаем колонку с названиями параметров
    if field_col in cols:
        cols_to_scan = [c for c in cols if c != field_col]
    else:
        cols_to_scan = cols[1:] # Если не нашли field, берем все кроме первой

    # Сканируем заголовки
    for i, col_name in enumerate(cols_to_scan):
        # Если колонка похожа на колонку со значением (начинается на value или val)
        if col_name.startswith('value') or col_name.startswith('val'):
            # Пытаемся найти название продукта из заголовка (например, value_life -> life)
            # Разбиваем по подчеркиванию и берем всё, что после первого слова
            parts = col_name.split('_')
            if len(parts) > 1:
                prod_code = "_".join(parts[1:]) # life_sav
            else:
                prod_code = f"product_{len(product_pairs)+1}"

            # Формируем красивое имя (Life Sav)
            prod_name = prod_code.replace('_', ' ').title()

            # Ищем парную колонку share (обычно следующая или с похожим именем)
            # Самый надежный вариант для вашего файла: следующая колонка в списке
            share_col = None

            # Вариант А: Ищем по имени (share_life_sav)
            expected_share_name = col_name.replace('value', 'share').replace('val', 'share')
            if expected_share_name in df.columns:
                share_col = expected_share_name

            # Вариант Б: Если по имени не нашли, берем просто следующую колонку (если это не value)
            # (Это работает, если в Excel строгий порядок Value -> Share -> Value -> Share)
            if not share_col and i + 1 < len(cols_to_scan):
                next_col = cols_to_scan[i+1]
                if not next_col.startswith('value') and not next_col.startswith('val'):
                    share_col = next_col

            product_pairs.append({
                "name": prod_name,
                "val_col": col_name,
                "share_col": share_col
            })

    # 4. Создаем список объектов продуктов
    products_list = [{"product_name": p["name"]} for p in product_pairs]

    # 5. Основной цикл по строкам (парсинг значений)
    for _, row in df.iterrows():
        param_name = normalize_str(row.get(field_col))
        if not param_name: continue

        for i, prod_obj in enumerate(products_list):
            pair = product_pairs[i]
            val_col = pair["val_col"]
            share_col = pair["share_col"]

            val = row.get(val_col)
            share = row.get(share_col) if share_col else None

            # === ЗАПОЛНЕНИЕ ПОЛЕЙ (стандартная логика) ===
            if param_name == "email": prod_obj["email"] = val

            if param_name == "количество договоров": prod_obj["number_policies"] = clean_num_val(val)
            if param_name == "максимальный лимит": prod_obj["max_limit"] = clean_num_val(val)
            if param_name == "тариф": prod_obj["rate"] = clean_num_val(val)
            if param_name == "частота": prod_obj["freq"] = clean_num_val(val)
            if param_name == "тяжесть": prod_obj["mu"] = clean_num_val(val)
            if param_name == "сркв отклонение тяжести": prod_obj["sigma"] = clean_num_val(val)
            if param_name == "порог крупных убытков": prod_obj["threshold"] = clean_num_val(val)
            if param_name == "вероятность крупных убытков": prod_obj["freq_xtra"] = clean_num_val(val)

            if param_name == "тип распределения для кол-ва убытков": prod_obj["claim_nb_type"] = str(val) if pd.notna(val) else ""
            if param_name == "тип распределения для тяжести убытков": prod_obj["claim_model_type"] = str(val) if pd.notna(val) else ""

            # Y параметры
            for k in range(1, 9):
                if param_name == f"y{k}":
                    prod_obj[f"y{k}"] = clean_num_val(val)
                    prod_obj[f"ysh{k}"] = clean_num_val(share)

    # 6. Фильтрация пустых продуктов
    valid_products = [p for p in products_list if p.get("number_policies") and p.get("number_policies") > 0]

    return valid_products


def parse_products_from_excel_old(df):
    # Конфигурация продуктов (1-в-1 как в JS)
    products_config = [
        { "name": "Life",     "valKeys": ["value_life", "value"],       "shareKeys": ["share_llife", "share_life", "value_1"] },
        { "name": "Property", "valKeys": ["value_property", "value_2"], "shareKeys": ["share_property", "value_3"] },
        { "name": "Travel",   "valKeys": ["value_travel", "value_4"],   "shareKeys": ["share_travel", "value_5"] },
        { "name": "FinLoss",  "valKeys": ["value_finloss", "value_6"],  "shareKeys": ["share_finloss", "value_7"] },
        { "name": "DMS",      "valKeys": ["value_dms", "value_8"],      "shareKeys": ["share_dms", "value_9"] },
        { "name": "CritIll",  "valKeys": ["value_critill", "value_10"], "shareKeys": ["share_critill", "value_11"] }
    ]

    # Инициализация списка продуктов
    products_list = [{"product_name": cfg["name"]} for cfg in products_config]

    # Приводим заголовки колонок к нижнему регистру для удобства поиска
    df.columns = [str(c).lower().strip() for c in df.columns]

    # Основной цикл по строкам
    for _, row in df.iterrows():
        # Ищем название параметра (field)
        # Пробуем найти колонку 'field', если нет - берем первую
        field_col = 'field' if 'field' in df.columns else df.columns[0]
        param_name = normalize_str(row.get(field_col))

        if not param_name: continue

        # Проходим по каждому продукту
        for i, prod_obj in enumerate(products_list):
            config = products_config[i]

            # Ищем value
            val = None
            for key in config["valKeys"]:
                k_lower = key.lower()
                if k_lower in df.columns and pd.notna(row[k_lower]):
                    val = row[k_lower]
                    break

            # Ищем share
            share = None
            for key in config["shareKeys"]:
                k_lower = key.lower()
                if k_lower in df.columns and pd.notna(row[k_lower]):
                    share = row[k_lower]
                    break

            # === ЗАПОЛНЕНИЕ ПОЛЕЙ ===
            if param_name == "email": prod_obj["email"] = val

            # Числовые поля
            if param_name == "количество договоров": prod_obj["number_policies"] = clean_num_val(val)
            if param_name == "максимальный лимит": prod_obj["max_limit"] = clean_num_val(val)
            if param_name == "тариф": prod_obj["rate"] = clean_num_val(val)
            if param_name == "частота": prod_obj["freq"] = clean_num_val(val)
            if param_name == "тяжесть": prod_obj["mu"] = clean_num_val(val)
            if param_name == "сркв отклонение тяжести": prod_obj["sigma"] = clean_num_val(val)
            if param_name == "порог крупных убытков": prod_obj["threshold"] = clean_num_val(val)
            if param_name == "вероятность крупных убытков": prod_obj["freq_xtra"] = clean_num_val(val)

            # Текстовые поля
            if param_name == "тип распределения для кол-ва убытков": prod_obj["claim_nb_type"] = str(val) if pd.notna(val) else ""
            if param_name == "тип распределения для тяжести убытков": prod_obj["claim_model_type"] = str(val) if pd.notna(val) else ""

            # Y параметры
            for k in range(1, 9):
                if param_name == f"y{k}":
                    prod_obj[f"y{k}"] = clean_num_val(val)
                    prod_obj[f"ysh{k}"] = clean_num_val(share)

    # Фильтрация пустых продуктов (где нет полисов или 0)
    valid_products = [p for p in products_list if p.get("number_policies") and p.get("number_policies") > 0]

    return valid_products


# Функция интерполяции структуры портфеля на мелкие интервалы с заданным шагом - для моделирования размера убытка, когда он равен СС
def linear_interpolate_shares(x_centers, y_shares, step):
    """
    x_centers: список центров интервалов (например, [2млн, 5млн...])
    y_shares: список долей в процентах для этих интервалов
    step: шаг дискретизации (например, 100 000)
    """
    x_final = []
    y_final = []

    # Сортируем на всякий случай, чтобы идти по возрастанию
    sorted_indices = np.argsort(x_centers)
    x_centers = np.array(x_centers)[sorted_indices]
    y_shares = np.array(y_shares)[sorted_indices]

    # Проходим по каждому заданному интервалу
    for i, center in enumerate(x_centers):
        share_frac = y_shares[i] / 100.0

        # Определяем границы текущего интервала.
        # Логика: граница проходит посередине между текущим центром и соседними.

        # Левая граница (start)
        if i == 0:
            # Для первого интервала берем симметрично влево, либо 0, если уходим в минус
            # (center - (next_center - center)/2) было бы логичнее, но проще взять 0 или полшага назад
            # Давайте сделаем симметрично относительно ширины до следующего
            half_width = (x_centers[i+1] - center) / 2
            start = max(0, center - half_width)
        else:
            start = (x_centers[i-1] + center) / 2

        # Правая граница (end)
        if i == len(x_centers) - 1:
            # Для последнего интервала берем симметрично вправо
            half_width = (center - x_centers[i-1]) / 2
            end = center + half_width
        else:
            end = (center + x_centers[i+1]) / 2

        # Генерируем точки внутри этого интервала с шагом step
        # Используем arange, но следим, чтобы не выйти за границы
        # Округляем start и end до ближайшего step для аккуратности
        start_rounded = np.floor(start / step) * step
        end_rounded = np.ceil(end / step) * step

        # Создаем точки x внутри интервала
        x_interval = np.arange(start_rounded, end_rounded + step, step)

        # Убираем точки, которые могли залезть на соседние (из-за округления) или дубликаты
        # Но проще просто собрать всё, а потом нормировать.

        if len(x_interval) > 0:
            # Равномерно распределяем долю (share_frac) по всем точкам интервала
            # Плотность = доля / количество точек
            y_interval = [share_frac / len(x_interval)] * len(x_interval)

            x_final.extend(x_interval)
            y_final.extend(y_interval)

    # Превращаем в numpy массивы
    x_final = np.array(x_final)
    y_final = np.array(y_final)

    # Сортируем по X (на случай перекрытий на границах) и суммируем Y для одинаковых X
    # Это важно, чтобы на стыках интервалов вероятности корректно сложились
    unique_x, inverse_indices = np.unique(x_final, return_inverse=True)
    unique_y = np.zeros_like(unique_x, dtype=float)
    np.add.at(unique_y, inverse_indices, y_final)

    # Финальная нормировка, чтобы сумма была ровно 1.0
    if np.sum(unique_y) > 0:
        unique_y = unique_y / np.sum(unique_y)

    return unique_x, unique_y

def linear_interpolate_shares2(x_limits, y_shares, step):
    """
    x_limits: Верхние границы интервалов (например, [300к, 6млн...])
    y_shares: Доля договоров, попадающих в интервал от ПРЕДЫДУЩЕГО лимита до ТЕКУЩЕГО.
    """
    x_final = []
    y_final = []

    # Сортируем
    sorted_indices = np.argsort(x_limits)
    x_limits = np.array(x_limits)[sorted_indices]
    y_shares = np.array(y_shares)[sorted_indices]

    prev_limit = 0

    for i, current_limit in enumerate(x_limits):
        share_pct = y_shares[i]

        # Если доля 0, пропускаем
        if share_pct <= 0:
            prev_limit = current_limit
            continue

        share_frac = share_pct / 100.0

        # Создаем точки внутри интервала (от prev_limit до current_limit)
        # Например, от 0 до 300 000

        # Округляем начало и конец до шага
        start_val = np.floor(prev_limit / step) * step
        end_val = np.floor(current_limit / step) * step

        # Если интервал меньше шага, берем хотя бы одну точку
        if end_val < start_val:
            end_val = start_val

        # Генерируем точки
        x_interval = np.arange(start_val, end_val + step, step)

        # Убираем точку 0, если она не нужна (обычно страховая сумма > 0)
        if len(x_interval) > 0 and x_interval[0] == 0:
             x_interval = x_interval[1:]

        if len(x_interval) > 0:
            # Равномерная плотность: делим долю на количество точек
            y_val = share_frac / len(x_interval)

            x_final.extend(x_interval)
            y_final.extend([y_val] * len(x_interval))

        prev_limit = current_limit

    return np.array(x_final), np.array(y_final)



# Функция для расчета кол-ва убытков
def generate_claims(distribution: str, iterations: int, seed: Optional[int] = None, **params) -> List[int]:
    distribution = distribution.lower()
    if seed is not None: np.random.seed(seed)

    if distribution == 'binomial':
        n = params.get('n', 0)
        p = params.get('p', 0)
        claims = np.random.binomial(n, p, iterations)
    elif distribution == 'poisson':
        lam = params.get('lambda_', params.get('lambda', 0))
        claims = np.random.poisson(lam, iterations)
    else:
        claims = np.zeros(iterations, dtype=int)
    return claims.tolist()

# Функция генерации случайных величин для будущего определения размера убытков для случаев, когда убыток равен СС
def generate_claim_seeds(claims_list: List[int], seed: Optional[int] = None) -> List[List[float]]:
    if seed is not None: np.random.seed(seed)
    random_seeds = []
    for num_claims in claims_list:
        if num_claims > 0:
            amounts = np.random.rand(num_claims).tolist()
            random_seeds.append(amounts)
        else:
            random_seeds.append([])
    return random_seeds

# Функция генерации размера убытков на основании сгенерированных случайных чисел
def map_claims_to_amounts(random_seeds: List[List[float]], df: pd.DataFrame) -> List[List[float]]:
    df_cumulative = df.sort_values('y_cum').reset_index(drop=True)
    y_values = df_cumulative['y_cum'].values
    x_values = df_cumulative['x'].values
    actual_claims = []
    for iteration_list in random_seeds:
        if iteration_list:
            random_array = np.array(iteration_list)
            indices = np.searchsorted(y_values, random_array, side='right')
            indices = np.clip(indices, 0, len(x_values) - 1)
            iteration_amounts = x_values[indices].tolist()
        else:
            iteration_amounts = []
        actual_claims.append(iteration_amounts)
    return actual_claims

# Функция генерации размера убытка для случаев, когда убыток распределен по гамме (много мелких и малокрупных)
def generate_gamma_claims(claim_counts: List[int], params: Dict, seed: Optional[int] = None, max_limit: Optional[float] = None) -> List[List[float]]:
    if seed is not None: np.random.seed(seed)
    mu = params.get("mu", 0)
    sigma = params.get("sigma", 1)
    if mu <= 0: return [[] for _ in claim_counts]

    alpha = (mu ** 2) / (sigma ** 2)
    beta = (sigma ** 2) / mu
    claims = []
    for num_claims in claim_counts:
        if num_claims > 0:
            amounts = np.random.gamma(alpha, beta, num_claims).tolist()
            if max_limit is not None:
                amounts = [min(amount, max_limit) for amount in amounts]
            claims.append(amounts)
        else:
            claims.append([])
    return claims

# Функция для перевода параметров гамма распределения в параметры для логнормального распределения
def lognormal_log_params(mean_actual: float, std_actual: float) -> tuple:
    if mean_actual <= 0: return 0, 0
    mu_log = np.log(mean_actual**2 / np.sqrt(std_actual**2 + mean_actual**2))
    sigma_log = np.sqrt(np.log(1 + (std_actual**2) / (mean_actual**2)))
    return mu_log, sigma_log

# Функция генерации размера убытка для случаев, когда убыток распределен логнормально (длинный хвост крупных)
def generate_lognormal_claims(claim_counts: List[int], params: tuple, seed: Optional[int] = None, max_limit: Optional[float] = None) -> List[List[float]]:
    if seed is not None: np.random.seed(seed)
    mu_log, sigma_log = params
    claims = []
    for num_claims in claim_counts:
        if num_claims > 0:
            amounts = np.random.lognormal(mu_log, sigma_log, num_claims).tolist()
            if max_limit is not None:
                amounts = [min(amount, max_limit) for amount in amounts]
            claims.append(amounts)
        else:
            claims.append([])
    return claims

# Функция расчета количества экстра крупных убытков
def generate_xtra_claims(iterations: int, **params_xtra) -> List[int]:
    if 'n' not in params_xtra or 'p_x' not in params_xtra:
        raise ValueError("For binomial distribution, provide 'n' and 'p_x' parameters")

    n = params_xtra['n']
    p = params_xtra['p_x']

    if not (0 <= p <= 1):
        raise ValueError("Probability p must be between 0 and 1")

    claims_gpd = np.random.binomial(n, p, iterations)
    return claims_gpd.tolist()

# Функция суммы крупных убытков (по распределению парето)
def generate_gpd_claims(claim_gpd_counts: List[int], params_gpd: Dict, seed: Optional[int] = None, max_limit: Optional[float] = None) -> List[List[float]]:
    if seed is not None:
        np.random.seed(seed)

    required_params = ["xi", "sigma", "threshold"]
    if not all(p in params_gpd for p in required_params):
        raise ValueError(f"GPD params must include {required_params}")

    xi = params_gpd["xi"]
    sigma = params_gpd["sigma"]
    threshold = params_gpd["threshold"]

    gpd_claims = []
    for num_claims in claim_gpd_counts:
        if num_claims > 0:
            amounts = genpareto.rvs(xi, loc=threshold, scale=sigma, size=num_claims)
            amounts_list = amounts.tolist()
            if max_limit is not None:
                amounts_list = [min(amount, max_limit) for amount in amounts_list]
            gpd_claims.append(amounts_list)
        else:
            gpd_claims.append([])
    return gpd_claims

# Функция полная, которая собирает все вместе и выдает ГП
def complete_claim_simulation(
    df: Optional[pd.DataFrame], 
    nb_distribution: str,
    iterations: int, 
    premium: float,
    number_policies: int, 
    claim_model_type: str,
    sev_claim_params: Dict,
    claims_gpd_params: Dict,
    max_limit: Optional[float],
    seed: Optional[int], 
    **params
) -> dict:

    """
    Если claim_model_type == 'random_seeds' -> используем df (обязателен)
    Иначе df не нужен (можно передать dummy_df или вообще None)
    """

    # 1) Кол-во убытков
    claim_counts = generate_claims(nb_distribution, iterations, seed=seed, **params)

    # 2) Размер убытков
    if claim_model_type == "random_seeds":
        if df is None or df.empty:
             actual_claims = [[] for _ in range(iterations)]
        else:
            random_seeds = generate_claim_seeds(claim_counts, seed=seed)
            actual_claims = map_claims_to_amounts(random_seeds, df)

    elif claim_model_type == "gamma":
        actual_claims = generate_gamma_claims(claim_counts, sev_claim_params, seed=seed, max_limit=max_limit)


    elif claim_model_type == "lognormal":
        claim_params_log = lognormal_log_params(sev_claim_params["mu"], sev_claim_params["sigma"])
        actual_claims = generate_lognormal_claims(claim_counts, claim_params_log, seed=seed, max_limit=max_limit)

    else:
        raise ValueError("Unknown claim_model_type. Use 'random_seeds', 'gamma', or 'lognormal'")

    xtra_claim_counts = generate_xtra_claims(iterations,  seed=seed, **params)
    big_claims = generate_gpd_claims(xtra_claim_counts, claims_gpd_params, seed=seed, max_limit=max_limit)

    # Объединение списков
    combined_claims = []
    for i in range(iterations):
        iteration_claims = actual_claims[i] + big_claims[i]
        combined_claims.append(iteration_claims)

    # 3) Агрегация
    claim_totals = [sum(amounts) for amounts in combined_claims]
    gross_profit = [premium * number_policies - claim_total for claim_total in claim_totals]

    # 4) Квантили
    quantile_levels = np.linspace(0.01, 1.00, 100)
    quantile_claim_values = np.quantile(claim_totals, quantile_levels)
    quantile_gp_values = np.quantile(gross_profit, quantile_levels)
    quantile_count_values = np.quantile(claim_counts, quantile_levels)

    # 5) Инфа о модели
    model_info = {
        "nb_distribution": nb_distribution,
        "claim_model_type": claim_model_type,
        "claim_params": None if sev_claim_params is None else sev_claim_params.copy(),
        "max_limit": max_limit
    }

    return {
        "claim_counts": claim_counts,
        "xtra_claim_counts": xtra_claim_counts,
        "big_claims": big_claims,
        'random_seeds': random_seeds if claim_model_type == "random_seeds" else None,
        "claim_amounts": actual_claims,
        "claim_totals": claim_totals,
        "gross_profit": gross_profit,
        "quantile_claim_values": quantile_claim_values,
        "quantile_gp_values": quantile_gp_values,
        "quantile_count_values": quantile_count_values,
        "model_info": model_info,
        "simulation_params": {
            "nb_distribution": nb_distribution,
            "iterations": iterations,
            "seed": seed,
            **params
        }
    }

#print(f"Скачивание файла с Яндекс.Диска...")
#df_raw = load_excel_from_yandex(PUBLIC_LINK)

#if df_raw is not None:
    # ПАРСИНГ ПРОДУКТОВ (НОВАЯ ЛОГИКА)
 #   products = parse_products_from_excel(df_raw)
 #   print(f"Успешно загружено! Найдено активных продуктов: {len(products)}")



# --- ИНТЕРФЕЙС STREAMLIT ---

st.set_page_config(page_title="Portfolio Simulator", layout="wide")
st.title("📊 Симулятор страхового портфеля")

# Боковая панель
with st.sidebar:

    st.image(image, width=200)
    st.write("Коля следит за тобой и капиталом")

    st.header("Настройки")

    # Словарь с вашими файлами (Название -> Ссылка)
    PRESET_FILES = {
        "РБС": "https://disk.360.yandex.ru/i/yYbaW2U9TVz_BA",
        "ЛС": "https://disk.360.yandex.ru/i/hxE1OKXnkTxNsw",
        "РБСЖ": "https://disk.360.yandex.ru/i/ZOAIbzgVpRw3ZA",
        "Указать свою ссылку...": None  # Опция для ввода своей ссылки
    }

    # Выпадающий список
    selected_scenario = st.selectbox(
        "Выберите портфель:",
        options=list(PRESET_FILES.keys())
    )

    # Логика выбора ссылки
    if selected_scenario == "Указать свою ссылку...":
        public_link = st.text_input("Вставьте ссылку на Яндекс.Диск:", value="")
    else:
        public_link = PRESET_FILES[selected_scenario]
        st.info(f"Выбран файл: {selected_scenario}")

    st.divider()
    runs = st.number_input("Количество симуляций", value=10000, step=1000)
    seed_base = st.number_input("Seed", value=42)

    # value=0.01 означает 0.01% (то есть 0.0001 в долях)
    #freq_xtra_pct = st.number_input(
    #    "Вероятность крупного убытка (%)", 
    #    value=0.01, 
    #    step=0.01, 
    #    format="%.4f"
    #)
    # Переводим проценты в доли для расчетов
    #freq_xtra = freq_xtra_pct / 100.0

    #threshold = st.number_input("Порог дополнительных крупных убытков", value=5000000)

if st.button("🚀 Запустить расчет", type="primary"):

    # 1. Загрузка и парсинг
    with st.spinner("Скачивание файла..."):
        df_raw = load_excel_from_yandex(public_link)

    if df_raw is not None:
        products = parse_products_from_excel(df_raw)

        if not products:
            st.warning("Нет активных продуктов.")
        else:
            # Инициализация переменных (КАК У ВАС)
            portfolio_gross_profit = np.zeros(runs)
            portfolio_claim_totals = np.zeros(runs)
            all_products_stats = {}
            conversion_factor = 1000000 
            step_i = 100000

            progress_bar = st.progress(0)
            status_text = st.empty()

            # ЦИКЛ ПО ПРОДУКТАМ (АДАПТИРОВАННЫЙ ВАШ ЦИКЛ)
            for idx, item in enumerate(products):
                product_name = item.get("product_name", f"Product_{idx}")
                status_text.text(f"Расчет: {product_name} ({idx+1}/{len(products)})")

                # Параметры
                max_limit = item.get("max_limit")
                number_policies = int(item.get("number_policies") or 0)
                rate = item.get("rate") or 0.0
                freq = item.get("freq") or 0.0
                freq_xtra = item.get("freq_xtra") or 0.0
                mu = item.get("mu") or 0.0
                sigma = item.get("sigma") or 1.0
                threshold = item.get("threshold") or 0.0
                claim_nb_type = item.get("claim_nb_type", "")
                claim_model_type = item.get("claim_model_type", "")

                x_limits = []; y_shares = []
                for k in range(1, 9):
                    if item.get(f"y{k}") is not None and item.get(f"ysh{k}") is not None:
                        x_limits.append(item[f"y{k}"])
                        y_shares.append(item[f"ysh{k}"])

                SEED = seed_base + (hash(product_name) % 10000)

                # Интерполяция
                df = None
                premium = 0

                if len(x_limits) > 0:
                    x_linear, y_linear = linear_interpolate_shares2(x_limits, y_shares, step=step_i)
                    if len(x_linear) > 0:
                        df = pd.DataFrame(list(zip(x_linear, y_linear)), columns=['x', 'y'])
                        df['y_cum'] = df['y'].cumsum()
                        if not df.empty:
                            df.iloc[-1, df.columns.get_loc('y_cum')] = 1.0
                            df['weighted'] = df['x']*df['y']
                            average_si = df['weighted'].sum()
                            premium = rate * average_si
                else:
                    premium = 0

                # Запуск симуляции (ВАША ФУНКЦИЯ)
                results = complete_claim_simulation(
                df=df,
                nb_distribution=claim_nb_type,
                iterations=runs,
                premium=premium,
                number_policies=number_policies,
                claim_model_type=claim_model_type,
                sev_claim_params={
                   "mu": mu,
                   "sigma": sigma
                },
                claims_gpd_params = {
                   "xi": 0,
                   "sigma": 5000000,
                   "threshold": threshold
                },
                max_limit=max_limit,
                seed=SEED,
                n=number_policies,
                p=freq,
                p_x = freq_xtra,
                lambda_=number_policies*freq
                 )

                model_info = results['model_info']
                claim_totals = np.array(results['claim_totals'], dtype=float)
                gross_profit = np.array(results['gross_profit'], dtype=float)
                claim_counts = np.array(results['claim_counts'], dtype=int)
                xtra_claim_counts = np.array(results['xtra_claim_counts'], dtype=int)
                big_claims_per_iter = [sum(x) for x in results['big_claims']]
                big_claims_array = np.array(big_claims_per_iter, dtype=float)

                claim_totals_mln = claim_totals / conversion_factor
                gross_profit_mln = gross_profit / conversion_factor
                big_claims_mln = big_claims_array / conversion_factor
                avg_big_claims_mln = float(np.mean(big_claims_mln))


                product_stats = {
                'claim_counts': {
                    'mean': round(float(np.mean(claim_counts)), 1),
                    'median': round(float(np.median(claim_counts)), 1),
                    'std': round(float(np.std(claim_counts)), 1),
                    'min': round(float(np.min(claim_counts)), 1),
                    'max': round(float(np.max(claim_counts)), 1),
                    'q85': round(float(np.quantile(claim_counts, 0.85)), 1),
                    'q95': round(float(np.quantile(claim_counts, 0.95)), 1),
                    'q99': round(float(np.quantile(claim_counts, 0.99)), 1)
                     },
                'claim_totals': {
                    'mean': round(float(np.mean(claim_totals_mln)), 1),
                    'median': round(float(np.median(claim_totals_mln)), 1),
                    'std': round(float(np.std(claim_totals_mln)), 1),
                    'min': round(float(np.min(claim_totals_mln)), 1),
                    'max': round(float(np.max(claim_totals_mln)), 1),
                    'q85': round(float(np.quantile(claim_totals_mln, 0.85)), 1),
                    'q95': round(float(np.quantile(claim_totals_mln, 0.95)), 1),
                    'q99': round(float(np.quantile(claim_totals_mln, 0.99)), 1)
                     },
                'gross_profit': {
                    'mean': round(float(np.mean(gross_profit_mln)), 1),
                    'median': round(float(np.median(gross_profit_mln)), 1),
                    'std': round(float(np.std(gross_profit_mln)), 1),
                    'min': round(float(np.min(gross_profit_mln)), 1),
                    'max': round(float(np.max(gross_profit_mln)), 1),
                    'q15': round(float(np.quantile(gross_profit_mln, 0.15)), 1),
                    'q5': round(float(np.quantile(gross_profit_mln, 0.05)), 1),
                    'q1': round(float(np.quantile(gross_profit_mln, 0.01)), 1)
                     },
                    'xtra_cliam_counts': xtra_claim_counts,
                    'big_claims_mln_av': round(avg_big_claims_mln, 2),
                    'model_info': model_info,
                    'premium': premium,
                    'rate': rate,
                    'average_si': average_si
                }                 
                 # Комментарий по продукту
                if product_stats['gross_profit']['mean'] < 0:
                    p_comment = 'Проблемы с тарификацией'
                elif product_stats['gross_profit']['q15'] < -20:
                    p_comment = 'С вероятностью 15% получим убыток в 20 млн. руб., требуется пересмотр лимита'
                elif product_stats['gross_profit']['q15'] < -10:
                    p_comment = 'С вероятностью 15% получим убыток в 10 млн. руб., требуется согласование или пересмотр лимита'
                else:
                    p_comment = 'Лимит прошел проверку'

                product_stats['comment'] = p_comment
                all_products_stats[product_name] = product_stats

                portfolio_gross_profit += gross_profit
                portfolio_claim_totals += claim_totals

                progress_bar.progress((idx + 1) / len(products))


            # 3. Вывод результатов
            port_gp_mln = portfolio_gross_profit / conversion_factor
            port_loss_mln = portfolio_claim_totals / conversion_factor

            st.divider()
            st.header("📈 Итоги портфеля")

            col1, col2, col3 = st.columns(3)
            col1.metric("Средний гросспрофит (млн)", f"{np.mean(port_gp_mln):.2f}")
            col2.metric("Средний убыток (млн)", f"{np.mean(port_loss_mln):.2f}")
            col3.metric("Квантиль 0.5% для гросспрофита (млн)", f"{np.quantile(port_gp_mln, 0.005):.2f}")


            # Графики
            st.subheader("Распределение")
            fig, ax = plt.subplots(1, 2, figsize=(14, 5))

            # --- ГРАФИК 1: ГРОССПРОФИТ ---
            sns.histplot(port_gp_mln, bins=50, kde=True, color='green', ax=ax[0])
            ax[0].set_title('Гросспрофит (млн)')

            # Считаем 5% квантиль
            q05_gp = np.quantile(port_gp_mln, 0.05)

            # Рисуем линию квантиля
            ax[0].axvline(q05_gp, color='red', linestyle='--', label=f'5% Quantile: {q05_gp:.1f}')
            ax[0].legend() # Показываем легенду с цифрой

            # --- ГРАФИК 2: УБЫТКИ ---
            sns.histplot(port_loss_mln, bins=50, kde=True, color='orange', ax=ax[1])
            ax[1].set_title('Убытки портфеля (млн)')

            st.pyplot(fig)

            # --- ДЕТАЛИЗАЦИЯ ПО ПРОДУКТАМ (ТРАНСПОНИРОВАННАЯ) ---
            st.subheader("Детализация по продуктам")

            data_results = {}
            data_params = {}

            for pname, stats in all_products_stats.items():
                gp = stats.get('gross_profit', {})
                claims = stats.get('claim_totals', {})
                counts = stats.get('claim_counts', {})
                mi = stats.get('model_info', {})
                cp = mi.get('claim_params', {}) or {}

                prem_val = stats.get('premium', 0)
                rate_val = stats.get('rate', 0)
                si_val = stats.get('average_si', 0)
                avg_big_claims = stats.get('big_claims_mln_av', 0)

                xtra_counts_array = stats.get('xtra_cliam_counts', []) 
                avg_xtra = np.mean(xtra_counts_array) if len(xtra_counts_array) > 0 else 0

                # --- ТАБЛИЦА 1: РЕЗУЛЬТАТЫ ---
                data_results[pname] = {
                    "Комментарий": stats.get('comment', ''),
                    "Гросспрофит (среднее)": gp.get('mean', 0),
                    "Гросспрофит квантиль 15%": gp.get('q15', 0),
                    "Гросспрофит квантиль 1%": gp.get('q1', 0),
                    "Сумма убытков средняя": claims.get('mean', 0),
                    "Сумма убытков квантиль 85%": claims.get('q85', 0),
                    "Среднее кол-во убытков": counts.get('mean', 0),
                    "Среднее кол-во КРУПНЫХ убытков": avg_xtra,
                    "Средняя сумма КРУПНЫХ убытков (млн)": avg_big_claims
                }

                # --- ТАБЛИЦА 2: ПАРАМЕТРЫ ---
                data_params[pname] = {
                    "Распределение (кол-во)": mi.get('nb_distribution', '-'),
                    "Распределение (убыток)": mi.get('claim_model_type', '-'),
                    "Параметры убытка (Mu/Sigma)": f"μ={cp.get('mu', 0)}, σ={cp.get('sigma', 0)}" if cp else "-",
                    "Макс. лимит": f"{mi.get('max_limit', 0):,.0f}" if mi.get('max_limit') else "-",
                    "Премия": f"{prem_val:,.2f}",
                    "Тариф": f"{rate_val:.4f}",
                    "Страховая сумма": f"{si_val:,.2f}"   
                }

            # Создаем DataFrame'ы
            df_results = pd.DataFrame(data_results)
            df_params = pd.DataFrame(data_params)

            # --- СТИЛИЗАЦИЯ ТАБЛИЦЫ РЕЗУЛЬТАТОВ ---
            numeric_rows = [
                "Гросспрофит (среднее)", "Гросспрофит квантиль 15%", "Гросспрофит квантиль 1%",
                "Сумма убытков средняя", "Сумма убытков квантиль 85%", "Среднее кол-во убытков",
                "Среднее кол-во КРУПНЫХ убытков", "Средняя сумма КРУПНЫХ убытков (млн)"
            ]

            def highlight_negative(v):
                if isinstance(v, (int, float)) and v < 0:
                    return 'color: #D32F2F; font-weight: bold;'
                return ''

            def highlight_comment(v):
                if not isinstance(v, str): return ''
                v_lower = v.lower()
                if "проблемы" in v_lower: return 'background-color: #FFCDD2; color: #B71C1C; font-weight: bold;'
                elif "риск" in v_lower or "убыток" in v_lower: return 'background-color: #FFE0B2; color: #E65100; font-weight: bold;'
                elif "прошел" in v_lower or "ok" in v_lower: return 'background-color: #C8E6C9; color: #1B5E20; font-weight: bold;'
                return ''

            st.write("### 📊 Результаты моделирования")
            st.table(
                df_results.style
                .format("{:,.2f}", subset=pd.IndexSlice[["Среднее кол-во КРУПНЫХ убытков", "Средняя сумма КРУПНЫХ убытков (млн)"], :])
                .format("{:,.1f}", subset=pd.IndexSlice[[r for r in numeric_rows if "КРУПНЫХ" not in r], :])
                .applymap(highlight_negative, subset=pd.IndexSlice[["Гросспрофит (среднее)", "Гросспрофит квантиль 15%", "Гросспрофит квантиль 1%"], :])
                .applymap(highlight_comment, subset=pd.IndexSlice["Комментарий", :])
            )

            st.write("### ⚙️ Параметры продуктов")
            st.dataframe(df_params)

            # Скачивание (объединяем обе таблицы в один CSV для удобства, или можно только результаты)
            # Здесь я объединяю их вертикально, чтобы в Excel было всё
            df_full = pd.concat([df_results, df_params])
            csv = df_full.to_csv().encode('utf-8-sig')

            st.download_button(
                label="📥 Скачать полный отчет (CSV)",
                data=csv,
                file_name='portfolio_full_report.csv',
                mime='text/csv',
            )

