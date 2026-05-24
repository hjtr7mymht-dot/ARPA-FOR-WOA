#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
ARPA 航空数据库交互式航线查询工具 v4.0 — 桌面版（tkinter 美化 UI）
数据源：默认 SQLite（arpa_database.db），若不存在则自动回退到 XLSX。

国家代码映射说明：
  Taiwan、Hong Kong、Macao 统一归属 CN。

功能：
  - 出发/到达机场可搜索下拉框
  - 机型按 ICAO 尺寸等级 / 制造商 / 载荷类型联动筛选
  - 10 种排序方式 + 点击列头排序
  - 双击航线查看机型规格详情弹窗
  - CSV 导出（含 emoji 国旗）
  - 专业航空仪表风格 UI 主题（深蓝 / 深灰）
  - 跨平台兼容（Windows / macOS），DPI 自适应
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import sqlite3
import os
import sys
import platform
from pathlib import Path

# ============================================================
# 跨平台适配
# ============================================================
_IS_MAC = sys.platform == "darwin"
_IS_WIN = sys.platform == "win32"

if _IS_MAC:
    _SYSTEM_FONT = "PingFang SC"
    _FONT_SIZE_BASE = 13
    _TTK_THEME = "aqua"
    _TREE_ROW_HEIGHT = 28
else:
    _SYSTEM_FONT = "Microsoft YaHei"
    _FONT_SIZE_BASE = 10
    _TTK_THEME = "clam"
    _TREE_ROW_HEIGHT = 28

# DPI 感知（Windows）
if _IS_WIN:
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

# ============================================================
# 全局配置
# ============================================================
# PyInstaller 打包兼容：frozen 时数据文件在 sys._MEIPASS
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys._MEIPASS)
else:
    BASE_DIR = Path(__file__).resolve().parent
DB_FILE_SQLITE = BASE_DIR / "arpa_database.db"
DB_FILE_XLSX = BASE_DIR / "ARPA_Full_Database_CN.xlsx"
SHEET_SPEC = "飞机规格数据"
SHEET_ROUTE = "航线数据"

SORT_OPTIONS = {
    "预测利润（降序）": ("预测利润", False),
    "预测利润（升序）": ("预测利润", True),
    "净往返利润（降序）": ("净往返利润", False),
    "净往返利润（升序）": ("净往返利润", True),
    "距离（降序）": ("距离", False),
    "距离（升序）": ("距离", True),
    "往返时间（降序）": ("往返时间", False),
    "往返时间（升序）": ("往返时间", True),
    "每小时净利润（降序）": ("每小时净利润", False),
    "每小时净利润（升序）": ("每小时净利润", True),
}

DISPLAY_COLUMNS = {
    "出发": "出发",
    "到达": "到达",
    "国家_显示": "国家",
    "机场": "机场",
    "机型": "机型",
    "距离": "距离(NM)",
    "往返时间_str": "往返时间",
    "座椅配置": "座椅配置",
    "预测利润": "预测利润",
    "净往返利润": "净往返利润",
    "每小时净利润": "每小时净利润",
    "平均往返利润": "平均往返利润",
}

CSV_COLUMNS = {
    "出发": "出发",
    "到达": "到达",
    "国家_emoji": "国家",
    "机场": "机场",
    "机型": "机型",
    "距离": "距离(NM)",
    "往返时间_str": "往返时间",
    "座椅配置": "座椅配置",
    "预测利润": "预测利润",
    "净往返利润": "净往返利润",
    "每小时净利润": "每小时净利润",
    "平均往返利润": "平均往返利润",
}

# ---- 主题配色："Midnight Flight Deck" 午夜驾驶舱暗色主题 ----
# 设计原则：统一冷蓝灰基调，3 层深度递进（深→浅），航空蓝点缀。
# 深度层级：状态栏(-2) < 根背景(-1) < 卡片(0) < 输入区(+1)
COLORS = {
    "bg_primary":      "#0e1624",   # 根窗口背景 (深海军蓝基底)
    "bg_secondary":     "#152238",   # 卡片/面板背景 (微提亮，第一层浮起)
    "bg_tertiary":      "#1d3350",   # 输入区/表头背景 (再提亮，第二层浮起)
    "fg_primary":       "#cdcddc",   # 主文字 (柔白，高可读性)
    "fg_secondary":     "#879bb5",   # 次要文字/标签 (灰蓝，安静克制)
    "fg_highlight":     "#5599f0",   # 标题/高亮/卡片标题 (航空蓝)
    "fg_success":       "#40c98a",   # 成功/数据计数 (薄荷绿)
    "fg_warning":       "#e8a84c",   # 警告/空结果 (暖琥珀，唯一暖色点缀)
    "accent":           "#5599f0",   # 按钮/强调交互 (航空蓝)
    "accent_hover":     "#74b0f6",   # 按钮悬停 (略亮航空蓝)
    "border":           "#253d55",   # 边框/分隔线 (介于卡片和输入之间)
    "row_even":         "#111d2c",   # 表格偶数行 (微妙交替，低于卡片)
    "row_odd":          "#152238",   # 表格奇数行 (等同卡片色)
    "row_selected":     "#1b3459",   # 表格选中行 (蓝色浸润，区分度高)
    "scrollbar_bg":     "#152238",   # 滚动条轨道 (等同卡片)
    "scrollbar_fg":     "#354d6e",   # 滚动条滑块 (可见但不突兀)
    "statusbar_bg":     "#070e17",   # 状态栏背景 (最深锚点，收束底部)
    "statusbar_fg":     "#5b626a",   # 状态栏文字 (等同次要文字)
}


def country_label(country_name, use_emoji=False):
    """生成带国旗的标签：
       use_emoji=False → [CN] China (GUI 使用)
       use_emoji=True  → flag_emoji China (CSV 导出使用)
    """
    if pd.isna(country_name):
        return ""
    name = str(country_name).strip()
    iso = _COUNTRY_ISO.get(name, "??")
    if use_emoji:
        try:
            flag = "".join(chr(0x1F1E6 + ord(c) - ord("A")) for c in iso)
            return f"{flag} {name}"
        except Exception:
            return f"[{iso}] {name}"
    else:
        return f"[{iso}] {name}"


# ============================================================
# 国旗映射（ISO 3166-1 alpha-2）
# Taiwan、Hong Kong、Macao 统一归属 CN
# ============================================================
_COUNTRY_ISO = {
    "Albania": "AL", "Algeria": "DZ", "Angola": "AO", "Anguilla": "AI",
    "Antigua and Barbuda": "AG", "Argentina": "AR", "Armenia": "AM", "Aruba": "AW",
    "Australia": "AU", "Austria": "AT", "Azerbaijan": "AZ",
    "Bahamas": "BS", "Bahrain": "BH", "Bangladesh": "BD", "Barbados": "BB",
    "Belarus": "BY", "Belgium": "BE", "Belize": "BZ", "Benin": "BJ", "Bermuda": "BM",
    "Bhutan": "BT", "Bolivia": "BO", "Bosnia and Herzegovina": "BA", "Brazil": "BR",
    "British Virgin Islands": "VG", "Brunei Darussalam": "BN", "Bulgaria": "BG",
    "Burkina Faso": "BF", "Burundi": "BI",
    "Cambodia": "KH", "Cameroon": "CM", "Canada": "CA", "Cape Verde": "CV",
    "Cayman Islands": "KY", "Chad": "TD", "Chile": "CL", "China": "CN",
    "Colombia": "CO", "Congo": "CG", "Costa Rica": "CR", "Cote d'Ivoire": "CI",
    "Croatia": "HR", "Cuba": "CU", "Cyprus": "CY", "Czech Republic": "CZ",
    "Democratic Republic of the Congo": "CD", "Denmark": "DK", "Djibouti": "DJ",
    "Dominica": "DM", "Dominican Republic": "DO",
    "Ecuador": "EC", "Egypt": "EG", "El Salvador": "SV", "Eritrea": "ER",
    "Estonia": "EE", "Ethiopia": "ET",
    "Faroe Islands": "FO", "Fiji": "FJ", "Finland": "FI", "France": "FR",
    "French Polynesia": "PF",
    "Gabon": "GA", "Gambia": "GM", "Georgia": "GE", "Germany": "DE", "Ghana": "GH",
    "Gibraltar": "GI", "Greece": "GR", "Greenland": "GL", "Guadeloupe": "GP",
    "Guatemala": "GT", "Guinea": "GN",
    "Haiti": "HT", "Honduras": "HN", "Hong Kong": "CN", "Hungary": "HU",
    "Iceland": "IS", "India": "IN", "Indonesia": "ID", "Iran": "IR", "Iraq": "IQ",
    "Ireland": "IE", "Isle of Man": "IM", "Israel": "IL", "Italy": "IT",
    "Jamaica": "JM", "Japan": "JP", "Jersey": "JE", "Jordan": "JO",
    "Kazakhstan": "KZ", "Kenya": "KE", "Kosovo": "XK", "Kuwait": "KW",
    "Laos": "LA", "Latvia": "LV", "Lebanon": "LB", "Liberia": "LR", "Libya": "LY",
    "Lithuania": "LT", "Luxembourg": "LU",
    "Macao": "CN", "Madagascar": "MG", "Malawi": "MW", "Malaysia": "MY",
    "Maldives": "MV", "Mali": "ML", "Malta": "MT", "Martinique": "MQ",
    "Mauritania": "MR", "Mauritius": "MU", "Mexico": "MX", "Moldova": "MD",
    "Mongolia": "MN", "Montenegro": "ME", "Morocco": "MA", "Mozambique": "MZ",
    "Myanmar": "MM",
    "Namibia": "NA", "Nepal": "NP", "Netherlands": "NL", "New Caledonia": "NC",
    "New Zealand": "NZ", "Nicaragua": "NI", "Niger": "NE", "Nigeria": "NG",
    "North Macedonia": "MK", "Northern Mariana Islands": "MP", "Norway": "NO",
    "Oman": "OM",
    "Pakistan": "PK", "Palau": "PW", "Panama": "PA", "Papua New Guinea": "PG",
    "Paraguay": "PY", "Peru": "PE", "Philippines": "PH", "Poland": "PL",
    "Portugal": "PT", "Puerto Rico": "PR",
    "Qatar": "QA",
    "Reunion": "RE", "Romania": "RO", "Russia": "RU", "Rwanda": "RW",
    "Saint Kitts and Nevis": "KN", "Saint Lucia": "LC",
    "Saint Vincent and the Grenadines": "VC", "Saudi Arabia": "SA",
    "Senegal": "SN", "Serbia": "RS", "Seychelles": "SC", "Sierra Leone": "SL",
    "Singapore": "SG", "Sint Maarten": "SX", "Slovakia": "SK", "Slovenia": "SI",
    "Somalia": "SO", "South Africa": "ZA", "South Korea": "KR",
    "South Sudan": "SS", "Spain": "ES", "Sri Lanka": "LK", "Sudan": "SD",
    "Suriname": "SR", "Sweden": "SE", "Switzerland": "CH", "Syria": "SY",
    "Taiwan": "CN", "Tanzania": "TZ", "Thailand": "TH", "Togo": "TG",
    "Tonga": "TO", "Trinidad and Tobago": "TT", "Tunisia": "TN", "Turkey": "TR",
    "Turkmenistan": "TM", "Turks and Caicos Islands": "TC",
    "U.S. Virgin Islands": "VI", "USA": "US", "Uganda": "UG", "Ukraine": "UA",
    "United Arab Emirates": "AE", "United Kingdom": "GB", "Uruguay": "UY",
    "Uzbekistan": "UZ",
    "Vanuatu": "VU", "Venezuela": "VE", "Vietnam": "VN",
    "Zambia": "ZM", "Zimbabwe": "ZW",
}


# ============================================================
# 数据加载
# ============================================================
def detect_data_source():
    """自动检测数据源：优先 SQLite，不存在则回退 XLSX。"""
    if DB_FILE_SQLITE.exists():
        return "sqlite", DB_FILE_SQLITE
    elif DB_FILE_XLSX.exists():
        return "xlsx", DB_FILE_XLSX
    else:
        raise FileNotFoundError(
            f"未找到数据库文件。预期路径：\n"
            f"  SQLite: {DB_FILE_SQLITE}\n"
            f"  XLSX:   {DB_FILE_XLSX}"
        )


def load_database(source_type, source_path):
    """加载数据库，支持 xlsx 和 SQLite 两种数据源。"""

    if source_type == "sqlite":
        conn = sqlite3.connect(str(source_path))

        spec_df = pd.read_sql_query(
            "SELECT icao_code AS \"ICAO代码（修正）\", manufacturer AS \"制造商\", "
            "aircraft_name AS \"飞机名称\", icao_size_class AS \"ICAO尺寸等级\", "
            "load_type AS \"载荷类型\", generation AS \"代数\", aircrew AS \"机组配置\", "
            "min_seats AS \"最少座位数\", max_seats AS \"最多座位数\", "
            "cargo_capacity_kg AS \"货舱容量(kg)\", fuel_kg AS \"燃油量(kg)\", "
            "mtow_kg AS \"最大起飞重量(kg)\", unlock_price_gold AS \"解锁价格(金币飞机)\", "
            "unit_price_wollars AS \"单价(Wollars)\", small_check_wollars AS \"小检费用(Wollars)\", "
            "large_check_wollars AS \"大检费用(Wollars)\", deal_manager_silver AS \"交易经理(银币飞机)\", "
            "max_handling_crew AS \"最大地勤人数\", handling_time AS \"地勤时间\", "
            "ramp_agent_cost_wollars AS \"停机坪代理费用(Wollars)\", "
            "min_player_range_nm AS \"玩家最小航程(NM)\", max_player_range_nm AS \"玩家最大航程(NM)\", "
            "actual_max_player_range_nm AS \"实际玩家最大航程(NM)\", "
            "default_max_range_nm AS \"默认最大航程(NM)\", takeoff_distance_m AS \"起飞距离(m)\", "
            "landing_type AS \"着陆类型\", approach_speed_knots AS \"进近速度(节)\", "
            "cruise_speed_knots AS \"巡航速度(节)\", max_contract_distance_nm AS \"最大合同距离(NM)\", "
            "category_distance_nm AS \"类别距离(NM)\", estimated_min_sp AS \"预估最小SP\", "
            "estimated_max_sp AS \"预估最大SP\", "
            "level_1 AS \"等级1\", level_2 AS \"等级2\", level_3 AS \"等级3\", "
            "level_4 AS \"等级4\", level_5 AS \"等级5\", level_6 AS \"等级6\", "
            "level_7 AS \"等级7\", level_8 AS \"等级8\", level_9 AS \"等级9\", level_10 AS \"等级10\", "
            "size_order AS \"尺寸排序\", data_source AS \"数据来源\" "
            "FROM aircraft_specs",
            conn, dtype=str
        )

        route_df = pd.read_sql_query(
            "SELECT status AS \"状态\", departure AS \"出发\", arrival AS \"到达\", "
            "airport AS \"机场\", country AS \"国家\", distance AS \"距离\", "
            "round_trip_time AS \"往返时间\", economy AS \"经济舱\", business AS \"商务舱\", "
            "first_class AS \"头等舱\", predicted_profit AS \"预测利润\", "
            "adjusted_round_trip_profit AS \"调整后往返利润\", "
            "adjusted_net_round_trip_profit AS \"调整后净往返利润\", "
            "hourly_net_profit AS \"每小时净利润\", "
            "profit_1 AS \"利润1\", profit_2 AS \"利润2\", profit_3 AS \"利润3\", profit_4 AS \"利润4\", "
            "avg_round_trip_profit AS \"平均往返利润\", net_round_trip_profit AS \"净往返利润\", "
            "route_code AS \"航线代码\", sort_code AS \"排序代码\", "
            "destination_code AS \"目的地代码\", aircraft_icao AS \"机型\", "
            "source_file AS \"来源文件\", cargo AS \"货舱\" "
            "FROM routes",
            conn, dtype=str
        )
        conn.close()
        return spec_df, route_df

    # xlsx 模式
    spec_df = pd.read_excel(source_path, sheet_name=SHEET_SPEC, dtype=str)
    route_df = pd.read_excel(source_path, sheet_name=SHEET_ROUTE, dtype=str)
    return spec_df, route_df


# ============================================================
# 可搜索下拉框组件
# ============================================================
class SearchableCombobox(ttk.Combobox):
    """支持输入搜索过滤的下拉框。"""

    def __init__(self, parent, values, default_value="", width=30, **kwargs):
        self._all_values = list(values)
        self._default = default_value
        kw = kwargs.copy()
        kw.setdefault("width", width)
        super().__init__(parent, values=self._all_values, **kw)
        self.set(default_value)
        self.bind("<KeyRelease>", self._on_key)
        self.bind("<<ComboboxSelected>>", self._on_select)

    def _on_key(self, event):
        if event.keysym in ("Up", "Down", "Left", "Right", "Return", "Tab"):
            return
        typed = self.get().lower()
        if typed == "":
            self["values"] = self._all_values
        else:
            filtered = [v for v in self._all_values if typed in v.lower()]
            self["values"] = filtered

    def _on_select(self, event):
        pass

    def update_values(self, new_values):
        self._all_values = list(new_values)
        self["values"] = self._all_values

    def reset(self):
        self._all_values = sorted(self._all_values)
        self["values"] = self._all_values
        self.set(self._default)


# ============================================================
# 机型规格详情弹窗
# ============================================================
class SpecDetailWindow(tk.Toplevel):
    def __init__(self, parent, spec_row):
        super().__init__(parent)
        self.title(f"机型规格 - {spec_row.get('飞机名称', spec_row.get('ICAO代码（修正）', ''))}")
        self.geometry("900x600")
        self.resizable(True, True)
        self.configure(bg=COLORS["bg_primary"])

        main_frame = tk.Frame(self, bg=COLORS["bg_primary"])
        main_frame.pack(fill="both", expand=True, padx=10, pady=10)

        canvas = tk.Canvas(main_frame, bg=COLORS["bg_primary"],
                           highlightthickness=0,
                           highlightbackground=COLORS["bg_primary"])
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=canvas.yview)
        scroll_frame = tk.Frame(canvas, bg=COLORS["bg_primary"])
        scroll_frame.bind("<Configure>",
                          lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        sections = {
            "基本信息": ["ICAO代码（修正）", "制造商", "飞机名称", "ICAO尺寸等级", "载荷类型", "代数", "机组配置"],
            "运力参数": ["最少座位数", "最多座位数", "货舱容量(kg)", "燃油量(kg)", "最大起飞重量(kg)"],
            "成本信息": ["解锁价格(金币飞机)", "单价(Wollars)", "小检费用(Wollars)", "大检费用(Wollars)",
                       "交易经理(银币飞机)", "最大地勤人数", "地勤时间", "停机坪代理费用(Wollars)"],
            "性能参数": ["玩家最小航程(NM)", "玩家最大航程(NM)", "实际玩家最大航程(NM)", "默认最大航程(NM)",
                       "起飞距离(m)", "着陆类型", "进近速度(节)", "巡航速度(节)", "最大合同距离(NM)", "类别距离(NM)"],
            "收益预估": ["预估最小SP", "预估最大SP"],
            "等级配置": [f"等级{i}" for i in range(1, 11)],
            "其他": ["尺寸排序", "数据来源"],
        }

        row_idx = 0
        for section_name, fields in sections.items():
            tk.Label(scroll_frame, text=section_name,
                     font=(_SYSTEM_FONT, _FONT_SIZE_BASE + 1, "bold"),
                     fg=COLORS["fg_highlight"], bg=COLORS["bg_primary"]).grid(
                row=row_idx, column=0, columnspan=4, sticky="w", pady=(12, 4))
            row_idx += 1

            sep = tk.Frame(scroll_frame, height=1, bg=COLORS["border"])
            sep.grid(row=row_idx, column=0, columnspan=4, sticky="ew", pady=2)
            row_idx += 1

            for i, field in enumerate(fields):
                val = spec_row.get(field, "")
                if pd.isna(val):
                    val = ""
                col = (i % 2) * 2
                r = row_idx + i // 2
                tk.Label(scroll_frame, text=f"{field}:",
                         font=(_SYSTEM_FONT, _FONT_SIZE_BASE, "bold"),
                         fg=COLORS["fg_secondary"], bg=COLORS["bg_primary"]).grid(
                    row=r, column=col, sticky="e", padx=(5, 4), pady=2)
                tk.Label(scroll_frame, text=str(val), wraplength=380,
                         fg=COLORS["fg_primary"], bg=COLORS["bg_primary"],
                         justify="left").grid(
                    row=r, column=col + 1, sticky="w", padx=(2, 15), pady=2)

            row_idx += (len(fields) + 1) // 2

        btn_frame = tk.Frame(scroll_frame, bg=COLORS["bg_primary"])
        btn_frame.grid(row=row_idx, column=0, columnspan=4, pady=18)
        close_btn = tk.Button(btn_frame, text="关闭", command=self.destroy,
                              bg=COLORS["accent"], fg="#ffffff",
                              activebackground=COLORS["accent_hover"],
                              activeforeground="#ffffff",
                              font=(_SYSTEM_FONT, _FONT_SIZE_BASE),
                              relief="flat", padx=24, pady=6,
                              cursor="hand2", borderwidth=0)
        close_btn.pack()


# ============================================================
# 主题管理器
# ============================================================
class ThemeManager:
    """跨平台现代化主题配置。"""

    @staticmethod
    def apply(root):
        style = ttk.Style(root)

        # 检测可用主题
        available = style.theme_names()
        target = _TTK_THEME if _TTK_THEME in available else "default"
        style.theme_use(target)

        # ---- 全局默认 ----
        style.configure(".", font=(_SYSTEM_FONT, _FONT_SIZE_BASE))

        # ---- LabelFrame（卡片） ----
        style.configure("Card.TLabelframe",
                        background=COLORS["bg_secondary"],
                        relief="flat",
                        borderwidth=0)
        style.configure("Card.TLabelframe.Label",
                        font=(_SYSTEM_FONT, _FONT_SIZE_BASE + 1, "bold"),
                        foreground=COLORS["fg_highlight"],
                        background=COLORS["bg_secondary"])

        # ---- 标签 ----
        style.configure("TLabel",
                        background=COLORS["bg_primary"],
                        foreground=COLORS["fg_primary"])
        style.configure("Hint.TLabel",
                        foreground=COLORS["fg_secondary"],
                        font=(_SYSTEM_FONT, _FONT_SIZE_BASE - 1))
        style.configure("Status.TLabel",
                        foreground=COLORS["statusbar_fg"],
                        background=COLORS["statusbar_bg"])

        # ---- 按钮 ----
        style.configure("Action.TButton",
                        font=(_SYSTEM_FONT, _FONT_SIZE_BASE, "bold"),
                        padding=(14, 5))
        style.map("Action.TButton",
                  background=[("active", COLORS["accent_hover"]),
                              ("!disabled", COLORS["accent"])],
                  foreground=[("!disabled", "#ffffff")])

        # ---- 输入框 ----
        style.configure("TEntry",
                        fieldbackground=COLORS["bg_tertiary"],
                        foreground=COLORS["fg_primary"],
                        borderwidth=1,
                        relief="flat")
        style.map("TEntry",
                  fieldbackground=[("readonly", COLORS["bg_tertiary"]),
                                   ("disabled", COLORS["bg_secondary"]),
                                   ("focus", COLORS["bg_tertiary"])])

        # ---- 下拉框 ----
        style.configure("TCombobox",
                        fieldbackground=COLORS["bg_tertiary"],
                        background=COLORS["bg_tertiary"],
                        foreground=COLORS["fg_primary"],
                        arrowcolor=COLORS["fg_secondary"],
                        arrowsize=14,
                        borderwidth=1,
                        relief="flat",
                        selectbackground=COLORS["row_selected"],
                        selectforeground=COLORS["fg_primary"])
        style.map("TCombobox",
                  fieldbackground=[("readonly", COLORS["bg_tertiary"]),
                                   ("disabled", COLORS["bg_secondary"]),
                                   ("focus", COLORS["bg_tertiary"])],
                  background=[("readonly", COLORS["bg_tertiary"]),
                              ("active", COLORS["bg_tertiary"])],
                  foreground=[("readonly", COLORS["fg_primary"])])

        # ---- Treeview（表格） ----
        style.configure("Treeview",
                        background=COLORS["bg_secondary"],
                        foreground=COLORS["fg_primary"],
                        fieldbackground=COLORS["bg_secondary"],
                        borderwidth=0,
                        rowheight=_TREE_ROW_HEIGHT)
        style.configure("Treeview.Heading",
                        font=(_SYSTEM_FONT, _FONT_SIZE_BASE, "bold"),
                        background=COLORS["bg_tertiary"],
                        foreground=COLORS["fg_highlight"],
                        relief="flat",
                        borderwidth=1,
                        padding=(6, 4))
        style.map("Treeview.Heading",
                  background=[("active", COLORS["border"])])
        style.map("Treeview",
                  background=[("selected", COLORS["row_selected"])],
                  foreground=[("selected", COLORS["fg_primary"])])

        # ---- Scrollbar ----
        style.configure("TScrollbar",
                        background=COLORS["scrollbar_bg"],
                        troughcolor=COLORS["bg_secondary"],
                        arrowcolor=COLORS["scrollbar_fg"],
                        borderwidth=0)
        style.map("TScrollbar",
                  background=[("active", COLORS["scrollbar_fg"])])

        # ---- 根窗口背景 ----
        root.configure(bg=COLORS["bg_primary"])

        return style


# ============================================================
# 主应用
# ============================================================
class ARPARouteFinder(tk.Tk):
    def __init__(self):
        super().__init__()

        # ---------- 数据源检测 ----------
        self._show_status("正在检测数据源...")
        try:
            self.source_type, self.source_path = detect_data_source()
        except Exception as e:
            self.withdraw()
            messagebox.showerror("启动失败", str(e))
            sys.exit(1)

        self.title("ARPA 航空数据库 — 航线查询工具 v4.0")
        self.geometry("1350x850")
        self.minsize(1050, 650)

        # ---------- 应用主题 ----------
        self.style = ThemeManager.apply(self)

        # ---------- 加载数据 ----------
        self._show_status("正在加载数据库...")
        try:
            self.spec_df, self.route_df = load_database(self.source_type, self.source_path)
        except Exception as e:
            messagebox.showerror("加载失败", f"数据库加载失败：{e}")
            sys.exit(1)

        self._prepare_data()
        self._build_ui()
        self._update_status()

    # ---------- 数据准备 ----------
    def _build_aircraft_meta(self):
        """建立机型元数据：ICAO → {制造商, 尺寸等级, 载荷类型, 名称}。"""
        meta = {}
        for _, row in self.spec_df.iterrows():
            icao = row.get("ICAO代码（修正）", "")
            if pd.isna(icao):
                continue
            icao = str(icao).strip()
            meta[icao] = {
                "manufacturer": str(row.get("制造商", "")).strip(),
                "size_class": str(row.get("ICAO尺寸等级", "")).strip(),
                "payload_type": str(row.get("载荷类型", "")).strip(),
                "name": str(row.get("飞机名称", "")).strip(),
            }
        return meta

    def _prepare_data(self):
        self.route_df["往返时间_str"] = self.route_df["往返时间"].astype(str)
        self.route_df["经济舱"] = pd.to_numeric(self.route_df["经济舱"], errors="coerce").fillna(0).astype(int)
        self.route_df["商务舱"] = pd.to_numeric(self.route_df["商务舱"], errors="coerce").fillna(0).astype(int)
        self.route_df["头等舱"] = pd.to_numeric(self.route_df["头等舱"], errors="coerce").fillna(0).astype(int)

        self.route_df["座椅配置"] = self.route_df.apply(
            lambda r: f"{int(r['经济舱'])}E/{int(r['商务舱'])}B/{int(r['头等舱'])}F", axis=1
        )

        for col in ["预测利润", "净往返利润", "每小时净利润", "平均往返利润"]:
            self.route_df[col] = pd.to_numeric(self.route_df[col], errors="coerce")

        self.route_df["国家_显示"] = self.route_df["国家"].apply(lambda x: country_label(x, use_emoji=False))
        self.route_df["国家_显示"] = self.route_df["国家_显示"].fillna("")
        self.route_df["国家_emoji"] = self.route_df["国家"].apply(lambda x: country_label(x, use_emoji=True))
        self.route_df["国家_emoji"] = self.route_df["国家_emoji"].fillna("")

        self.aircraft_meta = self._build_aircraft_meta()

        self.all_icaos = sorted(self.route_df["机型"].dropna().unique().tolist())
        self.manufacturers = sorted(set(
            self.aircraft_meta.get(icao, {}).get("manufacturer", "")
            for icao in self.all_icaos if self.aircraft_meta.get(icao, {}).get("manufacturer", "")
        ))
        self.size_classes = sorted(set(
            self.aircraft_meta.get(icao, {}).get("size_class", "")
            for icao in self.all_icaos if self.aircraft_meta.get(icao, {}).get("size_class", "")
        ))

        self.departure_list = sorted(self.route_df["出发"].dropna().unique().tolist())
        self.arrival_list = sorted(self.route_df["到达"].dropna().unique().tolist())

        self._build_aircraft_display_list()

    def _build_aircraft_display_list(self, mfr_filter=None, size_filter=None, payload_filter=None):
        """构建带分类标注的机型列表。"""
        result = []
        _MILITARY_ICAOS = {"C17", "C30J"}

        for icao in self.all_icaos:
            meta = self.aircraft_meta.get(icao, {})
            mfr = meta.get("manufacturer", "?")
            sz = meta.get("size_class", "?")
            name = meta.get("name", "")
            pt = meta.get("payload_type", "")

            if mfr_filter and mfr != mfr_filter:
                continue
            if size_filter and sz != size_filter:
                continue

            if icao in _MILITARY_ICAOS:
                cat = "军用"
                payload_label = "军用"
            elif pt == "客运":
                cat = "客机"
                payload_label = "客机"
            elif pt == "货运":
                cat = "货机"
                payload_label = "货机"
            else:
                cat = "未知"
                payload_label = "?"

            if payload_filter and payload_filter != "全部":
                if cat != payload_filter:
                    continue

            if name:
                label = f"{icao}  ({name})  [{mfr}-{sz}]  [{payload_label}]"
            else:
                label = f"{icao}  [{mfr}-{sz}]  [{payload_label}]"
            result.append(label)

        self._current_aircraft_display = sorted(result)
        return self._current_aircraft_display

    def _get_icao_from_label(self, label):
        return label.split()[0].strip()

    def _show_status(self, msg):
        if hasattr(self, "status_var"):
            self.status_var.set(msg)
        print(msg)

    def _update_status(self):
        source_label = "SQLite" if self.source_type == "sqlite" else "XLSX"
        msg = (f"数据源: {source_label}  |  "
               f"{len(self.route_df):,} 条航线  |  "
               f"{len(self.spec_df):,} 种机型  |  "
               f"{len(self.manufacturers)} 家制造商  |  "
               f"尺寸等级 A-G  |  就绪")
        self._show_status(msg)

    # ---------- UI 构建 ----------
    def _create_card(self, parent, title, **pack_kw):
        """创建统一样式的卡片容器。"""
        card = ttk.LabelFrame(parent, text=title, style="Card.TLabelframe", padding=10)
        # 内部 frame 继承卡片背景色
        inner = tk.Frame(card, bg=COLORS["bg_secondary"])
        inner.pack(fill="both", expand=True)
        card.pack(**pack_kw)
        return card, inner

    def _build_ui(self):
        # ---- 标题栏 ----
        title_frame = tk.Frame(self, bg=COLORS["bg_primary"], height=36)
        title_frame.pack(fill="x", padx=14, pady=(10, 0))
        title_frame.pack_propagate(False)

        tk.Label(title_frame,
                 text="ARPA 航空数据库 — 航线查询工具",
                 font=(_SYSTEM_FONT, _FONT_SIZE_BASE + 3, "bold"),
                 fg=COLORS["fg_highlight"], bg=COLORS["bg_primary"]).pack(side="left")

        self.source_badge = tk.Label(title_frame,
                                     text=f"  {self.source_type.upper()}  ",
                                     font=(_SYSTEM_FONT, _FONT_SIZE_BASE - 1, "bold"),
                                     fg=COLORS["fg_success"] if self.source_type == "sqlite" else COLORS["fg_warning"],
                                     bg=COLORS["bg_tertiary"],
                                     padx=8, pady=1)
        self.source_badge.pack(side="right")

        link_label = tk.Label(title_frame,
                              text="  hjtr7mymht-dot.github.io  ",
                              font=(_SYSTEM_FONT, _FONT_SIZE_BASE - 1),
                              fg=COLORS["fg_secondary"],
                              bg=COLORS["bg_primary"],
                              cursor="hand2")
        link_label.pack(side="right", padx=4)
        link_label.bind("<Button-1>", lambda e: os.startfile("https://hjtr7mymht-dot.github.io/"))

        # ---- 筛选卡片 ----
        filter_card, filter_inner = self._create_card(
            self, " 筛选条件 ",
            fill="x", padx=10, pady=(8, 0))

        # 第 1 行：尺寸等级 + 制造商 + 载荷类型（机型分组筛选）
        row_meta = tk.Frame(filter_inner, bg=COLORS["bg_secondary"])
        row_meta.pack(fill="x", pady=(2, 4))

        self._make_filter_row(row_meta, "ICAO 尺寸等级:", 14,
                              self._make_combo(row_meta, "size_class", ["全部"] + self.size_classes, 6,
                                               self._on_meta_filter_changed))
        self._make_filter_row(row_meta, "制造商:", 8,
                              self._make_combo(row_meta, "manufacturer", ["全部"] + self.manufacturers, 16,
                                               self._on_meta_filter_changed))
        self._make_filter_row(row_meta, "载荷类型:", 10,
                              self._make_combo(row_meta, "payload", ["全部", "客机", "货机", "军用"], 6,
                                               self._on_meta_filter_changed))

        tk.Label(row_meta, text="( 联动过滤机型列表 )",
                 font=(_SYSTEM_FONT, _FONT_SIZE_BASE - 1),
                 fg=COLORS["fg_secondary"],
                 bg=COLORS["bg_secondary"]).pack(side="left", padx=(10, 0))

        # 第 2 行：出发 / 到达 / 机型
        row_filter = tk.Frame(filter_inner, bg=COLORS["bg_secondary"])
        row_filter.pack(fill="x", pady=2)

        self._make_filter_row(row_filter, "出发机场:", 12,
                              self._make_search_combo(row_filter, "departure", self.departure_list, 9))
        self._make_filter_row(row_filter, "到达机场:", 12,
                              self._make_search_combo(row_filter, "arrival", self.arrival_list, 9))
        self._make_filter_row(row_filter, "机型:", 8,
                              self._make_search_combo(row_filter, "aircraft",
                                                      self._build_aircraft_display_list(), 20))

        # 第 3 行：排序 + 操作按钮
        row_actions = tk.Frame(filter_inner, bg=COLORS["bg_secondary"])
        row_actions.pack(fill="x", pady=(6, 2))

        self._make_filter_row(row_actions, "排序方式:", 12,
                              self._make_combo(row_actions, "sort", list(SORT_OPTIONS.keys()), 22))
        self.sort_var.set("预测利润（降序）")

        self.btn_search = self._make_button(row_actions, " 查询 ", self._on_search)
        self.btn_export = self._make_button(row_actions, " 导出 CSV ", self._on_export)
        self.btn_clear = self._make_button(row_actions, " 清空 ", self._on_clear)

        self.result_label = tk.Label(row_actions, text="",
                                     font=(_SYSTEM_FONT, _FONT_SIZE_BASE),
                                     fg=COLORS["fg_success"],
                                     bg=COLORS["bg_secondary"])
        self.result_label.pack(side="right", padx=10)

        # ---- 表格卡片 ----
        table_card, table_inner = self._create_card(
            self, " 航线结果 ",
            fill="both", expand=True, padx=10, pady=8)
        table_inner.grid_rowconfigure(0, weight=1)
        table_inner.grid_columnconfigure(0, weight=1)

        columns = list(DISPLAY_COLUMNS.keys())
        self.tree = ttk.Treeview(table_inner, columns=columns, show="headings",
                                 selectmode="browse", height=22)

        for col_key in columns:
            title = DISPLAY_COLUMNS[col_key]
            self.tree.heading(col_key, text=title,
                              command=lambda c=col_key: self._on_header_click(c))
            if col_key in ("出发", "到达", "机型"):
                self.tree.column(col_key, width=75, anchor="center")
            elif col_key in ("距离", "往返时间"):
                self.tree.column(col_key, width=90, anchor="center")
            elif col_key == "国家_显示":
                self.tree.column(col_key, width=180, anchor="w")
            elif col_key == "机场":
                self.tree.column(col_key, width=160, anchor="w")
            elif col_key in ("座椅配置",):
                self.tree.column(col_key, width=115, anchor="center")
            else:
                self.tree.column(col_key, width=105, anchor="center")

        # 表格交替行颜色标签
        self.tree.tag_configure("evenrow", background=COLORS["row_even"])
        self.tree.tag_configure("oddrow", background=COLORS["row_odd"])

        scrollbar_y = ttk.Scrollbar(table_inner, orient="vertical", command=self.tree.yview)
        scrollbar_x = ttk.Scrollbar(table_inner, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=scrollbar_y.set, xscrollcommand=scrollbar_x.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar_y.grid(row=0, column=1, sticky="ns")
        scrollbar_x.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<Double-1>", self._on_row_double_click)

        # ---- 状态栏 ----
        status_frame = tk.Frame(self, bg=COLORS["statusbar_bg"], height=28)
        status_frame.pack(side="bottom", fill="x")
        status_frame.pack_propagate(False)

        self.status_var = tk.StringVar(value="就绪")
        self.status_label = tk.Label(status_frame,
                                     textvariable=self.status_var,
                                     font=(_SYSTEM_FONT, _FONT_SIZE_BASE - 1),
                                     fg=COLORS["statusbar_fg"],
                                     bg=COLORS["statusbar_bg"],
                                     anchor="w",
                                     padx=12)
        self.status_label.pack(side="left", fill="x", expand=True)

        # 排序状态
        self.sort_column = None
        self.sort_ascending = True
        self.current_result = None

    def _make_filter_row(self, parent, label_text, label_width, widget):
        """创建筛选行中的标签+控件组合。"""
        tk.Label(parent,
                 text=label_text,
                 font=(_SYSTEM_FONT, _FONT_SIZE_BASE),
                 fg=COLORS["fg_secondary"],
                 bg=COLORS["bg_secondary"],
                 width=label_width,
                 anchor="e").pack(side="left", padx=(4, 2))
        widget.pack(side="left", padx=(0, 4))

    def _make_combo(self, parent, attr_name, values, width, callback=None):
        """创建只读下拉框。"""
        var = tk.StringVar(value="全部")
        setattr(self, f"{attr_name}_var", var)
        cmb = ttk.Combobox(parent, textvariable=var, values=values,
                           state="readonly", width=width)
        if callback:
            cmb.bind("<<ComboboxSelected>>", callback)
        setattr(self, f"cmb_{attr_name}", cmb)
        return cmb

    def _make_search_combo(self, parent, attr_name, values, width):
        """创建可搜索下拉框。"""
        cmb = SearchableCombobox(parent, values, "全部", width=width)
        setattr(self, f"cmb_{attr_name}", cmb)
        return cmb

    def _make_button(self, parent, text, command):
        """创建统一样式的操作按钮（含悬停效果）。"""
        btn = tk.Button(parent, text=text, command=command,
                        bg=COLORS["accent"], fg="#ffffff",
                        activebackground=COLORS["accent_hover"],
                        activeforeground="#ffffff",
                        font=(_SYSTEM_FONT, _FONT_SIZE_BASE),
                        relief="flat", padx=14, pady=4,
                        cursor="hand2", borderwidth=0)
        btn.pack(side="left", padx=3)

        def on_enter(e):
            if btn["state"] == "normal":
                btn.configure(bg=COLORS["accent_hover"])

        def on_leave(e):
            if btn["state"] == "normal":
                btn.configure(bg=COLORS["accent"])

        btn.bind("<Enter>", on_enter)
        btn.bind("<Leave>", on_leave)
        return btn

    # ---------- 表格填充 ----------
    def _populate_table(self, df):
        self._clear_table()
        for i, (_, row) in enumerate(df.iterrows()):
            if i >= 2000:
                break
            values = []
            for col_key in DISPLAY_COLUMNS.keys():
                val = row.get(col_key, "")
                if pd.isna(val):
                    val = ""
                values.append(val)
            tag = "evenrow" if i % 2 == 0 else "oddrow"
            self.tree.insert("", "end", values=values, iid=str(i), tags=(tag,))

    def _clear_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

    # ---------- 元数据筛选联动 ----------
    def _on_meta_filter_changed(self, event=None):
        sc = self.size_class_var.get()
        mfr = self.manufacturer_var.get()
        pl = self.payload_var.get()

        size_filter = sc if sc != "全部" else None
        mfr_filter = mfr if mfr != "全部" else None
        payload_filter = pl if pl != "全部" else None

        new_list = self._build_aircraft_display_list(
            mfr_filter=mfr_filter,
            size_filter=size_filter,
            payload_filter=payload_filter
        )

        current_text = self.cmb_aircraft.get()
        self.cmb_aircraft.update_values(new_list)
        self.cmb_aircraft.set(current_text)

    # ---------- 事件处理 ----------
    def _on_search(self):
        dep = self.cmb_departure.get()
        arr = self.cmb_arrival.get()
        ac_label = self.cmb_aircraft.get()

        df = self.route_df.copy()

        if dep and dep != "全部":
            df = df[df["出发"] == dep]
        if arr and arr != "全部":
            df = df[df["到达"] == arr]
        if ac_label and ac_label != "全部":
            icao = self._get_icao_from_label(ac_label)
            df = df[df["机型"] == icao]

        if df.empty:
            self._clear_table()
            self.current_result = None
            self.result_label.config(text="未找到匹配的航线", fg=COLORS["fg_warning"])
            return

        sort_key = self.sort_var.get()
        if sort_key in SORT_OPTIONS:
            col_name, ascending = SORT_OPTIONS[sort_key]
            if col_name in df.columns:
                df = df.sort_values(by=col_name, ascending=ascending, na_position="last")

        self.sort_column = None
        self.sort_ascending = True
        self.current_result = df
        self._populate_table(df)
        self.result_label.config(text=f"找到 {len(df):,} 条航线", fg=COLORS["fg_success"])

    def _on_export(self):
        if self.current_result is None or self.current_result.empty:
            messagebox.showinfo("提示", "没有可导出的数据，请先执行查询。")
            return

        default_name = f"arpa_routes_{self.source_type}.csv"
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")],
            initialfile=default_name
        )
        if not file_path:
            return

        export_df = self.current_result.copy()
        col_map = {}
        for src_col, csv_title in CSV_COLUMNS.items():
            if src_col in export_df.columns:
                col_map[src_col] = csv_title

        export_out = export_df[list(col_map.keys())].rename(columns=col_map)
        export_out.to_csv(file_path, index=False, encoding="utf-8-sig")
        messagebox.showinfo("导出成功", f"已导出 {len(export_out)} 条记录到：\n{file_path}")
        self._show_status(f"CSV 已导出 → {file_path}")

    def _on_clear(self):
        self.cmb_departure.set("全部")
        self.cmb_arrival.set("全部")
        self.cmb_aircraft.set("全部")
        self.size_class_var.set("全部")
        self.manufacturer_var.set("全部")
        self.payload_var.set("全部")
        self.sort_var.set("预测利润（降序）")
        self._build_aircraft_display_list()
        self.cmb_aircraft.update_values(self._current_aircraft_display)
        self._clear_table()
        self.current_result = None
        self.result_label.config(text="")
        self._update_status()

    def _on_header_click(self, col_key):
        if self.current_result is None or self.current_result.empty:
            return

        if self.sort_column == col_key:
            self.sort_ascending = not self.sort_ascending
        else:
            self.sort_column = col_key
            self.sort_ascending = True

        df = self.current_result.copy()
        numeric_cols = ["距离", "预测利润", "净往返利润", "每小时净利润", "平均往返利润",
                        "经济舱", "商务舱", "头等舱"]
        if col_key in numeric_cols:
            df = df.sort_values(by=col_key, ascending=self.sort_ascending, na_position="last")
        else:
            df = df.sort_values(by=col_key, ascending=self.sort_ascending, na_position="last",
                                key=lambda x: x.astype(str).str.lower())

        self.current_result = df
        self._populate_table(df)
        direction = "\u2191" if self.sort_ascending else "\u2193"
        self._show_status(f"按 {DISPLAY_COLUMNS.get(col_key, col_key)} {direction} 排序")

    def _on_row_double_click(self, event):
        if self.current_result is None or self.current_result.empty:
            return
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if idx >= len(self.current_result):
            return
        row = self.current_result.iloc[idx]
        icao = row.get("机型", "")
        if not icao or pd.isna(icao):
            return
        icao = str(icao).strip()
        spec_row = self.spec_df[self.spec_df["ICAO代码（修正）"] == icao]
        if spec_row.empty:
            messagebox.showinfo("提示", f"机型 {icao} 在规格表中未找到。")
            return
        SpecDetailWindow(self, spec_row.iloc[0].to_dict())


# ============================================================
# 入口
# ============================================================
if __name__ == "__main__":
    print("ARPA 航空数据库 — 航线查询工具 v4.0")
    print(f"平台: {platform.system()} | 字体: {_SYSTEM_FONT} | 主题: {_TTK_THEME}")
    print("默认数据源: SQLite (arpa_database.db)，若不存在则自动回退到 XLSX")
    app = ARPARouteFinder()
    app.mainloop()