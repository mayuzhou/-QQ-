# -*- coding: utf-8 -*-
"""
QQ空间动态发布频率分析模块
读取 main.py 爬取后生成的时间分析 Excel，生成6张图表 + Markdown 报告。
"""

import os
import platform
import warnings
from datetime import datetime
from itertools import groupby

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.patches import Rectangle
import numpy as np
import pandas as pd

warnings.filterwarnings('ignore')

# --------------------- 中文字体配置 ---------------------
if platform.system() == 'Windows':
    plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'DejaVu Sans']
elif platform.system() == 'Darwin':
    plt.rcParams['font.sans-serif'] = ['Arial Unicode MS', 'Heiti SC', 'PingFang SC', 'DejaVu Sans']
else:
    plt.rcParams['font.sans-serif'] = ['WenQuanYi Micro Hei', 'Noto Sans CJK SC', 'SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

# --------------------- 星期映射 ---------------------
WEEKDAY_EN = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
WEEKDAY_CN = ['周一', '周二', '周三', '周四', '周五', '周六', '周日']
WEEKDAY_EN2CN = dict(zip(WEEKDAY_EN, WEEKDAY_CN))
WEEKDAY_CN_SHORT = ['一', '二', '三', '四', '五', '六', '日']
WEEKDAY_EN2SHORT = dict(zip(WEEKDAY_EN, WEEKDAY_CN_SHORT))

# 夜间/白天分界 (6:00-18:00 为白天)
DAY_START, DAY_END = 6, 18


def load_data(qq_number, base_result_path='./resource/result'):
    """读取时间分析 Excel 的「详细时间列表」sheet"""
    file_path = os.path.join(base_result_path, qq_number, f'{qq_number}_时间分析.xlsx')
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"找不到数据文件: {file_path}\n请先运行 main.py 爬取数据。")
    df = pd.read_excel(file_path, sheet_name='详细时间列表')
    if df.empty:
        raise ValueError(f"数据文件为空: {file_path}")
    return df


# ======================= 指标计算 =======================

def compute_metrics(df):
    """计算所有数值指标，返回指标字典"""
    df = df.copy()

    # 构建日期列
    df['日期'] = pd.to_datetime(
        df['年份'].astype(str) + '-' +
        df['月份'].astype(str).str.zfill(2) + '-' +
        df['日'].astype(str).str.zfill(2)
    )
    df['日期字符串'] = df['日期'].dt.strftime('%Y-%m-%d')

    total_posts = len(df)                                                       # ① 总动态数
    active_days = df['日期字符串'].nunique()                                     # ② 有动态的天数
    min_date = df['日期'].min()
    max_date = df['日期'].max()
    time_span = f"{min_date.strftime('%Y-%m-%d')} ~ {max_date.strftime('%Y-%m-%d')}"  # ③ 时间跨度

    # 每日统计
    daily = df.groupby(['日期字符串', '日期', '星期几']).size().reset_index(name='条数')
    daily = daily.sort_values('日期')

    # ④ 单日峰值
    max_row = daily.loc[daily['条数'].idxmax()]
    max_per_day = {
        'count': int(max_row['条数']),
        'date': max_row['日期字符串'],
        'weekday': max_row['星期几']
    }

    avg_per_day = round(total_posts / active_days, 2) if active_days else 0        # ⑤ 每天平均

    # ⑥ Top 10
    top10 = daily.nlargest(10, '条数')[['日期字符串', '星期几', '条数']].reset_index(drop=True)
    top10.index = range(1, len(top10) + 1)  # 1-based

    # ⑦⑧ 25年9月以来
    sept_cutoff = pd.Timestamp('2025-09-01')
    inactive_days = []
    activity_rate = 0.0
    total_since = 0
    active_since = 0

    if max_date >= sept_cutoff:
        all_dates = pd.date_range(start=sept_cutoff, end=max_date, freq='D')
        posted_set = set(df[df['日期'] >= sept_cutoff]['日期字符串'])
        for d in all_dates:
            ds = d.strftime('%Y-%m-%d')
            if ds not in posted_set:
                inactive_days.append((ds, d.strftime('%A')))
        total_since = (max_date.date() - sept_cutoff.date()).days + 1
        active_since = df[df['日期'] >= sept_cutoff]['日期字符串'].nunique()
        activity_rate = round(active_since / total_since * 100, 1) if total_since else 0.0

    return {
        'df': df,
        'daily': daily,
        'total_posts': total_posts,
        'active_days': active_days,
        'time_span': time_span,
        'max_per_day': max_per_day,
        'avg_per_day': avg_per_day,
        'top10': top10,
        'inactive_days': inactive_days,
        'activity_rate': activity_rate,
        'total_since_sept': total_since,
        'active_since_sept': active_since,
        'min_date': min_date,
        'max_date': max_date,
        'sept_cutoff': sept_cutoff,
    }


# ======================= 图表绘制 =======================

def _plot_timeline(ax, metrics):
    """① 每日发布数量时间线"""
    daily = metrics['daily']
    all_dates = pd.date_range(start=metrics['min_date'], end=metrics['max_date'], freq='D')
    ts = daily.set_index('日期').reindex(all_dates, fill_value=0)['条数']
    ax.bar(all_dates, ts, width=1.0, color='#4A90D9', alpha=0.85, linewidth=0)
    ax.axhline(y=metrics['avg_per_day'], color='#E74C3C', linestyle='--', linewidth=1.2,
               label=f"日均 {metrics['avg_per_day']:.1f} 条")
    ax.set_xlabel('日期')
    ax.set_ylabel('发布数量')
    ax.set_title('① 每日发布数量时间线', fontsize=12, fontweight='bold')
    ax.legend(fontsize=8)
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m'))
    ax.xaxis.set_major_locator(mdates.YearLocator())
    for label in ax.get_xticklabels():
        label.set_rotation(45)
        label.set_fontsize(8)


def _plot_histogram(ax, metrics):
    """② 每日发布数量分布直方图"""
    vals = metrics['daily']['条数'].values
    bins = min(25, max(3, int(np.sqrt(len(vals)))))
    ax.hist(vals, bins=bins, color='#E8837C', edgecolor='white', alpha=0.85)
    mean_v = np.mean(vals)
    median_v = np.median(vals)
    ax.axvline(mean_v, color='#2C3E50', linestyle='--', linewidth=1.8, label=f'均值 {mean_v:.1f}')
    ax.axvline(median_v, color='#27AE60', linestyle='--', linewidth=1.8, label=f'中位数 {median_v:.1f}')
    ax.set_xlabel('每日发布数量')
    ax.set_ylabel('天数')
    ax.set_title('② 每日发布数量分布直方图', fontsize=12, fontweight='bold')
    ax.legend(fontsize=8)


def _plot_hourly(ax, metrics):
    """③ 24小时活跃度"""
    df = metrics['df']
    hour_counts = df.groupby('小时').size()
    full = pd.Series(0, index=range(24))
    full.update(hour_counts)
    # 夜间灰色 白天深蓝
    colors = ['#7F8C8D' if (h < DAY_START or h >= DAY_END) else '#2C3E50' for h in range(24)]
    ax.bar(range(24), full.values, color=colors, alpha=0.85, width=0.8)
    ax.set_xlabel('小时')
    ax.set_ylabel('发布数量')
    ax.set_title('③ 24小时活跃度 (灰=夜间  深蓝=白天)', fontsize=12, fontweight='bold')
    ax.set_xticks(range(0, 24, 2))
    ax.set_xticklabels([f'{h:02d}:00' for h in range(0, 24, 2)], fontsize=7)


def _plot_weekday(ax, metrics):
    """④ 星期分布"""
    df = metrics['df']
    wc = df.groupby('星期几').size().reindex(WEEKDAY_EN, fill_value=0)
    colors = ['#4A90D9'] * 7
    max_idx = wc.values.argmax()
    colors[max_idx] = '#E74C3C'
    ax.bar(WEEKDAY_CN, wc.values, color=colors, alpha=0.85, width=0.65)
    ax.set_xlabel('星期')
    ax.set_ylabel('发布数量')
    ax.set_title('④ 星期分布 (红=最高)', fontsize=12, fontweight='bold')
    for i, v in enumerate(wc.values):
        ax.text(i, v + max(wc.values) * 0.02, str(v), ha='center', fontsize=8)


def _plot_calendar_heatmap(ax, metrics):
    """⑤ 25年9月以来日历热力图"""
    df = metrics['df']
    sept = metrics['sept_cutoff']
    df_sept = df[df['日期'] >= sept]

    if df_sept.empty:
        ax.text(0.5, 0.5, '2025年9月后无数据', ha='center', va='center',
                transform=ax.transAxes, fontsize=13, color='gray')
        ax.set_title('⑤ 25年9月以来日历热力图', fontsize=12, fontweight='bold')
        return

    end = df_sept['日期'].max()
    # 日计数
    daily_sept = df_sept.groupby(df_sept['日期'].dt.date).size()

    date_range = pd.date_range(start=sept.date(), end=end.date(), freq='D')
    n_days = len(date_range)
    n_cols = 7
    first_wday = date_range[0].weekday()  # Monday=0
    n_rows = (n_days + first_wday + 6) // 7

    grid = np.full((n_rows, n_cols), np.nan)
    for i, d in enumerate(date_range):
        r = (i + first_wday) // 7
        c = (i + first_wday) % 7
        cnt = daily_sept.get(d.date(), 0)
        grid[r, c] = cnt if cnt > 0 else np.nan

    vmax = max(np.nanmax(grid), 1)

    # 绘制月份标签
    month_labels = {}
    for i, d in enumerate(date_range):
        r = (i + first_wday) // 7
        if d.day <= 7:
            month_labels[r] = f'{d.month}月'

    # 绘制热力图格子
    cell_w, cell_h = 1.0, 1.0
    for r in range(n_rows):
        for c in range(n_cols):
            val = grid[r, c]
            if not np.isnan(val):
                intensity = val / vmax
                color = plt.cm.YlOrRd(0.2 + 0.8 * intensity)
            else:
                color = '#F5F5F5'
            rect = Rectangle((c, n_rows - r - 1), cell_w, cell_h,
                             facecolor=color, edgecolor='#E0E0E0', linewidth=0.5)
            ax.add_patch(rect)
            if not np.isnan(val) and val > 0:
                ax.text(c + 0.5, n_rows - r - 0.5, str(int(val)),
                        ha='center', va='center', fontsize=5.5, color='#333' if val < vmax * 0.7 else 'white')

    ax.set_xlim(0, n_cols)
    ax.set_ylim(0, n_rows)
    ax.set_xticks([i + 0.5 for i in range(7)])
    ax.set_xticklabels(WEEKDAY_CN, fontsize=8)
    ax.set_yticks([])
    ax.set_aspect('equal')

    # 左侧月份标签
    for r, label in month_labels.items():
        ax.text(-0.6, n_rows - r - 0.5, label, ha='right', va='center', fontsize=7, color='#555')

    ax.set_title('⑤ 25年9月以来日历热力图 (白色=未发布)', fontsize=12, fontweight='bold')


def _plot_top10(ax, metrics):
    """⑥ Top 10 发布量排行"""
    top10 = metrics['top10']
    top10_rev = top10.iloc[::-1]
    labels = []
    for rank_idx, (_, row) in enumerate(top10_rev.iterrows()):
        real_rank = len(top10_rev) - rank_idx
        wd_short = WEEKDAY_EN2SHORT.get(row['星期几'], row['星期几'][:3])
        labels.append(f"#{real_rank}  {row['日期字符串']}  周{wd_short}")

    vals = top10_rev['条数'].values
    colors = plt.cm.OrRd(np.linspace(0.4, 0.9, len(vals)))
    ax.barh(range(len(vals)), vals, color=colors[::-1], alpha=0.9, height=0.65)
    ax.set_yticks(range(len(vals)))
    ax.set_yticklabels(labels, fontsize=7.5)
    ax.set_xlabel('发布数量')
    ax.set_title('⑥ Top 10 发布量排行', fontsize=12, fontweight='bold')
    for i, v in enumerate(vals):
        ax.text(v + max(vals) * 0.02, i, str(v), va='center', fontsize=7.5)


# 子图编号 → (文件名, 标题后缀, 绘图函数)
_CHART_SPECS = [
    ('01_每日发布数量时间线', '每日发布数量时间线', _plot_timeline),
    ('02_每日发布数量分布直方图', '每日发布数量分布直方图', _plot_histogram),
    ('03_24小时活跃度', '24小时活跃度', _plot_hourly),
    ('04_星期分布', '星期分布', _plot_weekday),
    ('05_日历热力图', '25年9月以来日历热力图', _plot_calendar_heatmap),
    ('06_Top10排行', 'Top10排行', _plot_top10),
]


def _save_single_chart(spec, metrics, output_dir, qq_number):
    """保存单张子图"""
    fname, title_suffix, plot_fn = spec
    fig, ax = plt.subplots(figsize=(10, 7))
    fig.suptitle(f'QQ空间动态频率分析 — {qq_number}',
                 fontsize=13, fontweight='bold', y=0.97)
    plot_fn(ax, metrics)
    plt.tight_layout(rect=[0, 0, 1, 0.95])
    filepath = os.path.join(output_dir, f'{fname}.png')
    plt.savefig(filepath, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    return filepath


def generate_charts(metrics, output_dir, qq_number):
    """生成6合1 PNG + 6张单独子图"""
    # ---- 6合1 ----
    fig = plt.figure(figsize=(26, 16))
    fig.suptitle(f'QQ空间动态频率分析 — {qq_number}',
                 fontsize=16, fontweight='bold', y=0.985)

    for i, (_, _, plot_fn) in enumerate(_CHART_SPECS, start=1):
        ax = fig.add_subplot(2, 3, i)
        plot_fn(ax, metrics)

    plt.tight_layout(pad=2.5, h_pad=3.0, w_pad=3.0, rect=[0, 0, 1, 0.975])
    combined_path = os.path.join(output_dir, '动态频率分析图表.png')
    plt.savefig(combined_path, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    print(f'  ✓ 6合1图表: {combined_path}')

    # ---- 6 张单独子图 ----
    for spec in _CHART_SPECS:
        single_path = _save_single_chart(spec, metrics, output_dir, qq_number)
        print(f'  ✓ 子图: {os.path.basename(single_path)}')

    return combined_path


# ======================= 报告生成 =======================

def generate_report(metrics, output_dir, qq_number):
    """生成完整的 Markdown 分析报告"""
    top10 = metrics['top10']
    inactive = metrics['inactive_days']

    lines = []
    lines.append(f'# QQ空间动态频率分析报告\n')
    lines.append(f'**QQ号**: `{qq_number}`  ')
    lines.append(f'**生成时间**: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}\n')
    lines.append('---\n')
    lines.append('## 📊 数值指标\n')
    lines.append('| # | 指标 | 数值 |')
    lines.append('|---|------|------|')
    lines.append(f'| 1 | 总动态数 | **{metrics["total_posts"]}** 条 |')
    lines.append(f'| 2 | 有动态的天数 | **{metrics["active_days"]}** 天 |')
    lines.append(f'| 3 | 时间跨度 | {metrics["time_span"]} |')
    mpd = metrics['max_per_day']
    lines.append(f'| 4 | 单日最高 | **{mpd["count"]} 条**（{mpd["date"]} {WEEKDAY_EN2CN.get(mpd["weekday"], mpd["weekday"])}） |')
    lines.append(f'| 5 | 每天平均 | {metrics["avg_per_day"]:.2f} 条/天（有发布行为的天数） |')
    lines.append(f'| 6 | 25年9月以来没发动态的天数 | **{len(inactive)}** 天 |')
    lines.append(f'| 7 | 25年9月以来活跃度 | **{metrics["activity_rate"]}%**（{metrics["active_since_sept"]}/{metrics["total_since_sept"]}） |')

    lines.append('\n### Top 10 发布量排行\n')
    lines.append('| 排名 | 日期 | 星期 | 条数 |')
    lines.append('|------|------|------|------|')
    for rank, (_, row) in enumerate(top10.iterrows(), start=1):
        wd = WEEKDAY_EN2CN.get(row['星期几'], row['星期几'])
        lines.append(f'| {rank} | {row["日期字符串"]} | {wd} | {row["条数"]} |')

    # 零发布日期
    lines.append('\n### 25年9月以来没发动态的日子\n')
    if inactive:
        sorted_inactive = sorted(inactive, key=lambda x: x[0])
        for month, items in groupby(sorted_inactive, key=lambda x: x[0][:7]):
            item_list = list(items)
            days_str = ', '.join(f"{d[-2:]}({WEEKDAY_EN2SHORT.get(w, w[:3])})" for d, w in item_list)
            lines.append(f'- **{month}** ({len(item_list)}天): {days_str}')
    else:
        lines.append('> 2025年9月后没有零发布日，或无该时间段数据。')

    lines.append('\n---\n')
    lines.append('## 📈 图表\n')
    lines.append('### 总览（6合1）\n')
    lines.append('![动态频率分析图表](动态频率分析图表.png)\n')
    lines.append('### 单独图表\n')
    for fname, title, _ in _CHART_SPECS:
        lines.append(f'![{title}]({fname}.png)\n')
    lines.append('---\n')
    lines.append('*报告由 QQ空间动态频率分析工具 自动生成*\n')

    content = '\n'.join(lines)
    report_path = os.path.join(output_dir, 'QQ空间动态频率分析报告.md')
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write(content)
    print(f'  ✓ 报告已保存: {report_path}')
    return report_path


# ======================= 入口 =======================

def run_analysis(qq_number, base_result_path='./resource/result'):
    """对指定 QQ 号执行完整频率分析"""
    print(f'\n{"=" * 55}')
    print(f'  QQ空间动态频率分析 — {qq_number}')
    print(f'{"=" * 55}')

    df = load_data(qq_number, base_result_path)
    print(f'  读取到 {len(df)} 条动态记录')

    metrics = compute_metrics(df)
    output_dir = os.path.join(base_result_path, qq_number)

    chart_path = generate_charts(metrics, output_dir, qq_number)
    report_path = generate_report(metrics, output_dir, qq_number)

    # 打印摘要
    print(f'\n{"─" * 40}')
    print(f'  总动态数: {metrics["total_posts"]} 条')
    print(f'  有动态天数: {metrics["active_days"]} 天')
    print(f'  时间跨度: {metrics["time_span"]}')
    print(f'  单日最高: {metrics["max_per_day"]["count"]} 条 ({metrics["max_per_day"]["date"]})')
    print(f'  日均发布: {metrics["avg_per_day"]:.2f} 条')
    if metrics['total_since_sept'] > 0:
        print(f'  25年9月以来活跃度: {metrics["activity_rate"]}% ({metrics["active_since_sept"]}/{metrics["total_since_sept"]})')
    print(f'{"─" * 40}\n')

    return {'metrics': metrics, 'chart_path': chart_path, 'report_path': report_path}


def find_all_qq_dirs(base_result_path='./resource/result'):
    """发现所有已爬取数据的 QQ 号目录"""
    if not os.path.exists(base_result_path):
        return []
    qq_list = []
    for d in os.listdir(base_result_path):
        d_path = os.path.join(base_result_path, d)
        if os.path.isdir(d_path):
            xlsx = os.path.join(d_path, f'{d}_时间分析.xlsx')
            if os.path.exists(xlsx):
                qq_list.append(d)
    return sorted(qq_list)


if __name__ == '__main__':
    qq_list = find_all_qq_dirs()

    if not qq_list:
        print('未找到任何时间分析数据。')
        print('请先运行 main.py 爬取QQ空间数据，生成的文件应位于:')
        print('  resource/result/{QQ号}/{QQ号}_时间分析.xlsx')
    elif len(qq_list) == 1:
        run_analysis(qq_list[0])
    else:
        print('发现以下 QQ 号的数据:')
        for i, qq in enumerate(qq_list, 1):
            print(f'  {i}. {qq}')
        print(f'  {len(qq_list) + 1}. 全部分析')
        choice = input(f'\n请选择 (1-{len(qq_list)+1}): ').strip()
        try:
            idx = int(choice) - 1
            if idx == len(qq_list):
                for qq in qq_list:
                    run_analysis(qq)
            elif 0 <= idx < len(qq_list):
                run_analysis(qq_list[idx])
            else:
                print('无效选择')
        except ValueError:
            print('无效输入')
