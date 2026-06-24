"""
Discord 社区五维度分析 - 维度报告生成（通用版，合并 dim1 / dim2 / dim3）

输入：tag_and_user_profile_report.py 产出的「综合分析报告」Excel
      （即包含 User Profiles / Label Distribution / Anomaly Report /
        Comment Labels / Summary 等 sheet 的那份 xlsx）

输出：一个带配色、图表、结论的维度报告 Excel，含三个 sheet：
  - 维度1 · 用户分层与技术画像 : 层级分布、技术水平、活跃频次、Prompt 风格、审美偏好
  - 维度2 · 地域与时区分布     : 时区分布、地区分布、S-Tier 时区、各时区技术等级
  - 维度3 · 痛点话题趋势分析   : 话题标签排名、趋势异动、月度结构、痛点分布、各层级 Top5 痛点

使用方法：
    python dimension_analysis_report.py --input Civitai_Discord_Analysis_Report.xlsx
    python dimension_analysis_report.py -i dreamina_report.xlsx --product Dreamina -o out.xlsx

说明：
  - 统计口径、图表、配色、自动结论文字与原 dim1/dim2/dim3 脚本逐字一致
  - 仅 I/O（输入路径、产品名、日期范围）参数化，分析逻辑未改动
  - 日期范围自动从 Summary 的 Date Range 读取，不再硬编码
"""

import argparse
import os
import sys
import tempfile
from collections import Counter

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XlImage

matplotlib.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
matplotlib.rcParams['axes.unicode_minus'] = False
sys.stdout.reconfigure(encoding='utf-8')


# =====================================================================
# 通用配色 / 样式
# =====================================================================

PINK = 'D6336C'
BLUE = '4C8BF5'
PURPLE = '7C5CBF'
GRAY = '6B7280'
HEADER_BG = 'F8F0F5'
HEADER_BG2 = 'EDF2FE'

thin_border = Border(
    left=Side(style='thin', color='E0D5E8'), right=Side(style='thin', color='E0D5E8'),
    top=Side(style='thin', color='E0D5E8'), bottom=Side(style='thin', color='E0D5E8'))


def style_header(ws, row, cols, bg=HEADER_BG, color='444444'):
    for c in cols:
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name='Microsoft YaHei', bold=True, size=10, color=color)
        cell.fill = PatternFill('solid', fgColor=bg)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = thin_border


def style_data(ws, row, cols, bold=False, color='333333', bg=None, wrap=False):
    for c in cols:
        cell = ws.cell(row=row, column=c)
        cell.font = Font(name='Microsoft YaHei', bold=bold, size=10, color=color)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=wrap)
        cell.border = thin_border
        if bg:
            cell.fill = PatternFill('solid', fgColor=bg)


def write_section_title(ws, row, text, merge_end=11):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=merge_end)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name='Microsoft YaHei', bold=True, size=13, color=PINK)
    cell.fill = PatternFill('solid', fgColor='FDF0F5')
    cell.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 32


def write_sub_title(ws, row, text, merge_end=11):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=merge_end)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = Font(name='Microsoft YaHei', bold=True, size=11, color='444444')
    cell.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[row].height = 26


def make_chart_saver(chart_dir, chart_paths, dpi=150, pad_inches=0.15):
    def save_chart(fig, name):
        path = os.path.join(chart_dir, name)
        fig.savefig(path, dpi=dpi, bbox_inches='tight', facecolor='white', pad_inches=pad_inches)
        plt.close(fig)
        chart_paths.append(path)
        return path
    return save_chart


# =====================================================================
# 维度 1：用户分层与技术画像
# =====================================================================

def build_dim1(wb, df_profiles, df_summary, product, date_range_str, chart_dir, chart_paths):
    save_chart = make_chart_saver(chart_dir, chart_paths, dpi=160, pad_inches=0.1)

    df = df_profiles.copy()
    mask = (df['HVU Tier'] == 'S') & (df['Total Messages'] < 10)
    demoted = mask.sum()
    df.loc[mask, 'HVU Tier'] = 'A'
    print(f"[维度1] 已将 {demoted} 名发言<10条的伪S用户降级为A-Tier", flush=True)

    tiers = ['S', 'A', 'B', 'C']
    tier_colors = {'S': '#D6336C', 'A': '#4C8BF5', 'B': '#7C5CBF', 'C': '#6B7280'}

    tier_stats = []
    for t in tiers:
        sub = df[df['HVU Tier'] == t]
        n = len(sub)
        tier_stats.append({
            'tier': t, 'n': n,
            'msgs': sub['Total Messages'].sum(),
            'avg': round(sub['Total Messages'].mean(), 1) if n > 0 else 0,
            'med': sub['Total Messages'].median() if n > 0 else 0,
            'tech': dict(sub['Technical Level'].value_counts()),
            'af': dict(sub['Active Frequency'].value_counts()),
            'ut': dict(sub['User Type'].value_counts()),
            'ps': dict(sub['Prompt Style'].value_counts()),
            'aes': dict(sub['Aesthetic'].value_counts()),
        })

    total_users = len(df)
    total_msgs = df['Total Messages'].sum()
    try:
        valid_count = df_summary[df_summary['Metric'] == 'Valid Messages']['Value'].values[0]
    except Exception:
        valid_count = 0

    # ---------- Charts ----------
    print("[维度1] 生成图表...", flush=True)
    x = np.arange(len(tiers))

    fig, axes = plt.subplots(1, 2, figsize=(10, 4.2))
    names = [f'{t}-Tier' for t in tiers]
    pops = [s['n'] for s in tier_stats]
    msgs_list = [s['msgs'] for s in tier_stats]
    colors = [tier_colors[t] for t in tiers]
    axes[0].pie(pops, labels=[f"{n}\n({p}人)" for n, p in zip(names, pops)], colors=colors,
                autopct='%1.1f%%', startangle=90, textprops={'fontsize': 10, 'color': '#333'})
    axes[0].set_title('用户层级分布', fontsize=14, fontweight='bold', color='#333', pad=12)
    axes[1].pie(msgs_list, labels=[f"{n}\n({m}条)" for n, m in zip(names, msgs_list)], colors=colors,
                autopct='%1.1f%%', startangle=90, textprops={'fontsize': 10, 'color': '#333'})
    axes[1].set_title('各层级发言量占比', fontsize=14, fontweight='bold', color='#333', pad=12)
    plt.tight_layout()
    c1 = save_chart(fig, '_d1_tier.png')

    fig, ax = plt.subplots(figsize=(8, 4.5))
    tech_levels = ['expert', 'intermediate', 'beginner', 'none']
    tech_cn = {'expert': 'Expert', 'intermediate': 'Intermediate', 'beginner': 'Beginner', 'none': 'None'}
    tech_colors_list = ['#D6336C', '#4C8BF5', '#E67E22', '#CCCCCC']
    bottom = np.zeros(len(tiers))
    for i, level in enumerate(tech_levels):
        vals = []
        for s in tier_stats:
            total = s['n']
            vals.append(round(s['tech'].get(level, 0) / total * 100, 1) if total > 0 else 0)
        bars = ax.bar(x, vals, bottom=bottom, label=tech_cn[level], color=tech_colors_list[i], width=0.5)
        for j, (b, v) in enumerate(zip(bars, vals)):
            if v >= 5:
                ax.text(b.get_x() + b.get_width() / 2, bottom[j] + v / 2, f'{v:.0f}%',
                        ha='center', va='center', fontsize=9, fontweight='bold', color='white')
        bottom += vals
    ax.set_xticks(x)
    ax.set_xticklabels([f'{t}-Tier' for t in tiers], fontsize=11)
    ax.set_title('各层级技术水平分布（%）', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_ylabel('%', fontsize=10, color='#555')
    ax.legend(fontsize=9, loc='upper right')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    plt.tight_layout()
    c2 = save_chart(fig, '_d1_tech.png')

    fig, ax = plt.subplots(figsize=(8, 4.5))
    freq_levels = ['very-high', 'high', 'medium', 'low', 'one-time']
    freq_cn = {'very-high': '极高频', 'high': '高频', 'medium': '中频', 'low': '低频', 'one-time': '一次性'}
    freq_colors = ['#D6336C', '#E67E22', '#F5C842', '#8BC34A', '#CCCCCC']
    bottom = np.zeros(len(tiers))
    for i, level in enumerate(freq_levels):
        vals = []
        for s in tier_stats:
            total = s['n']
            vals.append(round(s['af'].get(level, 0) / total * 100, 1) if total > 0 else 0)
        bars = ax.bar(x, vals, bottom=bottom, label=freq_cn[level], color=freq_colors[i], width=0.5)
        for j, (b, v) in enumerate(zip(bars, vals)):
            if v >= 5:
                ax.text(b.get_x() + b.get_width() / 2, bottom[j] + v / 2, f'{v:.0f}%',
                        ha='center', va='center', fontsize=9, fontweight='bold', color='white')
        bottom += vals
    ax.set_xticks(x)
    ax.set_xticklabels([f'{t}-Tier' for t in tiers], fontsize=11)
    ax.set_title('各层级活跃频次分布（%）', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_ylabel('%', fontsize=10, color='#555')
    ax.legend(fontsize=9, loc='upper right')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    plt.tight_layout()
    c3 = save_chart(fig, '_d1_freq.png')

    fig, ax = plt.subplots(figsize=(8, 4))
    ps_levels = ['long-prompt', 'mixed', 'short-prompt']
    ps_cn = {'long-prompt': '长提示词', 'mixed': '混合', 'short-prompt': '短提示词'}
    ps_colors = ['#4C8BF5', '#E67E22', '#CCCCCC']
    bottom = np.zeros(len(tiers))
    for i, level in enumerate(ps_levels):
        vals = []
        for s in tier_stats:
            total = s['n']
            vals.append(round(s['ps'].get(level, 0) / total * 100, 1) if total > 0 else 0)
        ax.bar(x, vals, bottom=bottom, label=ps_cn[level], color=ps_colors[i], width=0.5)
        bottom += vals
    ax.set_xticks(x)
    ax.set_xticklabels([f'{t}-Tier' for t in tiers], fontsize=11)
    ax.set_title('各层级 Prompt 风格分布（%）', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_ylabel('%', fontsize=10, color='#555')
    ax.legend(fontsize=9, loc='upper right')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    plt.tight_layout()
    c4 = save_chart(fig, '_d1_prompt.png')

    fig, ax = plt.subplots(figsize=(8, 4))
    aes_all = Counter()
    for val in df['Aesthetic'].dropna():
        aes_all[str(val)] += 1
    aes_top = aes_all.most_common(8)
    aes_labels = [a[0] for a in aes_top]
    aes_vals = [a[1] for a in aes_top]
    aes_colors_list = ['#D6336C', '#4C8BF5', '#7C5CBF', '#E67E22', '#0D9488', '#8BC34A', '#F5C842', '#CCCCCC']
    bars = ax.barh(range(len(aes_labels)), aes_vals, color=aes_colors_list[:len(aes_labels)], height=0.6)
    ax.set_yticks(range(len(aes_labels)))
    ax.set_yticklabels(aes_labels, fontsize=9)
    ax.invert_yaxis()
    ax.set_title('审美偏好分布 Top 8', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_xlabel('用户数', fontsize=10, color='#555')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    for b, v in zip(bars, aes_vals):
        ax.text(b.get_width() + max(aes_vals) * 0.01, b.get_y() + b.get_height() / 2, str(v),
                va='center', fontsize=10, color='#333')
    plt.tight_layout()
    c5 = save_chart(fig, '_d1_aesthetic.png')

    # ---------- Excel ----------
    print("[维度1] 组装 sheet...", flush=True)
    ws = wb.active
    ws.title = '维度1-用户分层与技术画像'

    col_widths = {'A': 10, 'B': 10, 'C': 9, 'D': 10, 'E': 9, 'F': 11,
                  'G': 11, 'H': 11, 'I': 13, 'J': 15, 'K': 18}
    for col_letter, w in col_widths.items():
        ws.column_dimensions[col_letter].width = w

    r = 1
    ws.cell(row=r, column=1, value=f'数据范围 {date_range_str} | 总用户 {total_users} 人 | 总发言 {total_msgs} 条 | 有效发言 {int(valid_count)} 条')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', size=10, color='888888')
    ws.row_dimensions[r].height = 22
    r += 1
    ws.cell(row=r, column=1, value=f'{product} Discord 维度1：用户分层与技术画像分析')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=16, color='D6336C')
    ws.row_dimensions[r].height = 35

    r += 2
    ws.cell(row=r, column=1, value='四种层级核心指标表现：')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=11, color='333333')
    r += 1
    headers1 = ['层级', '用户数', '占比', '人均发言', '中位数', '总发言量', '发言贡献', 'Expert占比', '高频活跃占比', 'prompt主导风格', 'Top 1 审美偏好']
    for j, h in enumerate(headers1, 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 12), color='333333')
    ws.row_dimensions[r].height = 28

    tier_bgs = {'S': 'FDE8EF', 'A': 'EDF2FE', 'B': 'F3EEFF', 'C': 'F3F4F6'}
    for s in tier_stats:
        r += 1
        t = s['tier']; n = s['n']
        expert_pct = f"{s['tech'].get('expert', 0) / n * 100:.1f}%" if n > 0 else '0%'
        high_freq = sum(s['af'].get(f, 0) for f in ['very-high', 'high'])
        high_freq_pct = f"{high_freq / n * 100:.1f}%" if n > 0 else '0%'
        ps_mode = max(s['ps'], key=s['ps'].get) if s['ps'] else 'mixed'
        ps_display = {'long-prompt': 'Long-prompt', 'mixed': 'Mixed', 'short-prompt': 'Short-prompt'}.get(ps_mode, ps_mode)
        aes_best = max(s['aes'], key=s['aes'].get) if s['aes'] else 'general'
        aes_str = f"{aes_best} ({s['aes'].get(aes_best, 0)})"
        vals = [f'{t}-Tier', n, f'{n/total_users*100:.2f}%', round(s['avg'], 1), int(s['med']),
                s['msgs'], f'{s["msgs"]/total_msgs*100:.1f}%', expert_pct, high_freq_pct, ps_display, aes_str]
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 12), color='444444', bg=tier_bgs[t], wrap=True)
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color=tier_colors[t].replace('#', ''))
        ws.row_dimensions[r].height = 24

    r += 2
    img = XlImage(c1); img.width, img.height = 560, 240
    ws.add_image(img, f'A{r}'); r += 15

    r += 1
    ws.cell(row=r, column=1, value='2. 技术水平 × 层级交叉分布')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=13, color='333333')
    r += 1
    for j, h in enumerate(['层级', 'Expert', 'Intermediate', 'Beginner', 'None'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 6), bg=HEADER_BG2, color='333333')
    for s in tier_stats:
        r += 1
        t = s['tier']; n = s['n']
        vals = [f'{t}-Tier']
        for level in ['expert', 'intermediate', 'beginner', 'none']:
            cnt = s['tech'].get(level, 0)
            vals.append(f"{cnt}({cnt/n*100:.0f}%)" if n > 0 else '0')
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 6), color='444444', bg=tier_bgs[t], wrap=True)
        ws.row_dimensions[r].height = 24

    r += 2
    img = XlImage(c2); img.width, img.height = 480, 260
    ws.add_image(img, f'A{r}'); r += 16

    r += 1
    ws.cell(row=r, column=1, value='3. 活跃频次 × 层级交叉分布')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=13, color='333333')
    r += 1
    for j, h in enumerate(['层级', '极高频', '高频', '中频', '低频', '一次性'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 7), color='333333')
    for s in tier_stats:
        r += 1
        t = s['tier']; n = s['n']
        vals = [f'{t}-Tier']
        for level in freq_levels:
            cnt = s['af'].get(level, 0)
            vals.append(f"{cnt}({cnt/n*100:.0f}%)" if n > 0 else '0')
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 7), color='444444', bg=tier_bgs[t], wrap=True)
        ws.row_dimensions[r].height = 24

    r += 2
    img = XlImage(c3); img.width, img.height = 480, 260
    ws.add_image(img, f'A{r}'); r += 16

    r += 1
    ws.cell(row=r, column=1, value='4. Prompt 风格 × 层级分布')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=13, color='333333')
    r += 1
    for j, h in enumerate(['层级', '长提示词', '混合', '短提示词'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 5), bg=HEADER_BG2, color='333333')
    for s in tier_stats:
        r += 1
        t = s['tier']; n = s['n']
        vals = [f'{t}-Tier']
        for level in ps_levels:
            cnt = s['ps'].get(level, 0)
            vals.append(f"{cnt}({cnt/n*100:.0f}%)" if n > 0 else '0')
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 5), color='444444', bg=tier_bgs[t], wrap=True)
        ws.row_dimensions[r].height = 24

    r += 2
    img = XlImage(c4); img.width, img.height = 480, 230
    ws.add_image(img, f'A{r}'); r += 14

    r += 1
    ws.cell(row=r, column=1, value='5. 审美偏好分布')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=13, color='333333')
    r += 1
    for j, h in enumerate(['层级', '#1', '#2', '#3', '#4', '#5'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 7), color='333333')
    for s in tier_stats:
        r += 1
        t = s['tier']
        aes_sorted = sorted(s['aes'].items(), key=lambda x: x[1], reverse=True)[:5]
        row_vals = [f'{t}-Tier'] + [f'{label} ({cnt})' for label, cnt in aes_sorted]
        while len(row_vals) < 6:
            row_vals.append('')
        for j, v in enumerate(row_vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 7), color='444444', bg=tier_bgs[t], wrap=True)
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color=tier_colors[t].replace('#', ''))
        ws.row_dimensions[r].height = 24

    r += 2
    img = XlImage(c5); img.width, img.height = 480, 240
    ws.add_image(img, f'A{r}'); r += 15

    r += 1
    ws.cell(row=r, column=1, value='6. 分析结论')
    ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=13, color='333333')

    s_stat, a_stat, b_stat, c_stat = tier_stats
    s_n = s_stat['n']; s_msgs = s_stat['msgs']
    s_pct = f"{s_n/total_users*100:.1f}"
    s_msg_pct = f"{s_msgs/total_msgs*100:.1f}"
    sa_n = s_stat['n'] + a_stat['n']
    sa_msgs = s_stat['msgs'] + a_stat['msgs']
    sa_pct = f"{sa_n/total_users*100:.1f}"
    sa_msg_pct = f"{sa_msgs/total_msgs*100:.1f}"
    c_n = c_stat['n']; c_pct = f"{c_n/total_users*100:.1f}"; c_avg = c_stat['avg']
    s_expert = s_stat['tech'].get('expert', 0)
    s_expert_pct = f"{s_expert/s_stat['n']*100:.1f}" if s_stat['n'] > 0 else '0'
    c_none = c_stat['tech'].get('none', 0)
    c_none_pct = f"{c_none/c_stat['n']*100:.1f}" if c_stat['n'] > 0 else '0'
    onetime = sum(1 for _, row in df.iterrows() if row['Active Frequency'] == 'one-time')
    onetime_pct = f"{onetime/total_users*100:.1f}"

    conclusions = [
        f'1. 社区用户结构呈陡峭金字塔形：S-Tier 仅 {s_n} 人（{s_pct}%）但贡献了 {s_msg_pct}% 的发言量；S+A 合计 {sa_n} 人（{sa_pct}%），掌握 {sa_msg_pct}% 的内容产出，核心用户对社区话语权高度集中。',
        f'2. C-Tier 是最大群体（{c_n} 人，{c_pct}%），人均发言仅 {c_avg} 条，大量用户处于"潜水"状态，表明社区在新用户激活和低层用户向上迁移方面存在明显瓶颈。',
        f'3. 技术能力断层明显：S-Tier Expert 占比达 {s_expert_pct}%，而 C-Tier None（无技术基础）占比高达 {c_none_pct}%，中间层（Intermediate/Beginner）过渡薄弱，社区缺乏有效的技术成长路径。',
        f'4. {onetime_pct}% 的用户为一次性发言后沉默，集中在 C-Tier，是社区最大的留存瓶颈。建议通过新手引导、互动激励机制提升首次留存率。',
        f'5. 审美偏好以 general（无明确偏好）为主，说明多数用户尚未形成稳定的创作风格。S-Tier 用户审美更多元，反映出核心用户具备更成熟的视觉表达能力。',
    ]
    for line in conclusions:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
        ws.cell(row=r, column=1, value=line)
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', size=10, color='444444')
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[r].height = 45


# =====================================================================
# 维度 2：地域与时区分布
# =====================================================================

def build_dim2(wb, df_profiles, product, date_range_str, chart_dir, chart_paths):
    save_chart = make_chart_saver(chart_dir, chart_paths, dpi=150)

    df = df_profiles.copy()
    mask = (df['HVU Tier'] == 'S') & (df['Total Messages'] < 10)
    df.loc[mask, 'HVU Tier'] = 'A'

    tier_order = ['S', 'A', 'B', 'C']
    tz_order = ['PST', 'UTC+8', 'CET', 'unknown']
    tz_cn = {'PST': '美西 PST', 'UTC+8': '东亚 UTC+8', 'CET': '欧洲 CET', 'unknown': '未知'}
    TZ_COLORS = {'PST': BLUE, 'UTC+8': PINK, 'CET': PURPLE, 'unknown': GRAY}
    TZ_BG = {'PST': 'E3EFFE', 'UTC+8': 'FDE8EF', 'CET': 'EDE5F5', 'unknown': 'EBEDEF'}

    total_users = len(df)
    tz_stats = df.groupby('Timezone')['Total Messages'].agg(['mean', 'sum', 'count'])
    tz_tier_ct = pd.crosstab(df['Timezone'], df['HVU Tier'])
    tz_tech_ct = pd.crosstab(df['Timezone'], df['Technical Level'])

    known = df[df['Region'] != 'unknown']
    known_total = len(known)
    region_stats = known.groupby('Region')['Total Messages'].agg(['mean', 'sum', 'count']).sort_values('count', ascending=False)
    region_tier = pd.crosstab(known['Region'], known['HVU Tier'])
    regions = region_stats.index.tolist()
    s_tz = df[df['HVU Tier'] == 'S']['Timezone'].value_counts()

    print(f'[维度2] 总用户: {total_users}, 已标注地区: {known_total}', flush=True)

    plt_colors = {'PST': '#4c8bf5', 'UTC+8': '#d6336c', 'CET': '#7c5cbf', 'unknown': '#868e96'}
    tier_plt = ['#d6336c', '#4c8bf5', '#7c5cbf', '#868e96']

    fig, ax = plt.subplots(figsize=(7.5, 4))
    tz_counts = [int(tz_stats.loc[t, 'count']) if t in tz_stats.index else 0 for t in tz_order]
    labels = [f'{tz_cn[t]}\n({c}人)' for t, c in zip(tz_order, tz_counts)]
    colors = [plt_colors[t] for t in tz_order]
    wedges, texts, autotexts = ax.pie(
        tz_counts, labels=labels, colors=colors, autopct='%1.1f%%', startangle=90,
        pctdistance=0.78, wedgeprops=dict(width=0.42, edgecolor='white', linewidth=2))
    for t in texts: t.set_fontsize(10); t.set_color('#333')
    for t in autotexts: t.set_fontsize(9); t.set_color('white'); t.set_fontweight('bold')
    ax.set_title('用户时区分布', fontsize=13, fontweight='bold', color='#333', pad=10)
    tz_pie_path = save_chart(fig, '_d2_tz_pie.png')

    fig, ax = plt.subplots(figsize=(7.5, 4))
    x = np.arange(len(tz_order))
    bottom = np.zeros(len(tz_order))
    for j, t in enumerate(tier_order):
        vals = []
        for tz in tz_order:
            if tz in tz_tier_ct.index and t in tz_tier_ct.columns:
                vals.append(int(tz_tier_ct.loc[tz, t]))
            else:
                vals.append(0)
        vals = np.array(vals)
        ax.bar(x, vals, bottom=bottom, color=tier_plt[j], width=0.5,
               label=f'{t}-Tier', edgecolor='white', linewidth=0.8)
        for k, (v, b) in enumerate(zip(vals, bottom)):
            if v > 30:
                ax.text(k, b + v / 2, str(v), ha='center', va='center', fontsize=9, color='white', fontweight='bold')
        bottom += vals
    ax.set_xticks(x)
    ax.set_xticklabels([tz_cn[t] for t in tz_order])
    ax.set_title('各时区用户层级构成', fontsize=13, fontweight='bold', color='#333', pad=10)
    ax.set_ylabel('人数', fontsize=10, color='#555')
    ax.legend(loc='upper right', fontsize=9, framealpha=0.9)
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=10)
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    tz_tier_path = save_chart(fig, '_d2_tz_tier.png')

    fig, ax = plt.subplots(figsize=(7.5, 4))
    reg_counts = [int(region_stats.loc[r, 'count']) for r in regions]
    reg_colors = ['#d6336c', '#4c8bf5', '#7c5cbf', '#868e96', '#0d9488', '#e67e22', '#8bc34a'][:len(regions)]
    bars = ax.barh(regions[::-1], reg_counts[::-1], color=reg_colors[:len(regions)][::-1], height=0.5, edgecolor='white')
    for bar, val in zip(bars, reg_counts[::-1]):
        ax.text(bar.get_width() + max(reg_counts) * 0.01, bar.get_y() + bar.get_height() / 2,
                str(val), ha='left', va='center', fontsize=11, fontweight='bold', color='#333')
    ax.set_title(f'已标注地区用户分布（共 {known_total} 人）', fontsize=13, fontweight='bold', color='#333', pad=10)
    ax.set_xlabel('人数', fontsize=10, color='#555')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=10)
    ax.grid(axis='x', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    reg_bar_path = save_chart(fig, '_d2_region_bar.png')

    fig, ax = plt.subplots(figsize=(7.5, 4))
    s_total = int(s_tz.sum())
    s_tz_vals = [int(s_tz.get(t, 0)) for t in tz_order]
    s_labels = [f'{tz_cn[t]}\n({v}人)' for t, v in zip(tz_order, s_tz_vals)]
    wedges, texts, autotexts = ax.pie(
        s_tz_vals, labels=s_labels, colors=colors, autopct='%1.1f%%', startangle=90,
        pctdistance=0.78, wedgeprops=dict(width=0.42, edgecolor='white', linewidth=2))
    for t in texts: t.set_fontsize(10); t.set_color('#333')
    for t in autotexts: t.set_fontsize(9); t.set_color('white'); t.set_fontweight('bold')
    ax.set_title(f'S-Tier 用户时区分布（{s_total}人）', fontsize=13, fontweight='bold', color='#333', pad=10)
    s_tz_path = save_chart(fig, '_d2_s_tz.png')

    fig, ax = plt.subplots(figsize=(7.5, 4))
    avg_msgs = [tz_stats.loc[t, 'mean'] if t in tz_stats.index else 0 for t in tz_order]
    bars = ax.bar([tz_cn[t] for t in tz_order], avg_msgs,
                  color=[plt_colors[t] for t in tz_order], width=0.5, edgecolor='white', linewidth=1.5)
    for bar, val in zip(bars, avg_msgs):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.1,
                f'{val:.1f}', ha='center', va='bottom', fontsize=12, fontweight='bold', color='#333')
    ax.set_title('各时区人均发言量', fontsize=13, fontweight='bold', color='#333', pad=10)
    ax.set_ylabel('条', fontsize=10, color='#555')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=10)
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    avg_tz_path = save_chart(fig, '_d2_tz_avg.png')

    print('[维度2] 图表生成完毕', flush=True)

    ws = wb.create_sheet('维度2-地域与时区分布')
    ws.sheet_properties.tabColor = '4C8BF5'
    for i in range(1, 12):
        ws.column_dimensions[get_column_letter(i)].width = 13
    ws.column_dimensions['A'].width = 16

    r = 1
    write_section_title(ws, r, f'{product} 维度2：地域与时区分布', merge_end=10)
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    tz_known = total_users - (int(tz_stats.loc['unknown', 'count']) if 'unknown' in tz_stats.index else 0)
    cell = ws.cell(row=r, column=1,
                   value=f'数据范围 {date_range_str}  |  总用户 {total_users} 人  |  成功识别时区 {tz_known} 人  |  成功识别地区 {known_total} 人')
    cell.font = Font(name='Microsoft YaHei', size=10, color='888888')
    cell.alignment = Alignment(horizontal='left')

    r += 2
    write_sub_title(ws, r, '1. 时区分布总览', merge_end=10)
    r += 1
    headers = ['时区', '用户数', '占比', '人均发言', '总发言量', 'S-Tier占比', 'A-Tier占比', 'B-Tier占比', 'C-Tier占比', 'Expert占比']
    ncols = len(headers)
    for j, h in enumerate(headers, 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, ncols + 1))
    ws.row_dimensions[r].height = 28

    for tz in tz_order:
        if tz not in tz_stats.index:
            continue
        r += 1
        st = tz_stats.loc[tz]
        cnt = int(st['count'])
        pct_u = round(cnt / total_users * 100, 2)
        tier_pcts = []
        for t in tier_order:
            t_cnt = int(tz_tier_ct.loc[tz, t]) if (tz in tz_tier_ct.index and t in tz_tier_ct.columns) else 0
            tier_pcts.append(f'{round(t_cnt / cnt * 100, 2)}%')
        exp_cnt = int(tz_tech_ct.loc[tz, 'expert']) if (tz in tz_tech_ct.index and 'expert' in tz_tech_ct.columns) else 0
        exp_pct = f'{round(exp_cnt / cnt * 100, 2)}%'
        vals = [tz_cn[tz], cnt, f'{pct_u}%', round(st['mean'], 1), int(st['sum'])] + tier_pcts + [exp_pct]
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, ncols + 1), bg=TZ_BG[tz])
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color=TZ_COLORS[tz])
        ws.row_dimensions[r].height = 24

    r += 2
    img1 = XlImage(tz_pie_path); img1.width, img1.height = 420, 230
    ws.add_image(img1, f'A{r}')
    img2 = XlImage(tz_tier_path); img2.width, img2.height = 420, 230
    ws.add_image(img2, f'F{r}')
    r += 14
    img3 = XlImage(avg_tz_path); img3.width, img3.height = 420, 230
    ws.add_image(img3, f'A{r}')
    img4 = XlImage(s_tz_path); img4.width, img4.height = 420, 230
    ws.add_image(img4, f'F{r}')
    r += 14

    write_sub_title(ws, r, f'2. 已标注地区用户详情（{known_total} 人）', merge_end=10)
    r += 1
    region_cn = {'en-US': '美国', 'ko-KR': '韩国', 'fr-FR': '法国', 'ja-JP': '日本', 'en-GB': '英国', 'zh-CN': '中国', 'de-DE': '德国'}
    for j, h in enumerate(['地区', '用户数', '占比', '人均发言', 'S-Tier', 'A-Tier', 'B-Tier', 'C-Tier'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 9), bg=HEADER_BG2)
    ws.row_dimensions[r].height = 28

    for reg in regions:
        r += 1
        st = region_stats.loc[reg]
        cnt = int(st['count'])
        pct_r = round(cnt / known_total * 100, 1)
        tier_vals = []
        for t in tier_order:
            try:
                tier_vals.append(int(region_tier.loc[reg, t]))
            except Exception:
                tier_vals.append(0)
        cn_name = region_cn.get(reg, reg)
        vals = [f'{cn_name} ({reg})', cnt, f'{pct_r}%', round(st['mean'], 1)] + tier_vals
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 9))
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color='333333')
        if cnt > 50:
            ws.cell(row=r, column=2).font = Font(name='Microsoft YaHei', bold=True, size=10, color=PINK)
        ws.row_dimensions[r].height = 24

    r += 2
    img5 = XlImage(reg_bar_path); img5.width, img5.height = 500, 260
    ws.add_image(img5, f'A{r}'); r += 16

    write_sub_title(ws, r, '3. 各时区技术等级分布', merge_end=10)
    r += 1
    for j, h in enumerate(['时区', 'Expert', 'Intermediate', 'Beginner', 'None', 'Expert占比'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 7))
    ws.row_dimensions[r].height = 26

    for tz in tz_order:
        if tz not in tz_tech_ct.index:
            continue
        r += 1
        tech_vals = []
        total_tz = 0
        for lv in ['expert', 'intermediate', 'beginner', 'none']:
            v = int(tz_tech_ct.loc[tz, lv]) if lv in tz_tech_ct.columns else 0
            tech_vals.append(v)
            total_tz += v
        exp_pct = round(tech_vals[0] / total_tz * 100, 1) if total_tz > 0 else 0
        vals = [tz_cn[tz]] + tech_vals + [f'{exp_pct}%']
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 7), bg=TZ_BG[tz])
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color=TZ_COLORS[tz])
        ws.row_dimensions[r].height = 24

    r += 2
    write_section_title(ws, r, '分析结论', merge_end=10)

    tz_cnt_dict = {tz: int(tz_stats.loc[tz, 'count']) if tz in tz_stats.index else 0 for tz in tz_order}
    unk_pct = round(tz_cnt_dict['unknown'] / total_users * 100, 1) if total_users > 0 else 0
    utc8_pct = round(tz_cnt_dict['UTC+8'] / total_users * 100, 1)
    pst_pct = round(tz_cnt_dict['PST'] / total_users * 100, 1)
    cet_pct = round(tz_cnt_dict['CET'] / total_users * 100, 1)
    s_unk = int(s_tz.get('unknown', 0))
    s_total_v = int(s_tz.sum())
    s_unk_pct = round(s_unk / s_total_v * 100, 1) if s_total_v > 0 else 0

    conclusions = [
        f'1. {unk_pct}% 的用户时区未知，可识别用户中东亚 UTC+8 占比最高（{utc8_pct}%，{tz_cnt_dict["UTC+8"]}人），美西 PST（{pst_pct}%）与欧洲 CET（{cet_pct}%）紧随其后。社区用户的地理分布以亚太和北美为主。',
        f'2. S-Tier 核心用户中 {s_unk_pct}% 时区未知（{s_unk}/{s_total_v}），地理画像辨识度低，运营难以针对特定区域精细化触达核心创作者。',
        f'3. 已标注地区用户中，美国用户占绝对主体，其余地区体量悬殊。地区多样性有限，国际化程度仍有提升空间。',
        f'4. 各时区人均发言量差异有限，未知时区反而偏高——主要受 S-Tier 用户集中拉高。整体参与深度偏浅，无明显高质量区域集群。',
        f'5. Expert 用户在各时区均极为稀缺，专业能力分布与时区无显著关联，社区整体技术讨论深度不足，各区域均缺乏技术意见领袖。',
    ]
    for c in conclusions:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
        cell = ws.cell(row=r, column=1, value=c)
        cell.font = Font(name='Microsoft YaHei', size=10, color='444444')
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.row_dimensions[r].height = 40


# =====================================================================
# 维度 3：痛点话题趋势分析
# =====================================================================

def build_dim3(wb, df_profiles, df_labels, df_anomaly, df_comments, product, date_range_str, chart_dir, chart_paths):
    save_chart = make_chart_saver(chart_dir, chart_paths, dpi=150)

    TIER_BG = {'S': 'FDE8EF', 'A': 'E3EFFE', 'B': 'EDE5F5', 'C': 'EBEDEF'}
    TIER_COLORS = {'S': PINK, 'A': BLUE, 'B': PURPLE, 'C': GRAY}

    total_users = len(df_profiles)

    pain_tags = []
    for val in df_profiles['Pain Points'].dropna():
        pain_tags.extend([t.strip() for t in str(val).split(',') if t.strip()])
    pain_freq = Counter(pain_tags).most_common()

    pain_by_tier = {}
    for t in ['S', 'A', 'B', 'C']:
        tags = []
        for val in df_profiles[df_profiles['HVU Tier'] == t]['Pain Points'].dropna():
            tags.extend([x.strip() for x in str(val).split(',') if x.strip()])
        pain_by_tier[t] = Counter(tags).most_common(5)

    label_sorted = df_labels.sort_values('Count', ascending=False)
    total_label_sum = label_sorted['Count'].sum()

    anomaly_df = df_anomaly.copy()
    for col in ['Baseline %', 'Latest %', 'Change %']:
        anomaly_df[col] = anomaly_df[col].astype(str).str.replace('%', '').str.replace('+', '').astype(float)

    df_comments = df_comments.copy()
    df_comments['Date'] = pd.to_datetime(df_comments['Date'])
    df_comments['Week'] = df_comments['Date'].dt.to_period('W').apply(lambda x: x.start_time)
    df_comments['Month'] = df_comments['Date'].dt.to_period('M').astype(str)
    weekly_total = df_comments[df_comments['Is Valid'] == True].groupby('Week').size()

    cl_valid = df_comments[df_comments['Is Valid'] == True].copy()
    total_valid = len(cl_valid)

    def parse_labels(s):
        if pd.isna(s):
            return []
        return [l.strip() for l in str(s).split(',') if l.strip()]
    cl_valid['label_list'] = cl_valid['Labels'].apply(parse_labels)

    key_labels = list(df_labels['Label'])
    months = sorted(cl_valid['Month'].unique())
    monthly_label = {}
    for month in months:
        m_data = cl_valid[cl_valid['Month'] == month]
        lc = Counter()
        for labels in m_data['label_list']:
            lc.update(labels)
        monthly_label[month] = lc

    cl_valid['WeekStr'] = cl_valid['Date'].dt.to_period('W').apply(lambda x: x.start_time).astype(str)
    weeks_sorted = sorted(cl_valid['WeekStr'].unique())
    focus_labels = ['price_complaint', 'server_delay', 'feature_request',
                    'quality_issue', 'censorship_filter', 'positive']
    weekly_label = {}
    for lb in focus_labels:
        counts = []
        for w in weeks_sorted:
            w_data = cl_valid[cl_valid['WeekStr'] == w]
            counts.append(sum(1 for labels in w_data['label_list'] if lb in labels))
        weekly_label[lb] = counts

    print('[维度3] 数据准备完毕', flush=True)

    label_cn = {
        'positive': '正面评价', 'price_complaint': '价格抱怨', 'server_delay': '服务器延迟',
        'billing_credit_issue': '账单/积分问题', 'feature_request': '功能需求',
        'quality_issue': '质量问题', 'comparison': '竞品对比', 'tutorial': '教程求助',
        'model_version_discussion': '模型版本讨论', 'feature_availability': '功能可用性',
        'censorship_filter': '审核过滤', 'sexual_policy_discussion': '色情政策讨论',
        'sexual_explicit': '色情内容', 'sexual_suggestive': '性暗示内容'
    }
    pp_cn = {'cost': '价格/成本', 'quality': '生成质量', 'performance': '性能/速度',
             'server': '服务器', 'ux': '用户体验'}

    print('[维度3] 生成图表...', flush=True)

    fig, ax = plt.subplots(figsize=(9, 5.5))
    labels_s = label_sorted['Label'].tolist()[::-1]
    counts_s = label_sorted['Count'].tolist()[::-1]
    display_labels = [f'{label_cn.get(l, l)}\n({l})' for l in labels_s]
    colors_bar = []
    for l in labels_s:
        if 'sexual' in l: colors_bar.append('#e74c3c')
        elif l == 'positive': colors_bar.append('#0d9488')
        elif l in ['price_complaint', 'billing_credit_issue']: colors_bar.append('#e67e22')
        elif l in ['server_delay', 'quality_issue']: colors_bar.append('#d6336c')
        elif l in ['feature_request', 'feature_availability']: colors_bar.append('#4c8bf5')
        else: colors_bar.append('#7c5cbf')
    bars = ax.barh(display_labels, counts_s, color=colors_bar, height=0.6, edgecolor='white')
    for bar, val in zip(bars, counts_s):
        ax.text(bar.get_width() + max(counts_s) * 0.01, bar.get_y() + bar.get_height() / 2,
                str(val), ha='left', va='center', fontsize=10, fontweight='bold', color='#333')
    ax.set_title('话题标签发言量排名（14 个标签）', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_xlabel('发言条数', fontsize=10, color='#555')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=9); ax.set_xlim(0, max(counts_s) * 1.15)
    ax.grid(axis='x', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    c1 = save_chart(fig, '_d3_label_bar.png')

    fig, ax = plt.subplots(figsize=(9, 5))
    anom_sorted = anomaly_df.sort_values('Change %', ascending=False)
    anom_labels = anom_sorted['Label'].tolist()
    anom_display = [label_cn.get(l, l) for l in anom_labels]
    baseline = anom_sorted['Baseline %'].tolist()
    latest = anom_sorted['Latest %'].tolist()
    changes = anom_sorted['Change %'].tolist()
    x = np.arange(len(anom_labels))
    w = 0.35
    ax.bar(x - w / 2, baseline, w, label='基准期（Baseline）', color='#b0bec5', edgecolor='white')
    ax.bar(x + w / 2, latest, w, label='最近期（Latest）', color='#d6336c', edgecolor='white')
    for i in range(min(3, len(changes))):
        ch = changes[i]
        sign = '+' if ch >= 0 else ''
        ax.annotate(f'{sign}{ch:.0f}%', (x[i] + w / 2, latest[i]),
                    textcoords="offset points", xytext=(0, 8), ha='center',
                    fontsize=9, fontweight='bold', color='#d6336c')
    ax.set_xticks(x)
    ax.set_xticklabels(anom_display, rotation=35, ha='right', fontsize=8)
    ax.set_title('话题趋势异动：基准期 vs 最近期（%）', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_ylabel('占比 %', fontsize=10, color='#555')
    ax.legend(fontsize=10, framealpha=0.9)
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555')
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    plt.tight_layout()
    c2 = save_chart(fig, '_d3_anomaly.png')

    fig, ax = plt.subplots(figsize=(9, 3.8))
    weeks_x = weekly_total.index.astype(str).tolist()
    weeks_short = [w[5:10] for w in weeks_x]
    ax.plot(weeks_short, weekly_total.values, color='#4c8bf5', linewidth=2.5, marker='o', markersize=5)
    ax.fill_between(weeks_short, weekly_total.values, alpha=0.1, color='#4c8bf5')
    for i, v in enumerate(weekly_total.values):
        if i % 2 == 0:
            ax.text(i, v + max(weekly_total.values) * 0.02, str(v), ha='center', va='bottom',
                    fontsize=8, color='#333', fontweight='bold')
    ax.set_title('社区周发言量趋势', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_ylabel('发言条数', fontsize=10, color='#555')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=8)
    plt.xticks(rotation=45, ha='right')
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    plt.tight_layout()
    c3 = save_chart(fig, '_d3_weekly.png')

    fig, ax = plt.subplots(figsize=(9, 4.5))
    focus_cn = {'price_complaint': '价格抱怨', 'server_delay': '服务器延迟',
                'feature_request': '功能需求', 'quality_issue': '质量问题',
                'censorship_filter': '审核过滤', 'positive': '正面评价'}
    focus_colors = {'price_complaint': '#e67e22', 'server_delay': '#d6336c',
                    'feature_request': '#4c8bf5', 'quality_issue': '#7c5cbf',
                    'censorship_filter': '#e74c3c', 'positive': '#0d9488'}
    weeks_short2 = [w[5:10] for w in weeks_sorted]
    for lb in focus_labels:
        ax.plot(weeks_short2, weekly_label[lb], label=focus_cn[lb], color=focus_colors[lb],
                linewidth=2, marker='o', markersize=3)
    ax.set_title('重点话题周趋势（6 个关键标签）', fontsize=14, fontweight='bold', color='#333', pad=12)
    ax.set_ylabel('发言条数', fontsize=10, color='#555')
    ax.legend(fontsize=9, loc='upper right', framealpha=0.9, ncol=2)
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=8)
    plt.xticks(rotation=45, ha='right')
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    plt.tight_layout()
    c4 = save_chart(fig, '_d3_weekly_labels.png')

    fig, ax = plt.subplots(figsize=(7.5, 3.5))
    pp_labels_list = [p[0] for p in pain_freq]
    pp_display = [pp_cn.get(l, l) for l in pp_labels_list]
    pp_vals = [p[1] for p in pain_freq]
    pp_colors = ['#e67e22', '#868e96', '#4c8bf5', '#7c5cbf', '#d6336c'][:len(pp_labels_list)]
    bars = ax.bar(pp_display, pp_vals, color=pp_colors, width=0.5, edgecolor='white')
    for bar, val in zip(bars, pp_vals):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + max(pp_vals) * 0.01,
                str(val), ha='center', va='bottom', fontsize=12, fontweight='bold', color='#333')
    ax.set_title('用户画像痛点词频', fontsize=13, fontweight='bold', color='#333', pad=10)
    ax.set_ylabel('用户数', fontsize=10, color='#555')
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=10)
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    c5 = save_chart(fig, '_d3_pain.png')

    fig, ax = plt.subplots(figsize=(9, 4))
    top6 = ['price_complaint', 'server_delay', 'feature_request', 'quality_issue', 'censorship_filter', 'positive']
    top6_cn = [label_cn[l] for l in top6]
    top6_colors = ['#e67e22', '#d6336c', '#4c8bf5', '#7c5cbf', '#a855f7', '#0d9488']
    month_vals = {l: [monthly_label[m].get(l, 0) for m in months] for l in top6}
    bottom = np.zeros(len(months))
    for lb, cn, clr in zip(top6, top6_cn, top6_colors):
        vals = np.array(month_vals[lb])
        ax.bar(months, vals, bottom=bottom, color=clr, label=cn, edgecolor='white', width=0.4)
        for i, (v, b) in enumerate(zip(vals, bottom)):
            if v > 100:
                ax.text(i, b + v / 2, str(v), ha='center', va='center', fontsize=8, color='white', fontweight='bold')
        bottom += vals
    ax.set_title('月度话题结构变化（Top 6 标签）', fontsize=13, fontweight='bold', color='#333', pad=10)
    ax.set_ylabel('发言条数', fontsize=10, color='#555')
    ax.legend(fontsize=9, loc='upper right', framealpha=0.9, ncol=2)
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.spines['left'].set_color('#ddd'); ax.spines['bottom'].set_color('#ddd')
    ax.tick_params(colors='#555', labelsize=10)
    ax.grid(axis='y', color='#eee', linewidth=0.8); ax.set_axisbelow(True)
    c6 = save_chart(fig, '_d3_monthly.png')

    print('[维度3] 图表生成完毕', flush=True)

    ws = wb.create_sheet('维度3-痛点话题趋势分析')
    ws.sheet_properties.tabColor = '7C5CBF'
    for i in range(1, 14):
        ws.column_dimensions[get_column_letter(i)].width = 14
    ws.column_dimensions['A'].width = 20

    r = 1
    write_section_title(ws, r, f'{product} 维度3：痛点 + 话题分布 + 时间趋势分析')
    r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
    cell = ws.cell(row=r, column=1,
                   value=f'数据范围 {date_range_str}  |  总发言 {len(df_comments)} 条  |  有效发言 {total_valid} 条  |  14 个话题标签')
    cell.font = Font(name='Microsoft YaHei', size=10, color='888888')
    cell.alignment = Alignment(horizontal='left')

    r += 2
    write_sub_title(ws, r, '1. 话题标签发言量排名')
    r += 1
    for j, h in enumerate(['标签', '中文名称', '发言数', '占比'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 5))
    ws.row_dimensions[r].height = 26

    for _, row_data in label_sorted.iterrows():
        r += 1
        lb = row_data['Label']
        cnt = int(row_data['Count'])
        pct = round(cnt / total_label_sum * 100, 1) if total_label_sum > 0 else 0
        vals = [lb, label_cn.get(lb, lb), cnt, f'{pct}%']
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        bg = 'FDE8EF' if 'sexual' in lb else None
        style_data(ws, r, range(1, 5), bg=bg)
        if 'sexual' in lb:
            ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color='E74C3C')
            ws.cell(row=r, column=2).font = Font(name='Microsoft YaHei', bold=True, size=10, color='E74C3C')
        ws.row_dimensions[r].height = 22

    r += 2
    img = XlImage(c1); img.width, img.height = 520, 310
    ws.add_image(img, f'A{r}'); r += 19

    write_sub_title(ws, r, '2. 话题趋势异动（Baseline vs Latest）')
    r += 1
    for j, h in enumerate(['标签', '中文名称', '基准期占比', '最近期占比', '变化幅度', '方向'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 7), bg=HEADER_BG2)
    ws.row_dimensions[r].height = 26

    anom_sorted_final = anomaly_df.sort_values('Change %', ascending=False)
    for _, row_data in anom_sorted_final.iterrows():
        r += 1
        lb = row_data['Label']
        change = row_data['Change %']
        sign = '+' if change >= 0 else ''
        vals = [lb, label_cn.get(lb, lb), f'{row_data["Baseline %"]}%',
                f'{row_data["Latest %"]}%', f'{sign}{change:.1f}%', row_data['Direction']]
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        bg = 'FDE8EF' if abs(change) > 50 else ('FFF8E1' if abs(change) > 30 else None)
        style_data(ws, r, range(1, 7), bg=bg)
        if abs(change) > 50:
            ws.cell(row=r, column=5).font = Font(name='Microsoft YaHei', bold=True, size=10, color='E74C3C')
        elif abs(change) > 30:
            ws.cell(row=r, column=5).font = Font(name='Microsoft YaHei', bold=True, size=10, color='E67E22')
        ws.row_dimensions[r].height = 22

    r += 2
    img = XlImage(c2); img.width, img.height = 520, 290
    ws.add_image(img, f'A{r}'); r += 18

    write_sub_title(ws, r, '3. 月度话题结构变化')
    r += 1
    headers3 = ['标签', '中文名称'] + months + ['趋势']
    for j, h in enumerate(headers3, 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, len(headers3) + 1))
    ws.row_dimensions[r].height = 26

    for lb in key_labels:
        r += 1
        m_vals = [monthly_label[m].get(lb, 0) for m in months]
        if m_vals and m_vals[0] > 0:
            trend_pct = round((m_vals[-1] - m_vals[0]) / m_vals[0] * 100, 0)
            trend = f'+{trend_pct}%' if trend_pct > 0 else f'{trend_pct}%'
        else:
            trend = 'N/A'
        vals = [lb, label_cn.get(lb, lb)] + m_vals + [trend]
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, len(headers3) + 1))
        ws.row_dimensions[r].height = 22

    r += 2
    img = XlImage(c3); img.width, img.height = 520, 225
    ws.add_image(img, f'A{r}'); r += 14
    img = XlImage(c4); img.width, img.height = 520, 265
    ws.add_image(img, f'A{r}'); r += 16
    img = XlImage(c6); img.width, img.height = 520, 240
    ws.add_image(img, f'A{r}'); r += 15

    write_sub_title(ws, r, '4. 用户画像痛点分布')
    r += 1
    for j, h in enumerate(['痛点', '用户数', '占有痛点用户比例'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 4), bg=HEADER_BG2)
    ws.row_dimensions[r].height = 26

    total_pain_users = len(df_profiles[df_profiles['Pain Points'].notna() & (df_profiles['Pain Points'] != '')])
    pp_colors_map = {'cost': 'FFF3E0', 'quality': 'FDE8EF', 'performance': 'EDE5F5',
                     'server': 'E3EFFE', 'ux': 'EBEDEF'}
    for tag, cnt in pain_freq:
        r += 1
        pct = round(cnt / total_pain_users * 100, 1) if total_pain_users > 0 else 0
        vals = [pp_cn.get(tag, tag), cnt, f'{pct}%']
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 4), bg=pp_colors_map.get(tag))
        ws.row_dimensions[r].height = 22

    r += 2
    write_sub_title(ws, r, '5. 各层级 Top 5 痛点')
    r += 1
    for j, h in enumerate(['层级', '#1', '#2', '#3', '#4', '#5'], 1):
        ws.cell(row=r, column=j, value=h)
    style_header(ws, r, range(1, 7))
    ws.row_dimensions[r].height = 26

    for t in ['S', 'A', 'B', 'C']:
        r += 1
        tops = pain_by_tier[t]
        vals = [f'{t}-Tier'] + [f'{pp_cn.get(tag, tag)} ({cnt})' for tag, cnt in tops[:5]]
        while len(vals) < 6:
            vals.append('')
        for j, v in enumerate(vals, 1):
            ws.cell(row=r, column=j, value=v)
        style_data(ws, r, range(1, 7), bg=TIER_BG[t])
        ws.cell(row=r, column=1).font = Font(name='Microsoft YaHei', bold=True, size=10, color=TIER_COLORS[t])
        ws.row_dimensions[r].height = 24

    r += 2
    img = XlImage(c5); img.width, img.height = 430, 210
    ws.add_image(img, f'A{r}'); r += 13

    write_section_title(ws, r, '分析结论')

    top1_label = label_sorted.iloc[0]['Label']
    top1_count = int(label_sorted.iloc[0]['Count'])
    top1_pct = round(top1_count / total_label_sum * 100, 1) if total_label_sum > 0 else 0
    top1_cn = label_cn.get(top1_label, top1_label)
    top3_labels = label_sorted.head(3)
    top3_str = '、'.join([f'{label_cn.get(rr["Label"], rr["Label"])}（{int(rr["Count"])}条）' for _, rr in top3_labels.iterrows()])
    dec_total = sum(monthly_label.get(months[0], {}).values()) if months else 0
    feb_total = sum(monthly_label.get(months[-1], {}).values()) if months else 0
    trend_desc = '上升' if feb_total > dec_total else '下降'
    trend_pct_val = abs(round((feb_total - dec_total) / dec_total * 100, 0)) if dec_total > 0 else 0
    top_pain = pain_freq[0] if pain_freq else ('N/A', 0)
    top_pain_cn = pp_cn.get(top_pain[0], top_pain[0])
    anom_top = anom_sorted_final.iloc[0] if len(anom_sorted_final) > 0 else None
    anom_top_cn = label_cn.get(anom_top['Label'], anom_top['Label']) if anom_top is not None else ''
    anom_top_change = anom_top['Change %'] if anom_top is not None else 0
    anom_change_str = f'+{anom_top_change:.1f}' if anom_top_change > 0 else f'{anom_top_change:.1f}'

    conclusions = [
        f'1. 话题分布高度集中：{top1_cn}（{top1_label}）以 {top1_count} 条（{top1_pct}%）高居首位。Top 3 标签为 {top3_str}，头部话题占据了绝大部分讨论量，社区讨论的多样性有限。',
        f'2. 社区活跃度从首月到末月整体{trend_desc}了约 {trend_pct_val}%。周趋势图显示社区参与度的变化轨迹，需关注是否存在产品更新或运营事件驱动的波动。',
        f'3. 异动方面，{anom_top_cn}（{anom_top["Label"] if anom_top is not None else ""}）变化幅度最大（{anom_change_str}%），值得重点关注其背后的驱动因素。',
        f'4. 痛点结构：{top_pain_cn}（{top_pain[1]} 人）是首要痛点，各层级痛点排序存在一定差异，S-Tier 核心用户的关注点可能与大盘有所不同，反映了深度用户对产品能力的更高要求。',
        f'5. 6 个关键话题的周趋势显示，正面评价（positive）始终保持领先，说明社区整体情绪偏正向，但负面话题（价格、质量、服务器）的波动需持续监控。',
    ]
    for c in conclusions:
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)
        cell = ws.cell(row=r, column=1, value=c)
        cell.font = Font(name='Microsoft YaHei', size=10, color='444444')
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
        ws.row_dimensions[r].height = 42


# =====================================================================
# 主流程
# =====================================================================

def derive_product_name(input_path):
    base = os.path.splitext(os.path.basename(input_path))[0]
    for sep in ['_Discord_Analysis_Report', '_Discord', '_Analysis_Report', '_report']:
        if sep in base:
            return base.split(sep)[0]
    return base


def derive_date_range(df_summary):
    try:
        val = str(df_summary[df_summary['Metric'] == 'Date Range']['Value'].values[0])
        if ' ~ ' in val:
            start, end = val.split(' ~ ')
            return f"{start.strip().replace('-', '.')} - {end.strip().replace('-', '.')}"
        return val
    except Exception:
        return '（未知日期范围）'


def parse_args():
    ap = argparse.ArgumentParser(
        description='Discord 综合分析报告 → 维度1/2/3 可视化维度报告（合并版）')
    ap.add_argument('--input', '-i', required=True,
                    help='输入：tag_and_user_profile_report.py 产出的综合分析报告 xlsx')
    ap.add_argument('--output', '-o', default=None,
                    help='输出 xlsx 路径，缺省时根据产品名自动生成')
    ap.add_argument('--product', '-p', default=None,
                    help='产品名（用于报告标题），缺省时根据输入文件名推断')
    return ap.parse_args()


def main():
    args = parse_args()
    in_path = os.path.abspath(args.input)
    product = args.product or derive_product_name(in_path)
    if args.output:
        out_path = os.path.abspath(args.output)
    else:
        out_path = os.path.join(os.path.dirname(in_path), f'{product}_Discord_维度分析报告.xlsx')

    print(f"读取综合报告: {in_path}", flush=True)
    df_profiles = pd.read_excel(in_path, sheet_name='User Profiles')
    df_summary = pd.read_excel(in_path, sheet_name='Summary')
    df_labels = pd.read_excel(in_path, sheet_name='Label Distribution')
    df_anomaly = pd.read_excel(in_path, sheet_name='Anomaly Report')
    df_comments = pd.read_excel(in_path, sheet_name='Comment Labels')

    date_range_str = derive_date_range(df_summary)
    print(f"产品: {product} | 日期范围: {date_range_str} | 用户 {len(df_profiles)} | 消息 {len(df_comments)}", flush=True)

    chart_dir = tempfile.mkdtemp(prefix='dim_charts_')
    chart_paths = []
    wb = Workbook()

    try:
        build_dim1(wb, df_profiles, df_summary, product, date_range_str, chart_dir, chart_paths)
        build_dim2(wb, df_profiles, product, date_range_str, chart_dir, chart_paths)
        build_dim3(wb, df_profiles, df_labels, df_anomaly, df_comments, product, date_range_str, chart_dir, chart_paths)

        print(f"保存维度报告: {out_path}", flush=True)
        wb.save(out_path)
        print(f"\n完成! {out_path}", flush=True)
    finally:
        for p in chart_paths:
            try:
                os.remove(p)
            except Exception:
                pass
        try:
            os.rmdir(chart_dir)
        except Exception:
            pass


if __name__ == '__main__':
    main()
