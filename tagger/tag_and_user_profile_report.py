"""
Discord 聊天记录 - 打标 + 用户画像 + 报告生成（通用版）

输入：discord_scraper 抓取得到的 chat JSON
输出：包含 7 个 sheet 的综合分析 Excel 报告
  - User Profiles          : 全量用户画像（活跃度、技术水平、痛点、HVU 分数等）
  - HVU Users              : 高价值用户清单（S/A/B 档）
  - Comment Labels         : 每条消息的标签结果
  - Label Distribution     : 标签分布统计
  - Anomaly Report         : 最新月份相对整体基线的标签变化
  - High Value Insights    : Top 10 高分用户摘要
  - Summary                : 总览指标

使用方法：
    python tag_and_user_profile_report.py --input civitai_chat.json
    python tag_and_user_profile_report.py --input dreamina_chat.json --output dreamina_report.xlsx

说明：
  - 打标关键词、HVU 评分公式、分级阈值与原版逐字一致，结果可复现
  - 仅 I/O 路径参数化，核心算法未做任何改动
"""

import argparse
import json
import os
import sys
from collections import Counter

import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')


# =====================================================================
# 1. 关键词词典（与原版完全一致，决定打标结果）
# =====================================================================

SPAM_KEYWORDS = {'nice', 'lol', 'lmao', 'haha', '😂', '👍', '❤️', '🔥',
                 'ok', 'cool', 'wow', 'omg', 'btw', 'wdym', 'imo', 'fyi'}

COMMENT_LABELS = {
    'price_complaint': ['expensive', 'too expensive', 'cost', 'price', 'not worth', 'overpriced', 'rip off', 'scam', 'money', 'pricing'],
    'quality_issue': ['broken', 'bad', 'wrong', 'ugly', 'deformed', 'artifact', 'distorted', 'mess', 'fail', 'error', 'bug', 'poor quality', 'terrible', 'worst', 'low quality', 'bad quality'],
    'server_delay': ['slow', 'waiting', 'queue', 'timeout', 'lag', 'server down', 'connection', 'not responding', 'stuck', 'freeze', 'loading', 'crash'],
    'feature_request': ['feature', 'request', 'suggestion', 'would be nice', 'please add', 'could you', 'should have', 'need', 'want', 'missing', 'hope'],
    'positive': ['love', 'great', 'awesome', 'amazing', 'excellent', 'fantastic', 'perfect', 'best', 'good', 'thanks', 'thank you', 'wonderful', 'beautiful', 'impressive', 'incredible'],
    'tutorial': ['how to', 'tutorial', 'guide', 'help', 'explain', 'learn', 'beginner', 'newbie', 'first time', 'tips', 'advice'],
    'comparison': [
        'better than', 'worse than', 'compare', 'vs', 'versus',
        'alternative', 'compared to', 'competitor', 'other tool', 'different from',
        'midjourney', 'stable diffusion', 'dall-e', 'runway', 'runwayml',
        'sora', 'sora.gpt', 'pika', 'kling', 'klingai', 'seaart',
        'hailuo', 'vidu', 'dreamina', 'capcut', 'luma', 'genmo',
        'pixverse', 'haiper', 'higgsfield',
        'labs.google', 'loom', 'veed', 'fotor', 'clipchamp',
        'kapwing', 'lovart', 'liblib', 'davinci resolve', 'opus clip',
        'krea.ai', 'mwdia.io', 'imagineart', 'descript', 'vidnoz',
        'filmora', '123apps', 'pictory.ai', 'vizard.ai', 'remini',
        'creatify.ai', 'wevideo', 'deepswap', 'fliki', 'reface',
        'animaker', 'vivago', 'zeemo', 'animoto', 'lumen5',
        'designs.ai', 'visla', 'zmo.ai', 'hitfilm', 'waymark',
        'flora', 'moovly', 'suno', 'pollo.ai', 'openart',
        'invideo', 'deevidai', 'voicemod', 'mureka', 'moises.ai',
        'brain.fm', 'vmake', 'flexclip', 'landr', 'udio',
        'tapnow', 'freebeat.ai', 'loudly', 'medeo', 'tunee',
        'kaiber', 'soundraw', 'neural frames', 'musicfy', 'mubert',
        'claila', 'suno.cn', 'oiioii', 'rotorvideos', 'plazmapunk',
    ],
    'billing_credit_issue': ['credit', 'credits', 'insufficient credits', 'refund', 'refunded', 'expire', 'expiration', 'annual subscription', 'monthly', 'plan', 'billing'],
    'feature_availability': ['feature missing', 'not available', 'mobile app', 'off-peak hours', 'unlimited mode', 'slider', 'toggle', "button isn't working", 'same issue'],
    'censorship_filter': ['censored', 'filter', 'guidelines', 'violation', 'blocked', 'safety setting', 'safety tier', 'nsfw'],
    'model_version_discussion': ['new model', 'new version', 'update', 'v2', 'v3', 'v4', 'upgrade', 'latest version', 'old version', 'rollback'],
    'sexual_explicit': ['nsfw', 'nude', 'nudity', 'sexual content', 'explicit', 'adult only', '18+'],
    'sexual_suggestive': ['bikini', 'lingerie', 'boob', 'boobs', 'breast', 'breasts', 'provoking attire'],
    'sexual_policy_discussion': ['censored', 'filter', 'blocked', 'guidelines', 'violation', 'nsfw not welcome'],
}

TECHNICAL_TERMS_FLAT = ['prompt', 'negative prompt', 'sampling', 'sampler', 'euler', 'dpm++', 'ddim', 'karras',
    'steps', 'cfg', 'scale', 'denoise', 'seed', 'batch size', 'clip skip', 'vae', 'checkpoint', 'render',
    'controlnet', 'lora', 'training', 'fine-tune', 'embeddings', 'ipadapter', 'canny', 'depth', 'pose',
    'inpainting', 'outpainting', 'img2img', 'txt2img', 'sdxl', 'sd1.5', 'flux', 'comfyui', 'a1111', 'forge']

USER_TYPE_KW = {
    'professional_user': ['code', 'python', 'script', 'api', 'github', 'workflow', 'automate', 'batch',
        'programming', 'client', 'commission', 'portfolio', 'commercial', 'project', 'job', 'brief',
        'deliverable', 'business', 'production', 'pipeline'],
    'enthusiast_casual': ['love', 'awesome', 'cool', 'try', 'testing', 'fun', 'enjoy', 'hobby',
        'newbie', 'first time', 'simple', 'basic'],
}

PROMPT_STYLE_KW = {
    'long-prompt': ['detailed', 'complex', 'specific', 'comprehensive', 'elaborate'],
    'short-prompt': ['simple', 'quick', 'fast', 'short', 'basic', 'minimal'],
}

AESTHETIC_KW = {
    'anime': ['anime', 'manga', '2d', 'illustration', 'sketch', 'chibi', 'waifu', 'comic', 'cartoon'],
    'realistic': ['photorealistic', 'realistic', 'photo', 'portrait', '3d render', 'cinematic', 'dslr', '8k', 'hdr'],
    'design': ['ui', 'logo', 'icon', 'poster', 'brand', 'typography', 'graphic', 'minimalist', 'banner'],
    'artistic': ['oil painting', 'watercolor', 'concept art', 'digital art', 'artstation', 'surreal', 'abstract'],
}

PAIN_KW = {
    'quality': ['broken', 'deformed', 'ugly', 'distorted', 'artifact', 'blurry', 'low quality', 'bad quality', 'poor quality', 'wrong', 'terrible', 'worst'],
    'performance': ['slow', 'crash', 'error', 'fail', 'loading', 'waiting', 'stuck', 'freeze', 'lag', 'not responding'],
    'server': ['server', 'down', 'timeout', 'connection', 'api', 'rate limit', 'queue', 'network', 'offline'],
    'cost': ['expensive', 'cost', 'price', 'subscription', 'pay', 'credit', 'free', 'limit', 'quota', 'billing', 'overpriced', 'money', 'pricing'],
    'ux': ['confusing', 'hard to use', 'interface', 'ui', 'complicated', 'cluttered', 'bad ui'],
}

CONSTRUCTIVE = ['suggest', 'please', 'could', 'would be nice', 'feature', 'request', 'improvement',
                'better', 'solution', 'recommend', 'should add', 'hope', 'wish', 'need', 'want', 'would love']

REGION_KW = {
    'en-US': ['usd', 'american', 'usa', 'est', 'pst', 'america'],
    'en-GB': ['gbp', 'uk', 'british', 'london', 'england'],
    'ja-JP': ['yen', 'jpy', 'japanese', 'tokyo'],
    'ko-KR': ['won', 'korean', 'seoul'],
    'zh-CN': ['cny', 'china', '中国', '中文'],
    'de-DE': ['german', 'germany'],
    'fr-FR': ['french', 'france'],
}

LANG_KW = {'zh-CN': ['中文', '我', '你', '的', '是'], 'ja-JP': ['です', 'ます'], 'ko-KR': ['한국', '입니다']}


# =====================================================================
# 2. 打标 / 画像 / HVU 评分 函数（与原版完全一致）
# =====================================================================

def tl(text):
    return str(text).lower()


def kw_hits(text, kws):
    return sum(1 for k in kws if k.lower() in tl(text))


def is_spam(c, wc):
    if wc <= 3:
        return True
    if sum(1 for k in SPAM_KEYWORDS if k in tl(c)) >= 2 and wc <= 10:
        return True
    return False


def is_valid(c, spam):
    return (not spam) and len(str(c)) > 20


def get_labels(text):
    t = tl(text)
    labels = []
    for lb, kws in COMMENT_LABELS.items():
        if any(k.lower() in t for k in kws):
            labels.append(lb)
    if 'sexual_explicit' in labels and 'sexual_policy_discussion' in labels:
        if any(w in t for w in ['why', 'blocked', 'censored', 'guideline', 'violation']):
            if not any(w in t for w in ['nude', 'nudity', 'sexual content', 'adult only']):
                labels.remove('sexual_explicit')
    if 'sexual_suggestive' in labels and 'sexual_policy_discussion' in labels:
        labels.remove('sexual_suggestive')
    return ', '.join(labels) if labels else ''


def tech_level(texts):
    at = ' '.join([tl(t) for t in texts])
    c = sum(1 for term in TECHNICAL_TERMS_FLAT if term in at)
    if c >= 5:
        return 'expert'
    if c >= 2:
        return 'intermediate'
    if c >= 1:
        return 'beginner'
    return 'none'


def user_type(texts):
    at = ' '.join([tl(t) for t in texts])
    return 'professional_user' if kw_hits(at, USER_TYPE_KW['professional_user']) >= 2 else 'enthusiast_casual'


def prompt_style(texts):
    at = ' '.join([tl(t) for t in texts])
    lh = kw_hits(at, PROMPT_STYLE_KW['long-prompt'])
    sh = kw_hits(at, PROMPT_STYLE_KW['short-prompt'])
    if lh > sh and lh >= 2:
        return 'long-prompt'
    if sh > lh and sh >= 2:
        return 'short-prompt'
    return 'mixed'


def aesthetic(texts):
    at = ' '.join([tl(t) for t in texts])
    found = [s for s, kws in AESTHETIC_KW.items() if any(k in at for k in kws)]
    return ', '.join(found) if found else 'general'


def pain_points(texts):
    at = ' '.join([tl(t) for t in texts])
    return ', '.join([p for p, kws in PAIN_KW.items() if any(k in at for k in kws)]) or ''


def language(texts):
    at = ' '.join(texts)
    for lang, kws in LANG_KW.items():
        if any(k in at for k in kws):
            return lang
    return 'en-US'


def region(texts):
    at = ' '.join([tl(t) for t in texts])
    for r, kws in REGION_KW.items():
        if any(k in at for k in kws):
            return r
    return 'unknown'


def timezone(dates):
    if not dates:
        return 'unknown'
    peak = Counter([d.hour for d in dates]).most_common(1)[0][0]
    if 5 <= peak <= 10:
        return 'UTC+8'
    if 12 <= peak <= 15:
        return 'PST'
    if 1 <= peak <= 3:
        return 'CET'
    return 'unknown'


def active_freq(n, d1, d2):
    if n == 1:
        return 'one-time'
    span = max((d2 - d1).days + 1, 1)
    mpd = n / span
    if mpd >= 5:
        return 'very-high'
    if mpd >= 2:
        return 'high'
    if mpd >= 0.5:
        return 'medium'
    return 'low'


def hvu_score(tl_, ut, af, texts):
    ts = {'expert': 0.30, 'intermediate': 0.18, 'beginner': 0.09, 'none': 0}
    us = {'professional_user': 0.20, 'enthusiast_casual': 0.08}
    fs = {'very-high': 1.0, 'high': 0.8, 'medium': 0.5, 'low': 0.3, 'one-time': 0.1}
    pro = ts.get(tl_, 0) + us.get(ut, 0.08)
    act = fs.get(af, 0) * 0.30
    at = ' '.join([tl(t) for t in texts])
    ci = sum(1 for ind in CONSTRUCTIVE if ind in at)
    con = min(1.0, ci / 3) * 0.20
    return round(pro + act + con, 4)


def hvu_tier(s):
    if s >= 0.70:
        return 'S'
    if s >= 0.50:
        return 'A'
    if s >= 0.30:
        return 'B'
    if s >= 0.10:
        return 'C'
    return 'D'


# =====================================================================
# 3. 主流程
# =====================================================================

def parse_args():
    ap = argparse.ArgumentParser(
        description='Discord chat JSON → 打标 + 用户画像 + 综合分析报告',
    )
    ap.add_argument('--input', '-i', required=True,
                    help='输入 JSON 路径（discord_scraper 输出）')
    ap.add_argument('--output', '-o', default=None,
                    help='输出 Excel 路径，缺省时根据输入文件名自动生成')
    return ap.parse_args()


def default_output_path(input_path):
    base = os.path.splitext(os.path.basename(input_path))[0]
    base = base.replace('_chat', '').replace('_messages', '')
    return os.path.join(os.path.dirname(os.path.abspath(input_path)),
                        f'{base}_Discord_Analysis_Report.xlsx')


def main():
    args = parse_args()
    in_path = os.path.abspath(args.input)
    out_path = os.path.abspath(args.output) if args.output else default_output_path(in_path)

    print(f"[1/4] 加载 JSON: {in_path}")
    with open(in_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    messages = data.get('messages', [])
    rows = []
    for m in messages:
        content = m.get('content', '') or ''
        rows.append({
            'author_id': m['author']['id'],
            'author': m['author'].get('name', ''),
            'date': m['timestamp'][:19],
            'content': content,
            'word_count': len(content.split()),
        })

    df = pd.DataFrame(rows)
    df['date'] = pd.to_datetime(df['date'])
    print(f"  总消息: {len(df)}, 独立用户: {df['author_id'].nunique()}")

    print(f"[2/4] 打标（共 {len(df)} 条，请稍等）...")
    df['is_spam'] = df.apply(lambda r: is_spam(r['content'], r['word_count']), axis=1)
    df['is_valid'] = df.apply(lambda r: is_valid(r['content'], r['is_spam']), axis=1)
    df['labels'] = df['content'].apply(get_labels)
    print(f"  水贴: {df['is_spam'].sum()}, 有效: {df['is_valid'].sum()}")

    print("[3/4] 用户画像（请稍等）...")
    profiles = []
    count = 0
    for uid, g in df.groupby('author_id'):
        texts = g['content'].tolist()
        dates = g['date'].tolist()
        n = len(g)
        tl_ = tech_level(texts)
        ut = user_type(texts)
        af = active_freq(n, min(dates), max(dates))
        sc = hvu_score(tl_, ut, af, texts)
        profiles.append({
            'User ID': uid, 'Username': g['author'].iloc[0], 'Total Messages': n,
            'Active Frequency': af, 'Timezone': timezone(dates), 'Language': language(texts),
            'Region': region(texts), 'User Type': ut,
            'Has Sexual Content': any('sexual_explicit' in str(l) or 'sexual_suggestive' in str(l) for l in g['labels']),
            'Technical Level': tl_, 'Prompt Style': prompt_style(texts), 'Aesthetic': aesthetic(texts),
            'Pain Points': pain_points(texts), 'HVU Score': sc, 'HVU Tier': hvu_tier(sc),
        })
        count += 1
        if count % 2000 == 0:
            print(f"  已处理 {count} 用户...")

    df_p = pd.DataFrame(profiles)
    tc = df_p['HVU Tier'].value_counts()
    for t in ['S', 'A', 'B', 'C', 'D']:
        print(f"  {t}-Tier: {tc.get(t, 0)}")

    cl_v = df[df['is_valid']].copy()
    all_lb = []
    for ls in cl_v['labels']:
        if ls:
            all_lb.extend([l.strip() for l in ls.split(',')])
    ld = Counter(all_lb)
    df_ld = pd.DataFrame(ld.most_common(), columns=['Label', 'Count'])
    df_ld['Percentage'] = (df_ld['Count'] / len(cl_v) * 100).round(1) if len(cl_v) > 0 else 0

    cl_v['Month'] = cl_v['date'].dt.to_period('M').astype(str)
    months = sorted(cl_v['Month'].unique())
    cl_v['ll'] = cl_v['labels'].apply(lambda s: [l.strip() for l in s.split(',') if l.strip()] if s else [])
    bc = Counter()
    for ll in cl_v['ll']:
        bc.update(ll)
    tv = len(cl_v)
    lm = months[-1] if months else ''
    ld_ = cl_v[cl_v['Month'] == lm]
    lc = Counter()
    for ll in ld_['ll']:
        lc.update(ll)
    lt = len(ld_)
    kl = [l for l, _ in ld.most_common(14)]
    anom = []
    for lb in kl:
        bp = round(bc.get(lb, 0) / tv * 100, 1) if tv > 0 else 0
        lp = round(lc.get(lb, 0) / lt * 100, 1) if lt > 0 else 0
        ch = round((lp - bp) / bp * 100, 1) if bp > 0 else 0
        anom.append({'Label': lb, 'Baseline %': f'{bp}%', 'Latest %': f'{lp}%',
                     'Change %': f'{ch:+.1f}%', 'Direction': 'up' if ch > 0 else 'down'})
    df_anom = pd.DataFrame(anom)

    print(f"[4/4] 保存 Excel: {out_path}")
    with pd.ExcelWriter(out_path, engine='openpyxl') as w:
        df_p.to_excel(w, sheet_name='User Profiles', index=False)
        df_p[df_p['HVU Tier'].isin(['S', 'A', 'B'])].sort_values('HVU Score', ascending=False).to_excel(
            w, sheet_name='HVU Users', index=False)
        df[['author_id', 'date', 'content', 'labels', 'is_spam', 'is_valid', 'word_count']].rename(
            columns={'author_id': 'Author ID', 'date': 'Date', 'content': 'Content',
                     'labels': 'Labels', 'is_spam': 'Is Spam', 'is_valid': 'Is Valid',
                     'word_count': 'Word Count'}
        ).to_excel(w, sheet_name='Comment Labels', index=False)
        df_ld.to_excel(w, sheet_name='Label Distribution', index=False)
        df_anom.to_excel(w, sheet_name='Anomaly Report', index=False)
        top10 = df_p.nlargest(10, 'HVU Score')
        ins = [{'User': r['Username'], 'HVU Score': r['HVU Score'], 'Tier': r['HVU Tier'],
                'Messages': r['Total Messages'], 'Tech Level': r['Technical Level'],
                'Pain Points': r['Pain Points']} for _, r in top10.iterrows()]
        pd.DataFrame(ins).to_excel(w, sheet_name='High Value Insights', index=False)
        sx = df_p[df_p['Has Sexual Content'] == True]
        sm = pd.DataFrame({
            'Metric': ['Total Messages', 'Total Users', 'Valid Messages', 'Spam Messages', 'Date Range',
                       'S-Tier', 'A-Tier', 'B-Tier', 'C-Tier', 'D-Tier', 'HVU Count (C+)',
                       'Sexual Users', 'Sexual Ratio'],
            'Value': [len(df), len(df_p), int(df['is_valid'].sum()), int(df['is_spam'].sum()),
                      f"{df['date'].min().strftime('%Y-%m-%d')} ~ {df['date'].max().strftime('%Y-%m-%d')}",
                      tc.get('S', 0), tc.get('A', 0), tc.get('B', 0), tc.get('C', 0), tc.get('D', 0),
                      sum(tc.get(t, 0) for t in ['S', 'A', 'B', 'C']), len(sx),
                      f"{len(sx) / len(df_p) * 100:.1f}%" if len(df_p) > 0 else '0%']
        })
        sm.to_excel(w, sheet_name='Summary', index=False)

    print(f"\n完成! {out_path}")


if __name__ == '__main__':
    main()
