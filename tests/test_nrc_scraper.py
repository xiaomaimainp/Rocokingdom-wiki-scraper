"""解析器、缓存、合并与写前熔断的离线回归测试（真实页面样本在 tests/fixtures/）。"""
import gzip
from collections import defaultdict
from pathlib import Path

import nrc_scraper as n

FIXTURES = Path(__file__).parent / 'fixtures'


def load_page(name):
    path = FIXTURES / name
    if name.endswith('.gz'):
        html = gzip.decompress(path.read_bytes()).decode('utf-8', 'replace')
    else:
        html = path.read_text(encoding='utf-8')
    return n.Selector(html, url='https://wiki.biligame.com/nrc/')


# ====================== 解析器（真实页面 fixture） ======================
def test_parse_skill_detail_new_template():
    detail = n.parse_skill_detail(load_page('skill_new.html.gz'), '占星术')
    assert detail['技能名称'] == '占星术'
    assert detail['技能属性'] and detail['技能类型'] and detail['技能描述']
    # 新模板标签为「能耗」，旧代码写死「耗能」曾导致这里为空
    assert detail['耗能'] != ''
    assert detail['风味文本']


def test_parse_skill_detail_old_template():
    detail = n.parse_skill_detail(load_page('skill_old.html'), '旧技能')
    assert detail == {
        '技能名称': '旧技能', '技能属性': '火', '技能类型': '魔法',
        '威力': '90', '耗能': '4', '技能描述': '对敌方造成火焰伤害。',
        '风味文本': '旧模板风味文本',
    }


def test_parse_pet_full_real_page():
    data = n.parse_pet_full(load_page('pet_demo.html.gz'), '迪莫')
    assert len(data['skills']) > 0
    assert all(r['精灵名称'] == '迪莫' and r['技能名称'] for r in data['skills'])
    assert data['evo']
    assert data['catalog']
    blood = [r for r in data['catalog'] if r['来源类型'] == '血脉']
    assert blood and all(r['血脉属性'].endswith('血脉') for r in blood)


def test_parse_pet_ranked_bans_real_page():
    rows = n.parse_pet_ranked_bans(load_page('pet_bans.html'), '阿布')
    assert rows == [
        {'精灵名称': '阿布', '技能系别': '普通系', '技能名称': '先发制人'},
        {'精灵名称': '阿布', '技能系别': '火系', '技能名称': '火焰切割'},
        {'精灵名称': '阿布', '技能系别': '火系', '技能名称': '花火'},
    ]
    # 无禁用技能的形态返回空列表
    assert n.parse_pet_ranked_bans(load_page('pet_demo.html.gz'), '迪莫') == []


def test_parse_feature_catalog_real_page():
    rows, owners_map = n.parse_feature_catalog(load_page('features.html.gz'))
    assert len(rows) > 250
    assert len(owners_map) > 500
    assert all(r['特性编号'] and r['特性名称'] for r in rows)
    assert all(str(r['拥有精灵数']).isdigit() for r in rows)


def test_extract_skill_stones_template_and_placeholder():
    rows = n.extract_skill_stones(n.response_text(load_page('stones_template.html.gz')))
    assert len(rows) == 562
    assert len({r['序号'] for r in rows}) == 247
    assert all(r['类别'] == '技能石' and r['条件'].startswith('使用') for r in rows)
    # 图鉴课题聚合页模板展开超限，只剩占位内容
    assert n.extract_skill_stones(n.response_text(load_page('stones_placeholder.html.gz'))) == []


# ====================== 抓取失败不解析坏页 / 兜底 ======================
class BadPage:
    headers = {}


def test_fetch_with_retry_returns_none_when_all_fail(monkeypatch):
    monkeypatch.setattr(n, 'LIMITER', n.AdaptiveLimiter())
    monkeypatch.setattr(n.time, 'sleep', lambda _s: None)
    calls = []
    monkeypatch.setattr(n, 'fetch', lambda url, stealth=False, timeout=20000:
                        calls.append(stealth) or BadPage())
    monkeypatch.setattr(n, 'fetch_firecrawl_local', lambda url: None)
    assert n.fetch_with_retry('https://example.test/x', lambda p: False, retries=1) is None
    # 1 次普通 + 1 次 StealthyFetcher；失败时绝不能把坏页返回给解析器
    assert calls == [False, True]


def test_fetch_with_retry_firecrawl_fallback(monkeypatch):
    monkeypatch.setattr(n, 'LIMITER', n.AdaptiveLimiter())
    monkeypatch.setattr(n.time, 'sleep', lambda _s: None)
    monkeypatch.setattr(n, 'fetch', lambda url, stealth=False, timeout=20000: BadPage())
    good = n.Selector('<html><body><div class="ok">ok</div></body></html>', url='https://example.test/x')
    monkeypatch.setattr(n, 'fetch_firecrawl_local', lambda url: good)
    page = n.fetch_with_retry('https://example.test/x', lambda p: bool(p.css('.ok')), retries=1)
    assert page is good
    assert n.RUN_STATS['firecrawl_success'] >= 1


# ====================== 两级缓存 ======================
def test_get_page_caches_by_revid(monkeypatch, tmp_path):
    monkeypatch.setattr(n, 'PAGE_CACHE_DIR', str(tmp_path / 'pages'))
    monkeypatch.setattr(n, 'PARSED_CACHE_DIR', str(tmp_path / 'parsed'))
    monkeypatch.setattr(n, 'FORCE_REFRESH', False)
    monkeypatch.setattr(n, 'OFFLINE', False)
    monkeypatch.setattr(n, 'RUN_STATS', defaultdict(int))
    fetches = []
    page = n.Selector('<html><body><div class="ok">ok</div></body></html>', url='https://example.test/x')

    def fake_fetch(url, is_ok, retries=None):
        fetches.append(url)
        return page

    monkeypatch.setattr(n, 'fetch_with_retry', fake_fetch)
    parse = lambda p, key: {'key': key, 'has_ok': bool(p.css('.ok'))}

    first = n.get_page('test', 'k', 'https://example.test/x', lambda p: True, parse, revid=10)
    assert first == {'key': 'k', 'has_ok': True}
    before = len(fetches)
    second = n.get_page('test', 'k', 'https://example.test/x', lambda p: True, parse, revid=10)
    assert second == first and len(fetches) == before      # revid 未变：不联网
    third = n.get_page('test', 'k', 'https://example.test/x', lambda p: True, parse, revid=11)
    assert third == first and len(fetches) == before + 1  # revid 变了：重新抓取


# ====================== 合并策略（两次缺失淘汰 / 离线不淘汰） ======================
def test_merge_two_misses_and_offline(monkeypatch):
    old = [{'技能名称': 'A'}, {'技能名称': 'B'}]
    new = [{'技能名称': 'A'}]
    # 第一次只抓到 A：B 暂留观察
    merged, keys = n.merge_table('skills', old, new, prev_keys={'A', 'B'})
    assert [r['技能名称'] for r in merged] == ['A', 'B']
    assert keys == {'A'}
    # 第二次仍只抓到 A，上一份快照也没有 B：淘汰
    merged2, _ = n.merge_table('skills', merged, new, prev_keys=keys)
    assert [r['技能名称'] for r in merged2] == ['A']
    # 离线模式缺缓存也绝不淘汰
    monkeypatch.setattr(n, 'OFFLINE', True)
    merged3, _ = n.merge_table('skills', old, [], prev_keys=set())
    assert [r['技能名称'] for r in merged3] == ['A', 'B']


# ====================== 写前熔断 ======================
def test_preflight_blocks_drop_and_empty_fields(capsys):
    old_spirits = [{'序号': str(i), '精灵名称': f'精灵{i}', '主属性': '火', '特性': 'x'}
                   for i in range(10)]
    new_spirits = old_spirits[:8]
    problems = n.preflight({'spirits': old_spirits}, {'spirits': new_spirits},
                           force=False)
    assert any('下降' in p for p in problems)

    old_skills = [{'技能名称': 'A', '技能属性': '火', '技能类型': '魔法', '耗能': '4'}]
    new_skills = [{'技能名称': 'A', '技能属性': '', '技能类型': '魔法', '耗能': '4'}]
    problems = n.preflight({'skills': old_skills}, {'skills': new_skills}, force=False)
    assert any('技能属性' in p for p in problems)

    # 本次抓取解析为 0 条直接熔断
    problems = n.preflight({}, {'stones': [{'序号': '1', '条件': '使用1次x'}]},
                           fresh={'stones': []}, force=False)
    assert any('0 条' in p for p in problems)

    # --force 显式绕过并打印提示
    problems = n.preflight({'spirits': old_spirits}, {'spirits': new_spirits}, force=True)
    assert problems == []
    assert '--force' in capsys.readouterr().out

    # 排位禁用表允许清空（赛季无禁用），不触发暴跌/空表熔断
    old_bans = [{'精灵名称': '阿布', '技能系别': '普通系', '技能名称': '先发制人'}]
    assert n.preflight({'bans': old_bans}, {'bans': []},
                       fresh={'bans': []}, force=False) == []


def test_sort_sources_and_adaptive_limiter():
    spirits = [{'序号': '1', '精灵名称': 'B'}, {'序号': '2', '精灵名称': 'A'}]
    rows = [{'精灵名称': 'B', '来源类型': '血脉', '技能名称': 'x'},
            {'精灵名称': 'A', '来源类型': '传说', '技能名称': 'y'},
            {'精灵名称': 'A', '来源类型': '自学', '技能名称': 'z'}]
    assert [(r['精灵名称'], r['来源类型']) for r in n.sort_sources(rows, spirits)] == [
        ('B', '血脉'), ('A', '自学'), ('A', '传说')]
    bans = [{'精灵名称': 'B', '技能名称': 'x'}, {'精灵名称': 'A', '技能名称': 'z'},
            {'精灵名称': 'A', '技能名称': 'y'}]
    assert [(r['精灵名称'], r['技能名称']) for r in n.sort_bans(bans, spirits)] == [
        ('B', 'x'), ('A', 'y'), ('A', 'z')]

    lim = n.AdaptiveLimiter(max_workers=3, delay=0.3)
    lim.on_throttled(retry_after=2)
    assert lim.snapshot()['max_active'] == 2 and lim.snapshot()['delay'] == 2.0
    lim.on_throttled()
    assert lim.snapshot()['max_active'] == 1
    for _ in range(24):     # 两轮 12 次连续成功
        lim.on_success()
    assert lim.snapshot()['max_active'] == 3
    assert lim.snapshot()['delay'] < 3.0


def test_save_csv_is_atomic_and_utf8_bom(tmp_path):
    path = tmp_path / 't.csv'
    n.save_csv([{'a': '中文', 'b': '1'}], str(path), ['a', 'b'])
    raw = path.read_bytes()
    assert raw.startswith(b'\xef\xbb\xbf')
    assert '中文' in raw.decode('utf-8-sig')
    assert list(tmp_path.iterdir()) == [path]     # 没有残留 .tmp
