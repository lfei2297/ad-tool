"""
模块七分配算法测试用例

核心硬约束（按业务确认）：
  1. 模式一：账号内 SKU 绝对不重复（同一 SKU 最多 1 条）
  2. 模式二：账号内禁止同 SKU 同素材，允许同 SKU 不同素材
  3. 全局组合消耗（他号用过的 SKU+着陆页+素材，下号不再优先拿到同一条）
  4. 模式二后备：环形指针 + 全局消耗（账号1 拿 ABC 素材1 → 账号2 拿 AB 素材2 或 DEF）
"""
import sys
import os
from collections import defaultdict

ROOT = os.path.dirname(os.path.abspath(__file__))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from modules.module_7 import (
    run_allocation,
    make_combo_key,
    allocate_fallback_round_robin,
    take_circular,
    order_by_sku_depth,
)


def make_sku(sku, mat, category, lp="LP1", real_sku="", mat_id=""):
    return {
        "真实SKU": real_sku,
        "虚拟SKU": sku,
        "国家": "美国",
        "着陆页版本名称": lp,
        "广告素材版本名称": mat,
        "广告素材ID": mat_id,
        "商品分类": category,
        "出价/竞价": "",
    }


def make_acc(acc_id, category, need, home="H1", pixel="P1"):
    return {
        "账号ID": acc_id,
        "品类": category,
        "需要组合的SKU数量": need,
        "主页ID": home,
        "像素ID": pixel,
    }


def summarize(final_rows):
    order = []
    buckets = defaultdict(list)
    notes = {}
    for r in final_rows:
        aid = r["广告账号ID"]
        if aid not in notes:
            order.append(aid)
            notes[aid] = r.get("备注", "")
        buckets[aid].append((
            str(r.get("虚拟SKU") or r.get("真实SKU") or "").strip(),
            str(r.get("广告素材版本名称", "")).strip(),
            str(r.get("商品分类", "")).strip(),
        ))
    return [(aid, buckets[aid], notes[aid]) for aid in order]


def assert_unique_skus(items, acc_label):
    """模式一：SKU 绝对不重复。"""
    skus = [x[0] for x in items]
    assert len(skus) == len(set(skus)), f"{acc_label} 出现重复 SKU: {skus}"


def assert_unique_combos(items, acc_label):
    """模式二：同 SKU 同素材不可重复；同 SKU 不同素材允许。"""
    keys = [(x[0], x[1]) for x in items]
    assert len(keys) == len(set(keys)), f"{acc_label} 出现重复组合(SKU+素材): {keys}"


def print_result(title, final_rows, gaps, warnings):
    print(f"\n{'=' * 60}")
    print(f"  {title}")
    print(f"{'=' * 60}")
    for aid, items, note in summarize(final_rows):
        print(f"\n▶ {aid}  共 {len(items)} 行  | 备注: {note}")
        for i, (sku, mat, cat) in enumerate(items, 1):
            print(f"  [{i:02d}] {cat} | {sku} | {mat}")
    if gaps:
        print("\n缺口摘要:")
        for g in gaps:
            print(f"  - {g['广告账号ID']}: 目标{g['目标数量']} 实际{g['实际获取']} 缺{g['缺口数量']}")
    if warnings:
        print("\n警告:")
        for w in warnings:
            print(f"  {w}")


def _sku_from(item):
    return str(item.get("虚拟SKU") or item.get("真实SKU") or "").strip()


# ─────────────────────────────────────────────
# 用例 1：模式一 阶段1 — 广度优先 + 顺延
# ─────────────────────────────────────────────

def test_mode1_phase1_breadth_and_sequential():
    acc_rows = [
        make_acc("账号1", "女装", 3),
        make_acc("账号2", "女装", 2),
    ]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU1", "素材2", "女装"),
        make_sku("SKU2", "素材1", "女装"),
        make_sku("SKU3", "素材1", "女装"),
        make_sku("SKU4", "素材1", "女装"),
        make_sku("SKU5", "素材1", "女装"),
    ]

    final, warns, gaps = run_allocation(acc_rows, sku_rows, "模式一")
    print_result("用例1：模式一 阶段1 广度+顺延", final, gaps, warns)

    by_acc = {aid: items for aid, items, _ in summarize(final)}
    assert [x[0] for x in by_acc["账号1"]] == ["SKU1", "SKU2", "SKU3"]
    assert [x[1] for x in by_acc["账号1"]] == ["素材1", "素材1", "素材1"]
    assert [x[0] for x in by_acc["账号2"]] == ["SKU4", "SKU5"]
    assert_unique_skus(by_acc["账号1"], "账号1")
    assert_unique_skus(by_acc["账号2"], "账号2")
    assert not gaps
    print("✅ 用例1 通过")


# ─────────────────────────────────────────────
# 用例 2：模式一 阶段2 — 他号拿走素材1后，本号拿素材2（仍不重复 SKU）
# ─────────────────────────────────────────────

def test_mode1_phase2_variant_of_unowned_sku():
    """
    账号1 拿走 SKU1 素材1、SKU2 素材1
    账号2 要 2 个 → 应拿 SKU1 素材2 + SKU3 素材1（账号内不重复 SKU）
    """
    acc_rows = [
        make_acc("账号1", "女装", 2),
        make_acc("账号2", "女装", 2),
    ]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU1", "素材2", "女装"),
        make_sku("SKU2", "素材1", "女装"),
        make_sku("SKU3", "素材1", "女装"),
    ]

    final, warns, gaps = run_allocation(acc_rows, sku_rows, "模式一")
    print_result("用例2：模式一 阶段2 未用变体（他号已拿素材1）", final, gaps, warns)

    s = {aid: items for aid, items, _ in summarize(final)}
    assert [x[0] for x in s["账号1"]] == ["SKU1", "SKU2"]
    assert ("SKU1", "素材2") in [(x[0], x[1]) for x in s["账号2"]]
    assert ("SKU3", "素材1") in [(x[0], x[1]) for x in s["账号2"]]
    assert_unique_skus(s["账号2"], "账号2")
    assert not gaps
    print("✅ 用例2 通过")


# ─────────────────────────────────────────────
# 用例 3：模式一 阶段3 + 缺口 — 账号内 SKU 上限
# ─────────────────────────────────────────────

def test_mode1_phase3_reuse_and_gap_unique_sku():
    """
    女装仅 3 个独立 SKU（SKU1 有 2 素材也不增加账号内名额）
    账号1 要 3 → 拿满 3 个不同 SKU
    账号2 要 5 → 阶段3 最多再拿 3 个不同 SKU，缺 2
    """
    acc_rows = [
        make_acc("账号1", "女装", 3),
        make_acc("账号2", "女装", 5),
    ]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU1", "素材2", "女装"),
        make_sku("SKU2", "素材1", "女装"),
        make_sku("SKU3", "素材1", "女装"),
    ]

    final, warns, gaps = run_allocation(acc_rows, sku_rows, "模式一")
    print_result("用例3：模式一 账号内SKU上限 + 缺口", final, gaps, warns)

    s = {aid: (items, note) for aid, items, note in summarize(final)}
    assert len(s["账号1"][0]) == 3 and s["账号1"][1] == "完全匹配"
    assert_unique_skus(s["账号1"][0], "账号1")

    assert len(s["账号2"][0]) == 3
    assert "缺2个" in s["账号2"][1]
    assert "(3/5)" in s["账号2"][1]
    assert_unique_skus(s["账号2"][0], "账号2")
    print("✅ 用例3 通过")


# ─────────────────────────────────────────────
# 用例 4：模式一绝不跨品类
# ─────────────────────────────────────────────

def test_mode1_never_cross_category():
    acc_rows = [make_acc("账号1", "女装", 10)]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU2", "素材1", "女装"),
        make_sku("建材A", "素材1", "家庭建材"),
        make_sku("建材B", "素材1", "家庭建材"),
    ]

    final, warns, gaps = run_allocation(
        acc_rows, sku_rows, "模式一", fallback_category="家庭建材"
    )
    print_result("用例4：模式一不跨品类", final, gaps, warns)

    items, note = summarize(final)[0][1], summarize(final)[0][2]
    assert len(items) == 2
    assert all(cat == "女装" for _, _, cat in items)
    assert "缺8个" in note
    print("✅ 用例4 通过")


# ─────────────────────────────────────────────
# 用例 5：模式二后备 — 全局消耗后下一账号拿素材2
# ─────────────────────────────────────────────

def test_mode2_fallback_global_consume_next_mat2():
    """
    女装 2 组合；后备 建材A/B/C 各 2 素材
    账号1 要 5 → 女装2 + 后备 A/B/C 素材1
    账号2 要 4 → 女装阶段3 复用2个不同SKU + 后备 A/B 素材2（不是再拿素材1）
    """
    acc_rows = [
        make_acc("账号1", "女装", 5),
        make_acc("账号2", "女装", 4),
    ]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU2", "素材1", "女装"),
    ]
    for name in ["建材A", "建材B", "建材C"]:
        sku_rows.append(make_sku(name, "素材1", "家庭建材"))
        sku_rows.append(make_sku(name, "素材2", "家庭建材"))

    final, warns, gaps = run_allocation(
        acc_rows, sku_rows, "模式二", fallback_category="家庭建材"
    )
    print_result("用例5：模式二 后备全局消耗→下一号素材2", final, gaps, warns)

    s = {aid: (items, note) for aid, items, note in summarize(final)}

    assert len(s["账号1"][0]) == 5 and s["账号1"][1] == "完全匹配"
    assert_unique_combos(s["账号1"][0], "账号1")
    fb1 = [(sku, mat) for sku, mat, cat in s["账号1"][0] if cat == "家庭建材"]
    assert fb1 == [("建材A", "素材1"), ("建材B", "素材1"), ("建材C", "素材1")]

    assert len(s["账号2"][0]) == 4 and s["账号2"][1] == "完全匹配"
    assert_unique_combos(s["账号2"][0], "账号2")
    main2 = [(sku, mat) for sku, mat, cat in s["账号2"][0] if cat == "女装"]
    fb2 = [(sku, mat) for sku, mat, cat in s["账号2"][0] if cat == "家庭建材"]
    assert len(main2) == 2
    # 指针接续 + 全局消耗：A/B/C 素材1 已用 → 取 A/B 素材2
    assert fb2 == [("建材A", "素材2"), ("建材B", "素材2")]
    assert not gaps
    print("✅ 用例5 通过")


# ─────────────────────────────────────────────
# 用例 6：环形指针单元 + 跨账号接续（打印结果）
# ─────────────────────────────────────────────

def test_fallback_pointer_unit():
    """
    模式二后备：
      - 单账号可 A1→B1→C1→A2（同 SKU 不同素材允许）
      - 跨账号全局消耗：账号1 拿 A1/B1/C1 后，账号2 拿 A2/B2
    """
    fb_pool = []
    for name in ["A", "B", "C"]:
        fb_pool.append(make_sku(name, "素材1", "家庭建材"))
        fb_pool.append(make_sku(name, "素材2", "家庭建材"))

    print(f"\n{'=' * 60}")
    print("  用例6：环形指针 + 全局消耗 + 模式二允许同SKU不同素材")
    print(f"{'=' * 60}")

    # 单账号要 4：A1 B1 C1 A2
    selected0, used0, skus0, ptr0 = [], set(), set(), 0
    g0 = set()
    selected0, used0, skus0, ptr0 = allocate_fallback_round_robin(
        fb_pool, 4, selected0, used0, skus0, g0, ptr0, strict_unique_sku=False
    )
    got0 = [(_sku_from(i), i["广告素材版本名称"]) for i in selected0]
    print(f"\n▶ 单账号要4: {got0}  下一指针={ptr0}")
    assert got0 == [("A", "素材1"), ("B", "素材1"), ("C", "素材1"), ("A", "素材2")]

    # 跨账号：账号1 要 3 → A1 B1 C1；账号2 要 2 → A2 B2
    selected1, used1, skus1, ptr = [], set(), set(), 0
    global_combos = set()
    selected1, used1, skus1, ptr = allocate_fallback_round_robin(
        fb_pool, 3, selected1, used1, skus1, global_combos, ptr, strict_unique_sku=False
    )
    got1 = [(_sku_from(i), i["广告素材版本名称"]) for i in selected1]
    print(f"▶ 账号1 要3: {got1}  下一指针={ptr}")
    assert got1 == [("A", "素材1"), ("B", "素材1"), ("C", "素材1")]

    selected2, used2, skus2 = [], set(), set()
    selected2, used2, skus2, ptr2 = allocate_fallback_round_robin(
        fb_pool, 2, selected2, used2, skus2, global_combos, ptr, strict_unique_sku=False
    )
    got2 = [(_sku_from(i), i["广告素材版本名称"]) for i in selected2]
    print(f"▶ 账号2 要2: {got2}  下一指针={ptr2}")
    assert got2 == [("A", "素材2"), ("B", "素材2")]
    print("✅ 用例6 通过")


# ─────────────────────────────────────────────
# 用例 7：综合文档场景 — 账号内永不重复 SKU
# ─────────────────────────────────────────────

def test_comprehensive_doc_scenario():
    """
    女装：SKU1 有2素材，SKU2~11 各1 → 11 独立 SKU / 12 组合
    账号1 要3 / 账号2 要10 / 账号3 要13

    模式一（SKU 绝对不重复）：
      账号1: SKU1/2/3 素材1
      账号2: 10 个不同 SKU
      账号3: 最多 11 → 缺 2

    模式二（允许同 SKU 不同素材）+ 家庭建材：
      账号3: 主品类可拿满 12 组合 + 1 后备 → 13 完全匹配
    """
    acc_rows = [
        make_acc("账号1", "女装", 3),
        make_acc("账号2", "女装", 10),
        make_acc("账号3", "女装", 13),
    ]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU1", "素材2", "女装"),
    ]
    for i in range(2, 12):
        sku_rows.append(make_sku(f"SKU{i}", "素材1", "女装"))
    for i in range(1, 4):
        sku_rows.append(make_sku(f"建材SKU_{i}", "素材1", "家庭建材"))
        sku_rows.append(make_sku(f"建材SKU_{i}", "素材2", "家庭建材"))

    # —— 模式一 ——
    final1, w1, g1 = run_allocation(acc_rows, sku_rows, "模式一")
    print_result("用例7a：综合-模式一（SKU绝对不重复）", final1, g1, w1)

    s1 = {aid: (items, note) for aid, items, note in summarize(final1)}
    assert len(s1["账号1"][0]) == 3
    assert [x[0] for x in s1["账号1"][0]] == ["SKU1", "SKU2", "SKU3"]
    assert s1["账号1"][1] == "完全匹配"
    assert_unique_skus(s1["账号1"][0], "账号1")

    assert len(s1["账号2"][0]) == 10
    assert s1["账号2"][1] == "完全匹配"
    assert_unique_skus(s1["账号2"][0], "账号2")
    assert [x[0] for x in s1["账号2"][0]].count("SKU1") == 1

    assert len(s1["账号3"][0]) == 11
    assert "缺2个" in s1["账号3"][1]
    assert "(11/13)" in s1["账号3"][1]
    assert_unique_skus(s1["账号3"][0], "账号3")

    # —— 模式二 ——
    final2, w2, g2 = run_allocation(
        acc_rows, sku_rows, "模式二", fallback_category="家庭建材"
    )
    print_result("用例7b：综合-模式二（允许同SKU不同素材）", final2, g2, w2)

    s2 = {aid: (items, note) for aid, items, note in summarize(final2)}
    assert len(s2["账号1"][0]) == 3 and s2["账号1"][1] == "完全匹配"
    assert len(s2["账号2"][0]) == 10 and s2["账号2"][1] == "完全匹配"
    assert_unique_combos(s2["账号2"][0], "账号2-模式二")
    assert len(s2["账号3"][0]) == 13 and s2["账号3"][1] == "完全匹配"
    assert_unique_combos(s2["账号3"][0], "账号3-模式二")
    main3 = [x for x in s2["账号3"][0] if x[2] == "女装"]
    fb3 = [x for x in s2["账号3"][0] if x[2] == "家庭建材"]
    # 模式二主品类可拿满 12 组合（含 SKU1 两个不同素材）+ 1 后备
    assert len(main3) == 12
    assert len(fb3) == 1
    assert not g2
    print("✅ 用例7 通过")


# ─────────────────────────────────────────────
# 用例 8：阶段1 不重 SKU
# ─────────────────────────────────────────────

def test_phase1_no_duplicate_sku_in_first_wave():
    acc_rows = [make_acc("账号1", "女装", 5)]
    sku_rows = []
    for i in range(1, 6):
        sku_rows.append(make_sku(f"SKU{i}", "素材1", "女装"))
        sku_rows.append(make_sku(f"SKU{i}", "素材2", "女装"))
        sku_rows.append(make_sku(f"SKU{i}", "素材3", "女装"))

    final, _, _ = run_allocation(acc_rows, sku_rows, "模式一")
    items = summarize(final)[0][1]
    skus = [x[0] for x in items]
    mats = [x[1] for x in items]
    assert skus == ["SKU1", "SKU2", "SKU3", "SKU4", "SKU5"]
    assert mats == ["素材1"] * 5
    assert_unique_skus(items, "账号1")
    print("✅ 用例8 通过")


# ─────────────────────────────────────────────
# 用例 9：主品类已消耗 ABC 素材1 → 后备拿 DEF + ABC 素材2
# ─────────────────────────────────────────────

def test_fallback_prefers_unused_sku_then_mat2():
    """
    账号1 主品类=家庭建材，要 3 → 拿走 建材A/B/C 素材1
    账号2 主品类=女装(只有1个SKU) 要 5，后备=家庭建材
      → 女装1 + 后备：优先未用 SKU D/E/F 素材1，以及 A/B/C 的素材2
    """
    acc_rows = [
        make_acc("账号1", "家庭建材", 3),
        make_acc("账号2", "女装", 5),
    ]
    sku_rows = [make_sku("女装SKU1", "素材1", "女装")]
    for name in ["建材A", "建材B", "建材C", "建材D", "建材E", "建材F"]:
        sku_rows.append(make_sku(name, "素材1", "家庭建材"))
        sku_rows.append(make_sku(name, "素材2", "家庭建材"))

    final, warns, gaps = run_allocation(
        acc_rows, sku_rows, "模式二", fallback_category="家庭建材"
    )
    print_result("用例9：主品类消耗ABC后后备取DEF+ABC素材2", final, gaps, warns)

    s = {aid: (items, note) for aid, items, note in summarize(final)}
    a1 = s["账号1"][0]
    assert [(x[0], x[1]) for x in a1] == [
        ("建材A", "素材1"), ("建材B", "素材1"), ("建材C", "素材1")
    ]

    a2 = s["账号2"][0]
    assert_unique_combos(a2, "账号2")
    assert len(a2) == 5 and s["账号2"][1] == "完全匹配"
    assert a2[0][0] == "女装SKU1"

    fb2 = [(sku, mat) for sku, mat, cat in a2 if cat == "家庭建材"]
    assert len(fb2) == 4
    # 优先未用独立 SKU 的素材1（DEF），再补 ABC 的素材2
    assert fb2 == [
        ("建材D", "素材1"),
        ("建材E", "素材1"),
        ("建材F", "素材1"),
        ("建材A", "素材2"),
    ]
    assert ("建材A", "素材1") not in fb2
    assert ("建材B", "素材1") not in fb2
    assert ("建材C", "素材1") not in fb2
    print("✅ 用例9 通过")


def test_phase3_sequential_no_restart():
    """
    阶段3 跨账号顺延：全库第一轮被账号A用尽后，
    账号B、账号C 第二轮不应从同一起点重拿导致列表相同。
    """
    acc_rows = [
        make_acc("账号A", "女装", 5),  # 拿走全部 5 组合
        make_acc("账号B", "女装", 2),
        make_acc("账号C", "女装", 2),
    ]
    sku_rows = [make_sku(f"SKU{i}", "素材1", "女装") for i in range(1, 6)]

    final, _, _ = run_allocation(acc_rows, sku_rows, "模式一")
    print_result("用例11：阶段3 跨账号顺延不重开", final, [], [])

    s = {aid: items for aid, items, _ in summarize(final)}
    assert len(s["账号A"]) == 5
    assert len(s["账号B"]) == 2
    assert len(s["账号C"]) == 2
    set_b = {(x[0], x[1]) for x in s["账号B"]}
    set_c = {(x[0], x[1]) for x in s["账号C"]}
    assert set_b.isdisjoint(set_c), f"账号B/C 不应相同: B={set_b} C={set_c}"
    # 顺延：B 拿 SKU1/2，C 拿 SKU3/4
    assert [x[0] for x in s["账号B"]] == ["SKU1", "SKU2"]
    assert [x[0] for x in s["账号C"]] == ["SKU3", "SKU4"]
    print("✅ 用例11 通过")


def test_mode_diff_same_sku_different_material():
    """
    同一池：SKU1 素材1/2，SKU2 素材1；账号要 3
    模式一：最多 2（SKU 不重复）→ 缺1
    模式二：可拿 SKU1素材1 + SKU2素材1 + SKU1素材2 → 完全匹配
    """
    acc_rows = [make_acc("账号1", "女装", 3)]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU1", "素材2", "女装"),
        make_sku("SKU2", "素材1", "女装"),
    ]

    f1, _, g1 = run_allocation(acc_rows, sku_rows, "模式一")
    print_result("用例10a：模式一 禁止同SKU不同素材", f1, g1, [])
    items1 = summarize(f1)[0][1]
    assert len(items1) == 2
    assert_unique_skus(items1, "模式一账号1")
    assert "缺1个" in summarize(f1)[0][2]

    f2, _, g2 = run_allocation(acc_rows, sku_rows, "模式二")
    print_result("用例10b：模式二 允许同SKU不同素材", f2, g2, [])
    items2 = summarize(f2)[0][1]
    assert len(items2) == 3
    assert_unique_combos(items2, "模式二账号1")
    pairs = [(x[0], x[1]) for x in items2]
    assert ("SKU1", "素材1") in pairs
    assert ("SKU1", "素材2") in pairs
    assert ("SKU2", "素材1") in pairs
    assert not g2
    print("✅ 用例10 通过")


def test_mode3_matches_mode2_when_pool_is_enough():
    """品够：模式三与模式二主品类结果一致，账号内组合不重复，不触发回头重复。"""
    acc_rows = [
        make_acc("账号1", "女装", 3),
        make_acc("账号2", "女装", 2),
    ]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU2", "素材1", "女装"),
        make_sku("SKU3", "素材1", "女装"),
        make_sku("SKU4", "素材1", "女装"),
        make_sku("SKU5", "素材1", "女装"),
    ]

    final2, _, gaps2 = run_allocation(acc_rows, sku_rows, "模式二")
    final3, _, gaps3 = run_allocation(acc_rows, sku_rows, "模式三：按品类顺序分配")
    print_result("用例12：模式三品够时同模式二", final3, gaps3, [])

    s2 = {aid: items for aid, items, _ in summarize(final2)}
    s3 = {aid: (items, note) for aid, items, note in summarize(final3)}
    assert [(x[0], x[1]) for x in s3["账号1"][0]] == [(x[0], x[1]) for x in s2["账号1"]]
    assert [(x[0], x[1]) for x in s3["账号2"][0]] == [(x[0], x[1]) for x in s2["账号2"]]
    assert s3["账号1"][1] == "完全匹配"
    assert s3["账号2"][1] == "完全匹配"
    assert_unique_combos(s3["账号1"][0], "账号1")
    assert_unique_combos(s3["账号2"][0], "账号2")
    assert not gaps2 and not gaps3
    print("✅ 用例12 通过")


def test_mode3_repeats_from_start_until_target():
    """
    品不够：先按模式二拿完仅有的组合，再按 SKU 表顺序从头循环，直到凑满数量。
    池子 SKU1素材1、SKU2素材1，账号要 5 → SKU1, SKU2, SKU1, SKU2, SKU1
    """
    acc_rows = [make_acc("账号1", "女装", 5)]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU2", "素材1", "女装"),
    ]

    final2, _, gaps2 = run_allocation(acc_rows, sku_rows, "模式二")
    assert len(summarize(final2)[0][1]) == 2
    assert gaps2 and gaps2[0]["缺口数量"] == 3

    final3, warns3, gaps3 = run_allocation(acc_rows, sku_rows, "模式三")
    print_result("用例13：模式三品不够从头重复", final3, gaps3, warns3)
    items, note = summarize(final3)[0][1], summarize(final3)[0][2]
    assert [(x[0], x[1]) for x in items] == [
        ("SKU1", "素材1"),
        ("SKU2", "素材1"),
        ("SKU1", "素材1"),
        ("SKU2", "素材1"),
        ("SKU1", "素材1"),
    ]
    assert note == "完全匹配（品不足，已从头重复）"
    assert not gaps3
    print("✅ 用例13 通过")


def test_mode3_second_account_continues_after_first_wrap():
    """
    110 个品各一行，两个账号各要 120。
    账号1：第 1–110 行，再从第 1 行拿 10 个。指针停在第 11 行。
    账号2：从第 11 行拿到第 110 行（100 个），再从第 1 行拿 20 个。
    """
    acc_rows = [
        make_acc("账号1", "女装", 120),
        make_acc("账号2", "女装", 120),
    ]
    sku_rows = [make_sku(f"S{i:03d}", "素材1", "女装") for i in range(1, 111)]

    final, _, gaps = run_allocation(acc_rows, sku_rows, "模式三")
    s = {aid: [x[0] for x in items] for aid, items, _ in summarize(final)}
    names = [f"S{i:03d}" for i in range(1, 111)]
    assert s["账号1"] == names + names[:10]
    assert s["账号2"] == names[10:] + names[:20]
    assert len(s["账号1"]) == 120 and len(s["账号2"]) == 120
    assert not gaps
    print("✅ 用例14 通过")


def test_mode3_does_not_use_fallback_category():
    """模式三只循环主品类，不拿后备品类。"""
    acc_rows = [make_acc("账号1", "女装", 4)]
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("建材A", "素材1", "家庭建材"),
        make_sku("建材B", "素材1", "家庭建材"),
    ]
    final, _, gaps = run_allocation(acc_rows, sku_rows, "模式三", fallback_category="家庭建材")
    items = summarize(final)[0][1]
    assert [(x[0], x[2]) for x in items] == [
        ("SKU1", "女装"),
        ("SKU1", "女装"),
        ("SKU1", "女装"),
        ("SKU1", "女装"),
    ]
    assert not gaps
    print("✅ 用例15 通过")


def test_take_circular_unit():
    pool = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU2", "素材2", "女装"),
    ]
    out, cursor, wrapped, dropped = take_circular(pool, 3, 0)
    assert wrapped and cursor == 1 and dropped == 0
    assert [_sku_from(x) for x in out] == ["SKU1", "SKU2", "SKU1"]
    out2, cursor2, wrapped2, _ = take_circular(pool, 2, cursor)
    assert wrapped2 and cursor2 == 1
    assert [_sku_from(x) for x in out2] == ["SKU2", "SKU1"]
    print("✅ 用例16 通过")


def test_mode3_spreads_first_material_before_second():
    """
    表序是 SKU1素材1、SKU1素材2、SKU2素材1、SKU2素材2。
    先拿每个 SKU 的第 1 条。账号1要 3 条：SKU1素材1、SKU2素材1、SKU1素材2。
    账号2从停下的位置继续：SKU2素材2、SKU1素材1、SKU2素材1。
    """
    sku_rows = [
        make_sku("SKU1", "素材1", "女装"),
        make_sku("SKU1", "素材2", "女装"),
        make_sku("SKU2", "素材1", "女装"),
        make_sku("SKU2", "素材2", "女装"),
    ]
    ordered = order_by_sku_depth(sku_rows)
    assert [(x["虚拟SKU"], x["广告素材版本名称"]) for x in ordered] == [
        ("SKU1", "素材1"),
        ("SKU2", "素材1"),
        ("SKU1", "素材2"),
        ("SKU2", "素材2"),
    ]
    final, _, gaps = run_allocation(
        [make_acc("账号1", "女装", 3), make_acc("账号2", "女装", 3)],
        sku_rows,
        "模式三",
    )
    print_result("用例18：模式三先铺开每个SKU第1条素材", final, gaps, [])
    s = {aid: [(x[0], x[1]) for x in items] for aid, items, _ in summarize(final)}
    assert s["账号1"] == [("SKU1", "素材1"), ("SKU2", "素材1"), ("SKU1", "素材2")]
    assert s["账号2"] == [("SKU2", "素材2"), ("SKU1", "素材1"), ("SKU2", "素材1")]
    assert not gaps
    print("✅ 用例18 通过")


def test_mode3_drops_identical_rows_before_wrapping():
    """
    5 行里 SKU-A 完全相同地出现 3 次。去重后剩 3 行再补到 8。
    不去重时 A 会在一轮里就出现 3 次，回头后更容易叠到 6 次。
    同一 SKU 换了素材的行要保留。
    """
    duplicate = make_sku("SKU-A", "素材1", "女装")
    sku_rows = [
        duplicate,
        make_sku("SKU-B", "素材1", "女装"),
        dict(duplicate),
        dict(duplicate),
        make_sku("SKU-C", "素材1", "女装"),
        make_sku("SKU-A", "素材2", "女装"),
    ]
    final, warns, gaps = run_allocation(
        [make_acc("账号1", "女装", 8)], sku_rows, "模式三"
    )
    print_result("用例17：模式三完全相同行先去重", final, gaps, warns)
    items = [x[0] + "|" + x[1] for x in summarize(final)[0][1]]
    assert items == [
        "SKU-A|素材1", "SKU-B|素材1", "SKU-C|素材1", "SKU-A|素材2",
        "SKU-A|素材1", "SKU-B|素材1", "SKU-C|素材1", "SKU-A|素材2",
    ]
    assert items.count("SKU-A|素材1") == 2
    assert any("已去重" in w for w in warns)
    assert not gaps
    print("✅ 用例17 通过")


def _id_pool_like_bid_sheet():
    """一个品类 6 个 SKU、10 个素材 ID，版本名留空。结构对齐周末选品表。"""
    return [
        make_sku("II", "", "27", mat_id="II-1"),
        make_sku("II", "", "27", mat_id="II-2"),
        make_sku("II", "", "27", mat_id="II-3"),
        make_sku("SN", "", "27", mat_id="SN-1"),
        make_sku("SN", "", "27", mat_id="SN-2"),
        make_sku("EU", "", "27", mat_id="EU-1"),
        make_sku("QS", "", "27", mat_id="QS-1"),
        make_sku("AY", "", "27", mat_id="AY-1"),
        make_sku("GR", "", "27", lp="LP-A", mat_id="GR-1"),
        make_sku("GR", "", "27", lp="LP-B", mat_id="GR-2"),
    ]


def test_combo_key_uses_material_id_and_version():
    """版本名、素材 ID 都能拆开同一 SKU；两列都空才按 SKU+着陆页合并。"""
    same = make_sku("S", "V1", "女装", mat_id="ID1")
    other_id = make_sku("S", "V1", "女装", mat_id="ID2")
    other_ver = make_sku("S", "V2", "女装", mat_id="ID1")
    version_only_a = make_sku("S", "V1", "女装")
    version_only_b = make_sku("S", "V2", "女装")
    blank_id = make_sku("S", "V1", "女装", mat_id="nan")
    assert make_combo_key(same) != make_combo_key(other_id)
    assert make_combo_key(same) != make_combo_key(other_ver)
    assert make_combo_key(same) == make_combo_key(dict(same))
    assert make_combo_key(version_only_a) != make_combo_key(version_only_b)
    assert make_combo_key(version_only_a) == make_combo_key(blank_id)
    assert make_combo_key(same) == ("S", "LP1", "V1", "ID1")
    print("✅ 用例19 通过")


def test_mode2_fills_when_only_material_id_differs():
    """版本名为空、素材 ID 够数时，模式二按素材 ID 分满，不再报缺口。"""
    sku_rows = _id_pool_like_bid_sheet()
    final, _, gaps = run_allocation(
        [make_acc("账号1", "27", 10), make_acc("账号2", "27", 10)],
        sku_rows,
        "模式二",
    )
    print_result("用例20：模式二按素材ID分满", final, gaps, [])
    by_acc = defaultdict(list)
    for row in final:
        by_acc[row["广告账号ID"]].append(row["广告素材ID"])
    assert not gaps
    for aid in ("账号1", "账号2"):
        assert sorted(by_acc[aid]) == [
            "AY-1", "EU-1", "GR-1", "GR-2", "II-1", "II-2", "II-3", "QS-1", "SN-1", "SN-2",
        ]
    print("✅ 用例20 通过")


def test_mode1_material_id_still_unique_sku():
    """模式一只认 SKU。同一 SKU 的多条素材 ID 仍然只出一次。"""
    final, _, gaps = run_allocation(
        [make_acc("账号1", "27", 10)],
        _id_pool_like_bid_sheet(),
        "模式一",
    )
    print_result("用例21：模式一素材ID仍按SKU去重", final, gaps, [])
    skus = [_sku_from(row) for row in final]
    assert len(skus) == 6 and len(set(skus)) == 6
    assert gaps[0]["缺口数量"] == 4
    print("✅ 用例21 通过")


def test_mode2_same_material_id_is_not_reused_in_account():
    """同一 SKU、同一素材 ID 的重复行，账号内只出一次。"""
    sku_rows = [
        make_sku("S", "", "女装", mat_id="ID1"),
        make_sku("S", "", "女装", mat_id="ID1"),
    ]
    final, _, gaps = run_allocation([make_acc("账号1", "女装", 2)], sku_rows, "模式二")
    assert len(final) == 1
    assert final[0]["广告素材ID"] == "ID1"
    assert gaps[0]["缺口数量"] == 1
    print("✅ 用例22 通过")


def test_account_tags_copy_onto_each_sku_row():
    """账号表的标签类型、标签名称带到每一行生成结果。"""
    acc = make_acc("账号1", "女装", 2)
    acc["标签类型"] = "活动"
    acc["标签名称"] = "夏季"
    sku_rows = [
        make_sku("A", "v1", "女装"),
        make_sku("B", "v1", "女装"),
    ]
    final, _, _ = run_allocation([acc], sku_rows, "模式一")
    assert len(final) == 2
    assert {row["标签类型"] for row in final} == {"活动"}
    assert {row["标签名称"] for row in final} == {"夏季"}
    print("✅ 用例23 通过")


if __name__ == "__main__":
    tests = [
        test_mode1_phase1_breadth_and_sequential,
        test_mode1_phase2_variant_of_unowned_sku,
        test_mode1_phase3_reuse_and_gap_unique_sku,
        test_mode1_never_cross_category,
        test_mode2_fallback_global_consume_next_mat2,
        test_fallback_pointer_unit,
        test_comprehensive_doc_scenario,
        test_phase1_no_duplicate_sku_in_first_wave,
        test_fallback_prefers_unused_sku_then_mat2,
        test_mode_diff_same_sku_different_material,
        test_phase3_sequential_no_restart,
        test_mode3_matches_mode2_when_pool_is_enough,
        test_mode3_repeats_from_start_until_target,
        test_mode3_second_account_continues_after_first_wrap,
        test_mode3_does_not_use_fallback_category,
        test_take_circular_unit,
        test_mode3_drops_identical_rows_before_wrapping,
        test_mode3_spreads_first_material_before_second,
        test_combo_key_uses_material_id_and_version,
        test_mode2_fills_when_only_material_id_differs,
        test_mode1_material_id_still_unique_sku,
        test_mode2_same_material_id_is_not_reused_in_account,
        test_account_tags_copy_onto_each_sku_row,
    ]
    failed = []
    for t in tests:
        try:
            t()
        except AssertionError as e:
            print(f"❌ {t.__name__} 失败: {e}")
            failed.append(t.__name__)
        except Exception as e:
            print(f"💥 {t.__name__} 异常: {type(e).__name__}: {e}")
            failed.append(t.__name__)

    print("\n" + "=" * 60)
    if not failed:
        print(f"🎉 全部 {len(tests)} 个用例通过")
    else:
        print(f"❌ {len(failed)}/{len(tests)} 失败: {failed}")
        sys.exit(1)
