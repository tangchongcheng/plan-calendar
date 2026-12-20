# -*- coding: utf-8 -*-
"""
生成《2027 整合总计划》的三件交付物：
  1) 2027整合总计划.md   （主文档：叙述 + 52 周表 + 关键日期）
  2) 总计划日历.ics      （标准版，可直接导入手机日历）
  3) 总计划日历_轻量版.ics（只保留 P0，超忙月份用）
  4) 周计划总览.csv      （Excel 可打开）

数据来源（本工作区原始文档）：
  健身计划/12个月柔性健身计划.md、力量剂量对照表.md、周计划总览.csv
  gamedev/ROADMAP.md
  个人理财方案.md
"""
import csv
import json
import os
import sys
import datetime as dt

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.dirname(HERE)
START = dt.date(2026, 12, 14)          # 第 1 周周一
NWEEK = 52
END = START + dt.timedelta(days=NWEEK * 7 - 1)   # 2027-12-12
TAIL_END = dt.date(2027, 12, 31)
OFF = dt.timedelta(hours=8)
DELOAD = set(range(4, 49, 4))

# 作息参数：起床时间决定「晨间锚点」，改这一行即可整体适配
WAKE_HM = "09:10"      # 起床后 10 分钟做颈肩（原方案写 07:00，按 9 点起床后移）
WEEKEND_GAME_HM = "10:30"   # 周末大块开始时间（起床后留 1 小时吃饭）
SUNDAY_WALK_HM = "17:00"    # 周日散步（原 09:00 在睡觉，移到晚饭前）

# ---------------------------------------------------------------- 阶段
PHASE_NAME = {
    1: "阶段一·把身体叫醒",
    2: "阶段二·建立节奏",
    3: "阶段三·加量+引入玩",
    4: "阶段四·压体脂与尿酸",
    5: "阶段五·达标与维持",
}
PHASE_WEEKS = {1: (1, 4), 2: (5, 12), 3: (13, 26), 4: (27, 39), 5: (40, 52)}
AERO_STD = {1: 85, 2: 120, 3: 155, 4: 175, 5: 160}
AERO_DELOAD = {1: 64, 2: 91, 3: 118, 4: 133, 5: 122}
STEPS = {1: "6,000–8,000", 2: "8,000", 3: "8,000–10,000",
         4: "10,000", 5: "8,000–10,000"}
AERO_MIN = {
    1: dict(tue=20, thu=15, fri=20, sat=30, sun=30),
    2: dict(tue=30, thu=25, fri=30, sat=45, sun=30),
    3: dict(tue=35, thu=30, fri=45, sat=55, sun=30),
    4: dict(tue=35, thu=30, fri=45, sat=60, sun=30),
    5: dict(tue=30, thu=25, fri=45, sat=50, sun=30),
}
DELOAD_MIN = dict(tue=20, thu=15, fri=25, sat=30, sun=20)
SETS = {1: (2, 8), 2: (2, 10), 3: (3, 12), 4: (3, 12), 5: (3, 12)}
STRENGTH_MIN = {1: 25, 2: 32, 3: 35, 4: 35, 5: 35}

MOVE_A = ["椅子深蹲", "臀桥", "站姿髋铰链", "靠墙天使", "Y-T-W 抬臂"]
MOVE_B = ["上斜俯卧撑", "单臂划船", "分腿蹲/反向弓步", "死虫", "鸟狗", "侧平板"]
VARIANT_TAG = {
    1: "高椅子 / 基础臀桥 / 空手 / 手臂到肩高；俯卧撑撑墙、轻水瓶、扶墙分腿蹲",
    2: "标准椅子 / 脚稍远 / 空手全程；俯卧撑撑桌沿、500ml 水瓶、分腿蹲",
    3: "去椅子 / 单腿臀桥 / 持水瓶；俯卧撑撑低桌、1.5–2L 瓶、反向弓步",
    4: "4 秒下放+停 1 秒 / 单腿臀桥停 3 秒；跪姿俯卧撑、双瓶、持瓶弓步",
    5: "单腿坐起 / 单腿+脚踩高 / 单腿髋铰链；标准俯卧撑、慢速离心、保加利亚",
}


def phase_of(w):
    for p, (a, b) in PHASE_WEEKS.items():
        if a <= w <= b:
            return p
    return 5


def wstart(w):
    return START + dt.timedelta(days=7 * (w - 1))


def wend(w):
    return wstart(w) + dt.timedelta(days=6)


# ---------------------------------------------------------------- 游戏内容
G = {}


def g(w, ms, part, sat, mid=None, sun=None, out="", mn=""):
    G[w] = dict(ms=ms, part=part, sat=sat, mid=mid, sun=sun, out=out, mn=mn)


g(1, "M0", "第 1/1 周",
  "建 repo + 选引擎（Godot 4 LTS，定了不换）+ 导出双击可执行文件跑通",
  None,
  "写方向文档：我想做的 3 条 / 绝对不做的 7 条，填进 ROADMAP + NEXT.md；首次 commit",
  "能跑的程序 + 一页方向文档", "只做导出：让 AI 出一份能双击运行的打包配置")

g(2, "M1", "第 1/4 周",
  "核心循环可玩：球速、计分、开始/结束/重开三个状态",
  "让 AI 生成 Pong/Breakout 骨架：球、挡板、边界反弹，键盘能左右移动",
  "补 3 个「不对」——球太慢、挡板太滑、失败没反馈，各改一版",
  "本地能完整玩一局", "只做骨架：能动就行，手感和美术全不管")
g(3, "M1", "第 2/4 周",
  "音效 3 个（击中/失分/开始）+ 命中闪白 + 轻微震屏",
  "挡板命中位置 → 反弹角映射；加一个速度上限",
  "自己连玩 10 局，写 10 条「不对」到 NEXT.md，只挑 3 条这周改",
  "有反馈的第一版", "只加 1 个音效")
g(4, "M1", "第 3/4 周",
  "轻周：只改「不对」清单里最刺眼的 1 条 + 打一次包，别加功能",
  None, None, "一个能发出去的包", "只打个包，什么都不改")
g(5, "M1", "第 4/4 周",
  "发布到 itch.io；找 3 个人玩（同事/群/论坛），记录他们卡在第几秒",
  "写 itch.io 商店页：一句话简介 + 3 张截图 + 操作说明",
  "把 3 条真人反馈抄进 DEVLOG；3 人都玩不懂→改的是引导不是玩法",
  "线上可访问的游戏 + 3 条真人反馈", "只上传，不做宣传")

g(6, "M2", "第 1/2 周",
  "实现机制，能玩；做 3 个数值版本（A 保守 / B 中性 / C 激进）",
  "选 1 个新机制（蓄力挡板 / 多球 / 重力井，只选一个），5 行写清规则",
  "3 个版本各玩 10 分钟，记录：想再玩吗 / 哪里最爽 / 哪里最烦",
  "1 个机制 + 3 个数值版本", "只做 1 个数值版本")
g(7, "M2", "第 2/2 周",
  "写 devlog（400 字，附 1 张 GIF）+ 更新 NEXT.md；M2 收尾",
  "定版：写下「我为什么把 X 从 A 改成 B」的 3 个理由",
  None, "1 篇 devlog + 定版机制", "只写 3 行结论，不做 GIF")

g(8, "M3", "第 1/7 周",
  "轻周：选 mod 目标（有成熟 API + 活跃社区），拉源码，跑通官方 hello-world mod",
  None, None, "能编译能加载的空 mod", "只选目标 + 读 API 文档前 2 页")
g(9, "M3", "第 2/7 周",
  "最小 mod 跑通：加 1 个物品 或 监听 1 个事件，进游戏能看见",
  "读目标游戏的事件系统，找一个能挂的点（玩家进入/物品使用/回合开始）",
  None, "最小可运行 mod", "只让 mod 打印一行日志")
g(10, "M3", "第 3/7 周",
  "实现第 1 段：数据层 + 配置文件（新物品/新参数）",
  "设计新机制（不是改数值）：目标/代价/反馈 三段式，写 10 行",
  None, "数据层可配置", "只写设计文档")
g(11, "M3", "第 4/7 周",
  "联调：端到端跑通 + UI 提示（玩家能感知到机制存在）",
  "实现第 2 段：生效逻辑（什么时候触发、改什么数值）",
  None, "机制完整可玩", "只做触发逻辑")
g(12, "M3", "第 5/7 周",
  "轻周：只修 1 个最严重 bug + 打包，别加功能",
  None, None, "可发布的包", "只打包")
g(13, "M3", "第 6/7 周",
  "发布 mod（创意工坊/Nexus）+ 写说明页 + 版本号 0.9",
  "平衡：数值表 3 版，各玩 15 分钟，记录哪个更想继续玩",
  None, "公开发布的 mod", "只上传，说明页写 3 行")
g(14, "M3", "第 7/7 周",
  "修 1–2 个 bug 出 v1.0；把 3 条真实玩家反馈抄进 DEVLOG",
  "收反馈：抄 5 条评论/issue，按「骂得最狠」排序",
  None, "≥3 条真实反馈 + v1.0", "只回复评论，不改代码")

g(15, "M4", "第 1/3 周",
  "jam 前准备：一个 2 小时内能开工的模板工程 + 素材包（音效/字体/图集）",
  "选 jam：itch.io 未来 6 周内的 48h jam，报名并记进日历",
  None, "报名成功 + 模板工程", "只报名")
g(16, "M4", "第 2/3 周",
  "占位：jam 实际周末做满 48 小时（按真实日期改这条日历）；铁律：只做能做完的",
  "预案：写 3 个「48 小时能做完」的点子，每个 5 行",
  None, "按时提交", "交一个能玩 1 分钟的版本")
g(17, "M4", "第 3/3 周",
  "jam 作品上 itch.io 页面 + 1 条 devlog；M4 收尾",
  "复盘 30 分钟：10 行（范围控制 / 时间分配 / 最蠢的决定）",
  None, "线上可玩的 jam 作品 + 复盘", "只上传")

g(18, "M5a", "第 1/8 周",
  "灰盒原型：只有方块和数字，能开始-玩-结束（美术 0）",
  "一页纸：核心循环 3 句话 + 灵感来源 2 个 + 明确不做 5 条",
  None, "灰盒能玩 60 秒", "只做能动的方块")
g(19, "M5a", "第 2/8 周",
  "自测：连玩 10 局，写 5 条「哪里不有趣」；只改最上面 1 条",
  "灰盒调参：速度/节奏 2 版，各玩 5 分钟",
  None, "灰盒定版", "只玩 3 局，记 1 条")
g(20, "M5a", "第 3/8 周",
  "轻周：只改 1 个最影响手感的值 + 录 30 秒视频存档",
  None, None, "30 秒视频", "只录视频")
g(21, "M5a", "第 4/8 周",
  "核心循环第 2 段：失败条件 + 胜利条件 + 一键重开",
  "核心循环第 1 段：把灰盒换成真机制（输入 → 反馈 → 结果）",
  None, "能完整玩一局", "只做失败条件")
g(22, "M5a", "第 5/8 周",
  "第 4 段：关卡流或存档；连续玩 20 分钟不崩",
  "第 3 段：难度/进度曲线（3 档）",
  None, "20 分钟内容", "只做 1 关")
g(23, "M5a", "第 6/8 周",
  "音效 + 粒子 + 数字跳动；目标「30 秒内让人想再来一局」",
  "手感：输入缓冲、顿帧、震屏、音量曲线，4 选 2",
  None, "手感第一版", "只加 1 个音效")
g(24, "M5a", "第 7/8 周",
  "轻周：只做盲测准备（5 题问卷 + 录屏工具 + 一份开口话术）",
  None, None, "盲测包", "只写 5 道题")
g(25, "M5a", "第 8/8 周",
  "盲测 1：只看不说话，录屏 + 每人记 3 个卡点",
  "打包 5–10 人盲测版；约人（同事/群/朋友），定 2 个时间段",
  None, "3 人盲测数据", "只测 1 人")
g(26, "M5b", "第 1/8 周",
  "改前 3 个高频问题；改完自己再玩 5 局",
  "整理问题清单：按「出现次数 × 影响」排序，只留前 5",
  None, "问题清单 + 3 个修复", "只改 1 个")
g(27, "M5b", "第 2/8 周",
  "盲测 2（2–3 人）；对比第 1 轮：卡点少了几个",
  "改第 4–5 个问题",
  None, "第 2 轮盲测", "只测 1 人")
g(28, "M5b", "第 3/8 周",
  "轻周：只改 1 个问题 + 更新 NEXT.md",
  None, None, "NEXT.md 更新", "只更新 NEXT.md")
g(29, "M5b", "第 4/8 周",
  "迭代第 5–6 轮：难度曲线与失败惩罚",
  "迭代第 3–4 轮：节奏（前 60 秒必须有钩子）",
  None, "第 6 轮版本", "只做 1 轮")
g(30, "M5b", "第 5/8 周",
  "迭代第 8 轮 + 录 60 秒宣传片",
  "迭代第 7 轮：失败/通关后的反馈",
  None, "60 秒片子", "只录 20 秒")
g(31, "M5b", "第 6/8 周",
  "垂直切片 v1.0 免费发布到 itch.io",
  "写 itch.io 页面草稿（标题/一句话/3 张图/键位）",
  None, "公开 demo", "只上传")
g(32, "M5b", "第 7/8 周",
  "轻周：收 3 条外部反馈，抄进 DEVLOG；不改代码",
  None, None, "3 条反馈", "只读评论")
g(33, "M5b", "第 8/8 周",
  "M6 决策材料一页纸：数据（盲测/留存/评论）+ 我还想不想做",
  "M5 验收自检：5 人能自己玩完吗？能说出「XX 地方好玩」吗？",
  None, "决策材料", "只写 5 行")

g(34, "M6", "决策周",
  "按决策落地：A 写完整版范围（3 个月）/ B 用 M1 规格定下一个点子 / C 整理 3 个作品条目",
  "决策会 30 分钟：A 继续完整版 / B 换想法 / C 转作品集，写进 ROADMAP",
  None, "决策 + 一页范围", "只写决策")
g(35, "作品集", "第 1/2 周",
  "作品集：mod + jam 各整理 1 个条目（同格式）",
  "作品集：把 M1 整理成 1 个条目（截图 / 一句话 / 我学到什么）",
  "作品集页：一页 HTML 或 Notion，3 个条目 + 1 段自述",
  "3 个作品条目", "只写 1 个条目")
g(36, "作品集", "第 2/2 周",
  "补最弱的那一个（截图重拍 / 说明重写 / 录 20 秒 GIF）",
  "缺口检查：3 个条目里哪个最弱？",
  "把作品集链接发出去（朋友 / 群 / 求职平台）",
  "作品集上线", "只发 1 条")
g(37, "推进", "第 1/4 周",
  "A 轨：完整版范围表（关卡/系统/时长）｜B 轨：新点子一页纸",
  "定本周唯一产出：一张表或一页纸，别开工写代码",
  None, "范围表 / 一页纸", "只写 5 行")
g(38, "推进", "第 2/4 周",
  "A 轨：第 2 关灰盒｜B 轨：M1 规格骨架跑通",
  "拆成本周 3 个可验证小步，写进 NEXT.md",
  None, "能跑的一步", "只做第 1 步")
g(39, "推进", "第 3/4 周",
  "A 轨：第 3 关灰盒｜B 轨：核心循环可玩",
  "自测 10 局，记 3 条最烦的点",
  None, "可玩片段", "只玩 3 局")
g(40, "推进", "第 4/4 周",
  "轻周：只改 1 个最刺眼的问题 + 打包存档",
  None, None, "一个包", "只打包")
g(41, "推进", "第 5/8 周",
  "A 轨：核心系统联调｜B 轨：加 1 个新机制",
  "列 3 个「这周必须消失」的 bug",
  None, "联调通过", "只修 1 个")
g(42, "推进", "第 6/8 周",
  "A 轨：音画统一｜B 轨：手感打磨（音效/顿帧/震屏）",
  "挑 1 个「手感锚点」反复调 30 分钟",
  None, "手感定版", "只调 1 个值")
g(43, "推进", "第 7/8 周",
  "A 轨：第一小时内容可玩｜B 轨：发布到 itch.io",
  "准备发布物料：标题/一句话/3 图/键位",
  None, "可玩版本 / 发布", "只上传")
g(44, "推进", "第 8/8 周",
  "轻周：只修 1 个 bug + 更新 DEVLOG",
  None, None, "稳定版", "只写 DEVLOG")
g(45, "收口", "第 1/4 周",
  "收 3 条外部反馈（或报名第 2 次 jam）",
  "把反馈按「改起来最便宜 × 影响最大」排序",
  None, "反馈清单", "只收 1 条")
g(46, "收口", "第 2/4 周",
  "按反馈改 1–2 处，出小版本",
  "写 1 条 devlog 说明改了什么",
  None, "小版本", "只改 1 处")
g(47, "收口", "第 3/4 周",
  "准备年末版本：打包 / 说明 / 截图 3 张",
  "盘点今年发布物：M1、mod、jam、切片，各写 1 行",
  None, "年末版本", "只盘点")
g(48, "收口", "第 4/4 周",
  "轻周：只更新 NEXT.md + DEVLOG，不加功能",
  None, None, "文档更新", "只更新文档")
g(49, "复盘", "第 1/4 周",
  "年度作品盘点：今年发布了几个？（目标 ≥2，保底 ≥1）",
  "对账：预算小时 vs 实际小时，差在哪",
  None, "盘点表", "只数数")
g(50, "复盘", "第 2/4 周",
  "写下一年的 3 个候选方向，每个 5 行（想玩/能做/能发）",
  "给 3 个候选各打 1 个分：我还想不想做",
  None, "3 个候选", "只写 1 个")
g(51, "复盘", "第 3/4 周",
  "12 月：只维护，不加新功能",
  "把 PARKING.md 清一遍，只留明年还想做的 5 条",
  None, "停车场清理", "只清 5 条")
g(52, "复盘", "第 4/4 周",
  "年度复盘：数据 + 感觉 + 明年选哪个；更新 ROADMAP 与 NEXT.md",
  "写 1 页年度复盘（三线各 3 行）",
  None, "年度复盘", "只写 3 行")

# 日历标题里的短标签（手机上看一眼就知道今天干嘛）
SHORT = {
    1: "跑通导出+写方向", 2: "骨架能玩", 3: "手感+反馈", 4: "轻周·打包",
    5: "发布+3人试玩", 6: "新机制·3版", 7: "devlog·定版", 8: "轻周·选mod跑通",
    9: "最小mod能跑", 10: "数据层可配", 11: "逻辑+UI联调", 12: "轻周·修bug",
    13: "发布mod", 14: "收反馈·v1.0", 15: "选jam+模板", 16: "48h jam",
    17: "jam上线+复盘", 18: "灰盒原型", 19: "灰盒定版", 20: "轻周·录视频",
    21: "核心循环", 22: "20分钟内容", 23: "手感+音效", 24: "轻周·盲测准备",
    25: "盲测1", 26: "改高频问题", 27: "盲测2", 28: "轻周·改1处",
    29: "迭代5-6轮", 30: "迭代8轮+片子", 31: "发布demo", 32: "轻周·收反馈",
    33: "决策材料", 34: "M6 决策会", 35: "作品集3条目", 36: "补最弱一条",
    37: "定范围一页纸", 38: "第一步", 39: "可玩片段", 40: "轻周·打包",
    41: "联调/新机制", 42: "手感定版", 43: "发布/可玩1小时", 44: "轻周·修bug",
    45: "收外部反馈", 46: "小版本", 47: "年末版本", 48: "轻周·更新文档",
    49: "年度盘点", 50: "明年3候选", 51: "只维护", 52: "年度复盘",
}

# ---------------- 进度文件：游戏线按周顺延（健身 / 理财的日期不动） ----------------
PROGRESS_PATH = os.path.join(HERE, "进度.json")
GAME_DELAY = 0
PROGRESS_UPDATED = ""
PROGRESS_NOTE = ""
if os.path.exists(PROGRESS_PATH):
    with open(PROGRESS_PATH, encoding="utf-8") as _f:
        _p = json.load(_f)
    GAME_DELAY = int(_p.get("game_delay_weeks", 0) or 0)
    PROGRESS_UPDATED = _p.get("updated", "")
    PROGRESS_NOTE = _p.get("note", "")


def content_week(w):
    """日历第 w 周 → 游戏内容周（顺延 GAME_DELAY 周之后）；没有就返回 None。"""
    cw = w - GAME_DELAY
    return cw if 1 <= cw <= NWEEK else None

# ---------------------------------------------------------------- 理财日程
# (日期, 时间, 分钟, 标题, 动作, 窗口, 最晚, 简化版, 优先级)
FIN = [
    ("2026-12-14", "21:00", 30, "理财·盘点三个数",
     "算净资产、月支出明细、月结余", "12/13–12/14", "12/20", "只算总额和月支出", "P0"),
    ("2026-12-17", "21:00", 30, "理财·开基金平台账户",
     "开户 + 走完申购赎回全流程（先小额）", "12/15–12/19", "12/31", "先用银行 APP", "P0"),
    ("2026-12-22", "21:00", 30, "理财·应急金 8 万进货基",
     "8 万 → 货币基金（T+0）", "12/20–12/24", "1/10", "先转 4 万", "P0"),
    ("2026-12-28", "21:00", 30, "理财·应急金 7 万进短债",
     "7 万 → 短债/同业存单指数（T+1）", "12/25–12/31", "1/20", "全放货基，少赚 0.5% 无碍", "P0"),
    ("2026-12-31", "21:00", 15, "理财·硬指标：15 万离开活期",
     "核对：15 万是否已全部离开活期", "12/31", "12/31", "核对一眼即可", "P0"),
    ("2027-01-05", "21:00", 10, "理财·赎回 100 元验证",
     "从应急金赎回 100 元，确认 T+0/T+1 能到账", "1/1–1/5", "1/10", "失败就找客服，别拖", "P0"),
    ("2027-01-08", "21:00", 15, "理财·意外险 100 万",
     "买意外险 100 万（约 300 元/年，几乎不问健康，当天生效）", "1/6–1/10", "1/15", "不问健康，直接买", "P0"),
    ("2027-01-15", "21:00", 20, "理财·定期寿险 50 万",
     "买定期寿险 50 万（保至 60 岁，600–800 元/年）——目的是先锁定可保性", "1/11–1/20", "1/31", "告知宽松，别挑公司先挑能过", "P0"),
    ("2027-01-26", "21:00", 30, "理财·重疾险 50 万",
     "消费型重疾 50 万（保至 70 岁，4,000–5,500 元/年），走智能核保", "1/21–1/31", "2/28", "核保慢可等，别超 3 月", "P0"),
    ("2027-02-05", "21:00", 20, "理财·百万医疗险",
     "百万医疗 200 万+（400–600 元/年），核保最严放最后", "2/1–2/10", "2/15", "核保不过→惠民保 + 防癌险", "P0"),
    ("2027-02-15", "21:00", 30, "理财·中期池：3 年期储蓄国债 10 万",
     "10 万 → 3 年期储蓄国债（到期正好卡在购房决策窗口）", "2/11–2/20", "2/28", "抢不到→3 年大额存单", "P0"),
    ("2027-02-24", "21:00", 30, "理财·中期池：1 年期大额存单 8 万",
     "8 万 → 1 年期大额存单（每年重估续存或转投）", "2/21–2/28", "3/10", "抢不到→短债基金", "P0"),
    ("2027-03-05", "21:00", 30, "理财·中期池：短债基金 7 万",
     "7 万 → 短债基金（真正的弹性资金）", "3/1–3/10", "3/20", "同业存单指数替代", "P0"),
    ("2027-03-16", "21:00", 30, "理财·债券第 1 笔：中短债 9 万",
     "9 万 → 中短债/同业存单指数（久期≤2 年）", "3/11–3/20", "3/31", "分两笔也行", "P0"),
    ("2027-03-26", "21:00", 30, "理财·IPS 初稿",
     "一页纸：目标/期限/回撤/比例/再平衡/卖出条件", "3/21–3/31", "4/15", "模板填空，30 分钟", "P0"),
    ("2027-03-28", "20:15", 60, "季度日·Q1 检查 + 重排后 13 周",
     "理财偏离度/保险是否全生效；三线进度；按实际重排 4–6 月", "3/28", "3/31", "只回答 6 个问题", "P0"),
    ("2027-04-06", "21:00", 30, "理财·债券第 2 笔：16 万",
     "中短债 9 万 + 中长期纯债 7 万（久期 3–5 年）", "4/1–4/10", "4/30", "分两笔也行", "P0"),
    ("2027-04-11", "10:00", 30, "理财·设定自动定投 + 第 1 期",
     "每月 2.78 万自动扣款（A股 1.0/QDII 0.71/ETF 0.29/黄金 0.44/REITs 0.33）", "4/11", "4/20", "先设 A股+QDII 两只", "P0"),
    ("2027-05-11", "10:00", 15, "理财·定投第 2 期",
     "确认自动扣款成功；跨境 ETF 溢价 >3% 就不买", "5/11", "5/31", "只核对扣款记录", "P0"),
    ("2027-06-11", "10:00", 15, "理财·定投第 3 期",
     "确认扣款；记录一次持仓市值（不评价涨跌）", "6/11", "6/30", "只核对扣款记录", "P0"),
    ("2027-06-27", "20:15", 60, "季度日·Q2 检查 + 重排后 13 周",
     "偏离度/ETF 溢价/债基久期；三线进度；重排 7–9 月", "6/27", "6/30", "只回答 6 个问题", "P0"),
    ("2027-07-11", "10:00", 15, "理财·定投第 4 期", "确认扣款", "7/11", "7/25", "只核对扣款记录", "P0"),
    ("2027-07-20", "21:00", 30, "理财·IPS 定稿", "把 IPS 定稿并存一份到手机备忘录", "7/15–7/25", "7/31", "沿用初稿只改 3 处", "P0"),
    ("2027-08-11", "10:00", 15, "理财·定投第 5 期", "确认扣款", "8/11", "8/25", "只核对扣款记录", "P0"),
    ("2027-09-11", "10:00", 15, "理财·定投第 6 期", "确认扣款", "9/11", "9/25", "只核对扣款记录", "P0"),
    ("2027-09-26", "20:15", 60, "季度日·Q3 检查 + 重排后 13 周",
     "偏离度/溢价/久期；三线进度；重排 10–12 月", "9/26", "9/30", "只回答 6 个问题", "P0"),
    ("2027-10-11", "10:00", 15, "理财·定投第 7 期", "确认扣款", "10/11", "10/25", "只核对扣款记录", "P0"),
    ("2027-11-11", "10:00", 15, "理财·定投第 8 期", "确认扣款", "11/11", "11/25", "只核对扣款记录", "P0"),
    ("2027-12-11", "10:00", 30, "理财·定投第 9 期（建仓完成）",
     "第 9 期扣款，累计 25 万；核对总投入", "12/11", "12/20", "只核对总额", "P0"),
    ("2027-12-15", "21:00", 30, "理财·个人养老金 1.2 万",
     "缴 1.2 万（省税约 3,000–3,600 元）", "12/10–12/25", "12/31", "先缴 1.2 万，选默认组合", "P0"),
    ("2027-12-26", "19:00", 120, "年度复盘 + 首次再平衡 + 明年设计",
     "三线年度对账；偏离≥5 个点才再平衡；写下一页明年计划", "12/20–12/31", "12/31", "只做对账 + 写 3 行", "P0"),
    ("2028-12-15", "21:00", 45, "M24·购房轨道判断（3 年 / 5 年）",
     "A 确定 3 年内买→中期池维持 25 万；B 确定 5 年后→释放 15 万进长期池；C 不确定→维持 3 年制",
     "2028/12", "2028/12/31", "不确定就选 C（保守成本 2,800 元/年）", "P0"),
]

# ---------------------------------------------------------------- ICS 工具
def esc(s):
    return (s.replace("\\", "\\\\").replace(";", "\\;")
             .replace(",", "\\,").replace("\n", "\\n"))


def fold(line):
    out, cur, limit = [], "", 75
    for ch in line:
        if len((cur + ch).encode("utf-8")) > limit:
            out.append(cur)
            cur = ch
            limit = 74
        else:
            cur += ch
    out.append(cur)
    return [out[0]] + [" " + x for x in out[1:]]


def utc(d, hm):
    h, m = [int(x) for x in hm.split(":")]
    return (dt.datetime(d.year, d.month, d.day, h, m) - OFF).strftime("%Y%m%dT%H%M%SZ")


def add_end(d, hm, mins):
    h, m = [int(x) for x in hm.split(":")]
    t = dt.datetime(d.year, d.month, d.day, h, m) - OFF + dt.timedelta(minutes=mins)
    return t.strftime("%Y%m%dT%H%M%SZ")


EVENTS = []       # (prio, uid, start, end, summary, desc, cat, rrule)


def ev(prio, uid, d, hm, mins, summary, desc, cat, rrule=None):
    EVENTS.append(dict(prio=prio, uid=uid, dtstart=utc(d, hm),
                       dtend=add_end(d, hm, mins), summary=summary,
                       desc=desc, cat=cat, rrule=rrule))


def ics_text(events, calname, caldesc):
    L = ["BEGIN:VCALENDAR", "VERSION:2.0",
         "PRODID:-//DSH//2027 Integrated Plan//CN", "CALSCALE:GREGORIAN",
         "METHOD:PUBLISH",
         "X-WR-CALNAME:" + esc(calname),
         "X-WR-TIMEZONE:Asia/Shanghai",
         "X-WR-CALDESC:" + esc(caldesc)]
    for e in events:
        L += ["BEGIN:VEVENT",
              "UID:" + e["uid"],
              "DTSTAMP:20261213T000000Z",
              "DTSTART:" + e["dtstart"],
              "DTEND:" + e["dtend"]]
        if e["rrule"]:
            L.append("RRULE:" + e["rrule"])
        for x in e.get("exdate", []):
            L.append("EXDATE:" + x)
        L += ["SUMMARY:" + esc(e["summary"]),
              "DESCRIPTION:" + esc(e["desc"]),
              "CATEGORIES:" + esc(e["cat"]),
              "TRANSP:TRANSPARENT",
              "BEGIN:VALARM",
              "ACTION:DISPLAY",
              "DESCRIPTION:" + esc(e["summary"]),
              "TRIGGER:PT0S",
              "END:VALARM",
              "END:VEVENT"]
    L.append("END:VCALENDAR")
    out = []
    for x in L:
        out.extend(fold(x))
    return "\r\n".join(out) + "\r\n"

# ---------------------------------------------------------------- 事件生成
def is_deload(w):
    return w in DELOAD


def dose(p, deload):
    s, r = SETS[p]
    if deload:
        s = 1
    return "%d×%d" % (s, r)


def strength_event(prio, tag, d, hm, mins, label, moves, p, deload):
    body = "｜".join("%s %s" % (m, dose(p, deload)) for m in moves)
    desc = "\n".join([
        "健身·%s（%d min，RPE 6–7，不做到力竭）" % (label, mins),
        body,
        "变式：" + VARIANT_TAG[p],
        "铁律：用力时呼气、绝不憋气；每组结束时还能再做 2–3 次就停",
        "最低版：任选 2 个动作各 1 组 + 颈肩 5 分钟（约 10 分钟）",
    ])
    ev(prio, "dsh-%s-%s" % (d.strftime("%Y%m%d"), tag), d, hm, mins,
       "【力量】%s %d min（%s）" % (label, mins, dose(p, deload)), desc, "健身")


def cardio_event(prio, tag, d, hm, mins, title, zone, note, catnote=""):
    desc = "\n".join([
        "健身·%s（%d min）" % (title, mins),
        "强度：%s —— %s" % (zone[0], zone[1]),
        note,
        catnote if catnote else "替代：通勤提前一站下车、爬楼梯、逛展暴走都算",
        "最低版：快走 10 分钟 + 颈肩 5 分钟（15 分钟）",
    ])
    ev(prio, "dsh-%s-%s" % (d.strftime("%Y%m%d"), tag), d, hm, mins,
       "【有氧】%s %d min" % (title, mins), desc, "健身")


Z2 = ("Z2 舒适（能整句聊天、不能唱歌）", "快走 / 骑车 / 慢游")
Z1 = ("Z1 轻松（能哼歌）", "恢复走、散步")


def game_event(prio, tag, d, hm, mins, cw, task, kind, uidw=None):
    g_ = G[cw]
    ms = g_["ms"]
    label = {"sat": "大块", "mid": "推进 30 分钟", "sun": "续做 2 小时"}[kind]
    desc = "\n".join([
        "%s · %s（%s）" % (ms, g_["part"], label),
        "任务：" + task,
        "本周产出：" + g_["out"],
        "最低版：" + g_["mn"],
        "离开前 30 秒：把「下一个 45 分钟做什么」写进 gamedev/NEXT.md",
    ])
    ev(prio, "dsh-%s-%s-%d" % (d.strftime("%Y%m%d"), tag, cw if uidw is None else uidw), d, hm, mins,
       "【游戏】%s · %s（%d min）" % (SHORT.get(cw, ms), g_["part"].replace("第 ", "").replace(" 周", ""), mins),
       desc, "游戏")


# 读取健身计划里的「本周重点」
FOCUS = {}
_csv_path = os.path.join(BASE, "健身计划", "周计划总览.csv")
if os.path.exists(_csv_path):
    with open(_csv_path, encoding="utf-8-sig") as f:
        for row in list(csv.reader(f))[1:]:
            if row and row[0].strip().isdigit():
                FOCUS[int(row[0])] = row[-1].strip()


# 每日固定微提醒（重复事件，只占 2 条）
n_days = (TAIL_END - START).days + 1
ev("P0", "dsh-daily-morning", START, WAKE_HM, 10,
   "【晨间】颈肩 5 分钟 + 水 300ml",
   "\n".join([
       "颈肩维护 5–7 分钟（针对颈椎反弓，比按摩值）：",
       "① 下巴内收 10 次（后脑勺向后贴墙，不要低头）",
       "② 靠墙天使 10 次（腰别离墙）",
       "③ 胸椎旋转 8 次/侧（眼睛跟手走）",
       "④ 门框胸肌拉伸 30 秒/侧（到紧不到痛）",
       "顺手：喝水 300 ml，看一眼今天日历里的主任务。",
   ]), "晨间", "FREQ=DAILY;COUNT=%d" % n_days)

ev("P1", "dsh-daily-evening", START, "22:00", 5,
   "【夜间】睡前打卡：今天动了吗",
   "\n".join([
       "只记 4 个数（手机备忘录或 健身计划/周打卡记录.csv）：",
       "有氧 ___ min ｜ 力量 ___ 次 ｜ 步数 ___ ｜ 游戏 ___ 分钟",
       "周日 20:00 统一结算一次，别每天算账、别每天称体重。",
   ]), "打卡", "FREQ=DAILY;COUNT=%d" % n_days)

# 每周固定骨架
for w in range(1, NWEEK + 1):
    p = phase_of(w)
    dl = is_deload(w)
    s = wstart(w)
    aero = AERO_DELOAD[p] if dl else AERO_STD[p]
    amin = ({k: max(10, int(round(v * 0.6))) for k, v in AERO_MIN[p].items()}
            if dl else AERO_MIN[p])
    smin = 20 if dl else STRENGTH_MIN[p]
    mon = s
    tue = s + dt.timedelta(days=1)
    wed = s + dt.timedelta(days=2)
    thu = s + dt.timedelta(days=3)
    fri = s + dt.timedelta(days=4)
    sat = s + dt.timedelta(days=5)
    sun = s + dt.timedelta(days=6)

    strength_event("P0", "monA", mon, "19:30", smin, "力量 A · 腿/臀/拉", MOVE_A, p, dl)
    strength_event("P0", "wedB", wed, "19:30", smin, "力量 B · 推/核心", MOVE_B, p, dl)

    cardio_event("P1", "tue", tue, "19:00", amin["tue"], "快走", Z2,
                 "节奏：能整句聊天。前 5 分钟慢走热身，最后 3 分钟降速。")
    cardio_event("P2", "thu", thu, "19:00", amin["thu"], "恢复走", Z1,
                 "昨天练过力量，今天只求血液循环，不追速度。")
    cardio_event("P2", "fri", fri, "19:00", amin["fri"], "自由格：快走/波浪走/打球",
                 Z2, "这格是留给你撒野的：打球、爬山、骑车、逛展暴走都算，按 1:1.5 折算额度。")
    cardio_event("P1", "sat", sat, "16:00", amin["sat"], "长有氧", Z2,
                 "本周的快乐担当：找个公园/操场，或直接约人打球。")
    cardio_event("P1", "sun", sun, SUNDAY_WALK_HM, 30, "散步 + 全身拉伸", Z1,
                 "只散步和拉伸，不练力量。")

    # 游戏：周六 3h（轻周 2h）；Tue/Thu 各 30min；周日 2h（按进度顺延后的内容周取任务）
    cw = content_week(w)
    if cw is not None:
        gc = G[cw]
        sat_task = gc["sat"]
        if not dl:
            sat_task = sat_task.replace("轻周：", "", 1)
        game_event("P0", "gsat", sat, WEEKEND_GAME_HM, 120 if dl else 180, cw, sat_task, "sat", w)
        if (not dl) and gc["mid"]:
            mid_task = gc["mid"].replace("轻周：", "", 1)
            game_event("P2", "gtue", tue, "20:00", 30, cw, mid_task, "mid", w)
            game_event("P2", "gthu", thu, "20:00", 30, cw, mid_task, "mid", w)
        if not dl:
            sun_task = gc["sun"] or (
                "接着周六继续：%s 的第 2 段；收工前更新 gamedev/NEXT.md + 写 3 行 DEVLOG" % SHORT.get(cw, gc["ms"]))
            game_event("P1", "gsun", sun, WEEKEND_GAME_HM, 120, cw, sun_task, "sun", w)

    # 周结算：周日 20:00
    desc = "\n".join([
        "第 %d 周（%s ~ %s）｜%s｜%s" % (w, s.strftime("%m-%d"), sun.strftime("%m-%d"),
                                        PHASE_NAME[p], "轻周（减载）" if dl else "标准周"),
        "填 4 个数：有氧 ___ min ｜ 力量 ___ 次 ｜ 游戏 ___ h ｜ 体重 ___ kg",
        "下周：1 个「必须完成」+ 2 个「可选」，写进 gamedev/NEXT.md",
        "本周唯一重点：" + FOCUS.get(w, "减载周：训练量砍 40%，不许加码" if dl else "按模板走，不加码"),
        "达标线：有氧 ≥%d min、力量 ≥2 次、日均步数 ≥%s；达标 = 100 分" % (aero, STEPS[p]),
        "三个问题：① 这周产生了什么「能用的东西」？② 有里程碑卡住吗？③ 计划要改吗（只在季度日改）",
    ])
    ev("P0", "dsh-w%02d-review" % w, sun, "20:00", 15,
       "【周结算】第 %d 周：4 个数 + 下周 1 必做 2 可选" % w, desc, "复盘")

# 理财事件
for (ds, hm, mins, title, act, win, latest, simp, prio) in FIN:
    d = dt.datetime.strptime(ds, "%Y-%m-%d").date()
    if d.weekday() == 5 and hm == "10:00":
        hm = "20:00"          # 周六上午是游戏大块，别撞
    elif d.weekday() == 6 and hm == "10:00":
        hm = "20:30"          # 周日上午是游戏 2 小时，别撞
    if title.startswith("季度日"):
        cat = "复盘"
        summ = "【季度】" + title.split("·", 1)[1]
    elif title.startswith("M24"):
        cat = "复盘"
        summ = "【决策】" + title
    else:
        cat = "理财"
        summ = "【理财】" + title.replace("理财·", "", 1)
    desc = "\n".join([
        "动作：" + act,
        "窗口：%s ｜ 最晚可接受：%s" % (win, latest),
        "简化版（70% 胜过 0）：" + simp,
        "这是全年唯一「过期作废」的一类事：理财窗口 > 其他一切。",
    ])
    ev(prio, "dsh-fin-%s" % ds.replace("-", ""), d, hm, mins,
       summ, desc, cat)

# 理财学习：前 24 周，每周日 18:30，90 分钟
STUDY = [
    (1, "建立框架：盘点资产/负债/现金流", "两张表：净资产表 + 月现金流表"),
    (2, "读《有效资产管理》1–5 章", "一页笔记：资产类别的长期收益与波动"),
    (3, "核心概念①：复利与通胀", "算一遍：90 万在 2.5% 通胀下 10 年后值多少"),
    (4, "核心概念②：波动 ≠ 风险", "写下「-8% 浮亏时我打算怎么做」"),
    (5, "核心概念③：相关性", "理解股债同跌（滞胀）为什么会发生"),
    (6, "核心概念④：费率与最大回撤", "学会用「最大回撤」而不是「波动率」看产品"),
    (7, "产品尽调①：中短债/同业存单指数", "看久期、信用等级、费率；候选 2 只"),
    (8, "产品尽调②：中长期纯债", "区分利率债/信用债；候选 1–2 只"),
    (9, "产品尽调③：黄金 ETF 与 REITs", "看跟踪误差、规模、折溢价；候选各 1 只"),
    (10, "产品尽调④：A 股宽基", "沪深 300 vs 中证 A500；候选 1–2 只"),
    (11, "产品尽调⑤：QDII 与跨境 ETF", "搞清限购、溢价、汇率；候选 2 只"),
    (12, "产品尽调⑥：固收+（可选）", "只搞懂一件事：它的「+」从哪来"),
    (13, "写 IPS 第 1 页：目标与期限", "3 年 / 5 年 / 10 年，三行"),
    (14, "写 IPS 第 2 页：回撤与比例", "写下 50/50 的理由，以及 -13 万时的动作"),
    (15, "写 IPS 第 3 页：再平衡与卖出", "阈值 5 个点；什么情况才卖"),
    (16, "IPS 自检：让朋友复述一遍", "朋友能复述 → IPS 合格"),
    (17, "实战：记录第一个月持仓", "市值/成本/偏离，不评价涨跌"),
    (18, "实战：核对定投扣款", "确认自动扣款真的发生了"),
    (19, "实战：读一次基金季报", "只看 3 项：规模、久期、前十大"),
    (20, "实战：算一次最大回撤", "用历史净值算一遍，感受数字"),
    (21, "实战：一次再平衡演练", "假设偏离 6 个点，写出 3 个卖出/买入动作"),
    (22, "实战：滞胀情景推演", "按方案 §4.7 算一遍，总资产约 85 万"),
    (23, "实战：保险复检", "4 张保单的保额/受益人/续费日各核一遍"),
    (24, "半年度小结", "3 行：做到什么 / 没做到什么 / 下半年只改哪一件事"),
]
for (w, topic, out) in STUDY:
    d = wstart(w) + dt.timedelta(days=6)
    desc = "\n".join([
        "第 %d 周 · 理财学习（%s）" % (w, topic),
        "产出物：" + out,
        "规则：① 只读有产出的章节，读不完就跳过；② 阶段三（产品尽调）已压缩，不求读完；",
        "③ 时间不够 → 砍成 30 分钟，只写产出物；④ 不把「学完」当作开始投资的门槛。",
    ])
    ev("P2", "dsh-study-%02d" % w, d, "18:30", 90,
       "【理财学习】第 %d 周 · %s" % (w, topic.split("：")[0]), desc, "理财")

# 月末体检（每月最后一个周日，季度日与 12 月除外）
def last_sunday(y, m):
    if m == 12:
        nxt = dt.date(y + 1, 1, 1)
    else:
        nxt = dt.date(y, m + 1, 1)
    d = nxt - dt.timedelta(days=1)
    while d.weekday() != 6:
        d -= dt.timedelta(days=1)
    return d


quarter_months = {(2027, 3), (2027, 6), (2027, 9), (2027, 12)}
months = [(2026, 12)] + [(2027, m) for m in range(1, 13)]
for (y, m) in months:
    d = last_sunday(y, m)
    if (y, m) in quarter_months:
        continue
    desc = "\n".join([
        "三线各 2 个指标：",
        "健身：体重 / 腰围（晨起空腹）｜游戏：有效小时 / 产出｜理财：定投是否按时 / 持仓偏离",
        "只回答 6 个问题：① 这月在推进还是在学？② 有里程碑卡住超过 8 周吗？③ 上次让真人玩/用我的东西是什么时候？",
        "④ 钱还按规则走吗（有没有想改比例）？⑤ 睡眠和颈肩还好吗？⑥ 还想继续吗？",
        "顺手：记一次持仓市值（10 分钟），不评价涨跌。",
    ])
    ev("P0", "dsh-monthly-%d%02d" % (y, m), d, "20:15", 30,
       "【月度体检】%d 月：三线各 2 个指标 + 6 个问题" % m, desc, "复盘")

# 计划年结束后的收尾（12/13 – 12/31）
ev("P1", "dsh-tail-start", dt.date(2027, 12, 13), "19:30", 20,
   "【收尾】计划年结束：只维持，不新开项目",
   "\n".join([
       "52 周跑完了。接下来 3 周只有三件事：",
       "① 维持最低量的运动和游戏（不加码）；② 把今年的东西整理成 3 个条目；",
       "③ 12/26 做年度复盘 + 首次再平衡。",
       "不要在这 3 周开始任何新项目——新年计划在 12/26 之后才写。",
   ]), "复盘")
ev("P0", "dsh-tail-review", dt.date(2027, 12, 19), "20:00", 15,
   "【周结算】收尾周：今年还剩什么没做",
   "只回答一句：今年最想带进明年的那件事是什么？其余全部允许没做完。", "复盘")

# ---------------- 临时调整（调整.json）：一次性改某一天 ----------------
ADJ_PATH = os.path.join(HERE, "调整.json")


def _local_of(dtstart):
    return dt.datetime.strptime(dtstart, "%Y%m%dT%H%M%SZ") + dt.timedelta(hours=8)


def apply_adjustments():
    if not os.path.exists(ADJ_PATH):
        return
    with open(ADJ_PATH, encoding="utf-8") as f:
        adj = json.load(f)
    to_remove = set()
    for item in adj.get("skip", []):
        d = dt.datetime.strptime(item["date"], "%Y-%m-%d").date()
        text = item.get("含", "")
        for i, e in enumerate(EVENTS):
            if text and text not in e["summary"]:
                continue
            if e.get("rrule"):
                t = _local_of(e["dtstart"])
                e.setdefault("exdate", []).append(utc(d, "%02d:%02d" % (t.hour, t.minute)))
            elif _local_of(e["dtstart"]).date() == d:
                to_remove.add(i)
    for i in sorted(to_remove, reverse=True):
        EVENTS.pop(i)
    for n, item in enumerate(adj.get("add", [])):
        d = dt.datetime.strptime(item["date"], "%Y-%m-%d").date()
        ev(item.get("prio", "P0"),
           item.get("uid") or ("dsh-adj-%s-%d" % (item["date"].replace("-", ""), n)),
           d, item["time"], int(item.get("minutes", 30)), item["summary"],
           item.get("desc", ""), item.get("cat", "临时"))


apply_adjustments()

print("events:", len(EVENTS))

# ---------------------------------------------------------------- 输出
D_ = {k: [e for e in EVENTS if e["prio"] == k] for k in ("P0", "P1", "P2")}

std_ics = ics_text(EVENTS, "2027 整合总计划（健身·游戏·理财）",
                   "一条日历三条线：每天 3 条提醒 + 周日结算 + 理财窗口。标准版含全部 P0/P1/P2。")
light_ics = ics_text(D_["P0"], "2027 总计划·轻量版（只留 P0）",
                     "超忙月份用：只留晨间、两次力量、周六游戏大块、周结算、理财窗口、月度体检。")

with open(os.path.join(HERE, "总计划日历.ics"), "w", encoding="utf-8", newline="") as f:
    f.write(std_ics)
with open(os.path.join(HERE, "总计划日历_轻量版.ics"), "w", encoding="utf-8", newline="") as f:
    f.write(light_ics)

# 订阅目录：本机小服务只对外暴露这一个文件（重新生成后手机订阅自动拿到新内容）
SUB_DIR = os.path.join(HERE, "订阅")
os.makedirs(SUB_DIR, exist_ok=True)
with open(os.path.join(SUB_DIR, "plan.ics"), "w", encoding="utf-8", newline="") as f:
    f.write(std_ics)

# 分批文件（iOS 对超大 ics 偶尔不显示「添加全部」，分批更稳）
BATCH_DIR = os.path.join(HERE, "分批导入")
os.makedirs(BATCH_DIR, exist_ok=True)


def _local_date(e):
    return (dt.datetime.strptime(e["dtstart"], "%Y%m%dT%H%M%SZ") + dt.timedelta(hours=8)).date()


BATCHES = [
    ("1_2026年12月", dt.date(2026, 12, 1), dt.date(2026, 12, 31)),
    ("2_2027年1-3月", dt.date(2027, 1, 1), dt.date(2027, 3, 31)),
    ("3_2027年4-6月", dt.date(2027, 4, 1), dt.date(2027, 6, 30)),
    ("4_2027年7-9月", dt.date(2027, 7, 1), dt.date(2027, 9, 30)),
    ("5_2027年10-12月", dt.date(2027, 10, 1), dt.date(2027, 12, 31)),
]
for name, a, b in BATCHES:
    sub = [e for e in EVENTS if a <= _local_date(e) <= b]
    txt = ics_text(sub, "总计划 · %s" % name.split("_", 1)[1],
                   "2027 整合总计划分批导入文件（%d 条），与全量文件内容一致。" % len(sub))
    with open(os.path.join(BATCH_DIR, "总计划_%s.ics" % name), "w", encoding="utf-8", newline="") as f:
        f.write(txt)
    print("batch", name, len(sub))

# ---- CSV 总览
fin_by_week = {}
for (ds, hm, mins, title, act, win, latest, simp, prio) in FIN:
    d = dt.datetime.strptime(ds, "%Y-%m-%d").date()
    if d < START:
        continue
    w = (d - START).days // 7 + 1
    if 1 <= w <= NWEEK:
        fin_by_week.setdefault(w, []).append(title.split("·")[-1])

csv_rows = [["周次", "起始日", "结束日", "阶段", "周型", "有氧目标分钟", "力量次数",
             "日均步数目标", "游戏里程碑", "游戏本周主任务", "理财动作", "本周重点"]]
for w in range(1, NWEEK + 1):
    p = phase_of(w)
    dl = is_deload(w)
    s = wstart(w)
    e = wend(w)
    aero = AERO_DELOAD[p] if dl else AERO_STD[p]
    cw2 = w - GAME_DELAY
    gm = G.get(cw2, {}) if 1 <= cw2 <= NWEEK else {}
    csv_rows.append([
        str(w), s.isoformat(), e.isoformat(), PHASE_NAME[p],
        "轻周（减载）" if dl else "标准周", str(aero), "2", STEPS[p],
        gm.get("ms", ""), (gm.get("sat", "")[:40] if gm.get("sat") else ""),
        " / ".join(fin_by_week.get(w, [])) or "",
        FOCUS.get(w, ""),
    ])
with open(os.path.join(HERE, "周计划总览.csv"), "w", encoding="utf-8-sig", newline="") as f:
    csv.writer(f).writerows(csv_rows)

# ---- Markdown
MS_INFO = {
    "M0": ("启动：环境 + 方向", 4),
    "M1": ("第一个完整小游戏（发布到 itch.io）", 12),
    "M2": ("改设计：加一个机制 + 3 个数值版本", 10),
    "M3": ("发布一个 mod", 24),
    "M4": ("一次 game jam（48 小时）", 12),
    "M5a": ("垂直切片·前半：灰盒 + 核心循环", 30),
    "M5b": ("垂直切片·后半：打磨 + 盲测 + 发布", 30),
    "M6": ("决策：继续 / 换想法 / 转作品集", 0),
    "作品集": ("整理成 3 个作品条目", 9),
    "推进": ("按决策推进（A 完整版 / B 新点子）", 36),
    "收口": ("反馈 / 小版本 / 年末版本", 18),
    "复盘": ("年度复盘 + 明年候选", 18),
}

weeks_by_ms = {}
for w in sorted(G):
    weeks_by_ms.setdefault(G[w]["ms"], []).append(w)

ms_lines = ["| 里程碑 | 预算 | 周次 | 日期（预计，可顺延） | 保底（时间不够做到这算过） |",
            "|---|---|---|---|---|"]
BAODI = {
    "M0": "能跑 hello world", "M1": "本地能完整玩一局", "M2": "1 个机制版本 + 1 篇 devlog",
    "M3": "本地能跑的 mod，不发布", "M4": "交了就行", "M5a": "灰盒核心循环 + 1 次盲测",
    "M5b": "公开 demo + 3 条反馈", "M6": "写下决策，不拖", "作品集": "1 个条目也能发",
    "推进": "每周一个可验证小步", "收口": "年内发布 ≥2 个东西", "复盘": "3 行也算",
}
for ms, ws in weeks_by_ms.items():
    a, b = min(ws) + GAME_DELAY, min(max(ws) + GAME_DELAY, NWEEK)
    name, hrs = MS_INFO[ms]
    span = "第 %d–%d 周" % (a, b) if a != b else "第 %d 周" % a
    date = "%s ~ %s" % (wstart(a).strftime("%Y-%m-%d"), wend(b).strftime("%Y-%m-%d"))
    ms_lines.append("| %s %s | %s | %s | %s | %s |" % (
        ms, name, ("%dh" % hrs) if hrs else "—", span, date, BAODI[ms]))

week_lines = ["| 周 | 日期 | 周型 | 健身 | 游戏 | 理财 |", "|---|---|---|---|---|---|"]
for w in range(1, NWEEK + 1):
    p = phase_of(w)
    dl = is_deload(w)
    s = wstart(w)
    aero = AERO_DELOAD[p] if dl else AERO_STD[p]
    cw3 = w - GAME_DELAY
    gm = G.get(cw3, {}) if 1 <= cw3 <= NWEEK else {}
    fin = " / ".join(fin_by_week.get(w, [])) or "—"
    game = "%s %s" % (gm.get("ms", "—"), gm.get("part", "")) if gm else "—"
    week_lines.append("| %d | %s~%s | %s | %s 有氧 %d · 力量 2 · 步数 %s | %s | %s |" % (
        w, s.strftime("%m-%d"), wend(w).strftime("%m-%d"),
        "🔻轻" if dl else "标准", PHASE_NAME[p][:3], aero, STEPS[p], game, fin))

fin_lines = ["| 日期 | 动作 | 窗口 | 最晚 | 简化版 |", "|---|---|---|---|---|"]
for (ds, hm, mins, title, act, win, latest, simp, prio) in FIN:
    fin_lines.append("| %s | %s | %s | %s | %s |" % (ds, title, win, latest, simp))

body_path = os.path.join(HERE, "_plan_body.md")
with open(body_path, encoding="utf-8") as f:
    body = f.read()
if GAME_DELAY > 0:
    _note = ("> **进度顺延**：截至 %s，游戏线已顺延 **%d 周**（%s）。"
             "后续游戏事件整体后移 %d 周；健身、理财的日期不动。"
             % (PROGRESS_UPDATED or "今天", GAME_DELAY, PROGRESS_NOTE, GAME_DELAY))
else:
    _note = "> **当前无顺延**（`game_delay_weeks = 0`）：游戏内容周 = 日历周。"
body = (body.replace("{{WEEK_TABLE}}", "\n".join(week_lines))
            .replace("{{MS_TABLE}}", "\n".join(ms_lines))
            .replace("{{FIN_TABLE}}", "\n".join(fin_lines))
            .replace("{{PROGRESS_NOTE}}", _note)
            .replace("{{N_STD}}", str(len(EVENTS)))
            .replace("{{N_LIGHT}}", str(len(D_["P0"]))))
with open(os.path.join(HERE, "2027整合总计划.md"), "w", encoding="utf-8") as f:
    f.write(body)

print("标准版事件:", len(EVENTS), " 轻量版事件:", len(D_["P0"]))
for fn in ("总计划日历.ics", "总计划日历_轻量版.ics"):
    print(fn, round(os.path.getsize(os.path.join(HERE, fn)) / 1024, 1), "KB")

# 自动上传到 GitHub（有 .github_token 才执行；失败不影响本次生成）
if os.path.exists(os.path.join(HERE, ".github_token")):
    try:
        import subprocess
        subprocess.run([sys.executable, os.path.join(HERE, "_publish.py")], check=False)
    except Exception as _e:  # noqa: BLE001
        print("[build] 上传步骤出错（忽略）:", _e)
