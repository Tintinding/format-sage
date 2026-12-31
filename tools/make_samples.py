"""生成 evals/samples/ 下的 25 份测试样本（5 格式 × 5 种缺陷）。

用法：
    python tools/make_samples.py            # 生成全部样本
    python tools/make_samples.py --check    # 只检查 25 份样本是否齐全

样本命名：<format>-<NN>-<defect>.<ext>，defect 取值：
    plain         完全无排版（零样式、零层级、零列表/表格结构）
    messy         排版混乱（字号/字体/颜色/对齐乱、手打符号、表格坏）
    reversed      段落前后颠倒（章节倒序、列表倒序、结论在最后、表格行倒置）
    inconsistent  风格不一致（同类元素写法/字号/字体/对齐不统一、层级跳跃）
    dense         信息堆砌、无结构（大段散文、无标题、一页多主题、长文本溢出）

只依赖标准库与 tools/sample_builders.py。生成的文件静态提交进仓库，
后续 evals/score.py 与 tests/test_samples.py 直接读这些文件，不需要重跑本脚本。
"""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from sample_builders import (  # noqa: E402
    DocxBuilder,
    PdfBuilder,
    PptxBuilder,
    XlsxBuilder,
    excel_date,
    text_width,
    wrap_text,
)

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "evals" / "samples"
FORMATS = ("md", "docx", "pptx", "xlsx", "pdf")
DEFECTS = ("plain", "messy", "reversed", "inconsistent", "dense")


def sample_path(fmt: str, defect: str) -> Path:
    index = DEFECTS.index(defect) + 1
    return SAMPLES / fmt / f"{fmt}-{index:02d}-{defect}.{fmt}"


def _write_text(path: Path, text: str) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8", newline="\n")
    return path


# ===========================================================================
# Markdown
# ===========================================================================


def build_md() -> list[Path]:
    paths = []

    # 01 完全无排版：纯文本，无任何 Markdown 标记，无空行
    plain = (
        "云杉协作 3.8 版本发布说明本次发布面向所有企业版与团队版用户，计划于 2026 年 12 月 18 日全量上线，"
        "核心目标是缩短跨部门审批链路并降低移动端同步延迟。本版本共新增 12 项功能、修复 34 个缺陷，"
        "其中审批流支持按金额自动分流（阈值 50,000 元），移动端首屏加载时间从 2.4 秒降到 1.1 秒。\n"
        "升级方式为管理员在后台点击立即升级，预计停机 15 分钟，升级前请备份工作区数据。已知问题包括旧版模板导入后编号可能重置、"
        "部分 iOS 13 设备无法显示评论红点，这两项将在 3.8.1 修复。\n"
        "如遇问题请联系 support@example.com，或查看完整变更日志 https://example.com/release/3.8 。"
        "产品负责人林晓（linxiao@example.com）将在 12 月 19 日 15:00 的线上说明会上答疑。\n"
    )
    paths.append(_write_text(sample_path("md", "plain"), plain))

    # 02 排版混乱
    messy = """# 市场部周报（2026-12-21 至 2026-12-27）

# 本周核心数据
本周市场部一共做了 5 场活动，**新增线索 1,280 条**，比上周增长 18.6%，转化率 12.4%，投放预算花了 48,000 元，剩余预算 12,500 元。✅ 数据达标
#### 渠道明细
| 渠道 | 花费 | 线索 | 转化率
|---|---|---|---
| 搜索广告 | 28,000 元 | 760 条 | 13.2%
| 内容投放 | 12,000 | 320 | 9.8% |
| 社群裂变 | 8,000 元 | 200 条 | 14.5%



# 问题和风险
* 华东区线下沙龙报名人数不足，原计划 80 人实际到场 41 人
+ 官网落地页在 iOS 15 上加载超过 4 秒
• 物料印刷延迟 2 天，影响 12 月 24 日的活动
1) 与设计部确认主视觉改版时间
2) 重新核算 2027 年 1 月投放预算 60,000 元

## 下周计划
- 12 月 29 日完成年度复盘初稿
- **整段加粗的废话：下周我们要继续努力把每一个渠道的投放效果都做好，持续优化素材和落地页，争取在月底前把线索成本降到 35 元以内，并且和销售部对齐线索跟进流程，确保每一条线索都能在 24 小时内被跟进，同时把周报模板统一，避免再出现口径不一致的问题。**
==待确认==：社群裂变渠道的 200 条线索里有 36 条重复，需不需要去重？联系人：陈默 chenmo@example.com 或访问 https://example.com/campaign/q4 看明细
"""
    paths.append(_write_text(sample_path("md", "messy"), messy))

    # 03 段落前后颠倒：章节倒序、列表倒序、结论在最后
    reversed_md = """# 产品评审会议纪要（云杉协作 2.4）

## 六、后续行动
5. 林晓在 12 月 30 日前把修订后的排期发到项目群。
4. 陈默在 12 月 29 日前补测 iOS 低版本兼容性。
3. 周远在 12 月 26 日前确认设计稿终版。
2. 测试组在 12 月 25 日前完成回归用例评审。
1. 产品组在 12 月 24 日前冻结 2.4 需求范围。

## 五、遗留问题
- 低端安卓机型的同步延迟是否纳入本期优化，未定。
- 审批流新阈值 50,000 元是否需要按部门区分，未定。
- 2.4 版本的市场发布时间是否与 12 月 31 日财务结算冲突，未定。

## 四、会议决议
本次会议决定 2.4 版本按原计划在 2027 年 1 月 15 日发布，预算上限 120,000 元，优先交付审批流与移动端同步两项能力；其余需求进入 2.5 评估池。

## 三、讨论要点
- 移动端同步：现有方案在弱网下重试 3 次，平均耗时 4.8 秒，需优化到 2 秒以内。
- 审批流：按金额自动分流可减少 40% 的人工审批，但需要法务确认合规口径。
- 排期：设计稿比原计划晚 5 天，测试窗口被压缩到 8 个工作日。

## 二、会议信息
时间：2026 年 12 月 22 日 14:00–15:30
地点：线上会议（会议号 682 114 907）
参会人：林晓（产品）、陈默（研发）、周远（设计）、赵宁（测试）
记录人：赵宁 zhaoning@example.com

## 一、会议背景
为确认 2.4 版本范围与排期，产品组于 2026 年 12 月 18 日发起本次评审，相关材料见 https://example.com/docs/prd-2.4 。

结论：2.4 版本按期发布，预算 120,000 元，范围只保留审批流与移动端同步。
"""
    paths.append(_write_text(sample_path("md", "reversed"), reversed_md))

    # 04 风格不一致 / 层级跳跃
    inconsistent_md = """# 订单服务缓存改造方案

## 1. 背景
订单查询接口在大促期间 P99 延迟达到 1,200 ms，数据库 QPS 峰值 8,600，需要引入缓存层把读请求挡在数据库之前。目标是把 P99 降到 300ms 以内,并把数据库 QPS 压到 3,000 以下。改造窗口定在 2026-12-20 凌晨 02:00 至 04:00。

#### 2、目标
- 读请求命中率达到 90% 以上
- 缓存故障时自动降级到数据库
- 改造后接口兼容旧版本,不影响 v1 客户端
#### 三 方案
采用 Redis 7.2 集群（3 主 3 从），key 规则为 `order:{order_id}`，TTL 设置为 30 分钟。
1. 写路径：更新数据库后删除缓存（Cache Aside）
2.  读路径：先读缓存，未命中再读数据库并回填
3.   回填时加分布式锁，锁超时 3 秒
##### 4 风险
- 缓存击穿：热点 key 过期瞬间大量请求打到数据库
- 数据不一致：删除缓存失败时可能读到旧值
- 内存成本：预计新增 6 台 16GB 实例，月费用 18,000 元

## 5. 回滚
保留旧开关 `cache.enabled=false`，异常时 5 分钟内可关闭缓存。监控看板见 https://example.com/dashboard/order-cache ，告警发到 ops@example.com 。

## 6、参考
- 官方文档：<https://redis.io/docs/latest/operate/oss_and_stack/management/replication/>
- 历史方案：https://example.com/docs/cache-v0
- 压测报告见 [这里](https://example.com/docs/benchmark-2026-12)

## 七 附录
现有配置片段
```
order.cache.ttl=1800
order.cache.maxsize=100000
```
"""
    paths.append(_write_text(sample_path("md", "inconsistent"), inconsistent_md))

    # 05 信息堆砌、无结构
    dense_md = """# 用户调研报告摘要
本次调研于 2026 年 11 月 3 日至 11 月 30 日开展，共回收有效问卷 1,280 份，覆盖华东、华南、华北三个区域的企业客户与个人用户，其中企业客户 412 份、个人用户 868 份；调研围绕协作工具的审批、同步、搜索三项高频功能展开，重点了解用户在弱网环境下的使用习惯与付费意愿，样本中 67.3% 的受访者每周使用协作工具超过 5 次，42.8% 的受访者表示愿意为更快的同步速度支付每年 199 元的订阅费，另有 18.5% 的受访者希望提供按次付费的方案，整体付费意愿比 2025 年同期提升 9.6 个百分点，但价格敏感度仍然较高，超过一半的受访者在 299 元以上会重新考虑；调研还发现审批功能的平均使用时长占比达到 23.4%，而搜索功能的满意度只有 3.6 分（满分 5 分），主要抱怨是搜索结果排序不准确、历史记录无法按人筛选、移动端搜索框位置不好找；在访谈环节，我们深度访谈了 24 位客户，其中 9 位来自制造业、7 位来自互联网行业、5 位来自零售业、3 位来自教育行业，访谈记录整理见 https://example.com/research/2026-q4 ，访谈纪要联系人苏晴 suqing@example.com ，本次调研预算 85,000 元，由市场研究组与产品组共同执行，执行周期 28 天，最终形成 46 页报告与 12 条改进建议，改进建议已同步到 2027 年产品规划，优先级最高的三条分别是优化搜索结果排序、增加按人筛选历史记录、重做移动端搜索入口；[ ] 把访谈原始记录归档到知识库 [ ] 和设计组对齐移动端搜索改版 [ ] 在 12 月 15 日前完成改进建议评审 备注：以上百分比均为四舍五入到小数点后一位的结果，部分分项之和可能不等于 100%，样本量与置信区间说明见附录，本摘要仅覆盖调研的主要发现，完整结论以正式报告为准，报告正文中的 1,280 份样本、67.3% 高频使用占比与 42.8% 付费意愿数据在正式报告中会按区域拆分展示，便于各区域负责人参考。
"""
    paths.append(_write_text(sample_path("md", "dense"), dense_md))

    return paths


# ===========================================================================
# DOCX
# ===========================================================================


def build_docx() -> list[Path]:
    paths = []

    # 01 完全无排版：只有裸段落，无 pPr / rPr / 样式引用 / 表格
    doc = DocxBuilder("华东区重点客户回访纪要")
    doc.paragraph(
        "华东区重点客户回访纪要 回访时间 2026 年 12 月 9 日，回访对象为恒远物流、星海零售、青禾食品三家重点客户，"
        "由客户成功部林晓与销售部周远共同完成。三家客户本年度合同金额合计 268,000 元，续约意向分别为恒远物流确定续约、"
        "星海零售待内部审批、青禾食品希望下调 8% 的服务费，相关报价单已发送至 zhouyuan@example.com 并在 "
        "https://example.com/crm/renewal 留档。"
    )
    doc.paragraph(
        "恒远物流反馈调度模块在高峰期偶发卡顿，平均每周 2 次，每次持续约 5 分钟，客户希望在下个版本优先修复；"
        "星海零售提出需要按门店维度导出对账单，目前只能按区域导出，预计影响 14 家门店的月度对账；"
        "青禾食品对培训服务不满意，认为 2026 年 11 月的两次线上培训内容重复，要求补充一次针对新员工的实操培训。"
        "客户成功部计划在 12 月 20 日前给出书面回复，联系人电话 021-5550-1234。"
    )
    paths.append(doc.save(sample_path("docx", "plain")))

    # 02 排版混乱
    doc = DocxBuilder("2026 年第四季度复盘会议纪要")
    doc.empty()
    doc.paragraph("云杉科技 2026 年第四季度复盘会议纪要", size=28, bold=True, color="FF0000",
                  font="黑体", align="center")
    doc.paragraph("会议时间：2026 年 12 月 26 日 14:00", size=14, color="0000FF",
                  align="center", line=2.0)
    doc.empty(2)
    doc.paragraph("参会人员：林晓、陈默、周远、赵宁、苏晴", size=9, color="00B050",
                  font_ascii="Comic Sans MS", font="宋体", align="right")
    doc.paragraph("1. 第四季度营收 3,280,000 元，同比增长 12.4%", size=16, font="微软雅黑",
                  after=0, line=1.0)
    doc.paragraph("2. 新增企业客户 38 家，续约率 86.5%", size=11, color="0070C0")
    doc.paragraph("• 毛利率 61.2%，较上季度下降 1.8 个百分点", size=20, color="7030A0",
                  font_ascii="Times New Roman", font="宋体", before=24)
    doc.paragraph("★ 客服工单量 1,460 单，平均响应 3.2 小时", size=10, color="FF0000",
                  align="right")
    doc.empty(3)
    doc.paragraph("存在的问题", size=18, bold=True, color="0070C0", align="center", after=20)
    doc.paragraph("华东区交付延期 2 个项目，主要原因是实施顾问人手不足", size=12,
                  first_line=24, line=1.5)
    doc.paragraph("产品侧需求变更 17 次，其中 6 次未走变更流程", size=14, color="7030A0",
                  after=20, line=1.0)
    doc.empty()
    doc.table(
        [
            ["部门", "预算(元)", "实际(元)", "差异"],
            ["市场部", "56,000", "61,200", "-5,200"],
            ["销售部", "120,000", "118,500", "1,500"],
            ["交付部", "80,000", "92,300", "-12,300"],
        ],
        widths=[3000, 3000, 3000, 3000],
        tbl_width=12000,
        font="宋体",
    )
    doc.empty()
    doc.paragraph(">>> 下季度重点：控制交付成本，把实施顾问人均项目数从 3 个提升到 4 个",
                  size=14, color="00B050")
    doc.paragraph(">>> 预算申请：2027 年第一季度市场预算 180,000 元，待财务审批",
                  size=12, bold=True, underline=True)
    doc.empty()
    doc.paragraph("记录人：苏晴 suqing@example.com 详见 https://example.com/meeting/2026-q4-review",
                  size=9, color="808080", align="right")
    doc.empty(2)
    paths.append(doc.save(sample_path("docx", "messy")))

    # 03 段落前后颠倒：章节倒序、待办倒序、表格列与行倒置、结论在最后
    doc = DocxBuilder("云杉协作 2.0 项目结项复盘")
    doc.paragraph("云杉协作 2.0 项目结项复盘", style="Heading1")
    doc.paragraph("后续改进计划", style="Heading1")
    doc.paragraph("3. 12 月 31 日前完成项目文档归档。", left=24)
    doc.paragraph("2. 12 月 28 日前完成重点客户回访。", left=24)
    doc.paragraph("1. 12 月 25 日前补齐验收签字页。", left=24)
    doc.paragraph(
        "项目得以提前结项，原因在于实施周期比计划缩短了 10 天，且外部采购成本下降了 6.4%，"
        "因此团队决定把原定 12 月 31 日的结项评审提前到 12 月 15 日完成。"
    )
    doc.paragraph("遗留问题", style="Heading1")
    doc.paragraph("3. 移动端离线草稿的冲突合并策略仍需在 2.1 版本确认。", left=24)
    doc.paragraph("2. 历史数据迁移工具只覆盖了 2024 年之后的数据，更早数据需人工处理。", left=24)
    doc.paragraph("1. 星海零售的定制报表尚未验收，客户同意延后到 2027 年 1 月。", left=24)
    doc.paragraph("目标达成情况", style="Heading1")
    doc.paragraph(
        "项目在 2026 年 6 月 1 日启动，原定周期 28 周，实际用时 26 周；核心目标包括审批流上线、"
        "移动端同步优化与权限体系改造，三项均已完成。下表为各月支出情况（列与行均为倒序）："
    )
    doc.table(
        [
            ["结余(元)", "预算(元)", "实际支出(元)", "月份"],
            ["27,700", "480,000", "452,300", "合计"],
            ["4,000", "90,000", "86,000", "2026-12"],
            ["2,700", "95,000", "92,300", "2026-11"],
            ["2,000", "80,000", "78,000", "2026-10"],
            ["1,000", "75,000", "74,000", "2026-09"],
            ["4,000", "70,000", "66,000", "2026-08"],
            ["14,000", "70,000", "56,000", "2026-07"],
        ],
        widths=[2250, 2250, 2250, 2276],
        tbl_width=9026,
        header_bold=True,
        borders=True,
        cell_align="right",
    )
    doc.paragraph("项目背景与目标", style="Heading1")
    doc.paragraph(
        "为支撑企业客户增长，产品部于 2026 年 5 月立项云杉协作 2.0 版本，项目编号 XS-2026-02，"
        "项目负责人林晓，核心成员包括陈默、周远、赵宁、苏晴，验收材料见 https://example.com/project/xs-2.0 。"
    )
    doc.paragraph(
        "结论：项目按期在 2026 年 12 月 15 日结项，总投入 452,300 元，低于预算 480,000 元，投资回报率 1.8。"
    )
    paths.append(doc.save(sample_path("docx", "reversed")))

    # 04 风格不一致 / 层级跳跃
    doc = DocxBuilder("考勤与休假制度通知")
    doc.paragraph("考勤与休假制度通知", style="Heading1")
    doc.paragraph(
        "为规范公司考勤管理，现将 2027 年 1 月 1 日起执行的考勤与休假制度通知如下，请全体员工遵照执行。",
        size=12, font="宋体", first_line=24, line=1.5,
    )
    doc.paragraph("一、工作时间", style="Heading2")
    doc.paragraph("标准工作时间为周一至周五 09:00–18:00，午休 12:00–13:00。", size=12, font="宋体")
    doc.paragraph("（一）弹性打卡", style="Heading3")
    doc.paragraph("员工可在 08:30–10:00 之间弹性上班，每日工作时长不少于 8 小时。",
                  size=11, font="微软雅黑", first_line=21, line=1.15)
    doc.paragraph("二、请假类型", style="Heading1")
    doc.paragraph("1. 年假：入职满 1 年 5 天，满 3 年 10 天，满 5 年 15 天。", size=14, font="宋体")
    doc.paragraph("2. 病假：需提供二级以上医院证明，全年累计不超过 15 天。", size=11, bold=True)
    doc.paragraph("• 事假：按天扣减当日工资，需提前 1 个工作日申请。", size=12, color="0070C0",
                  font="微软雅黑")
    doc.paragraph("(3) 婚假：10 天，需在领证后 6 个月内使用。", size=12, font="宋体")
    doc.paragraph("三、审批流程", style="Heading1")
    doc.paragraph("请假 3 天以内由直属主管审批，3 天以上由部门负责人审批，超过 7 天需报人力资源部备案。",
                  size=12, font="宋体", first_line=24)
    doc.paragraph("（一）紧急情况", style="Heading3")
    doc.paragraph("突发疾病或家庭紧急情况可先电话报备，事后 2 个工作日内补交申请。",
                  size=12, font="微软雅黑", before=18, after=18, line=2.0)
    doc.paragraph("四、附则", style="Heading2")
    doc.paragraph("本制度自 2027 年 1 月 1 日起施行，由人力资源部负责解释。",
                  size=12, font="宋体", bold=True, align="center")
    doc.paragraph("咨询电话 021-5550-8899，邮箱 hr@example.com，制度原文见 https://example.com/hr/attendance-2027 。",
                  size=10, color="808080", align="right")
    doc.paragraph("人力资源部 2026 年 12 月 28 日", size=12, font="宋体", align="right")
    paths.append(doc.save(sample_path("docx", "inconsistent")))

    # 05 信息堆砌、无结构
    doc = DocxBuilder("供应商合作方案说明")
    doc.paragraph(
        size=11,
        runs=[
            {"text": "经过对三家供应商的比价与两轮现场考察，云杉科技拟与恒信包装签订 2027 年度包装材料采购框架协议，"
                     "本次采购覆盖华东与华南两个仓，预计年度用量为 120 万只纸箱与 45 万卷胶带，合同期 12 个月，"
                     "自 2027 年 1 月 1 日起至 2027 年 12 月 31 日止，报价方面恒信包装给出年度总价 1,250,000 元（含税），"
                     "折合整体折扣 8.5 折，较 2026 年合同金额下降 6.2%，付款条件为月结 60 天，交付周期 45 天，"
                     "紧急订单 7 天内响应，质保期为交付后 12 个月，包装破损率承诺不高于 0.3%，如连续两个月超过 0.5% "
                     "我方有权要求更换批次并扣减当月货款的 5%，此外对方同意免费提供 2 次现场包装规范培训并每季度提交一次质量报告，",
             "bold": False},
            {"text": "综合来看该方案在价格、交付与质量条款上均优于另外两家候选供应商，建议按此方案推进签约。", "bold": True},
        ],
        line=1.0,
    )
    doc.paragraph(
        "费用对比：三家供应商的年度报价分别为恒信包装 1,250,000 元、华彩纸业 134 万元、瑞丰包装 128.5 万元，"
        "虽然瑞丰包装报价最低，但其交付周期需要 60 天且破损率承诺为 0.8%，华彩纸业在华东仓的响应速度较好但无法覆盖华南仓，"
        "综合评估后仍推荐恒信包装，详细对比如下。",
        size=11,
        runs=[
            {"text": "费用对比：", "bold": True},
            {"text": "三家供应商的年度报价分别为恒信包装 1,250,000 元、华彩纸业 134 万元、瑞丰包装 128.5 万元，"
                     "虽然瑞丰包装报价最低，但其交付周期需要 60 天且破损率承诺为 0.8%，华彩纸业在华东仓的响应速度较好但无法覆盖华南仓，"
                     "综合评估后仍推荐恒信包装，详细对比如下。"},
        ],
        line=1.0,
    )
    doc.table(
        [
            ["供应商", "年度报价", "交付周期", "破损率承诺"],
            ["恒信包装", "1,250,000 元", "45 天", "0.3%"],
            ["华彩纸业", "134 万元", "50 天", "0.5%"],
            ["瑞丰包装", "128.5 万元", "60 天", "0.8%"],
        ],
        widths=[2750, 2750, 2750, 2750],
        tbl_width=11000,
        font="宋体",
    )
    doc.paragraph(
        "执行安排：合同签订后由采购部在 5 个工作日内完成供应商建档，财务部在 2027 年 1 月 10 日前完成首期预付款 125,000 元的审批与支付，"
        "仓储部负责首批到货验收并在 3 个工作日内反馈验收单，质量部按季度抽检并留存记录，相关模板见 "
        "https://example.com/procurement/templates ，对接人周远 zhouyuan@example.com ，请各部门在 12 月 31 日前确认上述安排，"
        "如有异议请联系采购部电话 021-5550-6677，另外需要提醒的是如果 2027 年一季度用量低于计划的 80%，合同中的阶梯返点条款将自动失效，"
        "这一点需要销售部在月度经营会上同步。",
        size=11,
        runs=[
            {"text": "执行安排：", "bold": True},
            {"text": "合同签订后由采购部在 5 个工作日内完成供应商建档，财务部在 2027 年 1 月 10 日前完成首期预付款 125,000 元的审批与支付，"
                     "仓储部负责首批到货验收并在 3 个工作日内反馈验收单，质量部按季度抽检并留存记录，相关模板见 "
                     "https://example.com/procurement/templates ，对接人周远 zhouyuan@example.com ，请各部门在 12 月 31 日前确认上述安排，"
                     "如有异议请联系采购部电话 021-5550-6677，另外需要提醒的是如果 2027 年一季度用量低于计划的 80%，合同中的阶梯返点条款将自动失效，"
                     "这一点需要销售部在月度经营会上同步。"},
        ],
        line=1.0,
    )
    doc.paragraph(
        "其他说明：本方案涉及的 1,250,000 元为含税总价，不含运费与装卸费，运费按实际发生额另行结算，预计全年运费约 36,000 元；"
        "以上价格有效期至 2026 年 12 月 31 日，逾期需重新询价；本方案经 2026 年 12 月 18 日采购评审会审议通过，"
        "评审纪要编号 CG-2026-041，参会人员包括林晓、周远、苏晴、陈默，会议纪要与比价材料已归档至共享目录，如需查阅请联系采购部。",
        size=11,
        runs=[
            {"text": "其他说明：", "bold": True},
            {"text": "本方案涉及的 1,250,000 元为含税总价，不含运费与装卸费，运费按实际发生额另行结算，预计全年运费约 36,000 元；"
                     "以上价格有效期至 2026 年 12 月 31 日，逾期需重新询价；本方案经 2026 年 12 月 18 日采购评审会审议通过，"
                     "评审纪要编号 CG-2026-041，参会人员包括林晓、周远、苏晴、陈默，会议纪要与比价材料已归档至共享目录，如需查阅请联系采购部。"},
        ],
        line=1.0,
    )
    paths.append(doc.save(sample_path("docx", "dense")))

    return paths


# ===========================================================================
# PPTX
# ===========================================================================


def build_pptx() -> list[Path]:
    paths = []

    # 01 完全无排版：blank 版式 + 单一文本框，全部 12pt 同字体同色，无 bullet
    deck = PptxBuilder("云杉笔记 2.0 内部宣讲")
    pages = [
        [
            "云杉笔记 2.0 内部宣讲 2026 年 12 月 17 日 产品部 林晓 本次宣讲介绍 2.0 版本的三个核心变化：全新编辑器、跨端同步与团队知识库，"
            "目标是在 2027 年第一季度把月活跃用户从 86 万提升到 120 万，付费转化率从 12.4% 提升到 18.6%。",
            "全新编辑器支持 Markdown 快捷输入与块级拖拽，平均编辑速度提升 22%，移动端首屏加载时间从 1.8 秒降到 0.9 秒。",
            "跨端同步采用增量同步方案，单次同步平均耗时 0.6 秒，弱网环境下自动重试 3 次，冲突时保留双方版本并提示用户选择。",
        ],
        [
            "团队知识库支持按项目归档文档，提供 12 个常用模板，管理员可以设置 4 级权限，知识库搜索平均响应时间 0.4 秒。",
            "定价方案：个人版免费，团队版每人每月 29 元，企业版每人每月 59 元，年付享 8.5 折，2027 年 1 月 31 日前签约的企业客户赠送 2 个月使用期。",
            "试点客户包括恒远物流、星海零售、青禾食品，试点期间共收集 146 条反馈，其中 38 条已纳入 2.0 正式版。",
        ],
        [
            "上线计划：12 月 20 日完成灰度发布，12 月 28 日全量上线，1 月 5 日启动线上培训，1 月 15 日发布 2.0.1 修复版本。",
            "支持与联系：产品负责人林晓 linxiao@example.com，宣讲材料见 https://example.com/notes-2.0 ，客服热线 400-555-0199。",
            "风险提示：旧版本客户端将在 2027 年 3 月 31 日停止维护，请客户提前升级。",
        ],
        [
            "常见问题 旧版本文档能否直接导入？可以，系统会自动转换标题层级，但编号列表可能重置。 团队版能否按月付费？可以，按月付费不享受年付折扣。",
            "知识库容量是否有上限？企业版单空间上限 100 GB，团队版 20 GB。 是否支持私有化部署？2027 年第二季度提供，具体报价请联系销售部。",
        ],
    ]
    for page in pages:
        slide = deck.add_slide("blank")
        slide.textbox(36, 36, 888, 468, page, size=12, bullet=None, space_after=4)
    paths.append(deck.save(sample_path("pptx", "plain")))

    # 02 排版混乱：字号/字体/颜色乱、重叠、出界、手打符号、一页多观点
    deck = PptxBuilder("季度经营分析会汇报")
    slide = deck.add_slide("blank")
    slide.textbox(30, 20, 600, 60, [{"text": "季度经营分析会汇报", "size": 18, "bold": True,
                                    "color": "FF0000", "font": "Comic Sans MS", "ea_font": "宋体"}])
    slide.textbox(700, 40, 300, 40, [{"text": "内部资料", "size": 8, "color": "808080"}])
    slide.textbox(40, 100, 700, 200, [{
        "text": "2026 年第四季度营收 3,280,000 元，同比增长 12.4%，环比增长 5.8%，全年累计营收 11,860,000 元，"
                "净利润 1,420,000 元，净利润率 12.0%。",
        "size": 40, "color": "000000", "ea_font": "宋体"}])
    slide.textbox(50, 120, 400, 80, [{"text": "汇报人：林晓", "size": 28, "color": "0000FF",
                                     "font": "Georgia", "ea_font": "宋体"}])

    slide = deck.add_slide("title_content")
    slide.title("一、核心数据", size=16, bold=True, color="00B050", font="微软雅黑")
    slide.body([
        {"text": "• 新增企业客户 38 家，续约率 86.5%", "size": 10, "color": "000000"},
        {"text": "• 毛利率 61.2%，较上季度下降 1.8 个百分点", "size": 10, "color": "FF0000"},
        {"text": "• 客服工单量 1,460 单，平均响应 3.2 小时", "size": 10, "color": "0000FF"},
        {"text": "• 销售人均产出 286,000 元，较目标低 4.6%", "size": 10, "color": "7030A0"},
    ], size=10, space_after=4)

    slide = deck.add_slide("blank")
    slide.textbox(680, 200, 400, 300, [{
        "text": "华东区交付延期 2 个项目，主要原因是实施顾问人手不足，2027 年计划新增 6 名实施顾问，预算 480,000 元。",
        "size": 20, "color": "0070C0"}])
    slide.textbox(60, 380, 260, 120, [{
        "text": "交付成本超支 12,300 元，主要来自外包临时用工与差旅增加，四季度共发生 9 次现场支援。",
        "size": 24, "color": "FF00FF", "ea_font": "宋体"}], autofit="none")
    slide.textbox(40, 40, 500, 50, [{"text": "二、交付情况", "size": 26, "bold": True,
                                     "color": "7030A0", "align": "center", "font": "Arial Black"}])

    slide = deck.add_slide("blank")
    slide.textbox(100, 60, 760, 420, [
        {"text": "存在的问题", "size": 22, "bold": True, "color": "FF0000", "align": "center"},
        {"text": "1. 需求变更 17 次，其中 6 次未走变更流程", "size": 30, "color": "0000FF", "align": "right"},
        {"text": "2. 交付成本超支 12,300 元", "size": 14, "color": "00B050", "align": "center"},
        {"text": "★ 实施顾问人均项目数只有 3 个", "size": 26, "color": "7030A0", "font": "Georgia",
         "ea_font": "宋体"},
        {"text": "下季度重点：把实施顾问人均项目数提升到 4 个", "size": 12, "color": "FF00FF"},
    ])

    slide = deck.add_slide("title_content")
    slide.title("谢谢", size=40, bold=True)
    slide.body([
        {"text": "联系人：林晓 linxiao@example.com 电话 021-5550-1234", "size": 16},
        {"text": "详见 https://example.com/review/2026-q4", "size": 16},
    ], size=16)
    slide.textbox(0, 500, 960, 60, [{"text": "第 3 页", "size": 10, "color": "808080", "align": "center"}])
    paths.append(deck.save(sample_path("pptx", "messy")))

    # 03 页序与页内要点倒置
    deck = PptxBuilder("云杉协作 2.5 项目启动会")
    slide = deck.add_slide("title_content")
    slide.title("下一步与分工", size=36)
    slide.body([
        {"text": "3. 陈默负责在 2027 年 1 月 20 日前完成技术方案评审。", "size": 18, "bullet": "char"},
        {"text": "2. 周远负责 1 月 12 日前输出交互稿。", "size": 18, "bullet": "char"},
        {"text": "1. 林晓负责 1 月 8 日前冻结需求范围。", "size": 18, "bullet": "char"},
    ], size=18)
    slide.textbox(760, 500, 160, 30, [{"text": "5 / 5", "size": 11, "color": "808080", "align": "right"}])

    slide = deck.add_slide("title_content")
    slide.title("风险与依赖", size=36)
    slide.body([
        {"text": "项目存在 3 项高风险，需要提前锁定供应商与人员安排。", "size": 18},
        {"text": "• 依赖：支付网关改造需第三方在 2027 年 2 月 10 日前完成联调（负责人陈默）。", "size": 16, "bullet": "char"},
        {"text": "• 风险：核心开发只有 2 人，若 1 月人员变动将影响 3 月里程碑。", "size": 16, "bullet": "char"},
        {"text": "• 风险：预算 260,000 元中 80,000 元尚未审批。", "size": 16, "bullet": "char"},
    ], size=18)
    slide.textbox(760, 500, 160, 30, [{"text": "4 / 5", "size": 11, "color": "808080", "align": "right"}])

    slide = deck.add_slide("title_content")
    slide.title("目标与范围", size=36)
    slide.body([
        {"text": "• 范围外：不包含国际版与发票模块。", "size": 16, "bullet": "char"},
        {"text": "• 范围内：审批流、移动端同步、权限管理。", "size": 16, "bullet": "char"},
        {"text": "• 目标：2027 年 3 月 31 日上线，首月活跃用户 30 万，付费转化率 15%。", "size": 16, "bullet": "char"},
    ], size=16)
    slide.textbox(760, 500, 160, 30, [{"text": "3 / 5", "size": 11, "color": "808080", "align": "right"}])

    slide = deck.add_slide("title_content")
    slide.title("项目背景", size=36)
    slide.body([
        {"text": "为承接 2027 年企业客户增长目标，产品部于 2026 年 12 月 18 日立项启动云杉协作 2.5 版本，"
                 "项目编号 XS-2027-01，周期 2027 年 1 月 5 日至 3 月 31 日，预算 260,000 元，"
                 "项目负责人林晓 linxiao@example.com。", "size": 16},
    ], size=16)
    slide.textbox(760, 500, 160, 30, [{"text": "2 / 5", "size": 11, "color": "808080", "align": "right"}])

    slide = deck.add_slide("title_content")
    slide.title("云杉协作 2.5 项目启动会", size=40)
    slide.body([{"text": "2027 年 1 月 5 日 产品部", "size": 20}], size=20)
    slide.textbox(760, 500, 160, 30, [{"text": "1 / 5", "size": 11, "color": "808080", "align": "right"}])
    paths.append(deck.save(sample_path("pptx", "reversed")))

    # 04 风格不一致：同类页标题字号/对齐/颜色/加粗各异，正文对齐/符号/字体各异
    deck = PptxBuilder("新员工信息安全培训")
    slide = deck.add_slide("title_content")
    slide.title("新员工信息安全培训", size=32, bold=True, align="l", color="000000")
    slide.body([
        {"text": "培训对象：2027 年 1 月入职的全部新员工", "size": 16, "bullet": "char"},
        {"text": "培训时长：90 分钟", "size": 16, "bullet": "char"},
        {"text": "考核方式：在线测试 80 分及格", "size": 16, "bullet": "char"},
        {"text": "讲师：信息安全部 陈默 chenmo@example.com", "size": 16, "bullet": "char"},
    ], size=16, align="l", font="宋体")

    slide = deck.add_slide("title_content")
    slide.title("一、密码安全", size=20, bold=False, align="ctr", color="0000FF", font="微软雅黑")
    slide.body([
        {"text": "- 密码长度不少于 12 位", "size": 14, "align": "ctr", "font": "微软雅黑"},
        {"text": "- 每 90 天更换一次", "size": 14, "align": "ctr", "font": "微软雅黑"},
        {"text": "- 不得与任何网站共用密码", "size": 14, "align": "ctr", "font": "微软雅黑"},
    ], size=14, align="ctr", font="微软雅黑")

    slide = deck.add_slide("blank")
    slide.textbox(40, 30, 880, 60, [{"text": "二、邮件与链接安全", "size": 28, "bold": True,
                                    "align": "r", "color": "FF0000", "font": "Times New Roman",
                                    "ea_font": "宋体"}])
    slide.textbox(60, 120, 840, 300, [
        {"text": "• 不点击陌生发件人的链接", "size": 12, "align": "l", "font": "Arial", "ea_font": "宋体"},
        {"text": "• 附件先杀毒再打开", "size": 12, "align": "l", "font": "Arial", "ea_font": "宋体"},
        {"text": "• 发现可疑邮件转发至 security@example.com", "size": 12, "align": "l",
         "font": "Arial", "ea_font": "宋体"},
    ], size=12, align="l")

    slide = deck.add_slide("title_content")
    slide.title("三、设备与数据", size=24, bold=True, align="ctr", color="00B050", font="黑体")
    slide.body([
        {"text": "离开工位必须锁屏", "size": 18, "align": "r", "bullet": "dash"},
        {"text": "移动存储设备需登记", "size": 18, "align": "r", "bullet": "dash"},
        {"text": "客户数据不得存入个人网盘", "size": 18, "align": "r", "bullet": "dash"},
    ], size=18, align="r", font="宋体")

    slide = deck.add_slide("blank")
    slide.textbox(100, 60, 760, 100, [{"text": "四、事件上报", "size": 16, "bold": False,
                                      "align": "l", "color": "7030A0"}])
    slide.textbox(100, 180, 760, 260, [
        {"text": "1. 发现安全事件立即致电 021-5550-8899", "size": 14, "align": "r", "font": "黑体"},
        {"text": "2. 30 分钟内提交事件报告至 security@example.com", "size": 14, "align": "r", "font": "黑体"},
        {"text": "3. 保留现场，不要自行删除文件", "size": 14, "align": "r", "font": "黑体"},
    ], size=14, align="r", font="黑体")

    slide = deck.add_slide("title_content")
    slide.title("考核与联系方式", size=36, bold=True, align="l")
    slide.body([
        {"text": "考核链接：https://example.com/security/quiz ，截止时间 2026 年 12 月 31 日 18:00", "size": 16},
        {"text": "联系人：陈默 021-5550-8899", "size": 16},
    ], size=16)
    paths.append(deck.save(sample_path("pptx", "inconsistent")))

    # 05 信息堆砌：每页巨型文本框、无标题层级、一页多主题、窄框溢出
    deck = PptxBuilder("行业趋势研究报告摘要")
    dense_pages = [
        (40, 40, 880, 460, [
            "2026 年中国企业协作软件市场规模达到 1,250 亿元，同比增长 17.8%，预计 2027 年将达到 1,480 亿元，"
            "2025 年至 2027 年的复合增长率为 23.7%；市场增长的主要驱动力来自中大型企业的数字化转型、远程办公常态化"
            "以及人工智能能力在文档处理、会议纪要、知识检索等场景的渗透，其中人工智能相关功能的收入占比从 2025 年的 4.2% "
            "提升到 2026 年的 11.6%，预计 2027 年将超过 18%；从客户结构看，500 人以上企业贡献了 62.4% 的营收，"
            "中小企业贡献 37.6%，但中小企业的增速更快，达到 24.8%；从区域看，华东、华南、华北三个区域合计占比 78.3%，"
            "其中华东地区以 31.2% 位居第一；竞争格局方面，前五名厂商合计市场份额为 46.5%，行业集中度较 2025 年提升 3.1 个百分点，"
            "但细分赛道仍然分散，垂直行业的协作工具增速普遍高于通用型产品。",
            "产品趋势方面，第一是文档、表格、演示与知识库的一体化，用户不再愿意在多个工具之间切换，单一入口的协作平台更容易获得续费；"
            "第二是人工智能助手从“会写”走向“会查、会改、会核对”，企业更关注引用来源与权限控制，而不是单纯的生成速度；"
            "第三是移动端体验重新受到重视，2026 年移动端月活占比达到 41.3%，较 2025 年提升 6.8 个百分点；"
            "第四是安全合规成为采购的硬门槛，等保三级、数据本地化与审计日志是中标的基本条件；第五是行业化解决方案，"
            "制造、零售、金融、教育四个行业的定制需求增长最快。",
        ]),
        (40, 40, 300, 460, [
            "对厂商的建议：一是把人工智能能力嵌入高频工作流，而不是单独做一个聊天入口；二是建立清晰的权限与审计体系，降低企业采购顾虑；"
            "三是通过行业模板和生态伙伴扩大覆盖，尤其是在制造与零售行业；四是关注中小企业的价格敏感度，提供按人按月的轻量套餐；"
            "五是持续优化移动端体验，把审批、待办、通知三个高频场景做到三步以内完成。对采购方的建议：一是先梳理内部流程再选型，"
            "避免为用不到的功能付费；二是把数据迁移成本写入合同；三是分阶段上线，先在两个部门试点三个月，再决定是否全量推广；"
            "四是明确服务级别协议中的响应时间与可用性指标；五是要求厂商提供近一年的安全事件记录。",
        ]),
        (40, 40, 880, 460, [
            "数据来源与说明：本报告数据来自公开财报、行业访谈与第三方监测，样本覆盖 320 家企业客户与 1,860 名个人用户，"
            "调研时间为 2026 年 9 月至 11 月，报告全文共 68 页，图表 42 张，详细数据见 https://example.com/industry-report-2026 ，"
            "如需引用请注明来源；本摘要中的预测数据基于 2026 年 11 月的市场环境，若宏观经济或监管政策发生重大变化，"
            "预测结果可能需要调整；报告联系人：苏晴 suqing@example.com ，电话 021-5550-3321。",
            "风险提示：本报告不构成投资建议，文中涉及的厂商名称仅用于行业分析，不代表推荐；部分数据来自第三方监测机构，"
            "口径可能与厂商财报存在差异，引用时请以原始报告为准；报告版权归云杉研究院所有，未经授权不得用于商业用途。",
        ]),
    ]
    for x, y, w, h, paras in dense_pages:
        slide = deck.add_slide("blank")
        slide.textbox(x, y, w, h, paras, size=11, font=None, space_after=2, line_spacing=1.0)
    paths.append(deck.save(sample_path("pptx", "dense")))

    return paths


# ===========================================================================
# XLSX
# ===========================================================================


def build_xlsx() -> list[Path]:
    paths = []

    # 01 完全无排版：零样式、零列宽、零冻结、零合并；日期与百分比均按原始值存
    wb = XlsxBuilder("2026 年第一季度销售明细")
    sheet = wb.add_sheet("Sheet1")
    headers = ["日期", "区域", "产品", "销售额", "订单数", "完成率"]
    for idx, h in enumerate(headers, 1):
        sheet.text(f"{chr(64 + idx)}1", h)
    rows = [
        ("2026-01-05", "华东", "团队版", 128000, 42, 0.86),
        ("2026-01-05", "华南", "企业版", 256000, 18, 0.92),
        ("2026-01-07", "华北", "团队版", 96500, 31, 0.78),
        ("2026-01-07", "华东", "企业版", 312000, 22, 0.95),
        ("2026-01-09", "华南", "团队版", 104000, 35, 0.81),
        ("2026-01-09", "华北", "企业版", 188000, 15, 0.88),
        ("2026-01-12", "华东", "团队版", 142000, 46, 0.90),
        ("2026-01-12", "华南", "企业版", 224000, 16, 0.85),
        ("2026-01-14", "华北", "团队版", 87500, 28, 0.74),
        ("2026-01-16", "华东", "企业版", 356000, 25, 0.97),
    ]
    for r, (d, region, product, amount, orders, rate) in enumerate(rows, 2):
        sheet.text(f"A{r}", d)
        sheet.text(f"B{r}", region)
        sheet.text(f"C{r}", product)
        sheet.number(f"D{r}", amount)
        sheet.number(f"E{r}", orders)
        sheet.number(f"F{r}", rate)
    sheet.text("A12", "合计")
    sheet.formula("D12", "SUM(D2:D11)")
    sheet.formula("E12", "SUM(E2:E11)")
    paths.append(wb.save(sample_path("xlsx", "plain")))

    # 02 排版混乱：标题合并 + 空行 + 重复表头 + 字体/字号/颜色/列宽乱 + 文本金额
    wb = XlsxBuilder("部门费用报销台账")
    sheet = wb.add_sheet("报销")
    title_style = wb.style(
        font={"name": "宋体", "size": 20, "bold": True, "color": "FFFF00"},
        fill="FF0000", align={"h": "center", "v": "center"},
    )
    note_style = wb.style(font={"name": "宋体", "size": 14, "color": "7030A0"})
    hdr_style = wb.style(
        font={"name": "Comic Sans MS", "size": 16, "bold": True, "color": "FF0000"},
        fill="FFFF00", border="thin", align={"h": "center", "v": "center"},
    )
    plain_border = wb.style(border="thin")
    small_style = wb.style(font={"name": "Arial", "size": 8, "color": "0000FF"}, border="thin")
    big_style = wb.style(font={"name": "宋体", "size": 14, "color": "00B050"}, border="thin")
    purple_fill = wb.style(font={"name": "微软雅黑", "size": 11, "color": "7030A0"}, fill="E4DFEC", border="thin")
    money_fmt = wb.style(numfmt='"¥"#,##0.00', border="thin")
    text_style = wb.style(font={"name": "Comic Sans MS", "size": 12, "color": "FF0000"}, border="thin")
    repeat_hdr = wb.style(font={"name": "宋体", "size": 8, "bold": True}, fill="D9D9D9")

    sheet.text("A1", "云杉科技 2026 年 12 月费用报销台账", title_style)
    sheet.merge("A1:G1")
    sheet.row_height(1, 34)
    sheet.text("A2", "制表：财务部 苏晴 2026-12-28", note_style)
    # 第 3 行留空
    headers = ["报销日期", "报销人", "部门", "费用类型", "金额(元)", "发票号", "备注"]
    for c, h in enumerate(headers, 1):
        sheet.text(f"{chr(64 + c)}4", h, hdr_style)
    sheet.row_height(4, 26)
    data = [
        # 行号, 日期, 人, 部门, 类型, 金额/文本, 发票号, 备注, 样式策略
        (5, "2026-12-02", "林晓", "市场部", "差旅", 1280.5, "FP-20261202-01", "上海出差高铁与住宿", "money"),
        (6, "2026/12/3", "周远", "销售部", "招待", "¥2,340.00", "FP-20261203-07", "客户餐费，3 人", "text"),
        (7, "12月5日", "苏晴", "市场部", "物料", 860, "FP-20261205-02", "活动易拉宝 4 个与宣传册 200 份，供应商为恒信印刷", "small"),
        # 第 8 行整行空
        (9, "2026-12-08", "陈默", "研发部", "软件", 45.5, "FP-20261208-11", "云存储扩容", "big"),
        (10, "2026-12-10", "赵宁", "测试部", "差旅", 3120, "FP-20261210-03", "杭州出差 2 天", "purple"),
        # 第 11 行重复表头
        (12, "2026-12-15", "林晓", "市场部", "办公", 680, "FP-20261215-05", "文具与打印纸", "money"),
        (13, "2026-12-18", "周远", "销售部", "招待", "1,050", "FP-20261218-09", "客户拜访餐费", "text"),
        (14, "2026-12-22", "苏晴", "市场部", "差旅", 2200, "FP-20261222-04", "南京出差", "small"),
    ]
    for r, d, who, dept, kind, amount, inv, note, style_kind in data:
        if style_kind == "money":
            sheet.text(f"A{r}", d, plain_border)
            sheet.text(f"B{r}", who, plain_border)
            sheet.text(f"C{r}", dept, plain_border)
            sheet.text(f"D{r}", kind, plain_border)
            sheet.number(f"E{r}", amount, money_fmt)
            sheet.text(f"F{r}", inv, plain_border)
            sheet.text(f"G{r}", note, plain_border)
        elif style_kind == "text":
            sheet.text(f"A{r}", d, text_style)
            sheet.text(f"B{r}", who, text_style)
            sheet.text(f"C{r}", dept, text_style)
            sheet.text(f"D{r}", kind, text_style)
            sheet.text(f"E{r}", amount, text_style)
            sheet.text(f"F{r}", inv, text_style)
            sheet.text(f"G{r}", note, text_style)
        elif style_kind == "small":
            sheet.text(f"A{r}", d, small_style)
            sheet.text(f"B{r}", who, small_style)
            sheet.text(f"C{r}", dept, small_style)
            sheet.text(f"D{r}", kind, small_style)
            sheet.number(f"E{r}", amount, wb.style(numfmt="General", border="thin"))
            sheet.text(f"F{r}", inv, small_style)
            sheet.text(f"G{r}", note, small_style)
        elif style_kind == "big":
            sheet.text(f"A{r}", d, big_style)
            sheet.text(f"B{r}", who, big_style)
            sheet.text(f"C{r}", dept, big_style)
            sheet.text(f"D{r}", kind, big_style)
            sheet.number(f"E{r}", amount, wb.style(numfmt="0.00", border="thin"))
            sheet.text(f"F{r}", inv, big_style)
            sheet.text(f"G{r}", note, big_style)
        else:  # purple
            sheet.text(f"A{r}", d, purple_fill)
            sheet.text(f"B{r}", who, purple_fill)
            sheet.text(f"C{r}", dept, purple_fill)
            sheet.text(f"D{r}", kind, purple_fill)
            sheet.number(f"E{r}", amount, purple_fill)
            sheet.text(f"F{r}", inv, purple_fill)
            sheet.text(f"G{r}", note, purple_fill)
    for c, h in enumerate(headers, 1):
        sheet.text(f"{chr(64 + c)}11", h, repeat_hdr)
    sheet.text("A15", "合计", hdr_style)
    sheet.merge("A15:D15")
    sheet.formula("E15", "SUM(E5:E14)", wb.style(numfmt="#,##0.00", font={"name": "宋体", "size": 14, "bold": True}))
    sheet.text("A17", "审批：________    财务复核：________", note_style)
    sheet.width("A", 3)
    sheet.width("B", 6)
    sheet.width("C", 10)
    sheet.width("D", 10)
    sheet.width("E", 14)
    sheet.width("F", 18)
    sheet.width("G", 40)

    note_sheet = wb.add_sheet("说明")
    note_sheet.text("A1", "报销说明")
    note_sheet.text("A2", "1. 单笔超过 2,000 元需附审批邮件截图。")
    note_sheet.text("A3", "2. 发票抬头须为云杉科技有限公司，税号 91310000MA1FL0000X。")
    note_sheet.text("A4", "3. 每月 28 日前提交，逾期顺延至下月；联系人 suqing@example.com。")
    paths.append(wb.save(sample_path("xlsx", "messy")))

    # 03 前后颠倒：sheet 倒序、合计在顶、月份倒序、列倒序、季度倒序
    wb = XlsxBuilder("2026 年度预算执行表")
    detail = wb.add_sheet("明细")
    detail.formula("A1", "SUM(A3:A14)")
    detail.formula("B1", "SUM(B3:B14)")
    detail.formula("C1", "SUM(C3:C14)")
    detail.text("D1", "全年合计")
    for c, h in enumerate(["实际支出(元)", "预算(元)", "差异(元)", "月份"], 1):
        detail.text(f"{chr(64 + c)}2", h)
    months = [
        ("2026-12", 218600, 210000),
        ("2026-11", 196400, 200000),
        ("2026-10", 205300, 200000),
        ("2026-09", 188000, 190000),
        ("2026-08", 192500, 200000),
        ("2026-07", 201000, 200000),
        ("2026-06", 186400, 190000),
        ("2026-05", 179800, 190000),
        ("2026-04", 194200, 200000),
        ("2026-03", 212000, 210000),
        ("2026-02", 168900, 190000),
        ("2026-01", 175500, 220000),
    ]
    for i, (month, actual, budget) in enumerate(months):
        r = 3 + i
        detail.number(f"A{r}", actual)
        detail.number(f"B{r}", budget)
        detail.formula(f"C{r}", f"B{r}-A{r}")
        detail.text(f"D{r}", month)

    summary = wb.add_sheet("汇总")
    pct_style = wb.style(numfmt="0.0%")
    summary.text("A1", "制表说明：本表数据来源于财务系统，制表人 苏晴 2026-12-31")
    for c, h in enumerate(["季度", "实际支出(元)", "预算(元)", "执行率"], 1):
        summary.text(f"{chr(64 + c)}3", h)
    quarters = [
        ("Q4", 620300, 610000),
        ("Q3", 581500, 590000),
        ("Q2", 560400, 580000),
        ("Q1", 556400, 620000),
    ]
    for i, (q, actual, budget) in enumerate(quarters):
        r = 4 + i
        summary.text(f"A{r}", q)
        summary.number(f"B{r}", actual)
        summary.number(f"C{r}", budget)
        summary.formula(f"D{r}", f"IFERROR(B{r}/C{r},0)", pct_style)
    summary.text("A9", "年度合计")
    summary.formula("B9", "SUM(B4:B7)")
    summary.formula("C9", "SUM(C4:C7)")
    summary.formula("D9", "IFERROR(B9/C9,0)", pct_style)
    paths.append(wb.save(sample_path("xlsx", "reversed")))

    # 04 风格不一致：表头命名、对齐、日期/百分比/字体/数字格式混用
    wb = XlsxBuilder("项目人力投入统计")
    sheet = wb.add_sheet("人力投入")
    hdr_a = wb.style(font={"name": "Arial", "size": 11, "bold": True}, fill="D9E2F3", border="thin",
                     align={"h": "center", "v": "center"})
    hdr_b = wb.style(font={"name": "宋体", "size": 12}, border="thin", align={"h": "left"})
    headers = ["姓名", "项目名称", "投入工时(小时)", "hour_rate", "成本(元)", "成本占比", "开始日期", "备注"]
    for c, h in enumerate(headers, 1):
        sheet.text(f"{chr(64 + c)}1", h, hdr_a if c <= 4 else hdr_b)
    rows = [
        ("林晓", "云杉协作 2.5", 168, 180, 30240, 0.25, "2026/1/5", "产品负责人", "arial", "center", "0.00", "left"),
        ("陈默", "云杉协作 2.5", 176, 220, 38720, 0.25, "2026-01-05", "研发", "arial", "left", "0%", "left"),
        ("周远", "云杉协作 2.5", 120, 160, "19,200 元", "32%", "1月5日", "设计", "song", "center", None, "right"),
        ("赵宁", "云杉协作 2.5", 160, 150, 24000, 0.2, "Jan-05", "测试", "arial", "left", "0.0%", "center"),
        ("苏晴", "星海零售项目", 80, 140, 11200, 0.092, "2026-01-12", "市场", "song", "center", "0.0%", "left"),
        ("周远", "星海零售项目", 96, 160, 15360, 0.127, "2026/1/12", "设计", "song", "left", "0.000", "left"),
        ("陈默", "星海零售项目", 88, 220, 19360, "12.7 %", "2026-01-12", "研发", "arial", "center", None, "right"),
        ("林晓", "星海零售项目", 64, 180, 11520, 0.095, "2026年1月12日", "产品", "song", "left", "0.00%", "left"),
    ]
    for r, (name, project, hours, rate, cost, ratio, start, note, font_kind, name_align, ratio_fmt, cost_align) in enumerate(rows, 2):
        font = {"name": "Arial", "size": 10} if font_kind == "arial" else {"name": "宋体", "size": 12}
        base = wb.style(font=font, border="thin", align={"h": name_align, "v": "center"})
        sheet.text(f"A{r}", name, base)
        sheet.text(f"B{r}", project, wb.style(font=font, border="thin"))
        sheet.number(f"C{r}", hours, wb.style(font=font, border="thin",
                                               align={"h": "right" if r % 2 == 0 else "left"}))
        sheet.number(f"D{r}", rate, wb.style(font=font, border="thin", numfmt="#,##0"))
        if isinstance(cost, str):
            sheet.text(f"E{r}", cost, wb.style(font=font, border="thin", align={"h": cost_align}))
        else:
            cost_fmt = "#,##0" if r in (2, 5) else "General"
            sheet.number(f"E{r}", cost, wb.style(font=font, border="thin", numfmt=cost_fmt,
                                                 align={"h": cost_align}))
        if isinstance(ratio, str):
            sheet.text(f"F{r}", ratio, wb.style(font=font, border="thin"))
        else:
            sheet.number(f"F{r}", ratio, wb.style(font=font, border="thin", numfmt=ratio_fmt))
        sheet.text(f"G{r}", start, wb.style(font=font, border="thin"))
        sheet.text(f"H{r}", note, wb.style(font=font, border="thin"))
    sheet.text("A10", "合计", wb.style(font={"name": "宋体", "size": 12, "bold": True}, border="thin"))
    sheet.formula("C10", "SUM(C2:C9)", wb.style(font={"name": "宋体", "size": 12, "bold": True}, border="thin"))
    sheet.formula("E10", "SUM(E2:E9)", wb.style(font={"name": "宋体", "size": 12, "bold": True}, border="thin"))
    sheet.width("A", 10)
    sheet.width("B", 16)
    sheet.width("G", 14)
    paths.append(wb.save(sample_path("xlsx", "inconsistent")))

    # 05 信息堆砌、结构混乱：说明文字 + 多个独立表格 + 混合列 + 杂物行 + 合计写死/公式
    wb = XlsxBuilder("供应商报价对比与说明")
    sheet = wb.add_sheet("报价对比")
    sheet.text(
        "A1",
        "说明：本次比价共邀请三家供应商参与，报价均为含税价，报价有效期至 2026 年 12 月 31 日，运费按实际发生额另行结算，"
        "预计全年运费约 36,000 元，付款条件与交付周期见下方第二个表格，请采购评审会各成员在 2026 年 12 月 18 日前完成评审并反馈意见，"
        "联系人周远 zhouyuan@example.com。",
    )
    sheet.text(
        "A2",
        "备注：以上报价包含标准包装材料与常规印刷，不含定制礼盒与特殊工艺，如需定制需另行报价；历史合作情况见 "
        "https://example.com/suppliers/2026 。",
    )
    # 第 3 行空
    for c, h in enumerate(["供应商", "年度报价(元)", "单价(元/只)", "交付周期(天)"], 1):
        sheet.text(f"{chr(64 + c)}4", h)
    # E4 缺表头，但 E5:E7 有联系人数据
    sheet.text("A5", "恒信包装"); sheet.number("B5", 1250000); sheet.number("C5", 1.85)
    sheet.number("D5", 45); sheet.text("E5", "周远 021-5550-6677")
    sheet.text("A6", "华彩纸业"); sheet.number("B6", 1340000); sheet.number("C6", 1.98)
    sheet.number("D6", 50); sheet.text("E6", "李敏 021-5550-2211")
    sheet.text("A7", "瑞丰包装"); sheet.number("B7", 1285000); sheet.number("C7", 1.9)
    sheet.number("D7", 60); sheet.text("E7", "王强 021-5550-3344")
    # 第 8 行空
    sheet.text("A9", "付款条件与交付")
    for c, h in enumerate(["供应商", "付款条件", "交付周期(天)", "破损率承诺", "质保期(月)"], 1):
        sheet.text(f"{chr(64 + c)}10", h)
    terms = [
        ("恒信包装", "月结 60 天", 45, "0.3%", 12),
        ("华彩纸业", "月结 30 天", 50, "0.5%", 12),
        ("瑞丰包装", "预付 30%", 60, "0.8%", 6),
    ]
    for i, (name, pay, days, damage, warranty) in enumerate(terms):
        r = 11 + i
        sheet.text(f"A{r}", name)
        sheet.text(f"B{r}", pay)
        sheet.number(f"C{r}", days)
        sheet.text(f"D{r}", damage)
        sheet.number(f"E{r}", warranty)
    # 第 14 行空
    sheet.text("A15", "制表：周远 2026-12-10")
    # 第 16 行空
    sheet.text("A17", "报价合计（三家）")
    sheet.formula("B17", "SUM(B5:B7)")
    sheet.text("A18", "注：以上含税，单位：元。")
    paths.append(wb.save(sample_path("xlsx", "dense")))

    return paths


# ===========================================================================
# PDF
# ===========================================================================


def _pdf_flow(pdf: PdfBuilder, text: str, *, x=72, top=770, size=12, line_height=16,
              max_width=451, font="song", color=(0, 0, 0)):
    """把长文本按行宽折行连续排下去，自动跨页，返回下一页基线 y。"""
    lines = wrap_text(text, size, font, max_width)
    y = top
    for line in lines:
        if y < 60:
            pdf.add_page()
            y = top
        pdf.text(x, y, line, size=size, font=font, color=color)
        y -= line_height
    return y


def build_pdf() -> list[Path]:
    paths = []

    # 01 完全无排版：全文同一 12pt 宋体、同一左边距、同一行距、无空行、无标题层级、无页码
    pdf = PdfBuilder("云杉社区 2026 年 12 月运营月度简报")
    part1 = (
        "云杉社区 2026 年 12 月运营月度简报 本月社区新增注册用户 8,600 人，较上月增长 14.2%，月活跃用户 32,400 人，"
        "活跃率 46.8%；本月共举办线上线下活动 14 场，累计参与 2,360 人次，其中技术分享 6 场、用户共创 4 场、线下沙龙 4 场，"
        "活动预算 30,000 元，实际支出 28,450 元；内容方面，本月发布文章 46 篇，平均阅读量 1,280 次，收藏率 6.4%，"
        "其中阅读量最高的一篇是《云杉协作 2.0 上手体验》，阅读量 5,860 次；社区积分商城本月兑换 1,240 次，"
        "兑换商品以周边与会员时长为主，积分发放 86,000 分，消耗 74,500 分；用户反馈方面，本月收到有效建议 86 条，"
        "已采纳 12 条，主要集中在对搜索体验、移动端发帖与通知提醒的改进建议；下月计划包括 12 月 28 日的年度用户调研、"
        "1 月 5 日的创作者激励计划上线以及 1 月 12 日的社区规则修订公示，相关排期见 https://example.com/community/plan-2027-01 ；"
        "本月新增认证创作者 18 位，累计认证创作者 246 位，创作者贡献内容占比 38.5%；如对简报内容有疑问，"
        "请联系社区运营苏晴 suqing@example.com 或致电 021-5550-3321。"
    )
    part2 = (
        "本月重点活动回顾：12 月 6 日的技术分享《文档排版自动化实践》共有 186 人报名、142 人到场，满意度评分 4.7 分（满分 5 分）；"
        "12 月 13 日的用户共创工作坊收集到 46 条产品建议，其中 9 条已进入产品需求池；12 月 20 日的线下沙龙到场 58 人，"
        "现场新增注册 32 人；12 月 27 日的年度答谢直播观看 1,860 人次，最高同时在线 420 人。以上活动的物料与回放已上传至 "
        "https://example.com/community/events-2026-12 ，联系人陈默 chenmo@example.com 。"
    )
    y = _pdf_flow(pdf, part1, x=72, top=770, size=12, line_height=16, max_width=451)
    _pdf_flow(pdf, part2, x=72, top=y, size=12, line_height=16, max_width=451)
    paths.append(pdf.save(sample_path("pdf", "plain")))

    # 02 排版混乱：字号乱、颜色乱、重叠、出界、行距乱、页边距不统一、字体混用、页码错误
    pdf = PdfBuilder("门店季度经营分析")
    # 页 1
    pdf.text(72, 780, "门店季度经营分析", size=9, font="song", color=(255, 0, 0), align="center", width=451)
    pdf.text(72, 720, "2026 年第四季度门店营收 860,000 元，环比下降 4.2%", size=20, font="song",
             color=(0, 0, 255), align="right", width=451)
    # 两行重叠（y 只差 6pt，字号 16/20）
    pdf.text(72, 690, "客单价 128 元，较上季度下降 6.5 元", size=16, font="song", color=(0, 176, 80))
    pdf.text(90, 684, "门店客流量 6,720 人次，转化率 22.4%", size=20, font="song", color=(112, 48, 160))
    pdf.text(20, 650, "数据来源：门店 POS 系统，统计口径为含税营收", size=8, font="song", color=(128, 128, 128))
    # 行距乱：紧挨两行 12pt 只隔 10pt
    pdf.text(72, 620, "• 华东区 12 家门店营收 420,000 元", size=18, font="song", color=(0, 0, 0))
    pdf.text(72, 596, "• 华南区 8 家门店营收 268,000 元", size=18, font="song", color=(0, 0, 0))
    pdf.text(72, 572, "• 华北区 6 家门店营收 172,000 元", size=18, font="song", color=(0, 0, 0))
    pdf.text(72, 562, "备注：以上营收为含税口径，不含加盟店与线上订单。", size=12, font="song")
    pdf.text(72, 550, "备注：以上营收为含税口径，不含加盟店与线上订单。", size=12, font="song")
    pdf.text(40, 500, "Store Operations Review 2026 Q4", size=16, font="helv-bold", color=(255, 0, 0),
             align="center", width=515)
    pdf.text(72, 460, "门店人力成本 214,000 元，占营收 24.9%", size=14, font="song", color=(0, 112, 192))
    pdf.text(72, 430, "• 下季度重点：控制人力成本，提升单店坪效", size=14, font="song", align="center", width=451)
    pdf.text(300, 400, "联系人：", size=12, font="song")
    pdf.text(300 + text_width("联系人：", 12, "song"), 400, "linxiao@example.com", size=12, font="times")
    pdf.text(300, 384, "电话 021-5550-1234", size=12, font="song")
    # 页 2
    pdf.add_page()
    pdf.text(120, 780, "门店季度经营分析（续）", size=16, font="song", color=(0, 0, 0), align="center", width=400)
    pdf.text(120, 730, "下季度重点：控制人力成本，提升单店坪效", size=20, font="song", color=(255, 0, 0))
    # 故意超出右边界：x=480，20pt 长句
    pdf.text(480, 680, "同时推进门店数字化改造与会员体系升级", size=20, font="song", color=(0, 0, 255))
    pdf.rect(60, 560, 300, 70, fill=(255, 255, 0), stroke=(0, 0, 0))
    pdf.text(80, 610, "目标：单店月均营收提升到 42 万元", size=16, font="song", color=(255, 0, 0))
    pdf.text(80, 580, "计划新增会员 3,000 人，复购率提升到 38%", size=12, font="song")
    pdf.text(72, 500, "• 华东区：优化排班，减少高峰时段排队", size=14, font="song")
    pdf.text(72, 470, "• 华南区：上线自助收银，预计节省 2 名人力", size=14, font="song")
    pdf.text(72, 440, "• 华北区：调整商品结构，增加高毛利品类", size=14, font="song")
    pdf.text(72, 380, "数据支持：陈默 chenmo@example.com 详见 https://example.com/store/review-2026-q4",
             size=12, font="song")
    pdf.text(72, 60, "第 3 页", size=12, font="song", color=(128, 128, 128), align="center", width=451)
    paths.append(pdf.save(sample_path("pdf", "messy")))

    # 03 前后颠倒：页序倒置（后续维护 → 测试结果 → 背景与目标），列表倒序，结论在最后
    pdf = PdfBuilder("云杉协作私有化项目验收报告")
    # 页 1（实际是最后一节：后续维护安排）
    pdf.text(72, 780, "后续维护安排", size=16, font="song", color=(0, 0, 0))
    pdf.text(72, 745, "3. 2027 年 3 月 31 日前完成第二次巡检。", size=12, font="song")
    pdf.text(72, 723, "2. 2027 年 2 月 15 日前完成第一次巡检。", size=12, font="song")
    pdf.text(72, 701, "1. 2027 年 1 月 15 日前完成运维交接。", size=12, font="song")
    pdf.wrapped(72, 660, "维护费用每年 68,000 元，故障响应时间 4 小时，联系人陈默 chenmo@example.com 电话 021-5550-8899。",
                size=12, font="song", max_width=451, line_height=20)
    # 页 2（实际是中间节：测试结果）
    pdf.add_page()
    pdf.text(72, 780, "测试结果", size=16, font="song")
    pdf.text(72, 745, "3. 并发测试：500 并发下平均响应 0.8 秒。", size=12, font="song")
    pdf.text(72, 723, "2. 安全测试：未发现高危漏洞，中危 2 项已修复。", size=12, font="song")
    pdf.text(72, 701, "1. 功能测试：286 条用例全部通过。", size=12, font="song")
    pdf.wrapped(72, 660, "系统可用性达到 99.95%，超过合同约定的 99.9%，原因是机房完成了双路供电改造并且数据库主从切换演练了 4 次。",
                size=12, font="song", max_width=451, line_height=20)
    # 手画表格（行倒序）
    table_rows = [
        ("指标", "合同要求", "实测结果"),
        ("缺陷修复率", "100%", "100%"),
        ("响应时间", "≤1.5 秒", "0.8 秒"),
        ("可用性", "99.9%", "99.95%"),
    ]
    y0 = 600
    col_x = [72, 250, 390]
    for i, row in enumerate(table_rows):
        y = y0 - i * 28
        if i == 0:
            pdf.line(72, y + 16, 523, y + 16, width=0.8)
        pdf.line(72, y - 8, 523, y - 8, width=0.5)
        for x, cell in zip(col_x, row):
            pdf.text(x, y, cell, size=12, font="song")
    # 页 3（实际是第一节：项目背景与目标；结论在最后一行）
    pdf.add_page()
    pdf.text(72, 780, "项目背景与目标", size=16, font="song")
    y = pdf.wrapped(72, 745, "本项目于 2026 年 8 月 1 日启动，周期 20 周，目标是完成云杉协作私有化部署与数据迁移，"
                             "合同金额 680,000 元，验收日期 2026 年 12 月 18 日，验收材料见 https://example.com/project/acceptance-2026 。",
                    size=12, font="song", max_width=451, line_height=20)
    y = pdf.wrapped(72, y - 10, "项目范围包括基础环境搭建、数据迁移、权限体系改造与运维培训四个部分，其中数据迁移覆盖 2024 年之后的 46 万条记录。",
                    size=12, font="song", max_width=451, line_height=20)
    pdf.wrapped(72, y - 10, "结论：项目通过验收，各项指标均达到合同要求，合同金额 680,000 元已于 2026 年 12 月 20 日完成结算。",
                size=12, font="song", max_width=451, line_height=20)
    paths.append(pdf.save(sample_path("pdf", "reversed")))

    # 04 风格不一致：编号、字号、字体、对齐、缩进、页边距每页不同
    pdf = PdfBuilder("员工手册：考勤与请假")
    # 页 1（左边距 72）
    pdf.text(72, 780, "员工手册：考勤与请假", size=18, font="song", color=(0, 0, 0), align="center", width=451)
    pdf.text(72, 745, "一、工作时间", size=12, font="song", bold=True)
    pdf.text(96, 720, "标准工作时间为周一至周五 09:00–18:00，午休 12:00–13:00。", size=11, font="song")
    pdf.text(72, 690, "1. 打卡规则", size=16, font="song", color=(0, 0, 255), align="center", width=451)
    pdf.text(72, 665, "员工须在上班前与下班后各打卡一次，漏打卡每月不超过 2 次。", size=10, font="song", align="right", width=451)
    pdf.text(72, 635, "1）请假类型", size=10, font="song", color=(0, 176, 80))
    pdf.text(84, 610, "年假 10 天、病假需提供医院证明、事假按天扣薪。", size=12, font="song")
    pdf.text(72, 580, "A. 审批流程", size=14, font="song", bold=True, align="right", width=451, color=(112, 48, 160))
    pdf.text(72, 555, "3 天以内主管审批，3 天以上部门负责人审批，7 天以上报人力资源部备案。", size=11, font="song")
    pdf.text(72, 520, "Employee Handbook 2027", size=14, font="helv", color=(0, 0, 0))
    # 页 2（左边距 54）
    pdf.add_page()
    pdf.text(54, 780, "二、加班与调休", size=16, font="song", color=(255, 0, 0), bold=True)
    pdf.text(54, 750, "加班需提前申请，调休需在 3 个月内使用，逾期作废。", size=9, font="song")
    pdf.text(54, 720, "2) 出差考勤", size=11, font="song", align="center", width=487)
    pdf.text(84, 695, "出差期间按正常出勤计算，需在返回后 3 个工作日内提交报销单。", size=13, font="song")
    pdf.text(54, 660, "Attendance Policy", size=12, font="times", color=(0, 0, 0), align="center", width=487)
    # 手画表格（列宽不一、字号不一）
    rows = [
        ("考勤异常处理", "处理方式"),
        ("迟到 15 分钟内", "每月 3 次内不扣薪"),
        ("迟到超过 15 分钟", "每次扣 50 元"),
        ("旷工", "按日工资 2 倍扣减"),
    ]
    y0 = 600
    for i, (left, right) in enumerate(rows):
        y = y0 - i * 30
        pdf.line(54, y + 16, 541, y + 16, width=0.6)
        pdf.line(54, y - 8, 541, y - 8, width=0.6)
        pdf.text(60, y, left, size=10 if i else 14, font="song", bold=(i == 0))
        pdf.text(300, y, right, size=12 if i != 2 else 9, font="song")
    pdf.text(54, 440, "加班餐补标准为每人每次 30 元，需附发票，随当月报销一并提交。", size=11, font="song")
    # 页 3（左边距 90）
    pdf.add_page()
    pdf.text(90, 780, "三、附则", size=12, font="song", color=(0, 176, 80), bold=True, align="center", width=415)
    pdf.text(90, 750, "本手册自 2027 年 1 月 1 日起施行，由人力资源部负责解释。", size=11, font="song", align="right", width=415)
    pdf.wrapped(90, 720, "咨询电话 021-5550-8899，邮箱 hr@example.com，手册电子版见 https://example.com/hr/handbook-2027 。",
                size=11, font="song", max_width=415, line_height=20)
    paths.append(pdf.save(sample_path("pdf", "inconsistent")))

    # 05 信息堆砌：9pt 小字、行距 11pt、无标题层级、无空行、伪表格用空格对齐
    pdf = PdfBuilder("2026 中国企业协作软件行业白皮书摘要")
    body = [
        "2026 年中国企业协作软件市场规模达到 1,250 亿元，同比增长 17.8%，预计 2027 年市场规模将达到 1,480 亿元，2024 年至 2026 年的复合增长率为 21.4%，行业整体仍处于中速增长阶段，但结构分化明显，通用型协作工具的增速放缓至 12.6%，而垂直行业解决方案的增速达到 26.8%。从客户结构看，500 人以上大型企业贡献了 62.4% 的营收，中小企业贡献 37.6%，但中小企业的增速更快，达到 24.8%，是未来两年厂商争夺的重点；从区域看，华东、华南、华北三个区域合计占比 78.3%，其中华东地区以 31.2% 位居第一，中西部地区增速较快但基数较小。竞争格局方面，前五名厂商合计市场份额为 46.5%，行业集中度较 2025 年提升 3.1 个百分点，但细分赛道仍然分散，垂直行业的协作工具增速普遍高于通用型产品。",
        "产品趋势方面，第一是文档、表格、演示与知识库的一体化，用户不再愿意在多个工具之间切换，单一入口的协作平台更容易获得续费；第二是人工智能助手从“会写”走向“会查、会改、会核对”，企业更关注引用来源与权限控制，而不是单纯的生成速度；第三是移动端体验重新受到重视，2026 年移动端月活占比达到 41.3%，较 2025 年提升 6.8 个百分点；第四是安全合规成为采购的硬门槛，等保三级、数据本地化与审计日志是中标的基本条件；第五是行业化解决方案，制造、零售、金融、教育四个行业的定制需求增长最快。",
        "指标              2024年        2025年        2026年",
        "市场规模(亿元)    860           1,060         1,250",
        "同比增速(%)       18.2          23.3          17.8",
        "人工智能收入占比  4.2%          7.8%          11.6%",
        "大型企业营收占比  66.1%         64.0%         62.4%",
        "对厂商的建议：一是把人工智能能力嵌入高频工作流，而不是单独做一个聊天入口；二是建立清晰的权限与审计体系，降低企业采购顾虑；三是通过行业模板和生态伙伴扩大覆盖，尤其是在制造与零售行业；四是关注中小企业的价格敏感度，提供按人按月的轻量套餐；五是持续优化移动端体验，把审批、待办、通知三个高频场景做到三步以内完成。对采购方的建议：一是先梳理内部流程再选型，避免为用不到的功能付费；二是把数据迁移成本写入合同；三是分阶段上线，先在两个部门试点三个月，再决定是否全量推广；四是明确服务级别协议中的响应时间与可用性指标；五是要求厂商提供近一年的安全事件记录。",
        "数据来源与说明：本报告数据来自公开财报、行业访谈与第三方监测，样本覆盖 320 家企业客户与 1,860 名个人用户，调研时间为 2026 年 9 月至 11 月，报告全文共 68 页，图表 42 张，详细数据见 https://example.com/industry-report-2026 ，如需引用请注明来源；本摘要中的预测数据基于 2026 年 11 月的市场环境，若宏观经济或监管政策发生重大变化，预测结果可能需要调整；报告联系人：苏晴 suqing@example.com ，电话 021-5550-3321。风险提示：本报告不构成投资建议，文中涉及的厂商名称仅用于行业分析，不代表推荐；部分数据来自第三方监测机构，口径可能与厂商财报存在差异，引用时请以原始报告为准；报告版权归云杉研究院所有，未经授权不得用于商业用途。",
    ]
    y = 780
    for block in body:
        lines = wrap_text(block, 9, "song", 495)
        for line in lines:
            if y < 50:
                pdf.add_page()
                y = 780
            pdf.text(50, y, line, size=9, font="song", color=(0, 0, 0))
            y -= 11
    paths.append(pdf.save(sample_path("pdf", "dense")))

    return paths


# ===========================================================================
# 入口
# ===========================================================================


def expected_files() -> list[Path]:
    return [sample_path(fmt, defect) for fmt in FORMATS for defect in DEFECTS]


def build_all() -> list[Path]:
    SAMPLES.mkdir(parents=True, exist_ok=True)
    built: list[Path] = []
    built += build_md()
    built += build_docx()
    built += build_pptx()
    built += build_xlsx()
    built += build_pdf()
    return built


def check_all() -> tuple[bool, list[str]]:
    problems: list[str] = []
    for path in expected_files():
        if not path.is_file():
            problems.append(f"缺少文件：{path.relative_to(ROOT)}")
        elif path.stat().st_size == 0:
            problems.append(f"空文件：{path.relative_to(ROOT)}")
    return not problems, problems


def main(argv: list[str]) -> int:
    if "--check" in argv:
        ok, problems = check_all()
        if ok:
            print(f"OK: {len(expected_files())} 份样本齐全（{SAMPLES}）")
            return 0
        for p in problems:
            print("ERROR:", p)
        return 1
    built = build_all()
    print(f"生成 {len(built)} 份样本 -> {SAMPLES}")
    for path in built:
        print(f"  {path.relative_to(ROOT)}  ({path.stat().st_size} bytes)")
    ok, problems = check_all()
    if not ok:
        for p in problems:
            print("ERROR:", p)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
