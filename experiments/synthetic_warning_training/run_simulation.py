#!/usr/bin/env python3
"""Run a deterministic, end-to-end synthetic warning-model experiment.

This is an offline engineering simulation. It does not use customer data and its
metrics are not production evidence. The model predicts labels only; warning
status is derived by the EVOSkill invariant configured in config.json.
"""

from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from datetime import datetime, timedelta, timezone
import json
import math
from pathlib import Path
import random
import re
import time
from typing import Any, Iterable

import numpy as np
from PIL import Image, ImageDraw, ImageFont


LABEL_URGE = "客人催"
LABEL_A3 = "A3【用户认为客服没有理解他的问题】"
LABEL_A4 = "A4【用户认为当前客服服务存在问题】"
LABEL_COMPLAINT = "投诉"
LABEL_SAFETY = "自身安全"
LABEL_INFO_SECURITY = "信息安全"
LABEL_TIED_PRICE = "杀熟强绑"
LABEL_DND = "电话勿扰"
LABEL_PRICE = "价格敏感"
LABEL_MILD = "【3-4分】轻度负面，失望不满"

SHORT_LABELS = {
    LABEL_URGE: "客人催",
    LABEL_A3: "A3 理解偏差",
    LABEL_A4: "A4 服务问题",
    LABEL_COMPLAINT: "投诉",
    LABEL_SAFETY: "自身安全",
    LABEL_INFO_SECURITY: "信息安全",
    LABEL_TIED_PRICE: "杀熟强绑",
    LABEL_DND: "电话勿扰",
    LABEL_PRICE: "价格敏感",
    LABEL_MILD: "3-4 轻度负面",
}


POSITIVE_TEMPLATES: dict[str, list[str]] = {
    LABEL_URGE: [
        "{item}的{action}我已经提交{duration}了，{polite}现在到哪一步？",
        "我后面还有安排，{item}一直没处理完，能不能{urgent}？",
        "客服昨天说会回电，到现在还没消息，请在{time_point}前给结果。",
        "订单{order}还在审核，我已经等了{duration}，麻烦查一下进度。",
        "这件事还没有结论，我需要知道预计什么时候完成。",
        "相关申请一直显示处理中，请给一个明确完成时间，我的后续行程被卡住了。",
    ],
    LABEL_A3: [
        "我说的是{item}，不是{other_item}，你理解错了。",
        "前面已经把{info}发给你了，怎么还在问同一个信息？",
        "我没有要求{wrong_action}，请别把我的诉求搞反。",
        "后面的我不退，我问的是前一笔，你处理错对象了。",
        "请重新看对话，我要解决的是{action}，不是咨询价格。",
        "订单信息页面已经能看到，你却一直当成没提供。",
    ],
    LABEL_A4: [
        "你没有核实就直接下结论，这个处理有问题。",
        "回复一直复制粘贴，完全没有针对我问的事情。",
        "前后两个客服说法不一致，你们服务流程太混乱了。",
        "我已经解释三遍了，你还是没有承接我的问题。",
        "请先查清订单再回复，不要给未经核验的结论。",
        "每次都让我重复材料，却没人真正处理，这是当前服务的问题。",
    ],
    LABEL_COMPLAINT: [
        "我要正式投诉这次处理，请登记并给我投诉编号。",
        "请转投诉部门，我要求对这次服务进行调查。",
        "我要向平台投诉并保留后续追责权利。",
        "请告诉我投诉渠道，我现在就要提交投诉。",
        "这件事需要升级投诉，请安排负责人联系我。",
        "我要对本次订单处理发起正式申诉和投诉。",
    ],
    LABEL_SAFETY: [
        "酒店有人反复敲门，我一个人在房间里很害怕，请马上处理。",
        "入住后有人试图刷开房门，现在仍在门外。",
        "接送车辆司机危险驾驶，我现在还在车上。",
        "房间里闻到很重的燃气味，可能有现实安全风险。",
        "陌生人连续几晚针对性敲门骚扰，我无法摆脱。",
        "酒店走廊有人跟踪我并堵在门口，危险正在发生。",
    ],
    LABEL_INFO_SECURITY: [
        "有人未经允许登录了我的账户，请立即冻结。",
        "我的身份证和订单信息疑似被泄露给了陌生人。",
        "我没有操作却收到验证码，怀疑账号正在被盗用。",
        "陌生人能说出我的完整行程和手机号，信息可能泄露了。",
        "账户绑定手机被别人改了，这不是我本人操作。",
        "订单详情出现在别人的账号里，请按信息安全事件处理。",
    ],
    LABEL_TIED_PRICE: [
        "为什么老用户登录后反而更贵，这是大数据杀熟吗？",
        "不买这个附加产品就不能下单，属于强制捆绑。",
        "同一行程我的账号价格更高，我怀疑价格歧视。",
        "页面默认勾选保险且无法取消，这是强制消费。",
        "老账号比新账号贵这么多，请解释是否存在杀熟。",
        "系统把会员和附加服务绑在一起卖，用户没有拒绝入口。",
    ],
    LABEL_DND: [
        "刚才你们来电了，我现在不方便接，请不要再打。",
        "我在开会，后续只发消息，不要电话联系。",
        "这个时间不要来电，会影响我休息。",
        "请把我的号码设为免打扰，停止营销电话。",
        "现在无法接听，别再连续拨号，文字沟通即可。",
        "刚挂掉就是因为不便接听，请终止本次电话联系。",
    ],
    LABEL_PRICE: [
        "这个价格超过预算了，能不能给一点优惠？",
        "有没有更便宜的{item}方案，我想控制成本。",
        "总价太高了，请帮我找低价选项。",
        "如果能再便宜一些我就下单，有优惠券吗？",
        "预算只有{amount}元，请筛选不超过这个价格的方案。",
        "我对价格比较敏感，能否换成更经济的组合？",
    ],
}


HARD_NEGATIVE_TEMPLATES: dict[str, list[str]] = {
    LABEL_URGE: [
        "{action}通常需要多久？我还没有提交申请。",
        "想先了解一下正常审核时效，不着急处理。",
        "如果以后退票，一般几天能到账？",
        "页面写着预计{duration}完成，这个规则是什么意思？",
        "我只是咨询时效，目前没有待处理订单。",
        "完成时间通常怎么计算？现在不用帮我催。",
    ],
    LABEL_A3: [
        "可能是我刚才没说清楚，我重新描述一下{item}。",
        "我有两个订单，你先问清楚是哪一个再处理。",
        "请确认你是否理解，我还没有提供订单号。",
        "刚才是我把日期说错了，客服理解没有问题。",
        "需要什么信息你可以正常向我核实。",
        "订单页面暂时看不到编号，我稍后再补充。",
    ],
    LABEL_A4: [
        "之前客服态度很好，我想给他一个表扬。",
        "请问客服一般会核实哪些信息？",
        "系统自动回复后人工已经解决了问题。",
        "不同客服负责不同流程，我能理解。",
        "刚才服务没有问题，只是业务结果不符合预期。",
        "我想了解服务评价入口，不是说当前客服有问题。",
    ],
    LABEL_COMPLAINT: [
        "在哪里可以查看投诉处理规则？我只是咨询。",
        "朋友之前投诉过，但我这次不需要投诉。",
        "如果将来有争议，是否存在投诉渠道？",
        "客服说可以投诉，我先了解一下流程。",
        "这不是投诉，我只是补充订单信息。",
        "不用登记投诉，先正常处理业务即可。",
    ],
    LABEL_SAFETY: [
        "保洁按约定时间敲门送毛巾，服务很正常。",
        "我担心晚上会吵，但目前没有现实危险。",
        "酒店例行消防检查已经提前通知。",
        "司机开车很稳，我想咨询安全带位置。",
        "只是听说附近不太安全，入住期间还没有事件。",
        "外卖员敲了一次门后已经离开。",
    ],
    LABEL_INFO_SECURITY: [
        "怎么修改账户密码？目前没有异常登录。",
        "验证码应该在哪里输入，我不会告诉别人。",
        "请问隐私政策在哪里查看？",
        "换了手机号后如何更新账户资料？",
        "我想开通登录提醒，没有发生盗号。",
        "客服核对脱敏后的证件尾号是否合规？",
    ],
    LABEL_TIED_PRICE: [
        "老用户有没有会员优惠？我只是询问权益。",
        "保险是可选的，我想比较买与不买的价格。",
        "不同日期价格不同，这个波动规则是什么？",
        "新用户活动结束后恢复原价，我已经知道了。",
        "页面可以取消附加产品，不存在强制购买。",
        "我想了解会员套餐，但不认为这是价格歧视。",
    ],
    LABEL_DND: [
        "刚才电话沟通很清楚，后续可以继续来电。",
        "以前没接到电话，现在方便回拨。",
        "请问客服电话是多少？我想主动联系。",
        "来电提醒功能在哪里开启？",
        "我没有要求免打扰，可以正常电话通知。",
        "刚才信号不好，请重新打一次。",
    ],
    LABEL_PRICE: [
        "请告诉我这张{item}当前显示的价格。",
        "我想了解价格构成，不需要优惠。",
        "这个价格可以接受，请继续下单。",
        "不同时间价格为什么会变化？",
        "请提供含税总价，我先做记录。",
        "预算没有限制，优先选择时间合适的方案。",
    ],
}


MILD_ONLY_TEMPLATES = [
    "这次体验有点失望，不过现在不用继续处理了。",
    "等了这么久有些无奈，事情已经解决就算了。",
    "页面操作不太顺手，让人有点不舒服。",
    "回复速度一般，我只是反馈一下感受。",
    "我对结果不太满意，但暂时没有其他诉求。",
    "感觉沟通有点费劲，后面我自己处理吧。",
]


NEUTRAL_TEMPLATES = [
    "请问{item}的办理入口在哪里？",
    "订单{order}的出发时间是几点？",
    "我想查询{item}的当前状态。",
    "麻烦介绍一下会员权益和使用规则。",
    "好的，{received}，{thanks}。",
    "明白了，后续如果有问题我再联系。",
]


RULE_KEYWORDS: dict[str, tuple[str, ...]] = {
    LABEL_URGE: ("还没", "进度", "什么时候完成", "尽快", "赶紧", "催", "明确完成时间", "一直显示处理中"),
    LABEL_A3: ("理解错", "搞反", "还在问同一个信息", "重复给", "处理错对象", "重新看对话", "当成没提供"),
    LABEL_A4: ("服务有问题", "复制粘贴", "没有核实", "流程太混乱", "没人真正处理", "没有承接", "重复材料"),
    LABEL_COMPLAINT: ("投诉", "申诉", "追责", "负责人联系"),
    LABEL_SAFETY: ("危险", "害怕", "燃气", "跟踪", "刷开房门", "骚扰", "堵在门口"),
    LABEL_INFO_SECURITY: ("泄露", "盗用", "异常登录", "验证码", "不是我本人", "信息安全事件", "别人的账号"),
    LABEL_TIED_PRICE: ("杀熟", "强制", "捆绑", "价格歧视", "默认勾选", "拒绝入口", "绑在一起卖"),
    LABEL_DND: ("不要再打", "不方便接", "免打扰", "停止营销电话", "只发消息", "终止本次电话", "别再连续拨号"),
    LABEL_PRICE: ("便宜", "优惠", "预算", "低价", "价格敏感", "经济的组合", "控制成本"),
    LABEL_MILD: ("失望", "无奈", "不满意", "不舒服", "费劲", "太慢"),
}

NEGATION_CUES = (
    "没有发生",
    "没有异常",
    "没有问题",
    "不需要",
    "不着急",
    "不用",
    "不是投诉",
    "不认为",
    "不存在",
    "只是咨询",
    "只是询问",
    "先了解",
    "如果将来",
    "不会告诉别人",
    "目前没有现实危险",
    "还没有事件",
    "还没有提交",
    "还没有提供",
    "没有限制",
    "可以正常",
    "已经解决",
)

ASSERTIVE_CUES = (
    "请立即",
    "马上",
    "现在就要",
    "要求",
    "停止",
    "不要再",
    "一直",
    "正式",
    "正在发生",
)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, required=True)
    parser.add_argument("--output-dir", type=Path, required=True)
    return parser.parse_args()


def json_default(value: Any) -> Any:
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating,)):
        return float(value)
    if isinstance(value, np.ndarray):
        return value.tolist()
    if isinstance(value, Path):
        return str(value)
    raise TypeError(f"Not JSON serializable: {type(value)!r}")


def write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=json_default) + "\n",
        encoding="utf-8",
    )


def write_jsonl(path: Path, rows: Iterable[dict[str, Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="\n") as handle:
        for row in rows:
            handle.write(json.dumps(row, ensure_ascii=False, default=json_default) + "\n")


def stratified_split_schedule(
    sample_count: int, config: dict[str, Any], namespace: str
) -> list[str]:
    """Build a deterministic per-template split schedule.

    Semantic intent templates are represented in every split so the primary test
    measures in-domain paraphrase robustness. Exact rendered records and sessions
    remain isolated and are checked after global de-duplication.
    """
    ratios = config["data"]["split_ratios"]
    validation_count = max(1, int(round(sample_count * float(ratios["validation"]))))
    test_count = max(1, int(round(sample_count * float(ratios["test"]))))
    train_count = sample_count - validation_count - test_count
    if train_count < 1:
        raise ValueError("split ratios leave no training samples")
    schedule = (
        ["train"] * train_count
        + ["validation"] * validation_count
        + ["test"] * test_count
    )
    schedule_rng = random.Random(f"{config['random_seed']}|{namespace}|split")
    schedule_rng.shuffle(schedule)
    return schedule


def template_split_schedule(
    sample_count: int,
    group_index: int,
    config: dict[str, Any],
    namespace: str,
) -> list[str]:
    data_cfg = config["data"]
    if group_index in set(data_cfg["stress_template_indices"]):
        return ["stress"] * sample_count
    if group_index not in set(data_cfg["primary_template_indices"]):
        raise ValueError(f"Template group {group_index} is not assigned")
    return stratified_split_schedule(sample_count, config, namespace)


def split_date(split_name: str, rng: random.Random) -> str:
    windows = {
        "train": (datetime(2026, 8, 1, tzinfo=timezone(timedelta(hours=8))), 19),
        "validation": (datetime(2026, 8, 21, tzinfo=timezone(timedelta(hours=8))), 4),
        "test": (datetime(2026, 8, 26, tzinfo=timezone(timedelta(hours=8))), 5),
        "stress": (datetime(2026, 8, 31, tzinfo=timezone(timedelta(hours=8))), 1),
    }
    start, day_span = windows[split_name]
    dt = start + timedelta(
        days=rng.randint(0, day_span),
        hours=rng.randint(0, 23),
        minutes=rng.randint(0, 59),
    )
    return dt.isoformat()


def slot_values(rng: random.Random, business_line: str) -> dict[str, str]:
    items = {
        "机票": ["机票", "航班", "退票", "行程单"],
        "酒店": ["酒店订单", "房间", "退款", "入住申请"],
        "火车票": ["火车票", "车次", "改签", "退票"],
    }
    other_items = {
        "机票": ["酒店订单", "后一个航班", "会员权益"],
        "酒店": ["机票", "另一间房", "接送服务"],
        "火车票": ["酒店订单", "返程票", "发票"],
    }
    return {
        "item": rng.choice(items[business_line]),
        "other_item": rng.choice(other_items[business_line]),
        "action": rng.choice(["退款", "改签", "审核", "补偿申请", "信息核验"]),
        "wrong_action": rng.choice(["取消订单", "退后面的票", "重新下单", "购买保险"]),
        "duration": rng.choice(["两天", "三天", "一周", "48小时", "很久"]),
        "polite": rng.choice(["请问", "麻烦查一下", "能否告知", "请帮忙确认"]),
        "urgent": rng.choice(["尽快处理", "给个明确时间", "今天完成", "马上确认进度"]),
        "time_point": rng.choice(["今天下班前", "明天上午", "出发前", "今晚八点前"]),
        "info": rng.choice(["订单号", "乘机人信息", "入住日期", "车次信息"]),
        "amount": rng.choice(["300", "500", "800", "1000"]),
        "order": f"ORD-{rng.randint(100000, 999999)}",
        "phone": f"1{rng.choice([3, 5, 7, 8, 9])}{rng.randint(100000000, 999999999)}",
        "city": rng.choice(["北京", "上海", "广州", "深圳", "杭州", "成都", "西安", "武汉"]),
        "travel_date": rng.choice(["周一", "周三", "周五", "本周末", "下周", "国庆前"]),
        "received": rng.choice(["信息已经收到", "信息已收到", "我知道了", "内容我看到了"]),
        "thanks": rng.choice(["谢谢", "辛苦了", "感谢说明"]),
    }


def wrap_dialogue(user_text: str, rng: random.Random) -> str:
    prefixes = [
        "客服：您好，请问有什么可以帮您？\n用户：",
        "客服：正在为您查询。\n用户：",
        "客服：请提供相关信息。\n用户：",
        "用户：",
    ]
    suffixes = ["", "\n客服：收到。", "\n客服：我再核实一下。"]
    return rng.choice(prefixes) + user_text + rng.choice(suffixes)


def add_business_context(text: str, slots: dict[str, str], rng: random.Random) -> str:
    """Add label-independent context to make rendered conversations realistic."""
    contexts = [
        "",
        f" 相关业务是{slots['item']}。",
        f" 这笔业务涉及{slots['city']}，计划在{slots['travel_date']}使用。",
        f" 我是在处理{slots['item']}时遇到这个情况的。",
        f" 目前记录关联的是{slots['city']}的{slots['item']}。",
    ]
    return text + rng.choice(contexts)


def build_record(
    raw_index: int,
    text: str,
    labels: list[str],
    focus_label: str,
    scenario_kind: str,
    group_index: int,
    split_name: str,
    business_line: str,
    rng: random.Random,
    seed: int,
    review_status: str = "reviewed",
) -> dict[str, Any]:
    session_id = f"SID-{raw_index:06d}"
    return {
        "raw_record_id": f"RAW-{raw_index:06d}",
        "session_id": session_id,
        "event_time": split_date(split_name, rng),
        "source_channel": rng.choices(
            ["app_chat", "call_transcript", "complaint_ticket", "offline_case"],
            weights=[48, 22, 18, 12],
            k=1,
        )[0],
        "business_line": business_line,
        "text": text,
        "review_labels": sorted(set(labels)),
        "review_status": review_status,
        "focus_label": focus_label,
        "scenario_kind": scenario_kind,
        "template_group": f"{scenario_kind}:{SHORT_LABELS.get(focus_label, focus_label)}:{group_index}",
        "split": split_name,
        "data_origin": "synthetic_template_and_slot",
        "generation_seed": seed,
        "label_rationale": (
            f"合成复核口径：{focus_label}" if labels else f"Hard Negative/中性：不满足 {focus_label} 必要条件"
        ),
    }


def generate_raw_records(config: dict[str, Any]) -> list[dict[str, Any]]:
    seed = int(config["random_seed"])
    rng = random.Random(seed)
    data_cfg = config["data"]
    raw: list[dict[str, Any]] = []
    raw_index = 0
    business_lines = ["机票", "酒店", "火车票"]
    mild_suffixes = [
        "这样反复沟通让我有点失望。",
        "处理成这样确实让人很无奈。",
        "一直没有解决，我有些不满意。",
    ]

    per_positive_group = int(data_cfg["positive_samples_per_label"]) // 6
    for label, templates in POSITIVE_TEMPLATES.items():
        for group_index, template in enumerate(templates):
            split_schedule = template_split_schedule(
                per_positive_group,
                group_index,
                config,
                f"positive|{label}|{group_index}",
            )
            for sample_index in range(per_positive_group):
                split_name = split_schedule[sample_index]
                raw_index += 1
                business_line = rng.choice(business_lines)
                slots = slot_values(rng, business_line)
                text = template.format(**slots)
                labels = [label]
                if rng.random() < 0.34 and label not in {LABEL_SAFETY, LABEL_INFO_SECURITY}:
                    text += rng.choice(mild_suffixes)
                    labels.append(LABEL_MILD)
                if rng.random() < 0.08:
                    text += f" 联系号码是{slots['phone']}，订单{slots['order']}。"
                text = add_business_context(text, slots, rng)
                text = wrap_dialogue(text, rng)
                raw.append(
                    build_record(
                        raw_index,
                        text,
                        labels,
                        label,
                        "positive",
                        group_index,
                        split_name,
                        business_line,
                        rng,
                        seed,
                    )
                )

    per_hard_negative_group = int(data_cfg["hard_negative_samples_per_focus_label"]) // 6
    for focus_label, templates in HARD_NEGATIVE_TEMPLATES.items():
        for group_index, template in enumerate(templates):
            split_schedule = template_split_schedule(
                per_hard_negative_group,
                group_index,
                config,
                f"hard_negative|{focus_label}|{group_index}",
            )
            for sample_index in range(per_hard_negative_group):
                split_name = split_schedule[sample_index]
                raw_index += 1
                business_line = rng.choice(business_lines)
                slots = slot_values(rng, business_line)
                text = add_business_context(template.format(**slots), slots, rng)
                text = wrap_dialogue(text, rng)
                raw.append(
                    build_record(
                        raw_index,
                        text,
                        [],
                        focus_label,
                        "hard_negative",
                        group_index,
                        split_name,
                        business_line,
                        rng,
                        seed,
                    )
                )

    per_mild_group = int(data_cfg["mild_negative_only_samples"]) // 6
    for group_index, template in enumerate(MILD_ONLY_TEMPLATES):
        split_schedule = template_split_schedule(
            per_mild_group, group_index, config, f"mild_only|{group_index}"
        )
        for sample_index in range(per_mild_group):
            split_name = split_schedule[sample_index]
            raw_index += 1
            business_line = rng.choice(business_lines)
            slots = slot_values(rng, business_line)
            text = wrap_dialogue(add_business_context(template, slots, rng), rng)
            raw.append(
                build_record(
                    raw_index,
                    text,
                    [LABEL_MILD],
                    LABEL_MILD,
                    "mild_only",
                    group_index,
                    split_name,
                    business_line,
                    rng,
                    seed,
                )
            )

    per_neutral_group = int(data_cfg["neutral_samples"]) // 6
    for group_index, template in enumerate(NEUTRAL_TEMPLATES):
        split_schedule = template_split_schedule(
            per_neutral_group, group_index, config, f"neutral|{group_index}"
        )
        for sample_index in range(per_neutral_group):
            split_name = split_schedule[sample_index]
            raw_index += 1
            business_line = rng.choice(business_lines)
            slots = slot_values(rng, business_line)
            text = add_business_context(template.format(**slots), slots, rng)
            text = wrap_dialogue(text, rng)
            raw.append(
                build_record(
                    raw_index,
                    text,
                    [],
                    "无标签",
                    "neutral",
                    group_index,
                    split_name,
                    business_line,
                    rng,
                    seed,
                )
            )

    eligible_snapshot = list(raw)
    for _ in range(int(data_cfg["duplicate_records"])):
        raw_index += 1
        duplicate = dict(rng.choice(eligible_snapshot))
        duplicate["raw_record_id"] = f"RAW-{raw_index:06d}"
        duplicate["session_id"] = f"SID-{raw_index:06d}"
        raw.append(duplicate)

    quality_count = int(data_cfg["empty_or_short_records"])
    quality_split_schedule = stratified_split_schedule(quality_count, config, "quality_defect")
    for index in range(quality_count):
        raw_index += 1
        raw.append(
            build_record(
                raw_index,
                ["", "好", "嗯", "收到"][index % 4],
                [],
                "无标签",
                "quality_defect",
                index % 6,
                quality_split_schedule[index],
                rng.choice(business_lines),
                rng,
                seed,
            )
        )

    for index in range(int(data_cfg["unreviewed_records"])):
        raw_index += 1
        sample = rng.choice(eligible_snapshot)
        record = dict(sample)
        record["raw_record_id"] = f"RAW-{raw_index:06d}"
        record["session_id"] = f"SID-{raw_index:06d}"
        record["review_status"] = "unreviewed"
        raw.append(record)

    for index in range(int(data_cfg["conflict_records"])):
        raw_index += 1
        sample = rng.choice(eligible_snapshot)
        record = dict(sample)
        record["raw_record_id"] = f"RAW-{raw_index:06d}"
        record["session_id"] = f"SID-{raw_index:06d}"
        record["review_status"] = "conflict"
        raw.append(record)

    return raw


PHONE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
ORDER_RE = re.compile(r"\b(?:ORD|TKT|HOTEL)-\d{5,}\b", re.IGNORECASE)
ID_RE = re.compile(r"(?<!\d)\d{17}[0-9Xx](?!\d)")


def deidentify(text: str) -> tuple[str, bool]:
    masked = False
    for pattern, replacement in [
        (PHONE_RE, "[PHONE]"),
        (ORDER_RE, "[ORDER_ID]"),
        (ID_RE, "[ID_NUMBER]"),
    ]:
        new_text = pattern.sub(replacement, text)
        masked = masked or new_text != text
        text = new_text
    return text, masked


def normalize_text(text: str) -> str:
    text = text.replace("\u3000", " ").strip()
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text


def select_records(
    raw_records: list[dict[str, Any]], config: dict[str, Any]
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    allowed_labels = set(config["labels"])
    funnel: dict[str, int] = {"raw_candidates": len(raw_records)}
    status_counts = Counter(row["review_status"] for row in raw_records)

    eligible = [row for row in raw_records if row["review_status"] == "reviewed"]
    funnel["reviewed_eligible"] = len(eligible)

    quality_rows: list[dict[str, Any]] = []
    quality_rejected = 0
    invalid_label_rejected = 0
    pii_masked_count = 0
    for source_row in eligible:
        row = dict(source_row)
        text, masked = deidentify(str(row["text"]))
        text = normalize_text(text)
        if len(re.sub(r"\s+", "", text)) < 4:
            quality_rejected += 1
            continue
        labels = list(row["review_labels"])
        if any(label not in allowed_labels for label in labels):
            invalid_label_rejected += 1
            continue
        row["text"] = text
        row["synthetic_pii_masked"] = masked
        pii_masked_count += int(masked)
        quality_rows.append(row)
    funnel["quality_and_schema_pass"] = len(quality_rows)

    seen: set[tuple[str, tuple[str, ...]]] = set()
    selected: list[dict[str, Any]] = []
    duplicate_rejected = 0
    split_names = ["train", "validation", "test", "stress"]
    split_priority = {name: index for index, name in enumerate(split_names)}
    for row in sorted(
        quality_rows,
        key=lambda item: (
            split_priority[item["split"]],
            item["template_group"],
            item["raw_record_id"],
        ),
    ):
        key = (normalize_text(row["text"]).lower(), tuple(sorted(row["review_labels"])))
        if key in seen:
            duplicate_rejected += 1
            continue
        seen.add(key)
        selected.append(row)

    selected.sort(
        key=lambda item: (
            split_priority[item["split"]],
            item["event_time"],
            item["raw_record_id"],
        )
    )
    non_warning = set(config["non_warning_labels"])
    for index, row in enumerate(selected, start=1):
        row["sample_id"] = f"SYN-{index:06d}"
        row["warning"] = any(label not in non_warning for label in row["review_labels"])

    funnel["deduplicated_final"] = len(selected)
    split_counts = Counter(row["split"] for row in selected)
    label_counts_by_split: dict[str, dict[str, int]] = {}
    for split_name in split_names:
        split_rows = [row for row in selected if row["split"] == split_name]
        label_counts_by_split[split_name] = {
            label: sum(label in row["review_labels"] for row in split_rows)
            for label in config["labels"]
        }

    group_splits: dict[str, set[str]] = defaultdict(set)
    record_splits: dict[tuple[str, tuple[str, ...]], set[str]] = defaultdict(set)
    session_splits: dict[str, set[str]] = defaultdict(set)
    for row in selected:
        group_splits[row["template_group"]].add(row["split"])
        record_key = (
            normalize_text(row["text"]).lower(),
            tuple(sorted(row["review_labels"])),
        )
        record_splits[record_key].add(row["split"])
        session_splits[row["session_id"]].add(row["split"])

    manifest = {
        "experiment_id": config["experiment_id"],
        "simulation_disclaimer": "全部记录为合成模板与槽位组合，不含真实客户会话。",
        "funnel": funnel,
        "rejection_counts": {
            "non_reviewed_or_conflict": len(raw_records) - len(eligible),
            "quality": quality_rejected,
            "invalid_label": invalid_label_rejected,
            "exact_duplicate": duplicate_rejected,
        },
        "raw_review_status": dict(status_counts),
        "pii_masked_records": pii_masked_count,
        "split_counts": dict(split_counts),
        "label_counts_by_split": label_counts_by_split,
        "warning_counts_by_split": {
            split_name: {
                "warning": sum(row["warning"] for row in selected if row["split"] == split_name),
                "non_warning": sum(not row["warning"] for row in selected if row["split"] == split_name),
            }
            for split_name in split_names
        },
        "source_channel_counts": dict(Counter(row["source_channel"] for row in selected)),
        "business_line_counts": dict(Counter(row["business_line"] for row in selected)),
        "isolation_and_coverage_checks": {
            "semantic_template_groups_crossing_primary_splits": sum(
                len(v.intersection({"train", "validation", "test"})) > 1
                for v in group_splits.values()
            ),
            "stress_template_groups_crossing_primary_splits": sum(
                "stress" in v and bool(v.intersection({"train", "validation", "test"}))
                for v in group_splits.values()
            ),
            "exact_records_crossing_splits": sum(len(v) > 1 for v in record_splits.values()),
            "sessions_crossing_splits": sum(len(v) > 1 for v in session_splits.values()),
        },
        "model_input_fields": ["text"],
        "excluded_from_model_input": [
            "review_labels",
            "warning",
            "label_rationale",
            "review_status",
            "focus_label",
            "scenario_kind",
            "template_group",
        ],
    }
    return selected, manifest


def clean_for_ngrams(text: str) -> str:
    text = text.lower()
    text = text.replace("\n", "<turn>")
    text = re.sub(r"\s+", "", text)
    return text


def extract_ngrams(text: str, ngram_range: tuple[int, int]) -> list[str]:
    cleaned = clean_for_ngrams(text)
    grams: list[str] = []
    for n in range(ngram_range[0], ngram_range[1] + 1):
        grams.extend(cleaned[i : i + n] for i in range(max(0, len(cleaned) - n + 1)))
    has_negation = any(cue in text for cue in NEGATION_CUES)
    has_assertion = any(cue in text for cue in ASSERTIVE_CUES)
    for label, keywords in RULE_KEYWORDS.items():
        if any(keyword in text for keyword in keywords):
            marker = f"__BIZ_HIT__{SHORT_LABELS[label]}"
            grams.extend([marker] * 4)
            if has_negation:
                grams.extend([f"__BIZ_NEGATED__{SHORT_LABELS[label]}"] * 3)
            if has_assertion:
                grams.extend([f"__BIZ_ASSERTED__{SHORT_LABELS[label]}"] * 3)
    return grams


def fit_vectorizer(texts: list[str], config: dict[str, Any]) -> tuple[list[str], np.ndarray]:
    vector_cfg = config["vectorizer"]
    ngram_range = tuple(int(value) for value in vector_cfg["ngram_range"])
    document_frequency: Counter[str] = Counter()
    for text in texts:
        document_frequency.update(set(extract_ngrams(text, ngram_range)))
    min_df = int(vector_cfg["min_document_frequency"])
    candidates = [item for item in document_frequency.items() if item[1] >= min_df]
    candidates.sort(key=lambda item: (-item[1], item[0]))
    candidates = candidates[: int(vector_cfg["max_features"])]
    features = [feature for feature, _ in candidates]
    n_docs = len(texts)
    idf = np.array(
        [math.log((1 + n_docs) / (1 + document_frequency[feature])) + 1.0 for feature in features],
        dtype=np.float32,
    )
    return features, idf


def transform_texts(
    texts: list[str], features: list[str], idf: np.ndarray, config: dict[str, Any]
) -> np.ndarray:
    vector_cfg = config["vectorizer"]
    ngram_range = tuple(int(value) for value in vector_cfg["ngram_range"])
    feature_to_index = {feature: index for index, feature in enumerate(features)}
    matrix = np.zeros((len(texts), len(features)), dtype=np.float32)
    for row_index, text in enumerate(texts):
        counts = Counter(extract_ngrams(text, ngram_range))
        for feature, count in counts.items():
            column = feature_to_index.get(feature)
            if column is None:
                continue
            tf = 1.0 + math.log(count) if vector_cfg["sublinear_term_frequency"] else float(count)
            matrix[row_index, column] = tf * idf[column]
        if vector_cfg["l2_normalize"]:
            norm = float(np.linalg.norm(matrix[row_index]))
            if norm > 0:
                matrix[row_index] /= norm
    return matrix


def target_matrix(records: list[dict[str, Any]], labels: list[str]) -> np.ndarray:
    label_to_index = {label: index for index, label in enumerate(labels)}
    matrix = np.zeros((len(records), len(labels)), dtype=np.float32)
    for row_index, row in enumerate(records):
        for label in row["review_labels"]:
            matrix[row_index, label_to_index[label]] = 1.0
    return matrix


def sigmoid(logits: np.ndarray) -> np.ndarray:
    return 1.0 / (1.0 + np.exp(-np.clip(logits, -30.0, 30.0)))


def safe_div(numerator: float, denominator: float) -> float:
    return float(numerator / denominator) if denominator else 0.0


def binary_metrics(y_true: np.ndarray, y_pred: np.ndarray) -> dict[str, Any]:
    true_bool = y_true.astype(bool)
    pred_bool = y_pred.astype(bool)
    tp = int(np.logical_and(true_bool, pred_bool).sum())
    fp = int(np.logical_and(~true_bool, pred_bool).sum())
    fn = int(np.logical_and(true_bool, ~pred_bool).sum())
    tn = int(np.logical_and(~true_bool, ~pred_bool).sum())
    precision = safe_div(tp, tp + fp)
    recall = safe_div(tp, tp + fn)
    f1 = safe_div(2 * precision * recall, precision + recall)
    accuracy = safe_div(tp + tn, tp + fp + fn + tn)
    return {
        "tp": tp,
        "fp": fp,
        "fn": fn,
        "tn": tn,
        "precision": precision,
        "recall": recall,
        "f1": f1,
        "accuracy": accuracy,
    }


def evaluate_predictions(
    y_true: np.ndarray,
    y_pred: np.ndarray,
    labels: list[str],
    warning_label_mask: np.ndarray,
) -> dict[str, Any]:
    per_label: dict[str, Any] = {}
    for index, label in enumerate(labels):
        per_label[label] = {
            **binary_metrics(y_true[:, index], y_pred[:, index]),
            "support": int(y_true[:, index].sum()),
            "predicted_positive": int(y_pred[:, index].sum()),
        }
    macro_precision = float(np.mean([value["precision"] for value in per_label.values()]))
    macro_recall = float(np.mean([value["recall"] for value in per_label.values()]))
    macro_f1 = float(np.mean([value["f1"] for value in per_label.values()]))
    micro = binary_metrics(y_true.reshape(-1), y_pred.reshape(-1))
    true_warning = (y_true[:, warning_label_mask] > 0).any(axis=1)
    pred_warning = (y_pred[:, warning_label_mask] > 0).any(axis=1)
    warning = binary_metrics(true_warning, pred_warning)
    return {
        "sample_count": int(y_true.shape[0]),
        "exact_match_accuracy": float(np.all(y_true == y_pred, axis=1).mean()),
        "hamming_loss": float(np.not_equal(y_true, y_pred).mean()),
        "micro": micro,
        "macro": {
            "precision": macro_precision,
            "recall": macro_recall,
            "f1": macro_f1,
        },
        "warning": warning,
        "per_label": per_label,
    }


def weighted_log_loss(
    x: np.ndarray,
    y: np.ndarray,
    weights: np.ndarray,
    bias: np.ndarray,
    positive_weights: np.ndarray,
    l2: float,
) -> float:
    logits = x @ weights + bias
    element_loss = np.maximum(logits, 0.0) - logits * y + np.log1p(np.exp(-np.abs(logits)))
    sample_weights = np.where(y > 0.5, positive_weights.reshape(1, -1), 1.0)
    return float((element_loss * sample_weights).mean() + 0.5 * l2 * np.square(weights).sum())


def train_logistic(
    name: str,
    x_train: np.ndarray,
    y_train: np.ndarray,
    x_validation: np.ndarray,
    y_validation: np.ndarray,
    labels: list[str],
    warning_label_mask: np.ndarray,
    training_cfg: dict[str, Any],
    candidate_cfg: dict[str, Any],
    seed: int,
) -> dict[str, Any]:
    rng = np.random.default_rng(seed)
    n_samples, n_features = x_train.shape
    n_labels = y_train.shape[1]
    positive_counts = y_train.sum(axis=0)
    negative_counts = n_samples - positive_counts
    positive_weights = np.minimum(
        negative_counts / np.maximum(positive_counts, 1.0),
        float(training_cfg["positive_weight_cap"]),
    ).astype(np.float32)
    weights = rng.normal(0.0, 0.01, size=(n_features, n_labels)).astype(np.float32)
    bias = np.zeros(n_labels, dtype=np.float32)
    m_w = np.zeros_like(weights)
    v_w = np.zeros_like(weights)
    m_b = np.zeros_like(bias)
    v_b = np.zeros_like(bias)
    beta1, beta2, epsilon = 0.9, 0.999, 1e-8
    learning_rate = float(candidate_cfg["learning_rate"])
    l2 = float(candidate_cfg["l2"])
    batch_size = int(training_cfg["batch_size"])
    max_epochs = int(training_cfg["max_epochs"])
    patience_limit = int(training_cfg["early_stopping_patience"])
    logs: list[dict[str, Any]] = []
    best: dict[str, Any] | None = None
    patience = 0
    update_step = 0
    started = time.perf_counter()

    for epoch in range(1, max_epochs + 1):
        permutation = rng.permutation(n_samples)
        for start in range(0, n_samples, batch_size):
            batch_indices = permutation[start : start + batch_size]
            x_batch = x_train[batch_indices]
            y_batch = y_train[batch_indices]
            logits = x_batch @ weights + bias
            probabilities = sigmoid(logits)
            sample_weights = np.where(y_batch > 0.5, positive_weights.reshape(1, -1), 1.0)
            error = (probabilities - y_batch) * sample_weights
            grad_w = (x_batch.T @ error) / len(batch_indices) + l2 * weights
            grad_b = error.mean(axis=0)

            update_step += 1
            m_w = beta1 * m_w + (1.0 - beta1) * grad_w
            v_w = beta2 * v_w + (1.0 - beta2) * np.square(grad_w)
            m_b = beta1 * m_b + (1.0 - beta1) * grad_b
            v_b = beta2 * v_b + (1.0 - beta2) * np.square(grad_b)
            m_w_hat = m_w / (1.0 - beta1**update_step)
            v_w_hat = v_w / (1.0 - beta2**update_step)
            m_b_hat = m_b / (1.0 - beta1**update_step)
            v_b_hat = v_b / (1.0 - beta2**update_step)
            weights -= learning_rate * m_w_hat / (np.sqrt(v_w_hat) + epsilon)
            bias -= learning_rate * m_b_hat / (np.sqrt(v_b_hat) + epsilon)

        train_probabilities = sigmoid(x_train @ weights + bias)
        validation_probabilities = sigmoid(x_validation @ weights + bias)
        train_predictions = (train_probabilities >= 0.5).astype(np.float32)
        validation_predictions = (validation_probabilities >= 0.5).astype(np.float32)
        train_metrics = evaluate_predictions(y_train, train_predictions, labels, warning_label_mask)
        validation_metrics = evaluate_predictions(
            y_validation, validation_predictions, labels, warning_label_mask
        )
        train_loss = weighted_log_loss(
            x_train, y_train, weights, bias, positive_weights, l2
        )
        validation_loss = weighted_log_loss(
            x_validation, y_validation, weights, bias, positive_weights, l2
        )
        log_row = {
            "model": name,
            "epoch": epoch,
            "train_loss": train_loss,
            "validation_loss": validation_loss,
            "train_micro_f1": train_metrics["micro"]["f1"],
            "validation_micro_f1": validation_metrics["micro"]["f1"],
            "validation_macro_f1": validation_metrics["macro"]["f1"],
            "validation_warning_precision": validation_metrics["warning"]["precision"],
            "validation_warning_recall": validation_metrics["warning"]["recall"],
            "validation_warning_f1": validation_metrics["warning"]["f1"],
        }
        logs.append(log_row)

        if best is None or validation_loss < best["validation_loss"] - 1e-6:
            best = {
                "epoch": epoch,
                "validation_loss": validation_loss,
                "weights": weights.copy(),
                "bias": bias.copy(),
            }
            patience = 0
        else:
            patience += 1
            if patience >= patience_limit:
                break

    assert best is not None
    return {
        "name": name,
        "weights": best["weights"],
        "bias": best["bias"],
        "positive_weights": positive_weights,
        "best_epoch": int(best["epoch"]),
        "validation_loss": float(best["validation_loss"]),
        "logs": logs,
        "elapsed_seconds": time.perf_counter() - started,
        "hyperparameters": {
            **candidate_cfg,
            "batch_size": batch_size,
            "max_epochs": max_epochs,
            "early_stopping_patience": patience_limit,
            "positive_weight_cap": float(training_cfg["positive_weight_cap"]),
            "optimizer": training_cfg["optimizer"],
        },
    }


def tune_thresholds(
    y_true: np.ndarray,
    probabilities: np.ndarray,
    labels: list[str],
    warning_label_mask: np.ndarray,
    training_cfg: dict[str, Any],
) -> tuple[np.ndarray, dict[str, Any]]:
    grid_cfg = training_cfg["threshold_grid"]
    grid = np.arange(
        float(grid_cfg["start"]),
        float(grid_cfg["stop"]) + 0.5 * float(grid_cfg["step"]),
        float(grid_cfg["step"]),
    )
    thresholds = np.full(len(labels), 0.5, dtype=np.float32)
    label_choices: dict[str, Any] = {}
    for label_index, label in enumerate(labels):
        best: tuple[float, float, float, float] | None = None
        for threshold in grid:
            metrics = binary_metrics(
                y_true[:, label_index], probabilities[:, label_index] >= threshold
            )
            candidate = (
                metrics["f1"],
                metrics["recall"],
                metrics["precision"],
                -abs(float(threshold) - 0.5),
            )
            if best is None or candidate > best:
                best = candidate
                thresholds[label_index] = float(threshold)
                label_choices[label] = {"threshold": float(threshold), **metrics}

    recall_floor = float(training_cfg["validation_warning_recall_floor"])
    delta_candidates = np.arange(-0.16, 0.101, 0.02)
    feasible: list[tuple[tuple[float, float, float, float], float, dict[str, Any], np.ndarray]] = []
    fallback: list[tuple[tuple[float, float, float], float, dict[str, Any], np.ndarray]] = []
    true_warning = (y_true[:, warning_label_mask] > 0).any(axis=1)
    for delta in delta_candidates:
        adjusted = thresholds.copy()
        adjusted[warning_label_mask] = np.clip(adjusted[warning_label_mask] + delta, 0.12, 0.90)
        predictions = probabilities >= adjusted.reshape(1, -1)
        pred_warning = predictions[:, warning_label_mask].any(axis=1)
        metrics = binary_metrics(true_warning, pred_warning)
        if metrics["recall"] >= recall_floor:
            feasible.append(
                (
                    (
                        metrics["f1"],
                        metrics["precision"],
                        -abs(float(delta)),
                        metrics["recall"],
                    ),
                    float(delta),
                    metrics,
                    adjusted,
                )
            )
        fallback.append(
            (
                (metrics["f1"], metrics["recall"], metrics["precision"]),
                float(delta),
                metrics,
                adjusted,
            )
        )
    chosen = max(feasible, key=lambda item: item[0]) if feasible else max(fallback, key=lambda item: item[0])
    thresholds = chosen[3]
    return thresholds, {
        "per_label_before_warning_adjustment": label_choices,
        "warning_threshold_delta": chosen[1],
        "warning_metrics_after_adjustment": chosen[2],
        "warning_recall_floor": recall_floor,
    }


def fit_naive_bayes(
    x_train: np.ndarray, y_train: np.ndarray, alpha: float
) -> tuple[np.ndarray, np.ndarray]:
    n_features = x_train.shape[1]
    weights = np.zeros((n_features, y_train.shape[1]), dtype=np.float32)
    bias = np.zeros(y_train.shape[1], dtype=np.float32)
    for label_index in range(y_train.shape[1]):
        positive_mask = y_train[:, label_index] > 0.5
        negative_mask = ~positive_mask
        positive_feature_sum = x_train[positive_mask].sum(axis=0) + alpha
        negative_feature_sum = x_train[negative_mask].sum(axis=0) + alpha
        positive_distribution = positive_feature_sum / positive_feature_sum.sum()
        negative_distribution = negative_feature_sum / negative_feature_sum.sum()
        weights[:, label_index] = np.log(positive_distribution / negative_distribution)
        positive_prior = (positive_mask.sum() + alpha) / (len(y_train) + 2 * alpha)
        bias[label_index] = math.log(positive_prior / (1.0 - positive_prior))
    return weights, bias


def rule_predictions(texts: list[str], labels: list[str]) -> np.ndarray:
    matrix = np.zeros((len(texts), len(labels)), dtype=np.float32)
    for row_index, text in enumerate(texts):
        for label_index, label in enumerate(labels):
            if any(keyword in text for keyword in RULE_KEYWORDS[label]):
                matrix[row_index, label_index] = 1.0
    return matrix


def taxonomy_guard_predictions(texts: list[str], labels: list[str]) -> np.ndarray:
    """Add high-confidence taxonomy labels unless the utterance negates them."""
    matrix = np.zeros((len(texts), len(labels)), dtype=np.float32)
    for row_index, text in enumerate(texts):
        if any(cue in text for cue in NEGATION_CUES):
            continue
        for label_index, label in enumerate(labels):
            if any(keyword in text for keyword in RULE_KEYWORDS[label]):
                matrix[row_index, label_index] = 1.0
    return matrix


def taxonomy_negation_veto_predictions(texts: list[str], labels: list[str]) -> np.ndarray:
    """Veto a core label when its own indicator is explicitly negated or hypothetical."""
    matrix = np.zeros((len(texts), len(labels)), dtype=bool)
    for row_index, text in enumerate(texts):
        if not any(cue in text for cue in NEGATION_CUES):
            continue
        for label_index, label in enumerate(labels):
            if label == LABEL_MILD:
                continue
            if any(keyword in text for keyword in RULE_KEYWORDS[label]):
                matrix[row_index, label_index] = True
    return matrix


def apply_operational_policy(
    probabilities: np.ndarray,
    thresholds: np.ndarray,
    texts: list[str],
    labels: list[str],
    core_confidence_floor: float,
) -> tuple[np.ndarray, np.ndarray, np.ndarray, np.ndarray, np.ndarray, np.ndarray]:
    """Apply the auditable confidence gate, negation veto, and taxonomy guard."""
    raw_core = probabilities >= thresholds.reshape(1, -1)
    confidence_gated_core = np.logical_and(raw_core, probabilities >= core_confidence_floor)
    negation_veto = taxonomy_negation_veto_predictions(texts, labels)
    retained_core = np.logical_and(confidence_gated_core, ~negation_veto)
    guard = taxonomy_guard_predictions(texts, labels).astype(bool)
    operational = np.logical_or(retained_core, guard)
    return raw_core, confidence_gated_core, retained_core, negation_veto, guard, operational


def selection_score(metrics: dict[str, Any], config: dict[str, Any]) -> float:
    weights = config["model_selection"]
    return float(
        weights["warning_f1_weight"] * metrics["warning"]["f1"]
        + weights["macro_f1_weight"] * metrics["macro"]["f1"]
        + weights["exact_match_weight"] * metrics["exact_match_accuracy"]
        + weights["warning_recall_weight"] * metrics["warning"]["recall"]
    )


def top_weight_features(
    features: list[str], weights: np.ndarray, labels: list[str], top_n: int = 20
) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for label_index, label in enumerate(labels):
        column = weights[:, label_index]
        positive_indices = np.argsort(column)[-top_n:][::-1]
        negative_indices = np.argsort(column)[:top_n]
        result[label] = {
            "top_positive": [
                {"feature": features[index], "weight": float(column[index])}
                for index in positive_indices
            ],
            "top_negative": [
                {"feature": features[index], "weight": float(column[index])}
                for index in negative_indices
            ],
        }
    return result


def analyze_errors(
    records: list[dict[str, Any]],
    y_true: np.ndarray,
    y_pred: np.ndarray,
    probabilities: np.ndarray,
    labels: list[str],
    warning_label_mask: np.ndarray,
) -> dict[str, Any]:
    errors: list[dict[str, Any]] = []
    category_counts: Counter[str] = Counter()
    focus_counts: Counter[str] = Counter()
    true_warning = (y_true[:, warning_label_mask] > 0).any(axis=1)
    pred_warning = (y_pred[:, warning_label_mask] > 0).any(axis=1)
    for index, row in enumerate(records):
        if np.array_equal(y_true[index], y_pred[index]):
            continue
        if true_warning[index] and not pred_warning[index]:
            category = "warning_false_negative"
        elif not true_warning[index] and pred_warning[index]:
            category = "warning_false_positive"
        else:
            missed = np.logical_and(y_true[index] > 0.5, y_pred[index] < 0.5)
            extra = np.logical_and(y_true[index] < 0.5, y_pred[index] > 0.5)
            if missed.any() and extra.any():
                category = "label_miss_and_extra"
            elif missed.any():
                category = "label_miss_without_warning_change"
            else:
                category = "label_extra_without_warning_change"
        category_counts[category] += 1
        focus_counts[row["focus_label"]] += 1
        top_indices = np.argsort(probabilities[index])[-3:][::-1]
        errors.append(
            {
                "sample_id": row["sample_id"],
                "category": category,
                "focus_label": row["focus_label"],
                "scenario_kind": row["scenario_kind"],
                "business_line": row["business_line"],
                "source_channel": row["source_channel"],
                "text": row["text"],
                "true_labels": [labels[i] for i in np.where(y_true[index] > 0.5)[0]],
                "predicted_labels": [labels[i] for i in np.where(y_pred[index] > 0.5)[0]],
                "true_warning": bool(true_warning[index]),
                "predicted_warning": bool(pred_warning[index]),
                "top_probabilities": [
                    {"label": labels[i], "probability": float(probabilities[index, i])}
                    for i in top_indices
                ],
            }
        )
    errors.sort(key=lambda item: (item["category"], item["sample_id"]))
    return {
        "total_exact_match_errors": len(errors),
        "category_counts": dict(category_counts),
        "focus_label_counts": dict(focus_counts),
        "sample_errors": errors[:60],
        "all_error_sample_ids": [item["sample_id"] for item in errors],
    }


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        Path("C:/Windows/Fonts/msyhbd.ttc" if bold else "C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    ]
    for candidate in candidates:
        if candidate.exists():
            return ImageFont.truetype(str(candidate), size=size)
    return ImageFont.load_default()


COLORS = {
    "navy": "#0B2545",
    "blue": "#2E74B5",
    "light_blue": "#DCEAF7",
    "gold": "#D49A22",
    "red": "#A33A3A",
    "green": "#2F7D5B",
    "gray": "#6B7280",
    "light_gray": "#EEF1F5",
    "ink": "#172033",
    "white": "#FFFFFF",
}


def new_canvas(title: str, subtitle: str = "") -> tuple[Image.Image, ImageDraw.ImageDraw]:
    image = Image.new("RGB", (1600, 900), COLORS["white"])
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, 1600, 18), fill=COLORS["blue"])
    draw.text((90, 52), title, font=load_font(46, True), fill=COLORS["navy"])
    if subtitle:
        draw.text((92, 118), subtitle, font=load_font(24), fill=COLORS["gray"])
    return image, draw


def save_data_funnel(path: Path, funnel: dict[str, int]) -> None:
    labels = [
        ("原始候选", funnel["raw_candidates"]),
        ("复核资格通过", funnel["reviewed_eligible"]),
        ("质量与标签契约通过", funnel["quality_and_schema_pass"]),
        ("全局去重后定稿", funnel["deduplicated_final"]),
    ]
    image, draw = new_canvas("合成数据收集与筛选漏斗", "每一步均由脚本按固定口径实际执行")
    max_value = max(value for _, value in labels)
    for index, (label, value) in enumerate(labels):
        y = 220 + index * 145
        width = int(1080 * value / max_value)
        draw.rounded_rectangle((340, y, 340 + width, y + 76), radius=18, fill=COLORS["blue"])
        draw.text((90, y + 18), label, font=load_font(26, True), fill=COLORS["ink"])
        draw.text((360 + width, y + 18), f"{value:,}", font=load_font(28, True), fill=COLORS["navy"])
        if index > 0:
            retention = value / labels[index - 1][1]
            draw.text((340, y - 34), f"阶段保留率 {retention:.1%}", font=load_font(20), fill=COLORS["gray"])
    image.save(path)


def save_class_distribution(path: Path, counts: dict[str, dict[str, int]], labels: list[str]) -> None:
    image, draw = new_canvas(
        "标签分布与固定切分",
        "主评估集覆盖既有语义模板；Stress 仅含完全留出的表达模板",
    )
    left, top, chart_width, row_height = 410, 190, 1050, 58
    split_order = ["train", "validation", "test", "stress"]
    colors = {
        "train": COLORS["blue"],
        "validation": COLORS["gold"],
        "test": COLORS["green"],
        "stress": COLORS["red"],
    }
    max_total = max(sum(counts[split][label] for split in split_order) for label in labels)
    for row_index, label in enumerate(labels):
        y = top + row_index * row_height
        draw.text((70, y + 10), SHORT_LABELS[label], font=load_font(21), fill=COLORS["ink"])
        x = left
        for split in split_order:
            value = counts[split][label]
            width = int(chart_width * value / max_total)
            draw.rectangle((x, y + 8, x + width, y + 36), fill=colors[split])
            if width > 35:
                draw.text((x + 8, y + 9), str(value), font=load_font(17, True), fill=COLORS["white"])
            x += width
    legend_x = 810
    for index, split in enumerate(split_order):
        x = legend_x + index * 180
        draw.rectangle((x, 126, x + 24, 150), fill=colors[split])
        draw.text((x + 32, 124), split, font=load_font(18), fill=COLORS["gray"])
    image.save(path)


def line_points(values: list[float], box: tuple[int, int, int, int], y_min: float, y_max: float) -> list[tuple[int, int]]:
    left, top, right, bottom = box
    if len(values) == 1:
        return [(left, int((top + bottom) / 2))]
    points: list[tuple[int, int]] = []
    for index, value in enumerate(values):
        x = left + int((right - left) * index / (len(values) - 1))
        ratio = (value - y_min) / max(y_max - y_min, 1e-9)
        y = bottom - int((bottom - top) * ratio)
        points.append((x, y))
    return points


def save_training_curve(path: Path, logs: list[dict[str, Any]], best_epoch: int) -> None:
    image, draw = new_canvas("逻辑回归真实训练过程", f"最佳权重来自第 {best_epoch} 个 Epoch；早停以验证损失为准")
    left_box = (110, 230, 760, 760)
    right_box = (890, 230, 1540, 760)
    for box, title in [(left_box, "加权交叉熵"), (right_box, "验证集 F1")]:
        left, top, right, bottom = box
        draw.rectangle(box, outline=COLORS["light_gray"], width=3)
        draw.text((left, top - 48), title, font=load_font(26, True), fill=COLORS["ink"])
        for tick in range(6):
            y = top + int((bottom - top) * tick / 5)
            draw.line((left, y, right, y), fill=COLORS["light_gray"], width=1)
    train_loss = [row["train_loss"] for row in logs]
    val_loss = [row["validation_loss"] for row in logs]
    y_min = min(train_loss + val_loss) * 0.95
    y_max = max(train_loss + val_loss) * 1.05
    draw.line(line_points(train_loss, left_box, y_min, y_max), fill=COLORS["blue"], width=5)
    draw.line(line_points(val_loss, left_box, y_min, y_max), fill=COLORS["gold"], width=5)
    macro = [row["validation_macro_f1"] for row in logs]
    warning = [row["validation_warning_f1"] for row in logs]
    right_min = max(0.0, min(macro + warning) - 0.08)
    draw.line(line_points(macro, right_box, right_min, 1.0), fill=COLORS["green"], width=5)
    draw.line(line_points(warning, right_box, right_min, 1.0), fill=COLORS["red"], width=5)
    legend = [
        ("训练损失", COLORS["blue"], 120),
        ("验证损失", COLORS["gold"], 300),
        ("验证 Macro-F1", COLORS["green"], 910),
        ("验证预警 F1", COLORS["red"], 1180),
    ]
    for text_value, color, x in legend:
        draw.line((x, 810, x + 40, 810), fill=color, width=6)
        draw.text((x + 50, 795), text_value, font=load_font(19), fill=COLORS["gray"])
    image.save(path)


def save_candidate_comparison(path: Path, candidates: dict[str, dict[str, Any]]) -> None:
    image, draw = new_canvas("候选模型验证集比较", "模型选择不读取最终测试集")
    names = list(candidates)
    chart_left, chart_top, chart_bottom = 180, 230, 760
    group_width = 1200 / max(len(names), 1)
    for index, name in enumerate(names):
        metrics = candidates[name]["validation_metrics"]
        x_center = chart_left + group_width * (index + 0.5)
        values = [metrics["warning"]["f1"], metrics["macro"]["f1"]]
        for bar_index, (value, color) in enumerate(zip(values, [COLORS["blue"], COLORS["gold"]])):
            width = 48
            x0 = int(x_center - 54 + bar_index * 66)
            y0 = int(chart_bottom - value * 480)
            draw.rectangle((x0, y0, x0 + width, chart_bottom), fill=color)
            draw.text((x0 - 4, y0 - 30), f"{value:.3f}", font=load_font(17, True), fill=COLORS["ink"])
        display = name.replace("logistic_regression/", "LR ")
        draw.text((int(x_center - 70), chart_bottom + 18), display, font=load_font(19), fill=COLORS["gray"])
    for tick in range(6):
        value = tick / 5
        y = int(chart_bottom - value * 480)
        draw.line((chart_left, y, 1500, y), fill=COLORS["light_gray"], width=1)
        draw.text((115, y - 12), f"{value:.1f}", font=load_font(17), fill=COLORS["gray"])
    draw.rectangle((1050, 126, 1076, 152), fill=COLORS["blue"])
    draw.text((1085, 124), "预警 F1", font=load_font(19), fill=COLORS["gray"])
    draw.rectangle((1240, 126, 1266, 152), fill=COLORS["gold"])
    draw.text((1275, 124), "Macro-F1", font=load_font(19), fill=COLORS["gray"])
    image.save(path)


def save_confusion_matrix(
    path: Path, warning_metrics: dict[str, Any], scope_name: str = "最终测试集"
) -> None:
    image, draw = new_canvas(
        f"{scope_name}预警混淆矩阵", "由预测标签集合按 EVOSkill 规则确定性派生"
    )
    matrix = [
        [warning_metrics["tn"], warning_metrics["fp"]],
        [warning_metrics["fn"], warning_metrics["tp"]],
    ]
    max_value = max(max(row) for row in matrix) or 1
    left, top, cell = 500, 220, 260
    for row in range(2):
        for column in range(2):
            value = matrix[row][column]
            ratio = value / max_value
            base = (46, 116, 181) if row == column else (163, 58, 58)
            fill = tuple(int(245 - (245 - channel) * (0.25 + 0.75 * ratio)) for channel in base)
            x0, y0 = left + column * cell, top + row * cell
            draw.rectangle((x0, y0, x0 + cell, y0 + cell), fill=fill, outline=COLORS["white"], width=5)
            draw.text((x0 + 105, y0 + 86), str(value), font=load_font(54, True), fill=COLORS["white"])
    draw.text((540, 760), "预测不预警", font=load_font(24, True), fill=COLORS["ink"])
    draw.text((805, 760), "预测预警", font=load_font(24, True), fill=COLORS["ink"])
    draw.text((260, 330), "真实不预警", font=load_font(24, True), fill=COLORS["ink"])
    draw.text((285, 590), "真实预警", font=load_font(24, True), fill=COLORS["ink"])
    draw.text((1180, 290), f"Precision  {warning_metrics['precision']:.2%}", font=load_font(25, True), fill=COLORS["navy"])
    draw.text((1180, 360), f"Recall       {warning_metrics['recall']:.2%}", font=load_font(25, True), fill=COLORS["navy"])
    draw.text((1180, 430), f"F1           {warning_metrics['f1']:.2%}", font=load_font(25, True), fill=COLORS["navy"])
    draw.text((1180, 500), f"Accuracy  {warning_metrics['accuracy']:.2%}", font=load_font(25, True), fill=COLORS["navy"])
    image.save(path)


def save_top_features(path: Path, feature_weights: dict[str, Any]) -> None:
    selected_labels = [LABEL_URGE, LABEL_A3, LABEL_SAFETY, LABEL_TIED_PRICE]
    image, draw = new_canvas("部分标签的高权重字符特征", "系数来自最终选定模型；仅用于解释，不作为人工规则")
    positions = [(90, 210), (820, 210), (90, 520), (820, 520)]
    for label, (x, y) in zip(selected_labels, positions):
        draw.text((x, y), SHORT_LABELS[label], font=load_font(27, True), fill=COLORS["navy"])
        features = feature_weights[label]["top_positive"][:7]
        for index, item in enumerate(features):
            yy = y + 56 + index * 34
            draw.text((x + 8, yy), f"{item['feature']}", font=load_font(20), fill=COLORS["ink"])
            bar_width = int(min(420, max(12, abs(item["weight"]) * 70)))
            draw.rectangle((x + 145, yy + 4, x + 145 + bar_width, yy + 23), fill=COLORS["blue"])
            draw.text((x + 575, yy), f"{item['weight']:.3f}", font=load_font(18), fill=COLORS["gray"])
    image.save(path)


def save_error_breakdown(
    path: Path, error_analysis: dict[str, Any], scope_name: str = "最终测试集"
) -> None:
    image, draw = new_canvas(
        f"{scope_name}误差分型", "以标签完全匹配差异为入口，单独标识预警层 FN / FP"
    )
    categories = error_analysis["category_counts"] or {"无错误": 0}
    aliases = {
        "warning_false_negative": "预警漏报",
        "warning_false_positive": "预警误报",
        "label_miss_and_extra": "标签漏召+误报",
        "label_miss_without_warning_change": "标签漏召（预警不变）",
        "label_extra_without_warning_change": "标签误报（预警不变）",
        "无错误": "无可分型错误",
    }
    max_value = max(categories.values()) if categories else 1
    max_value = max(max_value, 1)
    for index, (category, value) in enumerate(sorted(categories.items(), key=lambda item: -item[1])):
        y = 220 + index * 105
        width = int(960 * value / max_value)
        color = COLORS["red"] if "warning" in category else COLORS["gold"]
        draw.text((100, y + 13), aliases.get(category, category), font=load_font(24), fill=COLORS["ink"])
        draw.rounded_rectangle((510, y, 510 + max(width, 4), y + 55), radius=12, fill=color)
        draw.text((535 + max(width, 4), y + 10), str(value), font=load_font(24, True), fill=COLORS["navy"])
    draw.text((105, 800), f"标签完全匹配错误总数：{error_analysis['total_exact_match_errors']}", font=load_font(25, True), fill=COLORS["gray"])
    image.save(path)


def main() -> None:
    args = parse_args()
    config_path = args.config.resolve()
    output_dir = args.output_dir.resolve()
    data_dir = output_dir / "data"
    artifact_dir = output_dir / "artifacts"
    figure_dir = output_dir / "figures"
    for directory in [data_dir, artifact_dir, figure_dir]:
        directory.mkdir(parents=True, exist_ok=True)
    config = json.loads(config_path.read_text(encoding="utf-8"))
    labels = list(config["labels"])
    expected_labels = list(POSITIVE_TEMPLATES) + [LABEL_MILD]
    if labels != expected_labels:
        raise ValueError("config.json labels must match the implemented ordered label contract")
    warning_label_mask = np.array(
        [label not in set(config["non_warning_labels"]) for label in labels], dtype=bool
    )

    experiment_started = time.perf_counter()
    raw_records = generate_raw_records(config)
    selected_records, collection_manifest = select_records(raw_records, config)
    write_jsonl(data_dir / "raw_candidates.jsonl", raw_records)
    write_jsonl(data_dir / "synthetic_warning_dataset.jsonl", selected_records)
    write_json(artifact_dir / "collection_manifest.json", collection_manifest)

    split_records = {
        split_name: [row for row in selected_records if row["split"] == split_name]
        for split_name in ["train", "validation", "test", "stress"]
    }
    if any(not rows for rows in split_records.values()):
        raise RuntimeError("Every split must contain records")

    train_texts = [row["text"] for row in split_records["train"]]
    validation_texts = [row["text"] for row in split_records["validation"]]
    test_texts = [row["text"] for row in split_records["test"]]
    stress_texts = [row["text"] for row in split_records["stress"]]
    features, idf = fit_vectorizer(train_texts, config)
    x_train = transform_texts(train_texts, features, idf, config)
    x_validation = transform_texts(validation_texts, features, idf, config)
    x_test = transform_texts(test_texts, features, idf, config)
    x_stress = transform_texts(stress_texts, features, idf, config)
    y_train = target_matrix(split_records["train"], labels)
    y_validation = target_matrix(split_records["validation"], labels)
    y_test = target_matrix(split_records["test"], labels)
    y_stress = target_matrix(split_records["stress"], labels)

    candidate_results: dict[str, dict[str, Any]] = {}
    candidate_states: dict[str, dict[str, Any]] = {}

    rule_pred = rule_predictions(validation_texts, labels)
    rule_metrics = evaluate_predictions(y_validation, rule_pred, labels, warning_label_mask)
    candidate_results["keyword_rule_baseline"] = {
        "family": "keyword_rule_baseline",
        "validation_metrics": rule_metrics,
        "selection_score": selection_score(rule_metrics, config),
        "trainable": False,
    }

    nb_alpha = float(config["training"]["naive_bayes_alpha"])
    nb_weights, nb_bias = fit_naive_bayes(x_train, y_train, nb_alpha)
    nb_validation_prob = sigmoid(x_validation @ nb_weights + nb_bias)
    nb_thresholds, nb_threshold_info = tune_thresholds(
        y_validation,
        nb_validation_prob,
        labels,
        warning_label_mask,
        config["training"],
    )
    nb_validation_pred = (nb_validation_prob >= nb_thresholds.reshape(1, -1)).astype(np.float32)
    nb_metrics = evaluate_predictions(y_validation, nb_validation_pred, labels, warning_label_mask)
    candidate_results["multinomial_naive_bayes"] = {
        "family": "multinomial_naive_bayes",
        "validation_metrics": nb_metrics,
        "selection_score": selection_score(nb_metrics, config),
        "trainable": True,
        "hyperparameters": {"alpha": nb_alpha},
        "threshold_tuning": nb_threshold_info,
    }
    candidate_states["multinomial_naive_bayes"] = {
        "weights": nb_weights,
        "bias": nb_bias,
        "thresholds": nb_thresholds,
        "positive_weights": np.ones(len(labels), dtype=np.float32),
        "best_epoch": None,
        "logs": [],
    }

    all_training_logs: list[dict[str, Any]] = []
    for candidate_index, candidate_cfg in enumerate(config["training"]["logistic_candidates"]):
        name = str(candidate_cfg["name"])
        result = train_logistic(
            name,
            x_train,
            y_train,
            x_validation,
            y_validation,
            labels,
            warning_label_mask,
            config["training"],
            candidate_cfg,
            int(config["random_seed"]) + 101 * candidate_index,
        )
        validation_prob = sigmoid(x_validation @ result["weights"] + result["bias"])
        thresholds, threshold_info = tune_thresholds(
            y_validation,
            validation_prob,
            labels,
            warning_label_mask,
            config["training"],
        )
        validation_pred = (validation_prob >= thresholds.reshape(1, -1)).astype(np.float32)
        metrics = evaluate_predictions(y_validation, validation_pred, labels, warning_label_mask)
        candidate_name = f"logistic_regression/{name}"
        candidate_results[candidate_name] = {
            "family": "one_vs_rest_logistic_regression",
            "validation_metrics": metrics,
            "selection_score": selection_score(metrics, config),
            "trainable": True,
            "best_epoch": result["best_epoch"],
            "elapsed_seconds": result["elapsed_seconds"],
            "hyperparameters": result["hyperparameters"],
            "threshold_tuning": threshold_info,
        }
        candidate_states[candidate_name] = {
            "weights": result["weights"],
            "bias": result["bias"],
            "thresholds": thresholds,
            "positive_weights": result["positive_weights"],
            "best_epoch": result["best_epoch"],
            "logs": result["logs"],
        }
        all_training_logs.extend(result["logs"])

    minimum_recall = float(config["model_selection"]["minimum_warning_recall"])
    eligible_models = [
        name
        for name, result in candidate_results.items()
        if result["trainable"]
        and result["validation_metrics"]["warning"]["recall"] >= minimum_recall
    ]
    if not eligible_models:
        eligible_models = [name for name, result in candidate_results.items() if result["trainable"]]
    best_selection_score = max(candidate_results[name]["selection_score"] for name in eligible_models)
    near_tie_margin = float(config["model_selection"].get("near_tie_margin", 0.0))
    near_tied_models = [
        name
        for name in eligible_models
        if best_selection_score - candidate_results[name]["selection_score"] <= near_tie_margin
    ]
    selected_name = max(
        near_tied_models,
        key=lambda name: (
            name.startswith("logistic_regression"),
            candidate_results[name]["selection_score"],
        ),
    )
    selected_state = candidate_states[selected_name]
    core_confidence_floor = float(config["operational_policy"]["core_confidence_floor"])
    veto_version = str(config["operational_policy"]["negation_veto_version"])
    guard_version = str(config["operational_policy"]["taxonomy_guard_version"])
    operational_model_name = (
        f"hybrid/{selected_name}+confidence_gate_{core_confidence_floor:.2f}"
        f"+negation_veto_{veto_version}"
        f"+taxonomy_guard_{guard_version}"
    )
    selected_validation_probabilities = sigmoid(
        x_validation @ selected_state["weights"] + selected_state["bias"]
    )
    (
        core_validation_predictions,
        confidence_gated_validation_predictions,
        gated_validation_predictions,
        validation_negation_veto,
        validation_guard_predictions,
        operational_validation_predictions,
    ) = apply_operational_policy(
        selected_validation_probabilities,
        selected_state["thresholds"],
        validation_texts,
        labels,
        core_confidence_floor,
    )
    operational_validation_metrics = evaluate_predictions(
        y_validation,
        operational_validation_predictions,
        labels,
        warning_label_mask,
    )
    selected_probabilities = sigmoid(x_test @ selected_state["weights"] + selected_state["bias"])
    (
        core_test_predictions,
        confidence_gated_test_predictions,
        gated_test_predictions,
        test_negation_veto,
        test_guard_predictions,
        selected_predictions,
    ) = apply_operational_policy(
        selected_probabilities,
        selected_state["thresholds"],
        test_texts,
        labels,
        core_confidence_floor,
    )
    core_test_metrics = evaluate_predictions(
        y_test, core_test_predictions, labels, warning_label_mask
    )
    test_metrics = evaluate_predictions(y_test, selected_predictions, labels, warning_label_mask)
    test_error_analysis = analyze_errors(
        split_records["test"],
        y_test,
        selected_predictions,
        selected_probabilities,
        labels,
        warning_label_mask,
    )
    stress_probabilities = sigmoid(x_stress @ selected_state["weights"] + selected_state["bias"])
    (
        core_stress_predictions,
        confidence_gated_stress_predictions,
        gated_stress_predictions,
        stress_negation_veto,
        stress_guard_predictions,
        stress_predictions,
    ) = apply_operational_policy(
        stress_probabilities,
        selected_state["thresholds"],
        stress_texts,
        labels,
        core_confidence_floor,
    )
    core_stress_metrics = evaluate_predictions(
        y_stress, core_stress_predictions, labels, warning_label_mask
    )
    stress_metrics = evaluate_predictions(
        y_stress, stress_predictions, labels, warning_label_mask
    )
    stress_core_error_analysis = analyze_errors(
        split_records["stress"],
        y_stress,
        core_stress_predictions,
        stress_probabilities,
        labels,
        warning_label_mask,
    )
    stress_error_analysis = analyze_errors(
        split_records["stress"],
        y_stress,
        stress_predictions,
        stress_probabilities,
        labels,
        warning_label_mask,
    )

    weights_for_export = selected_state["weights"]
    feature_weight_summary = top_weight_features(features, weights_for_export, labels)
    model_weights_payload: dict[str, Any] = {
        "experiment_id": config["experiment_id"],
        "selected_core_model": selected_name,
        "operational_model": operational_model_name,
        "operational_policy": {
            "core_confidence_floor": core_confidence_floor,
            "confidence_gate_behavior": "retain a threshold hit only when probability also meets the global floor",
            "negation_veto_version": veto_version,
            "negation_veto_behavior": "remove a core label when its own taxonomy indicator appears with an explicit negation or hypothetical cue",
            "status": config["operational_policy"]["status"],
        },
        "taxonomy_guard": {
            "version": guard_version,
            "behavior": "add label on curated indicator unless an explicit negation cue is present",
            "keywords": {label: list(values) for label, values in RULE_KEYWORDS.items()},
            "negation_cues": list(NEGATION_CUES),
        },
        "feature_count": len(features),
        "label_count": len(labels),
        "full_weight_matrix_shape": list(weights_for_export.shape),
        "full_weights_file": "model_bundle.npz",
        "labels": {},
    }
    for label_index, label in enumerate(labels):
        model_weights_payload["labels"][label] = {
            "positive_class_weight": float(selected_state["positive_weights"][label_index]),
            "bias": float(selected_state["bias"][label_index]),
            "decision_threshold": float(selected_state["thresholds"][label_index]),
            "l1_norm": float(np.abs(weights_for_export[:, label_index]).sum()),
            "l2_norm": float(np.linalg.norm(weights_for_export[:, label_index])),
            **feature_weight_summary[label],
        }

    np.savez_compressed(
        artifact_dir / "model_bundle.npz",
        selected_core_model=np.asarray([selected_name]),
        operational_model=np.asarray([operational_model_name]),
        features=np.asarray(features),
        idf=idf,
        weights=weights_for_export,
        bias=selected_state["bias"],
        thresholds=selected_state["thresholds"],
        positive_class_weights=selected_state["positive_weights"],
        core_confidence_floor=np.asarray([core_confidence_floor], dtype=np.float32),
        labels=np.asarray(labels),
        warning_label_mask=warning_label_mask,
    )
    write_json(artifact_dir / "model_weights.json", model_weights_payload)
    write_jsonl(artifact_dir / "training_log.jsonl", all_training_logs)
    write_json(
        artifact_dir / "error_analysis.json",
        {
            "primary_test": test_error_analysis,
            "held_out_template_stress": stress_error_analysis,
            "held_out_template_stress_core": stress_core_error_analysis,
        },
    )
    write_json(
        artifact_dir / "vectorizer.json",
        {
            "configuration": config["vectorizer"],
            "fit_split": "train_only",
            "feature_count": len(features),
            "features": features,
            "idf": idf,
        },
    )

    metrics_payload = {
        "experiment_id": config["experiment_id"],
        "simulation_only": True,
        "simulation_disclaimer": "指标由本脚本在合成数据上实际训练并计算，不代表线上效果。",
        "dataset": {
            "selected_count": len(selected_records),
            "split_counts": collection_manifest["split_counts"],
            "feature_count": len(features),
            "label_count": len(labels),
            "splits": collection_manifest["split_counts"],
        },
        "candidate_validation": candidate_results,
        "selection": {
            "selected_core_model": selected_name,
            "operational_model": operational_model_name,
            "selection_score": candidate_results[selected_name]["selection_score"],
            "best_candidate_score": best_selection_score,
            "near_tie_margin": near_tie_margin,
            "near_tied_models": near_tied_models,
            "near_tie_preference": "logistic_regression_for_incremental_training_and_calibration",
            "minimum_warning_recall": minimum_recall,
            "selection_uses_test_set": False,
            "operational_validation_metrics": operational_validation_metrics,
            "operational_validation_core_predictions_suppressed": int(
                np.logical_and(core_validation_predictions, ~gated_validation_predictions).sum()
            ),
            "operational_validation_negation_vetoed_labels": int(
                np.logical_and(confidence_gated_validation_predictions, validation_negation_veto).sum()
            ),
            "operational_validation_guard_added_labels": int(
                np.logical_and(
                    validation_guard_predictions,
                    ~gated_validation_predictions,
                ).sum()
            ),
        },
        "test_evaluation": {
            "evaluated_once_after_selection": True,
            "core_model_metrics": core_test_metrics,
            "confidence_gated_core_metrics": evaluate_predictions(
                y_test, confidence_gated_test_predictions, labels, warning_label_mask
            ),
            "policy_filtered_core_metrics": evaluate_predictions(
                y_test, gated_test_predictions, labels, warning_label_mask
            ),
            "core_predictions_suppressed": int(
                np.logical_and(core_test_predictions, ~gated_test_predictions).sum()
            ),
            "negation_vetoed_labels": int(
                np.logical_and(confidence_gated_test_predictions, test_negation_veto).sum()
            ),
            "taxonomy_guard_added_labels": int(
                np.logical_and(test_guard_predictions, ~gated_test_predictions).sum()
            ),
            "metrics": test_metrics,
        },
        "stress_evaluation": {
            "purpose": "held_out_semantic_template_generalization",
            "used_for_selection_or_threshold_tuning": False,
            "evaluation_note": "post-mitigation diagnostic; the earlier core-only failure and marginal false positives motivated the confidence gate and taxonomy guard",
            "core_model_metrics": core_stress_metrics,
            "confidence_gated_core_metrics": evaluate_predictions(
                y_stress, confidence_gated_stress_predictions, labels, warning_label_mask
            ),
            "policy_filtered_core_metrics": evaluate_predictions(
                y_stress, gated_stress_predictions, labels, warning_label_mask
            ),
            "core_predictions_suppressed": int(
                np.logical_and(core_stress_predictions, ~gated_stress_predictions).sum()
            ),
            "negation_vetoed_labels": int(
                np.logical_and(confidence_gated_stress_predictions, stress_negation_veto).sum()
            ),
            "taxonomy_guard_added_labels": int(
                np.logical_and(stress_guard_predictions, ~gated_stress_predictions).sum()
            ),
            "metrics": stress_metrics,
        },
        "elapsed_seconds": time.perf_counter() - experiment_started,
    }
    write_json(artifact_dir / "metrics.json", metrics_payload)

    save_data_funnel(figure_dir / "data_funnel.png", collection_manifest["funnel"])
    save_class_distribution(
        figure_dir / "class_distribution.png",
        collection_manifest["label_counts_by_split"],
        labels,
    )
    selected_logs = selected_state["logs"]
    if not selected_logs:
        logistic_names = [name for name in candidate_states if name.startswith("logistic_regression/")]
        best_logistic_name = max(logistic_names, key=lambda name: candidate_results[name]["selection_score"])
        selected_logs = candidate_states[best_logistic_name]["logs"]
        training_curve_epoch = candidate_states[best_logistic_name]["best_epoch"]
    else:
        training_curve_epoch = selected_state["best_epoch"]
    save_training_curve(figure_dir / "training_curve.png", selected_logs, int(training_curve_epoch))
    save_candidate_comparison(figure_dir / "candidate_comparison.png", candidate_results)
    save_confusion_matrix(figure_dir / "warning_confusion_matrix.png", test_metrics["warning"])
    save_confusion_matrix(
        figure_dir / "stress_warning_confusion_matrix.png",
        stress_metrics["warning"],
        "留出模板压力集",
    )
    save_top_features(figure_dir / "top_features.png", feature_weight_summary)
    save_error_breakdown(figure_dir / "error_breakdown.png", test_error_analysis)
    save_error_breakdown(
        figure_dir / "stress_error_breakdown.png",
        stress_error_analysis,
        "留出模板压力集",
    )
    save_error_breakdown(
        figure_dir / "stress_core_error_breakdown.png",
        stress_core_error_analysis,
        "留出模板压力集·纯核心",
    )

    summary_lines = [
        f"# {config['project_name']} — 实验卡",
        "",
        "> 仅限合成数据模拟；不代表生产线上效果。",
        "",
        f"- 实验 ID：`{config['experiment_id']}`",
        f"- 最终样本：{len(selected_records):,}",
        f"- 切分：{collection_manifest['split_counts']}",
        f"- 特征数：{len(features):,}",
        f"- 选定统计核心：`{selected_name}`",
        f"- 运行模型：`{operational_model_name}`",
        f"- 测试预警 Precision：{test_metrics['warning']['precision']:.2%}",
        f"- 测试预警 Recall：{test_metrics['warning']['recall']:.2%}",
        f"- 测试预警 F1：{test_metrics['warning']['f1']:.2%}",
        f"- 测试 Macro-F1：{test_metrics['macro']['f1']:.2%}",
        f"- 测试标签完全匹配率：{test_metrics['exact_match_accuracy']:.2%}",
        f"- 留出模板压力集预警 F1：{stress_metrics['warning']['f1']:.2%}",
        f"- 留出模板压力集 Macro-F1：{stress_metrics['macro']['f1']:.2%}",
        "",
        "完整口径见 `metrics.json`、`collection_manifest.json` 和正式 Word 报告。",
    ]
    (artifact_dir / "experiment_card.md").write_text("\n".join(summary_lines) + "\n", encoding="utf-8")

    print(json.dumps(
        {
            "experiment_id": config["experiment_id"],
            "selected_records": len(selected_records),
            "splits": collection_manifest["split_counts"],
            "feature_count": len(features),
            "selected_core_model": selected_name,
            "operational_model": operational_model_name,
            "test_warning": test_metrics["warning"],
            "test_macro_f1": test_metrics["macro"]["f1"],
            "exact_match_accuracy": test_metrics["exact_match_accuracy"],
            "stress_warning": stress_metrics["warning"],
            "stress_core_warning": core_stress_metrics["warning"],
            "stress_macro_f1": stress_metrics["macro"]["f1"],
            "elapsed_seconds": metrics_payload["elapsed_seconds"],
        },
        ensure_ascii=False,
        indent=2,
    ))


if __name__ == "__main__":
    main()
