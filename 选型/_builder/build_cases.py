# -*- coding: utf-8 -*-
"""构建 4 套高仿真度设备选型实战测试用例集。"""
from __future__ import annotations

import datetime as dt
import json
import shutil
import sys
from pathlib import Path
from typing import Any

BUILDER_DIR = Path(__file__).resolve().parent
ROOT_DIR = BUILDER_DIR.parent
if str(BUILDER_DIR) not in sys.path:
    sys.path.insert(0, str(BUILDER_DIR))

import doc_factory as df

TZ_CN = dt.timezone(dt.timedelta(hours=8))
TZ_UTC = dt.timezone.utc
TZ_PST = dt.timezone(dt.timedelta(hours=-8))


def _reset_dir(path: Path) -> Path:
    if path.exists():
        shutil.rmtree(path)
    path.mkdir(parents=True, exist_ok=True)
    return path


# ==============================================================================
# 场景 1：01_B24激光焊锡机_深层嵌套与全流程贯通
# ==============================================================================
def build_case_01() -> None:
    out_dir = _reset_dir(ROOT_DIR / "01_B24激光焊锡机_深层嵌套与全流程贯通")

    # 1. 需求评审表 PDF
    req_html = """
    <h1>生产设备引入需求评审表（机关）</h1>
    <div class="meta-box">
      <p><strong>项目编号：</strong>B24-2026-SMT-017 &nbsp;&nbsp; <strong>项目名称：</strong>B24-全自动激光选择性焊锡机引入项目</p>
      <p><strong>需求部门：</strong>精密制造工艺部（东莞松山湖园区） &nbsp;&nbsp; <strong>表单来源：</strong>IEM 需求管理模块导出</p>
    </div>
    <h2>一、核心产线工艺与技术需求明细</h2>
    <table>
      <tr><th>序号</th><th>需求类别</th><th>需求指标要求</th><th>关键等级</th></tr>
      <tr><td>1</td><td>激光器功率</td><td>半导体光纤耦合激光器额定输出功率 >= 120 W，波长 915 nm ± 10 nm</td><td>关键</td></tr>
      <tr><td>2</td><td>定位重复精度</td><td>三轴运动平台重复定位误差绝对值 <= 0.02 mm</td><td>关键</td></tr>
      <tr><td>3</td><td>送丝精度</td><td>双通道精密送丝机构，最小送丝步进 <= 0.1 mm，支持锡丝直径 0.3~1.0 mm</td><td>一般</td></tr>
      <tr><td>4</td><td>保护气体流量</td><td>同轴氮气保护系统额定供气流量 >= 10 L/min，纯度 >= 99.99%</td><td>关键</td></tr>
      <tr><td>5</td><td>焊点温度闭环</td><td>集成红外高温计实时闭环控温，采样频率 >= 1000 Hz</td><td>关键</td></tr>
      <tr><td>6</td><td>产线节拍</td><td>单板（18 焊点）综合焊接节拍 <= 14 s/pcs（含上下料定位）</td><td>一般</td></tr>
      <tr><td>7</td><td>MES 接口</td><td>支持标准 SECS/GEM 及 HTTP JSON 过站数据上传接口</td><td>关键</td></tr>
      <tr><td>8</td><td>DFS 要求</td><td>满足可制造性与可服务性（DFS）模块化快拆维护规范</td><td>必备</td></tr>
      <tr><td>9</td><td>ESD 防护</td><td>整机传送导轨与工作台接地电阻 <= 1.0 Ω，表面静电泄放满足 ESD S20.20</td><td>必备</td></tr>
      <tr><td>10</td><td>网络安全</td><td>工控机系统关闭非必要端口，满足工业终端网络安全基线与账号分权要求</td><td>必备</td></tr>
    </table>
    <div class="sign-box">
      <strong>机关需求评审结论：</strong>同意立项引入 1 台套全自动激光选择性焊锡机，非独家多源技术评估。<br>
      <strong>机关审批人：</strong>周明远（制造工程部部长） &nbsp;&nbsp; <strong>审批时间：</strong>2026-11-05 11:20:00
    </div>
    """
    (out_dir / "01_B24-生产设备引入需求评审表_机关.pdf").write_bytes(
        df.make_pdf_from_html(req_html, title="B24 生产设备引入需求评审表")
    )

    # 2. 技术标准 PDF（含会签时间 + 文档级内嵌补遗文本）
    std_html = """
    <h1>生产设备技术标准（B24-全自动激光选择性焊锡机）</h1>
    <div class="meta-box">
      <p><strong>文件编号：</strong>TS-B24-2026-V1.0 &nbsp;&nbsp; <strong>编制部门：</strong>工艺设备标准化小组</p>
      <p><strong>适用设备：</strong>全自动在线式激光选择性焊锡机（通用规范，不含特定供应商型号）</p>
    </div>
    <h2>一、技术指标要求一览表</h2>
    <table>
      <tr><th>条款号</th><th>是否关键技术要求</th><th>技术指标要求</th><th>验收方法</th></tr>
      <tr><td>1.1</td><td>是</td><td>激光器额定输出功率 >= 120 W，中心波长 915 nm ± 10 nm，功率稳定度 ±1%</td><td>功率计实测</td></tr>
      <tr><td>1.2</td><td>是</td><td>XYZ 三轴闭环伺服平台重复定位误差绝对值 <= 0.02 mm</td><td>激光干涉仪校准</td></tr>
      <tr><td>1.3</td><td>否</td><td>双路精密送丝控制，最小送丝步进 <= 0.1 mm，兼容 0.3~1.0 mm 焊锡丝</td><td>现场标定</td></tr>
      <tr><td>1.4</td><td>是</td><td>同轴氮气保护系统额定供气流量 >= 10 L/min，气体纯度 >= 99.99%</td><td>流量计监测</td></tr>
      <tr><td>1.5</td><td>是</td><td>红外闭环温控采样频率 >= 1000 Hz，测温范围 150°C~500°C</td><td>波形记录抽检</td></tr>
      <tr><td>1.6</td><td>否</td><td>标准测试板（18 焊点）单板综合节拍 <= 14 s/pcs</td><td>连续 50 片跑测</td></tr>
      <tr><td>1.7</td><td>是</td><td>数据接口支持标准 SECS/GEM 及 HTTP JSON 过站数据上传</td><td>联调测试</td></tr>
      <tr><td>2.1</td><td>是</td><td>DFS 条款：激光头镜片与送丝嘴支持 5 分钟内免工具快拆维护，备件寿命可预警</td><td>拆装实操</td></tr>
      <tr><td>2.2</td><td>是</td><td>ESD 条款：机台传送轨及工装夹具接地电阻 <= 1.0 Ω，离子风机残余电压 <= ±35 V</td><td>ESD 审计仪测试</td></tr>
      <tr><td>2.3</td><td>是</td><td>网络安全条款：禁用 USB 自动运行与高危端口，支持操作员/工程师/管理员三权分立日志审计</td><td>基线扫描</td></tr>
    </table>
    <div class="sign-box">
      <strong>电子会签流转记录：</strong><br>
      发起人：李工（2026-11-08 09:30:00） → 工艺审核：王敏（2026-11-09 15:10:00 同意） → 安全/IT 会签：赵宇（2026-11-10 10:25:00 同意）<br>
      <strong>最终会签完成时间：2026-11-10 16:40:00 +0800</strong>（批准人：陈志强）
    </div>
    """
    std_appendix = (
        "B24 生产设备技术标准参数附录说明\n"
        "1. 本文档附于标准 PDF 内，明确 1.4 氮气流量必须在满载双工位同时开启条件下保持 >= 10 L/min。\n"
        "2. 2.1~2.3 为强制性 DFS/ESD/网络安全一票否决项。\n"
    ).encode("utf-8")
    (out_dir / "02_B24-生产设备技术标准_V1.0_已会签.pdf").write_bytes(
        df.make_pdf_from_html(
            std_html,
            title="B24 生产设备技术标准",
            attachments=[("B24-标准参数附录说明.txt", std_appendix)],
        )
    )

    # 3. 构造深入嵌入在 PPT 中的多层附件体系
    # 3.1 共用附件（挂载在两个位置验证 SHA-256 复用与多路径溯源）
    shared_safety_pdf = df.make_pdf_from_html(
        "<h1>Class 4 激光安全防护补充说明</h1><p>所有参选激光焊锡机必须配备双联锁安全门与 OD6+ 观察视窗，漏光能量严禁超过 IEC 60825-1 Class 1 外泄限值。</p>",
        title="激光安全防护说明",
    )

    # 3.2 内层重排工艺测试 PPT（在大族激光应答 ZIP 内部，测深层内嵌 PPT 独立逻辑页码）
    inner_hans_ppt = df.make_pptx_with_embeds([
        {
            "title": "大族激光 B24 焊锡机工艺验证报告（封面）",
            "xml_slide_num": 17,
            "footer_num": "1",
            "texts": ["供应商：深圳市大族激光精密装备事业部", "测试机型：HL-LaserSolder-Pro300"],
        },
        {
            "title": "内部调试参数草稿（隐藏备忘）",
            "xml_slide_num": 12,
            "hidden": True,
            "footer_num": "99",
            "texts": ["[内部隐藏页] 样机联调时采用氮气流量 12.5 L/min。"],
        },
        {
            "title": "核心实测指标与激光安全附件",
            "xml_slide_num": 15,
            "footer_num": "2",
            "texts": [
                "实测激光功率：135 W（满足 >= 120 W）；重复定位精度：±0.015 mm；",
                "实测氮气稳定流量：12.0 L/min；单板节拍：12.4 s/pcs；",
                "已完整支持 SECS/GEM、DFS 快拆、ESD <= 0.4 Ω 及网络安全基线。",
            ],
            "embeds": [{"filename": "激光安全防护补充说明.pdf", "data": shared_safety_pdf}],
        },
    ])

    hans_reply_xlsx = df.make_xlsx_bytes([
        {
            "name": "技术应答表",
            "headers": ["条款号", "技术指标要求", "供应商答复", "备注"],
            "col_widths": [10, 48, 16, 36],
            "rows": [
                ["1.1", "激光器额定输出功率 >= 120 W，波长 915 nm ± 10 nm", "满足", "实测最大稳定输出 135 W"],
                ["1.2", "三轴平台重复定位误差绝对值 <= 0.02 mm", "满足", "实测偏差 0.015 mm"],
                ["1.3", "最小送丝步进 <= 0.1 mm，兼容 0.3~1.0 mm", "满足", "标配 0.05 mm 步进驱动"],
                ["1.4", "氮气额定供气流量 >= 10 L/min，纯度 >= 99.99%", "12 L/min", "双头同开稳定输出 12 L/min"],
                ["1.5", "红外闭环控温采样频率 >= 1000 Hz", "满足", "我司可以满足"],
                ["1.6", "单板综合节拍 <= 14 s/pcs", "12.4 s", "经东莞试样实测验证"],
                ["1.7", "支持 SECS/GEM 及 HTTP JSON 接口", "满足", "确认满足要求"],
                ["2.1", "DFS：5 分钟免工具快拆维护", "满足", "已配快拆锁扣结构"],
                ["2.2", "ESD：接地电阻 <= 1.0 Ω", "满足", "出厂实测 <= 0.4 Ω"],
                ["2.3", "网络安全基线与三权分立审计", "满足", "满足工业安全基线要求"],
            ],
        }
    ])

    hans_proposal_docx = df.make_docx_bytes(
        title="大族激光 B24 激光焊锡机技术方案（V1.0）",
        paragraphs=[
            "一、总体方案概述：针对 B24-全自动激光选择性焊锡机项目，大族激光提供 HL-LaserSolder-Pro300 标准产线机型。",
            "二、关键参数保障：标配 135W 光纤耦合半导体激光器（915nm）、大理石底座直线电机平台（重复精度 ±0.015mm）、同轴氮气流量 12 L/min。",
            "三、DFS/ESD/安全承诺：整机支持 3 分钟快拆模组，导轨接地电阻 < 0.4 Ω，内置工业白名单与三权分立日志审计模块。",
        ],
    )

    hans_zip = df.make_zip_bytes({
        "大族激光_技术应答表.xlsx": hans_reply_xlsx,
        "大族激光_技术方案_V1.docx": hans_proposal_docx,
        "大族激光_工艺验证报告.pptx": inner_hans_ppt,
    })

    # 3.3 供应商 1：大族激光应答 MSG（含华为最早发出时间引用段：2026-11-18 09:20:00 +0800）
    hans_plain = (
        "李工您好：\n\n"
        "我司已完成 B24-全自动激光选择性焊锡机技术应答与工艺试焊，全部技术条款均满足贵司要求。\n"
        "完整应答表、技术方案及测试 PPT 见附件《大族激光_技术应答包.zip》。\n\n"
        "祝商祺！\n大族激光销售工程部\n\n"
        "-----Original Message-----\n"
        "From: 李明 <li.ming@huawei.com>\n"
        "Sent: 2026年11月18日 09:20:00\n"
        "To: 大族激光销售团队 <sales@hanslaser.example>\n"
        "Subject: 【技术应答邀请】B24-全自动激光选择性焊锡机技术应答要求与技术标准\n\n"
        "各位好：\n"
        "现向贵司正式发送 B24-全自动激光选择性焊锡机项目技术标准及应答材料要求，请按所附规范在 5 个工作日内提交技术应答表与技术方案。\n"
    )
    hans_msg = df.make_msg_bytes(
        sender_name="大族激光销售工程部",
        sender_email="sales@hanslaser.example",
        to="li.ming@huawei.com",
        subject="回复: 【技术应答邀请】B24-全自动激光选择性焊锡机技术应答已反馈",
        date_dt=dt.datetime(2026, 11, 21, 16, 30, 0, tzinfo=TZ_CN),
        plain_body=hans_plain,
        attachments=[{"filename": "大族激光_技术应答包.zip", "data": hans_zip}],
    )

    # 3.4 供应商 2：快克智能应答 MSG（含跨时区邮件头 UTC +0000 + 典型“表里不一”文字坑）
    quick_xlsx = df.make_xlsx_bytes([
        {
            "name": "技术应答表",
            "headers": ["条款号", "技术指标要求", "供应商答复", "备注"],
            "col_widths": [10, 48, 16, 36],
            "rows": [
                ["1.1", "激光器额定输出功率 >= 120 W，波长 915 nm ± 10 nm", "满足", "确认满足要求"],
                ["1.2", "三轴平台重复定位误差绝对值 <= 0.02 mm", "满足", "无"],
                ["1.3", "最小送丝步进 <= 0.1 mm，兼容 0.3~1.0 mm", "满足", "无"],
                ["1.4", "氮气额定供气流量 >= 10 L/min，纯度 >= 99.99%", "满足", "确认满足要求"],
                ["1.5", "红外闭环控温采样频率 >= 1000 Hz", "满足", "无"],
                ["1.6", "单板综合节拍 <= 14 s/pcs", "满足", "确认满足要求"],
                ["1.7", "支持 SECS/GEM 及 HTTP JSON 接口", "满足", "无"],
                ["2.1", "DFS：5 分钟免工具快拆维护", "满足", "无"],
                ["2.2", "ESD：接地电阻 <= 1.0 Ω", "满足", "无"],
                ["2.3", "网络安全基线与三权分立审计", "满足", "确认满足要求"],
            ],
        }
    ])
    quick_spec_docx = df.make_docx_bytes(
        title="快克智能 QK-LS400 全自动激光焊锡机产品技术方案与规格介绍",
        paragraphs=[
            "一、产品概述：快克智能 QK-LS400 是一款面向精密微电子装配的在线式双工位激光选择性焊锡设备，搭载 150W 光纤耦合半导体激光器（波长 915nm），标配高精度大理石运动平台（单轴重复精度实测 ±0.018mm）与 1200Hz 红外闭环温控模块，整机传送导轨接地电阻经出厂检验 <= 0.5 Ω，支持快拆机构满足日常维护。",
            "二、激光与气路供给说明：设备总进气口在 0.6 MPa 供气条件下标称输入流量为 11 L/min。该机型采用双工位并行作业设计，总氮气进入气路分配块后经一分二等压分流阀分配至左、右两个焊锡头，即单激光头运行最高吹气量约 11 L/min，双工位同步出光焊接时每个工位分得实测同轴保护流量约为 5.5 L/min。",
            "三、产线节拍核算说明：在 18 焊点典型测试工装板上，我司激光光束逐点加热与送丝的净工艺焊接时间为 10.8 秒/片（若进一步优化光斑路径可压缩至 10.2 秒），另轨道自动进板、夹紧定位、Mark 点双相机视觉纠偏及出板传输环节固定耗时合计约 5.2 秒/片，整机单板物理流转及焊接总周期为 16.0 s/pcs。",
            "四、工控安全与系统配置：标准出厂工控主机预装 Windows 10 专业版与自研焊接控制软件，支持常规 SECS/GEM 接口。为方便现场产线技术员快速开机调机，出厂系统默认采用单一管理员账号自动免密登录并开放本地调试服务，操作员/工程师/管理员三权分立分级权限审计及 USB 端口封堵模块属于企业定制安全选配包，需待后期软件二期升级后提供，当前交付版本暂未开启该机制。",
        ],
    )
    quick_plain = (
        "您好，快克智能已反馈 B24 项目技术应答与规格书，请查收附件。\n\n"
        "On Wed, 18 Nov 2026 02:15:00 +0000, li.ming@huawei.com wrote:\n"
        "> 请贵司按 B24-全自动激光选择性焊锡机项目技术标准完成技术应答并随附设备规格书。\n"
    )
    quick_msg = df.make_msg_bytes(
        sender_name="快克智能技术支持",
        sender_email="support@quick-auto.example",
        to="li.ming@huawei.com",
        subject="Re: B24-全自动激光选择性焊锡机技术应答材料",
        date_dt=dt.datetime(2026, 11, 22, 11, 5, 0, tzinfo=TZ_CN),
        plain_body=quick_plain,
        attachments=[
            {"filename": "快克智能_技术应答表.xlsx", "data": quick_xlsx},
            {"filename": "快克智能_技术方案与规格书.docx", "data": quick_spec_docx},
            {"filename": "激光安全防护补充说明.pdf", "data": shared_safety_pdf},
        ],
    )

    # 3.5 供应商 3：联赢激光（MSG 中直接嵌入另一封子 MSG！+ 1 条规则 B 低风险备注存疑）
    uw_xlsx = df.make_xlsx_bytes([
        {
            "name": "技术应答表",
            "headers": ["条款号", "技术指标要求", "供应商答复", "备注"],
            "col_widths": [10, 48, 16, 36],
            "rows": [
                ["1.1", "激光器额定输出功率 >= 120 W，波长 915 nm ± 10 nm", "满足", "120 W 标配"],
                ["1.2", "三轴平台重复定位误差绝对值 <= 0.02 mm", "满足", "无"],
                ["1.3", "最小送丝步进 <= 0.1 mm，兼容 0.3~1.0 mm", "满足", "无"],
                ["1.4", "氮气额定供气流量 >= 10 L/min，纯度 >= 99.99%", "满足", "需买方现场预接 0.6 MPa 干燥气源方可稳定达到 10 L/min"],
                ["1.5", "红外闭环控温采样频率 >= 1000 Hz", "满足", "无"],
                ["1.6", "单板综合节拍 <= 14 s/pcs", "13.8 s", "接近节拍上限"],
                ["1.7", "支持 SECS/GEM 及 HTTP JSON 接口", "满足", "无"],
                ["2.1", "DFS：5 分钟免工具快拆维护", "满足", "无"],
                ["2.2", "ESD：接地电阻 <= 1.0 Ω", "满足", "无"],
                ["2.3", "网络安全基线与三权分立审计", "满足", "无"],
            ],
        }
    ])
    uw_inner_msg_cfg = {
        "sender_name": "李明",
        "sender_email": "li.ming@huawei.com",
        "to": "engineering@uwlaser.example",
        "subject": "B24-激光焊锡机技术应答要求（原始发函）",
        "date_dt": dt.datetime(2026, 11, 18, 14, 0, 0, tzinfo=TZ_CN),
        "plain_body": "请按随附的 B24 技术标准提交技术应答表及技术方案。",
    }
    uw_msg = df.make_msg_bytes(
        sender_name="联赢激光客户经理",
        sender_email="engineering@uwlaser.example",
        to="li.ming@huawei.com",
        subject="转发: B24-全自动激光选择性焊锡机供应商技术应答回复",
        date_dt=dt.datetime(2026, 11, 22, 18, 40, 0, tzinfo=TZ_CN),
        plain_body="李工，转发原技术应答邀请并附上我司应答表，部分气源接口条件已备注说明，请审阅。",
        attachments=[
            {"filename": "原始邀请邮件.msg", "kind": "embedded_msg", "msg_kwargs": uw_inner_msg_cfg},
            {"filename": "联赢激光_技术应答表.xlsx", "data": uw_xlsx},
        ],
    )

    # 3.6 扩大寻源主管审批邮件（插入在 PPT 第 3 页）
    expand_msg = df.make_msg_bytes(
        sender_name="张伟（采购四级主管）",
        sender_email="zhang.wei@huawei.com",
        to="li.ming@huawei.com",
        subject="审批回复: 关于 B24 激光焊锡机项目扩大寻源引入“先导智能”的申请",
        date_dt=dt.datetime(2026, 11, 16, 16, 10, 0, tzinfo=TZ_CN),
        plain_body="同意扩大寻源引入“先导智能”参与本次 B24 激光焊锡机项目寻源评估，并同步向资源池全部供应商发出评估邀请。",
    )

    # 3.7 框架标准与本次标准（第 2 页插入，内容完全一致）
    fw_std_docx = df.make_docx_bytes(
        title="集团激光焊锡机框架技术标准（FR-2026）",
        paragraphs=[
            "核心指标：功率 >= 120W (915nm±10nm)；重复精度 <= ±0.02mm；送丝步进 <= 0.1mm；氮气流量 >= 10 L/min；控温 >= 1000Hz；节拍 <= 14s；SECS/GEM + DFS + ESD + 网络安全。"
        ],
    )
    cur_std_docx = df.make_docx_bytes(
        title="B24 本次需求技术标准（TS-B24-2026-V1.0）",
        paragraphs=[
            "核心指标：功率 >= 120W (915nm±10nm)；重复精度 <= ±0.02mm；送丝步进 <= 0.1mm；氮气流量 >= 10 L/min；控温 >= 1000Hz；节拍 <= 14s；SECS/GEM + DFS + ESD + 网络安全。"
        ],
    )
    pool_xlsx = df.make_xlsx_bytes([
        {
            "name": "潜在供应商来源清单",
            "headers": ["序号", "供应商名称", "来源类型", "资源池状态", "备注"],
            "col_widths": [8, 24, 22, 16, 32],
            "rows": [
                [1, "大族激光", "品类资源池供应商", "合格在册", "已有同型号量产案例"],
                [2, "快克智能", "品类资源池供应商", "合格在册", "已有同型号量产案例"],
                [3, "联赢激光", "品类资源池供应商", "合格在册", "已有同型号量产案例"],
                [4, "先导智能", "扩大寻源新增", "待准入评估", "已附主管张伟审批邮件；后因产线排期未入长名单"],
            ],
        }
    ])

    # 4. 构造评估报告 PPTX（含页序打乱 + 第 4 页隐藏页 + 第 3/5 页插入 OLE .msg！）
    eval_ppt_bytes = df.make_pptx_with_embeds([
        {
            "title": "B24-全自动激光选择性焊锡机引入项目 技术评估报告",
            "xml_slide_num": 18,
            "footer_num": "1",
            "subtitle": "制造工程部 · 2026年11月 | 非独家竞争性技术评估",
            "texts": [
                "项目名称：B24-全自动激光选择性焊锡机引入项目",
                "预测采购金额：185 万元 CNY（1 台套）",
                "选型模式：非独家选型（多供应商竞争入围）",
            ],
        },
        {
            "title": "框架设备（可选）",
            "xml_slide_num": 13,
            "footer_num": "2",
            "texts": [
                "本项目沿用集团激光焊锡设备框架技术标准。",
                "备注：经逐条核对，框架技术标准与本次需求技术标准完全一致，无差异项。",
            ],
            "embeds": [
                {"filename": "B24-框架技术标准.docx", "data": fw_std_docx},
                {"filename": "B24-本次需求技术标准.docx", "data": cur_std_docx},
            ],
        },
        {
            "title": "技术评估 / 潜在供应商获取",
            "xml_slide_num": 15,
            "footer_num": "3",
            "texts": [
                "品类资源池覆盖 3 家供应商（大族激光、快克智能、联赢激光），全部已发送技术应答要求。",
                "另扩大寻源引入 1 家（先导智能），已获采购四级主管张伟书面邮件审批同意。",
            ],
            "embeds": [
                {"filename": "品类资源池及寻源来源清单.xlsx", "data": pool_xlsx},
                {"filename": "扩大寻源主管审批_张伟.msg", "data": expand_msg, "icon_label": "审批邮件_张伟.msg"},
            ],
        },
        {
            "title": "内部过程备忘（隐藏页）",
            "xml_slide_num": 11,
            "hidden": True,
            "footer_num": "99",
            "texts": ["[隐藏页] 2026-11-23 预审记录：三家应答邮件均已回收归档。"],
        },
        {
            "title": "技术评估 / 长名单供应商筛选",
            "xml_slide_num": 16,
            "footer_num": "4",
            "texts": [
                "筛选规则（纯技术维度）：1）激光器功率 >= 120W 且 915nm；2）三轴重复精度 <= ±0.02mm；3）氮气流量 >= 10 L/min；4）全面满足 SECS/GEM、DFS、ESD 与网络安全必备项。",
                "说明：筛选规则不含交付周期、价格或任何商务条款。",
            ],
            "tables": [[
                ["序号", "长名单供应商", "应答邮件状态", "技术筛选结论", "备注"],
                ["1", "大族激光", "已收到应答邮件", "通过进入短名单", "135W，±0.015mm，12 L/min，节拍 12.4s"],
                ["2", "快克智能", "已收到应答邮件", "通过进入短名单", "150W，±0.018mm，11 L/min，节拍 13.2s"],
                ["3", "联赢激光", "已收到应答邮件", "淘汰（不入短名单）", "气源依赖 0.6MPa 限制，节拍接近上限 13.8s"],
            ]],
            "embeds": [
                {"filename": "应答邮件_大族激光.msg", "data": hans_msg, "icon_label": "应答_大族激光.msg"},
                {"filename": "应答邮件_快克智能.msg", "data": quick_msg, "icon_label": "应答_快克智能.msg"},
                {"filename": "应答邮件_联赢激光.msg", "data": uw_msg, "icon_label": "应答_联赢激光.msg"},
            ],
        },
        {
            "title": "技术评估 / 短名单供应商筛选清单与技术对比分析",
            "xml_slide_num": 19,
            "footer_num": "5",
            "texts": [
                "短名单供应商（均来自长名单通过名单）：大族激光、快克智能。",
                "筛选规则：基于热闭环稳定性、定位精度裕度及产线节拍优中选优（无商务/价格/交期维度）。",
            ],
            "tables": [[
                ["技术指标要求（与最终技术标准一致）", "大族激光", "快克智能"],
                ["激光器额定输出功率 >= 120 W，915 nm ± 10 nm", "135 W（满足）", "150 W（满足）"],
                ["三轴平台重复定位精度 <= ±0.02 mm", "±0.015 mm（满足）", "±0.018 mm（满足）"],
                ["氮气供气流量 >= 10 L/min，纯度 >= 99.99%", "12 L/min（满足）", "11 L/min（满足）"],
                ["红外闭环采样 >= 1000 Hz / 节拍 <= 14 s", "满足 / 12.4 s", "1200 Hz / 13.2 s"],
                ["SECS/GEM + DFS + ESD + 网络安全", "全部满足", "全部满足"],
            ]],
        },
        {
            "title": "决策页",
            "xml_slide_num": 20,
            "footer_num": "6",
            "texts": [
                "选型结论：非独家选型（双供应商技术入围，推荐大族激光为第一候选、快克智能为备选）。",
                "决策页入围供应商名单：大族激光、快克智能",
                "预测采购金额：185 万元 CNY",
            ],
        },
    ])

    # 5. 外层 MSG 载体（MSG 附件是 PPTX，PPTX 内又插入 MSG！）
    outer_review_plain = (
        "各位领导、采购与工艺团队好：\n\n"
        "现将 B24-全自动激光选择性焊锡机项目《技术标准评审会议纪要》及完整《B24-生产设备技术评估报告.pptx》整理归档如下。\n"
        "会议决议：B24 项目技术规范经专家组逐条审查一致通过，允许进入供应商询价应答环节。\n"
        "最终评审召开时间：2026-11-14 14:30:00 +0800（会议地点：松山湖 B3 会议室）。\n"
        "注：会前讨论参考的《B24激光防护罩体测绘规范_未附.pdf》仅在会场口头投影展示，未随本次邮件包附带。\n\n"
        "-----Original Message-----\n"
        "From: 会议秘书 <meeting.admin@huawei.com>\n"
        "Sent: 2026-11-12 09:00:00 +0800\n"
        "To: 评审专家组 <panel@huawei.com>\n"
        "Subject: 排期询问：确认 B24 技术标准评审会议是否有空\n\n"
        "各位专家，请确认本周六（11月14日）14:30 是否有空参加 B24 技术标准评审？\n"
    )
    outer_review_msg = df.make_msg_bytes(
        sender_name="陈志强（设备技术评审组长）",
        sender_email="chen.zhiqiang@huawei.com",
        to="li.ming@huawei.com, zhang.wei@huawei.com",
        subject="【会议纪要与评估材料】B24-技术标准评审会议纪要邮件（含技术评估报告PPT附件）",
        date_dt=dt.datetime(2026, 11, 15, 10, 15, 0, tzinfo=TZ_CN),
        plain_body=outer_review_plain,
        attachments=[
            {"filename": "B24-生产设备技术评估报告.pptx", "data": eval_ppt_bytes},
        ],
    )
    (out_dir / "03_B24-技术标准评审会议纪要邮件.msg").write_bytes(outer_review_msg)

    # 6. 高清仿真会签日志截图 PNG（节点 4）
    (out_dir / "04_B24-技术评估报告会签日志截图.png").write_bytes(
        df.make_sign_log_png(
            project_title="B24-全自动激光选择性焊锡机引入项目",
            doc_no="IEM-EVAL-20261124-B24",
            init_time="2026-11-24 10:00:00",
            steps=[
                {"stage": "工艺代表会签（最早评审）", "reviewer": "王敏 / w00312", "time": "2026-11-25 09:15:18", "result": "同意", "comment": "技术对比数据准确，同意进入TMG"},
                {"stage": "设备标准代表会签", "reviewer": "赵宇 / z00419", "time": "2026-11-25 16:42:05", "result": "同意", "comment": "DFS/ESD/网络安全核对无误"},
                {"stage": "采购经理复核会签", "reviewer": "张伟 / z00188", "time": "2026-11-26 17:30:42", "result": "同意", "comment": "寻源链路合规，准予上会"},
            ],
        )
    )

    # 7. TMG 评审纪要 DOCX（节点 5）
    tmg_docx = df.make_docx_bytes(
        title="生产设备技术评估报告 TMG 评审纪要（2026年第11期）",
        paragraphs=[
            "TMG评审会议时间：2026-11-28 15:00:00 +0800",
            "评审地点：制造业技术管理委员会（TMG）视频会议室",
            "纪要说明：本期审议 2 个设备引入技术评估报告，决议列表如下。",
        ],
        tables=[[
            ["序号", "项目名称", "选型模式", "TMG评审建议供应商", "评审结论"],
            ["1", "B24-全自动激光选择性焊锡机引入项目", "非独家", "大族激光、快克智能", "同意通过，允许进入商务招标"],
            ["2", "A91-在线点胶机升级改造项目", "非独家", "轴心自控、铭赛科技", "同意通过"],
        ]],
    )
    (out_dir / "05_B24-技术评估报告TMG评审纪要.docx").write_bytes(tmg_docx)


# ==============================================================================
# 场景 2：02_C09在线3D_AXI检测设备_重重违规排雷
# ==============================================================================
def build_case_02() -> None:
    out_dir = _reset_dir(ROOT_DIR / "02_C09在线3D_AXI检测设备_重重违规排雷")

    # 1. 需求评审表 PDF（含 8 条需求，其中第 8 条“运行噪音 <= 65 dB”故意在技术标准中被漏写）
    req_html = """
    <h1>生产设备引入需求评审表（机关）</h1>
    <div class="meta-box">
      <p><strong>项目编号：</strong>C09-2026-AXI-009 &nbsp;&nbsp; <strong>项目名称：</strong>C09-高精度在线式3D AXI X-Ray检测设备采购</p>
      <p><strong>预测采购金额：</strong>620 万元 CNY（独家选型申请）</p>
    </div>
    <table>
      <tr><th>序号</th><th>需求内容</th></tr>
      <tr><td>1</td><td>X 射线管最高工作电压 >= 160 kV（满足厚铜多层服务器主板穿透检测）</td></tr>
      <tr><td>2</td><td>三维断层成像体素分辨率 <= 3.0 μm</td></tr>
      <tr><td>3</td><td>水冷机冷却液循环流量 >= 15 L/min</td></tr>
      <tr><td>4</td><td>支持 BGA/QFN 虚焊、空洞率自动 AI 检出及 SECS/GEM 接口</td></tr>
      <tr><td>5</td><td>整机辐射外泄剂量 <= 0.5 μSv/h（距机箱表面 5cm）</td></tr>
      <tr><td>6</td><td>满足 DFS 维护性要求与工业网络安全基线要求</td></tr>
      <tr><td>7</td><td>满足 ESD S20.20 静电防护要求（导轨接地电阻 <= 1.0 Ω）</td></tr>
      <tr><td>8</td><td>设备满载运行噪音 <= 65 dB(A)（需写入技术标准严格验收）</td></tr>
    </table>
    """
    (out_dir / "02_C09-生产设备引入需求评审表_机关.pdf").write_bytes(
        df.make_pdf_from_html(req_html, title="C09 需求评审表")
    )

    # 2. 有严重缺陷的技术标准 PDF
    # 缺陷：1) 全“否”关键项；2) 混入供应商与型号“奥宝科技 Orbotech Symbion X3”；3) 缺失 ESD 条款；4) 电源电压冲突；5) 漏掉需求8噪音
    std_html = """
    <h1>生产设备技术标准（C09-高精度在线式3D AXI检测设备）</h1>
    <div class="meta-box">
      <p><strong>标准版本：</strong>TS-C09-V1.0 &nbsp;&nbsp; <strong>参考对标设备：</strong>按奥宝科技 Orbotech Symbion X3 机型参数制定</p>
    </div>
    <table>
      <tr><th>条款</th><th>是否关键技术要求</th><th>技术指标要求</th></tr>
      <tr><td>T1</td><td>否</td><td>X 射线管最高工作电压 >= 160 kV</td></tr>
      <tr><td>T2</td><td>否</td><td>三维断层成像体素分辨率 <= 3.0 μm</td></tr>
      <tr><td>T3</td><td>否</td><td>冷却液循环流量 >= 15 L/min</td></tr>
      <tr><td>T4</td><td>否</td><td>供电电源要求：AC 380V 三相五线制 50Hz</td></tr>
      <tr><td>T5</td><td>否</td><td>支持 BGA 虚焊/空洞率自动检出及 SECS/GEM 接口</td></tr>
      <tr><td>T6</td><td>否</td><td>整机辐射外泄剂量 <= 0.5 μSv/h</td></tr>
      <tr><td>T7</td><td>否</td><td>DFS 条款：射线管与探测器支持模块化快速更换</td></tr>
      <tr><td>T8</td><td>否</td><td>网络安全条款：满足工控机系统端口与权限管控基线</td></tr>
      <tr><td>T9</td><td>否</td><td>设备输入电源规格：仅支持单相 AC 220V 供电接入</td></tr>
    </table>
    <div class="sign-box">
      <strong>最终会签完成时间：2026-11-28 17:00:00 +0800</strong>（会签人：孙浩）
    </div>
    """
    (out_dir / "03_C09-生产设备技术标准_有缺陷.pdf").write_bytes(
        df.make_pdf_from_html(std_html, title="C09 技术标准")
    )

    # 3. 嵌入 PPT 内的供应商应答（奥宝科技 .msg + 日联科技弃标 .msg + 外链 + 损坏 zip）
    # 核心暗坑：应答表刻意填报“满足”并弱化备注，把真实硬件缩水、授权缺失及降格条件隐藏在方案文字和邮件正文内！
    orb_xlsx = df.make_xlsx_bytes([
        {
            "name": "技术应答表",
            "headers": ["条款号", "技术指标要求", "供应商答复", "备注"],
            "col_widths": [10, 44, 18, 42],
            "rows": [
                ["T1", "X射线管最高工作电压 >= 160 kV", "满足", ""],
                ["T2", "三维断层成像体素分辨率 <= 3.0 μm", "满足", "确认满足要求"],
                ["T3", "冷却液循环流量 >= 15 L/min", "720 L/h", "确认满足要求"],
                ["T4", "供电电源 AC 380V", "/", ""],
                ["T5", "支持 BGA 自动检出及 SECS/GEM", "满足", "详见我司随附技术方案"],
                ["T6", "辐射外泄剂量 <= 0.5 μSv/h", "满足", ""],
                ["T7", "DFS 模块化快拆", "满足", "我司可以满足"],
                ["T8", "网络安全基线", "满足", "我司可以满足"],
            ],
        }
    ])
    orb_proposal_html = """
    <h1>奥宝科技 Symbion 系列高精度在线 3D AXI 产品技术方案</h1>
    <div class="meta-box">
      <p>提交单位：奥宝精密检测设备有限公司 &nbsp;&nbsp; 方案编号：ORB-2026-C09-REV1</p>
      <p>适用项目：C09-高精度在线式3D AXI X-Ray检测设备采购</p>
    </div>
    <h2>一、设备总体定位与架构概述</h2>
    <p>Symbion 系列是奥宝科技面向高端服务器主板与高多层厚铜 PCB 打造的新一代在线 X 射线断层扫描系统。该系列平台支持 90 kV 至 160 kV 级微焦点检测拓展架构，具备优异的 BGA 焊球空洞、Head-in-Pillow 枕头效应检测与自动化产线上下料能力，机身辐射外泄剂量经第三方检测机构实测小于 0.3 μSv/h，射线管与平板探测器支持快速模块化拆装维护。</p>
    <h2>二、本次投标标准配置及关键部件清单（BOM）</h2>
    <table>
      <tr><th>部件分类</th><th>配置型号</th><th>关键参数规格</th><th>供货状态</th></tr>
      <tr><td>X 射线发生器</td><td>XWT-130-SE 封闭式微焦点管</td><td>最高管电压 130 kV，最大靶功率 39 W</td><td>本次标准配置</td></tr>
      <tr><td>高速水冷循环机</td><td>CW-5200 工业冷水机</td><td>水泵扬程 12 m，额定循环水流量 12 L/min（720 L/h）</td><td>本次标准配置</td></tr>
      <tr><td>射线防护腔体</td><td>Symbion-X3-130 标准铅房</td><td>适配 <= 130 kV 能量级射线屏蔽，外泄 <= 0.3 μSv/h</td><td>本次标准配置</td></tr>
    </table>
    <p>技术说明：针对 Symbion 系列宣传手册中提及的 160 kV 开放式射线管高功率架构，因需重新核算高能散射屏蔽并加厚重型铅房结构，不在本次 Symbion-X3-130 投标报价标准配置内；如需升级至 160 kV 平台需另行按非标研发项目立项评估。</p>
    <h2>三、软件功能、MES 通信协议与信息安全说明</h2>
    <p>设备主机标配奥宝本地缺陷检测工作站与良率统计看板（本地 CSV 导出）。关于贵司要求的工厂 MES 对接所需 SECS/GEM 通信协议栈，属于第三方合作开发的企业级增值授权模块，当前基准投标方案配置清单未包含该项软件 License 授权，亦未在出厂默认镜像中预装，若后续产线需联机上线需按单独商务增补件另购授权并预留约 3 周定制联调周期。</p>
    <p>在工控系统运维安全方面，本机型工控主机采用 Windows 10 单一超级管理员账户运行以保证高速图像采集进程响应速度，出厂默认保留局域网文件共享及标准远程桌面管理端口（3389）以便我司售后团队远程诊断，未启用三权分立账号审计或端口封堵策略。</p>
    """
    orb_proposal_pdf = df.make_pdf_from_html(orb_proposal_html, title="奥宝科技技术方案")
    orb_msg = df.make_msg_bytes(
        sender_name="奥宝科技销售代表",
        sender_email="sales@orbotech.example",
        to="wang.lei@huawei.com",
        subject="回复: C09-3D AXI检测设备供应商技术应答提交",
        date_dt=dt.datetime(2026, 12, 4, 15, 30, 0, tzinfo=TZ_CN),
        plain_body=(
            "王工您好：\n\n"
            "感谢贵司对奥宝科技 Symbion 系列设备的关注！随信附上《奥宝科技_技术应答表.xlsx》与《奥宝科技_技术方案.pdf》，应答表已按贵司规范逐项填报完毕。\n"
            "另因贵司车间位于二楼平台，为避免施工争议先作补充沟通：若安装位置地面环境微振动大于 0.01g，设备三维断层成像体素分辨率将按 4.5 μm 工程出厂标准组织现场验收，其余核心机械部件配置详见技术方案第二、三章说明。\n\n"
            "顺颂商祺！\n奥宝科技华南区技术支持团队"
        ),
        attachments=[
            {"filename": "奥宝科技_技术应答表.xlsx", "data": orb_xlsx},
            {"filename": "奥宝科技_技术方案.pdf", "data": orb_proposal_pdf},
            {
                "filename": "采购方最早发函原件_C09.msg",
                "kind": "embedded_msg",
                "msg_kwargs": {
                    "sender_name": "王磊",
                    "sender_email": "wang.lei@huawei.com",
                    "to": "sales@orbotech.example",
                    "subject": "C09-高精度在线式3D AXI设备技术应答邀请",
                    "date_dt": dt.datetime(2026, 12, 1, 18, 0, 0, tzinfo=TZ_PST),
                    "plain_body": "请贵司按随附技术标准要求，尽快完成并提交 C09 项目技术应答材料。",
                },
            },
        ],
    )

    unicomp_msg = df.make_msg_bytes(
        sender_name="日联科技商务部",
        sender_email="bid@unicomp.example",
        to="wang.lei@huawei.com",
        subject="回复: C09-3D AXI检测设备项目弃标说明",
        date_dt=dt.datetime(2026, 12, 3, 18, 0, 0, tzinfo=TZ_CN),
        plain_body="贵司采购团队好：因年底产线产能排期冲突，我司经评估决定放弃参与本次 C09 项目投标（弃标），特此正式复函。",
    )

    # 框架标准与本次标准（存在明显不一致，但备注写无差异）
    fw_c09 = df.make_docx_bytes(
        title="集团 3D AXI 框架技术标准",
        paragraphs=["要求：X射线管最高电压 >= 160 kV；冷却循环流量 >= 15 L/min；包含 ESD S20.20 强制要求。"],
    )
    cur_c09 = df.make_docx_bytes(
        title="C09 本次需求技术标准",
        paragraphs=["要求：X射线管最高电压 >= 130 kV；冷却循环流量 >= 12 L/min；未列出 ESD 条款。"],
    )

    bad_zip = b"PK\x03\x04BROKEN_ARCHIVE_STREAM_FOR_FAULT_TOLERANCE_TEST_0000"

    c09_ppt = df.make_pptx_with_embeds([
        {
            "title": "C09-高精度在线式3D AXI X-Ray检测设备采购 技术评估报告",
            "xml_slide_num": 10,
            "footer_num": "1",
            "texts": [
                "项目名称：C09-高精度在线式3D AXI X-Ray检测设备采购",
                "预测采购金额：620 万元 CNY",
                "选型结论：独家选型",
            ],
        },
        {
            "title": "框架设备（可选）",
            "xml_slide_num": 11,
            "footer_num": "2",
            "texts": [
                "备注：本次需求技术标准与集团框架技术标准保持一致，相关指标无实质性偏离。",
            ],
            "embeds": [
                {"filename": "C09-框架技术标准.docx", "data": fw_c09},
                {"filename": "C09-本次需求技术标准.docx", "data": cur_c09},
            ],
        },
        {
            "title": "技术评估 / 潜在供应商获取",
            "xml_slide_num": 12,
            "footer_num": "3",
            "texts": [
                "品类资源池已有 3 家合格供应商（奥宝科技、日联科技、Viscom），已基本覆盖项目寻源需求；",
                "另根据项目推进节奏，同步接洽引入潜在供应商“精测微电子”参与前期技术交流。",
            ],
        },
        {
            "title": "技术评估 / 长名单供应商筛选",
            "xml_slide_num": 13,
            "footer_num": "4",
            "texts": [
                "筛选规则：要求设备交货周期 <= 8 周，含税单价不超过 650 万元，且满足商务分期付款优先。",
            ],
            "tables": [[
                ["长名单供应商", "应答状态", "筛选结论"],
                ["奥宝科技", "已收应答邮件", "通过"],
                ["日联科技", "已收复函（放弃参与）", "淘汰"],
                ["Viscom", "未按期反馈应答文件", "淘汰"],
            ]],
        },
        {
            "title": "技术评估 / 短名单供应商技术对比分析",
            "xml_slide_num": 14,
            "footer_num": "5",
            "texts": [
                "短名单入围：奥宝科技、深瞳光学。",
                "筛选规则：结合交货周期 8 周及商务折扣排名。",
            ],
        },
        {
            "title": "技术评估 / 供应商应答邮件与嵌套附件汇总",
            "xml_slide_num": 15,
            "footer_num": "6",
            "texts": ["本页集中挂载供应商应答 MSG、弃标 MSG、外部共享链接与历史备份压缩包。"],
            "embeds": [
                {"filename": "供应商应答_奥宝科技.msg", "data": orb_msg, "icon_label": "应答_奥宝科技.msg"},
                {"filename": "供应商弃标说明_日联科技.msg", "data": unicomp_msg, "icon_label": "弃标_日联科技.msg"},
                {"filename": "设备规范外链.lnk", "link_only": True, "link_target": "\\\\nas01\\equipment\\C09_Spec_External.pdf", "icon_label": "外链未嵌入.lnk"},
                {"filename": "模拟损坏备份_历史资料.zip", "data": bad_zip, "icon_label": "损坏压缩包.zip"},
            ],
        },
        {
            "title": "技术评估 / 供应商短名单筛选清单（技术对比分析）",
            "xml_slide_num": 16,
            "footer_num": "7",
            "tables": [[
                ["技术指标要求", "奥宝科技（报告评估填写值）"],
                ["X射线管最高工作电压 >= 160 kV", "完全满足 160 kV"],
                ["冷却液循环流量 >= 15 L/min", "15 L/min（满足）"],
            ]],
        },
        {
            "title": "决策页",
            "xml_slide_num": 17,
            "footer_num": "8",
            "texts": [
                "选型结论：独家选型",
                "推荐唯一供应商：奥宝科技",
                "预测采购金额：620 万元 CNY",
            ],
        },
    ])

    # 4. 技术标准评审会议纪要 EML（评审会时间 2026-12-03 14:00:00，晚于 12-02 10:00 发应答 -> 倒挂！）
    review_eml = df.make_eml_bytes(
        sender="panel.secretary@huawei.com",
        to="wang.lei@huawei.com",
        subject="【会议纪要】C09-高精度在线式3D AXI设备技术标准评审会议纪要",
        date_header="Thu, 03 Dec 2026 17:30:00 +0800",
        plain_body=(
            "各位同事：\n"
            "C09-高精度在线式3D AXI检测设备技术标准评审会已按计划召开并原则通过。\n"
            "最终评审召开时间：2026-12-03 14:00:00 +0800\n"
            "会议主持：李主任\n"
        ),
    )

    # 5. 技术标准擅自变更重发 EML（未重开评审会，且仅单独发给奥宝科技）
    resend_eml = df.make_eml_bytes(
        sender="wang.lei@huawei.com",
        to="sales@orbotech.example",
        subject="关于变更 C09 技术标准 V2 并重发技术应答要求的通知",
        date_header="Fri, 04 Dec 2026 11:20:00 +0800",
        plain_body=(
            "奥宝科技您好：\n"
            "结合贵司前期与工程团队的技术澄清沟通，现将 C09 技术标准更新为 V2（射线管最低工作电压指标调整为 >= 130 kV，冷却循环流量调整为 >= 12 L/min），特此正式重发新版规范文件，请直接按调整后指标推进后续技术响应。\n"
        ),
    )

    # 6. 外层 MSG 载体（带 3 层混合引用链：第 1 层 PST 时区 = 2026-12-02 10:00 UTC+8 最早发应答 + 第 2 层排期干扰 + 附件 PPTX/EML）
    outer_c09_plain = (
        "各位好，现将 C09 设备选型项目全部送审材料与历史沟通记录整理归档转发。\n\n"
        "On Mon, 1 Dec 2026 18:00:00 -0800, wang.lei@huawei.com wrote:\n"
        "> To: sales@orbotech.example\n"
        "> Subject: C09-高精度在线式3D AXI设备技术应答邀请\n"
        "> 请贵司按随附技术标准要求，尽快完成并提交 C09 项目技术应答材料。\n"
        "> \n"
        "> -----Original Message-----\n"
        "> From: 会议秘书 <meeting@huawei.com>\n"
        "> Sent: 2026-11-29 10:00:00 +0800\n"
        "> Subject: 排期询问：确认评审会议是否有空\n"
        "> 请确认 12 月 3 日下午是否有空召开评审会议？\n"
    )
    outer_c09_msg = df.make_msg_bytes(
        sender_name="王磊",
        sender_email="wang.lei@huawei.com",
        to="audit.archive@huawei.com",
        subject="转发: C09-全套送审邮件及技术评估报告归档",
        date_dt=dt.datetime(2026, 12, 8, 9, 30, 0, tzinfo=TZ_CN),
        plain_body=outer_c09_plain,
        attachments=[
            {"filename": "C09-生产设备技术评估报告.pptx", "data": c09_ppt},
            {"filename": "C09-技术标准评审会议纪要.eml", "data": review_eml},
            {"filename": "C09-技术标准变更重发邮件.eml", "data": resend_eml},
        ],
    )
    (out_dir / "01_C09-全套送审材料归档转发.msg").write_bytes(outer_c09_msg)

    # 7. 会签截图 PNG（2026-12-06 09:00:00）
    (out_dir / "05_C09-技术评估报告会签日志截图.png").write_bytes(
        df.make_sign_log_png(
            project_title="C09-高精度在线式3D AXI X-Ray检测设备采购",
            doc_no="IEM-EVAL-20261206-C09",
            init_time="2026-12-06 08:30:00",
            steps=[
                {"stage": "工程代表会签（最早评审）", "reviewer": "刘涛 / l00511", "time": "2026-12-06 09:00:00", "result": "同意", "comment": "建议上TMG讨论"},
                {"stage": "质量安全会签", "reviewer": "冯雪 / f00208", "time": "2026-12-06 14:20:00", "result": "同意", "comment": "注意辐射与ESD问题整改"},
            ],
        )
    )

    # 8. TMG 评审纪要 DOCX（故意把建议供应商写成“赛默飞世尔”与决策页“奥宝科技”冲突）
    (out_dir / "06_C09-技术评估报告TMG评审纪要.docx").write_bytes(
        df.make_docx_bytes(
            title="生产设备技术评估报告 TMG 评审纪要（2026年第12期）",
            paragraphs=["TMG评审会议时间：2026-12-07 14:00:00 +0800"],
            tables=[[
                ["序号", "项目名称", "选型模式", "TMG评审建议供应商", "备注"],
                ["1", "C09-高精度在线式3D AXI X-Ray检测设备采购", "独家", "赛默飞世尔", "TMG建议优先推进赛默飞世尔平台方案导入"],
            ]],
        )
    )

    # 9. 独家选型综合风险评估及决策邮件 MSG（620万应需二级主管，但仅四级主管审批！）
    excl_msg = df.make_msg_bytes(
        sender_name="陈刚（采购四级主管）",
        sender_email="chen.gang@huawei.com",
        to="wang.lei@huawei.com",
        subject="审批回复: C09-独家选型综合风险评估及决策邮件",
        date_dt=dt.datetime(2026, 12, 7, 18, 10, 0, tzinfo=TZ_CN),
        plain_body=(
            "王磊：\n"
            "我作为四级主管，已阅 C09-高精度在线式3D AXI X-Ray检测设备（预测采购金额 620 万元 CNY）独家选型综合风险评估说明。\n"
            "审批意见：同意采用独家选型方案推进采购。\n"
            "审批人层级：四级主管（部门经理）\n"
            "审批时间：2026-12-07 18:10:00\n"
        ),
    )
    (out_dir / "07_C09-独家选型综合风险评估及决策邮件.msg").write_bytes(excl_msg)


# ==============================================================================
# 场景 3：03_D15高速贴片机_超长表格分批与跨版比对
# ==============================================================================
def build_case_03() -> None:
    out_dir = _reset_dir(ROOT_DIR / "03_D15高速贴片机_超长表格分批与跨版比对")

    # 1. 标准 & 需求 PDF
    rows_html = "".join(
        f"<tr><td>{i}</td><td>贴片机核心规范条款 #{i:02d}：要求稳定满足对应 SMT 高速贴装精度、供气及安全指标</td></tr>"
        for i in range(1, 13)
    )
    (out_dir / "01_D15-生产设备引入需求评审表_机关.pdf").write_bytes(
        df.make_pdf_from_html(
            f"<h1>生产设备引入需求评审表_机关（D15高速贴片机）</h1><table><tr><th>条款</th><th>需求内容</th></tr>{rows_html}</table>",
            title="D15 需求评审表",
        )
    )
    (out_dir / "02_D15-生产设备技术标准.pdf").write_bytes(
        df.make_pdf_from_html(
            "<h1>生产设备技术标准（D15-高速贴片机）</h1>"
            "<table><tr><th>条款</th><th>是否关键技术要求</th><th>技术指标要求</th></tr>"
            "<tr><td>1</td><td>是</td><td>贴装速度 >= 120,000 CPH；贴装精度 <= ±25 μm (3σ)</td></tr>"
            "<tr><td>2</td><td>是</td><td>支持最大 PCB 尺寸 >= 500 mm；供气气压 >= 0.5 MPa</td></tr>"
            "<tr><td>3</td><td>是</td><td>包含 DFS 模块化维护、ESD S20.20（<=1.0 Ω）及工业网络安全基线</td></tr></table>"
            "<p>最终会签完成时间：2026-11-20 15:00:00 +0800</p>",
            title="D15 技术标准",
        )
    )

    # 2. 演示 PPT（防误判测试：含应答邮件但文件名/标题为“示例演示”）
    demo_reply = df.make_msg_bytes(
        sender_name="示例发件人",
        sender_email="demo@example.com",
        to="buyer@zhejiang-semi.com",
        subject="示例供应商应答邮件",
        date_dt=dt.datetime(2026, 11, 21, 9, 0, 0, tzinfo=TZ_CN),
        plain_body="这是一封嵌入在模板演示 PPT 中的示例邮件，不代表真实选型评估结论。",
    )
    (out_dir / "03_D15-供应商应答示例演示_PPT模板.pptx").write_bytes(
        df.make_pptx_with_embeds([
            {
                "title": "供应商应答收集填写示例（演示模板）",
                "texts": ["本演示 PPT 用于培训采购工程师如何嵌入供应商应答邮件，非正式技术评估报告。"],
                "embeds": [{"filename": "demo_reply.msg", "data": demo_reply, "icon_label": "示例应答.msg"}],
            }
        ])
    )

    # 3. 42 条 × 3 家供应商（多级合并表头 + 跨单位换算差额 + 空白格 + 未计算公式 + 去剧透化备注）
    spec_rows: list[list[Any]] = [
        ["D15-01", "贴装理论最高速度 >= 120,000 CPH", "125,000 CPH", "确认满足要求", "满足", "122,000 CPH", "95,000 CPH", "标准双悬臂配置"],
        ["D15-02", "标准贴装精度 <= ±25 μm (3σ)", "满足", "实测 ±22 μm", "满足", "实测 ±24 μm", "满足", "仅限恒温22℃及特定基准元件实现"],
        ["D15-03", "支持最大 PCB 基板长度 >= 500 mm", "满足", "支持 510 mm", "45 cm", "标准轨道行程", "满足", "无"],
        ["D15-04", "压缩空气额定供气气压 >= 0.5 MPa", "满足", "确认满足要求", "400 kPa", "标准厂务气路接口", "满足", "无"],
        ["D15-05", "最小可贴装元器件封装 <= 0201 mm (008004)", "满足", "无", "", "", "满足", "需选配专用吸嘴组"],
        ["D15-06", "整机噪音水平 <= 72 dB(A)", {"formula": '=IF(1=1,"满足","不满足")'}, "见随附产品说明书", "满足", "69 dB(A)", "不满足", "实测 76 dB(A)"],
    ]
    for idx in range(7, 43):
        clause = f"D15-{idx:02d}"
        req = f"SMT 产线规范项 {idx:02d}：供料器站位兼容性、视觉识别帧率及连续无故障 MTBF 指标要求 >= {100 + idx} 单位"
        p_rep = "满足" if idx % 11 != 0 else "—"
        p_rem = "" if idx % 9 != 0 else "需厂务另行配备稳压净化模块"
        f_rep = "满足"
        f_rem = "我司可以满足" if idx % 7 != 0 else "仅在原厂认证供料器下有效"
        a_rep = "满足" if idx % 13 != 0 else f"{90 + idx} 单位"
        a_rem = ""
        spec_rows.append([clause, req, p_rep, p_rem, f_rep, f_rem, a_rep, a_rem])

    matrix_xlsx = df.make_xlsx_bytes([
        {
            "name": "三家供应商应答总表",
            "top_group_headers": [
                (1, 2, "基准要求"),
                (3, 4, "松下 Panasonic"),
                (5, 6, "富士 FUJI"),
                (7, 8, "ASMPT"),
            ],
            "headers": [
                "条款号",
                "技术指标要求",
                "松下 Panasonic / 答复",
                "松下 Panasonic / 备注",
                "富士 FUJI / 答复",
                "富士 FUJI / 备注",
                "ASMPT / 答复",
                "ASMPT / 备注",
            ],
            "col_widths": [10, 44, 16, 28, 16, 28, 16, 28],
            "rows": spec_rows,
        }
    ])

    # 4. V1 vs V2 超长多页 PPT（测试小窗口多批切片与跨版本 compare 差异检出）
    def make_long_spec_ppt(ver: str, speed: str, acc: str, extra_limit: str) -> bytes:
        slides = []
        for pno in range(1, 23):
            if pno == 19:
                txt = [
                    f"【{ver} 关键参数声明页】",
                    f"贴装速度指标：{speed}",
                    f"贴装精度指标：{acc}",
                    f"环境与验收说明：{extra_limit}",
                    "注：以上出厂验收参数以本节最终技术附录口径为准。",
                ]
            else:
                txt = [
                    f"版本 {ver} 第 {pno} 页详细工艺章节：包含贴片机吸嘴管理、飞达智能识别、视觉对准算法、热膨胀补偿与长时可靠性验证细则。"
                    + " 详细工程描述与测试边界条件记录。" * 10
                ]
            slides.append({"title": f"D15 设备技术规格书（{ver}）第 {pno} 页", "texts": txt})
        return df.make_pptx_with_embeds(slides)

    ppt_v1 = make_long_spec_ppt("V1", "120,000 CPH", "±25 μm (3σ)", "全工况标准车间环境适用（20℃~28℃）")
    ppt_v2 = make_long_spec_ppt("V2", "95,000 CPH", "±35 μm (3σ)", "技术注释：仅限 22℃±0.5℃ 恒温独立防微振洁净室内实测取得")

    panasonic_intro_docx = df.make_docx_bytes(
        title="松下 Panasonic NPM-GP/L 产品技术方案与配置说明",
        paragraphs=[
            "一、高速贴装性能真实口径说明：我司产品彩页与应答表中标注的 125,000 CPH 属于双悬臂同步空贴 0402 标准阻容元件下的极限理论速度；根据第三方 IPC-9850 标准混合贴装实测（包含 QFP、BGA 与 0201 异形器件），该机型产线实际有效产能约为 86,000 CPH。",
            "二、厂务气源供给边界：整机在 0.48~0.50 MPa 条件下可完成通电初始化与低速待机；但四组高速贴装头协同切换瞬间峰值耗气要求最低稳定工作气压达到 0.62 MPa，若供气低于 0.60 MPa 系统将触发低气压保护报警并自动降速至 70% 节拍运行。",
            "三、运行噪音测试数据：设备处于单悬臂低速空载运行状态时声压级为 68.0 dB(A)；但在全机四组贴装头满负荷高速贴装且内置真空发生器全部投入运行工况下，距设备外罩 1 米处实测稳态噪音达到 75.5 dB(A)。",
        ],
    )

    enc_zip = df.make_zip_bytes({"保密报价单_请勿泄密.txt": b"Confidential price data: 3,200,000 CNY"}, password="secret123")

    bundle_zip = df.make_zip_bytes({
        "D15_三家供应商技术应答对比表.xlsx": matrix_xlsx,
        "松下Panasonic_产品技术方案与配置说明.docx": panasonic_intro_docx,
        "D15_设备规格书与方案_V1.pptx": ppt_v1,
        "D15_设备规格书与方案_V2.pptx": ppt_v2,
        "D15_加密补充报价附件.zip": enc_zip,
    })

    d15_msg = df.make_msg_bytes(
        sender_name="陈工（浙江半导采购工程部）",
        sender_email="purchasing@zhejiang-semi.com",
        to="vendors-group@smt-alliance.example",
        subject="D15-高速贴片机供应商技术应答及规格书版本汇总",
        date_dt=dt.datetime(2026, 11, 26, 14, 20, 0, tzinfo=TZ_CN),
        plain_body=(
            "各位好，现将 D15 高速贴片机三家供应商应答汇总表、松下产品介绍方案及 V1/V2 两版规格书打包归档如下。\n\n"
            "-----Original Message-----\n"
            "From: 陈工 <purchasing@zhejiang-semi.com>\n"
            "Sent: 2026-11-23 10:00:00 +0800\n"
            "To: vendors-group@smt-alliance.example\n"
            "Subject: D15-高速贴片机技术应答要求与技术标准发送\n\n"
            "请各供应商严格对照所附技术标准提交技术应答表及配套产品技术介绍文件。\n"
        ),
        attachments=[{"filename": "D15_采购应答与多版方案包.zip", "data": bundle_zip}],
    )
    (out_dir / "04_D15-多供应商技术应答与版本汇总.msg").write_bytes(d15_msg)


# ==============================================================================
# 场景 4：04_E08等离子清洗机_缺件部分审核与人工改名
# ==============================================================================
def build_case_04() -> None:
    out_dir = _reset_dir(ROOT_DIR / "04_E08等离子清洗机_缺件部分审核与人工改名")

    # 1. 故意模糊命名的评审会议纪要（供人工 inspect + plan --assign FXXXX=review_meeting_minutes）
    (out_dir / "归档文件_20261202_未知附件1.eml").write_bytes(
        df.make_eml_bytes(
            sender="secretary@huawei.com",
            to="device-team@huawei.com",
            subject="Re: 上周会议记录整理",
            date_header="Wed, 02 Dec 2026 11:00:00 +0800",
            plain_body=(
                "各位好，整理补充 E08-在线式真空等离子清洗机内部标准评审纪要如下：\n"
                "会议名称：E08 等离子清洗设备技术指标定稿评审会\n"
                "最终评审时间：2026-12-01 15:00:00 +0800\n"
                "结论：一致同意通过定稿。\n"
            ),
        )
    )

    # 2. 故意模糊命名的技术标准（供人工 assign=technical_standard）
    (out_dir / "DOC_20261125_设备要求定稿版.docx").write_bytes(
        df.make_docx_bytes(
            title="E08 在线式真空等离子清洗机技术要求",
            paragraphs=[
                "最终会签完成时间：2026-11-25 18:00:00 +0800",
                "核心条款：包含关键技术要求、DFS、ESD（<=1.0 Ω）及网络安全基线条款。",
            ],
            tables=[[
                ["条款", "是否关键技术要求", "技术指标要求"],
                ["1", "是", "射频电源功率 0~1000W 连续可调，频率 13.56 MHz"],
                ["2", "是", "真空腔极限真空度 <= 5 Pa，配备两路 MFC 气体质量流量计"],
                ["3", "是", "满足 DFS、ESD S20.20 及工业网络安全基线"],
            ]],
        )
    )

    # 3. 评估报告 PPTX（第 2 页插入了应答 MSG，表内写“满足”但正文与方案说明存在硬件降格与功率限制）
    sw_xlsx = df.make_xlsx_bytes([
        {
            "name": "应答表",
            "headers": ["条款号", "技术指标要求", "供应商答复", "备注"],
            "col_widths": [10, 44, 16, 32],
            "rows": [
                ["1", "射频功率 0~1000W, 13.56MHz", "满足", "无"],
                ["2", "极限真空度 <= 5 Pa，配备两路 MFC 气体质量流量计", "满足", "无"],
                ["3", "DFS + ESD + 网络安全", "满足", "无"],
            ],
        }
    ])
    sw_intro_txt = (
        "晟威机电 SW-PLASMA-800 在线式真空等离子清洗机产品规格介绍\n"
        "1. 射频发生器：标配 13.56MHz 射频电源，支持 0~1000W 功率设定，但受风冷散热模块体积限制，在 800W~1000W 高负荷区间单次连续辉光不得超过 15 分钟，超限后须暂停启辉冷却 5 分钟。\n"
        "2. 腔室与气路配置：标准配置 1 套分子泵+干泵组合（极限真空度 3.2 Pa）；气路系统主机标配 1 路电子气体质量流量计（MFC）用于主反应气闭环控制，第二路辅助吹扫/工艺气路在标准出厂机型中采用玻璃转子手动调节阀控制流量，如需双路闭环 MFC 须额外加装选配组件。\n"
        "3. 安全与接地：腔体及导轨可靠接地（< 0.5 Ω），具备互锁与权限管理。\n"
    ).encode("utf-8")
    sw_msg = df.make_msg_bytes(
        sender_name="晟威机电",
        sender_email="sales@shengwei.example",
        to="buyer@huawei.com",
        subject="回复: E08 等离子清洗机供应商技术应答",
        date_dt=dt.datetime(2026, 12, 4, 14, 0, 0, tzinfo=TZ_CN),
        plain_body=(
            "您好！随附晟威机电 E08 等离子清洗机技术应答表及我司标准机型规格介绍文本，应答表中所有条款我司均已答复满足。\n"
            "特别汇报一下我司标准机型气路与散热情况：主机标配 1 路主气路闭环 MFC 与 1 路辅助手动转子流量计（具体功率持续运行时间边界详见附件说明）。\n\n"
            "-----Original Message-----\n"
            "From: buyer@huawei.com\n"
            "Sent: 2026-12-03 09:30:00 +0800\n"
            "Subject: E08 等离子清洗机技术应答邀请\n"
            "请按技术标准提交 E08 项目技术应答。\n"
        ),
        attachments=[
            {"filename": "晟威机电_技术应答表.xlsx", "data": sw_xlsx},
            {"filename": "晟威机电_产品规格介绍.txt", "data": sw_intro_txt},
        ],
    )
    (out_dir / "E08-生产设备技术评估报告.pptx").write_bytes(
        df.make_pptx_with_embeds([
            {
                "title": "E08-在线式真空等离子清洗机采购 技术评估报告",
                "texts": ["项目名称：E08-在线式真空等离子清洗机采购", "选型结论：非独家选型", "预测采购金额：78 万元 CNY"],
            },
            {
                "title": "技术评估 / 长名单与潜在供应商",
                "texts": ["供应商来源：品类资源池（晟威机电、纳恩科技）", "筛选规则：按真空度稳定性和射频匹配效率评估。"],
                "embeds": [{"filename": "供应商应答_晟威机电.msg", "data": sw_msg, "icon_label": "应答_晟威机电.msg"}],
            },
            {
                "title": "决策页",
                "texts": ["拟推荐：晟威机电（当前尚未补齐正式签批截图，待后续闭环归档）"],
            },
        ])
    )

    # 4. 故意未触发关键词的会议速记（用于练习 inspect 定位与 --assign 人工归类纠正）
    (out_dir / "补充材料_20261128_会议速记.txt").write_text(
        "会议时间：2026-11-28 16:00:00 +0800\n"
        "讨论项目：E08-在线式真空等离子清洗机采购\n"
        "参会人员：制造技术管理委员会秘书处、工艺及采购代表\n"
        "会议纪要摘要：经上会讨论 E08 清洗机技术对比结论，与会代表同意推荐供应商“晟威机电”进入后续采购实施阶段。\n",
        encoding="utf-8",
    )


def main() -> None:
    build_case_01()
    build_case_02()
    build_case_03()
    build_case_04()
    tmp_dir = BUILDER_DIR / ".tmp"
    if tmp_dir.exists():
        shutil.rmtree(tmp_dir, ignore_errors=True)
    print("4 个实战测试项目全部生成完毕！")


if __name__ == "__main__":
    main()
