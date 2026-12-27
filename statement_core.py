# -*- coding: utf-8 -*-
"""银行对账单 PDF 信息自动识别与 Excel 导出核心（纯离线）。

功能：
1. 支持单文件或文件夹递归扫描银行对账单 PDF（兼容旋转页面、正序/倒序流水、单 PDF 多账户、
   多账户《银企余额对账单》汇总表、本期无交易沿用期初余额、以及可选扫描件 OCR 兜底）。
2. 自动提取：单位名称（户名）、银行账号（保留前导零）、开户行、币种、对账期间、末笔交易日期、期末余额。
3. 通过「余额链数学校验 + 表头列定位 + 期末余额标签 + 余额汇总表识别」四重机制精准锁定期末余额。
4. 内置 60+ 家全国性大行、股份制银行、城商行、农商行与外资行字典，并支持未收录地方银行自动提取全称，
   导出的 Excel 可直接导入《银行询证函批量生成工具》。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import pymupdf as fitz  # type: ignore
except ImportError:  # pragma: no cover
    import fitz  # type: ignore


# ----------------------------------------------------------------------
# 基础正则与标签字典（覆盖四大行/股份制/城商/农商/外资行常见变体）
# ----------------------------------------------------------------------
MONEY_RE = re.compile(r"^[+\-]?(?:\d{1,3}(?:,\d{3})+|\d+)\.\d{2}$")
MONEY_LOOSE_RE = re.compile(r"^[+\-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?$")
DATE_HEAD_RE = re.compile(
    r"^(20\d{2})(?:([-/.年])(\d{1,2})[-/.月](\d{1,2})日?|(\d{2})(\d{2}))(?!\d)"
)
DATE_RANGE_RE = re.compile(
    r"(20\d{2})[-/.年]?(\d{1,2})[-/.月]?(\d{1,2})日?\s*(?:[-~—–至到]+)\s*(20\d{2})[-/.年]?(\d{1,2})[-/.月]?(\d{1,2})日?"
)
CJK_RE = re.compile(r"[\u4e00-\u9fff]")

ACCOUNT_LABELS = [
    "账号/卡号", "账/卡号", "卡/账号", "账户号码", "账户账号", "人民币账号",
    "结算账号", "核心账号", "客户账号", "银行账号", "本方账号", "交易账号",
    "主账号", "对账账号", "账户编号", "账号", "卡号", "帐号",
    "AccountNo.", "AccountNumber", "AccountNo",
]
NAME_LABELS = [
    "账户名称", "账户全称", "客户名称", "客户全称", "单位名称", "单位全称",
    "本方户名", "账户户名", "帐户名称", "企业名称", "客户户名", "公司名称",
    "户名", "AccountName",
]
BRANCH_LABELS = [
    "开户机构", "开户银行", "开户网点名称", "开户网点", "开户行名称", "开户行名",
    "开户支行", "开户分行", "开户行", "客户行", "管户行", "管户机构",
    "所属机构", "所属网点", "网点名称", "经办机构", "发单机构",
]
CURRENCY_LABELS = ["币种", "币别", "货币", "Currency"]
CLOSING_LABELS = [
    "实际期末余额", "期末实有余额", "期末账面余额", "期末余额", "本期结转余额",
    "本期结存", "期末结存", "本期余额", "银行对账单余额", "对账单余额",
    "截止日余额", "截至日期余额", "账户余额", "账面余额", "当前余额",
    "有效余额", "今日余额", "联机余额", "期末金额", "ClosingBalance",
]
OPENING_LABELS = [
    "上期结转余额", "承前页余额", "承前余额", "期初余额", "期初结存",
    "上期余额", "上期结存", "上日余额", "上月余额", "月初余额", "OpeningBalance",
]
NEG_PREFIX = ("对方", "对手方", "对手", "相对方", "他方", "子", "交易对手", "收款", "付款", "代理", "承兑", "出票")

BALANCE_HEADER_RE = re.compile(
    r"^(交易后|账户|当前|联机|实时|账面|期末|结存|可用|对账单|银行对账单)?(余额|结余|结存)(\s*[\(（]?(元|人民币|CNY|RMB)[\)）]?)?$"
)
AMOUNT_HEADER_RE = re.compile(
    r"(金额|发生额|借方|贷方|收入|支出|支取|存入|付款|收款|转出|转入|增加|减少)"
)
DATE_HEADER_RE = re.compile(
    r"(交易日期|记账日期|记账日|交易时间|会计日期|起息日|入账日期|发生日期|账务日期|日期)"
)
ACCOUNT_COL_HEADER_RE = re.compile(
    r"^(账号|银行账号|账户号码|账户账号|结算账号|客户账号|账号/卡号|卡/账号|账/卡号)$"
)
NAME_COL_HEADER_RE = re.compile(r"^(账户名称|户名|单位名称|客户名称|账户全称)$")
CURRENCY_COL_HEADER_RE = re.compile(r"^(币种|币别|货币)$")
TABLE_START_RE = re.compile(
    r"^(序号|交易日期|记账日期|记账日|交易时间|入账日期|借方发生额|贷方发生额|借方金额|贷方金额|对手方账号|对方户名|收入金额|支出金额)$"
)
ZERO_TXN_HINT_RE = re.compile(
    r"(无交易|无发生额|本期无明细|本期无交易|查询无记录|没有符合条件|总笔数[:：]\s*0\b|共\s*0\s*笔|合计笔数[:：]\s*0\b)"
)
GENERIC_BANK_RE = re.compile(
    r"([\u4e00-\u9fff]{2,14}(?:农村商业银行|农村信用合作联社|农村信用社|商业银行|村镇银行|银行)(?:股份有限公司)?)"
)


@dataclass
class Cell:
    page: int
    x0: float
    y0: float
    x1: float
    y1: float
    text: str

    @property
    def norm(self) -> str:
        return re.sub(r"\s+", "", self.text).replace("：", ":")

    @property
    def xc(self) -> float:
        return (self.x0 + self.x1) / 2

    @property
    def yc(self) -> float:
        return (self.y0 + self.y1) / 2

    @property
    def h(self) -> float:
        return max(1.0, self.y1 - self.y0)


@dataclass
class PageData:
    index: int
    lines: List[Cell]
    words: List[Cell]


@dataclass
class StatementRecord:
    source_file: str
    pages: str = ""
    company: str = ""
    account_no: str = ""
    branch: str = ""
    bank_name: str = ""
    bank_short: str = ""
    currency: str = "人民币"
    period: str = ""
    last_txn_date: str = ""
    closing_balance: Optional[float] = None
    balance_source: str = ""
    confirm_header: str = ""
    index_no: str = ""
    company_short: str = ""
    status: str = "成功"
    notes: List[str] = field(default_factory=list)

    @property
    def note_text(self) -> str:
        return "；".join(self.notes)


@dataclass
class ScanSummary:
    total_files: int = 0
    total_records: int = 0
    succeeded: int = 0
    need_review: int = 0
    failed: int = 0
    records: List[StatementRecord] = field(default_factory=list)


# ----------------------------------------------------------------------
# 银行字典（60+ 主流国有大行/股份制/城商行/农商行/外资行 + 未收录自动提取）
# ----------------------------------------------------------------------
BANK_TABLE: List[Tuple[Tuple[str, ...], str, str]] = [
    # 国有六大行 + 政策性银行
    (("中国工商银行", "工商银行", "ICBC", "95588"), "工商", "中国工商银行股份有限公司"),
    (("中国农业银行", "农业银行", "ABC", "95599"), "农行", "中国农业银行股份有限公司"),
    (("中国建设银行", "建设银行", "CCB", "95533"), "建行", "中国建设银行股份有限公司"),
    (("中国银行", "BOC", "95566"), "中行", "中国银行股份有限公司"),
    (("交通银行", "BOCOM", "95559"), "交通", "交通银行股份有限公司"),
    (("中国邮政储蓄银行", "邮储银行", "邮政储蓄银行", "邮政储蓄", "PSBC", "95580"), "邮储", "中国邮政储蓄银行股份有限公司"),
    (("国家开发银行",), "国开", "国家开发银行"),
    (("中国进出口银行",), "口行", "中国进出口银行"),
    (("中国农业发展银行", "农发行"), "农发", "中国农业发展银行"),
    # 12 家全国性股份制商业银行
    (("招商银行", "CMB", "95555"), "招商", "招商银行股份有限公司"),
    (("上海浦东发展银行", "浦发银行", "浦东发展银行", "SPDB", "95528"), "浦发", "上海浦东发展银行股份有限公司"),
    (("中信银行", "CITIC", "95558"), "中信", "中信银行股份有限公司"),
    (("中国光大银行", "光大银行", "CEB", "95595"), "光大", "中国光大银行股份有限公司"),
    (("华夏银行", "HXB", "95577"), "华夏", "华夏银行股份有限公司"),
    (("中国民生银行", "民生银行", "CMBC", "95568"), "民生", "中国民生银行股份有限公司"),
    (("广发银行", "广东发展银行", "CGB", "95508"), "广发", "广发银行股份有限公司"),
    (("兴业银行", "CIB", "95561"), "兴业", "兴业银行股份有限公司"),
    (("平安银行", "PAB", "95511"), "平安", "平安银行股份有限公司"),
    (("浙商银行", "CZB", "95527"), "浙商", "浙商银行股份有限公司"),
    (("恒丰银行", "95395"), "恒丰", "恒丰银行股份有限公司"),
    (("渤海银行", "CBHB", "95541"), "渤海", "渤海银行股份有限公司"),
    # 主流城商行（覆盖长三角/珠三角/京津冀/中西部高频银行）
    (("北京银行", "95526"), "北京", "北京银行股份有限公司"),
    (("上海银行", "95594"), "上海", "上海银行股份有限公司"),
    (("江苏银行", "95319"), "江苏", "江苏银行股份有限公司"),
    (("南京银行", "95302"), "南京", "南京银行股份有限公司"),
    (("宁波银行", "NBCB", "95574"), "宁波", "宁波银行股份有限公司"),
    (("杭州银行", "HZB", "95398"), "杭州", "杭州银行股份有限公司"),
    (("湖州银行",), "湖州", "湖州银行股份有限公司"),
    (("温州银行",), "温州", "温州银行股份有限公司"),
    (("台州银行", "95371"), "台州", "台州银行股份有限公司"),
    (("绍兴银行",), "绍兴", "绍兴银行股份有限公司"),
    (("嘉兴银行",), "嘉兴", "嘉兴银行股份有限公司"),
    (("金华银行",), "金华", "金华银行股份有限公司"),
    (("浙江民泰商业银行", "民泰商业银行", "民泰银行"), "民泰", "浙江民泰商业银行股份有限公司"),
    (("浙江泰隆商业银行", "泰隆商业银行", "泰隆银行", "95347"), "泰隆", "浙江泰隆商业银行股份有限公司"),
    (("浙江稠州商业银行", "稠州商业银行", "稠州银行"), "稠州", "浙江稠州商业银行股份有限公司"),
    (("苏州银行", "96067"), "苏州", "苏州银行股份有限公司"),
    (("徽商银行", "96588"), "徽商", "徽商银行股份有限公司"),
    (("广州银行",), "广州", "广州银行股份有限公司"),
    (("东莞银行", "956033"), "东莞", "东莞银行股份有限公司"),
    (("珠海华润银行", "华润银行"), "华润", "珠海华润银行股份有限公司"),
    (("重庆银行",), "重庆", "重庆银行股份有限公司"),
    (("成都银行", "95507"), "成都", "成都银行股份有限公司"),
    (("长沙银行",), "长沙", "长沙银行股份有限公司"),
    (("青岛银行",), "青岛", "青岛银行股份有限公司"),
    (("齐鲁银行",), "齐鲁", "齐鲁银行股份有限公司"),
    (("天津银行", "956056"), "天津", "天津银行股份有限公司"),
    (("盛京银行", "95337"), "盛京", "盛京银行股份有限公司"),
    (("中原银行", "95186"), "中原", "中原银行股份有限公司"),
    (("汉口银行",), "汉口", "汉口银行股份有限公司"),
    (("厦门国际银行",), "厦国", "厦门国际银行股份有限公司"),
    (("厦门银行",), "厦门", "厦门银行股份有限公司"),
    (("福建海峡银行", "海峡银行"), "海峡", "福建海峡银行股份有限公司"),
    (("泉州银行",), "泉州", "泉州银行股份有限公司"),
    (("桂林银行",), "桂林", "桂林银行股份有限公司"),
    (("富滇银行",), "富滇", "富滇银行股份有限公司"),
    (("长安银行",), "长安", "长安银行股份有限公司"),
    (("西安银行",), "西安", "西安银行股份有限公司"),
    (("郑州银行", "95097"), "郑州", "郑州银行股份有限公司"),
    (("贵阳银行",), "贵阳", "贵阳银行股份有限公司"),
    (("江西银行", "956055"), "江西", "江西银行股份有限公司"),
    (("九江银行", "95316"), "九江", "九江银行股份有限公司"),
    (("河北银行",), "河北", "河北银行股份有限公司"),
    (("大连银行",), "大连", "大连银行股份有限公司"),
    (("微众银行",), "微众", "深圳前海微众银行股份有限公司"),
    (("网商银行",), "网商", "浙江网商银行股份有限公司"),
    # 知名农商行（具体地区优先于通用农商行）
    (("杭州联合农村商业银行", "杭州联合银行"), "杭联", "杭州联合农村商业银行股份有限公司"),
    (("浙江萧山农村商业银行", "萧山农商银行", "萧山农商行"), "萧山农商", "浙江萧山农村商业银行股份有限公司"),
    (("丽水莲都农村商业银行", "莲都农村商业银行", "浙江农村商业联合银行"), "农商", "浙江丽水莲都农村商业银行股份有限公司"),
    (("北京农村商业银行", "北京农商银行", "北京农商行"), "北农商", "北京农村商业银行股份有限公司"),
    (("上海农村商业银行", "上海农商银行", "上海农商行"), "沪农商", "上海农村商业银行股份有限公司"),
    (("广州农村商业银行", "广州农商银行", "广州农商行"), "广农商", "广州农村商业银行股份有限公司"),
    (("深圳农村商业银行", "深圳农商银行", "深圳农商行"), "深农商", "深圳农村商业银行股份有限公司"),
    (("重庆农村商业银行", "重庆农商银行", "重庆农商行"), "渝农商", "重庆农村商业银行股份有限公司"),
    (("成都农商银行", "成都农村商业银行"), "蓉农商", "成都农商银行股份有限公司"),
    (("东莞农村商业银行", "东莞农商银行"), "莞农商", "东莞农村商业银行股份有限公司"),
    (("顺德农村商业银行", "顺德农商银行"), "顺农商", "广东顺德农村商业银行股份有限公司"),
    (("江南农村商业银行", "江南农商银行"), "江南农商", "江苏江南农村商业银行股份有限公司"),
    (("常熟农村商业银行", "常熟农商银行"), "常熟农商", "江苏常熟农村商业银行股份有限公司"),
    (("苏州农村商业银行", "苏州农商银行"), "苏农商", "江苏苏州农村商业银行股份有限公司"),
    # 常见外资银行（中国）
    (("汇丰银行", "HSBC"), "汇丰", "汇丰银行（中国）有限公司"),
    (("渣打银行", "StandardChartered"), "渣打", "渣打银行（中国）有限公司"),
    (("花旗银行", "Citibank"), "花旗", "花旗银行（中国）有限公司"),
    (("东亚银行", "BEA"), "东亚", "东亚银行（中国）有限公司"),
    (("星展银行", "DBS"), "星展", "星展银行（中国）有限公司"),
    (("恒生银行", "HangSeng"), "恒生", "恒生银行（中国）有限公司"),
    (("瑞穗银行", "Mizuho"), "瑞穗", "瑞穗银行（中国）有限公司"),
    (("三菱日联银行", "MUFG"), "三菱日联", "三菱日联银行（中国）有限公司"),
    (("三井住友银行", "SMBC"), "三井住友", "三井住友银行（中国）有限公司"),
    (("摩根大通银行", "JPMorgan"), "摩根大通", "摩根大通银行（中国）有限公司"),
    (("德意志银行", "DeutscheBank"), "德意志", "德意志银行（中国）有限公司"),
]

# 仅在 PDF 页眉里完全没有写银行名称时，按文件名关键字兜底识别（绝不用于正文）
FILENAME_BANK_ALIASES: List[Tuple[Tuple[str, ...], str, str]] = [
    (("工商", "工行"), "工商", "中国工商银行股份有限公司"),
    (("农业", "农行"), "农行", "中国农业银行股份有限公司"),
    (("建设", "建行"), "建行", "中国建设银行股份有限公司"),
    (("中行", "中国银行"), "中行", "中国银行股份有限公司"),
    (("交通", "交行"), "交通", "交通银行股份有限公司"),
    (("邮储", "邮政"), "邮储", "中国邮政储蓄银行股份有限公司"),
    (("招商", "招行"), "招商", "招商银行股份有限公司"),
    (("浦发",), "浦发", "上海浦东发展银行股份有限公司"),
    (("中信",), "中信", "中信银行股份有限公司"),
    (("光大",), "光大", "中国光大银行股份有限公司"),
    (("华夏",), "华夏", "华夏银行股份有限公司"),
    (("民生",), "民生", "中国民生银行股份有限公司"),
    (("广发",), "广发", "广发银行股份有限公司"),
    (("兴业",), "兴业", "兴业银行股份有限公司"),
    (("平安",), "平安", "平安银行股份有限公司"),
    (("浙商",), "浙商", "浙商银行股份有限公司"),
    (("恒丰",), "恒丰", "恒丰银行股份有限公司"),
    (("渤海",), "渤海", "渤海银行股份有限公司"),
    (("杭州联合",), "杭联", "杭州联合农村商业银行股份有限公司"),
    (("北京农商",), "北农商", "北京农村商业银行股份有限公司"),
    (("上海农商",), "沪农商", "上海农村商业银行股份有限公司"),
    (("深圳农商",), "深农商", "深圳农村商业银行股份有限公司"),
    (("广州农商",), "广农商", "广州农村商业银行股份有限公司"),
    (("北京",), "北京", "北京银行股份有限公司"),
    (("上海",), "上海", "上海银行股份有限公司"),
    (("江苏",), "江苏", "江苏银行股份有限公司"),
    (("南京",), "南京", "南京银行股份有限公司"),
    (("宁波",), "宁波", "宁波银行股份有限公司"),
    (("杭州银行",), "杭州", "杭州银行股份有限公司"),
    (("湖州",), "湖州", "湖州银行股份有限公司"),
    (("温州银行",), "温州", "温州银行股份有限公司"),
    (("台州",), "台州", "台州银行股份有限公司"),
    (("绍兴",), "绍兴", "绍兴银行股份有限公司"),
    (("嘉兴",), "嘉兴", "嘉兴银行股份有限公司"),
    (("民泰",), "民泰", "浙江民泰商业银行股份有限公司"),
    (("泰隆",), "泰隆", "浙江泰隆商业银行股份有限公司"),
    (("稠州",), "稠州", "浙江稠州商业银行股份有限公司"),
    (("苏州银行",), "苏州", "苏州银行股份有限公司"),
    (("徽商",), "徽商", "徽商银行股份有限公司"),
    (("汇丰",), "汇丰", "汇丰银行（中国）有限公司"),
    (("渣打",), "渣打", "渣打银行（中国）有限公司"),
    (("花旗",), "花旗", "花旗银行（中国）有限公司"),
    (("东亚",), "东亚", "东亚银行（中国）有限公司"),
    (("星展",), "星展", "星展银行（中国）有限公司"),
    (("恒生",), "恒生", "恒生银行（中国）有限公司"),
    (("联合", "农商", "莲都"), "农商", "浙江丽水莲都农村商业银行股份有限公司"),
]

_REGION_PREFIXES = (
    "中国",
    "浙江省", "浙江", "江苏省", "江苏", "广东省", "广东", "福建省", "福建", "安徽省", "安徽",
    "山东省", "山东", "四川省", "四川", "湖北省", "湖北", "湖南省", "湖南", "河南省", "河南",
    "河北省", "河北", "北京市", "北京", "上海市", "上海", "天津市", "天津", "重庆市", "重庆",
    "杭州市", "杭州", "温州市", "温州", "丽水市", "丽水", "宁波市", "宁波", "嘉兴市", "嘉兴",
    "湖州市", "湖州", "绍兴市", "绍兴", "金华市", "金华", "台州市", "台州", "衢州市", "衢州",
    "舟山市", "舟山", "苏州市", "苏州", "南京市", "南京", "无锡市", "无锡", "深圳市", "深圳",
    "广州市", "广州", "成都市", "成都", "武汉市", "武汉",
)

_COMPANY_SUFFIXES = (
    "企业管理咨询合伙企业（有限合伙）",
    "企业管理合伙企业（有限合伙）",
    "投资管理合伙企业（有限合伙）",
    "股权投资合伙企业（有限合伙）",
    "管理合伙企业（有限合伙）",
    "合伙企业（有限合伙）",
    "（有限合伙）",
    "企业管理咨询有限公司",
    "企业管理有限公司",
    "数字科技有限公司",
    "信息科技有限公司",
    "网络科技有限公司",
    "智能科技有限公司",
    "电子科技有限公司",
    "电子商务有限公司",
    "供应链管理有限公司",
    "投资管理有限公司",
    "资产管理有限公司",
    "建筑工程有限公司",
    "文化传媒有限公司",
    "科技有限公司",
    "商贸有限公司",
    "贸易有限公司",
    "实业有限公司",
    "咨询有限公司",
    "物流有限公司",
    "机电有限公司",
    "股份有限公司",
    "有限责任公司",
    "有限公司",
    "合伙企业",
)


def extract_company_short(company: str, fallback: str = "") -> str:
    """从单位全称提取简洁的 2~6 字公司简称用于索引号。"""
    s = normalize_company_name(company)
    if not s:
        return fallback.strip()
    changed = True
    while changed:
        changed = False
        for suf in _COMPANY_SUFFIXES:
            if s.endswith(suf) and len(s) > len(suf):
                s = s[: -len(suf)]
                changed = True
                break
    for pre in _REGION_PREFIXES:
        if s.startswith(pre) and len(s) - len(pre) >= 2:
            s = s[len(pre) :]
            break
    s = s.strip("（）() ")
    return s or fallback.strip()


def _extract_generic_bank(cleaned: str) -> Tuple[str, str]:
    """对字典未收录的地方农商行/村镇银行/城商行自动提取简称与全称。"""
    for m in GENERIC_BANK_RE.finditer(cleaned):
        cand = m.group(1)
        # 跳过“开户银行”“交易银行”“企业银行”等非实体称谓
        if cand in ("开户银行", "交易银行", "企业银行", "网上银行", "电子银行", "手机银行", "银行"):
            continue
        if any(cand.startswith(p) for p in ("对方", "对手", "收款", "付款", "开户", "企业", "网上", "电子", "手机")):
            continue
        legal = cand if cand.endswith("股份有限公司") or "信用" in cand else f"{cand}股份有限公司"
        short = (
            cand.replace("股份有限公司", "")
            .replace("农村商业银行", "农商")
            .replace("农村信用合作联社", "农信")
            .replace("农村信用社", "农信")
            .replace("村镇银行", "村镇")
            .replace("商业银行", "")
            .replace("银行", "")
        )
        short = short[-4:] if len(short) > 4 else (short or "银行")
        return short, legal
    return "", ""


def identify_bank(branch: str, header_text: str, filename: str = "") -> Tuple[str, str]:
    """按「开户行 -> 页眉去空格文本 -> 通用地方银行提取 -> 文件名别名」顺序识别银行，绝不扫交易正文。"""
    for raw in (branch, header_text):
        cleaned = re.sub(r"\s+", "", raw or "")
        if not cleaned:
            continue
        for keys, short, legal in BANK_TABLE:
            if any(k in cleaned for k in keys):
                return short, legal

    # 字典未命中时，先从开户行/页眉自动提取地方农商行或城商行全称
    for raw in (branch, header_text):
        cleaned = re.sub(r"\s+", "", raw or "")
        if not cleaned:
            continue
        short, legal = _extract_generic_bank(cleaned)
        if short and legal:
            return short, legal

    fname = re.sub(r"\s+", "", filename or "")
    if fname:
        for keys, short, legal in BANK_TABLE:
            if any(k in fname for k in keys):
                return short, legal
        for keys, short, legal in FILENAME_BANK_ALIASES:
            if any(k in fname for k in keys):
                return short, legal
    return "", ""


def suggest_confirm_header(bank_short: str, bank_legal: str, branch: str) -> str:
    """根据开户行推断标准银行函证抬头。"""
    branch = (branch or "").strip()
    if not bank_legal:
        return branch
    # 农商行、民泰、交通、外资行等实务中常直接抬头至法人全称
    if bank_short in ("农商", "民泰", "交通") or bank_legal.endswith("（中国）有限公司"):
        return bank_legal
    tail = ""
    if branch:
        b = branch
        for keys, short, _legal in BANK_TABLE:
            if short == bank_short:
                for k in sorted(keys, key=len, reverse=True):
                    if k in b:
                        b = b.split(k, 1)[1]
                        break
                break
        b = b.replace("股份有限公司", "").strip("-— ")
        m = re.search(r"([\u4e00-\u9fff]{2,8}?(分行|支行))", b)
        if m:
            tail = m.group(1)
            if tail.endswith("分行") and "支行" in b:
                m2 = re.search(r"([\u4e00-\u9fff]{2,10}?支行)", b.split("分行", 1)[1])
                if m2:
                    sub = m2.group(1)
                    city = re.match(r"([\u4e00-\u9fff]{2})", m.group(1))
                    if city and not sub.startswith(city.group(1)):
                        tail = city.group(1) + sub
                    else:
                        tail = sub
    return bank_legal + tail


# ----------------------------------------------------------------------
# PDF 读取（含旋转页面坐标还原 + 加密检测 + 可选 OCR 兜底）
# ----------------------------------------------------------------------
def _split_multi_field_line(cell: Cell) -> List[Cell]:
    """仅当一行内含多个「标签：值」且以 2+ 空白分隔时拆分，不破坏「账  号：」「户    名：」这类字间空格。"""
    if "  " not in cell.text and "\t" not in cell.text:
        return [cell]
    if len(re.findall(r"[：:]", cell.text)) < 2:
        return [cell]
    split_points = [
        m.start()
        for m in re.finditer(
            r"(?<=\s{2})(?:[\u4e00-\u9fff/]{2,10}|[A-Za-z][A-Za-z .]{2,16})\s*[：:]",
            cell.text,
        )
    ]
    if not split_points:
        return [cell]
    bounds = [0] + split_points + [len(cell.text)]
    total_len = max(1, len(cell.text))
    width = cell.x1 - cell.x0
    out: List[Cell] = []
    for s_idx, e_idx in zip(bounds, bounds[1:]):
        seg = cell.text[s_idx:e_idx].strip()
        if not seg:
            continue
        x0 = cell.x0 + width * (s_idx / total_len)
        x1 = cell.x0 + width * (e_idx / total_len)
        out.append(Cell(cell.page, x0, cell.y0, x1, cell.y1, seg))
    return out or [cell]


def load_pdf_pages(path: str) -> List[PageData]:
    doc = fitz.open(path)
    try:
        if doc.needs_pass:
            raise PermissionError("PDF 已加密需要密码，请先解除密码后重新导入")
        pages: List[PageData] = []
        for pi, pg in enumerate(doc):
            rot_m = pg.rotation_matrix if pg.rotation else None

            def _vis(bbox):
                r = fitz.Rect(bbox)
                if rot_m is not None:
                    r = r * rot_m
                    r.normalize()
                return r.x0, r.y0, r.x1, r.y1

            lines: List[Cell] = []
            d = pg.get_text("dict")
            for b in d.get("blocks", []):
                for l in b.get("lines", []):
                    t = "".join(s.get("text", "") for s in l.get("spans", []))
                    if t.strip():
                        x0, y0, x1, y1 = _vis(l["bbox"])
                        base_cell = Cell(pi, x0, y0, x1, y1, t.strip())
                        lines.extend(_split_multi_field_line(base_cell))
            words: List[Cell] = []
            for w in pg.get_text("words"):
                if str(w[4]).strip():
                    x0, y0, x1, y1 = _vis(w[:4])
                    words.append(Cell(pi, x0, y0, x1, y1, w[4]))
            lines.sort(key=lambda c: (round(c.y0), c.x0))
            words.sort(key=lambda c: (round(c.y0), c.x0))
            pages.append(PageData(pi, lines, words))
        return pages
    finally:
        doc.close()


_OCR_ENGINE = None


def _try_ocr_pdf_pages(path: str) -> Tuple[List[PageData], Optional[str]]:
    """对无文字层的扫描件 PDF 尝试使用本地 RapidOCR 识别首尾页。"""
    global _OCR_ENGINE
    try:
        from rapidocr_onnxruntime import RapidOCR  # type: ignore
    except ImportError:
        return [], "未安装本地 OCR 组件"

    if _OCR_ENGINE is None:
        _OCR_ENGINE = RapidOCR()

    doc = fitz.open(path)
    pages: List[PageData] = []
    try:
        idxs = [0] if doc.page_count == 1 else sorted({0, doc.page_count - 1})
        for pi in idxs:
            pg = doc[pi]
            pix = pg.get_pixmap(dpi=200)
            img_bytes = pix.tobytes("png")
            res, _ = _OCR_ENGINE(img_bytes)
            lines: List[Cell] = []
            words: List[Cell] = []
            scale = 72.0 / 200.0
            for item in res or []:
                box, txt, _score = item
                txt = str(txt or "").strip()
                if not txt:
                    continue
                xs = [pt[0] * scale for pt in box]
                ys = [pt[1] * scale for pt in box]
                c = Cell(pi, min(xs), min(ys), max(xs), max(ys), txt)
                lines.extend(_split_multi_field_line(c))
                for tok in re.split(r"\s+", txt):
                    if tok:
                        words.append(Cell(pi, c.x0, c.y0, c.x1, c.y1, tok))
            lines.sort(key=lambda c: (round(c.y0), c.x0))
            words.sort(key=lambda c: (round(c.y0), c.x0))
            pages.append(PageData(pi, lines, words))
    finally:
        doc.close()
    return pages, None


# ----------------------------------------------------------------------
# 标签-值 识别
# ----------------------------------------------------------------------
def _strip_label(norm: str, label: str) -> Optional[str]:
    if not norm.startswith(label):
        return None
    rest = norm[len(label) :]
    if rest.startswith(":"):
        rest = rest[1:]
    return rest


def _clean_money_token(text: str) -> str:
    t = re.sub(r"\s+", "", text or "").lstrip(":：")
    t = re.sub(r"^(?:RMB|CNY|USD|HKD|EUR|GBP|JPY|¥|￥|\$)+", "", t, flags=re.IGNORECASE)
    t = re.sub(r"(?:元|人民币|CNY|RMB|\(贷\)|（贷）|\(借\)|（借）|CR|DR)+$", "", t, flags=re.IGNORECASE)
    return t


def _validate_account(text: str) -> Optional[str]:
    t = re.sub(r"\s+", "", text or "")
    t = t.replace("：", ":").lstrip(":")
    m = re.match(r"^(\d[\d\-]{6,40}\d)(?:$|[^\d])", t)
    if not m:
        return None
    digits = m.group(1).replace("-", "")
    if not (8 <= len(digits) <= 32):
        return None
    if re.fullmatch(r"20\d{6}", digits):
        return None
    return digits


def _validate_name(text: str) -> Optional[str]:
    t = re.sub(r"\s+", "", text or "").lstrip(":：")
    if len(t) < 4 or not CJK_RE.search(t):
        return None
    if t.endswith(":") or t.endswith("："):
        return None
    if any(k in t for k in ("页码", "年份", "币种", "账号", "开户", "日期", "交易")):
        return None
    return t


def _validate_branch(text: str) -> Optional[str]:
    t = re.sub(r"\s+", "", text or "").lstrip(":：")
    if not t or not CJK_RE.search(t):
        return None
    if any(k in t for k in ("银行", "支行", "分行", "营业部", "信用社", "联社")):
        return t
    return None


def _validate_currency(text: str) -> Optional[str]:
    t = re.sub(r"\s+", "", text or "").lstrip(":：").upper()
    if not t:
        return None
    if t in ("RMB", "CNY", "人民币", "156") or t.startswith("人民币") or "人民币" in t:
        return "人民币"
    mapping = {
        "USD": "美元", "美元": "美元",
        "EUR": "欧元", "欧元": "欧元",
        "HKD": "港币", "港币": "港币", "港元": "港币",
        "JPY": "日元", "日元": "日元",
        "GBP": "英镑", "英镑": "英镑",
    }
    for k, v in mapping.items():
        if t.startswith(k) or k in t:
            return v
    return None


def _validate_money(text: str) -> Optional[float]:
    t = _clean_money_token(text)
    if MONEY_RE.match(t):
        return float(t.replace(",", "").replace("+", ""))
    return None


def _validate_money_labeled(text: str) -> Optional[float]:
    """标签后的金额允许 0~2 位小数及币种符号（如「期末余额：324020.8」「期末余额：¥100,000.00」）。"""
    t = _clean_money_token(text)
    if MONEY_LOOSE_RE.match(t):
        return float(t.replace(",", "").replace("+", ""))
    return None


def find_labeled_value(
    lines: Sequence[Cell],
    labels: Sequence[str],
    validator: Callable[[str], Optional[object]],
) -> Tuple[Optional[object], Optional[Cell]]:
    for label in labels:
        for c in lines:
            n = c.norm
            idx = n.find(label)
            if idx < 0:
                continue
            prefix = n[:idx]
            if prefix and (prefix.endswith(NEG_PREFIX) or len(prefix) > 1):
                continue
            rest = _strip_label(n[idx:], label)
            if rest is None:
                continue
            if rest:
                v = validator(rest)
                if v is not None:
                    return v, c
            # 同一行右侧最近的单元格
            same_row = [
                o
                for o in lines
                if o is not c
                and o.page == c.page
                and abs(o.yc - c.yc) <= max(c.h, o.h) * 0.75
                and o.x0 >= c.x1 - 3
            ]
            same_row.sort(key=lambda o: o.x0)
            for o in same_row[:3]:
                v = validator(o.text)
                if v is not None:
                    return v, o
            # 下方紧邻
            below = [
                o
                for o in lines
                if o is not c
                and o.page == c.page
                and 0 <= o.y0 - c.y1 <= c.h * 2.2
                and o.x1 >= c.x0 - 5
                and o.x0 <= c.x1 + 60
            ]
            below.sort(key=lambda o: (o.y0, abs(o.x0 - c.x0)))
            for o in below[:2]:
                v = validator(o.text)
                if v is not None:
                    return v, o
    return None, None


def _extract_header_lines(pg: PageData) -> List[Cell]:
    """提取首页表头以上的区域（用于识别银行名称与账期，避免受正文对手行干扰）。"""
    table_ys = [
        c.y0
        for c in pg.lines
        if TABLE_START_RE.match(c.norm) or BALANCE_HEADER_RE.match(c.norm)
    ]
    if table_ys:
        cutoff = min(table_ys) - 2.0
        hdr = [c for c in pg.lines if c.y0 < cutoff]
        if hdr:
            return hdr
    return pg.lines[:16]


def _extract_period(header_lines: Sequence[Cell]) -> str:
    joined = " ".join(c.text for c in header_lines)
    m = DATE_RANGE_RE.search(joined)
    if m:
        y1, m1, d1, y2, m2, d2 = m.groups()
        return f"{y1}-{int(m1):02d}-{int(d1):02d} 至 {y2}-{int(m2):02d}-{int(d2):02d}"
    dates = []
    for c in header_lines:
        for dm in re.finditer(r"(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", c.text):
            dates.append(f"{dm.group(1)}-{int(dm.group(2)):02d}-{int(dm.group(3)):02d}")
    uniq = sorted(set(dates))
    if len(uniq) >= 2:
        return f"{uniq[0]} 至 {uniq[-1]}"
    if len(uniq) == 1:
        return uniq[0]
    ym = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月", joined)
    if ym:
        return f"{ym.group(1)}-{int(ym.group(2)):02d}"
    return ""


# ----------------------------------------------------------------------
# 交易明细表：余额链投票 + 表头列定位双重引擎
# ----------------------------------------------------------------------
@dataclass
class TxnRow:
    page: int
    y: float
    date: str
    balance: float


def _date_of(text: str) -> Optional[str]:
    t = text.strip()
    m = DATE_HEAD_RE.match(t)
    if not m:
        return None
    y = m.group(1)
    if m.group(2) is not None:
        mo, d = m.group(3), m.group(4)
    else:
        mo, d = m.group(5), m.group(6)
    if not (1 <= int(mo) <= 12 and 1 <= int(d) <= 31):
        return None
    return f"{y}-{int(mo):02d}-{int(d):02d}"


@dataclass
class _MoneyRow:
    page: int
    yc: float
    items: List[Tuple[Cell, float]]
    date: str = ""


def _group_money_rows(pages: Sequence[PageData]) -> List[_MoneyRow]:
    out: List[_MoneyRow] = []
    for pg in pages:
        money = [(w, _validate_money(w.text)) for w in pg.words]
        money = [(w, v) for w, v in money if v is not None]
        dates = [(w, _date_of(w.text)) for w in pg.words]
        dates = [(w, d) for w, d in dates if d]
        if not money:
            continue
        money.sort(key=lambda t: t[0].yc)
        hs = sorted(w.h for w, _ in money)
        tol = max(2.0, hs[len(hs) // 2] * 0.55)
        rows: List[_MoneyRow] = []
        for w, v in money:
            if rows and abs(rows[-1].yc - w.yc) <= tol:
                rows[-1].items.append((w, v))
            else:
                rows.append(_MoneyRow(pg.index, w.yc, [(w, v)]))
        for r in rows:
            r.items.sort(key=lambda t: t[0].x0)
            same = [d for w, d in dates if abs(w.yc - r.yc) <= tol * 1.6]
            if same:
                r.date = same[0]
        out.extend(rows)
    return out


def _overlap(a: Cell, b: Cell) -> bool:
    return (
        min(a.x1, b.x1) - max(a.x0, b.x0) > -2
        or abs(a.xc - b.xc) < 12
        or abs(a.x1 - b.x1) < 4
    )


def extract_txn_rows_by_chain(
    pages: Sequence[PageData], opening: Optional[float] = None
) -> Tuple[List[TxnRow], int]:
    """余额链投票：余额(i) - 余额(i-1) 必等于本行（或上一行）某个发生额，据此锁定余额列。"""
    mrows = _group_money_rows(pages)
    if not mrows:
        return [], 0
    votes: List[Tuple[int, float, float]] = []

    def _vote(b: Cell) -> None:
        votes.append((b.page, b.xc, b.x1))

    for prev, cur in zip(mrows, mrows[1:]):
        if not prev.date and not cur.date:
            continue
        pool = [v for _, v in cur.items] + [v for _, v in prev.items]
        for bw, bv in cur.items:
            for pw, pv in prev.items:
                if not _overlap(bw, pw):
                    continue
                diff = round(abs(bv - pv), 2)
                if diff < 0.005:
                    continue
                hits = [a for a in pool if abs(abs(a) - diff) < 0.005]
                if len(hits) >= 1 and not (
                    len(hits) == 1
                    and (abs(abs(bv) - diff) < 0.005 or abs(abs(pv) - diff) < 0.005)
                ):
                    _vote(bw)
                    _vote(pw)
    if opening is not None:
        for r in mrows:
            if r.date:
                vals = [v for _, v in r.items]
                for bw, bv in r.items:
                    diff = round(abs(bv - opening), 2)
                    if diff > 0.005 and any(
                        abs(abs(a) - diff) < 0.005 for a in vals if a is not bv
                    ):
                        _vote(bw)
                break
    if not votes:
        return [], 0
    best_center: Optional[Tuple[float, float]] = None
    best_count = 0
    for _, xc, x1 in votes:
        cnt = sum(
            1 for _, xc2, x12 in votes if abs(xc2 - xc) < 14 or abs(x12 - x1) < 3
        )
        if cnt > best_count:
            best_count, best_center = cnt, (xc, x1)
    assert best_center is not None
    cxc, cx1 = best_center
    rows: List[TxnRow] = []
    for r in mrows:
        cand = [
            (w, v)
            for w, v in r.items
            if abs(w.xc - cxc) < 14 or abs(w.x1 - cx1) < 3
        ]
        if not cand:
            continue
        _w, v = min(cand, key=lambda t: min(abs(t[0].xc - cxc), abs(t[0].x1 - cx1)))
        if r.date:
            rows.append(TxnRow(r.page, r.yc, r.date, v))
    return rows, best_count


def extract_txn_rows(pages: Sequence[PageData]) -> List[TxnRow]:
    rows: List[TxnRow] = []
    bal_hdr: Optional[Cell] = None
    amt_hdrs: List[Cell] = []
    date_hdr: Optional[Cell] = None
    for pg in pages:
        page_bal = [c for c in pg.lines if BALANCE_HEADER_RE.match(c.norm)]
        if not page_bal:
            page_bal = [c for c in pg.words if BALANCE_HEADER_RE.match(c.norm)]
        if page_bal:
            bal_hdr = page_bal[0]
            hy = bal_hdr.yc
            amt_hdrs = [
                c
                for c in pg.lines
                if AMOUNT_HEADER_RE.search(c.norm)
                and len(c.norm) <= 12
                and not re.search(r"\d", c.norm)
                and abs(c.yc - hy) <= 12
                and c is not bal_hdr
                and not BALANCE_HEADER_RE.match(c.norm)
            ]
            dh = [
                c
                for c in pg.lines
                if DATE_HEADER_RE.search(c.norm)
                and len(c.norm) <= 14
                and abs(c.yc - hy) <= 25
            ]
            date_hdr = dh[0] if dh else None
        if bal_hdr is None:
            continue
        header_y = bal_hdr.y1 if page_bal else -1

        money_words = []
        for w in pg.words:
            v = _validate_money(w.text)
            if v is not None and w.y0 >= header_y - 1:
                money_words.append((w, v))
        date_words = []
        for w in pg.words:
            dt = _date_of(w.text)
            if dt and w.y0 >= header_y - 1:
                date_words.append((w, dt))
        if not date_words:
            continue
        date_words.sort(key=lambda t: (t[0].y0, t[0].x0))
        used_y: List[float] = []
        candidates = [bal_hdr] + amt_hdrs
        for dw, dt in date_words:
            if date_hdr is not None and abs(dw.xc - date_hdr.xc) > max(
                60.0, (date_hdr.x1 - date_hdr.x0) * 2.5
            ):
                continue
            if any(abs(dw.yc - uy) < dw.h * 0.6 for uy in used_y):
                continue
            row_money = [
                (w, v)
                for w, v in money_words
                if abs(w.yc - dw.yc) <= max(dw.h, w.h) * 0.7
            ]
            best = None
            for w, v in row_money:
                nearest = min(candidates, key=lambda h: abs(h.xc - w.xc))
                if nearest is bal_hdr:
                    dist = abs(bal_hdr.xc - w.xc)
                    if best is None or dist < best[0]:
                        best = (dist, v)
            if best is not None:
                used_y.append(dw.yc)
                rows.append(TxnRow(pg.index, dw.yc, dt, best[1]))
    return rows


def pick_closing_from_rows(rows: Sequence[TxnRow]) -> Tuple[Optional[float], str, str]:
    """返回 (期末余额, 最后交易日期, 排序方向说明)。"""
    if not rows:
        return None, "", ""
    inc = dec = 0
    for a, b in zip(rows, rows[1:]):
        if b.date > a.date:
            inc += 1
        elif b.date < a.date:
            dec += 1
    max_date = max(r.date for r in rows)
    same = [r for r in rows if r.date == max_date]
    if dec > inc:
        chosen = same[0]
        direction = "倒序"
    else:
        chosen = same[-1]
        direction = "正序"
    return chosen.balance, max_date, direction


# ----------------------------------------------------------------------
# 银企余额对账单（单页多账户汇总表，无流水日期列）识别
# ----------------------------------------------------------------------
def _try_parse_balance_summary_table(
    pages: Sequence[PageData], source_path: Path, used_ocr: bool
) -> List[StatementRecord]:
    """识别《银企余额对账单》这类表头含「账号 + 余额」且无交易日期列的多账户汇总表。"""
    records: List[StatementRecord] = []
    first_header_lines = _extract_header_lines(pages[0])
    header_text = "\n".join(c.text for c in first_header_lines)
    page_company_raw, _ = find_labeled_value(first_header_lines, NAME_LABELS, _validate_name)
    page_company = normalize_company_name(str(page_company_raw or ""))
    page_branch_raw, _ = find_labeled_value(first_header_lines, BRANCH_LABELS, _validate_branch)
    page_branch = str(page_branch_raw or "")
    page_period = _extract_period(first_header_lines)
    short, legal = identify_bank(page_branch, header_text, source_path.name)
    confirm_hdr = suggest_confirm_header(short, legal, page_branch)

    for pg in pages:
        # 同时兼容逐单元格 lines 与同行合并时的 words 拆分
        pool = list(pg.lines) + list(pg.words)
        acct_hdrs = [c for c in pool if ACCOUNT_COL_HEADER_RE.match(c.norm)]
        bal_hdrs = [c for c in pool if BALANCE_HEADER_RE.match(c.norm)]
        if not acct_hdrs or not bal_hdrs:
            continue
        # 寻找同一行的「账号」+「余额」列头，且该行不含交易日期列
        pair: Optional[Tuple[Cell, Cell]] = None
        for ah in acct_hdrs:
            for bh in bal_hdrs:
                if abs(ah.yc - bh.yc) <= 15 and abs(ah.xc - bh.xc) > 20:
                    same_hdr_row = [c for c in pool if abs(c.yc - ah.yc) <= 15]
                    if any(DATE_HEADER_RE.search(c.norm) for c in same_hdr_row):
                        continue
                    pair = (ah, bh)
                    break
            if pair:
                break
        if pair is None:
            continue

        ah, bh = pair
        hy = max(ah.y1, bh.y1)
        same_hdr_row = [c for c in pool if abs(c.yc - ah.yc) <= 15]
        name_hdr = next((c for c in same_hdr_row if NAME_COL_HEADER_RE.match(c.norm)), None)
        cur_hdr = next((c for c in same_hdr_row if CURRENCY_COL_HEADER_RE.match(c.norm)), None)
        other_amt_hdrs = [
            c
            for c in same_hdr_row
            if c is not bh
            and abs(c.xc - bh.xc) > 15
            and (AMOUNT_HEADER_RE.search(c.norm) or BALANCE_HEADER_RE.match(c.norm))
        ]
        money_hdrs = [bh] + other_amt_hdrs

        below = [c for c in pg.words if c.y0 >= hy - 1]
        acct_cells: List[Tuple[Cell, str]] = []
        seen_acct_y: List[float] = []
        for c in below:
            acc = _validate_account(c.text)
            if not acc:
                continue
            aligned = (
                abs(c.xc - ah.xc) <= max(90.0, (ah.x1 - ah.x0) * 3.5)
                or abs(c.x0 - ah.x0) <= 50.0
            )
            if aligned and not any(abs(c.yc - uy) < 4.0 for uy in seen_acct_y):
                seen_acct_y.append(c.yc)
                acct_cells.append((c, acc))
        if not acct_cells:
            continue

        for ac_cell, acc in acct_cells:
            row_cells = [
                c
                for c in below
                if abs(c.yc - ac_cell.yc) <= max(ac_cell.h, c.h) * 0.85
            ]
            best_bal: Optional[Tuple[float, float]] = None
            for c in row_cells:
                val = _validate_money_labeled(c.text)
                if val is None or c is ac_cell:
                    continue
                nearest = min(money_hdrs, key=lambda h: abs(h.xc - c.xc))
                if nearest is bh:
                    dist = min(abs(bh.xc - c.xc), abs(bh.x0 - c.x0), abs(bh.x1 - c.x1))
                    if best_bal is None or dist < best_bal[0]:
                        best_bal = (dist, val)
            if best_bal is None:
                continue

            row_comp = page_company
            if name_hdr is not None:
                cand_names = [
                    c for c in row_cells
                    if (abs(c.xc - name_hdr.xc) <= max(95.0, (name_hdr.x1 - name_hdr.x0) * 3.5) or abs(c.x0 - name_hdr.x0) <= 50.0)
                    and _validate_name(c.text)
                ]
                if cand_names:
                    row_comp = normalize_company_name(cand_names[0].text)

            row_cur = "人民币"
            if cur_hdr is not None:
                cand_curs = [
                    _validate_currency(c.text)
                    for c in row_cells
                    if abs(c.xc - cur_hdr.xc) <= max(55.0, (cur_hdr.x1 - cur_hdr.x0) * 2.5)
                    or abs(c.x0 - cur_hdr.x0) <= 35.0
                ]
                cand_curs = [v for v in cand_curs if v]
                if cand_curs:
                    row_cur = str(cand_curs[0])

            rec = StatementRecord(
                source_file=str(source_path),
                pages=str(pg.index + 1),
                company=row_comp,
                account_no=acc,
                branch=page_branch,
                bank_name=legal,
                bank_short=short,
                currency=row_cur,
                period=page_period,
                closing_balance=best_bal[1],
                balance_source="余额对账单汇总表",
                confirm_header=confirm_hdr,
                company_short=extract_company_short(row_comp, fallback=source_path.parent.name),
            )
            if used_ocr:
                rec.notes.append("通过扫描件 OCR 识别，请重点核对金额与账号")
            if not rec.company:
                rec.notes.append("未识别到户名")
            if not rec.bank_short:
                rec.notes.append("未识别到银行，请手动补充函证抬头")
            if not rec.company or not rec.bank_short or used_ocr:
                rec.status = "需核对"
            records.append(rec)

    return records


# ----------------------------------------------------------------------
# 主识别流程 + 批量扫描 + Excel 导出
# ----------------------------------------------------------------------
def _split_by_account(pages: Sequence[PageData]) -> List[Tuple[str, List[PageData]]]:
    segs: List[Tuple[str, List[PageData]]] = []
    cur_acct = ""
    for pg in pages:
        acct, _ = find_labeled_value(pg.lines, ACCOUNT_LABELS, _validate_account)
        acct = str(acct or "")
        if acct and acct != cur_acct and segs and cur_acct:
            segs.append((acct, [pg]))
            cur_acct = acct
            continue
        if not segs:
            segs.append((acct, [pg]))
            cur_acct = acct
        else:
            if acct and not segs[-1][0]:
                segs[-1] = (acct, segs[-1][1])
                cur_acct = acct
            segs[-1][1].append(pg)
    return segs


def _fallback_account(pages: Sequence[PageData]) -> Optional[str]:
    counts: Dict[str, int] = {}
    for pg in pages:
        seen = set()
        for c in pg.lines:
            if c.y0 > 200:
                continue
            for m in re.finditer(r"\d{10,30}", c.norm):
                s = m.group(0)
                if re.fullmatch(r"20\d{6}", s) or s in seen:
                    continue
                seen.add(s)
                counts[s] = counts.get(s, 0) + 1
    if not counts:
        return None
    return max(counts.items(), key=lambda kv: (kv[1], len(kv[0])))[0]


def normalize_company_name(name: str) -> str:
    n = (name or "").strip()
    n = n.replace("(", "（").replace(")", "）")
    return n


def parse_statement_pdf(path: str, enable_ocr: bool = False) -> List[StatementRecord]:
    p = Path(path)
    try:
        pages = load_pdf_pages(str(p))
    except PermissionError as exc:
        rec = StatementRecord(source_file=str(p), status="失败")
        rec.notes.append(str(exc))
        return [rec]
    except Exception as exc:
        rec = StatementRecord(source_file=str(p), status="失败")
        rec.notes.append(f"PDF 读取失败：{exc}")
        return [rec]

    if not pages:
        rec = StatementRecord(source_file=str(p), status="失败")
        rec.notes.append("PDF 无页面内容")
        return [rec]

    used_ocr = False
    total_chars = sum(len(c.text) for pg in pages for c in pg.lines)
    if total_chars < 30:
        if enable_ocr:
            # Keep an OCR backend failure local to this PDF, just like a PDF read failure.
            try:
                ocr_pages, ocr_err = _try_ocr_pdf_pages(str(p))
            except Exception as exc:
                ocr_pages, ocr_err = [], f"OCR 执行失败：{exc}"
            if ocr_pages and sum(len(c.text) for pg in ocr_pages for c in pg.lines) >= 20:
                pages = ocr_pages
                used_ocr = True
            else:
                rec = StatementRecord(source_file=str(p), status="失败")
                rec.notes.append(
                    f"扫描件 PDF OCR 未识别出有效文字（{ocr_err or '文字过少'}），请手工填写"
                )
                return [rec]
        else:
            rec = StatementRecord(source_file=str(p), status="失败")
            rec.notes.append("PDF 无文字层（可能为扫描件），可勾选「扫描件 OCR 兜底」重试或手工填写")
            return [rec]

    # 优先检测「银企余额对账单」单页多账户汇总表
    summary_records = _try_parse_balance_summary_table(pages, p, used_ocr)
    if summary_records:
        return summary_records

    results: List[StatementRecord] = []
    for acct, seg_pages in _split_by_account(pages):
        rec = StatementRecord(source_file=str(p))
        rec.pages = (
            f"{seg_pages[0].index + 1}-{seg_pages[-1].index + 1}"
            if len(seg_pages) > 1
            else str(seg_pages[0].index + 1)
        )
        first_lines = seg_pages[0].lines
        header_lines = _extract_header_lines(seg_pages[0])
        header_text = "\n".join(c.text for c in header_lines)
        all_lines = [c for pg in seg_pages for c in pg.lines]
        full_seg_text = "\n".join(c.text for c in all_lines)

        if used_ocr:
            rec.notes.append("通过扫描件 OCR 识别，请重点核对金额与账号")

        rec.account_no = acct or (_fallback_account(seg_pages) or "")
        if not acct and rec.account_no:
            rec.notes.append("账号按页眉长数字推断，请核对")

        name, _ = find_labeled_value(first_lines, NAME_LABELS, _validate_name)
        if not name:
            name, _ = find_labeled_value(all_lines, NAME_LABELS, _validate_name)
        rec.company = normalize_company_name(str(name or ""))

        branch, _ = find_labeled_value(first_lines, BRANCH_LABELS, _validate_branch)
        rec.branch = str(branch or "")

        cur, _ = find_labeled_value(first_lines, CURRENCY_LABELS, _validate_currency)
        if cur:
            rec.currency = str(cur)

        rec.period = _extract_period(header_lines)

        opening, _ = find_labeled_value(first_lines, OPENING_LABELS, _validate_money_labeled)
        rows, _nvotes = extract_txn_rows_by_chain(
            seg_pages, float(opening) if opening is not None else None
        )
        method = "余额链"
        if not rows:
            rows = extract_txn_rows(seg_pages)
            method = "余额列"
        row_bal, last_date, direction = pick_closing_from_rows(rows)
        direction_desc = f"{method}{direction}" if direction else method
        lab_bal, _ = find_labeled_value(all_lines, CLOSING_LABELS, _validate_money_labeled)
        rec.last_txn_date = last_date

        if lab_bal is not None and row_bal is not None:
            if abs(float(lab_bal) - row_bal) < 0.005:
                rec.closing_balance = row_bal
                rec.balance_source = "期末余额标签+明细末行一致"
            else:
                rec.closing_balance = float(lab_bal)
                rec.balance_source = "期末余额标签"
                rec.notes.append(
                    f"明细末行余额 {row_bal:,.2f} 与期末余额标签 {float(lab_bal):,.2f} 不一致，请核对"
                )
        elif row_bal is not None:
            rec.closing_balance = row_bal
            rec.balance_source = f"明细末行余额（{direction_desc}）"
        elif lab_bal is not None:
            rec.closing_balance = float(lab_bal)
            rec.balance_source = "期末余额标签"
        elif opening is not None and ZERO_TXN_HINT_RE.search(full_seg_text):
            rec.closing_balance = float(opening)
            rec.balance_source = "无交易沿用期初余额"
            rec.notes.append("本期无交易记录，已沿用期初余额，请核对")
        else:
            rec.notes.append("未识别到期末余额")

        short, legal = identify_bank(rec.branch, header_text, p.name)
        rec.bank_short = short
        rec.bank_name = legal
        rec.confirm_header = suggest_confirm_header(short, legal, rec.branch)
        rec.company_short = extract_company_short(rec.company, fallback=p.parent.name)

        if not rec.account_no:
            rec.notes.append("未识别到账号")
        if not rec.company:
            rec.notes.append("未识别到户名")
        if not rec.bank_short:
            rec.notes.append("未识别到银行，请手动补充函证抬头")
        if not rec.account_no or rec.closing_balance is None or not rec.company or not rec.bank_short:
            rec.status = "需核对"
        elif any(k in n for n in rec.notes for k in ("不一致", "推断", "OCR", "沿用期初")):
            rec.status = "需核对"
        results.append(rec)
    return results


def assign_index_numbers(records: Sequence[StatementRecord]) -> None:
    """按公司自动生成「公司简称-银行简称-序号」索引号（已有手动索引号则保留）。"""
    counters: Dict[str, int] = {}
    used = {rec.index_no.strip() for rec in records if rec.index_no.strip()}
    for rec in records:
        if rec.index_no.strip():
            continue
        comp_key = rec.company or Path(rec.source_file).parent.name
        seq = counters.get(comp_key, 0) + 1
        c_short = rec.company_short or extract_company_short(
            rec.company, fallback=Path(rec.source_file).parent.name
        )
        b_short = rec.bank_short or "银行"
        candidate = f"{c_short}-{b_short}-{seq}"
        while candidate in used:
            seq += 1
            candidate = f"{c_short}-{b_short}-{seq}"
        rec.index_no = candidate
        counters[comp_key] = seq
        used.add(candidate)


def collect_pdf_files(paths: Sequence[str], recursive: bool = True) -> List[Path]:
    """从混合的文件/目录列表中收集并去重所有 .pdf 对账单文件。"""
    seen = set()
    files: List[Path] = []
    for raw in paths:
        p = Path(raw)
        if not p.exists():
            continue
        candidates = (
            sorted(p.rglob("*.pdf") if recursive else p.glob("*.pdf"))
            if p.is_dir()
            else ([p] if p.suffix.lower() == ".pdf" else [])
        )
        for item in candidates:
            resolved = str(item.resolve())
            if resolved not in seen:
                seen.add(resolved)
                files.append(item)
    return files


def scan_statements(
    paths: Sequence[str],
    recursive: bool = True,
    enable_ocr: bool = False,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> ScanSummary:
    pdf_files = collect_pdf_files(paths, recursive=recursive)
    summary = ScanSummary(total_files=len(pdf_files))
    for idx, pdf_path in enumerate(pdf_files, start=1):
        if progress_callback:
            progress_callback(idx, len(pdf_files), str(pdf_path))
        recs = parse_statement_pdf(str(pdf_path), enable_ocr=enable_ocr)
        summary.records.extend(recs)

    assign_index_numbers(summary.records)
    summary.total_records = len(summary.records)
    summary.succeeded = sum(1 for r in summary.records if r.status == "成功")
    summary.need_review = sum(1 for r in summary.records if r.status == "需核对")
    summary.failed = sum(1 for r in summary.records if r.status == "失败")
    return summary


def export_statements_to_excel(
    records: Sequence[StatementRecord], output_path: str
) -> str:
    """将识别结果导出为审计底稿风格 Excel（可直接导入《银行询证函批量生成工具》）。"""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "发函整理"

    header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    warn_fill = PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")
    fail_fill = PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")
    header_font = Font(name="宋体", size=10, bold=True, color="000000")
    body_font = Font(name="宋体", size=10, color="000000")
    warn_font = Font(name="宋体", size=10, color="92400E")
    fail_font = Font(name="宋体", size=10, color="991B1B")
    thin_side = Side(style="thin", color="BFBFBF")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # 前 6 列与《银行询证函批量生成工具》字段名 100% 自动匹配
    headers = [
        "单位名称",
        "银行余额",
        "银行账号",
        "函证抬头",
        "索引号",
        "币种",
        "开户行（对账单原值）",
        "对账期间",
        "末笔交易日期",
        "余额来源",
        "识别状态",
        "核对提示",
        "来源文件",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 22
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(1, col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for r_idx, rec in enumerate(records, start=2):
        currency_val = "人民币(CNY)" if rec.currency in ("人民币", "RMB", "CNY", "") else rec.currency
        row_vals = [
            rec.company,
            round(rec.closing_balance, 2) if rec.closing_balance is not None else None,
            str(rec.account_no or ""),
            rec.confirm_header,
            rec.index_no,
            currency_val,
            rec.branch,
            rec.period,
            rec.last_txn_date,
            rec.balance_source,
            rec.status,
            rec.note_text,
            Path(rec.source_file).name,
        ]
        ws.append(row_vals)
        ws.row_dimensions[r_idx].height = 20

        row_fill = warn_fill if rec.status == "需核对" else (fail_fill if rec.status == "失败" else None)
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(r_idx, col_idx)
            # This workbook exports values, never formulas from statement text.
            if c.data_type == "f":
                c.data_type = "s"
            c.border = border
            if row_fill is not None:
                c.fill = row_fill
            if col_idx == 11 and rec.status == "需核对":
                c.font = warn_font
            elif col_idx == 11 and rec.status == "失败":
                c.font = fail_font
            else:
                c.font = body_font

            if col_idx == 2:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif col_idx == 3:
                c.number_format = "@"
                c.alignment = Alignment(horizontal="left", vertical="center")
            elif col_idx in (5, 6, 9, 11):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center")

    col_widths = [34, 16, 26, 36, 15, 13, 28, 24, 13, 24, 10, 34, 28]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    # Sheet 2: 扫描汇总
    ws2 = wb.create_sheet(title="扫描汇总")
    ws2.append(["统计项目", "数值"])
    ws2.row_dimensions[1].height = 22
    for col_idx in (1, 2):
        c = ws2.cell(1, col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    total_bal = sum(r.closing_balance for r in records if r.closing_balance is not None)
    summary_rows = [
        ("识别账户总数", len(records)),
        ("自动识别成功", sum(1 for r in records if r.status == "成功")),
        ("需人工核对", sum(1 for r in records if r.status == "需核对")),
        ("识别失败", sum(1 for r in records if r.status == "失败")),
        ("已识别余额合计", round(total_bal, 2)),
    ]
    for r_idx, (k, v) in enumerate(summary_rows, start=2):
        ws2.append([k, v])
        ws2.row_dimensions[r_idx].height = 20
        c1, c2 = ws2.cell(r_idx, 1), ws2.cell(r_idx, 2)
        c1.font = body_font
        c2.font = body_font
        c1.border = border
        c2.border = border
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="right", vertical="center")
        if k == "已识别余额合计":
            c2.number_format = "#,##0.00"
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 20

    wb.save(out)
    wb.close()
    return str(out)
