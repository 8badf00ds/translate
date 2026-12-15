#!/usr/bin/env python3
"""Offline Chinese -> English translator for .xlsx workbooks.

Runtime dependencies: ctranslate2, sentencepiece, openpyxl.
No torch / transformers import is allowed in this module.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import time
from collections import Counter
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable, Iterable, Mapping, Protocol, Sequence

import ctranslate2
import sentencepiece as spm
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell

APP_NAME = "ExcelTranslator"
MODEL_DIR_RELATIVE = Path("models") / "zh-en"
DEFAULT_GLOSSARY_NAME = "glossary.json"
REQUIRED_MODEL_FILES = ("model.bin", "config.json", "source.spm", "target.spm")
MODEL_DATA_FILES = (
    "model.bin",
    "config.json",
    "shared_vocabulary.json",
    "source_vocabulary.txt",
    "target_vocabulary.txt",
    "vocabulary.json",
    "vocabulary.txt",
)

# Shipped with the tool. Users can override any entry in glossary.json.
# Keep entries multi-character to avoid accidentally rewriting unrelated words.
DEFAULT_GLOSSARY: dict[str, str] = {
    "产品名称": "Product Name",
    "产品描述": "Product Description",
    "客户名称": "Customer Name",
    "供应商名称": "Supplier Name",
    "合同金额": "Contract Amount",
    "订单金额": "Order Amount",
    "合同编号": "Contract No.",
    "订单编号": "Order No.",
    "负责人": "Owner",
    "备注": "Remarks",
    "状态": "Status",
    "已完成": "Completed",
    "进行中": "In Progress",
    "未开始": "Not Started",
    "待定": "TBD",
    "不适用": "N/A",
    "截止日期": "Due Date",
    "交付日期": "Delivery Date",
    "创建日期": "Created Date",
    "更新时间": "Updated At",
    "数量": "Quantity",
    "单价": "Unit Price",
    "总价": "Total Amount",
    "合计": "Total",
    "税率": "Tax Rate",
    "销售额": "Sales Amount",
    "同比增长": "YoY Growth",
    "环比增长": "MoM Growth",
    "联系电话": "Contact Number",
    "电话号码": "Phone Number",
    "邮箱地址": "Email Address",
    "有限公司": "Co., Ltd.",
    "华东大区": "East China Region",
    "发票抬头": "Invoice Title",
    "序号": "No.",
}

# Exact-match phrase table for short cells (test-case fields, status values, UI labels
# and banking/testing vocabulary). It bypasses the small NMT model entirely, which is
# where short ambiguous phrases like "不影响" are otherwise mistranslated as legal English.
# Users can override any entry through glossary.json.
DEFAULT_PHRASES: dict[str, str] = {
    # --- Test / defect management ---
    "不影响": "No impact",
    "无影响": "No impact",
    "不影响主流程": "No impact on the main process",
    "不影响核心流程": "No impact on the core process",
    "不影响正常使用": "No impact on normal use",
    "影响主流程": "Affects the main process",
    "提示余额不足": "The page shows 'Insufficient Balance'",
    "提示密码错误": "The page shows 'Incorrect Password'",
    "提示验证码错误": "The page shows 'Incorrect Verification Code'",
    "提示网络异常": "The page shows 'Network Error'",
    "提示操作成功": "The page shows 'Operation Successful'",
    "提示操作失败": "The page shows 'Operation Failed'",
    "绑卡功能": "Card Binding",
    "绑卡成功": "Card Bound Successfully",
    "绑卡失败": "Card Binding Failed",
    "解绑成功": "Unbound Successfully",
    "解绑失败": "Unbind Failed",
    "冲正成功": "Reversal Successful",
    "冲正失败": "Reversal Failed",
    "交易状态异常": "Abnormal Transaction Status",
    "退出登录成功": "Logout Successful",
    "退出登录失败": "Logout Failed",
    "开户行选择成功": "Bank Selected Successfully",
    "必现": "Always Reproducible",
    "偶现": "Intermittently Reproducible",
    "偶发": "Intermittent",
    "待回归验证": "Pending Regression Verification",
    "用户已注册且未登录": "User registered and not logged in",
    "进入找回密码页面": "Go to Password Recovery Page",
    "找回密码": "Password Recovery",
    "找回密码页面": "Password Recovery Page",
    "跳转至首页": "Go to Home Page",
    "用户已登录": "User Logged In",
    "用户未登录": "User Not Logged In",
    "用户已注册": "User Registered",
    "用户未注册": "User Not Registered",
    "用户已实名认证": "User Completed Real-name Verification",
    "用户已绑定银行卡": "User Has Bound a Bank Card",
    "账户余额不足": "Insufficient Account Balance",
    "开启弱网环境": "Weak Network Enabled",
    "进入转账页面": "Go to Transfer Page",
    "模拟接口超时": "Simulate API Timeout",
    "功能正常": "Functioning normally",
    "功能异常": "Function abnormal",
    "验证通过": "Verification passed",
    "验证不通过": "Verification failed",
    "测试通过": "Test passed",
    "测试不通过": "Test failed",
    "通过": "Pass",
    "不通过": "Fail",
    "正常": "Normal",
    "异常": "Abnormal",
    "成功": "Success",
    "失败": "Failed",
    "是": "Yes",
    "否": "No",
    "关闭": "Close",
    "测试用例": "Test Case",
    "测试案例": "Test Case",
    "用例编号": "Test Case ID",
    "用例名称": "Test Case Name",
    "用例描述": "Test Case Description",
    "前置条件": "Precondition",
    "操作步骤": "Test Steps",
    "预期结果": "Expected Result",
    "实际结果": "Actual Result",
    "测试结果": "Test Result",
    "优先级": "Priority",
    "严重程度": "Severity",
    "缺陷编号": "Defect ID",
    "缺陷标题": "Defect Title",
    "缺陷描述": "Defect Description",
    "复现步骤": "Steps to Reproduce",
    "复现概率": "Reproduction Rate",
    "发现版本": "Found Version",
    "修复版本": "Fix Version",
    "指派给": "Assignee",
    "创建人": "Creator",
    "已修复": "Fixed",
    "待修复": "To Be Fixed",
    "重新打开": "Reopened",
    "已关闭": "Closed",
    "已确认": "Confirmed",
    "待确认": "Pending Confirmation",
    "无法复现": "Cannot Reproduce",
    "缺陷等级": "Defect Severity",
    "缺陷状态": "Defect Status",
    "缺陷类型": "Defect Type",
    "缺陷原因": "Root Cause",
    "缺陷修复": "Defect Fix",
    "回归验证": "Regression Verification",
    "冒烟验证": "Smoke Verification",
    "冒烟测试": "Smoke Test",
    "回归测试": "Regression Test",
    "功能测试": "Functional Testing",
    "性能测试": "Performance Testing",
    "兼容性测试": "Compatibility Testing",
    "安全测试": "Security Testing",
    "弱网测试": "Weak Network Testing",
    "接口测试": "API Testing",
    "联调测试": "Integration Testing",
    "验收测试": "UAT",
    "自动化测试": "Automated Testing",
    "压力测试": "Stress Testing",
    "兼容测试": "Compatibility Testing",
    "测试环境": "Test Environment",
    "生产环境": "Production Environment",
    "预发环境": "Staging Environment",
    "联调环境": "Integration Environment",
    "测试数据": "Test Data",
    "测试报告": "Test Report",
    "测试计划": "Test Plan",
    "测试范围": "Test Scope",
    "测试结论": "Test Conclusion",
    "遗留问题": "Open Issues",
    "风险点": "Risk",
    "阻塞": "Blocking",
    "不阻塞": "Non-blocking",
    "主流程": "Main Process",
    "核心流程": "Core Process",
    "业务流程": "Business Process",
    "交易流程": "Transaction Process",
    "支付流程": "Payment Process",
    "测试场景": "Test Scenario",
    "测试点": "Test Point",
    "测试需求": "Test Requirement",
    "测试策略": "Test Strategy",
    "测试方案": "Test Plan",
    "测试总结": "Test Summary",
    "用例评审": "Test Case Review",
    "需求评审": "Requirement Review",
    "代码评审": "Code Review",
    "提测单": "Test Submission Form",
    "上线单": "Release Request",
    "变更单": "Change Request",
    "发布单": "Release Order",
    "回滚方案": "Rollback Plan",
    "应急预案": "Contingency Plan",
    "监控告警": "Monitoring Alert",
    "日志排查": "Log Troubleshooting",
    "链路追踪": "Distributed Tracing",
    "灰度发布": "Gray Release",
    "全量发布": "Full Release",
    "生产验证": "Production Verification",
    "线上问题": "Production Issue",
    "紧急修复": "Hotfix",
    "热修复": "Hotfix",
    "补丁": "Patch",
    "版本号": "Version No.",
    "迭代": "Iteration",
    "需求": "Requirement",
    "需求编号": "Requirement ID",
    "需求名称": "Requirement Name",
    "需求描述": "Requirement Description",
    "验收标准": "Acceptance Criteria",
    "用户故事": "User Story",
    "原型": "Prototype",
    # --- Banking / financial business ---
    "手机号": "Mobile Number",
    "手机号码": "Mobile Number",
    "手机银行": "Mobile Banking",
    "网上银行": "Online Banking",
    "网银": "Online Banking",
    "直销银行": "Direct Bank",
    "APP端": "APP",
    "网页端": "Web",
    "小程序": "Mini Program",
    "公众号": "Official Account",
    "H5页面": "H5 Page",
    "后台管理": "Admin Backend",
    "管理后台": "Admin Backend",
    "客户端": "Client",
    "服务端": "Server Side",
    "前端": "Frontend",
    "后端": "Backend",
    "登录": "Login",
    "注册": "Register",
    "忘记密码": "Forgot Password",
    "修改密码": "Change Password",
    "短信验证码": "SMS Verification Code",
    "图形验证码": "Captcha",
    "人脸识别": "Face Recognition",
    "指纹登录": "Fingerprint Login",
    "手势密码": "Gesture Password",
    "实名认证": "Real-name Verification",
    "绑卡": "Bind Card",
    "解绑": "Unbind",
    "绑定银行卡": "Bind Bank Card",
    "解绑银行卡": "Unbind Bank Card",
    "开户": "Account Opening",
    "销户": "Account Closure",
    "挂失": "Report Loss",
    "补卡": "Card Replacement",
    "换卡": "Card Replacement",
    "激活": "Activate",
    "冻结": "Freeze",
    "解冻": "Unfreeze",
    "账户": "Account",
    "账号": "Account",
    "余额": "Balance",
    "可用余额": "Available Balance",
    "冻结金额": "Frozen Amount",
    "交易明细": "Transaction Details",
    "交易流水": "Transaction History",
    "交易记录": "Transaction Record",
    "转账": "Transfer",
    "跨行转账": "Interbank Transfer",
    "行内转账": "Intra-bank Transfer",
    "支付": "Payment",
    "付款": "Payment",
    "收款": "Collection",
    "提现": "Withdrawal",
    "充值": "Top-up",
    "退款": "Refund",
    "消费": "Consumption",
    "还款": "Repayment",
    "贷款": "Loan",
    "借款": "Loan",
    "账单": "Statement",
    "分期": "Installment",
    "利息": "Interest",
    "本金": "Principal",
    "手续费": "Fee",
    "利率": "Interest Rate",
    "汇率": "Exchange Rate",
    "额度": "Credit Limit",
    "授信额度": "Credit Limit",
    "可用额度": "Available Credit Limit",
    "临时额度": "Temporary Credit Limit",
    "理财": "Wealth Management",
    "基金": "Fund",
    "保险": "Insurance",
    "存款": "Deposit",
    "定期存款": "Fixed Deposit",
    "活期存款": "Demand Deposit",
    "定期": "Fixed Deposit",
    "活期": "Demand Deposit",
    "申购": "Subscription",
    "赎回": "Redemption",
    "对账": "Reconciliation",
    "清算": "Clearing",
    "结算": "Settlement",
    "入账": "Credit",
    "出账": "Debit",
    "记账": "Bookkeeping",
    "冲正": "Reversal",
    "撤销": "Undo",
    "撤销交易": "Void Transaction",
    "交易成功": "Transaction Successful",
    "交易失败": "Transaction Failed",
    "余额不足": "Insufficient Balance",
    "密码错误": "Incorrect Password",
    "验证码错误": "Incorrect Verification Code",
    "验证码已发送": "Verification Code Sent",
    "网络异常": "Network Error",
    "系统繁忙": "System Busy",
    "请稍后重试": "Please Try Again Later",
    "加载中": "Loading",
    "暂无数据": "No Data",
    "操作成功": "Operation Successful",
    "操作失败": "Operation Failed",
    "页面展示暂无数据": "The page shows no data",
    "收益率": "Yield",
    "净值": "Net Asset Value",
    "份额": "Shares",
    "持仓": "Holdings",
    "定投": "Automatic Investment Plan",
    "风控": "Risk Control",
    "风险控制": "Risk Control",
    "反洗钱": "Anti-Money Laundering",
    "身份认证": "Identity Verification",
    "活体检测": "Liveness Detection",
    "短信通知": "SMS Notification",
    "交易限额": "Transaction Limit",
    "单笔限额": "Single Transaction Limit",
    "日累计限额": "Daily Cumulative Limit",
    "年累计限额": "Annual Cumulative Limit",
    "柜面": "Counter",
    "网点": "Branch",
    "自助设备": "Self-Service Device",
    "存取款": "Deposit and Withdrawal",
    "存管": "Custody",
    "资金": "Funds",
    "头寸": "Position",
    "备付金": "Reserve Fund",
    "拨备": "Provision",
    "征信": "Credit Report",
    "逾期": "Overdue",
    "罚息": "Penalty Interest",
    "宽限期": "Grace Period",
    "最低还款额": "Minimum Repayment",
    "账单日": "Statement Date",
    "还款日": "Repayment Date",
    "年费": "Annual Fee",
    "积分": "Points",
    "权益": "Benefits",
    "优惠券": "Coupon",
    "活动": "Campaign",
    "商户": "Merchant",
    "收单": "Acquiring",
    "聚合支付": "Aggregated Payment",
    "二维码": "QR Code",
    "条码支付": "Barcode Payment",
    "快捷支付": "Quick Payment",
    "代扣": "Auto-Debit",
    "代付": "Payout",
    "分账": "Split Payment",
    "二类户": "Type II Account",
    "三类户": "Type III Account",
    "一类户": "Type I Account",
    "面签": "Face-to-Face Signing",
    "双录": "Audio-Video Recording",
    "适当性": "Suitability",
    "风险评估": "Risk Assessment",
    "反欺诈": "Anti-Fraud",
    "黑名单": "Blacklist",
    "白名单": "Whitelist",
    "限额": "Limit",
    "风控模型": "Risk Control Model",
    "营销": "Marketing",
    "客户经理": "Relationship Manager",
    "理财经理": "Wealth Manager",
    "柜员": "Teller",
    "授权": "Authorization",
    "复核": "Review",
    "审批": "Approval",
    "放款": "Loan Disbursement",
    "催收": "Collections",
    "核销": "Write-off",
    "展期": "Extension",
    "续贷": "Loan Renewal",
    "提前还款": "Early Repayment",
    "部分还款": "Partial Repayment",
    "全额还款": "Full Repayment",
    "最低还款": "Minimum Repayment",
    "自动还款": "Auto-Repayment",
    "绑定": "Binding",
    "银行卡号": "Bank Card Number",
    "有效期": "Valid Thru",
    "安全码": "Security Code",
    "预留手机号": "Registered Mobile Number",
    "短信口令": "SMS OTP",
    "动态口令": "Dynamic OTP",
    "U盾": "USB Key",
    "数字证书": "Digital Certificate",
    "电子签名": "Electronic Signature",
    "电子回单": "Electronic Receipt",
    "回单": "Receipt",
    "凭证": "Voucher",
    "流水号": "Serial No.",
    "交易号": "Transaction No.",
    "订单号": "Order No.",
    "商户号": "Merchant No.",
    "终端号": "Terminal No.",
    "批次号": "Batch No.",
    "对账单": "Statement",
    "汇总": "Summary",
    "明细": "Details",
    "借方": "Debit",
    "贷方": "Credit",
    "余额变动": "Balance Change",
    "可用资金": "Available Funds",
    "在途资金": "Funds in Transit",
    "扣款": "Deduction",
    "冲正交易": "Reversal Transaction",
    "差错处理": "Error Handling",
    "调账": "Account Adjustment",
    "挂账": "Suspense Account",
    "销账": "Write-off",
    "日终": "End of Day",
    "日切": "Day Cut",
    "跑批": "Batch Job",
    "定时任务": "Scheduled Task",
    "批处理": "Batch Processing",
    "联机交易": "Online Transaction",
    "联机": "Online",
    "批量": "Batch",
    "异步": "Asynchronous",
    "同步": "Synchronous",
    "幂等校验": "Idempotency Check",
    "重放攻击": "Replay Attack",
    "签名验签": "Signature Verification",
    # --- APP / Web / UI / tech ---
    "页面": "Page",
    "弹窗": "Pop-up",
    "提示语": "Prompt Message",
    "按钮": "Button",
    "输入框": "Input Box",
    "下拉框": "Dropdown",
    "复选框": "Checkbox",
    "单选框": "Radio Button",
    "列表": "List",
    "详情页": "Details Page",
    "首页": "Home Page",
    "设置": "Settings",
    "提交": "Submit",
    "取消": "Cancel",
    "确认": "Confirm",
    "返回": "Back",
    "刷新": "Refresh",
    "加载": "Load",
    "搜索": "Search",
    "筛选": "Filter",
    "排序": "Sort",
    "分页": "Pagination",
    "字段": "Field",
    "必填": "Required",
    "选填": "Optional",
    "格式校验": "Format Validation",
    "长度校验": "Length Validation",
    "边界值": "Boundary Value",
    "异常场景": "Exception Scenario",
    "幂等": "Idempotency",
    "幂等性": "Idempotency",
    "回调": "Callback",
    "报文": "Message",
    "接口": "API",
    "超时": "Timeout",
    "重试": "Retry",
    "限流": "Rate Limiting",
    "降级": "Degradation",
    "熔断": "Circuit Breaking",
    "灰度": "Gray Release",
    "上线": "Go-Live",
    "回滚": "Rollback",
    "发版": "Release",
    "提测": "Submit for Testing",
    "造数": "Test Data Generation",
    "埋点": "Event Tracking",
    "抓包": "Packet Capture",
    "白屏": "White Screen",
    "卡顿": "Lag",
    "闪退": "Crash",
    "崩溃": "Crash",
    "弱网": "Weak Network",
    "断网": "Network Disconnection",
    "切后台": "Switch to Background",
    "兼容性": "Compatibility",
    "适配": "Adaptation",
    "分辨率": "Resolution",
    "浏览器": "Browser",
    "版本兼容": "Version Compatibility",
    "系统版本": "System Version",
    "鸿蒙": "HarmonyOS",
    "微信": "WeChat",
    "支付宝": "Alipay",
    "银联": "UnionPay",
    "云闪付": "Cloud QuickPass",
    "手机Pay": "Mobile Pay",
    "人脸": "Face",
    "指纹": "Fingerprint",
    "手势": "Gesture",
    "密码键盘": "Secure Keyboard",
    "安全键盘": "Secure Keyboard",
    "防截屏": "Screenshot Prevention",
    "水印": "Watermark",
    "脱敏": "Data Masking",
    "加密": "Encryption",
    "解密": "Decryption",
    "证书": "Certificate",
    "会话": "Session",
    "超时时间": "Timeout",
    "登录态": "Login State",
    "退出登录": "Log Out",
    "单点登录": "SSO",
    "免密登录": "Passwordless Login",
    "生物识别": "Biometric Recognition",
    "多因素认证": "Multi-Factor Authentication",
}

# Source-conditioned post-edits for full sentences. Each rule is
# (source_pattern, translation_pattern, replacement): only applied when the Chinese
# source matches source_pattern. This fixes known mistranslations without protecting
# terms as placeholders, so sentence grammar stays intact.
POST_EDIT_RULES: list[tuple[str, str, str]] = [
    # 不影响
    (r"不影响上线", r"\baccess\b", "go-live"),
    (r"不影响", r"\bwithout prejudice to\b", "with no impact on"),
    (r"不影响", r"\bwithout prejudice\b", "with no impact"),
    (r"不影响", r"\bdoesn't affect\b", "does not affect"),
    (r"APP端", r"\baPP end\b", "APP"),
    (r"网页端", r"\ba web end\b", "web"),
    (r"网页端", r"\bweb end\b", "web"),
    # 回归 / 测试用例 / 缺陷 / 复现
    (r"回归测试", r"\breturn tests?\b", "regression test"),
    (r"回归验证", r"\b(?:will be )?returned for verification\b", "is pending regression verification"),
    (r"回归验证", r"\bpending verification\b", "pending regression verification"),
    (r"测试用例", r"\b(?:test example|use case|use example)\b", "test case"),
    (r"执行通过", r"\bexecution through\b", "execution passed"),
    (r"缺陷编号", r"\bshortfall numbering\b", "defect ID"),
    (r"缺陷标题", r"\bshortfall title\b", "defect title"),
    (r"缺陷描述", r"\bdeficiencies description\b", "defect description"),
    (r"缺陷", r"\b(?:shortfall|deficiencies|deficiency|flaw)\b", "defect"),
    (r"修复", r"\brestoration\b", "fix"),
    (r"修复", r"\brepaired\b", "fixed"),
    (r"待修复", r"\bto be repaired\b", "to be fixed"),
    (r"复现步骤", r"\brecover steps\b", "steps to reproduce"),
    (r"复现概率", r"\brecover probability\b", "reproduction rate"),
    (r"复现", r"\bunable to repeat\b", "cannot reproduce"),
    (r"复现", r"\bcannot be repeated\b", "cannot be reproduced"),
    (r"复现", r"\bcannot repeat\b", "cannot reproduce"),
    (r"复现", r"\brecovery\b", "reproduction"),
    (r"复现", r"\brecovered\b", "reproduced"),
    (r"复现", r"\brecovering\b", "reproducing"),
    (r"复现", r"\brecover\b", "reproduce"),
    (r"复现步骤", r"\bthe steps\b", "the steps to reproduce"),
    (r"补充", r"\bsupplement\b", "provide"),
    (r"日志", r"\blog\b", "logs"),
    # 弱网 / 闪退 / 卡顿 / 幂等 / 接口 / 冲正 / 交易
    (r"弱网", r"\b(?:weakness|weak net)\b", "weak network"),
    (r"闪退", r"\bflashback\b", "crash"),
    (r"卡顿", r"\bcarton\b", "lag"),
    (r"幂等", r"\b(?:equivalency|equivalence|waiting)\b", "idempotency"),
    (r"接口", r"\binterface\b", "API"),
    (r"冲正", r"\bneeds to be straight\b", "needs to be reversed"),
    (r"冲正", r"\byes!?", "reversal"),
    (r"交易成功", r"\bit's a successful deal\b", "transaction successful"),
    (r"交易", r"\bdeal\b", "transaction"),
    # 银行词汇
    (r"提现手续费", r"\bpayment charges at\b", "withdrawal fee is"),
    (r"提现手续费", r"\bpayment of\b", "withdrawal fee is"),
    (r"提现手续费", r"\bwithdrawal of\b", "withdrawal fee is"),
    (r"提现手续费", r"\bof fees\b", ""),
    (r"提现", r"\bpayment\b", "withdrawal"),
    (r"%", r"\bper cent\b", "%"),
    (r"充值", r"\bfill\b", "top-up"),
    (r"交易流水", r"\b(?:trading fluids|transaction stream)\b", "transaction history"),
    (r"手机银行", r"\bcellular bank\b", "mobile banking"),
    (r"网银", r"\blean money\b", "online banking"),
    (r"销户", r"\bvendors?\b", "account closure"),
    (r"挂失", r"\bhang up\b", "report loss"),
    (r"补卡", r"\bcredit card\b", "card replacement"),
    (r"清算", r"\bliquidation\b", "clearing"),
    (r"申购", r"\brequisitions?\b", "subscription"),
    (r"跨行转账", r"\bcross line transfers?\b", "interbank transfer"),
    (r"行内转账", r"\bintra-line transfers?\b", "intra-bank transfer"),
    (r"授信额度", r"\bamount awarded\b", "credit limit"),
    (r"临时额度", r"\btemporary level\b", "temporary credit limit"),
    (r"额度", r"\bamounts?\b", "credit limit"),
    (r"可用额度恢复", r"\brecovering of available credit limit\b", "the available credit limit is restored"),
    (r"定期存款", r"\bperiodic deposit\b", "fixed deposit"),
    (r"活期存款", r"\bcurrent deposit\b", "demand deposit"),
    (r"理财", r"\bfinancial management\b", "wealth management"),
    # 交互 / 技术
    (r"弹窗", r"\b(?:pop the window|window tip)\b", "pop-up prompt"),
    (r"退出登录", r"\bexit the login\b", "log out"),
    (r"下拉框", r"\b(?:down frame|drop box)\b", "dropdown"),
    (r"开户行", r"\bopening line\b", "bank"),
    (r"单选框", r"\bsingle box\b", "radio button"),
    (r"埋点", r"\bbury it\b", "event tracking"),
    (r"抓包", r"\bgrab the bag\b", "packet capture"),
    (r"切后台", r"\bcut the backstage\b|\bswitch to the backstage\b", "switch to background"),
    (r"切换至后台", r"\bswitch to the backstage\b", "switch to the background"),
    (r"预发环境", r"\badvance environment\b", "staging environment"),
    (r"联调环境", r"\bcommunication environment\b", "integration environment"),
    (r"遗留问题", r"\blegacy issues?\b", "open issues"),
    (r"风险点", r"\brisk point\b", "risk"),
    (r"不阻塞", r"\bno blockage\b", "non-blocking"),
    # 测试类型
    (r"验收测试", r"\breceiving and inspection test\b", "UAT"),
    (r"压力测试", r"\bpressure test\b", "stress test"),
    (r"联调测试", r"\bconnectivity testing\b", "integration testing"),
    (r"功能测试", r"\bfunction test\b", "functional testing"),
    (r"自动化测试", r"\bautomation testing\b", "automated testing"),
    (r"功能正常", r"\bit's working\b", "functioning normally"),
    (r"功能异常", r"\binvalid function\b", "function abnormal"),
    (r"验证通过", r"\bauthentication passed\b", "verification passed"),
    (r"验证不通过", r"\bauthentication failed\b", "verification failed"),
    (r"短信验证码", r"\b(?:text message|SMS) authentication code\b", "SMS verification code"),
    (r"验证码", r"\bauthentication code\b", "verification code"),
    # 常用句子修正
    (r"手机号", r"\bcell (?:phone|number)\b", "mobile number"),
    (r"实名认证", r"\bauthenticated with real name\b", "completed real-name verification"),
    (r"首页", r"\b(?:first|front) page\b", "home page"),
    (r"提交按钮", r"\bsubmission button\b", "submit button"),
    (r"页面提示", r"\bpage hint\b", "the page shows"),
    (r"操作成功", r"\bsuccessful operation\b", "Operation Successful"),
    (r"登录页面输入", r"\blogin page entered\b", "on the login page, enter"),
    (r"点击登录", r"\bclicked login\b", "click login"),
    (r"跳转至", r"\bjumped to\b", "jump to"),
    (r"提示余额不足", r"\b(?:reminding of insufficient balance|shortfall in hint balance|alert the balance (?:is|to be) insufficient)\b", "the page shows 'Insufficient Balance'"),
    (r"验证码错误", r"\bhint the wrong (?:authentication|verification) code\b", "the page shows 'Incorrect Verification Code'"),
    (r"提示密码错误", r"\bwrong password hint\b", "the page shows 'Incorrect Password'"),
    (r"未登录用户点击我的", r"\bdo not login user click on me and jump to login page\b", "when a user is not logged in, tapping 'Me' redirects to the login page"),
    (r"点击忘记密码", r"\bclick to forget the password and get back to the password page\b", "click Forgot Password to go to the password recovery page"),
    (r"接口返回超时", r"\bAPI returns timeout\b", "when the API times out"),
    (r"返回超时", r"\breturns timeout\b", "times out"),
    (r"前端展示", r"\bfront-?end display of\b", "the frontend shows"),
    (r"网络异常", r"\bnetwork anomalies\b", "a network error"),
    (r"重复提交", r"\brepeat submit\b|\brepeat orders\b", "submit the order repeatedly"),
    (r"提交后页面刷新", r"\bupdate page after submission\b", "after submission, the page refreshes"),
    (r"加载正常", r"\bload normal\b", "loads normally"),
    (r"返回上一页", r"\bback to previous page\b", "go back to the previous page"),
    (r"数据保留", r"\bdata retention\b", "data is retained"),
    (r"绑卡", r"\bbond card\b", "card binding"),
    (r"绑卡", r"\bbinding card\b", "card binding"),
    (r"绑卡", r"\bvalidate cards\b", "verify the card binding function"),
    (r"页面展示暂无数据", r"\bpage display not available\b", "the page shows no data"),
]

_POST_EDIT_COMPILED: list[tuple[re.Pattern[str], re.Pattern[str], str]] = [
    (re.compile(source), re.compile(target, re.IGNORECASE), replacement)
    for source, target, replacement in POST_EDIT_RULES
]

_TRAILING_PUNCT_RE = re.compile(r"^(.+?)([。．.！!？?：:；;，,、]+)$")
_PUNCT_TRANSLATION = {"。": ".", "．": ".", "！": "!", "？": "?", "：": ":", "；": ";", "，": ",", "、": ","}


def lookup_phrase(line: str, phrases: Mapping[str, str] | None) -> str | None:
    """Return the exact-match phrase translation for a short cell, if any."""
    if not phrases:
        return None
    key = line.strip()
    if key in phrases:
        return phrases[key]
    match = _TRAILING_PUNCT_RE.match(key)
    if match:
        core = match.group(1).strip()
        if core in phrases:
            tail = "".join(_PUNCT_TRANSLATION.get(ch, ch) for ch in match.group(2))
            return phrases[core] + tail
    return None


def apply_post_edits(source: str, translation: str) -> str:
    """Apply source-conditioned fixes and sentence-case normalization."""
    result = translation
    for source_re, target_re, replacement in _POST_EDIT_COMPILED:
        if source_re.search(source):
            result = target_re.sub(replacement, result)
    result = normalize_english_spacing(result)
    result = re.sub(r"\s+%", "%", result)
    result = re.sub(r'"\s*([^"]*?)\s*"', r'"\1"', result)
    if re.match(r"^[a-z][a-z]", result):
        result = result[0].upper() + result[1:]
    return result


@dataclass(frozen=True)
class LiteralRule:
    """A regex that protects a literal and a function producing its fixed English form."""

    name: str
    pattern: re.Pattern[str]
    replacer: Callable[[re.Match[str]], str]


def _keep_literal(match: re.Match[str]) -> str:
    return match.group(0)


def _date_to_iso(match: re.Match[str]) -> str:
    parts = re.findall(r"\d+", match.group(0))
    if len(parts) < 3:
        return match.group(0)
    year, month, day = parts[:3]
    return f"{int(year):04d}-{int(month):02d}-{int(day):02d}"


def _cny_amount(match: re.Match[str]) -> str:
    return f"CNY {match.group(1)}"


# Order matters only for equal-length overlaps; earlier rules win.
DEFAULT_LITERAL_RULES: tuple[LiteralRule, ...] = (
    LiteralRule("date", re.compile(r"\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?"), _date_to_iso),
    LiteralRule("cny", re.compile(r"(\d[\d,]*(?:\.\d+)?)\s*(?:元|人民币|RMB|￥|¥)"), _cny_amount),
    LiteralRule(
        "phone_cn",
        re.compile(
            r"(?<!\d)(?:\+?86[-\s]?)?(?:1[3-9]\d-\d{4}-\d{4}|1[3-9]\d{9})(?!\d)"
            r"|(?<!\d)0\d{2,3}-\d{7,8}(?!\d)"
        ),
        _keep_literal,
    ),
    LiteralRule(
        "email",
        re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
        _keep_literal,
    ),
    LiteralRule("url", re.compile(r"https?://[^\s，。；、）)]+"), _keep_literal),
    LiteralRule("version", re.compile(r"\bv?\d+\.\d+(?:\.\d+)+\b"), _keep_literal),
    LiteralRule("id_code", re.compile(r"\b[A-Za-z]{2,}[-_]?\d{4,}\b"), _keep_literal),
    LiteralRule("time", re.compile(r"\b\d{1,2}:\d{2}(?::\d{2})?\b"), _keep_literal),
    LiteralRule("percent", re.compile(r"\b\d+(?:\.\d+)?\s*%\b"), _keep_literal),
    LiteralRule("long_number", re.compile(r"\b\d{6,}\b"), _keep_literal),
)

DEFAULT_BATCH_SIZE = 32
DEFAULT_BEAM_SIZE = 4
DEFAULT_MAX_SOURCE_TOKENS = 480
EOS_TOKEN = "</s>"

CHINESE_RE = re.compile(r"[\u4e00-\u9fff]")
LINE_BREAK_RE = re.compile(r"(\r\n|\n|\r)")
EDGE_WS_RE = re.compile(r"^(\s*)(.*?)(\s*)$", re.DOTALL)
PRIMARY_BREAK_RE = re.compile(r"[^。！？!?；;]+[。！？!?；;]*|[。！？!?；;]+")
SECONDARY_BREAK_RE = re.compile(r"[^，,、：:]+[，,、：:]*|[，,、：:]+")

_CJK_PUNCT_TRANS = str.maketrans(
    {
        "（": "(",
        "）": ")",
        "【": "[",
        "】": "]",
        "，": ",",
        "。": ".",
        "；": ";",
        "：": ":",
        "！": "!",
        "？": "?",
        "、": ",",
        "“": '"',
        "”": '"',
        "‘": "'",
        "’": "'",
    }
)

ProgressCallback = Callable[[int, int], None]
ScannedCallback = Callable[["WorkbookStats"], None]


class TranslatorError(Exception):
    """Base exception for expected, user-facing errors."""


class ModelNotFoundError(TranslatorError):
    """Raised when the CTranslate2 model directory is missing required files."""


class GlossaryError(TranslatorError):
    """Raised when glossary.json exists but cannot be parsed or validated."""


class TranslationEngine(Protocol):
    """Minimal engine interface so the Excel layer can be tested with a stub."""

    def translate_batch(self, texts: Sequence[str]) -> list[str]:
        ...


# ---------------------------------------------------------------------------
# Paths, threads and model validation
# ---------------------------------------------------------------------------


def get_app_dir() -> Path:
    """Directory that contains the exe (frozen) or the repository root (source)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def default_model_dir() -> Path:
    return get_app_dir() / MODEL_DIR_RELATIVE


def default_glossary_path() -> Path:
    return get_app_dir() / DEFAULT_GLOSSARY_NAME


def output_path_for(input_path: Path | str) -> Path:
    path = Path(input_path)
    return path.with_name(f"{path.stem}_EN.xlsx")


def validate_model_dir(model_dir: Path | str) -> Path:
    path = Path(model_dir)
    missing = [name for name in REQUIRED_MODEL_FILES if not (path / name).is_file()]
    if missing:
        raise ModelNotFoundError(
            f"找不到模型文件: {path}（缺少 {', '.join(missing)}）。\n"
            "请确认 models/zh-en 文件夹与程序位于同一目录，或使用 --model-dir 指定模型目录。"
        )
    return path


def default_thread_settings(cpu_count: int | None = None) -> tuple[int, int]:
    """Return (intra_threads, inter_threads) sized to the available CPU cores."""
    cpus = max(1, int(cpu_count or os.cpu_count() or 4))
    if cpus >= 12:
        inter_threads = 2
        intra_threads = max(1, min(8, cpus // inter_threads))
    else:
        inter_threads = 1
        intra_threads = max(1, min(8, cpus))
    return intra_threads, inter_threads


# ---------------------------------------------------------------------------
# Glossary loading and placeholder protection
# ---------------------------------------------------------------------------


def load_glossary(path: Path | str | None) -> dict[str, str]:
    """Load an optional glossary JSON file. Missing file -> empty dict."""
    if path is None:
        return {}
    glossary_path = Path(path)
    if not glossary_path.is_file():
        return {}
    try:
        raw = glossary_path.read_text(encoding="utf-8-sig")
    except OSError as exc:
        raise GlossaryError(f"无法读取术语表 {glossary_path}: {exc}") from exc
    except UnicodeDecodeError as exc:
        raise GlossaryError(f"术语表 {glossary_path} 不是有效的 UTF-8 编码文本。") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise GlossaryError(
            f"术语表 JSON 解析失败（第 {exc.lineno} 行第 {exc.colno} 列）: {exc.msg}"
        ) from exc
    if not isinstance(data, dict):
        raise GlossaryError('术语表必须是 JSON 对象，格式如 {"中文词": "English"}。')
    result: dict[str, str] = {}
    for key, value in data.items():
        if not isinstance(key, str) or not isinstance(value, str):
            raise GlossaryError("术语表的键和值都必须是字符串。")
        clean_key = key.strip()
        if not clean_key:
            continue
        result[clean_key] = value.strip()
    return result


def load_effective_glossary(
    user_path: Path | str | None = None,
    *,
    defaults_path: Path | str | None = None,
    include_defaults: bool = True,
) -> dict[str, str]:
    """Merge built-in defaults, an optional defaults file, and the user glossary."""
    result: dict[str, str] = dict(DEFAULT_GLOSSARY) if include_defaults else {}
    if include_defaults:
        default_file = (
            Path(defaults_path)
            if defaults_path is not None
            else get_app_dir() / "glossary.default.json"
        )
        try:
            result.update(load_glossary(default_file))
        except GlossaryError:
            # A broken generated defaults file must not stop the tool; embedded
            # defaults are already loaded.
            pass
    user_file = user_path if user_path is not None else default_glossary_path()
    result.update(load_glossary(user_file))
    return result


SUGGEST_STOPWORDS = frozenset(
    {
        "我们", "你们", "他们", "这个", "那个", "这些", "那些", "可以", "没有", "一个",
        "一种", "不是", "但是", "以及", "或者", "对于", "关于", "通过", "进行", "使用",
        "需要", "应该", "已经", "可能", "如果", "因为", "所以", "然后", "并且", "而且",
        "其中", "之间", "时候", "情况", "问题", "内容", "信息", "数据", "文件", "表格",
        "工作", "公司", "有限", "不能", "这样", "那样", "一下", "一些", "很多", "比较",
        "非常", "主要", "包括", "其他", "另外", "根据", "按照", "同时", "目前", "现在",
        "未来", "之前", "之后", "以上", "以下", "左右", "名称", "金额", "日期",
        "编号", "价格", "地址", "人员", "记录", "项目", "类型",
    }
)


def suggest_glossary_terms(
    paths: Iterable[Path | str],
    *,
    min_count: int = 3,
    top: int = 50,
    existing: Mapping[str, str] | None = None,
) -> dict[str, str]:
    """Find repeated Chinese n-grams in workbooks as glossary candidates."""
    counts: Counter[str] = Counter()
    existing_keys = set((existing or {}).keys())

    for raw in paths:
        path = Path(raw).expanduser().resolve()
        if not path.is_file() or path.suffix.lower() != ".xlsx":
            continue
        try:
            workbook = load_workbook(filename=str(path), read_only=True, data_only=True)
        except Exception:
            continue
        try:
            for worksheet in workbook.worksheets:
                for row in worksheet.iter_rows(values_only=True):
                    for value in row:
                        if not isinstance(value, str):
                            continue
                        if value.startswith("=") or not CHINESE_RE.search(value):
                            continue
                        for run in re.findall(r"[\u4e00-\u9fff]{2,12}", value):
                            max_size = min(6, len(run))
                            for size in range(2, max_size + 1):
                                for start in range(len(run) - size + 1):
                                    counts[run[start : start + size]] += 1
        finally:
            workbook.close()

    candidates: list[tuple[str, int]] = []
    for term, count in counts.items():
        if count < min_count or term in existing_keys or term in SUGGEST_STOPWORDS:
            continue
        if term[-1] in "的了和在与及或为":
            continue
        candidates.append((term, count))
    candidates.sort(key=lambda item: (item[1] * len(item[0]), item[1], len(item[0])), reverse=True)

    accepted: list[tuple[str, int]] = []
    for term, count in candidates:
        if any(term in other and count <= other_count * 1.2 for other, other_count in accepted):
            continue
        accepted.append((term, count))
        if len(accepted) >= top:
            break
    return {term: "" for term, _ in accepted}


def normalize_english_spacing(text: str) -> str:
    """Collapse whitespace and remove spaces that NMT may add around punctuation."""
    text = re.sub(r"\s+", " ", text).strip()
    text = re.sub(r"\s+([,.;:!?%)\]）】])", r"\1", text)
    text = re.sub(r"([(\[（【])\s+", r"\1", text)
    return text


@lru_cache(maxsize=512)
def _placeholder_pattern(token: str) -> re.Pattern[str]:
    # Tolerate spaces / hyphens / underscores inserted between characters, and case changes.
    body = r"[\s\-_]*".join(re.escape(char) for char in token)
    return re.compile(body, re.IGNORECASE)


class GlossaryProtector:
    """Replace glossary terms and literals with ASCII placeholders, then restore.

    If the model drops, duplicates or mangles a placeholder, ``restore`` reports
    failure and the caller falls back to translating around fixed English parts.
    """

    def __init__(
        self,
        glossary: Mapping[str, str] | None,
        literal_rules: Sequence[LiteralRule] | None = None,
    ) -> None:
        self.glossary: dict[str, str] = {}
        if glossary:
            for key, value in glossary.items():
                if isinstance(key, str) and key.strip() and isinstance(value, str):
                    self.glossary[key.strip()] = value.strip()
        self._keys = sorted(self.glossary, key=len, reverse=True)
        self._pattern = (
            re.compile("|".join(re.escape(key) for key in self._keys))
            if self._keys
            else None
        )
        self._literal_rules = list(literal_rules or [])

    @property
    def enabled(self) -> bool:
        return self._pattern is not None or bool(self._literal_rules)

    def _find_matches(self, text: str) -> list[tuple[int, int, str, str]]:
        """Return non-overlapping (start, end, fixed_english, kind) matches."""
        raw: list[tuple[int, int, str, str, int]] = []
        if self._pattern is not None:
            for match in self._pattern.finditer(text):
                raw.append(
                    (match.start(), match.end(), self.glossary[match.group(0)], "term", 0)
                )
        for rule_index, rule in enumerate(self._literal_rules, 1):
            for match in rule.pattern.finditer(text):
                raw.append(
                    (match.start(), match.end(), rule.replacer(match), "fixed", rule_index)
                )
        raw.sort(key=lambda item: (item[0], -(item[1] - item[0]), item[4]))

        accepted: list[tuple[int, int, str, str]] = []
        last_end = 0
        for start, end, fixed, kind, _priority in raw:
            if start < last_end:
                continue
            accepted.append((start, end, fixed, kind))
            last_end = end
        return accepted

    def protect(self, text: str) -> tuple[str, dict[str, str]]:
        matches = self._find_matches(text)
        if not matches:
            return text, {}
        prefix = "XQZ"
        while any(f"{prefix}{index}QX" in text for index in range(len(matches))):
            prefix += "X"
        pieces: list[str] = []
        mapping: dict[str, str] = {}
        last = 0
        for index, (start, end, fixed, _kind) in enumerate(matches):
            pieces.append(text[last:start])
            token = f"{prefix}{index}QX"
            mapping[token] = fixed
            pieces.append(token)
            last = end
        pieces.append(text[last:])
        return "".join(pieces), mapping

    def restore(self, translated: str, mapping: Mapping[str, str]) -> tuple[str, bool]:
        if not mapping:
            return translated, True
        result = translated
        for token, value in mapping.items():
            matches = list(_placeholder_pattern(token).finditer(result))
            if len(matches) != 1:
                return translated, False
            match = matches[0]
            # Pad with spaces so adjacent fixed English parts do not stick together.
            result = result[: match.start()] + f" {value} " + result[match.end() :]
        return normalize_english_spacing(result), True

    def segment(self, text: str) -> list[tuple[str, str]]:
        """Split text into ('term'/'fixed', english) and ('text', fragment) parts."""
        matches = self._find_matches(text)
        if not matches:
            return [("text", text)]
        parts: list[tuple[str, str]] = []
        last = 0
        for start, end, fixed, kind in matches:
            if start > last:
                parts.append(("text", text[last:start]))
            parts.append((kind, fixed))
            last = end
        if last < len(text):
            parts.append(("text", text[last:]))
        return parts


def _needs_space(previous: str, following: str) -> bool:
    if not previous or not following:
        return False
    if following in ",.;:!?%)]}\"'":
        return False
    if previous in "([{\"'":
        return False
    return True


def _join_fallback_pieces(pieces: Sequence[str]) -> str:
    result = ""
    for piece in pieces:
        piece = piece.strip()
        if not piece:
            continue
        if result and _needs_space(result[-1], piece[0]):
            result += " "
        result += piece
    return normalize_english_spacing(result)


# ---------------------------------------------------------------------------
# CTranslate2 engine
# ---------------------------------------------------------------------------


def _is_ascii_word_char(char: str) -> bool:
    return bool(char) and char.isascii() and (char.isalnum() or char == "_")


def _fits_source_limit(sp_source: Any, text: str, max_tokens: int) -> bool:
    # Reserve one token for the EOS marker required by Marian / OPUS-MT.
    return len(sp_source.encode(text, out_type=str)) + 1 <= max_tokens


def _hard_split_by_tokens(sp_source: Any, text: str, max_tokens: int) -> list[str]:
    pieces: list[str] = []
    length = len(text)
    start = 0
    while start < length:
        low, high = start + 1, length
        best = start + 1
        while low <= high:
            middle = (low + high) // 2
            if _fits_source_limit(sp_source, text[start:middle], max_tokens):
                best = middle
                low = middle + 1
            else:
                high = middle - 1
        # Avoid cutting through an ASCII word or a glossary placeholder such as XQZ0QX.
        if (
            best < length
            and _is_ascii_word_char(text[best - 1])
            and _is_ascii_word_char(text[best])
        ):
            back = best
            while back > start and _is_ascii_word_char(text[back - 1]):
                back -= 1
            if back > start:
                best = back
        pieces.append(text[start:best])
        start = best
    return pieces


def split_long_text(
    text: str,
    sp_source: Any,
    max_tokens: int = DEFAULT_MAX_SOURCE_TOKENS,
) -> list[str]:
    """Split an over-long single line at sentence/clause boundaries, then by tokens."""
    if not text or _fits_source_limit(sp_source, text, max_tokens):
        return [text]

    pieces: list[str] = []
    for sentence in PRIMARY_BREAK_RE.findall(text):
        if not sentence:
            continue
        if _fits_source_limit(sp_source, sentence, max_tokens):
            pieces.append(sentence)
            continue
        for clause in SECONDARY_BREAK_RE.findall(sentence):
            if not clause:
                continue
            if _fits_source_limit(sp_source, clause, max_tokens):
                pieces.append(clause)
            else:
                pieces.extend(_hard_split_by_tokens(sp_source, clause, max_tokens))
    if not pieces:
        pieces = _hard_split_by_tokens(sp_source, text, max_tokens)

    chunks: list[str] = []
    current = ""
    for piece in pieces:
        candidate = current + piece
        if current and not _fits_source_limit(sp_source, candidate, max_tokens):
            chunks.append(current)
            current = piece
        else:
            current = candidate
    if current:
        chunks.append(current)
    return chunks or [text]


class CTranslate2Engine:
    """CPU int8 translator backed by a converted OPUS-MT model."""

    def __init__(
        self,
        model_dir: Path | str,
        *,
        intra_threads: int | None = None,
        inter_threads: int | None = None,
        beam_size: int = DEFAULT_BEAM_SIZE,
        batch_size: int = DEFAULT_BATCH_SIZE,
        max_source_tokens: int = DEFAULT_MAX_SOURCE_TOKENS,
    ) -> None:
        self.model_dir = validate_model_dir(model_dir)
        auto_intra, auto_inter = default_thread_settings()
        self.intra_threads = max(1, int(intra_threads)) if intra_threads else auto_intra
        self.inter_threads = max(1, int(inter_threads)) if inter_threads else auto_inter
        self.beam_size = max(1, int(beam_size))
        self.batch_size = max(1, int(batch_size))
        if max_source_tokens < 16:
            raise ValueError("max_source_tokens 必须 >= 16")
        self.max_source_tokens = max_source_tokens

        try:
            # Load model files in Python and pass them in memory. CTranslate2 and
            # SentencePiece then never open the path themselves, which avoids
            # Windows non-ASCII path issues (e.g. C:\Users\张三\Desktop\...).
            source_spm = (self.model_dir / "source.spm").read_bytes()
            target_spm = (self.model_dir / "target.spm").read_bytes()
            model_files: dict[str, bytes] = {}
            for name in MODEL_DATA_FILES:
                path = self.model_dir / name
                if path.is_file():
                    model_files[name] = path.read_bytes()

            self._source_sp = spm.SentencePieceProcessor(model_proto=source_spm)
            self._target_sp = spm.SentencePieceProcessor(model_proto=target_spm)
            self._translator = ctranslate2.Translator(
                "exceltranslator-model",
                device="cpu",
                compute_type="int8",
                intra_threads=self.intra_threads,
                inter_threads=self.inter_threads,
                files=model_files,
            )
        except Exception as exc:  # pragma: no cover - depends on broken model files
            raise TranslatorError(f"加载翻译模型失败: {exc}") from exc

    def _decode_result(self, source_chunk: str, result: Any) -> str:
        hypotheses = getattr(result, "hypotheses", None) or []
        tokens = hypotheses[0] if hypotheses else []
        clean_tokens = [token for token in tokens if token not in {"</s>", "<pad>", "<unk>"}]
        text = self._target_sp.decode(clean_tokens).strip()
        text = re.sub(r"[ \t]+", " ", text)
        return text or source_chunk.strip()

    def translate_batch(self, texts: Sequence[str]) -> list[str]:
        if not texts:
            return []

        chunk_groups: list[list[str]] = []
        flat_chunks: list[str] = []
        for text in texts:
            if not text:
                chunk_groups.append([])
                continue
            chunks = split_long_text(text, self._source_sp, self.max_source_tokens)
            chunk_groups.append(chunks)
            flat_chunks.extend(chunks)

        if not flat_chunks:
            return ["" for _ in texts]

        token_batches: list[list[str]] = []
        for chunk in flat_chunks:
            tokens = self._source_sp.encode(chunk, out_type=str)
            tokens.append(EOS_TOKEN)  # Required: converted config has add_source_eos=false.
            token_batches.append(tokens)

        results = self._translator.translate_batch(
            token_batches,
            beam_size=self.beam_size,
            max_batch_size=self.batch_size,
            max_decoding_length=512,
        )
        translated_chunks = [
            self._decode_result(chunk, result)
            for chunk, result in zip(flat_chunks, results)
        ]

        output: list[str] = []
        offset = 0
        for chunks in chunk_groups:
            if not chunks:
                output.append("")
                continue
            group = translated_chunks[offset : offset + len(chunks)]
            offset += len(chunks)
            joined = " ".join(part for part in (item.strip() for item in group) if part)
            output.append(joined.strip())
        return output


# ---------------------------------------------------------------------------
# Translation pipeline with dedupe, glossary and progress
# ---------------------------------------------------------------------------


def _run_batches(
    engine: TranslationEngine,
    texts: Sequence[str],
    batch_size: int,
    progress_callback: ProgressCallback | None = None,
) -> list[str]:
    outputs: list[str] = []
    total = len(texts)
    for start in range(0, total, batch_size):
        batch = list(texts[start : start + batch_size])
        translated = list(engine.translate_batch(batch))
        if len(translated) != len(batch):
            raise TranslatorError(
                f"翻译引擎返回数量不匹配: 输入 {len(batch)} 条，返回 {len(translated)} 条。"
            )
        outputs.extend(translated)
        if progress_callback is not None:
            progress_callback(min(start + batch_size, total), total)
    return outputs


def translate_unique_lines(
    lines: Sequence[str],
    engine: TranslationEngine,
    *,
    glossary: Mapping[str, str] | None = None,
    literal_rules: Sequence[LiteralRule] | None = None,
    phrases: Mapping[str, str] | None = None,
    batch_size: int = DEFAULT_BATCH_SIZE,
    progress_callback: ProgressCallback | None = None,
) -> list[str]:
    """Translate unique line strings in batches, protecting glossary terms."""
    lines = list(lines)
    if not lines:
        return []
    if batch_size < 1:
        raise ValueError("batch_size 必须 >= 1")

    results: list[str] = [""] * len(lines)
    pending_indices: list[int] = []
    for index, line in enumerate(lines):
        exact = lookup_phrase(line, phrases)
        if exact is not None:
            results[index] = exact
        else:
            pending_indices.append(index)
    if not pending_indices:
        if progress_callback is not None:
            progress_callback(len(lines), len(lines))
        return results

    pending_lines = [lines[index] for index in pending_indices]
    protector = GlossaryProtector(glossary, literal_rules)
    protected_lines: list[str] = []
    mappings: list[dict[str, str]] = []
    for line in pending_lines:
        protected, mapping = protector.protect(line)
        protected_lines.append(protected)
        mappings.append(mapping)

    phrase_count = len(lines) - len(pending_lines)
    total_lines = len(lines)

    def _progress(done: int, _total: int) -> None:
        if progress_callback is not None:
            progress_callback(min(phrase_count + done, total_lines), total_lines)

    raw_results = _run_batches(
        engine, protected_lines, batch_size, _progress if progress_callback is not None else None
    )

    pending_results: list[str] = [""] * len(pending_lines)
    fallback_indices: list[int] = []
    for index, (raw, mapping) in enumerate(zip(raw_results, mappings)):
        restored, ok = protector.restore(raw, mapping)
        if ok and restored.strip():
            pending_results[index] = apply_post_edits(pending_lines[index], restored)
        else:
            fallback_indices.append(index)

    if fallback_indices:
        # Fallback: translate the fragments around glossary terms and stitch fixed English in.
        fallback_unique: dict[str, None] = {}
        plans: list[tuple[int, list[tuple[str, str]]]] = []
        for index in fallback_indices:
            plan: list[tuple[str, str]] = []
            for kind, segment in protector.segment(pending_lines[index]):
                if kind in ("term", "fixed"):
                    plan.append(("term", segment))
                elif CHINESE_RE.search(segment):
                    core = segment.strip()
                    if core:
                        plan.append(("translate", core))
                        fallback_unique.setdefault(core, None)
                else:
                    fixed = segment.translate(_CJK_PUNCT_TRANS).strip()
                    if fixed:
                        plan.append(("fixed", fixed))
            plans.append((index, plan))

        fallback_translations = (
            _run_batches(engine, list(fallback_unique), batch_size)
            if fallback_unique
            else []
        )
        fallback_map = dict(zip(fallback_unique, fallback_translations))
        for index, plan in plans:
            pieces: list[str] = []
            for kind, value in plan:
                if kind == "translate":
                    pieces.append(fallback_map.get(value) or value)
                else:
                    pieces.append(value)
            stitched = _join_fallback_pieces(pieces)
            pending_results[index] = apply_post_edits(
                pending_lines[index], stitched or pending_lines[index]
            )

    for pending_index, original_index in enumerate(pending_indices):
        results[original_index] = pending_results[pending_index]
    return results


# ---------------------------------------------------------------------------
# Excel extraction / write-back
# ---------------------------------------------------------------------------


@dataclass
class WorkbookStats:
    sheets: int = 0
    scanned_cells: int = 0
    candidate_cells: int = 0
    unique_lines: int = 0
    translated_lines: int = 0
    translated_cells: int = 0
    formula_cells_skipped: int = 0


@dataclass
class WorkbookResult:
    input_path: Path
    output_path: Path
    stats: WorkbookStats
    copied_without_changes: bool = False
    elapsed_seconds: float = 0.0


def split_line_segments(text: str) -> list[tuple[bool, str]]:
    """Split text into (is_line_break, fragment) while preserving the exact break."""
    parts = LINE_BREAK_RE.split(text)
    return [(index % 2 == 1, part) for index, part in enumerate(parts) if part != ""]


def split_edge_whitespace(fragment: str) -> tuple[str, str, str]:
    match = EDGE_WS_RE.match(fragment)
    if not match:
        return "", fragment, ""
    return match.group(1), match.group(2), match.group(3)


def extract_translatable_cores(text: str) -> list[str]:
    cores: list[str] = []
    for is_break, fragment in split_line_segments(text):
        if is_break:
            continue
        _, core, _ = split_edge_whitespace(fragment)
        if core and CHINESE_RE.search(core):
            cores.append(core)
    return cores


def rebuild_cell_text(text: str, translations: Mapping[str, str]) -> str:
    pieces: list[str] = []
    for is_break, fragment in split_line_segments(text):
        if is_break:
            pieces.append(fragment)
            continue
        leading, core, trailing = split_edge_whitespace(fragment)
        if core and CHINESE_RE.search(core) and core in translations:
            pieces.append(leading + translations[core] + trailing)
        else:
            pieces.append(fragment)
    return "".join(pieces)


def _collect_workbook_targets(
    workbook: Any,
) -> tuple[list[tuple[Cell, str]], list[str], WorkbookStats]:
    targets: list[tuple[Cell, str]] = []
    unique: dict[str, None] = {}
    stats = WorkbookStats(sheets=len(workbook.worksheets))

    for worksheet in workbook.worksheets:
        for row in worksheet.iter_rows():
            for cell in row:
                value = cell.value
                if value is None:
                    continue
                stats.scanned_cells += 1
                if not isinstance(value, str):
                    continue
                if value.startswith("="):
                    stats.formula_cells_skipped += 1
                    continue
                if not CHINESE_RE.search(value):
                    continue
                stats.candidate_cells += 1
                targets.append((cell, value))
                for core in extract_translatable_cores(value):
                    unique.setdefault(core, None)

    stats.unique_lines = len(unique)
    return targets, list(unique), stats


def _copy_file_atomic(source: Path, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    handle, temp_name = tempfile.mkstemp(
        prefix=f".{destination.stem}.tmp-", suffix=".xlsx", dir=str(destination.parent)
    )
    os.close(handle)
    temp_path = Path(temp_name)
    try:
        shutil.copy2(source, temp_path)
        os.replace(temp_path, destination)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def _save_workbook_atomic(workbook: Any, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    handle, temp_name = tempfile.mkstemp(
        prefix=f".{destination.stem}.tmp-", suffix=".xlsx", dir=str(destination.parent)
    )
    os.close(handle)
    temp_path = Path(temp_name)
    try:
        workbook.save(str(temp_path))
        os.replace(temp_path, destination)
    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def process_workbook(
    input_path: Path | str,
    output_path: Path | str | None = None,
    *,
    engine: TranslationEngine | None = None,
    glossary: Mapping[str, str] | None = None,
    phrases: Mapping[str, str] | None = None,
    literal_protection: bool = False,
    batch_size: int = DEFAULT_BATCH_SIZE,
    progress_callback: ProgressCallback | None = None,
    on_scanned: ScannedCallback | None = None,
) -> WorkbookResult:
    """Translate one .xlsx workbook and write <stem>_EN.xlsx next to it."""
    started = time.perf_counter()
    source = Path(input_path).expanduser().resolve()
    if not source.is_file():
        raise TranslatorError(f"文件不存在: {source}")
    if source.suffix.lower() != ".xlsx":
        raise TranslatorError(f"仅支持 .xlsx 文件: {source}")
    destination = (
        Path(output_path).expanduser().resolve()
        if output_path is not None
        else output_path_for(source).resolve()
    )
    if destination == source:
        raise TranslatorError("输出路径不能与输入路径相同。")
    if batch_size < 1:
        raise ValueError("batch_size 必须 >= 1")

    try:
        workbook = load_workbook(filename=str(source))
    except Exception as exc:
        raise TranslatorError(
            f"无法读取 Excel 文件（文件损坏、被占用或不是有效的 .xlsx）: {exc}"
        ) from exc

    try:
        targets, unique_lines, stats = _collect_workbook_targets(workbook)
        if on_scanned is not None:
            on_scanned(stats)

        if not unique_lines:
            _copy_file_atomic(source, destination)
            return WorkbookResult(
                input_path=source,
                output_path=destination,
                stats=stats,
                copied_without_changes=True,
                elapsed_seconds=time.perf_counter() - started,
            )

        active_engine = engine
        if active_engine is None:
            active_engine = CTranslate2Engine(default_model_dir(), batch_size=batch_size)

        translated_lines = translate_unique_lines(
            unique_lines,
            active_engine,
            glossary=glossary,
            literal_rules=DEFAULT_LITERAL_RULES if literal_protection else None,
            phrases=phrases,
            batch_size=batch_size,
            progress_callback=progress_callback,
        )
        stats.translated_lines = len(translated_lines)
        translation_map = dict(zip(unique_lines, translated_lines))

        for cell, original in targets:
            updated = rebuild_cell_text(original, translation_map)
            if updated != original:
                cell.value = updated
                stats.translated_cells += 1

        _save_workbook_atomic(workbook, destination)
        return WorkbookResult(
            input_path=source,
            output_path=destination,
            stats=stats,
            copied_without_changes=False,
            elapsed_seconds=time.perf_counter() - started,
        )
    finally:
        workbook.close()


# ---------------------------------------------------------------------------
# Console / CLI helpers
# ---------------------------------------------------------------------------


class ConsoleProgress:
    """Simple ASCII progress bar that works in TTY and redirected logs."""

    def __init__(self, stream: Any = None, width: int = 28) -> None:
        self.stream = stream if stream is not None else sys.stdout
        self.width = max(8, int(width))
        self.interactive = bool(getattr(self.stream, "isatty", lambda: False)())
        self._last_length = 0

    def update(self, done: int, total: int) -> None:
        ratio = (done / total) if total else 1.0
        ratio = max(0.0, min(1.0, ratio))
        filled = int(round(ratio * self.width))
        bar = "#" * filled + "-" * (self.width - filled)
        line = f"  翻译进度: [{bar}] {done}/{total} ({ratio * 100:5.1f}%)"
        if self.interactive:
            padding = max(0, self._last_length - len(line))
            self.stream.write("\r" + line + " " * padding)
            self.stream.flush()
            self._last_length = len(line)
        else:
            self.stream.write(line + "\n")
            self.stream.flush()

    def finish(self) -> None:
        if self.interactive and self._last_length:
            self.stream.write("\n")
            self.stream.flush()
            self._last_length = 0


def parse_dragged_paths(raw: str, *, windows: bool | None = None) -> list[str]:
    """Parse a line of dragged/quoted file paths pasted into the console."""
    if not raw or not raw.strip():
        return []
    if windows is None:
        windows = os.name == "nt"
    try:
        tokens = shlex.split(raw, posix=not windows)
    except ValueError:
        tokens = raw.split()
    paths: list[str] = []
    for token in tokens:
        cleaned = token.strip()
        if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in "\"'":
            cleaned = cleaned[1:-1]
        cleaned = cleaned.strip()
        if cleaned:
            paths.append(cleaned)
    return paths


def validate_input_files(
    raw_files: Iterable[str],
) -> tuple[list[Path], list[tuple[str, str]]]:
    valid: list[Path] = []
    invalid: list[tuple[str, str]] = []
    seen: set[str] = set()
    for raw in raw_files:
        text = str(raw).strip().strip('"').strip("'").strip()
        if not text:
            continue
        path = Path(os.path.expandvars(os.path.expanduser(text)))
        if path.name.startswith("~$"):
            invalid.append((text, "Excel 临时锁文件，已跳过"))
            continue
        if path.suffix.lower() != ".xlsx":
            invalid.append((text, "仅支持 .xlsx 文件"))
            continue
        if not path.exists():
            invalid.append((text, "文件不存在"))
            continue
        if not path.is_file():
            invalid.append((text, "不是文件"))
            continue
        resolved = path.resolve()
        key = str(resolved).lower() if os.name == "nt" else str(resolved)
        if key in seen:
            continue
        seen.add(key)
        valid.append(resolved)
    return valid, invalid


def _configure_console() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is None:
            continue
        try:
            reconfigure(errors="replace")
        except Exception:
            pass


def _print_banner() -> None:
    print("=" * 60)
    print("  ExcelTranslator - 离线 Excel 中译英工具")
    print("  模型: Helsinki-NLP/opus-mt-zh-en (CTranslate2 int8, CPU)")
    print("=" * 60)


def _pause_before_exit(success: bool) -> None:
    message = (
        "全部完成，按回车键退出..."
        if success
        else "处理结束（存在错误），按回车键退出..."
    )
    try:
        input(message)
    except (EOFError, KeyboardInterrupt):
        print()


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog=APP_NAME,
        description="离线将 .xlsx 中的中文/中英混杂内容翻译为英文，输出 <原名>_EN.xlsx。",
    )
    parser.add_argument(
        "files",
        nargs="*",
        help="要处理的 .xlsx 文件（支持把多个文件拖到 exe 图标上）",
    )
    parser.add_argument(
        "--no-pause",
        action="store_true",
        help="处理结束后不等待按回车（供脚本/CI 使用）",
    )
    parser.add_argument(
        "--model-dir",
        type=Path,
        default=None,
        help="CTranslate2 模型目录（默认: 程序目录/models/zh-en）",
    )
    parser.add_argument(
        "--glossary",
        type=Path,
        default=None,
        help="术语表 JSON 路径（默认: 程序目录/glossary.json）",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=DEFAULT_BATCH_SIZE,
        help=f"批处理大小（默认 {DEFAULT_BATCH_SIZE}）",
    )
    parser.add_argument(
        "--beam-size",
        type=int,
        default=DEFAULT_BEAM_SIZE,
        help=f"束搜索宽度（默认 {DEFAULT_BEAM_SIZE}）",
    )
    parser.add_argument(
        "--intra-threads",
        type=int,
        default=0,
        help="单实例 CPU 线程数（默认按核心数自动设置）",
    )
    parser.add_argument(
        "--inter-threads",
        type=int,
        default=0,
        help="并发翻译实例数（默认按核心数自动设置）",
    )
    parser.add_argument(
        "--no-default-glossary",
        action="store_true",
        help="不使用内置默认业务术语表",
    )
    parser.add_argument(
        "--no-literal-protection",
        action="store_true",
        help="不保护电话/金额/日期/编号等字面量",
    )
    parser.add_argument(
        "--suggest-glossary",
        action="store_true",
        help="只分析输入文件，生成术语候选 JSON，不做翻译",
    )
    parser.add_argument(
        "--suggest-output",
        type=Path,
        default=None,
        help="术语候选输出路径（默认: 程序目录/glossary.suggestions.json）",
    )
    parser.add_argument(
        "--suggest-min-count",
        type=int,
        default=3,
        help="术语候选最少出现次数（默认 3）",
    )
    parser.add_argument(
        "--suggest-top",
        type=int,
        default=50,
        help="最多输出多少条术语候选（默认 50）",
    )
    parser.add_argument(
        "--diagnose",
        action="store_true",
        help="只检查运行环境、模型文件和权限，不做翻译",
    )
    return parser


def _run_diagnostics(args: argparse.Namespace) -> int:
    """Print and save a self-contained report for permission / IT-policy troubleshooting."""
    app_dir = get_app_dir()
    model_dir = args.model_dir if args.model_dir is not None else default_model_dir()
    lines: list[str] = []

    def emit(message: str = "") -> None:
        print(message)
        lines.append(message)

    exit_code = 0
    try:
        emit("诊断模式（只检查环境，不翻译文件）")
        emit(f"  程序路径: {sys.executable}")
        emit(f"  程序目录: {app_dir}")
        emit(f"  当前目录: {Path.cwd()}")
        emit(
            "  当前用户(环境变量): "
            + str(os.environ.get("USERNAME") or os.environ.get("USER") or "<未知>")
        )
        if os.name == "nt":
            try:
                whoami = subprocess.check_output(
                    ["whoami"], text=True, errors="replace", timeout=10
                ).strip()
                emit(f"  当前用户(whoami): {whoami}")
                groups = subprocess.check_output(
                    ["whoami", "/groups"], text=True, errors="replace", timeout=10
                )
                emit(
                    "  管理员组(S-1-5-32-544): "
                    + ("YES" if "S-1-5-32-544" in groups else "NO")
                )
            except Exception as exc:
                emit(f"  用户身份检测: 无法判断 - {exc}")
        emit(f"  临时目录: {tempfile.gettempdir()}")
        emit(f"  冻结运行: {bool(getattr(sys, 'frozen', False))}")
        emit(f"  Python: {sys.version.split()[0]}")

        for directory in (app_dir, app_dir / "models", app_dir / "models" / "zh-en"):
            try:
                readable = directory.is_dir()
            except OSError as exc:
                readable = f"错误: {exc}"
            emit(f"  目录可访问: {directory} -> {readable}")

        for name in REQUIRED_MODEL_FILES:
            path = Path(model_dir) / name
            try:
                size = path.stat().st_size if path.is_file() else -1
            except OSError as exc:
                size = f"错误: {exc}"
            emit(f"  模型文件: {name} -> {size}")

        for name in ("glossary.json", "glossary.default.json"):
            path = app_dir / name
            try:
                state = "存在" if path.is_file() else "不存在（可忽略）"
            except OSError as exc:
                state = f"错误: {exc}"
            emit(f"  术语文件: {name} -> {state}")

        for label, directory in (
            ("程序目录", app_dir),
            ("临时目录", Path(tempfile.gettempdir())),
        ):
            try:
                handle, temp_name = tempfile.mkstemp(
                    prefix="exceltranslator_diag_", suffix=".txt", dir=str(directory)
                )
                os.write(handle, b"ok")
                os.close(handle)
                Path(temp_name).unlink(missing_ok=True)
                emit(f"  写入测试 {label}: OK")
            except Exception as exc:
                emit(f"  写入测试 {label}: 失败 - {exc}")

        if os.name == "nt":
            try:
                marked = os.path.exists(str(Path(sys.executable)) + ":Zone.Identifier")
                emit(
                    "  网络下载标记: "
                    + ("存在（右键 zip → 属性 → 解除锁定）" if marked else "无")
                )
            except Exception as exc:
                emit(f"  网络下载标记: 无法判断 - {exc}")

        try:
            engine = CTranslate2Engine(model_dir)
            sample = engine.translate_batch(["测试"])[0]
            emit(
                f"  翻译引擎: 加载成功（intra={engine.intra_threads}, "
                f"inter={engine.inter_threads}）"
            )
            emit(f"  翻译冒烟: {sample!r}")
        except Exception as exc:
            emit(f"  翻译引擎: 失败 - {exc}")
            exit_code = 1

        if exit_code == 0:
            emit("诊断完成。若仍无法启动，问题发生在 Windows 启动 exe 之前（权限/IT 策略/杀软）。")
            emit("请把本页或 diagnose.log 发给 IT，并说明该程序不需要管理员权限、不会写系统目录。")
        else:
            emit("诊断未通过：请查看上面的失败项，并把本页或 diagnose.log 发给 IT。")
    finally:
        log_text = "\n".join(lines) + "\n"
        written: Path | None = None
        for target in (
            app_dir / "diagnose.log",
            Path(tempfile.gettempdir()) / "exceltranslator_diagnose.log",
        ):
            try:
                target.write_text(log_text, encoding="utf-8-sig")
                written = target
                break
            except Exception:
                continue
        if written is not None:
            print(f"诊断日志已写入: {written}")
        else:
            print("诊断日志写入失败（程序目录和临时目录都不可写）。")
    return exit_code


def _run_suggestion(raw_files: Sequence[str], args: argparse.Namespace) -> int:
    valid_files, invalid = validate_input_files(raw_files)
    for name, reason in invalid:
        print(f"[跳过] {name}: {reason}")
    if not valid_files:
        print("没有可分析的 .xlsx 文件。")
        return 1

    include_defaults = not args.no_default_glossary
    try:
        existing = load_effective_glossary(args.glossary, include_defaults=include_defaults)
    except GlossaryError as exc:
        print(f"[警告] 术语表无效，已忽略: {exc}")
        existing = dict(DEFAULT_GLOSSARY) if include_defaults else {}

    suggestions = suggest_glossary_terms(
        valid_files,
        min_count=args.suggest_min_count,
        top=args.suggest_top,
        existing=existing,
    )
    output = args.suggest_output or (get_app_dir() / "glossary.suggestions.json")
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(
        json.dumps(suggestions, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    print(f"已生成术语候选: {output}（{len(suggestions)} 条）")
    print("请用英文填写 value；不需要的条目请整行删除。")
    print("改名为 glossary.json 并放到 ExcelTranslator.exe 同目录，即可覆盖默认术语。")
    return 0


def _process_cli_files(raw_files: Sequence[str], args: argparse.Namespace) -> int:
    valid_files, invalid = validate_input_files(raw_files)
    for name, reason in invalid:
        print(f"[跳过] {name}: {reason}")
    if not valid_files:
        print("没有可处理的 .xlsx 文件。")
        return 1

    glossary_path = args.glossary if args.glossary is not None else default_glossary_path()
    include_defaults = not args.no_default_glossary
    try:
        glossary = load_effective_glossary(
            glossary_path, include_defaults=include_defaults
        )
    except GlossaryError as exc:
        print(f"[警告] 术语表无效，已忽略: {exc}")
        glossary = dict(DEFAULT_GLOSSARY) if include_defaults else {}
    if glossary:
        label = "含内置默认术语" if include_defaults else "用户术语"
        print(f"已加载{label}: {glossary_path}（{len(glossary)} 条）")
    phrases: dict[str, str] = {}
    if include_defaults:
        phrases.update(DEFAULT_PHRASES)
        # User glossary entries override built-in phrase translations.
        for key in list(phrases):
            if key in glossary:
                phrases[key] = glossary[key]

    model_dir = args.model_dir if args.model_dir is not None else default_model_dir()
    print(f"正在加载翻译模型: {model_dir}")
    engine = CTranslate2Engine(
        model_dir,
        intra_threads=args.intra_threads or None,
        inter_threads=args.inter_threads or None,
        beam_size=args.beam_size,
        batch_size=args.batch_size,
    )
    print(
        f"模型加载完成（intra_threads={engine.intra_threads}, "
        f"inter_threads={engine.inter_threads}）"
    )

    successes: list[WorkbookResult] = []
    failures: list[tuple[Path, str]] = []

    for index, path in enumerate(valid_files, 1):
        print(f"\n[{index}/{len(valid_files)}] 文件: {path.name}")
        progress = ConsoleProgress()

        def on_scanned(stats: WorkbookStats, _progress: ConsoleProgress = progress) -> None:
            print(
                f"  工作表 {stats.sheets} 个 | 待翻译单元格 {stats.candidate_cells} 个 | "
                f"去重后待翻译条目 {stats.unique_lines} 条"
            )
            if stats.unique_lines:
                _progress.update(0, stats.unique_lines)

        result: WorkbookResult | None = None
        error: Exception | None = None
        try:
            result = process_workbook(
                path,
                engine=engine,
                glossary=glossary,
                phrases=phrases,
                literal_protection=not args.no_literal_protection,
                batch_size=args.batch_size,
                progress_callback=progress.update,
                on_scanned=on_scanned,
            )
        except Exception as exc:
            error = exc
        finally:
            progress.finish()
        if error is not None or result is None:
            message = str(error) if error is not None else "未知错误"
            failures.append((path, message))
            print(f"  [失败] {message}")
            continue
        successes.append(result)
        if result.copied_without_changes:
            print("  未发现需要翻译的中文内容，已复制原文件。")
        else:
            print(
                f"  已翻译 {result.stats.translated_cells}/{result.stats.candidate_cells} 个单元格，"
                f"耗时 {result.elapsed_seconds:.2f} 秒"
            )
        print(f"  输出: {result.output_path}")

    print("\n" + "=" * 60)
    print(f"处理完成: 成功 {len(successes)} 个，失败 {len(failures)} 个")
    for result in successes:
        print(f"  [成功] {result.output_path}")
    for path, error in failures:
        print(f"  [失败] {path} -> {error}")
    print("=" * 60)
    return 0 if not failures else 1


def main(argv: Sequence[str] | None = None) -> int:
    _configure_console()
    parser = _build_parser()
    args = parser.parse_args(argv)
    if args.batch_size < 1:
        parser.error("--batch-size 必须 >= 1")
    if args.beam_size < 1:
        parser.error("--beam-size 必须 >= 1")
    if args.intra_threads < 0 or args.inter_threads < 0:
        parser.error("--intra-threads / --inter-threads 不能为负数")
    if args.suggest_min_count < 1 or args.suggest_top < 1:
        parser.error("--suggest-min-count / --suggest-top 必须 >= 1")

    if args.files or args.diagnose:
        raw_files = list(args.files)
        _print_banner()
    else:
        _print_banner()
        print("请把 .xlsx 文件拖到本窗口（或直接拖到 ExcelTranslator.exe 图标上），然后按回车。")
        print("提示: 可以一次拖入多个文件。")
        try:
            raw = input("文件路径（直接回车退出）: ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return 0
        if not raw:
            print("未选择文件，已退出。")
            return 0
        raw_files = parse_dragged_paths(raw)

    exit_code = 1
    try:
        if args.diagnose:
            exit_code = _run_diagnostics(args)
        elif args.suggest_glossary:
            exit_code = _run_suggestion(raw_files, args)
        else:
            exit_code = _process_cli_files(raw_files, args)
    except KeyboardInterrupt:
        print("\n已取消。")
        exit_code = 130
    except Exception as exc:
        print(f"\n[错误] {exc}")
        exit_code = 1
    finally:
        if not args.no_pause:
            _pause_before_exit(exit_code == 0)
    return exit_code


if __name__ == "__main__":
    raise SystemExit(main())
