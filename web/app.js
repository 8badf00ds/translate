/* ExcelTranslator Web - offline browser translation POC */
(() => {
  "use strict";

  const DEFAULT_GLOSSARY = {
    "产品名称": "Product Name", "产品描述": "Product Description", "客户名称": "Customer Name",
    "供应商名称": "Supplier Name", "合同金额": "Contract Amount", "订单金额": "Order Amount",
    "合同编号": "Contract No.", "订单编号": "Order No.", "负责人": "Owner", "备注": "Remarks",
    "状态": "Status", "已完成": "Completed", "进行中": "In Progress", "未开始": "Not Started",
    "待定": "TBD", "不适用": "N/A", "截止日期": "Due Date", "交付日期": "Delivery Date",
    "创建日期": "Created Date", "更新时间": "Updated At", "数量": "Quantity", "单价": "Unit Price",
    "总价": "Total Amount", "合计": "Total", "税率": "Tax Rate", "销售额": "Sales Amount",
    "同比增长": "YoY Growth", "环比增长": "MoM Growth", "联系电话": "Contact Number",
    "电话号码": "Phone Number", "邮箱地址": "Email Address", "有限公司": "Co., Ltd.",
    "华东大区": "East China Region", "发票抬头": "Invoice Title", "序号": "No.",
  };

  const DEFAULT_PHRASES = {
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
    "多因素认证": "Multi-Factor Authentication"
  };

  // [sourcePattern, translationPattern, replacement] - only applied when source matches.
  const POST_EDIT_RULES = [
    [/不影响上线/, /\baccess\b/gi, "go-live"],
    [/不影响/, /\bwithout prejudice to\b/gi, "with no impact on"],
    [/不影响/, /\bwithout prejudice\b/gi, "with no impact"],
    [/不影响/, /\bdoesn't affect\b/gi, "does not affect"],
    [/APP端/, /\baPP end\b/gi, "APP"],
    [/网页端/, /\ba web end\b/gi, "web"],
    [/网页端/, /\bweb end\b/gi, "web"],
    [/回归测试/, /\breturn tests?\b/gi, "regression test"],
    [/回归验证/, /\b(?:will be )?returned for verification\b/gi, "is pending regression verification"],
    [/回归验证/, /\bpending verification\b/gi, "pending regression verification"],
    [/测试用例/, /\b(?:test example|use case|use example)\b/gi, "test case"],
    [/执行通过/, /\bexecution through\b/gi, "execution passed"],
    [/缺陷编号/, /\bshortfall numbering\b/gi, "defect ID"],
    [/缺陷标题/, /\bshortfall title\b/gi, "defect title"],
    [/缺陷描述/, /\bdeficiencies description\b/gi, "defect description"],
    [/缺陷/, /\b(?:shortfall|deficiencies|deficiency|flaw)\b/gi, "defect"],
    [/修复/, /\brestoration\b/gi, "fix"],
    [/修复/, /\brepaired\b/gi, "fixed"],
    [/待修复/, /\bto be repaired\b/gi, "to be fixed"],
    [/复现步骤/, /\brecover steps\b/gi, "steps to reproduce"],
    [/复现概率/, /\brecover probability\b/gi, "reproduction rate"],
    [/复现/, /\bunable to repeat\b/gi, "cannot reproduce"],
    [/复现/, /\bcannot be repeated\b/gi, "cannot be reproduced"],
    [/复现/, /\bcannot repeat\b/gi, "cannot reproduce"],
    [/复现/, /\brecovery\b/gi, "reproduction"],
    [/复现/, /\brecovered\b/gi, "reproduced"],
    [/复现/, /\brecovering\b/gi, "reproducing"],
    [/复现/, /\brecover\b/gi, "reproduce"],
    [/复现步骤/, /\bthe steps\b/gi, "the steps to reproduce"],
    [/补充/, /\bsupplement\b/gi, "provide"],
    [/日志/, /\blog\b/gi, "logs"],
    [/弱网/, /\b(?:weakness|weak net)\b/gi, "weak network"],
    [/闪退/, /\bflashback\b/gi, "crash"],
    [/卡顿/, /\bcarton\b/gi, "lag"],
    [/幂等/, /\b(?:equivalency|equivalence|waiting)\b/gi, "idempotency"],
    [/接口/, /\binterface\b/gi, "API"],
    [/冲正/, /\bneeds to be straight\b/gi, "needs to be reversed"],
    [/冲正/, /\byes!?/gi, "reversal"],
    [/交易成功/, /\bit's a successful deal\b/gi, "transaction successful"],
    [/交易/, /\bdeal\b/gi, "transaction"],
    [/提现手续费/, /\bpayment charges at\b/gi, "withdrawal fee is"],
    [/提现手续费/, /\bpayment of\b/gi, "withdrawal fee is"],
    [/提现手续费/, /\bwithdrawal of\b/gi, "withdrawal fee is"],
    [/提现手续费/, /\bof fees\b/gi, ""],
    [/提现/, /\bpayment\b/gi, "withdrawal"],
    [/%/, /\bper cent\b/gi, "%"],
    [/充值/, /\bfill\b/gi, "top-up"],
    [/交易流水/, /\b(?:trading fluids|transaction stream)\b/gi, "transaction history"],
    [/手机银行/, /\bcellular bank\b/gi, "mobile banking"],
    [/网银/, /\blean money\b/gi, "online banking"],
    [/销户/, /\bvendors?\b/gi, "account closure"],
    [/挂失/, /\bhang up\b/gi, "report loss"],
    [/补卡/, /\bcredit card\b/gi, "card replacement"],
    [/清算/, /\bliquidation\b/gi, "clearing"],
    [/申购/, /\brequisitions?\b/gi, "subscription"],
    [/跨行转账/, /\bcross line transfers?\b/gi, "interbank transfer"],
    [/行内转账/, /\bintra-line transfers?\b/gi, "intra-bank transfer"],
    [/授信额度/, /\bamount awarded\b/gi, "credit limit"],
    [/临时额度/, /\btemporary level\b/gi, "temporary credit limit"],
    [/额度/, /\bamounts?\b/gi, "credit limit"],
    [/可用额度恢复/, /\brecovering of available credit limit\b/gi, "the available credit limit is restored"],
    [/定期存款/, /\bperiodic deposit\b/gi, "fixed deposit"],
    [/活期存款/, /\bcurrent deposit\b/gi, "demand deposit"],
    [/理财/, /\bfinancial management\b/gi, "wealth management"],
    [/弹窗/, /\b(?:pop the window|window tip)\b/gi, "pop-up prompt"],
    [/退出登录/, /\bexit the login\b/gi, "log out"],
    [/下拉框/, /\b(?:down frame|drop box)\b/gi, "dropdown"],
    [/开户行/, /\bopening line\b/gi, "bank"],
    [/单选框/, /\bsingle box\b/gi, "radio button"],
    [/埋点/, /\bbury it\b/gi, "event tracking"],
    [/抓包/, /\bgrab the bag\b/gi, "packet capture"],
    [/切后台/, /\bcut the backstage\b|\bswitch to the backstage\b/gi, "switch to background"],
    [/切换至后台/, /\bswitch to the backstage\b/gi, "switch to the background"],
    [/预发环境/, /\badvance environment\b/gi, "staging environment"],
    [/联调环境/, /\bcommunication environment\b/gi, "integration environment"],
    [/遗留问题/, /\blegacy issues?\b/gi, "open issues"],
    [/风险点/, /\brisk point\b/gi, "risk"],
    [/不阻塞/, /\bno blockage\b/gi, "non-blocking"],
    [/验收测试/, /\breceiving and inspection test\b/gi, "UAT"],
    [/压力测试/, /\bpressure test\b/gi, "stress test"],
    [/联调测试/, /\bconnectivity testing\b/gi, "integration testing"],
    [/功能测试/, /\bfunction test\b/gi, "functional testing"],
    [/自动化测试/, /\bautomation testing\b/gi, "automated testing"],
    [/功能正常/, /\bit's working\b/gi, "functioning normally"],
    [/功能异常/, /\binvalid function\b/gi, "function abnormal"],
    [/验证通过/, /\bauthentication passed\b/gi, "verification passed"],
    [/验证不通过/, /\bauthentication failed\b/gi, "verification failed"],
    [/短信验证码/, /\b(?:text message|SMS) authentication code\b/gi, "SMS verification code"],
    [/验证码/, /\bauthentication code\b/gi, "verification code"],
    [/手机号/, /\bcell (?:phone|number)\b/gi, "mobile number"],
    [/实名认证/, /\bauthenticated with real name\b/gi, "completed real-name verification"],
    [/首页/, /\b(?:first|front) page\b/gi, "home page"],
    [/提交按钮/, /\bsubmission button\b/gi, "submit button"],
    [/页面提示/, /\bpage hint\b/gi, "the page shows"],
    [/操作成功/, /\bsuccessful operation\b/gi, "Operation Successful"],
    [/登录页面输入/, /\blogin page entered\b/gi, "on the login page, enter"],
    [/点击登录/, /\bclicked login\b/gi, "click login"],
    [/跳转至/, /\bjumped to\b/gi, "jump to"],
    [/提示余额不足/, /\b(?:reminding of insufficient balance|shortfall in hint balance|alert the balance (?:is|to be) insufficient)\b/gi, "the page shows 'Insufficient Balance'"],
    [/验证码错误/, /\bhint the wrong (?:authentication|verification) code\b/gi, "the page shows 'Incorrect Verification Code'"],
    [/提示密码错误/, /\bwrong password hint\b/gi, "the page shows 'Incorrect Password'"],
    [/未登录用户点击我的/, /\bdo not login user click on me and jump to login page\b/gi, "when a user is not logged in, tapping 'Me' redirects to the login page"],
    [/点击忘记密码/, /\bclick to forget the password and get back to the password page\b/gi, "click Forgot Password to go to the password recovery page"],
    [/接口返回超时/, /\bAPI returns timeout\b/gi, "when the API times out"],
    [/返回超时/, /\breturns timeout\b/gi, "times out"],
    [/前端展示/, /\bfront-?end display of\b/gi, "the frontend shows"],
    [/网络异常/, /\bnetwork anomalies\b/gi, "a network error"],
    [/重复提交/, /\brepeat submit\b|\brepeat orders\b/gi, "submit the order repeatedly"],
    [/提交后页面刷新/, /\bupdate page after submission\b/gi, "after submission, the page refreshes"],
    [/加载正常/, /\bload normal\b/gi, "loads normally"],
    [/返回上一页/, /\bback to previous page\b/gi, "go back to the previous page"],
    [/数据保留/, /\bdata retention\b/gi, "data is retained"],
    [/绑卡/, /\bbond card\b/gi, "card binding"],
    [/绑卡/, /\bbinding card\b/gi, "card binding"],
    [/绑卡/, /\bvalidate cards\b/gi, "verify the card binding function"],
    [/页面展示暂无数据/, /\bpage display not available\b/gi, "the page shows no data"]
  ];

  const LITERAL_RULES = [
    { name: "date", re: /\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?/g,
      replace: (m) => { const p = m[0].match(/\d+/g); return p && p.length >= 3 ? `${p[0].padStart(4,"0")}-${p[1].padStart(2,"0")}-${p[2].padStart(2,"0")}` : m[0]; } },
    { name: "cny", re: /(\d[\d,]*(?:\.\d+)?)\s*(?:元|人民币|RMB|￥|¥)/g, replace: (m) => `CNY ${m[1]}` },
    { name: "phone", re: /(?<!\d)(?:\+?86[-\s]?)?(?:1[3-9]\d-\d{4}-\d{4}|1[3-9]\d{9})(?!\d)|(?<!\d)0\d{2,3}-\d{7,8}(?!\d)/g, replace: (m) => m[0] },
    { name: "email", re: /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, replace: (m) => m[0] },
    { name: "url", re: /https?:\/\/[^\s，。；、）)]+/g, replace: (m) => m[0] },
    { name: "version", re: /\bv?\d+\.\d+(?:\.\d+)+\b/g, replace: (m) => m[0] },
    { name: "idcode", re: /\b[A-Za-z]{2,}[-_]?\d{4,}\b/g, replace: (m) => m[0] },
    { name: "time", re: /\b\d{1,2}:\d{2}(?::\d{2})?\b/g, replace: (m) => m[0] },
    { name: "percent", re: /\b\d+(?:\.\d+)?\s*%\b/g, replace: (m) => m[0] },
    { name: "longnum", re: /\b\d{6,}\b/g, replace: (m) => m[0] },
  ];

  const CHINESE_RE = /[\u4e00-\u9fff]/;
  const LINE_BREAK_RE = /(\r\n|\n|\r)/g;
  let translator = null;
  let translatorPromise = null;
  let glossary = { ...DEFAULT_GLOSSARY };
  let glossaryRegex = buildGlossaryRegex(glossary);
  const phrases = { ...DEFAULT_PHRASES };

  const $ = (id) => document.getElementById(id);
  const logEl = $("log");
  const statusEl = $("status");
  const progressEl = $("progress");
  const initBtn = $("init");

  function log(message) {
    logEl.classList.remove("hidden");
    const time = new Date().toLocaleTimeString("zh-CN", { hour12: false });
    logEl.textContent += `[${time}] ${message}\n`;
    logEl.scrollTop = logEl.scrollHeight;
  }
  function status(message) { statusEl.textContent = message; log(message); }
  function progress(done, total) {
    const pct = total ? Math.round((done / total) * 100) : 0;
    progressEl.style.width = `${pct}%`;
    statusEl.textContent = `进度 ${done}/${total} (${pct}%)`;
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }
  function buildGlossaryRegex(g) {
    const keys = Object.keys(g).sort((a, b) => b.length - a.length);
    return keys.length ? new RegExp(keys.map(escapeRe).join("|"), "g") : null;
  }
  function normalizeSpacing(text) {
    return text.replace(/\s+/g, " ").trim()
      .replace(/\s+([,.;:!?%)\]])/g, "$1")
      .replace(/([(\[])\s+/g, "$1");
  }
  function normalizeForModel(text) {
    // The original Marian model was trained with SentencePiece nmt_nfkc normalization.
    try { return text.normalize("NFKC"); } catch (_) { return text; }
  }
  const PUNCT_TRANSLATION = { "。": ".", "．": ".", "！": "!", "？": "?", "：": ":", "；": ";", "，": ",", "、": "," };
  function hasOwn(obj, key) { return Object.prototype.hasOwnProperty.call(obj, key); }
  function lookupPhrase(line) {
    const key = line.trim();
    if (hasOwn(phrases, key)) return phrases[key];
    const match = key.match(/^(.+?)([。．.！!？?：:；;，,、]+)$/);
    if (match) {
      const core = match[1].trim();
      if (hasOwn(phrases, core)) {
        const tail = match[2].split("").map((ch) => PUNCT_TRANSLATION[ch] || ch).join("");
        return phrases[core] + tail;
      }
    }
    return undefined;
  }
  function applyPostEdits(source, translation) {
    let result = translation;
    for (const [sourceRe, targetRe, replacement] of POST_EDIT_RULES) {
      if (sourceRe.test(source)) {
        targetRe.lastIndex = 0;
        result = result.replace(targetRe, replacement);
      }
    }
    result = normalizeSpacing(result)
      .replace(/\s+%/g, "%")
      .replace(/"\s*([^"]*?)\s*"/g, '"$1"');
    if (/^[a-z][a-z]/.test(result)) result = result[0].toUpperCase() + result.slice(1);
    return result;
  }
  const CJK_PUNCT_TRANS = {
    "（": "(", "）": ")", "【": "[", "】": "]", "，": ",", "。": ".",
    "；": ";", "：": ":", "！": "!", "？": "?", "、": ",",
    "“": "\"", "”": "\"", "‘": "'", "’": "'",
  };
  function translateCjkPunctuation(text) {
    return text.replace(/[（）【】，。；：！？、“”‘’]/g, (ch) => CJK_PUNCT_TRANS[ch] || ch);
  }
  function segmentLine(text) {
    const matches = findMatches(text);
    if (!matches.length) return [{ kind: "text", value: text }];
    const parts = [];
    let last = 0;
    for (const match of matches) {
      if (match.start > last) parts.push({ kind: "text", value: text.slice(last, match.start) });
      parts.push({ kind: match.priority === 0 ? "term" : "fixed", value: match.fixed });
      last = match.end;
    }
    if (last < text.length) parts.push({ kind: "text", value: text.slice(last) });
    return parts;
  }
  function needsSpace(previous, following) {
    if (!previous || !following) return false;
    if (",.;:!?%)]}\"'".includes(following)) return false;
    if ("([{\"'".includes(previous)) return false;
    return true;
  }
  function joinFallbackPieces(pieces) {
    let result = "";
    for (const piece of pieces) {
      const trimmed = piece.trim();
      if (!trimmed) continue;
      if (result && needsSpace(result[result.length - 1], trimmed[0])) result += " ";
      result += trimmed;
    }
    return normalizeSpacing(result);
  }
  function findMatches(text) {
    const raw = [];
    if (glossaryRegex) {
      glossaryRegex.lastIndex = 0;
      let m;
      while ((m = glossaryRegex.exec(text)) !== null) {
        raw.push({ start: m.index, end: m.index + m[0].length, fixed: glossary[m[0]], priority: 0 });
        if (!m[0]) glossaryRegex.lastIndex += 1;
      }
    }
    LITERAL_RULES.forEach((rule, index) => {
      rule.re.lastIndex = 0;
      let m;
      while ((m = rule.re.exec(text)) !== null) {
        raw.push({ start: m.index, end: m.index + m[0].length, fixed: rule.replace(m), priority: index + 1 });
        if (!m[0]) rule.re.lastIndex += 1;
      }
    });
    raw.sort((a, b) => a.start - b.start || (b.end - b.start) - (a.end - a.start) || a.priority - b.priority);
    const accepted = [];
    let lastEnd = 0;
    for (const item of raw) {
      if (item.start < lastEnd) continue;
      accepted.push(item);
      lastEnd = item.end;
    }
    return accepted;
  }
  function protect(text) {
    const matches = findMatches(text);
    if (!matches.length) return { text, mapping: {} };
    let prefix = "XQZ";
    const pad = (i) => `${prefix}${i}QX`;
    while (matches.some((_, i) => text.includes(pad(i)))) prefix += "X";
    let result = "";
    const mapping = {};
    let last = 0;
    matches.forEach((match, index) => {
      result += text.slice(last, match.start);
      const token = pad(index);
      mapping[token] = match.fixed;
      result += token;
      last = match.end;
    });
    result += text.slice(last);
    return { text: result, mapping };
  }
  function restore(translated, mapping) {
    let result = translated;
    const tokens = Object.keys(mapping);
    if (!tokens.length) return { ok: true, text: result };
    for (const token of tokens) {
      const pattern = new RegExp(token.split("").map(escapeRe).join("[\\s\\-_]*"), "gi");
      const matches = [...result.matchAll(pattern)];
      if (matches.length !== 1) return { ok: false, text: translated };
      const match = matches[0];
      result = result.slice(0, match.index) + ` ${mapping[token]} ` + result.slice(match.index + match[0].length);
    }
    return { ok: true, text: normalizeSpacing(result) };
  }
  function splitLineSegments(text) {
    LINE_BREAK_RE.lastIndex = 0;
    // Keep the original split index so blank lines / leading newlines do not flip
    // the text/line-break parity.
    return text.split(LINE_BREAK_RE)
      .map((part, index) => ({ isBreak: index % 2 === 1, part }))
      .filter((segment) => segment.part !== "");
  }
  function extractCores(text) {
    const cores = [];
    for (const segment of splitLineSegments(text)) {
      if (segment.isBreak) continue;
      const core = segment.part.replace(/^\s+|\s+$/g, "");
      if (core && CHINESE_RE.test(core)) cores.push(core);
    }
    return cores;
  }
  function rebuildCell(text, translations) {
    let result = "";
    for (const segment of splitLineSegments(text)) {
      if (segment.isBreak) { result += segment.part; continue; }
      const leading = (segment.part.match(/^\s*/) || [""])[0];
      const trailing = (segment.part.match(/\s*$/) || [""])[0];
      const core = segment.part.slice(leading.length, segment.part.length - trailing.length);
      if (core && CHINESE_RE.test(core) && translations.has(core)) {
        result += leading + translations.get(core) + trailing;
      } else {
        result += segment.part;
      }
    }
    return result;
  }
  async function loadUserGlossary() {
    try {
      const response = await fetch("./glossary.json", { cache: "no-store" });
      if (!response.ok) return;
      const user = await response.json();
      for (const [key, value] of Object.entries(user)) {
        if (typeof key === "string" && typeof value === "string" && key.trim()) {
          const term = key.trim();
          const translation = value.trim();
          glossary[term] = translation;
          if (hasOwn(phrases, term)) phrases[term] = translation;
        }
      }
      glossaryRegex = buildGlossaryRegex(glossary);
      log(`已加载用户术语表 ${Object.keys(user).length} 条`);
    } catch (error) {
      log("未找到用户术语表，使用内置术语表");
    }
  }
  async function loadTranslator() {
    if (!window.transformers) {
      window.transformers = await import("./vendor/transformers.web.min.js");
    }
    if (!window.transformers) throw new Error("transformers.js 未加载");
    const env = window.transformers.env;
    env.allowLocalModels = true;
    env.allowRemoteModels = false;
    env.localModelPath = "./models/";
    if (env.backends && env.backends.onnx && env.backends.onnx.wasm) {
      env.backends.onnx.wasm.wasmPaths = new URL("./vendor/", window.location.href).href;
      const cores = (typeof navigator !== "undefined" && navigator.hardwareConcurrency) || 1;
      const isolated = typeof self !== "undefined" && self.crossOriginIsolated;
      env.backends.onnx.wasm.numThreads = isolated ? Math.max(1, Math.min(4, cores)) : 1;
      log(`WASM 推理线程: ${env.backends.onnx.wasm.numThreads}${isolated ? "" : "（未启用跨源隔离，回退单线程）"}`);
    }
    status("正在加载离线翻译模型，请稍候...");
    const lastProgress = new Map();
    translator = await window.transformers.pipeline("translation", "opus-mt-zh-en", {
      dtype: "q8",
      device: "wasm",
      progress_callback: (p) => {
        if (p.status === "progress" && p.progress) {
          const file = p.file || "";
          const pct = Math.round(p.progress);
          const previous = lastProgress.get(file);
          if (previous === undefined || pct === 100 || pct - previous >= 10) {
            lastProgress.set(file, pct);
            log(`模型加载 ${file} ${pct}%`);
          }
        }
      },
    });
    log("翻译模型加载完成");
    return translator;
  }
  function initTranslator() {
    if (translator) return Promise.resolve(translator);
    if (!translatorPromise) {
      translatorPromise = loadTranslator().catch((error) => {
        translatorPromise = null;
        throw error;
      });
    }
    return translatorPromise;
  }
  const MAX_SOURCE_TOKENS = 480;
  const PRIMARY_BREAK_RE = /[^。！？!?；;]+[。！？!?；;]*|[。！？!?；;]+/g;
  const SECONDARY_BREAK_RE = /[^，,、：:]+[，,、：:]*|[，,、：:]+/g;
  function countTokens(engine, text) {
    const tokenizer = engine && engine.tokenizer;
    if (!tokenizer || typeof tokenizer.encode !== "function") return null;
    try {
      const ids = tokenizer.encode(normalizeForModel(text));
      return ids && typeof ids.length === "number" ? ids.length : null;
    } catch (_) {
      return null;
    }
  }
  function fitsSourceLimit(engine, text, maxTokens) {
    const count = countTokens(engine, text);
    if (count === null) return text.length <= 800;
    return count <= maxTokens;
  }
  function isAsciiWordChar(ch) {
    return !!ch && /[A-Za-z0-9_]/.test(ch);
  }
  function hardSplitByTokens(engine, text, maxTokens) {
    const pieces = [];
    const length = text.length;
    let start = 0;
    while (start < length) {
      let low = start + 1;
      let high = length;
      let best = start + 1;
      while (low <= high) {
        const middle = Math.floor((low + high) / 2);
        if (fitsSourceLimit(engine, text.slice(start, middle), maxTokens)) {
          best = middle;
          low = middle + 1;
        } else {
          high = middle - 1;
        }
      }
      if (best < length && isAsciiWordChar(text[best - 1]) && isAsciiWordChar(text[best])) {
        let back = best;
        while (back > start && isAsciiWordChar(text[back - 1])) back -= 1;
        if (back > start) best = back;
      }
      pieces.push(text.slice(start, best));
      start = best;
    }
    return pieces;
  }
  function splitLongText(engine, text, maxTokens = MAX_SOURCE_TOKENS) {
    if (!text || fitsSourceLimit(engine, text, maxTokens)) return [text];
    const pieces = [];
    const sentences = text.match(PRIMARY_BREAK_RE) || [];
    for (const sentence of sentences) {
      if (!sentence) continue;
      if (fitsSourceLimit(engine, sentence, maxTokens)) {
        pieces.push(sentence);
        continue;
      }
      const clauses = sentence.match(SECONDARY_BREAK_RE) || [];
      for (const clause of clauses) {
        if (!clause) continue;
        if (fitsSourceLimit(engine, clause, maxTokens)) pieces.push(clause);
        else pieces.push(...hardSplitByTokens(engine, clause, maxTokens));
      }
    }
    if (!pieces.length) pieces.push(...hardSplitByTokens(engine, text, maxTokens));
    const chunks = [];
    let current = "";
    for (const piece of pieces) {
      const candidate = current + piece;
      if (current && !fitsSourceLimit(engine, candidate, maxTokens)) {
        chunks.push(current);
        current = piece;
      } else {
        current = candidate;
      }
    }
    if (current) chunks.push(current);
    return chunks.length ? chunks : [text];
  }
  async function translateChunk(engine, text) {
    const output = await engine(normalizeForModel(text), {
      max_new_tokens: 512,
    });
    const item = Array.isArray(output) ? output[0] : output;
    return item && item.translation_text ? item.translation_text : "";
  }
  async function translateText(engine, text) {
    const chunks = splitLongText(engine, text);
    if (chunks.length <= 1) return translateChunk(engine, text);
    log(`长文本拆分为 ${chunks.length} 段翻译（${text.length} 字符）`);
    const parts = [];
    for (const chunk of chunks) {
      const translated = await translateChunk(engine, chunk);
      if (translated && translated.trim()) parts.push(translated.trim());
    }
    return parts.join(" ").trim();
  }
  async function translateLines(lines) {
    let engine = null;
    const getEngine = async () => {
      if (!engine) engine = await initTranslator();
      return engine;
    };
    const restored = new Array(lines.length);
    const unique = [];
    const seen = new Set();
    const direct = new Map();
    const mappingByLine = [];
    let phraseCount = 0;
    for (let i = 0; i < lines.length; i++) {
      const exact = lookupPhrase(lines[i]);
      if (exact !== undefined) {
        restored[i] = exact;
        mappingByLine.push(null);
        phraseCount += 1;
        continue;
      }
      const protectedLine = protect(lines[i]);
      mappingByLine.push(protectedLine.mapping);
      // Fully covered by glossary terms / literal rules: no Chinese left after protection,
      // so restoring the placeholders directly is exact and avoids a model call.
      if (!CHINESE_RE.test(protectedLine.text)) {
        if (!direct.has(protectedLine.text)) direct.set(protectedLine.text, protectedLine.text);
        continue;
      }
      if (!seen.has(protectedLine.text)) {
        seen.add(protectedLine.text);
        unique.push(protectedLine.text);
      }
    }
    if (phraseCount) log(`已匹配 ${phraseCount} 条内置短语/术语表`);
    if (direct.size) log(`已直接还原 ${direct.size} 条纯术语/字面量文本`);
    const translated = [];
    if (unique.length) {
      const activeEngine = await getEngine();
      // This ONNX Marian export mis-generates when a padded batch has mixed lengths;
      // translate one line at a time for correctness (WASM CPU is the bottleneck anyway).
      for (let index = 0; index < unique.length; index++) {
        translated.push(await translateText(activeEngine, unique[index]));
        progress(index + 1, unique.length);
      }
    }
    const map = new Map(direct);
    unique.forEach((protectedLine, index) => map.set(protectedLine, translated[index] || ""));

    // First pass: restore placeholders. If the model drops or mangles a placeholder,
    // fall back to translating the Chinese fragments around fixed English parts and
    // stitching them back together (same strategy as the desktop version).
    const fallbackPlans = new Map();
    const fallbackUnique = [];
    const fallbackSeen = new Set();
    for (let i = 0; i < lines.length; i++) {
      if (restored[i] !== undefined) continue;
      const protectedLine = protect(lines[i]).text;
      const raw = map.get(protectedLine) || "";
      const result = restore(raw, mappingByLine[i]);
      if (result.ok && result.text.trim()) {
        const text = direct.has(protectedLine)
          ? normalizeSpacing(translateCjkPunctuation(result.text))
          : result.text;
        restored[i] = applyPostEdits(lines[i], text);
        continue;
      }
      log(`占位符还原失败，改用分段翻译: ${lines[i].slice(0, 80)}`);
      const plan = [];
      for (const segment of segmentLine(lines[i])) {
        if (segment.kind === "term" || segment.kind === "fixed") {
          plan.push({ kind: "fixed", value: segment.value });
        } else if (CHINESE_RE.test(segment.value)) {
          const core = segment.value.trim();
          if (core) {
            plan.push({ kind: "translate", value: core });
            if (!fallbackSeen.has(core)) {
              fallbackSeen.add(core);
              fallbackUnique.push(core);
            }
          }
        } else {
          const fixed = translateCjkPunctuation(segment.value).trim();
          if (fixed) plan.push({ kind: "fixed", value: fixed });
        }
      }
      fallbackPlans.set(i, plan);
    }
    if (fallbackUnique.length) {
      status(`分段翻译 ${fallbackUnique.length} 条片段...`);
      const activeEngine = await getEngine();
      const fallbackMap = new Map();
      for (let index = 0; index < fallbackUnique.length; index++) {
        fallbackMap.set(fallbackUnique[index], await translateText(activeEngine, fallbackUnique[index]));
      }
      for (const [i, plan] of fallbackPlans) {
        const pieces = plan.map((item) =>
          item.kind === "translate" ? (fallbackMap.get(item.value) || item.value) : item.value
        );
        const stitched = joinFallbackPieces(pieces);
        restored[i] = applyPostEdits(lines[i], stitched || lines[i]);
      }
    }
    for (let i = 0; i < lines.length; i++) {
      if (restored[i] === undefined) restored[i] = lines[i];
    }
    return restored;
  }
  let workerRequestId = 0;
  function requestWorker(worker, message, transfer) {
    return new Promise((resolve, reject) => {
      const id = ++workerRequestId;
      const cleanup = () => {
        clearTimeout(timeout);
        worker.removeEventListener("message", onMessage);
        worker.removeEventListener("error", onError);
      };
      const onMessage = (event) => {
        const data = event.data;
        if (!data || data.id !== id) return;
        cleanup();
        if (data.type === "error") reject(new Error(data.message || "工作簿处理失败"));
        else resolve(data);
      };
      const onError = (event) => {
        cleanup();
        reject(new Error(event.message || "工作线程出错"));
      };
      const timeout = setTimeout(() => {
        cleanup();
        reject(new Error("工作簿处理超时，请拆分文件或改用桌面版"));
      }, 180000);
      worker.addEventListener("message", onMessage);
      worker.addEventListener("error", onError);
      worker.postMessage({ ...message, id }, transfer || []);
    });
  }
  async function translateWorkbook(arrayBuffer, fileName) {
    progressEl.style.width = "0%";
    status("正在后台读取工作簿...");
    const startedAt = Date.now();
    const worker = new Worker("./worker.js");
    const elapsedTimer = setInterval(() => {
      statusEl.textContent = `正在后台读取工作簿... 已用 ${Math.round((Date.now() - startedAt) / 1000)}s`;
    }, 1000);
    try {
      const loaded = await requestWorker(worker, { type: "load", buffer: arrayBuffer }, [arrayBuffer]);
      clearInterval(elapsedTimer);
      const targets = [];
      const uniqueCores = [];
      const seen = new Set();
      for (const cell of loaded.cells) {
        const cores = extractCores(cell.text);
        if (!cores.length) continue;
        targets.push({ ...cell, cores });
        for (const core of cores) {
          if (!seen.has(core)) {
            seen.add(core);
            uniqueCores.push(core);
          }
        }
      }
      if (!uniqueCores.length) status("未发现需要翻译的中文单元格");
      else status(`发现 ${targets.length} 个候选单元格，${uniqueCores.length} 条唯一文本`);
      const translated = uniqueCores.length ? await translateLines(uniqueCores) : [];
      const map = new Map(uniqueCores.map((core, index) => [core, translated[index]]));
      const updates = [];
      for (const cell of targets) {
        const translations = new Map(cell.cores.map((core) => [core, map.get(core) || core]));
        const updated = rebuildCell(cell.text, translations);
        if (updated !== cell.text) {
          updates.push({ sheet: cell.sheet, row: cell.row, col: cell.col, kind: cell.kind, text: updated });
        }
      }
      status(`正在后台生成 ${fileName.replace(/\.xlsx$/i, "")}_EN.xlsx...`);
      const written = await requestWorker(worker, { type: "finish", updates });
      return written.buffer;
    } finally {
      clearInterval(elapsedTimer);
      worker.terminate();
    }
  }
  function downloadWorkbook(buffer, fileName) {
    const base = fileName.replace(/\.xlsx$/i, "");
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `${base}_EN.xlsx`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    status(`完成：已生成 ${link.download}`);
  }
  let busy = false;
  async function handleFiles(files) {
    if (busy) { status("正在处理文件，请稍候..."); return; }
    const xlsx = [...files].filter((file) => /\.xlsx$/i.test(file.name));
    if (!xlsx.length) { status("请选择 .xlsx 文件"); return; }
    busy = true;
    initBtn.disabled = true;
    try {
      for (const file of xlsx) {
        status(`处理文件: ${file.name}`);
        const buffer = await translateWorkbook(await file.arrayBuffer(), file.name);
        downloadWorkbook(buffer, file.name);
      }
    } catch (error) {
      log(`错误: ${error && error.stack ? error.stack : error}`);
      status(`处理失败: ${error && error.message ? error.message : error}`);
    } finally {
      busy = false;
      initBtn.disabled = false;
    }
  }

  const drop = $("drop");
  const fileInput = $("file");
  drop.addEventListener("dragover", (event) => { event.preventDefault(); drop.classList.add("hover"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("hover"));
  drop.addEventListener("drop", (event) => {
    event.preventDefault();
    drop.classList.remove("hover");
    if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length) {
      handleFiles(event.dataTransfer.files);
    }
  });
  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files.length) handleFiles(fileInput.files);
    fileInput.value = "";
  });
  initBtn.addEventListener("click", async () => {
    initBtn.disabled = true;
    try {
      await loadUserGlossary();
      await initTranslator();
      status("模型已就绪，可以拖入 xlsx 文件");
    } catch (error) {
      log(`初始化失败: ${error && error.stack ? error.stack : error}`);
      status(`初始化失败: ${error && error.message ? error.message : error}`);
    } finally {
      initBtn.disabled = false;
    }
  });
  initBtn.disabled = false;
  loadUserGlossary().catch(() => {});
})();
