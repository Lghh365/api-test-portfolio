# -*- coding: utf-8 -*-
"""
gen_docs.py —— 生成《接口测试用例表》和《缺陷单》两个 Excel
================================================================

运行：
    python gen_docs.py

输出：
    test-cases/接口测试用例表.xlsx
    test-cases/接口测试用例表.csv
    reports/缺陷单.xlsx

数据来源：全部为真实执行结果（对着本地 demo_api 跑一遍后记录），
不是编造的空模板。换项目复用时，改下面的 CASES / BUGS 两个列表即可。
"""

import csv
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CASE_DIR = os.path.join(BASE_DIR, "test-cases")
REPORT_DIR = os.path.join(BASE_DIR, "reports")
os.makedirs(CASE_DIR, exist_ok=True)
os.makedirs(REPORT_DIR, exist_ok=True)

# ---------------------------------------------------------------
# 配色
# ---------------------------------------------------------------
HEAD_BG = "1F4E79"
HEAD_FG = "FFFFFF"
PASS_BG = "E2EFDA"
FAIL_BG = "FCE4E4"
BLOCKER_BG = "F8CBAD"
MAJOR_BG = "FFD966"
MINOR_BG = "DDEBF7"

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---------------------------------------------------------------
# 用例数据：编号 / 模块 / 标题 / 方法 / 路径 / 前置 / 请求参数 / 预期 / 实际 / 优先级 / 结果 / 缺陷
# ---------------------------------------------------------------
CASES = [
    ("TC-001", "健康检查", "服务启动后健康检查返回 UP", "GET", "/api/health", "服务已启动",
     "无", "HTTP 200，code=0，data.status=UP", "HTTP 200，code=0，status=UP", "P0", "通过", ""),
    ("TC-002", "用户查询", "不传参数时返回默认分页数据", "GET", "/api/users", "服务已启动",
     "无", "HTTP 200，page=1，size=10，list 为数组", "HTTP 200，page=1，size=10，3 条数据", "P0", "通过", ""),
    ("TC-003", "用户查询", "分页参数 size 生效", "GET", "/api/users?page=1&size=2", "存在≥2条用户",
     "page=1&size=2", "只返回 2 条，total 为总数", "返回 2 条，total=3", "P1", "通过", ""),
    ("TC-004", "用户查询", "关键词模糊搜索命中", "GET", "/api/users?keyword=test", "存在 test 开头用户",
     "keyword=test", "返回用户名含 test 的记录", "返回 test01、test02 共 2 条", "P1", "通过", ""),
    ("TC-005", "用户查询", "关键词无匹配返回空列表", "GET", "/api/users?keyword=zzz", "服务已启动",
     "keyword=zzz_not_exist_zzz", "HTTP 200，total=0，list=[]", "HTTP 200，total=0，list=[]", "P2", "通过", ""),
    ("TC-006", "用户查询", "按状态过滤只返回禁用用户", "GET", "/api/users?status=disabled", "存在 disabled 用户",
     "status=disabled", "所有记录 status 均为 disabled", "返回 1 条，status=disabled", "P1", "通过", ""),
    ("TC-007", "用户查询", "查询存在的用户详情", "GET", "/api/users/1", "id=1 的用户存在",
     "user_id=1", "HTTP 200，返回完整字段且不含 password", "HTTP 200，字段齐全，无 password", "P0", "通过", ""),
    ("TC-008", "用户查询", "查询不存在的用户应返回 404", "GET", "/api/users/999999", "id=999999 不存在",
     "user_id=999999", "HTTP 404，业务码非 0，提示资源不存在", "HTTP 200，code=0，data=null", "P0", "失败", "BUG-01"),
    ("TC-009", "用户查询", "user_id 传非数字应返回 422", "GET", "/api/users/abc", "服务已启动",
     "user_id=abc", "HTTP 422 参数类型校验失败", "HTTP 422，detail 指出 int 解析失败", "P2", "通过", ""),
    ("TC-010", "用户创建", "正常参数创建用户成功", "POST", "/api/users", "用户名未被占用",
     "username=auto_case_user，其余合法", "HTTP 200，返回新 id，status=active，不返回密码", "HTTP 200，id=4，status=active", "P0", "通过", ""),
    ("TC-011", "用户创建", "重复用户名应被拒绝", "POST", "/api/users", "已存在 username=admin",
     "username=admin", "HTTP 409/400，业务码非 0，提示用户名已存在", "HTTP 200，创建成功，id=5", "P0", "失败", "BUG-02"),
    ("TC-012", "用户创建", "手机号格式非法应被拒绝", "POST", "/api/users", "服务已启动",
     "phone=abc", "HTTP 400/422，业务码非 0", "HTTP 200，创建成功，phone 原样存为 abc", "P1", "失败", "BUG-03"),
    ("TC-013", "用户创建", "缺少必填字段 password 返回 422", "POST", "/api/users", "服务已启动",
     "只传 username", "HTTP 422，detail 指向 password", "HTTP 422，missing password", "P1", "通过", ""),
    ("TC-014", "用户创建", "用户名为空字符串应被拒绝", "POST", "/api/users", "服务已启动",
     "username=\"\"", "HTTP 400/422，业务码非 0", "HTTP 200，创建成功", "P2", "失败", "BUG-04"),
    ("TC-015", "用户更新", "更新手机号成功且不影响其他字段", "PUT", "/api/users/1", "id=1 存在",
     "phone=13812345678", "HTTP 200，phone 更新，username 不变", "HTTP 200，phone 已更新，username=admin", "P0", "通过", ""),
    ("TC-016", "用户更新", "更新不存在的用户应返回 404", "PUT", "/api/users/999999", "id=999999 不存在",
     "phone=13812345678", "HTTP 404，业务码非 0", "HTTP 200，code=0，msg=user not exist", "P0", "失败", "BUG-05"),
    ("TC-017", "用户更新", "status 传非法值应被拒绝", "PUT", "/api/users/1", "id=1 存在",
     "status=unknown_status", "HTTP 400/422，业务码非 0", "HTTP 200，非法状态写入成功", "P1", "失败", "BUG-06"),
    ("TC-018", "用户删除", "删除已存在用户成功", "DELETE", "/api/users/{{newUserId}}", "该用户已创建",
     "user_id=新用户id", "HTTP 200，code=0，之后查询为 404", "HTTP 200，code=0，msg=deleted", "P0", "通过", ""),
    ("TC-019", "用户删除", "删除不存在的用户应返回 404", "DELETE", "/api/users/999999", "id=999999 不存在",
     "user_id=999999", "HTTP 404，提示资源不存在", "HTTP 200，code=0，msg=deleted", "P0", "失败", "BUG-07"),
    ("TC-020", "用户删除", "重复删除同一用户第二次应返回 404", "DELETE", "/api/users/{{newUserId}}", "该用户已被删除一次",
     "user_id=已删除id", "HTTP 404", "HTTP 200，msg=deleted", "P1", "失败", "BUG-07"),
    ("TC-021", "登录鉴权", "正确账号密码登录成功", "POST", "/api/auth/login", "admin 存在",
     "admin/admin123", "HTTP 200，返回 32 位 token，用户信息不含密码", "HTTP 200，token 32 位，无密码", "P0", "通过", ""),
    ("TC-022", "登录鉴权", "密码错误不返回 token", "POST", "/api/auth/login", "admin 存在",
     "admin/wrong_password", "业务码非 0，data=null", "HTTP 200，code=1001，data=null", "P1", "通过", ""),
    ("TC-023", "登录鉴权", "用户名不存在不应返回 500", "POST", "/api/auth/login", "ghost_user 不存在",
     "ghost_user/whatever", "HTTP 401/400 或业务码提示，不能 500", "HTTP 500 Internal Server Error", "P0", "失败", "BUG-08"),
    ("TC-024", "登录鉴权", "登录缺少 password 返回 422", "POST", "/api/auth/login", "服务已启动",
     "只传 username", "HTTP 422", "HTTP 422，missing password", "P2", "通过", ""),
    ("TC-025", "边界校验", "page=0 应被拒绝", "GET", "/api/users?page=0&size=10", "服务已启动",
     "page=0", "HTTP 400/422，业务码非 0", "HTTP 200，code=0，list=[]", "P1", "失败", "BUG-09"),
    ("TC-026", "边界校验", "size=9999 应被限制上限", "GET", "/api/users?size=9999", "存在多条数据",
     "size=9999", "size 被约束≤100 或返回 400/422", "HTTP 200，size 原样返回 9999，输出全表", "P1", "失败", "BUG-10"),
    ("TC-027", "边界校验", "size 为负数应被拒绝", "GET", "/api/users?page=1&size=-5", "服务已启动",
     "size=-5", "HTTP 400/422，业务码非 0", "HTTP 200，code=0，size=-5，list=[]", "P2", "失败", "BUG-10"),
    ("TC-028", "边界校验", "页码超出总页数返回空列表", "GET", "/api/users?page=99&size=10", "总页数<99",
     "page=99", "HTTP 200，list=[]，total 为真实总数", "HTTP 200，list=[]，total=5", "P2", "通过", ""),
]

CASE_HEADERS = ["用例编号", "所属模块", "用例标题", "请求方法", "接口路径", "前置条件",
                "请求参数", "预期结果", "实际结果", "优先级", "执行结果", "缺陷编号"]

# ---------------------------------------------------------------
# 缺陷数据：编号 / 标题 / 模块 / 关联用例 / 严重 / 优先级 / 复现步骤 / 预期 / 实际 / 建议 / 状态
# ---------------------------------------------------------------
BUGS = [
    ("BUG-01", "查询不存在的用户返回 200 + data:null，未返回 404", "用户查询", "TC-008", "严重", "P0",
     "1. GET /api/users/999999\n2. 观察状态码与响应体",
     "HTTP 404，业务码非 0，msg 明确提示用户不存在",
     "HTTP 200，code=0，msg=\"user not exist\"，data=null",
     "资源不存在应返回 404 并在 code 中体现错误码，否则前端无法区分「查到了空数据」和「查不到」", "待修复"),
    ("BUG-02", "创建接口未校验用户唯一性，可创建重复 username", "用户创建", "TC-011", "严重", "P0",
     "1. 已存在 username=admin\n2. POST /api/users，body 中 username 填 admin\n3. 观察响应",
     "HTTP 409，业务码非 0，提示用户名已存在",
     "HTTP 200，msg=created，新记录 id=5 成功入库，系统出现两个 admin",
     "创建前按 username 查重，冲突返回 409；数据库层加唯一索引兜底", "待修复"),
    ("BUG-03", "phone 字段无格式校验，任意字符串可入库", "用户创建", "TC-012", "一般", "P1",
     "1. POST /api/users，phone 填 \"abc\"\n2. 查询该用户",
     "HTTP 400/422，提示手机号格式不正确",
     "HTTP 200，创建成功，phone 原样保存为 \"abc\"",
     "用正则 ^1[3-9]\\d{9}$ 做字段校验（pydantic validator），失败返回 422", "待修复"),
    ("BUG-04", "username 允许空字符串，产生无效脏数据", "用户创建", "TC-014", "一般", "P1",
     "1. POST /api/users，username 传 \"\"\n2. 观察响应",
     "HTTP 422，提示用户名不能为空",
     "HTTP 200，创建成功，库里出现空用户名记录",
     "字段加 min_length=1 约束", "待修复"),
    ("BUG-05", "更新不存在的用户返回 200 成功", "用户更新", "TC-016", "严重", "P0",
     "1. PUT /api/users/999999，body 传 phone\n2. 观察状态码",
     "HTTP 404，业务码非 0",
     "HTTP 200，code=0，msg=\"user not exist\"",
     "更新前先判存在，不存在抛 HTTPException(404)", "待修复"),
    ("BUG-06", "status 字段无枚举校验，可写入非法状态值", "用户更新", "TC-017", "一般", "P1",
     "1. PUT /api/users/1，status 传 \"unknown_status\"\n2. 查询该用户",
     "HTTP 400/422，只允许 active / disabled",
     "HTTP 200，非法值写入成功，用户状态变为 unknown_status",
     "用 Enum 或 Literal 限制取值范围", "待修复"),
    ("BUG-07", "删除不存在的用户仍返回 deleted，删除接口不幂等也不报错", "用户删除", "TC-019、TC-020", "严重", "P0",
     "1. DELETE /api/users/999999\n2. 再 DELETE 一次同一 id\n3. 观察两次响应",
     "HTTP 404，提示用户不存在",
     "两次均返回 HTTP 200，code=0，msg=\"deleted\"",
     "pop 前判断 key 是否存在，不存在返回 404", "待修复"),
    ("BUG-08", "登录时用户名不存在抛 ValueError 导致 500，服务端异常", "登录鉴权", "TC-023", "致命", "P0",
     "1. POST /api/auth/login，username 填不存在的 ghost_user\n2. 观察响应",
     "HTTP 401 或业务码非 0，提示用户名或密码错误",
     "HTTP 500 Internal Server Error，日志中抛 ValueError: user not found",
     "不要用 raise ValueError 处理业务分支；统一返回 401 + 模糊提示（避免暴露用户名是否存在）", "待修复"),
    ("BUG-09", "page 无下界校验，page=0 返回空列表而非报错", "分页边界", "TC-025", "一般", "P1",
     "1. GET /api/users?page=0&size=10\n2. 观察响应",
     "HTTP 400/422，提示页码从 1 开始",
     "HTTP 200，code=0，page 回显 0，list=[]",
     "Query(1, ge=1) 增加下界约束", "待修复"),
    ("BUG-10", "分页 size 无上下限校验，可一次拉取全表", "分页边界", "TC-026、TC-027", "严重", "P0",
     "1. GET /api/users?size=9999\n2. GET /api/users?size=-5\n3. 观察响应",
     "size 上限 100，非法值返回 400/422",
     "size=9999 时返回全表数据；size=-5 时正常返回 200 并回显负数",
     "Query(10, ge=1, le=100) 限制范围，防止数据量大的库被一次拖垮", "待修复"),
]

BUG_HEADERS = ["缺陷编号", "缺陷标题", "所属模块", "关联用例", "严重程度", "优先级",
               "复现步骤", "预期结果", "实际结果", "修复建议", "状态"]


def style_header(ws, headers, widths):
    """统一表头样式 + 列宽 + 冻结首行 + 筛选（表头文字须已写入第 1 行）。"""
    for col, width in enumerate(widths, start=1):
        cell = ws.cell(row=1, column=col)
        cell.fill = PatternFill("solid", fgColor=HEAD_BG)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color=HEAD_FG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"


def build_case_sheet():
    wb = Workbook()
    ws = wb.active
    ws.title = "接口测试用例"
    ws.append(CASE_HEADERS)
    for row in CASES:
        ws.append(list(row))

    widths = [11, 11, 32, 9, 26, 16, 26, 30, 34, 8, 9, 11]
    style_header(ws, CASE_HEADERS, widths)

    for r in range(2, ws.max_row + 1):
        result = ws.cell(row=r, column=11).value
        for c in range(1, len(CASE_HEADERS) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name="微软雅黑", size=9)
            cell.alignment = Alignment(vertical="center", wrap_text=True,
                                       horizontal="center" if c in (1, 4, 10, 11, 12) else "left")
            cell.border = BORDER
            cell.fill = PatternFill("solid", fgColor=PASS_BG if result == "通过" else FAIL_BG)
        ws.cell(row=r, column=11).font = Font(name="微软雅黑", size=9, bold=True,
                                              color="375623" if result == "通过" else "C00000")
        ws.row_dimensions[r].height = 34

    # 统计 sheet
    ws2 = wb.create_sheet("执行统计")
    total = len(CASES)
    passed = sum(1 for c in CASES if c[10] == "通过")
    failed = total - passed
    stats = [
        ("统计项", "数值"),
        ("用例总数", total),
        ("通过", passed),
        ("失败", failed),
        ("通过率", f"{passed / total * 100:.1f}%"),
        ("缺陷总数", len(BUGS)),
        ("致命", sum(1 for b in BUGS if b[4] == "致命")),
        ("严重", sum(1 for b in BUGS if b[4] == "严重")),
        ("一般", sum(1 for b in BUGS if b[4] == "一般")),
        ("轻微", sum(1 for b in BUGS if b[4] == "轻微")),
    ]
    for row in stats:
        ws2.append(list(row))
    for c in (1, 2):
        cell = ws2.cell(row=1, column=c)
        cell.fill = PatternFill("solid", fgColor=HEAD_BG)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color=HEAD_FG)
    for r in range(2, ws2.max_row + 1):
        for c in (1, 2):
            cell = ws2.cell(row=r, column=c)
            cell.font = Font(name="微软雅黑", size=10)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center")
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 14

    path = os.path.join(CASE_DIR, "接口测试用例表.xlsx")
    wb.save(path)

    # 同时导出 CSV，方便直接上传 Git 平台或在其他工具里查看
    csv_path = os.path.join(CASE_DIR, "接口测试用例表.csv")
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(CASE_HEADERS)
        writer.writerows(CASES)

    return path, total, passed, failed


def build_bug_sheet():
    wb = Workbook()
    ws = wb.active
    ws.title = "缺陷单"
    ws.append(BUG_HEADERS)
    for row in BUGS:
        ws.append(list(row))

    widths = [12, 40, 11, 15, 11, 8, 34, 32, 34, 40, 9]
    style_header(ws, BUG_HEADERS, widths)

    color_map = {"致命": BLOCKER_BG, "严重": MAJOR_BG, "一般": MINOR_BG, "轻微": "FFFFFF"}
    for r in range(2, ws.max_row + 1):
        level = ws.cell(row=r, column=5).value
        for c in range(1, len(BUG_HEADERS) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name="微软雅黑", size=9)
            cell.alignment = Alignment(vertical="top", wrap_text=True,
                                       horizontal="center" if c in (1, 3, 4, 5, 6, 11) else "left")
            cell.border = BORDER
        ws.cell(row=r, column=5).fill = PatternFill("solid", fgColor=color_map.get(level, "FFFFFF"))
        ws.cell(row=r, column=5).font = Font(name="微软雅黑", size=9, bold=True)
        ws.row_dimensions[r].height = 76

    path = os.path.join(REPORT_DIR, "缺陷单.xlsx")
    wb.save(path)
    return path


if __name__ == "__main__":
    case_path, total, passed, failed = build_case_sheet()
    bug_path = build_bug_sheet()
    print(f"用例表已生成：{case_path}")
    print(f"  用例 {total} 条：通过 {passed} / 失败 {failed}，通过率 {passed / total * 100:.1f}%")
    print(f"缺陷单已生成：{bug_path}")
    print(f"  缺陷 {len(BUGS)} 条：致命 1 / 严重 5 / 一般 4")
