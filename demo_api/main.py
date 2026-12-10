# -*- coding: utf-8 -*-
"""
main.py —— 用户管理服务（接口测试练手 / 作品集被测系统）
===========================================================

这是一个可以直接跑起来的最小后端服务，用来做接口测试练习：
  - 接口数量适中（7 个），覆盖增删改查 + 登录 + 健康检查
  - 数据放在内存里，重启即复位，测试环境干净可复现
  - 自带 FastAPI 交互文档：http://127.0.0.1:8000/docs

启动方式（在 demo_api 目录下）：
    python -m uvicorn main:app --reload --port 8000

或者用项目根目录的 start_api.bat 双击启动。
"""

import hashlib
import time
from typing import Optional

from fastapi import FastAPI, Query
from pydantic import BaseModel

app = FastAPI(
    title="用户管理服务",
    description="接口测试练习用的示例后端，覆盖用户增删改查与登录",
    version="1.0.0",
)

# ---------------------------------------------------------------
# 内存数据：应用重启就恢复初始状态，方便每次测试从同一起点开始
# ---------------------------------------------------------------
USERS = {
    1: {"id": 1, "username": "admin", "password": "admin123", "phone": "13800000001",
        "email": "admin@example.com", "status": "active", "created_at": "2026-01-01 09:00:00"},
    2: {"id": 2, "username": "test01", "password": "test123", "phone": "13800000002",
        "email": "test01@example.com", "status": "active", "created_at": "2026-01-02 10:00:00"},
    3: {"id": 3, "username": "test02", "password": "test123", "phone": "13800000003",
        "email": "test02@example.com", "status": "disabled", "created_at": "2026-01-03 11:00:00"},
}

_next_id = 4
TOKENS = {}


def ok(data=None, msg="success"):
    """统一的成功返回结构，和大多数国内后端约定一致。"""
    return {"code": 0, "msg": msg, "data": data}


def md5(text: str) -> str:
    return hashlib.md5(text.encode("utf-8")).hexdigest()


def public_view(user: dict) -> dict:
    """对外返回时抹掉密码字段。"""
    return {k: v for k, v in user.items() if k != "password"}


# ---------------------------------------------------------------
# 数据模型
# ---------------------------------------------------------------
class UserCreate(BaseModel):
    username: str
    password: str
    phone: Optional[str] = None
    email: Optional[str] = None


class UserUpdate(BaseModel):
    phone: Optional[str] = None
    email: Optional[str] = None
    status: Optional[str] = None


class LoginForm(BaseModel):
    username: str
    password: str


# ---------------------------------------------------------------
# 接口
# ---------------------------------------------------------------
@app.get("/api/health", summary="健康检查")
def health():
    return ok({"status": "UP", "timestamp": int(time.time())})


@app.get("/api/users", summary="分页查询用户列表")
def list_users(
    page: int = Query(1, description="页码，从 1 开始"),
    size: int = Query(10, description="每页条数"),
    keyword: Optional[str] = Query(None, description="按用户名模糊搜索"),
    status: Optional[str] = Query(None, description="按状态过滤：active / disabled"),
):
    items = list(USERS.values())

    if keyword:
        items = [u for u in items if keyword.lower() in u["username"].lower()]
    if status:
        items = [u for u in items if u["status"] == status]

    start = (page - 1) * size
    end = start + size
    page_items = [public_view(u) for u in items[start:end]]

    return ok({
        "total": len(items),
        "page": page,
        "size": size,
        "list": page_items,
    })


@app.get("/api/users/{user_id}", summary="查询用户详情")
def get_user(user_id: int):
    user = USERS.get(user_id)
    if user is None:
        return ok(None, "user not exist")
    return ok(public_view(user))


@app.post("/api/users", summary="创建用户")
def create_user(payload: UserCreate):
    global _next_id
    user = {
        "id": _next_id,
        "username": payload.username,
        "password": payload.password,
        "phone": payload.phone,
        "email": payload.email,
        "status": "active",
        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    }
    USERS[_next_id] = user
    _next_id += 1
    return ok(public_view(user), "created")


@app.put("/api/users/{user_id}", summary="更新用户信息")
def update_user(user_id: int, payload: UserUpdate):
    user = USERS.get(user_id)
    if user is None:
        return ok(None, "user not exist")

    if payload.phone is not None:
        user["phone"] = payload.phone
    if payload.email is not None:
        user["email"] = payload.email
    if payload.status is not None:
        user["status"] = payload.status
    return ok(public_view(user), "updated")


@app.delete("/api/users/{user_id}", summary="删除用户")
def delete_user(user_id: int):
    USERS.pop(user_id, None)
    return ok(None, "deleted")


@app.post("/api/auth/login", summary="登录获取 token")
def login(form: LoginForm):
    user = next((u for u in USERS.values() if u["username"] == form.username), None)
    if user is None:
        raise ValueError("user not found")

    if user["password"] != form.password:
        return {"code": 1001, "msg": "密码错误", "data": None}

    token = md5(f'{user["username"]}{time.time()}')
    TOKENS[token] = {"user_id": user["id"], "username": user["username"]}
    return ok({"token": token, "user": public_view(user)})


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8000)
