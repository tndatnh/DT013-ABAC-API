# -*- coding: utf-8 -*-
"""
PEP (Policy Enforcement Point) Middleware for FastAPI
Intercepts requests, extracts [Subject, Resource, Action, Context],
queries ABAC PDP, and enforces decisions with explainable JSON responses.
"""

from fastapi import Request, HTTPException, status
from fastapi.responses import JSONResponse
from apis.auth.utils.abac_pdp import ABACPolicyEngine, ConflictStrategy
from apis.auth.utils.jwt_auth import SECRET_KEY, ALGORITHM
from db.session import get_db
from db.models import User, Order
from jose import jwt
import re

pdp_engine = ABACPolicyEngine(strategy=ConflictStrategy.SCP_HIERARCHICAL)

async def abac_policy_enforcement_middleware(request: Request, call_next):
    # Bypass static documentation endpoints and healthcheck
    path = request.url.path
    if path in ["/docs", "/redoc", "/openapi.json", "/healthcheck", "/", "/token"]:
        return await call_next(request)

    # 1. Subject Extraction
    auth_header = request.headers.get("Authorization")
    subject = {
        "id": None,
        "username": "anonymous",
        "role": "Anonymous",
        "dept": "External",
        "is_auth": False
    }

    if auth_header and auth_header.startswith("Bearer "):
        token = auth_header.split(" ")[1]
        try:
            payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
            username = payload.get("sub")
            if username:
                db = next(get_db())
                user = db.query(User).filter(User.username == username).first()
                if user:
                    subject = {
                        "id": user.id,
                        "username": user.username,
                        "role": user.role.value if hasattr(user.role, 'value') else str(user.role),
                        "dept": "Kitchen" if user.role == "Chef" else ("Service" if user.role == "Employee" else "External"),
                        "is_auth": True
                    }
        except Exception:
            pass  # Invalid token will remain is_auth: False

    # 2. Action Extraction
    action_map = {
        "GET": "read",
        "POST": "create",
        "PUT": "update",
        "PATCH": "update",
        "DELETE": "delete"
    }
    action = action_map.get(request.method, "read")
    if path == "/users/update_role":
        action = "escalate"

    # 3. Resource Extraction
    resource = {
        "type": "generic",
        "id": None,
        "owner_id": None,
        "status": "active"
    }

    # Order resource extraction
    order_match = re.match(r"^/orders/(\d+)$", path)
    if order_match:
        order_id = int(order_match.group(1))
        db = next(get_db())
        db_order = db.query(Order).filter(Order.id == order_id).first()
        resource = {
            "type": "order",
            "id": order_id,
            "owner_id": db_order.user_id if db_order else None,
            "status": db_order.status.value if (db_order and hasattr(db_order.status, 'value')) else "active"
        }
    elif path.startswith("/menu"):
        menu_match = re.match(r"^/menu/(\d+)$", path)
        resource = {
            "type": "menu_item",
            "id": int(menu_match.group(1)) if menu_match else None,
            "owner_id": 1,
            "status": "active"
        }
    elif path.startswith("/delivery"):
        resource = {
            "type": "delivery_batch",
            "id": 100,
            "owner_id": None,
            "status": "active"
        }
    elif path.startswith("/profile"):
        resource = {
            "type": "profile",
            "id": subject.get("id"),
            "owner_id": subject.get("id"),
            "status": "active"
        }

    # 4. Context Extraction
    client_ip = request.client.host if request.client else "127.0.0.1"
    network = "internal_subnet" if (client_ip in ["127.0.0.1", "localhost", "::1"] or client_ip.startswith("192.168.") or client_ip.startswith("10.")) else "external_internet"

    # Time simulation (can be driven by header X-Simulated-Time for testing)
    simulated_time = request.headers.get("X-Simulated-Time", "business_hours")
    context = {
        "time": simulated_time,
        "network": network,
        "client_ip": client_ip,
        "workflow_step": "api_invocation"
    }

    # 5. Query PDP
    eval_req = {
        "subject": subject,
        "resource": resource,
        "action": action,
        "context": context
    }
    decision_result = pdp_engine.evaluate(eval_req)

    # 6. Enforcement
    if decision_result["decision"] == "DENY":
        return JSONResponse(
            status_code=status.HTTP_403_FORBIDDEN,
            content={
                "error": "Forbidden",
                "detail": "ABAC Policy Enforcement: Access Denied",
                "audit_id": decision_result["audit_id"],
                "winning_rule": decision_result["winning_rule"],
                "reason": decision_result["reason"],
                "strategy": decision_result["strategy"],
                "latency_ms": decision_result["latency_ms"]
            }
        )

    # Attach ABAC audit to request state for downstream observability
    request.state.abac_audit = decision_result
    response = await call_next(request)
    response.headers["X-ABAC-Audit-ID"] = decision_result["audit_id"]
    response.headers["X-ABAC-Latency-MS"] = str(decision_result["latency_ms"])
    return response
