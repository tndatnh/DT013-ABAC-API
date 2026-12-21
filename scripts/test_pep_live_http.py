# -*- coding: utf-8 -*-
"""
End-to-End Integration & Negative Security Tests for FastAPI PEP Middleware + ABAC PDP Engine.
Uses Starlette/FastAPI TestClient directly over the ASGI application stack (`init_app.py`),
measuring true HTTP status codes (200 OK vs 403 Forbidden), explainable JSON payloads,
and X-ABAC-Audit-ID / X-ABAC-Latency-MS response headers.
"""

import os
import sys
import json
import time
from pathlib import Path
from fastapi.testclient import TestClient

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path(__file__).resolve().parent.parent
APP_DIR = BASE_DIR / "Damn-Vulnerable-RESTaurant-API-Game" / "app"
os.chdir(str(APP_DIR))
sys.path.insert(0, str(APP_DIR))

from main import app  # FastAPI instance with ABAC PEP Middleware mounted


def run_live_asgi_integration_suite():
    client = TestClient(app)
    results = []

    def record_case(name, method, url, headers=None, data=None, json_body=None, expected_status=200):
        t0 = time.perf_counter()
        resp = client.request(method, url, headers=headers, data=data, json=json_body)
        e2e_ms = round((time.perf_counter() - t0) * 1000.0, 3)
        passed = (resp.status_code == expected_status)
        audit_hdr = resp.headers.get("X-ABAC-Audit-ID")
        body_preview = {}
        try:
            body_preview = resp.json()
        except Exception:
            body_preview = {"raw": resp.text[:120]}

        item = {
            "test_case": name,
            "http_request": f"{method} {url}",
            "expected_status": expected_status,
            "actual_status": resp.status_code,
            "passed": passed,
            "e2e_latency_ms": e2e_ms,
            "audit_id": audit_hdr or (body_preview.get("audit_id") if isinstance(body_preview, dict) else None),
            "winning_rule": body_preview.get("winning_rule") if isinstance(body_preview, dict) else "ALLOW_PASSTHROUGH",
            "reason": body_preview.get("reason") if isinstance(body_preview, dict) else "Authorized HTTP Execution"
        }
        results.append(item)
        status_str = "PASS" if passed else "FAIL"
        print(f"  [{status_str}] {name}: HTTP {resp.status_code} ({e2e_ms} ms) | Rule={item['winning_rule']}")
        return resp

    print("[*] Running End-to-End FastAPI PEP Middleware HTTP Integration Suite...")

    # 1. Public Menu Read (Anonymous Allowed)
    record_case("TC1_Public_Menu_Read_Allow", "GET", "/menu/", expected_status=200)

    # 2. Unauthenticated Protected Order Access (Rule 0 Auth Hard Barrier -> 403)
    record_case("TC2_Unauthenticated_Order_Read_Deny", "GET", "/orders/1", expected_status=403)

    # 3. Unauthenticated Dark Endpoint /delivery (Rule 0 / Rule 2 -> 403)
    record_case("TC3_Dark_Endpoint_Delivery_Deny", "GET", "/delivery", expected_status=403)

    # Authenticate real DB user johndoe (Customer, ID=5, owns order 3; Alice ID=6 owns order 1)
    tok_resp = client.post("/token", data={"username": "johndoe", "password": "password123"})
    if tok_resp.status_code == 200 and "access_token" in tok_resp.json():
        john_token = tok_resp.json()["access_token"]
        john_hdr = {"Authorization": f"Bearer {john_token}"}

        # 4. Legitimate Own Order Access (GET /orders/3 -> Allowed by PEP!)
        record_case("TC4_Customer_Own_Order_Allow", "GET", "/orders/3", headers=john_hdr, expected_status=200)

        # 5. BOLA Attack: John attempting to read Alice's Order #1 (Blocked 403 by RULE_5_BOLA_OWNERSHIP!)
        record_case("TC5_BOLA_CrossCustomer_Order_Attack_Deny", "GET", "/orders/1", headers=john_hdr, expected_status=403)

        # 6. BFLA Attack: Customer attempting DELETE /menu/1 (Blocked 403 by RULE_4_MENU_BFLA!)
        record_case("TC6_BFLA_Customer_Delete_Menu_Deny", "DELETE", "/menu/1", headers=john_hdr, expected_status=403)

        # 7. Privilege Escalation Attack: Customer calling /users/update_role (Blocked 403 by RULE_3_PRIV_ESC!)
        record_case("TC7_Privilege_Escalation_Deny", "PUT", "/users/update_role", headers=john_hdr, json_body={"username": "johndoe", "role": "Chef"}, expected_status=403)

        # 8. Contextual Temporal Attack: Customer creating order after hours (Blocked 403 by RULE_1_TEMPORAL!)
        after_hdr = {"Authorization": f"Bearer {john_token}", "X-Simulated-Time": "after_hours_restricted"}
        record_case("TC8_After_Hours_Mutation_Context_Deny", "POST", "/orders/", headers=after_hdr, json_body={"items": [1]}, expected_status=403)

    out_file = BASE_DIR / "data" / "e2e_pep_http_test_results.json"
    with open(out_file, "w", encoding="utf-8") as f:
        json.dump({
            "total_tests": len(results),
            "passed_tests": sum(1 for r in results if r["passed"]),
            "pass_rate": round(sum(1 for r in results if r["passed"]) / max(1, len(results)), 4),
            "mean_e2e_http_latency_ms": round(sum(r["e2e_latency_ms"] for r in results) / max(1, len(results)), 3),
            "cases": results
        }, f, indent=2, ensure_ascii=False)
    print(f"[+] Saved E2E HTTP PEP Integration Results -> {out_file}")


if __name__ == "__main__":
    run_live_asgi_integration_suite()
