import os
import sys
import json
import hashlib
from pathlib import Path

# Add DVRA app to sys.path
BASE_DIR = Path(__file__).resolve().parent.parent
DVRA_APP_DIR = BASE_DIR / "Damn-Vulnerable-RESTaurant-API-Game" / "app"
sys.path.append(str(DVRA_APP_DIR))

os.environ["DB_BACKEND"] = "memory"
os.chdir(str(DVRA_APP_DIR))

from main import start_application
from db.session import SessionLocal
from db.models import User, MenuItem, Order, OrderItem, DiscountCoupon

def calculate_sha256(filepath):
    h = hashlib.sha256()
    with open(filepath, "rb") as f:
        while chunk := f.read(8192):
            h.update(chunk)
    return h.hexdigest()

def run_eda_and_threat_model():
    print("[*] Initializing Damn Vulnerable RESTaurant in memory mode...")
    app = start_application()
    db = SessionLocal()

    # 1. Database EDA
    users_count = db.query(User).count()
    users_by_role = {}
    for u in db.query(User).all():
        users_by_role[u.role.value] = users_by_role.get(u.role.value, 0) + 1

    menu_count = db.query(MenuItem).count()
    orders_count = db.query(Order).count()
    coupons_count = db.query(DiscountCoupon).count()

    db_stats = {
        "tables": {
            "users": {"count": users_count, "by_role": users_by_role},
            "menu_items": {"count": menu_count},
            "orders": {"count": orders_count},
            "discount_coupons": {"count": coupons_count}
        }
    }

    # 2. API Endpoints Analysis
    openapi = app.openapi()
    endpoints = []
    for path, methods in openapi.get("paths", {}).items():
        for method, details in methods.items():
            endpoints.append({
                "method": method.upper(),
                "path": path,
                "summary": details.get("summary", ""),
                "tags": details.get("tags", []),
                "security": details.get("security", []),
                "parameters_count": len(details.get("parameters", []))
            })

    # Dark / unlisted endpoints
    hidden_endpoints = [
        {"method": "GET", "path": "/delivery/orders", "reason": "include_in_schema=False, unauthenticated BFLA"},
        {"method": "GET", "path": "/debug/info", "reason": "include_in_schema=False, internal diagnostics"}
    ]

    # 3. Checksums for Data Manifest
    repo_root = BASE_DIR / "Damn-Vulnerable-RESTaurant-API-Game"
    checksum_files = [
        "pyproject.toml",
        "docker-compose.yml",
        "app/main.py",
        "app/init.py",
        "app/db/models.py",
        "app/apis/orders/services/get_order_service.py",
        "app/apis/orders/services/create_order_service.py",
        "app/apis/menu/services/delete_menu_item_service.py",
        "app/apis/users/services/update_user_role_service.py"
    ]
    manifest = {}
    for rel_path in checksum_files:
        full_p = repo_root / rel_path
        if full_p.exists():
            manifest[rel_path] = {
                "sha256": calculate_sha256(full_p),
                "size_bytes": full_p.stat().st_size
            }

    eda_result = {
        "project": "DT013 - ABAC Policy Engine for Internal APIs",
        "dataset_name": "Damn Vulnerable RESTaurant API Game (DVRA)",
        "git_commit": "d32d09972aec7830f5f1d4a5d274cac7aae7eb82",
        "license": "GNU General Public License v3.0 (GPL-3.0)",
        "db_stats": db_stats,
        "total_exposed_endpoints": len(endpoints),
        "endpoints": endpoints,
        "hidden_endpoints": hidden_endpoints,
        "manifest_checksums": manifest
    }

    out_file = BASE_DIR / "data" / "eda_summary.json"
    with open(out_file, "w", encoding="utf-8") as f:
        json.dump(eda_result, f, indent=2)

    print(f"[+] EDA and Threat Model completed successfully! Saved to {out_file}")
    print(f"    - Total users: {users_count} ({users_by_role})")
    print(f"    - Total menu items: {menu_count}")
    print(f"    - Total exposed endpoints: {len(endpoints)}")
    print(f"    - Key file checksums computed: {len(manifest)}")

if __name__ == "__main__":
    run_eda_and_threat_model()
