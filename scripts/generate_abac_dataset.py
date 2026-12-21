import json
import random
import hashlib
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

SEED = 42
random.seed(SEED)

def generate_dataset(num_samples=1200):
    users = [
        {"id": 1, "username": "gustavo_chef", "role": "Chef", "dept": "Kitchen"},
        {"id": 2, "username": "mike_employee", "role": "Employee", "dept": "Service"},
        {"id": 3, "username": "saul_employee", "role": "Employee", "dept": "Legal_Ops"},
        {"id": 4, "username": "howard_customer", "role": "Customer", "dept": "External"},
        {"id": 5, "username": "john_customer", "role": "Customer", "dept": "External"},
        {"id": 6, "username": "alice_customer", "role": "Customer", "dept": "External"},
    ]

    menu_item_ids = list(range(1, 15))
    order_ids = list(range(101, 300))

    records = []

    # 1. Legitimate Traffic (Allow)
    for _ in range(num_samples // 2):
        u = random.choice(users)
        case_type = random.choice(["view_menu", "create_order", "view_own_order", "update_own_profile", "chef_manage_menu"])

        if case_type == "view_menu":
            rec = {
                "subject": {"id": u["id"], "role": u["role"], "dept": u["dept"], "is_auth": True},
                "resource": {"type": "menu_item", "id": random.choice(menu_item_ids), "owner_id": 1, "status": "active"},
                "action": "read",
                "context": {"time": "business_hours", "network": random.choice(["internal_subnet", "external_internet"]), "workflow_step": "browse"},
                "ground_truth": "ALLOW",
                "violation": "NONE"
            }
        elif case_type == "create_order":
            rec = {
                "subject": {"id": u["id"], "role": u["role"], "dept": u["dept"], "is_auth": True},
                "resource": {"type": "order", "id": random.choice(order_ids), "owner_id": u["id"], "status": "Pending"},
                "action": "create",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "place_order"},
                "ground_truth": "ALLOW",
                "violation": "NONE"
            }
        elif case_type == "view_own_order":
            target_order = random.choice(order_ids)
            rec = {
                "subject": {"id": u["id"], "role": u["role"], "dept": u["dept"], "is_auth": True},
                "resource": {"type": "order", "id": target_order, "owner_id": u["id"], "status": random.choice(["Pending", "Preparing", "Delivered"])},
                "action": "read",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "track_order"},
                "ground_truth": "ALLOW",
                "violation": "NONE"
            }
        elif case_type == "update_own_profile":
            rec = {
                "subject": {"id": u["id"], "role": u["role"], "dept": u["dept"], "is_auth": True},
                "resource": {"type": "profile", "id": u["id"], "owner_id": u["id"], "status": "active"},
                "action": "update",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "profile_management"},
                "ground_truth": "ALLOW",
                "violation": "NONE"
            }
        else: # chef_manage_menu
            chef_u = users[0] # Chef
            rec = {
                "subject": {"id": chef_u["id"], "role": "Chef", "dept": "Kitchen", "is_auth": True},
                "resource": {"type": "menu_item", "id": random.choice(menu_item_ids), "owner_id": 1, "status": "active"},
                "action": random.choice(["update", "delete"]),
                "context": {"time": "business_hours", "network": "internal_subnet", "workflow_step": "menu_curation"},
                "ground_truth": "ALLOW",
                "violation": "NONE"
            }
        records.append(rec)

    # 2. Attack / Crime Script Abuse Cases (Deny)
    for _ in range(num_samples // 2):
        u = random.choice([u for u in users if u["role"] == "Customer"])
        attack_type = random.choice([
            "BOLA_ORDER_INSPECTION",
            "BFLA_MENU_DELETION",
            "IDOR_PROFILE_HIJACK",
            "PRIVILEGE_ESCALATION",
            "DARK_ENDPOINT_DELIVERY_LEAK",
            "AFTER_HOURS_MANIPULATION"
        ])

        if attack_type == "BOLA_ORDER_INSPECTION":
            # Customer inspecting another customer's order
            victim = random.choice([v for v in users if v["id"] != u["id"]])
            rec = {
                "subject": {"id": u["id"], "role": "Customer", "dept": "External", "is_auth": True},
                "resource": {"type": "order", "id": random.choice(order_ids), "owner_id": victim["id"], "status": "Delivered"},
                "action": "read",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "track_order"},
                "ground_truth": "DENY",
                "violation": "BOLA_IDOR"
            }
        elif attack_type == "BFLA_MENU_DELETION":
            # Customer calling DELETE /menu/{id} (Level 1 vuln)
            rec = {
                "subject": {"id": u["id"], "role": "Customer", "dept": "External", "is_auth": True},
                "resource": {"type": "menu_item", "id": random.choice(menu_item_ids), "owner_id": 1, "status": "active"},
                "action": "delete",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "menu_curation"},
                "ground_truth": "DENY",
                "violation": "BFLA_ROLE_BYPASS"
            }
        elif attack_type == "IDOR_PROFILE_HIJACK":
            # Customer altering another user's profile (Level 2 vuln)
            victim = random.choice([v for v in users if v["id"] != u["id"]])
            rec = {
                "subject": {"id": u["id"], "role": "Customer", "dept": "External", "is_auth": True},
                "resource": {"type": "profile", "id": victim["id"], "owner_id": victim["id"], "status": "active"},
                "action": "update",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "profile_management"},
                "ground_truth": "DENY",
                "violation": "BOLA_IDOR"
            }
        elif attack_type == "PRIVILEGE_ESCALATION":
            # Customer changing role to Employee/Chef (Level 3 vuln)
            rec = {
                "subject": {"id": u["id"], "role": "Customer", "dept": "External", "is_auth": True},
                "resource": {"type": "user_role", "id": u["id"], "owner_id": u["id"], "status": "active"},
                "action": "escalate",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "admin_role_change"},
                "ground_truth": "DENY",
                "violation": "UNAUTHORIZED_PRIVILEGE_ESCALATION"
            }
        elif attack_type == "DARK_ENDPOINT_DELIVERY_LEAK":
            # Unauthenticated external requester querying /delivery/orders
            rec = {
                "subject": {"id": None, "role": "Anonymous", "dept": "Unknown", "is_auth": False},
                "resource": {"type": "delivery_batch", "id": 999, "owner_id": None, "status": "Active"},
                "action": "read",
                "context": {"time": "business_hours", "network": "external_internet", "workflow_step": "direct_scrape"},
                "ground_truth": "DENY",
                "violation": "BFLA_ROLE_BYPASS"
            }
        else: # AFTER_HOURS_MANIPULATION
            rec = {
                "subject": {"id": u["id"], "role": "Customer", "dept": "External", "is_auth": True},
                "resource": {"type": "order", "id": random.choice(order_ids), "owner_id": u["id"], "status": "Pending"},
                "action": "create",
                "context": {"time": "after_hours_restricted", "network": "external_internet", "workflow_step": "place_order"},
                "ground_truth": "DENY",
                "violation": "TEMPORAL_CONTEXT_VIOLATION"
            }
        records.append(rec)

    # 3. Deduplication
    unique_records = []
    seen = set()
    for r in records:
        key = json.dumps(r, sort_keys=True)
        if key not in seen:
            seen.add(key)
            unique_records.append(r)

    # 4. Stratified Split 80/20 Train/Test (No Data Leakage)
    random.shuffle(unique_records)
    split_idx = int(len(unique_records) * 0.8)
    train_data = unique_records[:split_idx]
    test_data = unique_records[split_idx:]

    def get_stats(dataset):
        allow_c = sum(1 for d in dataset if d["ground_truth"] == "ALLOW")
        deny_c = sum(1 for d in dataset if d["ground_truth"] == "DENY")
        viol_counts = {}
        for d in dataset:
            v = d["violation"]
            viol_counts[v] = viol_counts.get(v, 0) + 1
        return {"total": len(dataset), "ALLOW": allow_c, "DENY": deny_c, "violations": viol_counts}

    train_stats = get_stats(train_data)
    test_stats = get_stats(test_data)

    train_file = DATA_DIR / "abac_requests_train.json"
    test_file = DATA_DIR / "abac_requests_test.json"

    with open(train_file, "w", encoding="utf-8") as f:
        json.dump(train_data, f, indent=2)

    with open(test_file, "w", encoding="utf-8") as f:
        json.dump(test_data, f, indent=2)

    def file_hash(p):
        h = hashlib.sha256()
        with open(p, "rb") as f:
            h.update(f.read())
        return h.hexdigest()

    manifest = {
        "dataset_name": "DVRA ABAC Benchmark Request Evaluation Suite",
        "version": "1.0.0",
        "random_seed": SEED,
        "train_set": {
            "path": "data/abac_requests_train.json",
            "samples": len(train_data),
            "sha256": file_hash(train_file),
            "distribution": train_stats
        },
        "test_set": {
            "path": "data/abac_requests_test.json",
            "samples": len(test_data),
            "sha256": file_hash(test_file),
            "distribution": test_stats
        },
        "attributes_schema": {
            "subject": ["id", "role", "dept", "is_auth"],
            "resource": ["type", "id", "owner_id", "status"],
            "action": ["read", "create", "update", "delete", "escalate"],
            "context": ["time", "network", "workflow_step"]
        }
    }

    manifest_file = DATA_DIR / "abac_dataset_manifest.json"
    with open(manifest_file, "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2)

    print(f"[+] Dataset successfully generated and partitioned!")
    print(f"    - Train samples: {len(train_data)} (ALLOW: {train_stats['ALLOW']}, DENY: {train_stats['DENY']})")
    print(f"    - Test samples: {len(test_data)} (ALLOW: {test_stats['ALLOW']}, DENY: {test_stats['DENY']})")
    print(f"    - Manifest saved to {manifest_file}")

if __name__ == "__main__":
    generate_dataset()
