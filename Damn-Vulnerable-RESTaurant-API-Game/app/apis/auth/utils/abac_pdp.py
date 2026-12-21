# -*- coding: utf-8 -*-
"""
ABAC Core Engine & PDP (Policy Decision Point)
Implements NIST SP 800-162 & CP4BP Situational Crime Prevention Framework.
Features:
- Strict Attribute Extraction (Subject, Resource, Action, Context)
- Formal Conflict Resolution Strategies:
    * DENY_OVERRIDES (Fail-safe Default, Baseline ABAC)
    * ALLOW_OVERRIDES
    * FIRST_APPLICABLE
    * SCP_HIERARCHICAL (Proposed Novel Strategy: SCP Security-by-Design Tiering)
- Decision Explainability (Audit Trail, Triggered Rule ID, Timestamp)
"""

import time
import uuid
from enum import Enum
from typing import Dict, Any, List, Tuple, Optional

class Decision(str, Enum):
    ALLOW = "ALLOW"
    DENY = "DENY"
    NOT_APPLICABLE = "NOT_APPLICABLE"
    INDETERMINATE = "INDETERMINATE"

class ConflictStrategy(str, Enum):
    DENY_OVERRIDES = "DENY_OVERRIDES"
    ALLOW_OVERRIDES = "ALLOW_OVERRIDES"
    FIRST_APPLICABLE = "FIRST_APPLICABLE"
    SCP_HIERARCHICAL = "SCP_HIERARCHICAL"  # Proposed Novel Contribution

class RuleEffect(str, Enum):
    ALLOW = "ALLOW"
    DENY = "DENY"

class PolicyRule:
    def __init__(self, rule_id: str, name: str, effect: RuleEffect, description: str, scp_tier: int = 1):
        self.rule_id = rule_id
        self.name = name
        self.effect = effect
        self.description = description
        self.scp_tier = scp_tier  # 1: Target Hardening/Boundary (Highest), 2: Context/Workflow, 3: Operational

    def evaluate(self, subject: Dict[str, Any], resource: Dict[str, Any], action: str, context: Dict[str, Any]) -> Tuple[bool, str]:
        raise NotImplementedError

# --- SCP RULE IMPLEMENTATIONS ---

class Rule0_Authentication(PolicyRule):
    """SCP Target Hardening: Requires verified identity for non-public endpoints."""
    def __init__(self):
        super().__init__("RULE_0_AUTH", "Authentication Requirement", RuleEffect.DENY, "Enforces identity verification", scp_tier=1)

    def evaluate(self, s, r, a, c):
        if not s.get("is_auth"):
            if r.get("type") == "menu_item" and a == "read":
                return False, "Public menu reading permitted"
            return True, "Unauthenticated request to protected asset"
        return False, "Subject is authenticated"

class Rule1_TemporalBoundary(PolicyRule):
    """SCP Target Hardening: Restricts mutation operations outside business hours."""
    def __init__(self):
        super().__init__("RULE_1_TEMPORAL", "Temporal Boundary Restriction", RuleEffect.DENY, "Prohibits mutations after hours", scp_tier=2)

    def evaluate(self, s, r, a, c):
        if c.get("time") == "after_hours_restricted":
            if a in ["create", "update", "delete", "escalate"]:
                return True, f"Mutation action '{a}' forbidden outside business hours"
        return False, "Temporal context compliant"

class Rule2_NetworkBoundary(PolicyRule):
    """SCP Access Control: Confines batch/internal delivery operations to internal network."""
    def __init__(self):
        super().__init__("RULE_2_NETWORK", "Network Boundary Confinement", RuleEffect.DENY, "Internal delivery confined to internal subnet", scp_tier=1)

    def evaluate(self, s, r, a, c):
        if r.get("type") == "delivery_batch":
            if c.get("network") != "internal_subnet" or s.get("role") not in ["Chef", "Employee"]:
                return True, "Batch delivery requires internal subnet and authorized staff role"
        return False, "Network context compliant"

class Rule3_PrivilegeEscalationControl(PolicyRule):
    """SCP Control Tools: Precludes unauthorized role alteration."""
    def __init__(self):
        super().__init__("RULE_3_PRIV_ESC", "Privilege Escalation Control", RuleEffect.DENY, "Only Chef/Admin can modify user roles", scp_tier=1)

    def evaluate(self, s, r, a, c):
        if a == "escalate" or (r.get("type") == "user_role" and a in ["update", "create"]):
            if s.get("role") != "Chef":
                return True, "Role alteration permitted strictly for Chef/Admin"
        return False, "Action does not violate role alteration policy"

class Rule4_MenuCurationControl(PolicyRule):
    """SCP Deflect Offenders: Prevents malicious menu alteration (BFLA prevention)."""
    def __init__(self):
        super().__init__("RULE_4_MENU_BFLA", "Menu Management Function Authorization", RuleEffect.DENY, "Menu modification restricted to staff", scp_tier=2)

    def evaluate(self, s, r, a, c):
        if r.get("type") == "menu_item" and a in ["create", "update", "delete"]:
            if s.get("role") not in ["Chef", "Employee"]:
                return True, f"Role '{s.get('role')}' unauthorized to modify menu items (BFLA)"
        return False, "Menu operation permitted"

class Rule5_ObjectOwnershipVerification(PolicyRule):
    """SCP Harden Targets: Enforces subject-resource ownership match (BOLA/IDOR prevention)."""
    def __init__(self):
        super().__init__("RULE_5_BOLA_OWNERSHIP", "Object-Level Ownership Integrity", RuleEffect.DENY, "Enforces owner_id matching for private assets", scp_tier=1)

    def evaluate(self, s, r, a, c):
        if r.get("type") in ["order", "profile"]:
            role = s.get("role")
            # Legitimate staff operational override
            if role in ["Chef", "Employee"]:
                return False, "Staff operational access authorized"
            owner_id = r.get("owner_id")
            user_id = s.get("id")
            if user_id != owner_id:
                return True, f"Ownership mismatch: subject.id ({user_id}) != resource.owner_id ({owner_id})"
        return False, "Ownership verification passed or not applicable"

class Rule6_LegitimateStaffOperationalAccess(PolicyRule):
    """Operational Rule: Permits verified staff during business hours for active orders."""
    def __init__(self):
        super().__init__("RULE_6_STAFF_ALLOW", "Staff Operational Allowance", RuleEffect.ALLOW, "Allows staff operations during work shifts", scp_tier=3)

    def evaluate(self, s, r, a, c):
        if s.get("role") in ["Chef", "Employee"] and c.get("time") == "business_hours":
            return True, "Staff authorized during business hours"
        return False, "Not staff or not business hours"

class Rule7_LegitimateCustomerSelfAccess(PolicyRule):
    """Operational Rule: Permits verified customer accessing their own valid resource or public menu browsing."""
    def __init__(self):
        super().__init__("RULE_7_CUSTOMER_ALLOW", "Customer & Public Menu Allowance", RuleEffect.ALLOW, "Allows customers to manage own items and public menu reading", scp_tier=3)

    def evaluate(self, s, r, a, c):
        if r.get("type") == "menu_item" and a == "read":
            return True, "Public menu read authorized"
        if s.get("role") == "Customer" and s.get("is_auth"):
            if r.get("type") in ["order", "profile"] and s.get("id") == r.get("owner_id"):
                return True, "Customer access to personal asset authorized"
        return False, "Customer self-access conditions not fulfilled"

# --- POLICY DECISION POINT (PDP) ---

class ABACPolicyEngine:
    def __init__(self, strategy: ConflictStrategy = ConflictStrategy.SCP_HIERARCHICAL):
        self.strategy = strategy
        self.rules: List[PolicyRule] = [
            Rule0_Authentication(),
            Rule1_TemporalBoundary(),
            Rule2_NetworkBoundary(),
            Rule3_PrivilegeEscalationControl(),
            Rule4_MenuCurationControl(),
            Rule5_ObjectOwnershipVerification(),
            Rule6_LegitimateStaffOperationalAccess(),
            Rule7_LegitimateCustomerSelfAccess(),
        ]

    def evaluate(self, request: Dict[str, Any]) -> Dict[str, Any]:
        """
        Evaluates an access request according to NIST SP 800-162 and chosen conflict resolution strategy.
        Returns explainable audit trail.
        """
        t0 = time.perf_counter()
        audit_id = str(uuid.uuid4())
        
        subject = request.get("subject", {})
        resource = request.get("resource", {})
        action = request.get("action", "")
        context = request.get("context", {})

        evaluated_rules = []
        allow_rules = []
        deny_rules = []

        for rule in self.rules:
            triggered, reason = rule.evaluate(subject, resource, action, context)
            if triggered:
                rule_record = {
                    "rule_id": rule.rule_id,
                    "effect": rule.effect.value,
                    "reason": reason,
                    "tier": rule.scp_tier
                }
                evaluated_rules.append(rule_record)
                if rule.effect == RuleEffect.DENY:
                    deny_rules.append(rule_record)
                elif rule.effect == RuleEffect.ALLOW:
                    allow_rules.append(rule_record)

        # Conflict Resolution
        conflict_detected = len(allow_rules) > 0 and len(deny_rules) > 0
        final_decision = Decision.DENY
        primary_reason = "Default-Deny"
        winning_rule = "DEFAULT_DENY"

        if self.strategy == ConflictStrategy.DENY_OVERRIDES:
            if deny_rules:
                final_decision = Decision.DENY
                winning_rule = deny_rules[0]["rule_id"]
                primary_reason = deny_rules[0]["reason"]
            elif allow_rules:
                final_decision = Decision.ALLOW
                winning_rule = allow_rules[0]["rule_id"]
                primary_reason = allow_rules[0]["reason"]
            else:
                final_decision = Decision.DENY
                primary_reason = "No matching allow rule triggered (Default-Deny)"

        elif self.strategy == ConflictStrategy.ALLOW_OVERRIDES:
            if allow_rules:
                final_decision = Decision.ALLOW
                winning_rule = allow_rules[0]["rule_id"]
                primary_reason = allow_rules[0]["reason"]
            elif deny_rules:
                final_decision = Decision.DENY
                winning_rule = deny_rules[0]["rule_id"]
                primary_reason = deny_rules[0]["reason"]
            else:
                final_decision = Decision.DENY
                primary_reason = "No matching allow rule triggered (Default-Deny)"

        elif self.strategy == ConflictStrategy.FIRST_APPLICABLE:
            if evaluated_rules:
                first = evaluated_rules[0]
                final_decision = Decision.DENY if first["effect"] == "DENY" else Decision.ALLOW
                winning_rule = first["rule_id"]
                primary_reason = first["reason"]
            else:
                final_decision = Decision.DENY
                primary_reason = "No rules applicable (Default-Deny)"

        elif self.strategy == ConflictStrategy.SCP_HIERARCHICAL:
            # Proposed Novel Contribution:
            # Tier 1 (Hard Perimeter: Auth, Ownership, Privilege) strictly overrides all.
            # Tier 2 (Context: Time, Menu function) overrides Tier 3.
            # Tier 3 (Operational Allowance) only executes if no higher tier violation occurs.
            tier1_denies = [r for r in deny_rules if r["tier"] == 1]
            tier2_denies = [r for r in deny_rules if r["tier"] == 2]

            if tier1_denies:
                final_decision = Decision.DENY
                winning_rule = tier1_denies[0]["rule_id"]
                primary_reason = f"[SCP Tier 1 Hard Barrier] {tier1_denies[0]['reason']}"
            elif tier2_denies:
                final_decision = Decision.DENY
                winning_rule = tier2_denies[0]["rule_id"]
                primary_reason = f"[SCP Tier 2 Context Barrier] {tier2_denies[0]['reason']}"
            elif allow_rules:
                final_decision = Decision.ALLOW
                winning_rule = allow_rules[0]["rule_id"]
                primary_reason = f"[SCP Tier 3 Operational Allowance] {allow_rules[0]['reason']}"
            else:
                final_decision = Decision.DENY
                primary_reason = "No operational allowance rule satisfied (Default-Deny)"

        latency_ms = (time.perf_counter() - t0) * 1000.0

        return {
            "audit_id": audit_id,
            "decision": final_decision.value,
            "winning_rule": winning_rule,
            "reason": primary_reason,
            "conflict_detected": conflict_detected,
            "strategy": self.strategy.value,
            "latency_ms": round(latency_ms, 5),
            "triggered_rules_count": len(evaluated_rules)
        }
