#!/usr/bin/env python3
"""
AI Agency Referral Partner Program Builder
Zero-dependency Python CLI tool
Generates complete partner program docs, commission structures, onboarding workflows,
agreement templates, and tracking spreadsheets.

Usage:
    python3 ai_referral_partner_builder.py <action> [options]

Actions:
    generate     Generate a full partner program package
    template     Show a specific template
    list         List available industries, tiers, models

Standalone: $14  |  Bundle: $37  |  Agency: $97
"""

import json
import csv
import sys
import os
import textwrap
from datetime import datetime, timedelta
from io import StringIO

# ─────────────────────────────────────────────────────────
# DATA
# ─────────────────────────────────────────────────────────

INDUSTRIES = [
    "SaaS", "Agency", "Consulting", "E-Commerce", "Healthcare",
    "Real Estate", "Financial Services", "Education", "Hospitality",
    "Manufacturing", "Legal", "Nonprofit", "Technology",
    "Construction", "Professional Services"
]

SERVICE_LINES = [
    "AI Automation", "Marketing", "Sales", "Operations",
    "IT Consulting", "Strategy", "Analytics", "Content",
    "Web Development", "Data Science", "CRM Implementation",
    "Process Optimization", "Training", "Compliance", "Cybersecurity"
]

PARTNER_TIERS = {
    "affiliate": {
        "name": "Affiliate Partner",
        "commission": "20-30% one-time",
        "min_commitment": "None",
        "support": "Email support, Partner dashboard",
        "benefits": [
            "30% commission on first sale per referred client",
            "Partner referral dashboard access",
            "Monthly performance reports",
            "Co-branded marketing assets",
            "Quarterly partner newsletter"
        ],
        "requirements": [
            "Active website or social presence",
            "Audience in target industry",
            "Agree to partner code of conduct"
        ]
    },
    "silver": {
        "name": "Silver Partner",
        "commission": "25% recurring + 10% one-time bonus",
        "min_commitment": "1 referral/quarter",
        "support": "Priority email + Slack channel",
        "benefits": [
            "25% recurring commission on all referred client revenue",
            "10% one-time bonus on first deal closed",
            "Dedicated Slack channel with partner success manager",
            "Co-branded sales deck and proposal templates",
            "Quarterly business review with executive sponsor",
            "Early access to new product features",
            "Listed on partner directory (public)"
        ],
        "requirements": [
            "Minimum 1 qualified referral per quarter",
            "Complete partner onboarding training",
            "Use co-branded materials in all outreach",
            "Attend quarterly partner calls"
        ]
    },
    "gold": {
        "name": "Gold Partner",
        "commission": "30% recurring + 15% one-time bonus",
        "min_commitment": "3 referrals/quarter",
        "support": "Dedicated partner manager + Slack",
        "benefits": [
            "30% recurring commission on all referred client revenue",
            "15% one-time bonus on first deal closed",
            "Dedicated partner manager with weekly check-ins",
            "Co-branded full proposal and presentation suite",
            "Monthly executive business reviews",
            "Beta access to all new products",
            "Featured placement on partner directory",
            "Co-marketing opportunities (webinars, case studies)",
            "Invitation to annual partner summit"
        ],
        "requirements": [
            "Minimum 3 qualified referrals per quarter",
            "Complete Gold partner certification",
            "Maintain 90%+ partner satisfaction score",
            "Attend monthly partner strategy calls",
            "Provide at least 1 case study per year",
            "Participate in 1 co-marketing activity per quarter"
        ]
    },
    "platinum": {
        "name": "Platinum Partner",
        "commission": "35% recurring + 20% one-time bonus",
        "min_commitment": "5 referrals/quarter",
        "support": "Executive sponsor + dedicated team",
        "benefits": [
            "35% recurring commission on all referred client revenue",
            "20% one-time bonus on first deal closed",
            "Executive sponsor assigned to your partnership",
            "Dedicated partner success team",
            "Weekly strategic planning calls",
            "Co-branded everything: proposals, decks, case studies, videos",
            "Top placement on partner directory with logo + bio",
            "Quarterly joint marketing campaigns",
            "Co-developed IP and thought leadership",
            "Invitation to partner advisory board",
            "Annual partner summit (all expenses paid)",
            "White-label licensing options available"
        ],
        "requirements": [
            "Minimum 5 qualified referrals per quarter",
            "Complete Platinum partner certification",
            "Maintain 95%+ partner satisfaction score",
            "Attend weekly partner strategy calls",
            "Provide minimum 2 case studies per year",
            "Participate in 1+ co-marketing activity per quarter",
            "Designate a certified partner liaison",
            "Pass annual partner compliance review"
        ]
    }
}

COMMISSION_MODELS = {
    "one_time": {
        "name": "One-Time Commission",
        "description": "Flat fee or percentage paid once per new client acquired",
        "best_for": "Affiliate partners, agencies with short client relationships",
        "example": "30% of first invoice (up to $5,000 max)"
    },
    "recurring": {
        "name": "Recurring Commission",
        "description": "Percentage of ongoing client revenue for the life of the relationship",
        "best_for": "Long-term retainer clients, subscription products",
        "example": "25% of monthly retainer value for first 12 months"
    },
    "hybrid": {
        "name": "Hybrid (Bonus + Recurring)",
        "description": "One-time bonus on close + reduced recurring commission",
        "best_for": "Gold/Platinum partners, high-value referrals",
        "example": "15% one-time bonus + 20% recurring for 12 months"
    },
    "fee_per_referral": {
        "name": "Flat Fee Per Qualified Lead",
        "description": "Fixed payment for each qualified lead, regardless of close",
        "best_for": "Volume-based partner programs, lead generation partners",
        "example": "$500 per qualified meeting set, $2,000 per closed deal"
    },
    "revenue_share": {
        "name": "Revenue Share",
        "description": "Percentage of total project revenue billed to referred client",
        "best_for": "Implementation partners, white-label arrangements",
        "example": "20% of total project value, paid on milestone schedule"
    }
}

PARTNER_AGREEMENT_SECTIONS = [
    "PARTIES AND EFFECTIVE DATE",
    "DEFINITIONS (Partner, Referral, Qualified Lead, Closed Deal, Commission)",
    "PARTNER OBLIGATIONS",
    "REFERRAL PROCESS AND QUALIFICATION CRITERIA",
    "COMMISSION STRUCTURE AND PAYMENT TERMS",
    "CO-BRANDING AND MARKETING GUIDELINES",
    "CONFIDENTIALITY AND NON-DISCLOSURE",
    "INTELLECTUAL PROPERTY",
    "TERM AND TERMINATION",
    "INDEMNIFICATION",
    "LIMITATION OF LIABILITY",
    "GOVERNING LAW AND DISPUTE RESOLUTION",
    "SIGNATURES"
]

ONBOARDING_STEPS = [
    ("Welcome & Agreement", "Send welcome package, sign partner agreement, set up partner portal access"),
    ("Brand & Compliance", "Collect logo, brand guidelines, compliance documents. Approve co-branded materials"),
    ("Training & Certification", "Complete product training, sales methodology training, certification quiz"),
    ("Tools & Access", "Set up CRM pipeline tracking, partner dashboard, Slack channel, email signatures"),
    ("Co-Marketing Setup", "Create co-branded one-pager, case study template, landing page, social assets"),
    ("First Campaign", "Launch initial co-marketing campaign with tracking, A/B test messaging"),
    ("Review & Optimize", "30-day partner review, optimize referral process, set Q2 goals")
]

# ─────────────────────────────────────────────────────────
# GENERATORS
# ─────────────────────────────────────────────────────────

def generate_header():
    return """╔══════════════════════════════════════════════════════════════╗
║   AI AGENCY REFERRAL PARTNER PROGRAM BUILDER              ║
║   Zero-Dependency Python CLI Tool                         ║
║   Standalone $14  |  Bundle $37  |  Agency $97            ║
╚══════════════════════════════════════════════════════════════╝
"""


def generate_partner_program_doc(industry, service, tier, model):
    """Generate a complete partner program document."""
    t = PARTNER_TIERS[tier]
    m = COMMISSION_MODELS[model]
    now = datetime.now()
    docs = []

    # Program Overview
    docs.append(f"""# {industry} {service} — Partner Program Overview
## {t['name']} Tier — {m['name']}

**Generated:** {now.strftime('%B %d, %Y')}
**Version:** 1.0
**Target Industry:** {industry}
**Service Line:** {service}
**Partner Tier:** {tier.title()}
**Commission Model:** {model.replace('_',' ').title()}

---

## Program Summary

The **{t['name']}** program is designed for partners in the {industry} space who
refer clients for {service} services. Partners earn {m['description'].lower()}
for every qualified referral that becomes a client.

### Key Terms
- **Commission:** {t['commission']}
- **Minimum Commitment:** {t['min_commitment']}
- **Support Level:** {t['support']}
- **Model:** {m['name']}
- **Best For:** {m['best_for']}
- **Example:** {m['example']}

### Partner Benefits
""")

    for b in t['benefits']:
        docs.append(f"- {b}")

    docs.append(f"""
### Partner Requirements
""")

    for r in t['requirements']:
        docs.append(f"- {r}")

    # Commission Structure
    docs.append(f"""
---

## Commission Structure ({m['name']})

**Model:** {m['name']}
**Description:** {m['description']}
**Best For:** {m['best_for']}
**Example Scenario:** {m['example']}

### Payment Schedule
| Milestone | Payment | Timing |
|-----------|---------|--------|
| Qualified Lead Submitted | $0 | N/A — free to submit |
| Discovery Meeting Completed | N/A | Qualifying step |
| Proposal Sent | N/A | Tracking step |
| Deal Closed (Signed) | Commission triggered | Within 15 days of signature |
| First Payment Received | Commission paid | Net-30 from payment receipt |
| Ongoing Referrals | Per agreement terms | Net-30 monthly |

### Commission Calculation Example
- **Scenario:** Partner refers a {industry} client for a ${'8,000'} {service} engagement
- **Commission Rate:** {t['commission']}
- **Estimated Payout:** ${'2,000'}–${'2,800'} (depending on exact terms)
- **Payment Timeline:** Within 45 days of first client payment

---

## Partner Program Roadmap

### Phase 1: Launch (Month 1)
- [ ] Partner agreement signed
- [ ] Partner portal access granted
- [ ] Onboarding training completed
- [ ] Co-branded materials created
- [ ] First campaign launched

### Phase 2: Growth (Months 2–3)
- [ ] 3+ qualified referrals submitted
- [ ] First deal closed
- [ ] First commission paid
- [ ] Partner performance review completed

### Phase 3: Scale (Months 4–6)
- [ ] Consistent referral pipeline established
- [ ] Co-marketing activities producing results
- [ ] Partner satisfaction score > 90%
- [ ] Consider tier upgrade eligibility

### Phase 4: Optimize (Months 7–12)
- [ ] Annual partner business review completed
- [ ] Tier advancement or renewal decision
- [ ] Case study published
- [ ] Partner advisory board participation

---

## Referral Tracking Template

| Referral ID | Company | Contact | Industry | Deal Value | Stage | Status | Commission Est. | Notes |
|-------------|---------|---------|----------|------------|-------|--------|-----------------|-------|
| REF-001 | | | {industry} | | Lead | New | | |
| REF-002 | | | {industry} | | Lead | New | | |
| REF-003 | | | {industry} | | Lead | New | | |

---

## Partner Agreement Summary

This partnership is governed by a standard Partner Agreement covering:
""")

    for s in PARTNER_AGREEMENT_SECTIONS:
        docs.append(f"- {s}")

    docs.append(f"""

---

## Contact & Support

**Partner Manager:** [Assign Partner Manager Name]
**Email:** partners@[yourcompany].com
**Slack:** #[partner-program]
**Portal:** partners.[yourcompany].com
**Phone:** [Partner Support Line]

---

*This document is a template generated by the AI Agency Referral Partner Program Builder.
Customize all brackets, values, and terms to match your specific business model and legal requirements.
Standalone $14 | Bundle $37 | Agency $97*
""")

    return '\n'.join(docs)


def generate_partner_agreement(industry, service, tier, model):
    """Generate a partner agreement template."""
    t = PARTNER_TIERS[tier]
    m = COMMISSION_MODELS[model]
    now = datetime.now()

    return f"""# PARTNER AGREEMENT TEMPLATE
## {t['name']} — {industry} {service}

**Effective Date:** ____________________
**Partner Name:** ____________________
**Company:** ____________________
**Address:** ____________________
**Email:** ____________________
**Phone:** ____________________

---

### 1. PARTIES AND EFFECTIVE DATE

This Partner Agreement ("Agreement") is entered into between:
- **[Your Company Name]** ("Company"), a [State] [Entity Type], and
- **[Partner Company Name]** ("Partner"), a [State] [Entity Type].

The effective date of this Agreement is the date of the last signature below.

### 2. DEFINITIONS

- **"Partner"** means the entity that refers prospective clients to Company.
- **"Referral"** means a prospective client introduced to Company by Partner.
- **"Qualified Lead"** means a Referral that: (a) operates in the {industry} industry, (b) has a genuine need for {service} services, (c) has budget authority or access, and (d) agrees to a discovery meeting.
- **"Closed Deal"** means a Qualified Lead that signs a binding service agreement with Company.
- **"Commission"** means the compensation paid to Partner per {m['name']} terms.

### 3. PARTNER OBLIGATIONS

Partner agrees to:
- Make referrals in good faith based on genuine client need
- Accurately represent Company's services and capabilities
- Not make false or misleading claims about Company's offerings
- Comply with all applicable laws and regulations
- Maintain confidentiality of Company's proprietary information
- Use Company-approved marketing materials when representing the partnership

### 4. REFERRAL PROCESS

Partner shall submit referrals via the Partner Portal at partners.[company].com.
Each referral must include: company name, primary contact, phone, email, industry,
and description of the service need.

Company will:
- Acknowledge receipt within 2 business days
- Qualify the lead within 5 business days
- Provide status updates at least every 14 days
- Notify Partner within 3 business days of a Closed Deal

### 5. COMMISSION STRUCTURE

**Tier:** {t['name']}
**Model:** {m['name']}
**Rate:** {t['commission']}

**Payment Terms:**
- Commissions are calculated on actual revenue received from the referred client
- Commissions are paid within 30 days of Company receiving payment from the client
- Commissions are calculated on the first [12] months of recurring revenue (for recurring model)
- No commission is earned on referrals that were existing Company clients (identified in CRM)

### 6. CO-BRANDING AND MARKETING

Partner may use Company's name and logo in marketing materials, subject to:
- Prior approval of all materials by Company
- Compliance with Company's brand guidelines
- Inclusion of the approved co-branding disclaimer
- Removal of materials within 30 days of termination

### 7. CONFIDENTIALITY

Both parties agree to hold all confidential information in strict confidence.
Confidential information includes: commission structures, client lists, pricing,
proprietary methodologies, and business strategies.

### 8. TERM AND TERMINATION

**Initial Term:** 12 months from the Effective Date
**Renewal:** Automatic for successive 12-month terms unless either party provides
60 days written notice of non-renewal.

**Termination for Cause:** Either party may terminate immediately upon:
- Material breach not cured within 30 days of written notice
- Insolvency or bankruptcy of either party
- Violation of applicable laws or regulations

### 9. SIGNATURES

**COMPANY:**                              **PARTNER:**

Signature: ____________________          Signature: ____________________

Name: ____________________               Name: ____________________

Title: ____________________              Title: ____________________

Date: ____________________               Date: ____________________

---

*This is a template only. Consult with legal counsel before using.
Generated by AI Agency Referral Partner Program Builder — {now.strftime('%B %d, %Y')}*
"""


def generate_partner_onboarding_workflow(industry, service, tier):
    """Generate onboarding workflow."""
    t = PARTNER_TIERS[tier]
    lines = [
        f"# Partner Onboarding Workflow",
        f"## {t['name']} — {industry} {service}",
        f"",
        f"**Total Duration:** 30 days to full activation",
        f"**Owner:** Partner Success Manager",
        f"",
        f"---",
        f"",
        f"## Onboarding Checklist",
        f"",
    ]
    for i, (step, desc) in enumerate(ONBOARDING_STEPS, 1):
        lines.append(f"### Week {i}: {step}")
        lines.append(f"{desc}")
        lines.append(f"")
        if i <= 3:
            lines.append(f"**Estimated Time:** 2-3 hours")
        else:
            lines.append(f"**Estimated Time:** 1-2 hours")
        lines.append(f"**Status:** [ ] Not Started  |  [ ] In Progress  |  [✓] Complete")
        lines.append(f"**Notes:** _______________________________________________")
        lines.append(f"")

    lines.append(f"""
## Automated Email Sequence

### Day 1 — Welcome to the Partner Program
**Subject:** Welcome to the {t['name']} Program! 🎉

Hi [Partner Name],

Welcome to [Company]'s partner program! We're excited to have you
as a {t['name']} partner. Your partnership package includes:

- Partner portal access: partners.[company].com
- Your dedicated partner manager: [Name], [email]
- Partner Slack channel: #[partner-program]
- Co-branded materials: [link to asset library]

**Next Steps (this week):**
1. Complete the partner agreement (attached)
2. Schedule your 30-min onboarding call
3. Explore the partner portal and set up your profile

Let's build something great together.

Best,
[Partner Manager]

### Day 3 — Training & Resources
**Subject:** Your {t['name']} toolkit is ready 🛠️

[Steps to complete training modules, access sales materials, etc.]

### Day 7 — First Campaign Check-in
**Subject:** Let's launch your first campaign 🚀

[Campaign launch guidance, target prospects, tracking setup]

### Day 14 — Mid-Onboarding Review
**Subject:** How's your first 2 weeks going?

[Progress review, blocker identification, support]

### Day 30 — Activation Complete
**Subject:** You're officially activated! 🎉

[Congratulations, next steps, Q2/Q3 planning]

---

*Generated by AI Agency Referral Partner Program Builder — {datetime.now().strftime('%B %d, %Y')}*
""")

    return '\n'.join(lines)


def generate_tracking_template(industry, tier):
    """Generate CSV-ready tracking template."""
    t = PARTNER_TIERS[tier]
    now = datetime.now()
    output = StringIO()
    writer = csv.writer(output)
    writer.writerow([
        "Referral ID", "Partner Name", "Date", "Company Name",
        "Contact Name", "Contact Email", "Contact Phone",
        "Industry", "Service Needed", "Estimated Value",
        "Stage", "Status", "Commission Model", "Est. Commission",
        "Notes"
    ])
    for i in range(1, 6):
        writer.writerow([
            f"REF-{now.strftime('%Y%m')}-{i:04d}",
            "[Partner Name]",
            now.strftime('%Y-%m-%d'),
            f"[Company {i}]",
            "[Contact Name]",
            "[email@company.com]",
            "[Phone]",
            industry,
            "[Service]",
            "[$0]",
            "Lead", "New",
            tier.title(),
            "[$0]",
            ""
        ])
    return output.getvalue()


def generate_co_marketing_calendar(industry, service, tier):
    """Generate a quarterly co-marketing calendar."""
    t = PARTNER_TIERS[tier]
    months = [
        ("Month 1", "Launch", [
            "Co-branded announcement post (LinkedIn + Twitter)",
            "Partner spotlight blog post",
            "Joint email to both audiences",
            "Social media cross-promotion"
        ]),
        ("Month 2", "Education", [
            "Co-hosted webinar: 'AI Automations for {industry}'",
            "Partner case study: 'How [Partner] uses [Company]'",
            "Downloadable guide: '{industry} {service} Playbook'",
            "LinkedIn Live session"
        ]),
        ("Month 3", "Demand Gen", [
            "Joint outbound campaign (50 target accounts)",
            "Co-branded industry report or whitepaper",
            "Referral contest with prizes",
            "Quarterly performance review"
        ])
    ]

    lines = [
        f"# Co-Marketing Calendar",
        f"## {t['name']} — {industry} {service}",
        f"",
        f"---",
        f"",
    ]
    for month_name, theme, activities in months:
        lines.append(f"## {month_name}: {theme}")
        lines.append(f"")
        for a in activities:
            lines.append(f"- [ ] {a.format(industry=industry, service=service)}")
        lines.append(f"")

    lines.append(f"""
## Budget Allocation (Suggested)
| Channel | Budget | % of Total |
|---------|--------|------------|
| Co-branded Content | $500 | 25% |
| Webinars | $1,000 | 50% |
| Social Ads | $300 | 15% |
| Events | $200 | 10% |
| **Total** | **$2,000** | **100%** |

## Success Metrics
- **Reach:** Combined audience impressions
- **Engagement:** Clicks, shares, comments, webinar attendance
- **Pipeline:** Qualified leads generated from campaigns
- **Revenue:** Closed deals attributed to co-marketing
- **Partner Satisfaction:** NPS score from partner survey

---

*Generated by AI Agency Referral Partner Program Builder — {datetime.now().strftime('%B %d, %Y')}*
""")

    return '\n'.join(lines)


def generate_report(industry, service, tier, model):
    """Generate a complete consultation report."""
    now = datetime.now()
    t = PARTNER_TIERS[tier]
    m = COMMISSION_MODELS[model]

    # Projected revenue calculation
    avg_deal = 8000 if industry != "SaaS" else 500
    avg_deal_str = f"${avg_deal:,}"
    commission_rate = 0.25
    if tier == "gold":
        commission_rate = 0.30
    elif tier == "platinum":
        commission_rate = 0.35
    elif tier == "affiliate":
        commission_rate = 0.25

    per_deal = int(avg_deal * commission_rate)
    annual_deals = 24 if tier == "platinum" else (12 if tier == "gold" else (6 if tier == "silver" else 4))
    annual_revenue = per_deal * annual_deals
    annual_revenue_str = f"${annual_revenue:,}"
    per_deal_str = f"${per_deal:,}"

    return f"""# Partner Program Revenue Projection Report
## {industry} {service} — {t['name']} Tier

**Generated:** {now.strftime('%B %d, %Y')}
**Client:** [Agency Name]
**Industry Focus:** {industry}
**Service Line:** {service}
**Partner Tier:** {tier.title()}
**Commission Model:** {model.replace('_',' ').title()}

---

## Executive Summary

This report outlines the projected revenue opportunity for a {t['name']} partner
program targeting the {industry} sector with {service} services. Using the
{m['name']} commission model, the program is designed to generate predictable,
scalable partner-sourced revenue.

### Key Projections
| Metric | Value |
|--------|-------|
| Average Deal Size | {avg_deal_str} |
| Commission Per Deal | {per_deal_str} |
| Estimated Annual Deals | {annual_deals} |
| **Annual Partner Revenue** | **{annual_revenue_str}** |
| Commission Model | {m['name']} |
| Estimated Partner ROI | {annual_revenue_str} in Year 1 |

### Revenue Breakdown
- **Direct Referral Revenue:** {annual_revenue_str} (from {annual_deals} closed deals)
- **Upsell/Cross-sell Potential:** +30-50% of base revenue
- **Renewal Revenue:** 80-90% retention rate expected
- **Total Year-1 Pipeline:** {annual_revenue_str}–${annual_revenue + int(annual_revenue * 0.5):,}

### Recommended Next Steps
1. [ ] Designate partner program manager
2. [ ] Finalize partner agreement template
3. [ ] Set up partner portal (tools, tracking, resources)
4. [ ] Recruit 3-5 pilot partners in {industry}
5. [ ] Launch initial co-marketing campaign
6. [ ] 90-day review and optimize

---

## Partner Tier Comparison

| Feature | Affiliate | Silver | Gold | Platinum |
|---------|-----------|--------|------|----------|
| Commission | 20-30% one-time | 25% recurring + 10% bonus | 30% recurring + 15% bonus | 35% recurring + 20% bonus |
| Est. Per Deal | ${int(avg_deal*0.25):,} | {per_deal_str} | ${int(avg_deal*0.30):,} | ${int(avg_deal*0.35):,} |
| Annual Target | 4 deals | 6 deals | 12 deals | 24 deals |
| Est. Annual | ${int(avg_deal*0.25*4):,} | ${per_deal*6:,} | ${int(avg_deal*0.30*12):,} | ${int(avg_deal*0.35*24):,} |
| Support | Email | Priority + Slack | Dedicated Manager | Executive Team |

---

## Pricing Strategy

### Recommended Partner Pricing
| Program | Partner Price | Suggested Retail | Partner Margin |
|---------|--------------|-----------------|----------------|
| Individual Tools | $17/unit | $14 | 54% (wholesale) |
| Revenue Toolkit Bundle | $37/unit | $37 | 54% (wholesale) |
| Agency License | $97/unit | $97 | 54% (wholesale) |
| White-label License | $997/partner | Custom | 65%+ |

### Revenue Share Model (for Implementation Partners)
- **Tier 1 (<$10K deals):** 20% revenue share
- **Tier 2 ($10K-$50K deals):** 25% revenue share
- **Tier 3 ($50K+ deals):** 30% revenue share

---

## Partner Recruitment Strategy

### Target Partner Profile
- Industry: {industry}
- Agency size: 5-50 employees
- Current services: Complementary to {service}
- Client base: 20+ active clients
- Annual revenue: $500K-$10M
- Growth stage: Scaling (2-5 year old agency)

### Top 10 Target Partners (Example)
1. [Agency focused on {industry}]
2. [Consulting firm serving {industry} clients]
3. [Technology partner with {industry} integration]
4. [Marketing agency with {industry} specialization]
5. [Implementation partner in {industry} space]
6. [IT services firm with {industry} practice]
7. [Strategy consulting firm]
8. [Digital transformation agency]
9. [Industry-specific SaaS consulting firm]
10. [Managed services provider]

### Outreach Sequence
- **Day 1:** Personalized LinkedIn connection request
- **Day 3:** Value-first email (industry insights, not pitch)
- **Day 7:** Partnership opportunity overview
- **Day 14:** Case study of similar partnership
- **Day 21:** Direct partnership proposal
- **Day 30:** Final follow-up or close

---

*Generated by AI Agency Referral Partner Program Builder
Standalone $14 | Bundle $37 | Agency $97*
"""


# ─────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────

def cmd_list():
    """List all available options."""
    print(generate_header())
    print("AVAILABLE INDUSTRIES:")
    for i, ind in enumerate(INDUSTRIES, 1):
        print(f"  {i:2d}. {ind}")

    print(f"\nAVAILABLE SERVICE LINES:")
    for i, s in enumerate(SERVICE_LINES, 1):
        print(f"  {i:2d}. {s}")

    print(f"\nAVAILABLE PARTNER TIERS:")
    for key, val in PARTNER_TIERS.items():
        print(f"  - {key.title()}: {val['name']} ({val['commission']})")

    print(f"\nAVAILABLE COMMISSION MODELS:")
    for key, val in COMMISSION_MODELS.items():
        print(f"  - {key}: {val['name']} — {val['description']}")

    print(f"\nOUTPUT TYPES: program, agreement, onboarding, tracking, calendar, report, all")
    print(f"\nUSAGE: python3 ai_referral_partner_builder.py <action> [options]")
    print(f"  python3 ai_referral_partner_builder.py generate --industry SaaS --service \"AI Automation\" --tier gold --model recurring --output all")
    print(f"  python3 ai_referral_partner_builder.py list")
    print(f"  python3 ai_referral_partner_builder.py template --type agreement")
    return 0


def cmd_generate(args):
    """Generate requested outputs."""
    industry = args.get('--industry') or 'SaaS'
    service = args.get('--service') or 'AI Automation'
    tier = args.get('--tier') or 'silver'
    model = args.get('--model') or 'recurring'
    output = args.get('--output') or 'all'
    outdir = args.get('--outdir') or '.'

    # Validate
    if industry not in INDUSTRIES:
        print(f"Error: Unknown industry '{industry}'. Use 'list' to see available industries.")
        return 1
    if service not in SERVICE_LINES:
        # Try case-insensitive
        matches = [s for s in SERVICE_LINES if s.lower() == service.lower()]
        if matches:
            service = matches[0]
        else:
            print(f"Error: Unknown service '{service}'. Use 'list' to see available services.")
            return 1
    if tier not in PARTNER_TIERS:
        print(f"Error: Unknown tier '{tier}'. Use 'list' to see available tiers.")
        return 1
    if model not in COMMISSION_MODELS:
        print(f"Error: Unknown model '{model}'. Use 'list' to see available models.")
        return 1

    if not os.path.exists(outdir):
        os.makedirs(outdir, exist_ok=True)

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    base = f"{industry.lower().replace(' ', '_')}_{service.lower().replace(' ', '_')}_{tier}"
    outputs = {
        'program': ('md', generate_partner_program_doc(industry, service, tier, model)),
        'agreement': ('md', generate_partner_agreement(industry, service, tier, model)),
        'onboarding': ('md', generate_partner_onboarding_workflow(industry, service, tier)),
        'tracking': ('csv', generate_tracking_template(industry, tier)),
        'calendar': ('md', generate_co_marketing_calendar(industry, service, tier)),
        'report': ('md', generate_report(industry, service, tier, model)),
    }

    if output == 'all':
        keys = list(outputs.keys())
    else:
        keys = [k for k in output.split(',') if k in outputs]

    print(generate_header())
    print(f"Generating {tier.title()} Partner Program for {industry} {service}...\n")

    for key in keys:
        ext, content = outputs[key]
        filename = f"partner_{key}_{timestamp}.{ext}"
        filepath = os.path.join(outdir, filename)
        with open(filepath, 'w') as f:
            f.write(content)
        print(f"  ✓ {key}: {filepath}")

    print(f"\nComplete! {len(keys)} files generated in {outdir}")
    print(f"\nNext steps:")
    print(f"  1. Customize the agreement template with your legal entity details")
    print(f"  2. Import the tracking CSV into your CRM or spreadsheet")
    print(f"  3. Execute the onboarding workflow with your first partner")
    print(f"  4. Review the revenue projection report for forecasting")
    return 0


def cmd_template(args):
    """Show a specific template."""
    template_type = args.get('--type', 'agreement')
    if template_type == 'agreement':
        print(generate_partner_agreement("SaaS", "AI Automation", "silver", "recurring"))
    elif template_type == 'program':
        print(generate_partner_program_doc("SaaS", "AI Automation", "silver", "recurring"))
    else:
        print(f"Unknown template type: {template_type}. Try: agreement, program")
    return 0


def main():
    if len(sys.argv) < 2:
        print(generate_header())
        print("USAGE:")
        print("  python3 ai_referral_partner_builder.py generate [options]")
        print("  python3 ai_referral_partner_builder.py list")
        print("  python3 ai_referral_partner_builder.py template --type <type>")
        print()
        print("OPTIONS:")
        print("  --industry    Target industry (default: SaaS)")
        print("  --service     Service line (default: AI Automation)")
        print("  --tier        Partner tier: affiliate, silver, gold, platinum (default: silver)")
        print("  --model       Commission model: one_time, recurring, hybrid, fee_per_referral, revenue_share (default: recurring)")
        print("  --output      Output type: program, agreement, onboarding, tracking, calendar, report, all (default: all)")
        print("  --outdir      Output directory (default: current directory)")
        print()
        print("EXAMPLES:")
        print("  python3 ai_referral_partner_builder.py list")
        print('  python3 ai_referral_partner_builder.py generate --industry Healthcare --service "Process Optimization" --tier gold --model hybrid --output all')
        print('  python3 ai_referral_partner_builder.py generate --industry "Professional Services" --service Consulting --tier platinum --model revenue_share --output program,agreement,report')
        print()
        print("Standalone $14  |  Bundle $37  |  Agency $97")
        return 0

    action = sys.argv[1]
    args = {}
    i = 2
    while i < len(sys.argv):
        if sys.argv[i].startswith('--'):
            key = sys.argv[i]
            if i + 1 < len(sys.argv) and not sys.argv[i + 1].startswith('--'):
                args[key] = sys.argv[i + 1]
                i += 2
            else:
                args[key] = True
                i += 1
        else:
            i += 1

    if action == 'list':
        return cmd_list()
    elif action == 'generate':
        return cmd_generate(args)
    elif action == 'template':
        return cmd_template(args)
    else:
        print(f"Unknown action: {action}")
        return 1


if __name__ == '__main__':
    sys.exit(main())