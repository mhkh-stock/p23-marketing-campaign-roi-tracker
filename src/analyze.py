#!/usr/bin/env python3
"""P23 — analyse the SAMPLE campaign file and regenerate every output
number from the raw CSV (never typed): headline ROI KPIs, per-campaign
metrics + Kill / Scale / Keep calls, per-channel rollups, monthly
trend (spend and revenue split by day-share across each campaign's
flight), funnel, and the reallocation maths behind the recommendations.

Metrics (all defined in the README and the workbook's Method sheet):
  CTR = clicks / impressions
  CPC = spend / clicks
  CPA = spend / conversions
  conversion rate = conversions / clicks
  ROAS = revenue / spend
  revenue per click = revenue / clicks
  gross profit = revenue x 0.45 (the stated 45% gross-margin
      assumption — StyleHub.pk sells fashion at roughly 45% margin
      after product cost; the report states it plainly and shows
      the unadjusted revenue next to every adjusted number)
  payback days = spend / (gross profit / campaign days) — how many
      days of gross profit it takes to earn the spend back. A
      campaign whose payback is longer than its flight never paid
      back while it ran.

Call rule (stated, applied the same way by analyze.py, the workbook
formulas and checks.py):
  ROAS < 1.00  -> Kill
  ROAS >= 3.00 and spend < PKR 900,000 -> Scale
  ROAS >= 3.00 and spend >= PKR 900,000 -> Keep — proven at scale
  otherwise (1.00 <= ROAS < 3.00) -> Keep / Watch

Monthly split: a campaign's spend and revenue are spread evenly
across its flight days, so a campaign running Mar 1 – Apr 15 puts
31/46 of its spend in March and 15/46 in April. Monthly totals are
the sum of those day-shares, rounded to the nearest rupee.

Writes:
  data/processed/campaigns_enriched.csv
  data/processed/channel_summary.csv
  data/processed/monthly_summary.csv
  data/processed/funnel_summary.csv
  outputs/summary.json
  outputs/campaign_roi_report.md

    python3 src/analyze.py
"""
import csv
import json
import sys
from datetime import date
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
RAW = PROJECT / "data" / "raw"
PROC = PROJECT / "data" / "processed"
OUT = PROJECT / "outputs"

CHANNELS = ["Google Search", "Google Shopping", "Meta Ads",
            "TikTok Ads", "Influencer", "Email", "SMS/WhatsApp"]
MONTHS = [f"2026-{m:02d}" for m in range(1, 7)]
GROSS_MARGIN = 0.45
SCALE_SPEND_CEILING = 900_000


def pct(n, d):
    return round(100.0 * n / d, 2) if d else 0.0


def r2(x):
    return round(x, 2)


def call_for(roas, spend):
    if roas < 1.0:
        return "Kill"
    if roas >= 3.0 and spend < SCALE_SPEND_CEILING:
        return "Scale"
    if roas >= 3.0:
        return "Keep — proven at scale"
    return "Keep / Watch"


def metrics(spend, impressions, clicks, conversions, revenue, days):
    gross = revenue * GROSS_MARGIN
    payback = (spend * days / gross) if gross else None
    return {
        "spend_pkr": spend,
        "impressions": impressions,
        "clicks": clicks,
        "conversions": conversions,
        "revenue_pkr": revenue,
        "ctr_pct": pct(clicks, impressions),
        "cpc_pkr": r2(spend / clicks) if clicks else 0.0,
        "cpa_pkr": r2(spend / conversions) if conversions else 0.0,
        "conversion_rate_pct": pct(conversions, clicks),
        "roas": r2(revenue / spend) if spend else 0.0,
        "revenue_per_click_pkr": r2(revenue / clicks) if clicks else 0.0,
        "gross_profit_pkr": r2(gross),
        "payback_days": r2(payback) if payback is not None else None,
        "days": days,
    }


def month_bounds(month):
    y, m = int(month[:4]), int(month[5:7])
    first = date(y, m, 1)
    if m == 12:
        last = date(y, 12, 31)
    else:
        last = date(y, m + 1, 1).fromordinal(
            date(y, m + 1, 1).toordinal() - 1)
    return first, last


def short_channel(name):
    return name[:-4] if name.endswith(" Ads") else name


def main():
    raw_path = RAW / "campaigns_SAMPLE.csv"
    if not raw_path.exists():
        sys.exit(f"FAIL: campaign file not found: {raw_path} — "
                 "run src/generate_data.py or place the client "
                 "export there first.")
    raw = list(csv.DictReader(open(raw_path, encoding="utf-8")))
    if not raw:
        sys.exit(f"FAIL: campaign file is empty: {raw_path}")
    unknown = sorted({r["channel"] for r in raw} - set(CHANNELS))
    if unknown:
        sys.exit("FAIL: unknown channel(s) " + ", ".join(unknown)
                 + " — this tracker covers: " + ", ".join(CHANNELS))
    outside = [r["campaign_id"] for r in raw
               if not ("2026-01-01" <= r["start_date"] <= "2026-06-30"
                       and "2026-01-01" <= r["end_date"]
                       <= "2026-06-30")]
    if outside:
        sys.exit("FAIL: campaign(s) outside the Jan-Jun 2026 "
                 "window: " + ", ".join(outside))
    rows = []
    for r in raw:
        s = date.fromisoformat(r["start_date"])
        e = date.fromisoformat(r["end_date"])
        days = (e - s).days + 1
        rows.append({
            "campaign_id": r["campaign_id"],
            "campaign_name": r["campaign_name"],
            "channel": r["channel"],
            "start_date": r["start_date"],
            "end_date": r["end_date"],
            "days": days,
            "spend_pkr": int(r["spend_pkr"]),
            "impressions": int(r["impressions"]),
            "clicks": int(r["clicks"]),
            "conversions": int(r["conversions"]),
            "revenue_pkr": int(r["revenue_pkr"]),
        })
    rows.sort(key=lambda r: (r["start_date"], r["campaign_id"]))

    campaigns = []
    for r in rows:
        m = metrics(r["spend_pkr"], r["impressions"], r["clicks"],
                    r["conversions"], r["revenue_pkr"], r["days"])
        campaigns.append({**r, **m,
                          "call": call_for(m["roas"],
                                           r["spend_pkr"])})

    total = metrics(sum(r["spend_pkr"] for r in rows),
                    sum(r["impressions"] for r in rows),
                    sum(r["clicks"] for r in rows),
                    sum(r["conversions"] for r in rows),
                    sum(r["revenue_pkr"] for r in rows),
                    181)
    total["campaigns"] = len(rows)
    total["total_spend_pkr"] = total.pop("spend_pkr")
    total["total_impressions"] = total.pop("impressions")
    total["total_clicks"] = total.pop("clicks")
    total["total_conversions"] = total.pop("conversions")
    total["total_revenue_pkr"] = total.pop("revenue_pkr")
    total["overall_roas"] = total.pop("roas")
    total["gross_profit_pkr"] = round(
        total["total_revenue_pkr"] * GROSS_MARGIN, 2)
    total["blended_payback_days"] = r2(
        total["total_spend_pkr"] * 181 / total["gross_profit_pkr"])

    # ── channels ────────────────────────────────────────────────────
    channels = []
    for ch in CHANNELS:
        g = [c for c in campaigns if c["channel"] == ch]
        if not g:
            continue
        m = metrics(sum(c["spend_pkr"] for c in g),
                    sum(c["impressions"] for c in g),
                    sum(c["clicks"] for c in g),
                    sum(c["conversions"] for c in g),
                    sum(c["revenue_pkr"] for c in g),
                    sum(c["days"] for c in g))
        channels.append({"channel": ch, "campaigns": len(g), **m})
    channels_by_roas = sorted(channels, key=lambda x: -x["roas"])
    channels_by_revenue = sorted(channels,
                                 key=lambda x: -x["revenue_pkr"])

    # ── monthly trend (day-share split) ─────────────────────────────
    monthly = []
    for mo in MONTHS:
        first, last = month_bounds(mo)
        spend = 0.0
        revenue = 0.0
        conversions = 0.0
        active = []
        for c in campaigns:
            s = date.fromisoformat(c["start_date"])
            e = date.fromisoformat(c["end_date"])
            overlap = max(0, (min(e, last) - max(s, first)).days + 1)
            if overlap:
                active.append(c["campaign_name"])
                spend += c["spend_pkr"] * overlap / c["days"]
                revenue += c["revenue_pkr"] * overlap / c["days"]
                conversions += c["conversions"] * overlap / c["days"]
        monthly.append({
            "month": mo,
            "campaigns_active": len(active),
            "spend_pkr": int(round(spend)),
            "revenue_pkr": int(round(revenue)),
            "conversions": int(round(conversions)),
            "roas": r2(revenue / spend) if spend else 0.0,
        })

    # ── funnel ──────────────────────────────────────────────────────
    funnel = [
        {"stage": "Impressions",
         "count": total["total_impressions"],
         "conversion_from_previous": 100.0,
         "share_of_impressions": 100.0},
        {"stage": "Clicks", "count": total["total_clicks"],
         "conversion_from_previous": pct(total["total_clicks"],
                                         total["total_impressions"]),
         "share_of_impressions": pct(total["total_clicks"],
                                     total["total_impressions"])},
        {"stage": "Conversions", "count": total["total_conversions"],
         "conversion_from_previous": pct(total["total_conversions"],
                                         total["total_clicks"]),
         "share_of_impressions": pct(total["total_conversions"],
                                     total["total_impressions"])},
    ]

    kills = [c for c in campaigns if c["call"] == "Kill"]
    scales = [c for c in campaigns if c["call"] == "Scale"]
    keeps = [c for c in campaigns
             if c["call"] in ("Keep / Watch", "Keep — proven at scale")]
    best = max(campaigns, key=lambda x: x["roas"])
    worst = min(campaigns, key=lambda x: x["roas"])
    best_channel = channels_by_roas[0]
    worst_channel = channels_by_roas[-1]
    best_channel_rev = channels_by_revenue[0]
    # Every name and claim in the recommendations below is computed
    # from the data — nothing is typed from the SAMPLE story, so the
    # same code tells the truth on a different campaign file.
    most_clicks = max(channels, key=lambda x: x["clicks"])
    best_conv = max(channels, key=lambda x: x["conversion_rate_pct"])
    lowest_conv = min(channels,
                      key=lambda x: x["conversion_rate_pct"])
    kill_spend = sum(c["spend_pkr"] for c in kills)
    kill_rev = sum(c["revenue_pkr"] for c in kills)
    scale_spend = sum(c["spend_pkr"] for c in scales)
    scale_rev = sum(c["revenue_pkr"] for c in scales)
    scale_roas = r2(scale_rev / scale_spend) if scale_spend else 0.0
    # reallocation at the exact Scale ratio, not the rounded ROAS
    reallocated_revenue = (int(round(kill_spend * scale_rev
                                     / scale_spend))
                           if scale_spend else 0)
    # the proven winner at scale: highest-ROAS Scale campaign that
    # already spends at least PKR 300,000 (a rate proven on real
    # money, not on a tiny base)
    at_scale = [c for c in scales if c["spend_pkr"] >= 300_000
                and c["campaign_id"] != best["campaign_id"]]
    if not at_scale:
        at_scale = [c for c in scales
                    if c["campaign_id"] != best["campaign_id"]] or scales
    proven = max(at_scale, key=lambda x: x["roas"]) if at_scale else None
    watch = sorted([c for c in campaigns
                    if c["call"] == "Keep / Watch"],
                   key=lambda x: -x["roas"])[:2]

    def kill_phrase(c):
        base = (f"{c['campaign_name']} (ROAS {c['roas']}, payback "
                f"{c['payback_days']} days on a {c['days']}-day flight")
        if c["payback_days"] is not None \
                and c["payback_days"] > c["days"]:
            base += " — it never paid back"
        return base + ")"

    if kills:
        action1 = (f"Kill {len(kills)} campaigns now: "
                   + ", ".join(kill_phrase(c) for c in kills)
                   + f". Together they burned PKR {kill_spend:,} "
                   f"for PKR {kill_rev:,} back. Stop them before "
                   f"the next rupee is spent.")
    else:
        action1 = ("No campaign is below ROAS 1.00 — nothing to "
                   "kill this period; keep the Kill rule on for "
                   "the next flight.")
    small_base = ("a small email list" if best["channel"] == "Email"
                  else "a small base")
    if proven is not None and kills:
        action2 = (
            f"Scale the winners: {best['campaign_name']} is the "
            f"best campaign in the account by ROAS ({best['roas']}x, "
            f"payback {best['payback_days']} days, PKR "
            f"{best['revenue_pkr']:,} on PKR {best['spend_pkr']:,} "
            f"spend) — but it runs on {small_base}, so it cannot "
            f"absorb a big budget. Put the PKR {kill_spend:,} freed "
            f"from the Kill campaigns into the highest-ROAS Scale "
            f"campaign already spending at scale instead, "
            f"{proven['campaign_name']} (ROAS {proven['roas']}x, "
            f"PKR {proven['revenue_pkr']:,} on PKR "
            f"{proven['spend_pkr']:,} spend). At the Scale "
            f"campaigns' average ROAS of {scale_roas} that money "
            f"returns about PKR {reallocated_revenue:,} instead of "
            f"PKR {kill_rev:,}.")
    elif proven is not None:
        action2 = (
            f"Scale the winners: {best['campaign_name']} is the "
            f"best campaign in the account by ROAS ({best['roas']}x, "
            f"payback {best['payback_days']} days, PKR "
            f"{best['revenue_pkr']:,} on PKR {best['spend_pkr']:,} "
            f"spend). The highest-ROAS Scale campaign already "
            f"spending at scale is {proven['campaign_name']} "
            f"(ROAS {proven['roas']}x, PKR "
            f"{proven['revenue_pkr']:,} on PKR "
            f"{proven['spend_pkr']:,} spend) — put the next budget "
            f"increase there first.")
    else:
        action2 = ("No campaign clears the Scale bar (ROAS >= 3.00 "
                   "under the spend ceiling) yet — fix the "
                   "mid-table campaigns before raising any budget.")
    mc = most_clicks
    conv_rank = ("the lowest of any channel"
                 if mc["channel"] == lowest_conv["channel"]
                 else f"against an account average of "
                      f"{total['conversion_rate_pct']}%")
    action3 = (
        f"Fix {short_channel(mc['channel'])} before spending more "
        f"on it: {mc['clicks']:,} clicks — the most traffic in the "
        f"account — at a {mc['conversion_rate_pct']}% conversion "
        f"rate, {conv_rank}. The clicks are cheap (PKR "
        f"{mc['cpc_pkr']:,.0f} each) but they do not buy: CPA is "
        f"PKR {mc['cpa_pkr']:,.0f}. Send "
        f"{short_channel(mc['channel'])} traffic to a dedicated "
        f"landing page and tighten the audience before the next "
        f"rupee goes in.")
    bc = best_channel
    if bc["channel"] == "Email":
        grow_advice = ("but the list is too small to move the "
                       "business. Grow the list (checkout opt-in, "
                       "sale captures) before raising email spend.")
    else:
        grow_advice = ("but the base is small next to the account. "
                       "Grow its audience carefully before raising "
                       "spend, and re-check the rate as it scales.")
    action4 = (
        f"Grow {bc['channel']} — the best ROAS in the account "
        f"({bc['roas']}x) on only PKR {bc['spend_pkr']:,} spend. "
        f"It returned PKR {bc['revenue_pkr']:,} from "
        f"{bc['conversions']} orders, {grow_advice}")
    if watch:
        watch_txt = (" and ".join(c["campaign_name"] for c in watch)
                     + f" sit at ROAS "
                     f"{min(c['roas'] for c in watch)}–"
                     f"{max(c['roas'] for c in watch)} — profitable, "
                     f"but below the Scale bar. Re-check them after "
                     f"the next flight before raising their budgets.")
        watch_label = ("the two highest-ROAS mid-table campaigns"
                       if len(watch) == 2
                       else "the highest-ROAS mid-table campaign")
    else:
        watch_txt = "no campaign is stuck mid-table."
        watch_label = "the mid-table"
    action5 = (
        f"Hold the proven core and watch {watch_label}: "
        f"{best_channel_rev['channel']} is the biggest revenue "
        f"channel (PKR {best_channel_rev['revenue_pkr']:,} at ROAS "
        f"{best_channel_rev['roas']}); {watch_txt}")
    actions = [action1, action2, action3, action4, action5]

    summary = {
        "client": "StyleHub.pk (SAMPLE)",
        "period": "2026-01-01 to 2026-06-30",
        "months": MONTHS,
        "gross_margin": GROSS_MARGIN,
        "scale_spend_ceiling_pkr": SCALE_SPEND_CEILING,
        "total_campaigns": total["campaigns"],
        "total_spend_pkr": total["total_spend_pkr"],
        "total_revenue_pkr": total["total_revenue_pkr"],
        "overall_roas": total["overall_roas"],
        "total_impressions": total["total_impressions"],
        "total_clicks": total["total_clicks"],
        "total_conversions": total["total_conversions"],
        "overall_ctr_pct": total["ctr_pct"],
        "overall_cpc_pkr": total["cpc_pkr"],
        "overall_cpa_pkr": total["cpa_pkr"],
        "overall_conversion_rate_pct": total["conversion_rate_pct"],
        "revenue_per_click_pkr": total["revenue_per_click_pkr"],
        "gross_profit_pkr": total["gross_profit_pkr"],
        "blended_payback_days": total["blended_payback_days"],
        "campaigns": campaigns,
        "channels": channels,
        "channels_by_roas": [c["channel"] for c in channels_by_roas],
        "channels_by_revenue": [c["channel"]
                                for c in channels_by_revenue],
        "best_campaign": best["campaign_name"],
        "best_campaign_roas": best["roas"],
        "worst_campaign": worst["campaign_name"],
        "worst_campaign_roas": worst["roas"],
        "best_channel_roas": best_channel["channel"],
        "best_channel_roas_value": best_channel["roas"],
        "worst_channel_roas": worst_channel["channel"],
        "worst_channel_roas_value": worst_channel["roas"],
        "best_channel_revenue": best_channel_rev["channel"],
        "best_channel_revenue_value": best_channel_rev["revenue_pkr"],
        "kill_count": len(kills),
        "scale_count": len(scales),
        "keep_count": len(keeps),
        "kill_spend_pkr": kill_spend,
        "kill_revenue_pkr": kill_rev,
        "scale_avg_roas": scale_roas,
        "reallocated_revenue_pkr": reallocated_revenue,
        "monthly": monthly,
        "funnel": funnel,
        "actions": actions,
    }

    PROC.mkdir(parents=True, exist_ok=True)
    OUT.mkdir(parents=True, exist_ok=True)

    def write_csv(path, fieldnames, rows_):
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=fieldnames)
            w.writeheader()
            w.writerows(rows_)

    write_csv(PROC / "campaigns_enriched.csv",
              list(campaigns[0].keys()), campaigns)
    write_csv(PROC / "channel_summary.csv",
              list(channels[0].keys()), channels)
    write_csv(PROC / "monthly_summary.csv",
              list(monthly[0].keys()), monthly)
    write_csv(PROC / "funnel_summary.csv",
              list(funnel[0].keys()), funnel)

    (OUT / "summary.json").write_text(
        json.dumps(summary, indent=2, ensure_ascii=False),
        encoding="utf-8")

    lines = [
        "# P23 — Marketing Campaign ROI Tracker: StyleHub.pk (SAMPLE)",
        "",
        f"**Period:** Thu 2026-01-01 → Tue 2026-06-30 (6 months, "
        f"181 days)",
        f"**Campaigns:** {total['campaigns']} across "
        f"{len(channels)} channels · **Total spend:** "
        f"PKR {total['total_spend_pkr']:,} · **Total revenue:** "
        f"PKR {total['total_revenue_pkr']:,} · **Overall ROAS:** "
        f"{total['overall_roas']} · **Gross profit (45%):** "
        f"PKR {total['gross_profit_pkr']:,.0f} · **Blended payback:** "
        f"{total['blended_payback_days']} days",
        f"**Traffic:** {total['total_impressions']:,} impressions · "
        f"{total['total_clicks']:,} clicks · "
        f"{total['total_conversions']:,} conversions · "
        f"CTR {total['ctr_pct']}% · CPC PKR {total['cpc_pkr']:,.2f} · "
        f"CPA PKR {total['cpa_pkr']:,.2f}",
        "",
        "## 1. The headline — which campaigns earn their money back?",
        "",
        f"StyleHub.pk spent PKR {total['total_spend_pkr']:,} across "
        f"{total['campaigns']} campaigns in Jan–Jun 2026 and took "
        f"PKR {total['total_revenue_pkr']:,} back — ROAS "
        f"{total['overall_roas']}. At a 45% gross margin that is "
        f"PKR {total['gross_profit_pkr']:,.0f} of gross profit, and "
        f"the whole programme pays back in "
        f"{total['blended_payback_days']} days of gross profit. "
        f"But the average hides the story: {len(scales)} campaigns "
        f"are worth scaling, {len(keeps)} are worth watching and "
        f"{len(kills)} should be killed — they burned "
        f"PKR {kill_spend:,} for PKR {kill_rev:,} back.",
        "",
        "## 2. Every campaign — with its call",
        "",
        "| Campaign | Channel | Days | Spend | Impressions | Clicks | "
        "Conv. | Revenue | CTR | CPC | CPA | Conv. rate | ROAS | "
        "Rev / click | Gross profit | Payback | Call |",
        "|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|",
    ]
    for c in campaigns:
        lines.append(
            f"| {c['campaign_name']} | {c['channel']} | {c['days']} | "
            f"PKR {c['spend_pkr']:,} | {c['impressions']:,} | "
            f"{c['clicks']:,} | {c['conversions']} | "
            f"PKR {c['revenue_pkr']:,} | {c['ctr_pct']}% | "
            f"PKR {c['cpc_pkr']:,.2f} | PKR {c['cpa_pkr']:,.2f} | "
            f"{c['conversion_rate_pct']}% | {c['roas']} | "
            f"PKR {c['revenue_per_click_pkr']:,.2f} | "
            f"PKR {c['gross_profit_pkr']:,.0f} | "
            f"{c['payback_days']} days | **{c['call']}** |")
    lines += [
        "",
        f"**Best campaign: {best['campaign_name']} (ROAS "
        f"{best['roas']}). Worst: {worst['campaign_name']} (ROAS "
        f"{worst['roas']}).**",
        "",
        "## 3. By channel",
        "",
        "| Channel | Campaigns | Spend | Impressions | Clicks | Conv. | "
        "Revenue | CTR | CPC | CPA | Conv. rate | ROAS | "
        "Rev / click | Gross profit | Payback |",
        "|---|---|---|---|---|---|---|---|---|---|---|---|---|---|",
    ]
    for ch in channels_by_revenue:
        lines.append(
            f"| {ch['channel']} | {ch['campaigns']} | "
            f"PKR {ch['spend_pkr']:,} | {ch['impressions']:,} | "
            f"{ch['clicks']:,} | {ch['conversions']} | "
            f"PKR {ch['revenue_pkr']:,} | {ch['ctr_pct']}% | "
            f"PKR {ch['cpc_pkr']:,.2f} | PKR {ch['cpa_pkr']:,.2f} | "
            f"{ch['conversion_rate_pct']}% | {ch['roas']} | "
            f"PKR {ch['revenue_per_click_pkr']:,.2f} | "
            f"PKR {ch['gross_profit_pkr']:,.0f} | "
            f"{ch['payback_days']} days |")
    lines += [
        "",
        f"**Best channel by ROAS: {best_channel['channel']} "
        f"({best_channel['roas']}x). Worst: "
        f"{worst_channel['channel']} "
        f"({worst_channel['roas']}x). Biggest revenue channel: "
        f"{best_channel_rev['channel']} "
        f"(PKR {best_channel_rev['revenue_pkr']:,}).**",
        "",
        "## 4. Month by month (day-share split)",
        "",
        "| Month | Campaigns active | Spend | Revenue | "
        "Conversions | ROAS |",
        "|---|---|---|---|---|---|",
    ]
    for m in monthly:
        lines.append(f"| {m['month']} | {m['campaigns_active']} | "
                     f"PKR {m['spend_pkr']:,} | "
                     f"PKR {m['revenue_pkr']:,} | {m['conversions']} | "
                     f"{m['roas']} |")
    lines += [
        "",
        "## 5. The funnel — impressions to orders",
        "",
        "| Stage | Count | Conversion from previous | "
        "Share of impressions |",
        "|---|---|---|---|",
    ]
    for f in funnel:
        lines.append(f"| {f['stage']} | {f['count']:,} | "
                     f"{f['conversion_from_previous']}% | "
                     f"{f['share_of_impressions']}% |")
    lines += [
        "",
        f"Only {funnel[2]['share_of_impressions']}% of impressions "
        f"become an order. The funnel is widest at the top — "
        f"{total['total_impressions']:,} impressions — and the "
        f"leak that matters is click → order: "
        f"{total['conversion_rate_pct']}% of clicks convert. "
        f"{short_channel(most_clicks['channel'])} brings the "
        f"clicks ({most_clicks['clicks']:,} at "
        f"{most_clicks['conversion_rate_pct']}% conversion); "
        f"{short_channel(best_conv['channel'])} brings the orders "
        f"({best_conv['conversion_rate_pct']}% conversion on "
        f"{best_conv['clicks']:,} clicks).",
        "",
        "## 6. The five recommendations",
        "",
    ]
    for i, a in enumerate(actions, 1):
        lines.append(f"{i}. **{a}**")
    lines.append("")
    (OUT / "campaign_roi_report.md").write_text(
        "\n".join(lines), encoding="utf-8")
    print(f"Analysed {len(rows)} campaigns: spend "
          f"PKR {total['total_spend_pkr']:,}, revenue "
          f"PKR {total['total_revenue_pkr']:,}, ROAS "
          f"{total['overall_roas']}, {len(scales)} Scale / "
          f"{len(keeps)} Keep / {len(kills)} Kill")


if __name__ == "__main__":
    main()
