import * as XLSX from "xlsx";
import {
  MOCK_WEEKLY_DATA,
  KPI_TARGETS,
  REGIONAL_BUYER_DATA,
  DELEGATE_CATEGORIES,
  EXHIBITOR_CATEGORIES,
  SPONSORSHIP_LEVELS,
} from "./data";

export function exportDashboardToExcel() {
  const wb = XLSX.utils.book_new();

  // ── Sheet 1: Summary / KPIs ─────────────────────────────────────────────────
  const latestWeek = MOCK_WEEKLY_DATA[MOCK_WEEKLY_DATA.length - 1];
  const kpiRows = [
    ["Africa Coffee and Tea Expo 2026 — Market Outreach Dashboard"],
    ["Exported on", new Date().toLocaleDateString()],
    [],
    ["KPI Summary", "", "", ""],
    ["Metric", "Target", "Achieved (Week 8)", "% Achievement"],
    [
      "Total Buyers",
      KPI_TARGETS.buyers,
      latestWeek.buyersReached,
      `${Math.round((latestWeek.buyersReached / KPI_TARGETS.buyers) * 100)}%`,
    ],
    [
      "Delegates",
      KPI_TARGETS.delegates,
      latestWeek.delegatesConfirmed,
      `${Math.round((latestWeek.delegatesConfirmed / KPI_TARGETS.delegates) * 100)}%`,
    ],
    [
      "Exhibitors",
      KPI_TARGETS.exhibitors,
      latestWeek.exhibitorsConfirmed,
      `${Math.round((latestWeek.exhibitorsConfirmed / KPI_TARGETS.exhibitors) * 100)}%`,
    ],
    [
      "Sponsorship Revenue ($)",
      KPI_TARGETS.sponsorship,
      latestWeek.sponsorshipSecured,
      `${Math.round((latestWeek.sponsorshipSecured / KPI_TARGETS.sponsorship) * 100)}%`,
    ],
  ];
  const wsSummary = XLSX.utils.aoa_to_sheet(kpiRows);
  wsSummary["!cols"] = [{ wch: 30 }, { wch: 20 }, { wch: 25 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsSummary, "KPI Summary");

  // ── Sheet 2: Weekly Progress ────────────────────────────────────────────────
  const weeklyRows = [
    [
      "Week",
      "Date Range",
      "Weekly Target %",
      "Buyers Outreach",
      "Buyers Reached",
      "Buyers % of Target",
      "Delegates Outreach",
      "Delegates Confirmed",
      "Delegates % of Target",
      "Exhibitors Outreach",
      "Exhibitors Confirmed",
      "Exhibitors % of Target",
      "Sponsorship Outreach ($)",
      "Sponsorship Secured ($)",
      "Sponsorship % of Target",
      "Notes",
    ],
    ...MOCK_WEEKLY_DATA.map((w) => [
      `Week ${w.week}`,
      w.date,
      `${Math.round((w.week / 11) * 100)}%`,
      w.buyersOutreach,
      w.buyersReached,
      `${Math.round((w.buyersReached / KPI_TARGETS.buyers) * 100)}%`,
      w.delegatesOutreach,
      w.delegatesConfirmed,
      `${Math.round((w.delegatesConfirmed / KPI_TARGETS.delegates) * 100)}%`,
      w.exhibitorsOutreach,
      w.exhibitorsConfirmed,
      `${Math.round((w.exhibitorsConfirmed / KPI_TARGETS.exhibitors) * 100)}%`,
      w.sponsorshipOutreach,
      w.sponsorshipSecured,
      `${Math.round((w.sponsorshipSecured / KPI_TARGETS.sponsorship) * 100)}%`,
      w.notes,
    ]),
  ];
  const wsWeekly = XLSX.utils.aoa_to_sheet(weeklyRows);
  wsWeekly["!cols"] = [
    { wch: 8 }, { wch: 14 }, { wch: 16 },
    { wch: 16 }, { wch: 16 }, { wch: 18 },
    { wch: 20 }, { wch: 20 }, { wch: 22 },
    { wch: 20 }, { wch: 20 }, { wch: 22 },
    { wch: 24 }, { wch: 24 }, { wch: 24 }, { wch: 45 },
  ];
  XLSX.utils.book_append_sheet(wb, wsWeekly, "Weekly Progress");

  // ── Sheet 3: Regional Buyers ────────────────────────────────────────────────
  const regionalRows = [
    [
      "Region",
      "Coffee Buyers",
      "Tea Buyers",
      "Total Buyers",
      "% Share",
      "Fully Hosted",
      "Partially Hosted",
      "Event Access",
    ],
    ...REGIONAL_BUYER_DATA.map((r) => [
      r.region,
      r.coffee,
      r.tea,
      r.total,
      `${r.percentage}%`,
      r.fullyHostedTotal,
      r.partiallyHostedTotal,
      r.eventAccessTotal,
    ]),
    [],
    ["TOTAL",
      REGIONAL_BUYER_DATA.reduce((s, r) => s + r.coffee, 0),
      REGIONAL_BUYER_DATA.reduce((s, r) => s + r.tea, 0),
      REGIONAL_BUYER_DATA.reduce((s, r) => s + r.total, 0),
      "100%",
      REGIONAL_BUYER_DATA.reduce((s, r) => s + r.fullyHostedTotal, 0),
      REGIONAL_BUYER_DATA.reduce((s, r) => s + r.partiallyHostedTotal, 0),
      REGIONAL_BUYER_DATA.reduce((s, r) => s + r.eventAccessTotal, 0),
    ],
  ];
  const wsRegional = XLSX.utils.aoa_to_sheet(regionalRows);
  wsRegional["!cols"] = [
    { wch: 16 }, { wch: 14 }, { wch: 12 }, { wch: 14 },
    { wch: 10 }, { wch: 14 }, { wch: 18 }, { wch: 14 },
  ];
  XLSX.utils.book_append_sheet(wb, wsRegional, "Regional Buyers");

  // ── Sheet 4: Delegates ──────────────────────────────────────────────────────
  const totalDelegateTarget = DELEGATE_CATEGORIES.reduce((s, d) => s + d.target, 0);
  const delegateRows = [
    ["Delegate Category", "Target", "% of Total Target"],
    ...DELEGATE_CATEGORIES.map((d) => [
      d.name,
      d.target,
      `${Math.round((d.target / totalDelegateTarget) * 100)}%`,
    ]),
    [],
    ["TOTAL", totalDelegateTarget, "100%"],
  ];
  const wsDelegates = XLSX.utils.aoa_to_sheet(delegateRows);
  wsDelegates["!cols"] = [{ wch: 40 }, { wch: 10 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsDelegates, "Delegates");

  // ── Sheet 5: Exhibitors ─────────────────────────────────────────────────────
  const totalExhibitorTarget = EXHIBITOR_CATEGORIES.reduce((s, e) => s + e.target, 0);
  const exhibitorRows = [
    ["Exhibitor Category", "Target", "% of Total Target"],
    ...EXHIBITOR_CATEGORIES.map((e) => [
      e.name,
      e.target,
      `${Math.round((e.target / totalExhibitorTarget) * 100)}%`,
    ]),
    [],
    ["TOTAL", totalExhibitorTarget, "100%"],
  ];
  const wsExhibitors = XLSX.utils.aoa_to_sheet(exhibitorRows);
  wsExhibitors["!cols"] = [{ wch: 45 }, { wch: 10 }, { wch: 18 }];
  XLSX.utils.book_append_sheet(wb, wsExhibitors, "Exhibitors");

  // ── Sheet 6: Sponsorship ────────────────────────────────────────────────────
  const totalSponsorship = SPONSORSHIP_LEVELS.reduce((s, sp) => s + sp.total, 0);
  const sponsorshipRows = [
    ["Sponsorship Level", "Unit Price ($)", "Qty / Slots", "Total Revenue ($)", "% of Total"],
    ...SPONSORSHIP_LEVELS.map((sp) => [
      sp.level,
      sp.unitPrice,
      sp.qty,
      sp.total,
      `${Math.round((sp.total / totalSponsorship) * 100)}%`,
    ]),
    [],
    [
      "TOTAL",
      "",
      SPONSORSHIP_LEVELS.reduce((s, sp) => s + sp.qty, 0),
      totalSponsorship,
      "100%",
    ],
  ];
  const wsSponsorship = XLSX.utils.aoa_to_sheet(sponsorshipRows);
  wsSponsorship["!cols"] = [{ wch: 18 }, { wch: 16 }, { wch: 12 }, { wch: 20 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, wsSponsorship, "Sponsorship");

  // ── Download ────────────────────────────────────────────────────────────────
  XLSX.writeFile(wb, "Africa_Coffee_Tea_Expo_2026_Outreach.xlsx");
}
