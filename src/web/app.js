(function () {
  const data = window.DASHBOARD_DATA || { summary: {}, main: [], drilldown: [], issues: [] };

  const labels = {
    country: "国家",
    sku: "SKU",
    suppliers: "供应商",
    sales_30d: "近30天销量",
    sales_90d_monthly: "近90天月均销量",
    base_monthly_sales: "基础月销",
    target_coef_1: "第1个月目标增长系数",
    target_coef_2: "第2个月目标增长系数",
    target_coef_3: "第3个月目标增长系数",
    target_coef_4: "第4个月目标增长系数",
    target_coef_sum: "未来4个月目标增长系数合计",
    future_4m_sales: "未来4个月预计销量",
    future_4m_avg_sales: "未来4个月平均预计月销",
    overseas_inventory: "海外库存",
    allocated_foshan_inventory: "分配后佛山库存",
    allocated_supplier_inventory: "分配后供应商库存",
    current_pipeline_inventory: "现有全流程库存",
    current_inventory_months: "现有库存可动销月",
    unproduced_order_qty: "未生产订单数量",
    inventory_with_unproduced: "含未生产订单库存",
    inventory_with_unproduced_months: "含未生产订单可动销月",
    suggested_cancel_qty: "建议取消量",
    suggested_cancel_amount: "建议取消金额",
    risk_type: "风险类型",
    recommended_action: "建议动作",
    supplier: "供应商",
    purchase_order: "采购单号",
    platform_sku: "平台SKU",
    warehouse_sku: "仓库SKU",
    unreturned_qty: "未回货数量",
    qualified_qty: "总合格数",
    unproduced_qty: "未生产数量",
    purchase_price: "采购单价",
    unreturned_amount: "未回货金额",
    unproduced_amount: "未生产金额",
    order_created_at: "订单创建时间",
    supplier_stock: "供应商库存",
    type: "异常类型",
    source: "来源",
    source_row: "原始行",
    key: "关键值",
    message: "说明"
  };

  const mainColumns = [
    "country", "sku", "risk_type", "recommended_action",
    "suggested_cancel_qty", "suggested_cancel_amount",
    "current_inventory_months", "inventory_with_unproduced_months",
    "current_pipeline_inventory", "inventory_with_unproduced",
    "future_4m_sales", "overseas_inventory",
    "allocated_foshan_inventory", "allocated_supplier_inventory",
    "sales_30d", "sales_90d_monthly", "base_monthly_sales",
    "target_coef_sum"
  ];
  const drillColumns = ["supplier", "purchase_order", "platform_sku", "warehouse_sku", "unreturned_qty", "qualified_qty", "unproduced_qty", "purchase_price", "unreturned_amount", "unproduced_amount", "order_created_at", "supplier_stock"];
  const issueColumns = ["type", "source", "source_row", "key", "message"];

  let sortState = { table: "main", key: "suggested_cancel_amount", dir: -1 };

  function fmt(value) {
    if (value === "INF") return "∞";
    if (typeof value === "number") return Number.isInteger(value) ? String(value) : value.toFixed(2);
    if (value === null || value === undefined) return "";
    return String(value);
  }

  function unique(rows, key) {
    return [...new Set(rows.map(row => row[key]).filter(Boolean))].sort();
  }

  function fillSelect(select, values) {
    select.innerHTML = "<option value=\"\">全部</option>" + values.map(v => `<option value="${v}">${v}</option>`).join("");
  }

  function supplierListForSku(sku) {
    return [...new Set(data.drilldown
      .filter(row => row.platform_sku === sku && row.supplier)
      .map(row => row.supplier))];
  }

  function supplierOptions() {
    return [...new Set(data.drilldown.map(row => row.supplier).filter(Boolean))].sort();
  }

  function renderKpis() {
    const s = data.summary || {};
    const items = [
      ["异常 SKU 数", s.abnormal_sku_count || 0],
      ["可干预 SKU", s.actionable_sku_count || 0],
      ["建议取消金额", s.suggested_cancel_amount || 0],
      ["建议取消数量", s.suggested_cancel_qty || 0],
      ["已形成风险", s.formed_risk_count || 0],
      ["潜在超储", s.potential_risk_count || 0]
    ];
    document.getElementById("kpi-grid").innerHTML = items.map(([label, value]) => (
      `<article class="kpi"><div class="label">${label}</div><div class="value">${fmt(value)}</div></article>`
    )).join("");
    document.getElementById("subtitle").textContent =
      `库存异常监控与订单干预 · 快照 ${s.snapshot_date || ""} · 当前月份 ${s.current_month || ""}`;
  }

  function renderTable(tableId, rows, columns, tableName, onRowClick) {
    const sorted = [...rows].sort((a, b) => {
      if (sortState.table !== tableName) return 0;
      const av = a[sortState.key];
      const bv = b[sortState.key];
      if (typeof av === "number" && typeof bv === "number") return (av - bv) * sortState.dir;
      return String(av || "").localeCompare(String(bv || ""), "zh-CN") * sortState.dir;
    });
    const head = `<thead><tr>${columns.map(key => `<th data-key="${key}">${labels[key] || key}</th>`).join("")}</tr></thead>`;
    const body = `<tbody>${sorted.map((row, idx) => {
      const cells = columns.map(key => {
        const cls = key === "risk_type" && row[key] === "已形成库存风险" ? "risk-formed" :
          key === "risk_type" && row[key] === "潜在超储风险" ? "risk-potential" : "";
        return `<td class="${cls}">${fmt(row[key])}</td>`;
      }).join("");
      return `<tr data-index="${idx}" data-sku="${row.sku || row.platform_sku || ""}">${cells}</tr>`;
    }).join("")}</tbody>`;
    const table = document.getElementById(tableId);
    table.innerHTML = head + body;
    table.querySelectorAll("th").forEach(th => {
      th.addEventListener("click", () => {
        const key = th.dataset.key;
        sortState = {
          table: tableName,
          key,
          dir: sortState.table === tableName && sortState.key === key ? -sortState.dir : -1
        };
        refresh();
      });
    });
    if (onRowClick) {
      table.querySelectorAll("tbody tr").forEach((tr, idx) => tr.addEventListener("click", () => onRowClick(sorted[idx])));
    }
  }

  function filteredMain() {
    const country = document.getElementById("country-filter").value;
    const supplier = document.getElementById("supplier-filter").value;
    const risk = document.getElementById("risk-filter").value;
    const action = document.getElementById("action-filter").value;
    const sku = document.getElementById("sku-filter").value.trim().toUpperCase();
    return data.main.filter(row =>
      (!country || row.country === country) &&
      (!supplier || supplierListForSku(row.sku).includes(supplier)) &&
      (!risk || row.risk_type === risk) &&
      (!action || row.recommended_action === action) &&
      (!sku || row.sku.includes(sku))
    );
  }

  function showDrilldown(row) {
    const rows = data.drilldown.filter(item => item.platform_sku === row.sku);
    document.getElementById("selected-sku").textContent = `${row.sku} · ${rows.length} 条采购明细`;
    renderTable("drilldown-table", rows, drillColumns, "drill");
  }

  function refresh() {
    renderTable("main-table", filteredMain(), mainColumns, "main", showDrilldown);
    renderTable("issues-table", data.issues, issueColumns, "issues");
  }

  function initFilters() {
    fillSelect(document.getElementById("country-filter"), unique(data.main, "country"));
    fillSelect(document.getElementById("supplier-filter"), supplierOptions());
    fillSelect(document.getElementById("risk-filter"), unique(data.main, "risk_type"));
    fillSelect(document.getElementById("action-filter"), unique(data.main, "recommended_action"));
    ["country-filter", "supplier-filter", "risk-filter", "action-filter", "sku-filter"].forEach(id => {
      document.getElementById(id).addEventListener("input", refresh);
    });
  }

  function initTabs() {
    document.querySelectorAll(".tab").forEach(tab => {
      tab.addEventListener("click", () => {
        document.querySelectorAll(".tab").forEach(t => t.classList.remove("active"));
        document.querySelectorAll(".page").forEach(p => p.classList.remove("active"));
        tab.classList.add("active");
        document.getElementById(`${tab.dataset.page}-page`).classList.add("active");
      });
    });
  }

  renderKpis();
  initFilters();
  initTabs();
  refresh();
})();
