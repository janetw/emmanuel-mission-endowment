(() => {
  "use strict";

  const payload = window.MISSION_DATA;
  if (!payload) {
    document.getElementById("main").innerHTML = "<p class='noscript'>The dashboard data could not be loaded. Please check that data/disbursements.js is available.</p>";
    return;
  }

  const records = payload.disbursements;
  const meta = payload.metadata;
  const areas = ["L", "R", "N"];
  const colors = { L: "#28746d", R: "#c78f42", N: "#6383a5" };
  const money = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", maximumFractionDigits: 0 });
  const exactMoney = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", minimumFractionDigits: 2 });
  const number = new Intl.NumberFormat("en-US");
  const state = {
    from: meta.yearMin,
    to: meta.yearMax,
    regions: new Set(areas),
    country: "",
    search: "",
    metric: "amount",
    timeView: "annual",
    orgSort: "amount",
    orgDirection: -1,
    recordSort: "year",
    recordDirection: -1,
    page: 1,
    pageSize: 20,
    showAllOrganizations: false
  };
  let filtered = [];
  let map = null;
  let mapLayer = null;
  let toastTimer = null;

  const $ = id => document.getElementById(id);
  const escapeHtml = value => String(value ?? "").replace(/[&<>'"]/g, character => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", "'": "&#39;", '"': "&quot;" })[character]);
  const sum = (items, key = "amount") => items.reduce((total, item) => total + (key === "count" ? 1 : item[key]), 0);
  const disbursementCount = count => `${number.format(count)} disbursement${count === 1 ? "" : "s"}`;
  const formatValue = value => state.metric === "amount" ? money.format(value) : number.format(value);
  const regionName = code => meta.areaDefinitions[code] || "Not recorded";
  const locationName = record => [record.city, record.state, record.country].filter(Boolean).join(", ") || "Not recorded";
  const compactValue = value => {
    if (state.metric === "count") return number.format(value);
    if (value >= 1000000) return `$${(value / 1000000).toFixed(1)}m`;
    if (value >= 1000) return `$${Math.round(value / 1000)}k`;
    return money.format(value);
  };
  const areaPill = (code, inferred = false) => `<span class="pill pill-${code}">${escapeHtml(regionName(code))}</span>${inferred ? '<span class="inferred-flag">Region inferred</span>' : ""}`;
  const showToast = message => {
    $("toast").textContent = message;
    $("toast").classList.add("visible");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => $("toast").classList.remove("visible"), 2800);
  };

  function initialize() {
    const yearOptions = Array.from({ length: meta.yearMax - meta.yearMin + 1 }, (_, index) => meta.yearMin + index);
    for (const id of ["year-from", "year-to"]) {
      $(id).innerHTML = yearOptions.map(year => `<option value="${year}">${year}</option>`).join("");
    }
    $("year-from").value = state.from;
    $("year-to").value = state.to;
    const countries = [...new Set(records.map(record => record.country).filter(Boolean))].sort();
    $("country-filter").insertAdjacentHTML("beforeend", countries.map(country => `<option value="${escapeHtml(country)}">${escapeHtml(country)}</option>`).join(""));
    $("region-buttons").innerHTML = areas.map(area => `<button type="button" data-region="${area}" aria-pressed="true" title="Toggle ${regionName(area)}">${regionName(area)}</button>`).join("");
    $("hero-total").textContent = money.format(meta.itemizedTotal);
    $("hero-years").textContent = `${meta.yearMin}–${meta.yearMax}`;
    $("hero-record-count").textContent = disbursementCount(meta.recordCount);
    $("method-inferred").textContent = meta.inferredAreaCount
      ? `${meta.inferredAreaCount} missing regions were inferred only where all classified records for the same trimmed organization name agreed.`
      : "All records have Local, Regional, or National/International classifications supplied by the source workbook.";
    renderHeroSpark();
    bindEvents();
    initializeMap();
    update();
  }

  function renderHeroSpark() {
    const totals = new Map();
    records.forEach(record => totals.set(record.year, (totals.get(record.year) || 0) + record.amount));
    const maximum = Math.max(...totals.values());
    $("hero-spark").innerHTML = [...totals.entries()].sort((a, b) => a[0] - b[0]).map(([year, amount]) => `<span style="height:${Math.max(4, amount / maximum * 100)}%" title="${year}: ${money.format(amount)}"></span>`).join("");
  }

  function bindEvents() {
    $("year-from").addEventListener("change", event => {
      state.from = Number(event.target.value);
      if (state.from > state.to) {
        state.to = state.from;
        $("year-to").value = state.to;
      }
      refresh();
    });
    $("year-to").addEventListener("change", event => {
      state.to = Number(event.target.value);
      if (state.to < state.from) {
        state.from = state.to;
        $("year-from").value = state.from;
      }
      refresh();
    });
    $("country-filter").addEventListener("change", event => {
      state.country = event.target.value;
      refresh();
    });
    $("search-filter").addEventListener("input", event => {
      state.search = event.target.value.trim().toLocaleLowerCase();
      refresh();
    });
    $("region-buttons").addEventListener("click", event => {
      const button = event.target.closest("button[data-region]");
      if (!button) return;
      const area = button.dataset.region;
      if (state.regions.has(area)) state.regions.delete(area);
      else state.regions.add(area);
      button.setAttribute("aria-pressed", String(state.regions.has(area)));
      refresh();
    });
    document.querySelectorAll("[data-metric]").forEach(button => button.addEventListener("click", () => {
      state.metric = button.dataset.metric;
      document.querySelectorAll("[data-metric]").forEach(item => item.setAttribute("aria-pressed", String(item === button)));
      update();
    }));
    document.querySelectorAll("[data-time-view]").forEach(button => button.addEventListener("click", () => {
      state.timeView = button.dataset.timeView;
      document.querySelectorAll("[data-time-view]").forEach(item => item.setAttribute("aria-pressed", String(item === button)));
      renderTimeChart();
    }));
    $("reset-filters").addEventListener("click", resetFilters);
    $("read-more").addEventListener("click", () => {
      const expanded = $("read-more").getAttribute("aria-expanded") === "true";
      $("read-more").setAttribute("aria-expanded", String(!expanded));
      $("read-more").textContent = expanded ? "Read More" : "Read Less";
      $("mission-endowment-history").hidden = expanded;
    });
    $("time-chart").addEventListener("click", selectChartYear);
    $("time-chart").addEventListener("keydown", event => {
      if (event.key !== "Enter" && event.key !== " ") return;
      if (!event.target.closest("[data-year]")) return;
      event.preventDefault();
      selectChartYear(event);
    });
    $("region-chart").addEventListener("click", event => {
      const button = event.target.closest("button[data-only-region]");
      if (!button) return;
      state.regions = new Set([button.dataset.onlyRegion]);
      document.querySelectorAll("#region-buttons button").forEach(item => item.setAttribute("aria-pressed", String(item.dataset.region === button.dataset.onlyRegion)));
      refresh();
    });
    $("top-organizations-chart").addEventListener("click", openOrganizationFromEvent);
    $("organization-table-body").addEventListener("click", openOrganizationFromEvent);
    document.querySelectorAll("[data-org-sort]").forEach(button => button.addEventListener("click", () => {
      const key = button.dataset.orgSort;
      if (state.orgSort === key) state.orgDirection *= -1;
      else {
        state.orgSort = key;
        state.orgDirection = key === "organization" ? 1 : -1;
      }
      renderOrganizations();
    }));
    $("toggle-organizations").addEventListener("click", () => {
      state.showAllOrganizations = !state.showAllOrganizations;
      renderOrganizations();
    });
    document.querySelectorAll("[data-record-sort]").forEach(button => button.addEventListener("click", () => {
      const key = button.dataset.recordSort;
      if (state.recordSort === key) state.recordDirection *= -1;
      else {
        state.recordSort = key;
        state.recordDirection = -1;
      }
      state.page = 1;
      renderRecords();
    }));
    $("records-previous").addEventListener("click", () => {
      if (state.page > 1) {
        state.page -= 1;
        renderRecords();
      }
    });
    $("records-next").addEventListener("click", () => {
      state.page += 1;
      renderRecords();
    });
    $("download-csv").addEventListener("click", downloadCsv);
    $("dialog-close").addEventListener("click", () => $("organization-dialog").close());
    $("organization-dialog").addEventListener("click", event => {
      if (event.target === $("organization-dialog")) $("organization-dialog").close();
    });
  }

  function selectChartYear(event) {
    const target = event.target.closest("[data-year]");
    if (!target) return;
    state.from = Number(target.dataset.year);
    state.to = state.from;
    $("year-from").value = state.from;
    $("year-to").value = state.to;
    refresh();
    showToast(`Filtered to ${state.from}. Reset filters to restore all years.`);
  }

  function resetFilters() {
    state.from = meta.yearMin;
    state.to = meta.yearMax;
    state.regions = new Set(areas);
    state.country = "";
    state.search = "";
    $("year-from").value = state.from;
    $("year-to").value = state.to;
    $("country-filter").value = "";
    $("search-filter").value = "";
    document.querySelectorAll("#region-buttons button").forEach(button => button.setAttribute("aria-pressed", "true"));
    refresh();
    showToast("All filters reset");
  }

  function refresh() {
    state.page = 1;
    state.showAllOrganizations = false;
    update();
  }

  function applyFilters() {
    return records.filter(record => {
      if (record.year < state.from || record.year > state.to) return false;
      if (!state.regions.has(record.area)) return false;
      if (state.country && record.country !== state.country) return false;
      if (state.search) {
        const haystack = [record.organization, record.action, record.country, record.state, record.city, record.year].filter(Boolean).join(" ").toLocaleLowerCase();
        if (!haystack.includes(state.search)) return false;
      }
      return true;
    });
  }

  function update() {
    filtered = applyFilters();
    const total = sum(filtered);
    const organizations = new Set(filtered.map(record => record.organization));
    const countries = new Set(filtered.map(record => record.country).filter(Boolean));
    const activeYears = new Set(filtered.map(record => record.year));
    $("metric-total").textContent = money.format(total);
    $("metric-total").title = exactMoney.format(total);
    $("metric-organizations").textContent = number.format(organizations.size);
    $("metric-grants").textContent = number.format(filtered.length);
    $("metric-average").textContent = activeYears.size ? `${money.format(total / activeYears.size)} average per active year` : "No active years";
    $("metric-countries").textContent = number.format(countries.size);
    $("filter-summary").textContent = `${number.format(filtered.length)} of ${meta.recordCount} records · ${money.format(total)} selected`;
    $("overview-context").textContent = state.from === state.to ? `Itemized records for ${state.from}` : `Itemized records for ${state.from}–${state.to}`;
    renderTimeChart();
    renderRegions();
    renderTopOrganizations();
    renderOrganizations();
    renderRecords();
    renderMap();
  }

  function renderTimeChart() {
    const svg = $("time-chart");
    const years = Array.from({ length: state.to - state.from + 1 }, (_, index) => state.from + index);
    const width = 1100;
    const height = 330;
    const margin = { top: 25, right: 20, bottom: 45, left: 64 };
    const innerWidth = width - margin.left - margin.right;
    const innerHeight = height - margin.top - margin.bottom;
    const annual = years.map(year => {
      const items = filtered.filter(record => record.year === year);
      const byArea = Object.fromEntries(areas.map(area => [area, sum(items.filter(record => record.area === area), state.metric)]));
      return { year, items, byArea, value: sum(items, state.metric) };
    });
    let cumulative = 0;
    const cumulativeValues = annual.map(item => {
      cumulative += item.value;
      return cumulative;
    });
    const maximum = Math.max(1, ...(state.timeView === "annual" ? annual.map(item => item.value) : cumulativeValues));
    const tickMaximum = niceMaximum(maximum);
    const x = index => margin.left + (years.length === 1 ? innerWidth / 2 : index * innerWidth / (years.length - 1));
    const y = value => margin.top + innerHeight - value / tickMaximum * innerHeight;
    let content = "";
    for (let index = 0; index <= 4; index += 1) {
      const value = tickMaximum * index / 4;
      const yy = y(value);
      content += `<line class="chart-grid" x1="${margin.left}" y1="${yy}" x2="${width - margin.right}" y2="${yy}"/><text class="chart-axis-label" x="${margin.left - 10}" y="${yy + 4}" text-anchor="end">${escapeHtml(compactValue(value))}</text>`;
    }
    if (state.timeView === "annual") {
      const band = innerWidth / Math.max(years.length, 1);
      const barWidth = Math.min(34, band * .68);
      annual.forEach((item, index) => {
        const center = margin.left + band * index + band / 2;
        let offset = 0;
        areas.forEach(area => {
          const value = item.byArea[area];
          if (!value) return;
          const barHeight = value / tickMaximum * innerHeight;
          const yy = margin.top + innerHeight - offset - barHeight;
          content += `<rect class="chart-bar" data-year="${item.year}" x="${center - barWidth / 2}" y="${yy}" width="${barWidth}" height="${Math.max(barHeight, .5)}" fill="${colors[area]}" tabindex="0" role="button" aria-label="Filter to ${item.year}: ${regionName(area)}, ${formatValue(value)}"><title>${item.year} · ${regionName(area)}: ${formatValue(value)}</title></rect>`;
          offset += barHeight;
        });
        content += `<text class="chart-axis-label" x="${center}" y="${height - 17}" text-anchor="middle">${item.year}</text>`;
      });
      $("time-chart-title").textContent = state.metric === "amount" ? "Annual distributions" : "Number of disbursements";
      $("time-chart-subtitle").textContent = "Select a bar to focus on one year";
      $("time-legend").innerHTML = areas.map(area => `<span><i style="background:${colors[area]}"></i>${regionName(area)}</span>`).join("");
      $("time-chart-description").textContent = annual.map(item => `${item.year}: ${formatValue(item.value)}`).join(". ");
    } else {
      const points = annual.map((item, index) => `${x(index)},${y(cumulativeValues[index])}`).join(" ");
      content += `<polyline class="chart-line" points="${points}"/>`;
      annual.forEach((item, index) => {
        content += `<circle class="chart-point" data-year="${item.year}" cx="${x(index)}" cy="${y(cumulativeValues[index])}" r="5" tabindex="0" role="button" aria-label="Filter to ${item.year}: cumulative ${formatValue(cumulativeValues[index])}"><title>${item.year} · Cumulative: ${formatValue(cumulativeValues[index])}</title></circle>`;
        if (years.length <= 12 || index % 2 === 0 || index === years.length - 1) content += `<text class="chart-axis-label" x="${x(index)}" y="${height - 17}" text-anchor="middle">${item.year}</text>`;
      });
      $("time-chart-title").textContent = state.metric === "amount" ? "Cumulative distributions" : "Number of disbursements";
      $("time-chart-subtitle").textContent = "Cumulative within the selected years and filters";
      $("time-legend").innerHTML = "";
      $("time-chart-description").textContent = annual.map((item, index) => `${item.year}: cumulative ${formatValue(cumulativeValues[index])}`).join(". ");
    }
    svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
    svg.innerHTML = content;
  }

  function niceMaximum(value) {
    const power = 10 ** Math.floor(Math.log10(value));
    return Math.ceil(value / power * 2) / 2 * power;
  }

  function renderRegions() {
    const total = Math.max(1, sum(filtered, state.metric));
    const groups = areas.map(area => {
      const items = filtered.filter(record => record.area === area);
      return { area, items, value: sum(items, state.metric) };
    });
    const maximum = Math.max(1, ...groups.map(group => group.value));
    $("region-chart").innerHTML = groups.map(group => `<div class="region-row"><button class="region-row-label" data-only-region="${group.area}" title="Show only ${regionName(group.area)}" style="border:0;background:none;padding:0;text-align:left;cursor:pointer"><i style="background:${colors[group.area]}"></i>${regionName(group.area).replace("/", "/<br>")}</button><div class="region-bar-track"><div class="region-bar-fill" style="width:${group.value / maximum * 100}%;background:${colors[group.area]}"></div></div><div class="region-values"><strong>${formatValue(group.value)}</strong><span>${(group.value / total * 100).toFixed(1)}%</span></div></div>`).join("");
  }

  function organizationGroups() {
    const groups = new Map();
    filtered.forEach(record => {
      if (!groups.has(record.organization)) groups.set(record.organization, []);
      groups.get(record.organization).push(record);
    });
    return [...groups.entries()].map(([organization, items]) => ({
      organization,
      items,
      amount: sum(items),
      count: items.length,
      years: [...new Set(items.map(record => record.year))].sort((a, b) => a - b),
      areas: [...new Set(items.map(record => record.area))]
    }));
  }

  function renderTopOrganizations() {
    const groups = organizationGroups().sort((a, b) => sum(b.items, state.metric) - sum(a.items, state.metric)).slice(0, 10);
    const maximum = Math.max(1, ...groups.map(group => sum(group.items, state.metric)));
    $("top-organizations-chart").innerHTML = groups.length ? groups.map(group => `<div class="horizontal-row"><div class="horizontal-label" title="${escapeHtml(group.organization)}"><button type="button" data-organization="${escapeHtml(group.organization)}">${escapeHtml(group.organization)}</button></div><div class="horizontal-track"><div class="horizontal-fill" style="width:${sum(group.items, state.metric) / maximum * 100}%"></div></div><span class="horizontal-value">${formatValue(sum(group.items, state.metric))}</span></div>`).join("") : '<p class="empty-cell">No organizations match these filters.</p>';
  }

  function renderOrganizations() {
    const groups = organizationGroups();
    groups.sort((a, b) => {
      let left = a[state.orgSort];
      let right = b[state.orgSort];
      if (state.orgSort === "years") {
        left = a.years[a.years.length - 1];
        right = b.years[b.years.length - 1];
      }
      if (typeof left === "string") return left.localeCompare(right) * state.orgDirection;
      return (left - right) * state.orgDirection;
    });
    const visible = state.showAllOrganizations ? groups : groups.slice(0, 10);
    $("organization-table-body").innerHTML = visible.length ? visible.map(group => `<tr><td><button class="org-button" type="button" data-organization="${escapeHtml(group.organization)}">${escapeHtml(group.organization)}</button></td><td>${group.areas.length === 1 ? areaPill(group.areas[0]) : '<span class="pill pill-multiple">Multiple</span>'}</td><td>${group.years[0]}${group.years.at(-1) !== group.years[0] ? `–${group.years.at(-1)}` : ""}</td><td>${group.count}</td><td class="amount">${money.format(group.amount)}</td></tr>`).join("") : '<tr><td colspan="5" class="empty-cell">No organizations match these filters.</td></tr>';
    $("toggle-organizations").hidden = groups.length <= 10;
    $("toggle-organizations").textContent = state.showAllOrganizations ? "Show top 10 organizations" : `Show all ${groups.length} organizations`;
  }

  function renderRecords() {
    const sorted = [...filtered].sort((a, b) => {
      const comparison = state.recordSort === "amount" ? a.amount - b.amount : a.year - b.year || a.organization.localeCompare(b.organization);
      return comparison * state.recordDirection;
    });
    const pages = Math.max(1, Math.ceil(sorted.length / state.pageSize));
    state.page = Math.min(state.page, pages);
    const start = (state.page - 1) * state.pageSize;
    const visible = sorted.slice(start, start + state.pageSize);
    $("record-table-body").innerHTML = visible.length ? visible.map(record => `<tr><td>${record.year}</td><td>${escapeHtml(record.organization)}</td><td>${escapeHtml(record.action || "Not recorded")}</td><td>${escapeHtml(locationName(record))}</td><td>${areaPill(record.area, record.areaInferred)}</td><td class="amount">${money.format(record.amount)}</td></tr>`).join("") : '<tr><td colspan="6" class="empty-cell">No disbursements match these filters.</td></tr>';
    $("record-range").textContent = sorted.length ? `Showing ${start + 1}–${Math.min(start + state.pageSize, sorted.length)} of ${sorted.length} records` : "No records to show";
    $("records-previous").disabled = state.page <= 1;
    $("records-next").disabled = state.page >= pages;
  }

  function openOrganizationFromEvent(event) {
    const button = event.target.closest("button[data-organization]");
    if (!button) return;
    const organization = button.dataset.organization;
    const items = filtered.filter(record => record.organization === organization).sort((a, b) => b.year - a.year);
    if (!items.length) return;
    $("dialog-title").textContent = organization;
    $("dialog-summary").innerHTML = `<span><strong>${items.length}</strong> ${items.length === 1 ? "disbursement" : "disbursements"}</span><span><strong>${money.format(sum(items))}</strong> total</span><span><strong>${Math.min(...items.map(record => record.year))}–${Math.max(...items.map(record => record.year))}</strong> years</span>`;
    $("dialog-table-body").innerHTML = items.map(record => `<tr><td>${record.year}</td><td>${escapeHtml(record.action || "Not recorded")}</td><td>${escapeHtml(locationName(record))}</td><td class="amount">${money.format(record.amount)}</td></tr>`).join("");
    $("organization-dialog").showModal();
  }

  function initializeMap() {
    if (!window.L) {
      $("map").hidden = true;
      $("map-fallback").hidden = false;
      return;
    }
    try {
      map = window.L.map("map", { scrollWheelZoom: false, worldCopyJump: true });
      window.L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
        maxZoom: 18,
        attribution: '&copy; <a href="https://www.openstreetmap.org/copyright" target="_blank" rel="noopener">OpenStreetMap</a> contributors'
      }).addTo(map);
      map.setView([28, 5], 2);
    } catch (error) {
      map = null;
      $("map").hidden = true;
      $("map-fallback").hidden = false;
    }
  }

  function mappedGroups() {
    const groups = new Map();
    filtered.filter(record => record.latitude !== null && record.longitude !== null).forEach(record => {
      const key = `${record.latitude},${record.longitude}`;
      if (!groups.has(key)) groups.set(key, { latitude: record.latitude, longitude: record.longitude, items: [] });
      groups.get(key).items.push(record);
    });
    return [...groups.values()];
  }

  function renderMap() {
    const groups = mappedGroups();
    const maximum = Math.max(1, ...groups.map(group => sum(group.items, state.metric)));
    const unmapped = filtered.filter(record => record.latitude === null);
    $("map-count").textContent = `${groups.length} recorded locations`;
    $("unmapped-note").textContent = `${unmapped.length} selected record${unmapped.length === 1 ? "" : "s"} (${money.format(sum(unmapped))}) have no coordinates.`;
    $("map-table-body").innerHTML = groups.length ? groups.sort((a, b) => sum(b.items) - sum(a.items)).map(group => `<tr><td>${escapeHtml([...new Set(group.items.map(record => record.organization))].join("; "))}</td><td>${escapeHtml(locationName(group.items[0]))}</td><td>${group.items.length}</td><td class="amount">${money.format(sum(group.items))}</td></tr>`).join("") : '<tr><td colspan="4" class="empty-cell">No mapped records match these filters.</td></tr>';
    if (!map) return;
    if (mapLayer) mapLayer.remove();
    mapLayer = window.L.layerGroup().addTo(map);
    groups.forEach(group => {
      const value = sum(group.items, state.metric);
      const organizations = [...new Set(group.items.map(record => record.organization))];
      const areaSet = new Set(group.items.map(record => record.area));
      const color = areaSet.size === 1 ? colors[[...areaSet][0]] : "#173b3a";
      const circle = window.L.circleMarker([group.latitude, group.longitude], {
        radius: 7 + Math.sqrt(value / maximum) * 22,
        color: "#ffffff",
        weight: 2,
        fillColor: color,
        fillOpacity: .78,
        opacity: .95
      });
      const lines = organizations.map(name => `<strong>${escapeHtml(name)}</strong>`).join("");
      circle.bindPopup(`<div class="map-tooltip">${lines}<span>${escapeHtml(locationName(group.items[0]))}</span><br>${disbursementCount(group.items.length)} · ${money.format(sum(group.items))}</div>`);
      circle.addTo(mapLayer);
    });
    if (groups.length) {
      const bounds = window.L.latLngBounds(groups.map(group => [group.latitude, group.longitude]));
      map.fitBounds(bounds, { padding: [35, 35], maxZoom: groups.length === 1 ? 9 : 5, animate: false });
    }
    setTimeout(() => map && map.invalidateSize(), 0);
  }

  function downloadCsv() {
    const headers = ["Year", "Organization", "Purpose", "Country", "State", "City", "Region", "Region inferred", "Amount", "Latitude", "Longitude", "Source row"];
    const rows = filtered.map(record => [record.year, record.organization, record.action || "", record.country || "", record.state || "", record.city || "", regionName(record.area), record.areaInferred ? "Yes" : "No", record.amount.toFixed(2), record.latitude ?? "", record.longitude ?? "", record.sourceRow]);
    const quote = value => `"${String(value).replace(/"/g, '""')}"`;
    const csv = "\ufeff" + [headers, ...rows].map(row => row.map(quote).join(",")).join("\r\n");
    const url = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
    const link = document.createElement("a");
    link.href = url;
    link.download = `mission-endowment-${state.from}-${state.to}.csv`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`${filtered.length} filtered records downloaded`);
  }

  initialize();
})();
