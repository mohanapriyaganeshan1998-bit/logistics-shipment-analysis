# logistics-shipment-analysis
Analysis of 50 India export shipments (Jan–Jun 2026). Built with Python, Excel, SQL and HTML/JavaScript to track on-time rates, delays and unpaid balances by month, route and product. Key findings: 48% on time, 96,400 USD outstanding, Pharma the largest balance.

## Project Description

This project analyses 50 export shipments from India to five international destinations between January and June 2026. The data covers planned and actual delivery dates, delay days, invoice and received amounts, and product types.

The analysis calculates on-time success rates, average delays, and balances outstanding by month, route, and product. It uses Python for cleaning and calculations, Excel for the data and review sheets, SQL for queries, and HTML/JavaScript for the interactive dashboard.

**Key findings:** 48% of shipments arrived on time, 96,400 USD remains unpaid, and Pharma has the largest outstanding balance. March had the lowest success rate at 30%.

**Files:**
- `shipment_full_analysis.xlsx`: the shipment data and summaries
- `queries.sql`: SQL queries for monthly, route, and product analysis
- `download.png` and `download (1).png`: monthly and product charts

## Charts

![Monthly charts](download.png)

![Product charts](download%20(1).png)

## Analysis Sections

### 1. Product Breakdown
This section shows, for each product, the number of shipments, the invoiced value, the amount received, and the balance still outstanding. It shows which goods bring in the most revenue and which carry the most unpaid value, so payment follow-up can be focused where it matters most.

### 2. Gross Value by Route
This section shows the total invoiced, received, and outstanding value for each export route, from origin country to destination country. It shows which destinations generate the most business and where payments are lagging.

### 3. Monthly Gross Trend
This section shows the invoiced and received value for each month. It shows whether shipping volume is growing or falling, and whether collections keep pace with billing from month to month.

### 4. Delay Analysis by Product
This section shows the average delay in days and the on-time rate for each product. It shows whether certain goods consistently arrive late, which helps identify where delivery planning needs attention.

<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>Logistics Shipment Dashboard</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
body { font-family: Arial, sans-serif; margin: 20px; background: #f7f9fc; color: #222; }
h1 { color: #1F4E78; }
h2 { color: #1F4E78; margin-top: 30px; }
table { border-collapse: collapse; width: 100%; background: white; margin-bottom: 10px; }
th, td { border: 1px solid #ccc; padding: 8px; text-align: center; font-size: 14px; }
th { background: #1F4E78; color: white; }
.note { color: #555; font-size: 14px; margin: 5px 0 10px 0; }
.chart-box { background: white; padding: 15px; margin: 15px 0; border-radius: 6px; }
.bar-row { display: flex; align-items: center; margin: 8px 0; font-size: 14px; }
.bar-label { width: 110px; text-align: right; padding-right: 10px; }
.bar-track { flex: 1; background: #e6ecf3; height: 22px; border-radius: 4px; overflow: hidden; }
.bar-fill { height: 100%; color: white; font-size: 12px; line-height: 22px; padding-left: 6px; white-space: nowrap; }
.legend { display: flex; flex-wrap: wrap; gap: 12px; margin-top: 10px; font-size: 14px; }
.legend span::before { content: ""; display: inline-block; width: 12px; height: 12px; margin-right: 5px; }
#status { color: #666; font-size: 14px; }
</style>
</head>
<body>
<h1>Logistics Shipment Dashboard</h1>
<p id="status">Loading shipment_full_analysis.xlsx...</p>

<h2>1. Product Breakdown</h2>
<p class="note"><b>What this means:</b> The product breakdown shows how much business each type of product brings in. For each product, it shows how many shipments were sent, how much was invoiced to the customer, how much has been paid, and how much is still owed.</p>
<table id="productBreakdown"></table>

<div class="chart-box">
<h3>Share of Invoiced Value by Product</h3>
<p class="note">Each bar is one product's share of the total invoiced amount. A longer bar means that product brings in more business.</p>
<div id="shareBars"></div>
</div>

<div class="chart-box">
<h3>Balance Still Owed by Product</h3>
<p class="note">Each bar shows the amount still unpaid for that product. A longer bar means more money to collect.</p>
<div id="balanceBars"></div>
</div>

<div class="chart-box">
<h3>Received versus Invoiced by Product</h3>
<p class="note">For each product, the dark bar is the amount invoiced and the green bar is the amount received.</p>
<div id="compareBars"></div>
</div>

<h2>2. Gross Value by Route</h2>
<p class="note">Total invoiced, received, and outstanding for each export route. Shows which destinations generate the most business and where payments lag.</p>
<table id="routeGross"></table>

<h2>3. Monthly Gross Trend</h2>
<p class="note">Invoiced and received value by month. Shows whether volume is growing and whether collections keep pace with billing.</p>
<table id="monthlyGross"></table>

<h2>4. Delay Analysis by Product</h2>
<p class="note">Average delay and on-time rate for each product. Shows whether certain goods consistently arrive late.</p>
<table id="productDelay"></table>

<script>
const COLORS = ["#1F4E78", "#C00000", "#70AD47", "#ED7D31", "#7030A0", "#2E75B6"];

function money(n) { return "$" + Math.round(n).toLocaleString(); }

function summarise(rows, key) {
const g = {};
rows.forEach(r => {
const k = r[key];
if (k === undefined || k === null || k === "") return;
g[k] = g[k] || { n: 0, ot: 0, inv: 0, rec: 0, bal: 0, delay: 0 };
g[k].n++;
g[k].ot += Number(r.On_Time);
g[k].inv += Number(r.Invoice_USD);
g[k].rec += Number(r.Received_USD);
g[k].bal += Number(r.Balance_USD);
g[k].delay += Number(r.Delay_Days);
});
return Object.keys(g).sort().map(k => ({
name: k, shipments: g[k].n, onTime: g[k].ot,
success: +(g[k].ot / g[k].n * 100).toFixed(1),
invoiced: g[k].inv, received: g[k].rec, balance: g[k].bal,
avgDelay: +(g[k].delay / g[k].n).toFixed(2)
}));
}

function table(id, headers, rows) {
const t = document.getElementById(id);
t.innerHTML = "";
const head = t.insertRow();
headers.forEach(h => { const th = document.createElement("th"); th.textContent = h; head.appendChild(th); });
rows.forEach(vals => {
const tr = t.insertRow();
vals.forEach(v => tr.insertCell().textContent = v);
});
}

// Draws horizontal bars inside a container. items = [{label, value, text}]
function drawBars(containerId, items, maxValue) {
const box = document.getElementById(containerId);
box.innerHTML = "";
items.forEach((it, i) => {
const row = document.createElement("div");
row.className = "bar-row";
const label = document.createElement("div");
label.className = "bar-label";
label.textContent = it.label;
const track = document.createElement("div");
track.className = "bar-track";
const fill = document.createElement("div");
fill.className = "bar-fill";
fill.style.width = Math.max(0, (it.value / maxValue) * 100) + "%";
fill.style.background = it.color || COLORS[i % COLORS.length];
fill.textContent = it.text || "";
track.appendChild(fill);
row.appendChild(label);
row.appendChild(track);
box.appendChild(row);
});
}

// Draws a pie chart on a canvas, with a legend listing each product's share
function drawPie(containerId, items) {
const box = document.getElementById(containerId);
box.innerHTML = "";
const total = items.reduce((s, it) => s + it.value, 0);
const canvas = document.createElement("canvas");
canvas.width = 300; canvas.height = 300;
box.appendChild(canvas);
const ctx = canvas.getContext("2d");
let start = -Math.PI / 2;
items.forEach((it, i) => {
const slice = (it.value / total) * Math.PI * 2;
ctx.beginPath();
ctx.moveTo(150, 150);
ctx.arc(150, 150, 140, start, start + slice);
ctx.closePath();
ctx.fillStyle = COLORS[i % COLORS.length];
ctx.fill();
start += slice;
});
const legend = document.createElement("div");
legend.className = "legend";
items.forEach((it, i) => {
const s = document.createElement("span");
s.style.color = "#222";
s.style.setProperty("--c", COLORS[i % COLORS.length]);
s.innerHTML = `<span style="display:inline-block;width:12px;height:12px;background:${COLORS[i % COLORS.length]};margin-right:5px"></span>${it.label}: ${((it.value / total) * 100).toFixed(1)}%`;
legend.appendChild(s);
});
box.appendChild(legend);
}

function build(buffer) {
const wb = XLSX.read(buffer, { type: "array" });
const rows = XLSX.utils.sheet_to_json(wb.Sheets["Shipments"]);

const products = summarise(rows, "Product");

table("productBreakdown",
["Product", "Shipments", "Invoiced", "Received", "Balance"],
products.map(p => [p.name, p.shipments, money(p.invoiced), money(p.received), money(p.balance)]));

const maxInv = Math.max(...products.map(p => p.invoiced));
const maxBal = Math.max(...products.map(p => p.balance));
const totalInv = products.reduce((s, p) => s + p.invoiced, 0);

drawPie("shareBars", products.map(p => ({ label: p.name, value: p.invoiced })));

drawBars("balanceBars",
products.map(p => ({ label: p.name, value: p.balance, text: money(p.balance) })),
maxBal);

const compare = [];
products.forEach(p => {
compare.push({ label: p.name + " (invoiced)", value: p.invoiced, text: money(p.invoiced), color: "#1F4E78" });
compare.push({ label: p.name + " (received)", value: p.received, text: money(p.received), color: "#70AD47" });
});
drawBars("compareBars", compare, maxInv);

const routes = summarise(rows.map(r => ({ ...r, Route: r.Origin_Country + " to " + r.Destination_Country })), "Route");
table("routeGross",
["Route", "Shipments", "Invoiced", "Received", "Balance"],
routes.map(r => [r.name, r.shipments, money(r.invoiced), money(r.received), money(r.balance)]));

const months = summarise(rows, "Month");
table("monthlyGross",
["Month", "Shipments", "Invoiced", "Received", "Balance"],
months.map(m => [m.name, m.shipments, money(m.invoiced), money(m.received), money(m.balance)]));

table("productDelay",
["Product", "Shipments", "On-Time %", "Avg Delay (days)"],
products.map(p => [p.name, p.shipments, p.success + "%", p.avgDelay]));

const totalRec = rows.reduce((s, r) => s + Number(r.Received_USD), 0);
document.getElementById("status").textContent =
"Loaded " + rows.length + " shipments. Invoiced: " + money(totalInv) +
", received: " + money(totalRec) + ", balance: " + money(totalInv - totalRec) + ".";
}

fetch("shipment_full_analysis.xlsx")
.then(r => { if (!r.ok) throw new Error(); return r.arrayBuffer(); })
.then(build)
.catch(() => {
document.getElementById("status").textContent =
"Could not load shipment_full_analysis.xlsx. Check that it is in the same folder as this page.";
});
</script>
</body>
</html>

