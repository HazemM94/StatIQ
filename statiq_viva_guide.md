# StatIQ — Viva Preparation Guide
> Deep-dive technical walkthrough grounded in the **real source code**

---

## 1. The Architecture — How the Three Files Work Together

### The Analogy
Think of your project like a restaurant:
- **`index.html`** is the **dining room** — the visible structure, tables, chairs (buttons, cards, canvases).
- **`style.css`** is the **interior design team** — colors, fonts, spacing, themes, animations.
- **`analysis.js`** is the entire **kitchen staff** — all the logic, calculations, and cooking (data processing).

### How They Are Linked (the actual HTML)
```html
<!-- In index.html <head>: -->
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<script src="https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js"></script>
<link rel="stylesheet" href="style.css">

<!-- At the bottom of <body>: -->
<script src="analysis.js"></script>
```

**Why is `analysis.js` at the bottom?** Because the browser reads HTML top-to-bottom. By placing the script at the bottom, we guarantee that all HTML elements (canvases, tables, buttons) already exist in the DOM before JavaScript tries to find them with `getElementById`. This is a deliberate, correct architectural decision.

### The Single-Page Application (SPA) Pattern
The entire app lives in **one HTML file**. All "pages" are `<div>` elements that are either shown or hidden using a CSS class `.active`. The `goPage()` function in `analysis.js` manages this:

```javascript
// From analysis.js — line 130
function goPage(pageId) {
  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  const targetPage = document.getElementById('pg-' + pageId);
  targetPage.classList.add('active');
  // ...also updates the topbar title from the PAGE_META dictionary
}
```

**Why SPA?** There is zero network latency between pages. No HTTP round-trip, no server. Clicking "Correlation Matrix" is instantaneous because the page already exists in memory.

### The Global State Object
All data lives in one central object called `appState` (line 24):
```javascript
const appState = {
  data:    null,   // the loaded dataset — array of row objects
  cols:    [],     // all column names
  nums:    [],     // numeric columns only
  cats:    [],     // categorical columns only
  rows:    0,
  module:  'none', // 'medical' | 'paleontology' | 'general'
  charts:  {}      // stores every Chart.js instance, keyed by canvas ID
};
```
This is the "source of truth." Every function reads from and writes to `appState`. This avoids messy global variables scattered across the file.

---

## 2. Data Ingestion — The Upload Pipeline

### The Analogy
Imagine you hand a foreign document to a translator. The translator first checks what **language** it's in (Excel or CSV?), then reads it with the correct tool, and finally hands back a clean English list you can work with. That's exactly what the file pipeline does.

### Step-by-Step Pipeline (with real code)

**Step 1 — File Detection** (`processFile`, line 870)

The user selects a file. The browser fires an event caught by `onFileChange`:
```javascript
function onFileChange(e) { processFile(e.target.files[0]); }
```
`processFile` reads the file **extension**:
```javascript
const ext = file.name.split('.').pop().toLowerCase(); // e.g. 'xlsx' or 'csv'
```

**Step 2a — CSV Path** (for `.csv`, `.tsv`, `.txt`)

The browser's built-in `FileReader` reads the file as a **text string**:
```javascript
reader.readAsText(file);
reader.onload = e => parseCSVText(e.target.result, file.name);
```
`parseCSVText` then:
1. Splits the text into lines on `\r?\n`
2. **Auto-detects the delimiter** — checks if the first line has a tab character; if yes, it's TSV, otherwise CSV
3. The first line becomes **column headers**
4. Every subsequent line becomes a **row object**:
```javascript
headers.forEach((header, i) => {
  const rawVal = vals[i] ?? '';
  // Smart type coercion: "145" → 145 (number), "Male" stays "Male" (string)
  row[header] = (rawVal !== '' && !isNaN(rawVal)) ? +rawVal : rawVal;
});
```

**Step 2b — Excel Path** (for `.xlsx`, `.xls`)

`FileReader` reads the file as a **binary ArrayBuffer** (not text):
```javascript
reader.readAsArrayBuffer(file);
reader.onload = e => {
  const rawBytes = new Uint8Array(e.target.result);       // raw binary
  const workbook = XLSX.read(rawBytes, { type: 'array' }); // SheetJS parses it
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]]; // first tab
  const jsonRows = XLSX.utils.sheet_to_json(firstSheet, { defval: '' }); // → array of objects
};
```
`sheet_to_json` converts: `{ "age": 45, "gender": "M", "bmi": 27.8 }` for every row.

**Step 3 — setDataset() — The Central Registry** (line 964)

Both paths converge at `setDataset()`. This function:
1. Stores the data in `appState.data`
2. Separates columns: `nums` (typeof === 'number') vs `cats` (typeof === 'string')
3. **Auto-detects the module** — scans column names for keywords:
```javascript
const medicalKeywords = ['patient','age','diagnosis','bmi','glucose','bp','clinical','symptom'];
const paleoKeywords   = ['fossil','depth','era','geological','taxon','stratum'];
// Counts how many keywords match the actual column names
const medicalMatches = medicalKeywords.filter(kw => colNamesLower.some(c => c.includes(kw))).length;
if (medicalMatches >= 2)    appState.module = 'medical';
else if (paleoMatches >= 2) appState.module = 'paleontology';
```
4. Calls `syncDashboard()` to update all UI counters (row count, completeness %, module tile)
5. Calls `buildAutoInsights()` to generate the auto-detected pattern messages
6. Navigates to the Home page

---

## 3. The Calculation Engine — The Math

### The Analogy
The `Stat` object is like a scientific calculator rolled into code. Each button on the calculator (mean, SD, etc.) is a method you can call.

### The Stat Object (line 261) — Written From Scratch

```javascript
const Stat = { ... }
```

**Mean** — Add all values, divide by count:
```javascript
mean(arr) {
  return arr.reduce((sum, val) => sum + val, 0) / arr.length;
}
```
`reduce` is a loop that accumulates a running total. Starting at 0, it adds each value.

**Standard Deviation** — Uses **Bessel's correction** (÷ by n-1, not n):
```javascript
variance(arr) {
  if (arr.length < 2) return 0;          // guard: can't compute with 1 value
  const m = Stat.mean(arr);
  return arr.reduce((sum, val) => sum + (val - m) ** 2, 0) / (arr.length - 1);
}
sd(arr) { return Math.sqrt(Stat.variance(arr)); }
```
Why n-1? Because we're working with a **sample**, not the entire population. n-1 (Bessel's correction) gives an **unbiased estimate** of the true population variance. This is exactly what SPSS uses.

**Min and Max** — Uses `reduce` instead of `Math.min(...arr)` spread operator:
```javascript
const min = values.reduce((a, b) => Math.min(a, b), values[0]);
const max = values.reduce((a, b) => Math.max(a, b), values[0]);
```
> **Why `reduce` and not `Math.min(...arr)`?** This is an important engineering decision. The spread operator `...` puts all array values on the **call stack**. For datasets with thousands of rows, this causes a **stack overflow** crash. `reduce` processes one value at a time in a loop — zero stack risk.

**Pearson Correlation** — The core formula (line 310):
```javascript
numerator += (xArr[i] - mx) * (yArr[i] - my);  // covariance numerator
sumSqX    += (xArr[i] - mx) ** 2;              // variance of X
sumSqY    += (yArr[i] - my) ** 2;              // variance of Y
return numerator / Math.sqrt(sumSqX * sumSqY);  // normalized = Pearson r
```

**Spearman Correlation** — A clever shortcut:
```javascript
spearman(xArr, yArr) {
  return Stat.pearson(computeRanks(xArr), computeRanks(yArr));
}
```
Spearman is just Pearson applied to the **ranks** of the values instead of the values themselves. `computeRanks([30, 10, 20])` returns `[3, 1, 2]`.

**How columns are extracted before calculations:**
```javascript
function getNumericValues(colName) {
  return appState.data
    .map(row => parseFloat(row[colName]))   // extract and parse
    .filter(v => !isNaN(v));               // drop nulls/missing
}
```
This function is called before EVERY statistical test.

---

## 4. Dynamic Rendering — Data to Charts

### The Analogy
Think of Chart.js as a professional painter. You give the painter a canvas (the `<canvas>` HTML element), a set of instructions (a config object with type, labels, and data), and they paint the chart. The `makeChart()` factory function manages this.

### The makeChart() Factory (line 190)
```javascript
function makeChart(canvasId, config) {
  // Step 1: Destroy the old chart on this canvas (if any)
  if (appState.charts[canvasId]) {
    appState.charts[canvasId].destroy();
  }
  // Step 2: Apply theme-aware colors (dark vs light mode)
  const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
  const gridColor = isDark ? 'rgba(255,255,255,0.04)' : 'rgba(0,0,0,0.05)';
  // Step 3: Deep-merge default options with chart-specific options
  config.options = deepMerge(defaultOptions, config.options);
  // Step 4: Create the Chart.js instance and store it
  appState.charts[canvasId] = new Chart(canvas, config);
}
```

**Why destroy first?** Chart.js throws a "Canvas already in use" error if you try to render on a canvas that already has a chart. Calling `.destroy()` cleans up properly before re-drawing.

### Data Flow: From Array to Chart

Example — the Home page histogram:
```javascript
function renderHomeHistogram() {
  const col    = document.getElementById('hvar-sel').value; // user picked "age"
  const values = getNumericValues(col);                     // [45, 67, 34, ...]
  const hist   = buildHistogram(values, 12);                // bins into 12 groups
  
  makeChart('ch-home', {
    type: 'bar',
    data: {
      labels:   hist.labels,   // ["20", "26.7", "33.3", ...]
      datasets: [{ data: hist.counts, backgroundColor: '#4d85ff80' }]
    }
  });
}
```

`buildHistogram` divides the value range into equal-width bins and counts how many data points fall in each:
```javascript
const binWidth = range / numBins;
data.forEach(v => {
  const binIdx = Math.min(Math.floor((v - minVal) / binWidth), numBins - 1);
  counts[binIdx]++;
});
```

### When a New File is Uploaded
`setDataset()` → `syncDashboard()` is called, which:
1. Updates the home page tile counters
2. Calls `renderSummaryCard()` which re-reads `appState.nums` and re-computes everything
3. When the user navigates to any analysis page, `goPage()` calls the appropriate `render*()` function freshly

Charts are **never manually updated** — they are always **destroyed and re-created** with fresh data. This is simpler and more reliable than trying to mutate an existing chart's dataset.

---

## 5. Specialized Modules — Medical vs Paleontology

### The Three-Layer Approach

**Layer 1 — CSS Theming** (`style.css`, lines 94–134)

When the mode button is clicked, JavaScript adds a class to the `<body>`:
```javascript
body.classList.add('mode-medical');  // OR
body.classList.add('mode-paleo');
```
These two CSS rules immediately override the accent color for the **entire app**:
```css
body.mode-medical { --accent: #4d85ff; }   /* blue */
body.mode-paleo   { --accent: #c8923a; }   /* earthy brown */
```
Since every component uses `var(--accent)`, the entire color scheme shifts instantly — buttons, active nav items, chart highlights, the brand logo shadow — everything. No JavaScript needed to touch individual elements.

**Layer 2 — Auto-Detection Logic** (`setDataset`, line 972)

The module is detected automatically on file upload using keyword scoring. If `demo_medical.csv` is uploaded (columns: `patient_id`, `age`, `bmi`, `glucose`, etc.), it matches 3+ medical keywords → `appState.module = 'medical'`.

**Layer 3 — Domain-Specific Rendering Functions**

`renderMedical()` and `renderPaleontology()` are completely separate functions with domain logic:

**Medical Module features:**
- Computes a **clinical risk score** for each patient:
  ```
  Score = [Age>65: +20] + [BMI≥30: +15] + [SBP≥140: +20] +
          [Glucose≥126: +20] + [Smoker: +15] + [Diabetic: +10] + [Cholesterol≥240: +10]
  ```
- Renders a **WHO BMI Classification table** (Underweight/Normal/Overweight/Obese)
- Age vs Systolic BP scatter plot — a known clinical correlation

**Paleontology Module features:**
- **Steno's Law of Superposition test** — runs a Spearman correlation between `depth_m` and `age_mya`. A strong positive ρ confirms the geological principle that deeper layers contain older fossils.
- Geological era distribution bar chart (ICS 2023 timescale)
- Taxon group doughnut chart using `PALETTE_PALEO` (earthy brown tones)

---

## 6. Performance & Why StatIQ is Fast

### Zero Latency — Client-Side Architecture

Traditional statistical software (SPSS, R Server, web apps) follow this pattern:
```
User clicks → HTTP request → Server processes → HTTP response → Page updates
[      200ms–2000ms round-trip delay              ]
```

StatIQ eliminates this entirely:
```
User clicks → JavaScript function runs → DOM updates
[    <5ms, no network at all           ]
```

**Why this works:** All computation happens inside the user's own browser, using their own CPU. The dataset is in `appState.data` in the browser's memory. Every calculation is a pure JavaScript function on a local array.

### Design Decisions That Improve Performance

| Decision | Why It's Faster |
|---|---|
| SPA — single HTML file | No page load between sections |
| `reduce()` for min/max instead of spread | No call stack overflow on large datasets |
| Chart destroy-and-recreate pattern | Clean memory — no accumulating chart objects |
| CDN libraries (Chart.js, SheetJS) | Browser caches them — loaded once, used forever |
| CSS `var()` tokens for theming | One class change on `<body>` re-themes everything instantly — no JS loop |
| All rendering is lazy (only on `goPage`) | Pages that aren't visited never compute |

---

## 7. Tough Professor Questions — With Smart Answers

---

### Q1: "Why did you use SheetJS instead of just allowing CSV uploads? What does SheetJS actually do that the browser can't?"

**Professional Answer:**

The browser's `FileReader` can read a file as plain text. That works perfectly for CSV because CSV **is** text. However, Excel files (`.xlsx`) are not text — they are **ZIP-compressed XML archives**. A `.xlsx` file is literally a renamed ZIP file containing multiple XML files describing cells, styles, and formulas.

`FileReader` reads it as a raw binary stream of bytes, which is unreadable as-is. SheetJS's `XLSX.read(rawBytes, { type: 'array' })` knows the Excel binary format. It unzips the file in memory, parses the XML structure, extracts cell values, handles merged cells, resolves number formats, and returns a clean JavaScript object. It also handles the older `.xls` format (binary BIFF8 format), which is completely different from `.xlsx`. Writing that from scratch would be thousands of lines of code.

---

### Q2: "You use Bessel's correction in your variance formula (dividing by n-1 instead of n). Why? What's the difference and why does it matter statistically?"

**Professional Answer:**

When we calculate variance from a **sample** (a subset of a larger population), dividing by `n` gives a result that is systematically too small — it **underestimates** the true population variance. This is called **bias**.

The reason is that a sample's values tend to cluster around their own sample mean, not the true population mean. The deviations `(x - x̄)²` are therefore slightly too small on average.

Dividing by `n-1` instead of `n` corrects for this bias and gives an **unbiased estimator** of the population variance. The correction was proven by Friedrich Bessel. This is the default in SPSS, R, Excel's `STDEV()` function, and my implementation. Dividing by `n` (biased) is only used when you have the **entire population**, not a sample.

---

### Q3: "In `renderMedical()`, you compute a risk score for every patient. How do you ensure that calculation doesn't break if a patient is missing a BMI value?"

**Professional Answer:**

Every statistical function first calls `getNumericValues(colName)`, which explicitly filters out nulls and NaN:
```javascript
.map(row => parseFloat(row[colName]))  // returns NaN if value is missing
.filter(v => !isNaN(v))                // removes NaN
```
For the risk score specifically, missing values default to 0 (no risk contribution). The risk score uses conditional checks like `(bmi >= 30 ? 15 : 0)`. If `bmi` is `NaN`, this comparison evaluates to `false`, so the patient gets 0 points for that factor — they're neither penalized nor given credit for a measurement we don't have. This is the clinically correct behavior: we don't assume a patient is obese just because the BMI wasn't recorded.

---

### Q4: "Your Steno's Law test uses Spearman correlation rather than Pearson. Why specifically Spearman for this geological analysis?"

**Professional Answer:**

Pearson correlation measures the **linear** relationship between two variables and assumes both variables are normally distributed. Geological data like fossil age and depth often have **non-normal, skewed distributions** — there can be exponential age distributions, outlier formations, and discontinuous strata.

Spearman correlation is **non-parametric** — it makes no assumption about the distribution of the data. Instead of correlating the actual values, it correlates their **ranks**. Age 520 Mya gets rank 1 (oldest), age 27.8 Mya gets rank 40. This makes it robust to extreme outliers (e.g., a single 500+ Mya Cambrian fossil) that would heavily distort a Pearson coefficient.

For confirming Steno's Law specifically — which states a **monotonic** ordering (deeper always older, not necessarily linearly older) — Spearman is the textbook-correct choice.

---

### Q5: "How does your page navigation work? If you click 'Correlation Matrix' and then go back to 'Home', are two separate pages loaded?"

**Professional Answer:**

No. There is only ever **one page load** — when the browser first opens `index.html`. After that, everything is in memory.

All 14 "pages" are `<div>` elements that exist in the DOM simultaneously. The CSS rule `.page { display: none }` hides all of them by default. The class `.page.active { display: block }` shows exactly one at a time.

The `goPage()` function:
1. Loops through all `.page` divs and removes `.active` from all of them
2. Adds `.active` to the target div
3. If `appState.data` exists, calls the appropriate `render*()` function for that page

Importantly, rendering is **lazy** — the Correlation Matrix is only computed when the user actually navigates to that page, not when the data is first loaded. This means navigating through the app is always instantaneous, and we never do unnecessary computation for pages the user didn't visit.

---

## Quick-Reference Cheat Sheet for the Viva

| They Ask About | Your Key Point |
|---|---|
| File Upload | FileReader + SheetJS → ArrayBuffer → JSON array → setDataset() |
| Mean/SD | `Stat` object, Bessel's correction (n-1), `reduce()` not spread |
| Charts | `makeChart()` factory, destroy-first pattern, `appState.charts{}` registry |
| Module Switch | CSS `body.mode-medical` class → `var(--accent)` changes entire theme |
| Page Navigation | SPA pattern, `.active` CSS class toggle, lazy rendering in `goPage()` |
| Performance | Zero server, all client-side, CDN caching, lazy computation |
| Steno's Law | Spearman ρ (non-parametric, rank-based) for monotonic geological ordering |
| Bessel's correction | n-1 for unbiased sample variance estimate |
| Missing data | `getNumericValues()` using `isNaN()` filter before every calculation |
| Architecture | `appState` = single source of truth, 3-file separation of concerns |

---

*Good luck tomorrow! You built this — you understand it.* 🎯
