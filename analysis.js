/*
 * analysis.js — StatIQ Core Logic
 * ---------------------------------
 * Written by: Rana Talaat
 * University Project — Statistical Analysis Platform
 *
 * This file handles everything from reading uploaded files, running
 * statistical tests, to rendering the charts and module-specific views.
 *
 * Libraries used:
 *   - SheetJS (xlsx) for parsing Excel files in the browser
 *   - Chart.js v4 for all visualisations
 *
 * Note: I wrote the stats engine from scratch rather than importing a
 * library, because I wanted to understand each formula properly and
 * adapt the output format to match what SPSS shows.
 */

/* ─────────────────────────────────────────────────────────────
   GLOBAL APPLICATION STATE
   Using a single object keeps everything in one place and makes
   it easy to pass data between functions without messy globals.
   ───────────────────────────────────────────────────────────── */
const appState = {
  data:     null,   // array of row objects (loaded dataset)
  cols:     [],     // all column names
  nums:     [],     // numeric column names
  cats:     [],     // categorical column names
  rows:     0,      // row count
  module:   'none', // 'medical' | 'paleontology' | 'general'
  name:     'No dataset',
  charts:   {},     // Chart.js instances, keyed by canvas id
  sortDir:  1       // used for toggling sort direction
};

// Color palettes for charts
// Medical/General — blue-based
const PALETTE_GENERAL = [
  '#4d85ff', '#22c97e', '#f0b429', '#9d7cf0',
  '#f0614c', '#19c5e4', '#fb923c', '#e879f9',
  '#4ade80', '#facc15', '#38bdf8', '#a78bfa'
];

// Paleontology — earthy tones (reds, browns, ochres)
const PALETTE_PALEO = [
  '#c8923a', '#8b5a2b', '#d4a96a', '#7a4f2d',
  '#e8c99a', '#5c3d1e', '#f0d9b5', '#a06830',
  '#6b4f3a', '#c4a882'
];


/* ─────────────────────────────────────────────────────────────
   THEME TOGGLE (Dark / Light)
   ───────────────────────────────────────────────────────────── */
function toggleTheme() {
  const htmlEl = document.documentElement;
  const newTheme = htmlEl.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
  htmlEl.setAttribute('data-theme', newTheme);
  document.getElementById('theme-label').textContent = newTheme === 'dark' ? '🌙' : '☀️';
  // Re-render charts so grid lines / tick colors update
  Object.values(appState.charts).forEach(chart => chart.update());
  showToast(newTheme === 'light' ? 'Light mode enabled' : 'Dark mode enabled', 'info');
}


/* ─────────────────────────────────────────────────────────────
   MODE TOGGLE — Medical vs Paleontology
   Applies a CSS class to body and loads the right sample if
   the user switches while no compatible dataset is loaded.
   ───────────────────────────────────────────────────────────── */
function setMode(mode) {
  const body = document.body;
  body.classList.remove('mode-medical', 'mode-paleo');
  document.querySelectorAll('.mode-btn').forEach(btn => {
    btn.classList.remove('active-medical', 'active-paleo');
  });

  const medBtn = document.getElementById('mode-btn-medical');
  const palBtn = document.getElementById('mode-btn-paleo');

  if (mode === 'medical') {
    body.classList.add('mode-medical');
    medBtn.classList.add('active-medical');
    // Load sample if no data, or if current data is for paleontology
    if (!appState.data || appState.module === 'paleontology') {
      loadSample('medical');
    } else {
      goPage('medical');
    }
  } else if (mode === 'paleo') {
    body.classList.add('mode-paleo');
    palBtn.classList.add('active-paleo');
    if (!appState.data || appState.module === 'medical') {
      loadSample('paleo');
    } else {
      goPage('paleontology');
    }
  }

  // Update existing chart colors to reflect theme accent
  Object.values(appState.charts).forEach(chart => {
    try { chart.update(); } catch (e) { /* chart may not exist yet */ }
  });
}


/* ─────────────────────────────────────────────────────────────
   PAGE NAVIGATION
   All "pages" are divs with class .page — we just toggle
   which one has .active and update the topbar title.
   ───────────────────────────────────────────────────────────── */
const PAGE_META = {
  home:         ['Home Dashboard',              'Statistical Analysis Platform'],
  dataview:     ['Data View',                   'Editable spreadsheet editor'],
  import:       ['Import / Enter Data',         'Upload file, paste CSV, or manual entry'],
  descriptive:  ['Frequencies & Descriptive',   'Summary stats for all variables'],
  crosstabs:    ['Crosstabs & Chi-Square',       'Cross-tabulation with significance tests'],
  compare:      ['Compare Means',               'T-tests for group comparisons'],
  anova:        ['One-Way ANOVA',               'Analysis of variance across groups'],
  nonparam:     ['Non-Parametric Tests',        'Mann-Whitney, Wilcoxon, Kruskal-Wallis'],
  regression:   ['Regression Analysis',         'Linear and multiple regression models'],
  correlation:  ['Correlation Matrix',          'Pearson, Spearman correlations'],
  factor:       ['Factor Analysis (PCA)',        'Principal Component Analysis'],
  medical:      ['Medical Analysis Module 🏥',  'Patient health metrics & clinical correlations'],
  paleontology: ['Paleontology Module 🦕 (الحفريات)', 'Fossil & geological era analysis'],
  charts:       ['Charts & Graphs',             'Custom visualisations'],
  report:       ['Export Report',               'Generate analysis report']
};

function goPage(pageId) {
  // Hide all pages and deactivate all nav items
  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(btn => btn.classList.remove('active'));

  const targetPage = document.getElementById('pg-' + pageId);
  if (!targetPage) return;

  targetPage.classList.add('active');

  // Highlight the correct sidebar nav item
  document.querySelectorAll('.nav-item').forEach(btn => {
    if (btn.getAttribute('onclick') === `goPage('${pageId}')`) {
      btn.classList.add('active');
    }
  });

  // Update topbar title and subtitle
  const meta = PAGE_META[pageId] || [pageId, ''];
  document.getElementById('tb-title').textContent = meta[0];
  document.getElementById('tb-sub').textContent   = meta[1];

  // Render page content if data is loaded
  if (appState.data) {
    if (pageId === 'descriptive')  renderDescriptive();
    if (pageId === 'correlation')  renderCorrelation();
    if (pageId === 'regression')   renderRegression();
    if (pageId === 'crosstabs')    renderCrosstabs();
    if (pageId === 'compare')      renderCompareMeans();
    if (pageId === 'anova')        renderAnova();
    if (pageId === 'nonparam')     renderNonParam();
    if (pageId === 'factor')       renderFactorAnalysis();
    if (pageId === 'medical')      renderMedical();
    if (pageId === 'paleontology') renderPaleontology();
    if (pageId === 'charts')       renderChartBuilder();
    if (pageId === 'dataview')     renderDataGrid();
  }
}


/* ─────────────────────────────────────────────────────────────
   TOAST NOTIFICATION
   ───────────────────────────────────────────────────────────── */
function showToast(message, type = 'ok', duration = 3200) {
  const container = document.getElementById('toast-container');
  const toast = document.createElement('div');
  const icons = { ok: '✓', err: '✕', info: 'ℹ' };
  toast.className = `toast toast-${type}`;
  toast.innerHTML = `<span class="toast-ico">${icons[type] || 'ℹ'}</span><span>${message}</span>`;
  container.appendChild(toast);
  setTimeout(() => toast.style.opacity = '0', duration - 300);
  setTimeout(() => toast.remove(), duration);
}


/* ─────────────────────────────────────────────────────────────
   CHART FACTORY
   Wraps Chart.js to auto-apply theme colors and destroy any
   existing chart on the same canvas before creating a new one.
   ───────────────────────────────────────────────────────────── */
function makeChart(canvasId, config) {
  // Destroy old chart if it exists to prevent "Canvas already in use" error
  if (appState.charts[canvasId]) {
    appState.charts[canvasId].destroy();
    delete appState.charts[canvasId];
  }
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;

  const isDark   = document.documentElement.getAttribute('data-theme') === 'dark';
  const gridColor   = isDark ? 'rgba(255,255,255,0.04)' : 'rgba(0,0,0,0.05)';
  const tickColor   = isDark ? '#4e5568' : '#8b93ad';
  const legendColor = isDark ? '#9ba3b8' : '#4a5270';

  // Default axis/legend styles — individual chart configs merge into these
  const defaultOptions = {
    plugins: {
      legend: {
        labels: {
          color:    legendColor,
          font:     { family: 'IBM Plex Mono', size: 10.5 },
          boxWidth: 10,
          padding:  10
        }
      }
    },
    scales: {
      x: {
        ticks:  { color: tickColor, font: { family: 'IBM Plex Mono', size: 9.5 }, maxRotation: 35 },
        grid:   { color: gridColor },
        border: { color: 'transparent' }
      },
      y: {
        ticks:  { color: tickColor, font: { family: 'IBM Plex Mono', size: 9.5 } },
        grid:   { color: gridColor },
        border: { color: 'transparent' }
      }
    }
  };

  if (config.options) {
    config.options = deepMerge(defaultOptions, config.options);
  } else {
    config.options = defaultOptions;
  }

  appState.charts[canvasId] = new Chart(canvas, config);
  return appState.charts[canvasId];
}

// Deep merge helper — needed to combine nested chart option objects
function deepMerge(target, source) {
  const output = { ...target };
  for (const key in source) {
    const val = source[key];
    if (val && typeof val === 'object' && !Array.isArray(val)) {
      output[key] = deepMerge(target[key] || {}, val);
    } else {
      output[key] = val;
    }
  }
  return output;
}


/* ─────────────────────────────────────────────────────────────
   STATISTICS ENGINE
   All formulas implemented from scratch. References:
   - Field, A. (2018). Discovering Statistics Using IBM SPSS Statistics
   - Zar, J.H. (2010). Biostatistical Analysis, 5th ed.
   ───────────────────────────────────────────────────────────── */
const Stat = {

  mean(arr) {
    if (!arr.length) return 0;
    return arr.reduce((sum, val) => sum + val, 0) / arr.length;
  },

  median(arr) {
    const sorted = [...arr].sort((a, b) => a - b);
    const mid = Math.floor(sorted.length / 2);
    // For even-length arrays, average the two middle values
    return sorted.length % 2 === 0
      ? (sorted[mid - 1] + sorted[mid]) / 2
      : sorted[mid];
  },

  // Using Bessel's correction (n-1) for sample variance
  variance(arr) {
    if (arr.length < 2) return 0; // can't compute variance with 1 value
    const m = Stat.mean(arr);
    return arr.reduce((sum, val) => sum + (val - m) ** 2, 0) / (arr.length - 1);
  },

  sd(arr) {
    return Math.sqrt(Stat.variance(arr));
  },

  // Adjusted Fisher-Pearson skewness coefficient
  skewness(arr) {
    const n = arr.length;
    const m = Stat.mean(arr);
    const s = Stat.sd(arr);
    if (!s || n < 3) return 0;
    return (n / ((n - 1) * (n - 2))) *
      arr.reduce((sum, val) => sum + ((val - m) / s) ** 3, 0);
  },

  // Excess kurtosis (normal distribution = 0)
  kurtosis(arr) {
    const n = arr.length;
    const m = Stat.mean(arr);
    const s = Stat.sd(arr);
    if (!s || n < 4) return 0;
    const k = arr.reduce((sum, val) => sum + ((val - m) / s) ** 4, 0);
    return ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * k
           - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
  },

  // Pearson product-moment correlation
  pearson(xArr, yArr) {
    const mx = Stat.mean(xArr);
    const my = Stat.mean(yArr);
    let numerator = 0, sumSqX = 0, sumSqY = 0;
    for (let i = 0; i < xArr.length; i++) {
      numerator += (xArr[i] - mx) * (yArr[i] - my);
      sumSqX    += (xArr[i] - mx) ** 2;
      sumSqY    += (yArr[i] - my) ** 2;
    }
    return (sumSqX && sumSqY) ? numerator / Math.sqrt(sumSqX * sumSqY) : 0;
  },

  // Spearman rank correlation — just Pearson on the ranks
  spearman(xArr, yArr) {
    return Stat.pearson(computeRanks(xArr), computeRanks(yArr));
  },

  // Simple linear regression — returns slope, intercept, R², etc.
  linearRegression(xArr, yArr) {
    const n  = xArr.length;
    const mx = Stat.mean(xArr);
    const my = Stat.mean(yArr);

    let sumXY = 0, sumXX = 0;
    for (let i = 0; i < n; i++) {
      sumXY += (xArr[i] - mx) * (yArr[i] - my);
      sumXX += (xArr[i] - mx) ** 2;
    }

    const slope     = sumXX ? sumXY / sumXX : 0;
    const intercept = my - slope * mx;
    const predicted = xArr.map(x => slope * x + intercept);

    // Residual sum of squares and total sum of squares
    const ssr = yArr.reduce((s, v, i) => s + (v - predicted[i]) ** 2, 0);
    const sst = yArr.reduce((s, v) => s + (v - my) ** 2, 0);
    const r2  = sst ? 1 - ssr / sst : 0;

    const stdErrEst = Math.sqrt(ssr / Math.max(n - 2, 1));
    const stdErrSlope = sumXX ? stdErrEst / Math.sqrt(sumXX) : 0;
    const tStat = stdErrSlope ? slope / stdErrSlope : 0;

    return {
      slope,
      intercept,
      r2,
      predicted,
      stdErrEst,
      stdErrSlope,
      tStat,
      pValue:  2 * (1 - normalCDF(Math.abs(tStat))),
      adjR2:   1 - (1 - r2) * (n - 1) / Math.max(n - 2, 1)
    };
  },

  // Multiple regression via ordinary least squares (matrix form)
  multipleRegression(Y, Xvars) {
    const n = Y.length;
    const p = Xvars.length;

    // Build design matrix [1, x1, x2, ...]
    const X = Y.map((_, i) => [1, ...Xvars.map(col => col[i])]);

    // Matrix multiply helper
    function matMul(A, B) {
      return A.map(row =>
        B[0].map((_, j) => row.reduce((s, v, k) => s + v * B[k][j], 0))
      );
    }

    // Gaussian elimination matrix inverse
    function matInv(matrix) {
      const size = matrix.length;
      const A = matrix.map(r => [...r]);
      const I = Array.from({ length: size }, (_, i) =>
        Array.from({ length: size }, (_, j) => +(i === j))
      );
      for (let col = 0; col < size; col++) {
        // Partial pivoting
        let maxRow = col;
        for (let row = col + 1; row < size; row++) {
          if (Math.abs(A[row][col]) > Math.abs(A[maxRow][col])) maxRow = row;
        }
        [A[col], A[maxRow]] = [A[maxRow], A[col]];
        [I[col], I[maxRow]] = [I[maxRow], I[col]];

        const divisor = A[col][col];
        if (!divisor) continue; // singular matrix — skip

        for (let j = 0; j < size; j++) {
          A[col][j] /= divisor;
          I[col][j] /= divisor;
        }
        for (let row = 0; row < size; row++) {
          if (row === col) continue;
          const factor = A[row][col];
          for (let j = 0; j < size; j++) {
            A[row][j] -= factor * A[col][j];
            I[row][j] -= factor * I[col][j];
          }
        }
      }
      return I;
    }

    const Xt   = X[0].map((_, i) => X.map(row => row[i])); // transpose
    const beta = matMul(matMul(matInv(matMul(Xt, X)), Xt), Y.map(v => [v]))
                   .map(row => row[0]);

    const predicted = X.map(row => row.reduce((s, v, i) => s + v * beta[i], 0));
    const ssr = Y.reduce((s, v, i) => s + (v - predicted[i]) ** 2, 0);
    const sst = Y.reduce((s, v) => s + (v - Stat.mean(Y)) ** 2, 0);
    const r2  = sst ? 1 - ssr / sst : 0;

    return {
      beta,
      r2,
      adjR2: 1 - (1 - r2) * (n - 1) / Math.max(n - p - 1, 1),
      predicted
    };
  },

  // One-sample t-test
  tTest1(arr, mu = 0) {
    const n  = arr.length;
    const m  = Stat.mean(arr);
    const s  = Stat.sd(arr);
    const se = s / Math.sqrt(n);
    const t  = (m - mu) / (se || 1);
    return {
      t, df: n - 1, mean: m, sd: s, n, se,
      pValue:   2 * (1 - normalCDF(Math.abs(t))),
      cohensD:  (m - mu) / (s || 1)
    };
  },

  // Independent samples t-test (Welch's — doesn't assume equal variances)
  tTest2(arrA, arrB) {
    const na = arrA.length, nb = arrB.length;
    const ma = Stat.mean(arrA), mb = Stat.mean(arrB);
    const va = Stat.variance(arrA), vb = Stat.variance(arrB);
    const t  = (ma - mb) / Math.sqrt(va / na + vb / nb);
    // Welch-Satterthwaite degrees of freedom
    const df = ((va / na + vb / nb) ** 2) /
               ((va / na) ** 2 / (na - 1) + (vb / nb) ** 2 / (nb - 1));
    return {
      t, df: Math.floor(df), ma, mb,
      sa: Stat.sd(arrA), sb: Stat.sd(arrB),
      na, nb,
      pValue:   2 * (1 - normalCDF(Math.abs(t))),
      cohensD:  Math.abs(ma - mb) / Math.sqrt((va + vb) / 2)
    };
  },

  // Paired samples t-test — reduce to one-sample test on differences
  tTestPaired(arrA, arrB) {
    const diffs = arrA.map((v, i) => v - arrB[i]);
    return Stat.tTest1(diffs, 0);
  },

  // One-way ANOVA
  anova(groups) {
    const allValues = groups.flat();
    const N         = allValues.length;
    const k         = groups.length;
    const grandMean = Stat.mean(allValues);

    const ssBetween = groups.reduce((s, g) =>
      s + g.length * (Stat.mean(g) - grandMean) ** 2, 0
    );
    const ssWithin = groups.reduce((s, g) =>
      s + g.reduce((t, v) => t + (v - Stat.mean(g)) ** 2, 0), 0
    );

    const dfBetween = k - 1;
    const dfWithin  = N - k;
    const msBetween = ssBetween / dfBetween;
    const msWithin  = ssWithin / dfWithin;
    const F         = msBetween / msWithin;

    return {
      F, dfBetween, dfWithin, msBetween, msWithin,
      ssBetween, ssWithin,
      etaSq:   ssBetween / (ssBetween + ssWithin),
      pValue:  1 - fDistribution(F, dfBetween, dfWithin)
    };
  },

  // Mann-Whitney U test (non-parametric alternative to independent t-test)
  mannWhitneyU(arrA, arrB) {
    const n1 = arrA.length, n2 = arrB.length;
    let u1 = 0, u2 = 0;
    for (const a of arrA) {
      for (const b of arrB) {
        if (a > b) u1++;
        else if (a < b) u2++;
      }
    }
    const U   = Math.min(u1, u2);
    const mu  = n1 * n2 / 2;
    const sig = Math.sqrt(n1 * n2 * (n1 + n2 + 1) / 12);
    const z   = (U - mu) / (sig || 1);
    return { U, u1, u2, n1, n2, z, pValue: 2 * (1 - normalCDF(Math.abs(z))) };
  },

  // Wilcoxon signed-rank test (non-parametric paired test)
  wilcoxon(arrA, arrB) {
    // Compute differences and remove zeros (tied pairs)
    const diffs = arrA.map((v, i) => v - arrB[i]).filter(d => d !== 0);
    const n = diffs.length;

    // Rank by absolute difference
    const ranked = diffs
      .map((v, i) => ({ v, i, absVal: Math.abs(v) }))
      .sort((a, b) => a.absVal - b.absVal);
    ranked.forEach((r, i) => r.rank = i + 1);

    const W   = ranked.filter(r => r.v > 0).reduce((s, r) => s + r.rank, 0);
    const mu  = n * (n + 1) / 4;
    const sig = Math.sqrt(n * (n + 1) * (2 * n + 1) / 24);
    const z   = (W - mu) / (sig || 1);
    return { W, n, z, pValue: 2 * (1 - normalCDF(Math.abs(z))) };
  },

  // Kruskal-Wallis H test (non-parametric ANOVA)
  kruskalWallis(groups) {
    const allRanked = groups.flatMap((g, gi) => g.map(v => ({ v, gi })));
    allRanked.sort((a, b) => a.v - b.v);
    allRanked.forEach((r, i) => r.rank = i + 1);

    const N = allRanked.length;
    const H = (12 / (N * (N + 1))) *
      groups.reduce((s, _, gi) => {
        const groupRanks = allRanked.filter(r => r.gi === gi);
        const rankMean   = groupRanks.reduce((t, r) => t + r.rank, 0) / groupRanks.length;
        return s + groupRanks.length * rankMean ** 2;
      }, 0) - 3 * (N + 1);

    const df = groups.length - 1;
    return { H, df, pValue: 1 - chiSquareCDF(H, df) };
  },

  // Chi-square goodness-of-fit test (tests if observed ~ uniform distribution)
  chiSquareGOF(arr) {
    const freqMap = {};
    arr.forEach(v => { freqMap[v] = (freqMap[v] || 0) + 1; });
    const n        = arr.length;
    const k        = Object.keys(freqMap).length;
    const expected = n / k; // uniform expected frequency
    const chi      = Object.values(freqMap)
                       .reduce((s, obs) => s + (obs - expected) ** 2 / expected, 0);
    return { chi, df: k - 1, freq: freqMap, expected, pValue: 1 - chiSquareCDF(chi, k - 1) };
  },

  // PCA via power iteration — extracts first 2 components
  // Reference: Golub & Van Loan (2013), Matrix Computations, §8.2
  pca(dataMatrix) {
    const numVars = dataMatrix[0].length;

    // Standardise variables (z-score) before computing correlation matrix
    const means = dataMatrix[0].map((_, j) => Stat.mean(dataMatrix.map(r => r[j])));
    const stds  = dataMatrix[0].map((_, j) => Stat.sd(dataMatrix.map(r => r[j])) || 1);
    const Z     = dataMatrix.map(row => row.map((v, j) => (v - means[j]) / stds[j]));

    // Compute correlation matrix
    const corrMatrix = Array.from({ length: numVars }, (_, i) =>
      Array.from({ length: numVars }, (_, j) =>
        Stat.pearson(Z.map(r => r[i]), Z.map(r => r[j]))
      )
    );

    // Power iteration to find dominant eigenvector
    function powerIterate(M, iterations = 300) {
      let v = Array.from({ length: M.length }, () => Math.random() - 0.5);
      for (let iter = 0; iter < iterations; iter++) {
        const Mv   = M.map(row => row.reduce((s, c, j) => s + c * v[j], 0));
        const norm = Math.sqrt(Mv.reduce((s, x) => s + x * x, 0));
        v = Mv.map(x => x / norm);
      }
      const eigenvalue = M.map(row => row.reduce((s, c, j) => s + c * v[j], 0))
                          .reduce((s, x, i) => s + x * v[i], 0);
      return { eigenvector: v, eigenvalue };
    }

    // Extract PC1
    const { eigenvector: ev1, eigenvalue: lam1 } = powerIterate(corrMatrix);

    // Deflate matrix then extract PC2
    const deflated = corrMatrix.map((row, i) =>
      row.map((c, j) => c - lam1 * ev1[i] * ev1[j])
    );
    const { eigenvector: ev2, eigenvalue: lam2 } = powerIterate(deflated);

    return {
      components:     [ev1, ev2],
      eigenvalues:    [lam1, lam2],
      varianceExplained: [lam1 / numVars * 100, lam2 / numVars * 100]
    };
  }
};


/* ─────────────────────────────────────────────────────────────
   DISTRIBUTION APPROXIMATIONS
   These let us compute p-values without lookup tables.
   ───────────────────────────────────────────────────────────── */

// Normal CDF — Abramowitz & Stegun approximation, error < 1.5e-7
function normalCDF(z) {
  const a = [.254829592, -.284496736, 1.421413741, -1.453152027, 1.061405429];
  const p = .3275911;
  const sign = z < 0 ? -1 : 1;
  z = Math.abs(z) / Math.sqrt(2);
  const t = 1 / (1 + p * z);
  const poly = ((((a[4] * t + a[3]) * t + a[2]) * t + a[1]) * t + a[0]) * t;
  return 0.5 * (1 + sign * (1 - poly * Math.exp(-z * z)));
}

// Chi-square CDF approximation
function chiSquareCDF(x, df) {
  // Use the regularised incomplete gamma function approximation
  let prob = 0;
  let term = Math.exp(-x / 2);
  if (df % 2 === 0) {
    let current = term;
    prob = current;
    for (let k = 1; k < df / 2; k++) {
      current *= x / (2 * k);
      prob    += current;
    }
  } else {
    prob = 2 * (1 - normalCDF(Math.sqrt(x)));
  }
  return Math.min(prob, 1);
}

// F-distribution CDF — via regularised incomplete beta function
function fDistribution(f, d1, d2) {
  const x = (d1 * f) / (d1 * f + d2);
  return incompleteBeta(x, d1 / 2, d2 / 2);
}

function incompleteBeta(x, a, b) {
  let sum = 0, term = 1;
  for (let n = 0; n < 200; n++) {
    term *= n
      ? x * (a + b + n - 1) / ((a + n) * n)
      : Math.pow(x, a) * Math.pow(1 - x, b) / a;
    sum += term;
    if (Math.abs(term) < 1e-12) break;
  }
  return Math.min(sum, 1);
}

// Compute ranks for an array (used by Spearman)
function computeRanks(arr) {
  const n   = arr.length;
  const idx = arr.map((v, i) => ({ v, i })).sort((a, b) => a.v - b.v);
  const ranks = new Array(n);
  idx.forEach((item, rankIndex) => { ranks[item.i] = rankIndex + 1; });
  return ranks;
}


/* ─────────────────────────────────────────────────────────────
   UTILITY HELPERS
   ───────────────────────────────────────────────────────────── */

// Format a number to d decimal places; returns '—' for NaN/null
function formatNum(val, d = 3) {
  if (typeof val !== 'number' || isNaN(val)) return '—';
  return +val.toFixed(d);
}

// Format p-value with significance stars (APA style)
function formatPValue(p) {
  if (p < 0.001) return '<0.001***';
  if (p < 0.01)  return formatNum(p, 3) + '**';
  if (p < 0.05)  return formatNum(p, 3) + '*';
  return formatNum(p, 3);
}

// Badge class based on significance
function sigBadgeClass(p) {
  if (p < 0.001) return 'bd-red';
  if (p < 0.01)  return 'bd-purple';
  if (p < 0.05)  return 'bd-blue';
  return 'bd-gray';
}

// Get all non-null numeric values for a column
function getNumericValues(colName) {
  return appState.data
    .map(row => {
      const val = parseFloat(row[colName]);
      return isNaN(val) ? null : val;
    })
    .filter(v => v !== null);
}

// Get non-empty string values for a column
function getCategoryValues(colName) {
  return appState.data
    .map(row => String(row[colName] || ''))
    .filter(v => v && v !== 'null' && v !== 'undefined');
}

// Build a histogram — returns labels and bin counts
// TODO: make bin count configurable from the UI (currently hardcoded to 12)
function buildHistogram(data, numBins = 12) {
  // Use reduce instead of spread to avoid stack overflow on large datasets
  const minVal = data.reduce((a, b) => Math.min(a, b), data[0]);
  const maxVal = data.reduce((a, b) => Math.max(a, b), data[0]);
  const range  = (maxVal - minVal) || 1;
  const binWidth = range / numBins;

  const edges  = Array.from({ length: numBins }, (_, i) => minVal + i * binWidth);
  const counts = new Array(numBins).fill(0);

  data.forEach(v => {
    // Edge case: max value goes into the last bin
    const binIdx = Math.min(Math.floor((v - minVal) / binWidth), numBins - 1);
    counts[binIdx]++;
  });

  return { labels: edges.map(e => formatNum(e, 1)), counts };
}

// Build a frequency table for a categorical or numeric column
function buildFrequencyTable(arr) {
  const freq = {};
  arr.forEach(v => { freq[v] = (freq[v] || 0) + 1; });
  const sorted = Object.entries(freq).sort((a, b) => b[1] - a[1]);
  const totalValid = sorted.reduce((s, [, n]) => s + n, 0);
  let cumCount = 0;
  return sorted.map(([value, n]) => {
    cumCount += n;
    return {
      val:      value,
      n,
      pct:      n / arr.length * 100,      // percent of ALL rows (including missing)
      validPct: n / totalValid * 100,       // percent of VALID rows only
      cumPct:   cumCount / totalValid * 100 // cumulative valid percent
    };
  });
}

// Check if page has data, show empty state if not
function requireData(gateId, bodyId) {
  if (!appState.data) {
    document.getElementById(gateId).innerHTML = `
      <div class="empty">
        <span class="empty-ico">📊</span>
        <div class="empty-title">No dataset loaded</div>
        <div class="empty-sub">Go to Import / Enter Data or choose a sample dataset</div>
        <div class="flex" style="justify-content:center;gap:10px">
          <button class="btn btn-primary" onclick="loadSample('medical')">⚕ Medical Sample</button>
          <button class="btn btn-paleo"   onclick="loadSample('paleo')">🦕 Paleontology Sample</button>
        </div>
      </div>`;
    document.getElementById(bodyId).style.display = 'none';
    return false;
  }
  document.getElementById(gateId).innerHTML = '';
  document.getElementById(bodyId).style.display = 'block';
  return true;
}

// Build a simple 2-column key-value results table
function buildResultTable(rows) {
  const bodyHtml = rows.map(([k, v]) =>
    `<tr><td>${k}</td><td class="mono">${v}</td></tr>`
  ).join('');
  return `<table class="tbl">
    <thead><tr><th>Parameter</th><th>Value</th></tr></thead>
    <tbody>${bodyHtml}</tbody>
  </table>`;
}

// Build a hypothesis test result card with significance verdict
function buildTestResultCard(rows, pValue, alpha, label = '') {
  const isSignificant = pValue < alpha;
  const verdictClass  = isSignificant ? 'ins-red' : 'ins-green';
  const verdictText   = isSignificant
    ? `Reject H₀ — Significant result${label ? ' (' + label + ')' : ''} at α = ${alpha}`
    : `Fail to reject H₀ — Not significant${label ? ' (' + label + ')' : ''} at α = ${alpha}`;
  const explanation = isSignificant
    ? `p = ${formatNum(pValue, 5)} < α (${alpha}) — statistically significant. Strong evidence against the null hypothesis.`
    : `p = ${formatNum(pValue, 5)} ≥ α (${alpha}) — result is not significant. Insufficient evidence to reject H₀.`;

  return `${buildResultTable(rows)}
    <div class="insight ${verdictClass} mt12">
      <div class="insight-title">${verdictText}</div>
      <div class="insight-body">${explanation}</div>
    </div>`;
}

function copyTableToClipboard(tableId) {
  const table = document.getElementById(tableId);
  if (!table) return;
  const rows = [...table.querySelectorAll('tr')]
    .map(row => [...row.querySelectorAll('th, td')].map(cell => cell.textContent).join('\t'));
  navigator.clipboard?.writeText(rows.join('\n'));
  showToast('Table copied to clipboard', 'ok');
}


/* ─────────────────────────────────────────────────────────────
   SUMMARY CARD (Home Dashboard)
   Shows Mean, Max, Min, SD for every numeric column.
   Simple but effective for first impressions.
   ───────────────────────────────────────────────────────────── */
function renderSummaryCard() {
  const tbody = document.getElementById('summary-card-body');
  if (!tbody) return;

  if (!appState.data || !appState.nums.length) {
    tbody.innerHTML = '<tr><td colspan="5" style="text-align:center;color:var(--text-muted);padding:20px">Load a dataset to see summary statistics</td></tr>';
    return;
  }

  tbody.innerHTML = appState.nums.map(colName => {
    const values = getNumericValues(colName);
    if (!values.length) return '';

    const mean = Stat.mean(values);
    const sd   = Stat.sd(values);
    // Using reduce here instead of Math.min/max spread to avoid stack overflow
    const min  = values.reduce((a, b) => Math.min(a, b), values[0]);
    const max  = values.reduce((a, b) => Math.max(a, b), values[0]);

    return `<tr>
      <td>${colName}</td>
      <td class="summary-stat-mean">${formatNum(mean, 3)}</td>
      <td class="summary-stat-max">${formatNum(max, 3)}</td>
      <td class="summary-stat-min">${formatNum(min, 3)}</td>
      <td class="summary-stat-sd">${formatNum(sd, 3)}</td>
    </tr>`;
  }).join('');
}


/* ─────────────────────────────────────────────────────────────
   FILE IMPORT — SheetJS for Excel, FileReader for CSV
   ───────────────────────────────────────────────────────────── */
function switchImportTab(tabId, clickedEl) {
  ['file', 'paste', 'manual', 'samples'].forEach(id => {
    document.getElementById('itab-' + id).style.display = 'none';
  });
  document.querySelectorAll('#pg-import .tab').forEach(btn => btn.classList.remove('on'));
  document.getElementById('itab-' + tabId).style.display = 'block';
  clickedEl.classList.add('on');
  if (tabId === 'manual') buildManualGrid();
}

function onDragOver(e)  { e.preventDefault(); document.getElementById('dz').classList.add('over'); }
function onDragLeave()  { document.getElementById('dz').classList.remove('over'); }
function onFileDrop(e)  { e.preventDefault(); onDragLeave(); const f = e.dataTransfer.files[0]; if (f) processFile(f); }
function onFileChange(e) { processFile(e.target.files[0]); }

function processFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  const supported = ['csv', 'tsv', 'txt', 'xlsx', 'xls'];

  if (!supported.includes(ext)) {
    showToast('Unsupported file type: .' + ext, 'err');
    return;
  }

  const statusEl = document.getElementById('file-status');
  statusEl.innerHTML = `<div class="insight ins-blue">Reading <strong>${file.name}</strong>…</div>`;

  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') {
    // Text-based formats — read as text string directly
    const reader = new FileReader();
    reader.onload = e => {
      try {
        parseCSVText(e.target.result, file.name);
        statusEl.innerHTML = '';
      } catch (err) {
        statusEl.innerHTML = `<div class="insight ins-red">Parse error: ${err.message}</div>`;
      }
    };
    reader.readAsText(file);

  } else {
    // Excel files — use SheetJS to convert to JSON
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const rawBytes   = new Uint8Array(e.target.result);
        const workbook   = XLSX.read(rawBytes, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonRows   = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });

        if (!jsonRows.length) throw new Error('No data found in the Excel file');

        // Coerce values: if it looks like a number, make it a number
        const coerced = jsonRows.map(row => {
          const cleanRow = {};
          for (const key in row) {
            const rawVal = row[key];
            const numVal = parseFloat(rawVal);
            cleanRow[key] = (rawVal !== '' && !isNaN(numVal)) ? numVal : String(rawVal);
          }
          return cleanRow;
        });

        setDataset(coerced, file.name.replace(/\.[^.]+$/, ''));
        statusEl.innerHTML = '';

      } catch (err) {
        statusEl.innerHTML = `<div class="insight ins-red">Excel parse error: ${err.message}</div>`;
        showToast('Excel parse error: ' + err.message, 'err');
      }
    };
    reader.onerror = () => {
      statusEl.innerHTML = `<div class="insight ins-red">Could not read file — try again</div>`;
    };
    reader.readAsArrayBuffer(file);
  }
}

function parseCSVText(text, fileName = 'dataset') {
  const lines = text.trim().split(/\r?\n/);
  // Auto-detect delimiter: tab vs comma
  const delimiter = lines[0].includes('\t') ? '\t' : ',';
  const headers   = lines[0].split(delimiter).map(h => h.trim().replace(/^"|"$/g, ''));

  const data = lines.slice(1)
    .filter(line => line.trim())
    .map(line => {
      const vals = line.split(delimiter).map(v => v.trim().replace(/^"|"$/g, ''));
      const row  = {};
      headers.forEach((header, i) => {
        const rawVal = vals[i] ?? '';
        row[header] = (rawVal !== '' && !isNaN(rawVal)) ? +rawVal : rawVal;
      });
      return row;
    });

  if (!data.length) throw new Error('No data rows found — check that the file has at least 2 rows');
  setDataset(data, fileName);
}

function parsePastedCSV() {
  try {
    parseCSVText(document.getElementById('paste-area').value, 'Pasted Data');
  } catch (err) {
    showToast(err.message, 'err');
  }
}

// Central function that initialises all state after loading new data
function setDataset(data, name = 'Dataset') {
  appState.data = data;
  appState.cols = Object.keys(data[0]);
  appState.nums = appState.cols.filter(c => typeof data[0][c] === 'number');
  appState.cats = appState.cols.filter(c => typeof data[0][c] === 'string');
  appState.rows = data.length;
  appState.name = name;

  // Auto-detect module type from column names
  const colNamesLower = appState.cols.map(c => c.toLowerCase());
  const medicalKeywords = ['patient', 'age', 'diagnosis', 'bmi', 'glucose', 'bp', 'clinical', 'symptom'];
  const paleoKeywords   = ['fossil', 'depth', 'era', 'geological', 'taxon', 'stratum', 'paleontology', 'layer'];

  const medicalMatches = medicalKeywords.filter(kw => colNamesLower.some(c => c.includes(kw))).length;
  const paleoMatches   = paleoKeywords.filter(kw => colNamesLower.some(c => c.includes(kw))).length;

  if (medicalMatches >= 2)     appState.module = 'medical';
  else if (paleoMatches >= 2)  appState.module = 'paleontology';
  else                         appState.module = 'general';

  syncDashboard();
  buildAutoInsights();
  showToast(`${name} loaded — ${appState.rows} rows, ${appState.cols.length} columns`, 'ok');
  goPage('home');
}


/* ─────────────────────────────────────────────────────────────
   MANUAL DATA ENTRY GRID
   ───────────────────────────────────────────────────────────── */
function buildManualGrid() {
  const numRows = Math.min(parseInt(document.getElementById('mr').value) || 10, 500);
  const numCols = Math.min(parseInt(document.getElementById('mc').value) || 6, 30);

  let html = `<thead><tr><th class="rn">#</th>`;
  for (let c = 0; c < numCols; c++) {
    html += `<th><input type="text" value="Variable_${c + 1}"></th>`;
  }
  html += `</tr></thead><tbody>`;

  for (let r = 0; r < numRows; r++) {
    html += `<tr><td class="rn">${r + 1}</td>`;
    for (let c = 0; c < numCols; c++) {
      html += `<td><input type="text" placeholder=""></td>`;
    }
    html += `</tr>`;
  }

  document.getElementById('manual-grid').innerHTML = html;
}

function importManualData() {
  const gridTable = document.querySelector('#manual-grid');
  if (!gridTable) { showToast('Build the grid first', 'err'); return; }

  const headers = [...gridTable.querySelectorAll('thead th input')]
    .map(inp => inp.value.trim() || ('Col_' + Math.random().toString(36).slice(2, 5)));

  const data = [...gridTable.querySelectorAll('tbody tr')]
    .map(row => {
      const cells = [...row.querySelectorAll('td input')];
      const rowObj = {};
      cells.forEach((cell, i) => {
        const raw = cell.value.trim();
        rowObj[headers[i]] = (raw !== '' && !isNaN(raw)) ? +raw : raw;
      });
      return rowObj;
    })
    .filter(row => Object.values(row).some(v => v !== '' && v !== null));

  if (!data.length) { showToast('No data entered', 'err'); return; }
  setDataset(data, 'Manual Entry');
}


/* ─────────────────────────────────────────────────────────────
   DATA GRID (SPREADSHEET VIEW)
   TODO: add pagination for very large datasets (>500 rows)
   ───────────────────────────────────────────────────────────── */
function renderDataGrid() {
  const gridEl = document.getElementById('data-grid');
  if (!appState.data) {
    gridEl.innerHTML = '<tr><td style="padding:40px;text-align:center;color:var(--text-muted)">No data loaded</td></tr>';
    return;
  }

  let html = `<thead><tr><th class="rn">#</th>`;
  appState.cols.forEach(col => { html += `<th>${col}</th>`; });
  html += `</tr></thead><tbody>`;

  appState.data.forEach((row, rowIdx) => {
    html += `<tr><td class="rn">${rowIdx + 1}</td>`;
    appState.cols.forEach(col => {
      const val = row[col] ?? '';
      html += `<td><input type="text" value="${val}"
        onchange="appState.data[${rowIdx}]['${col}'] = isNaN(this.value) || this.value === '' ? this.value : +this.value">
      </td>`;
    });
    html += `</tr>`;
  });

  gridEl.innerHTML = html + '</tbody>';
}

function sortDataByFirst() {
  const col = appState.nums[0] || appState.cols[0];
  appState.data.sort((a, b) => (a[col] - b[col]) * appState.sortDir);
  appState.sortDir *= -1;
  renderDataGrid();
}

function clearAllData() {
  if (!confirm('Clear all data?')) return;
  appState.data    = null;
  appState.cols    = [];
  appState.nums    = [];
  appState.cats    = [];
  appState.rows    = 0;
  appState.module  = 'none';
  appState.name    = 'No dataset';
  document.getElementById('ds-led').className  = 'ds-led';
  document.getElementById('ds-name').textContent = 'No dataset loaded';
  document.getElementById('ds-meta').textContent = 'Click to import data';
  document.getElementById('nb-rows').textContent = '—';
  document.getElementById('home-empty').style.display = 'block';
  document.getElementById('home-data').style.display  = 'none';
  goPage('import');
  showToast('Data cleared', 'info');
}


/* ─────────────────────────────────────────────────────────────
   DESCRIPTIVE STATISTICS PAGE
   ───────────────────────────────────────────────────────────── */
function renderDescriptive() {
  if (!requireData('desc-gate', 'desc-body')) return;

  // Calculate overall grand mean across all numeric columns
  const allNumericVals = appState.nums.flatMap(c => getNumericValues(c));
  const grandMean = Stat.mean(allNumericVals);

  document.getElementById('desc-tiles').innerHTML = `
    <div class="tile" style="--tile-c:var(--accent)">
      <div class="tile-ico">📊</div>
      <div class="tile-label">Numeric Variables</div>
      <div class="tile-val">${appState.nums.length}</div>
    </div>
    <div class="tile" style="--tile-c:var(--purple)">
      <div class="tile-ico">🗂</div>
      <div class="tile-label">Categorical Variables</div>
      <div class="tile-val">${appState.cats.length}</div>
    </div>
    <div class="tile" style="--tile-c:var(--green)">
      <div class="tile-ico">📐</div>
      <div class="tile-label">Grand Mean</div>
      <div class="tile-val" style="font-size:18px">${formatNum(grandMean, 3)}</div>
    </div>
    <div class="tile" style="--tile-c:var(--amber)">
      <div class="tile-ico">📏</div>
      <div class="tile-label">Total Observations</div>
      <div class="tile-val">${appState.rows}</div>
    </div>`;

  // Populate the column dropdowns
  document.getElementById('desc-sel').innerHTML  = appState.nums.map(c => `<option>${c}</option>`).join('');
  document.getElementById('freq-sel').innerHTML  = appState.cols.map(c => `<option>${c}</option>`).join('');

  updateDescriptiveChart();
  updateFrequencyTable();

  // Build the full summary table for all variables
  const numericRows = appState.nums.map(col => {
    const vals     = getNumericValues(col);
    const missing  = appState.data.filter(r => r[col] === null || r[col] === '' || r[col] === undefined).length;
    const minVal   = vals.reduce((a, b) => Math.min(a, b), vals[0]);
    const maxVal   = vals.reduce((a, b) => Math.max(a, b), vals[0]);
    return `<tr>
      <td>${col}</td>
      <td><span class="badge bd-blue">Numeric</span></td>
      <td>${vals.length}</td>
      <td class="mono">${formatNum(Stat.mean(vals), 4)}</td>
      <td class="mono">${formatNum(Stat.median(vals), 4)}</td>
      <td class="mono">${formatNum(Stat.sd(vals), 4)}</td>
      <td class="mono">${formatNum(Stat.variance(vals), 4)}</td>
      <td class="mono">${formatNum(minVal, 3)}</td>
      <td class="mono">${formatNum(maxVal, 3)}</td>
      <td class="mono">${formatNum(maxVal - minVal, 3)}</td>
      <td class="mono">${formatNum(Stat.skewness(vals), 4)}</td>
      <td class="mono">${formatNum(Stat.kurtosis(vals), 4)}</td>
      <td class="mono">${formatNum(Stat.sd(vals) / Math.sqrt(vals.length), 4)}</td>
      <td>${missing || '0'}</td>
    </tr>`;
  });

  const catRows = appState.cats.map(col => {
    const vals    = getCategoryValues(col);
    const unique  = new Set(vals).size;
    const missing = appState.data.filter(r => !r[col]).length;
    return `<tr>
      <td>${col}</td>
      <td><span class="badge bd-purple">Categorical</span></td>
      <td>${vals.length}</td>
      <td colspan="9" style="color:var(--text-muted)">${unique} unique values</td>
      <td>${missing || '0'}</td>
    </tr>`;
  });

  document.getElementById('desc-all-body').innerHTML = numericRows.join('') + catRows.join('');
}

function updateDescriptiveChart() {
  const col = document.getElementById('desc-sel').value;
  if (!col) return;

  const vals = getNumericValues(col);
  const { labels, counts } = buildHistogram(vals);

  makeChart('ch-desc', {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        label:           col,
        data:            counts,
        backgroundColor: 'rgba(77,133,255,0.45)',
        borderColor:     '#4d85ff',
        borderWidth:     1,
        borderRadius:    4
      }]
    },
    options: { plugins: { legend: { display: false } } }
  });

  // Compute Q1, Q3, IQR for the stats table
  const sorted = [...vals].sort((a, b) => a - b);
  const q1     = sorted[Math.floor(vals.length * 0.25)];
  const q3     = sorted[Math.floor(vals.length * 0.75)];
  const se     = Stat.sd(vals) / Math.sqrt(vals.length);
  const minVal = vals.reduce((a, b) => Math.min(a, b), vals[0]);
  const maxVal = vals.reduce((a, b) => Math.max(a, b), vals[0]);

  document.getElementById('desc-stats-body').innerHTML = [
    ['N (valid)',                    vals.length],
    ['Mean',                         formatNum(Stat.mean(vals), 6)],
    ['Median',                       formatNum(Stat.median(vals), 6)],
    ['Std Deviation',                formatNum(Stat.sd(vals), 6)],
    ['Variance',                     formatNum(Stat.variance(vals), 6)],
    ['Std Error of Mean',            formatNum(se, 6)],
    ['95% CI Lower (large-n approx.)', formatNum(Stat.mean(vals) - 1.96 * se, 4)],
    ['95% CI Upper (large-n approx.)', formatNum(Stat.mean(vals) + 1.96 * se, 4)],
    ['Minimum',                      formatNum(minVal, 4)],
    ['Maximum',                      formatNum(maxVal, 4)],
    ['Range',                        formatNum(maxVal - minVal, 4)],
    ['25th Percentile (Q1)',         formatNum(q1, 4)],
    ['75th Percentile (Q3)',         formatNum(q3, 4)],
    ['IQR',                          formatNum(q3 - q1, 4)],
    ['Skewness',                     formatNum(Stat.skewness(vals), 6)],
    ['Excess Kurtosis',              formatNum(Stat.kurtosis(vals), 6)]
  ].map(([k, v]) => `<tr><td>${k}</td><td class="mono">${v}</td></tr>`).join('');
}

function updateFrequencyTable() {
  const col = document.getElementById('freq-sel').value;
  if (!col) return;

  const allVals   = appState.data.map(r => r[col]);
  const validVals = allVals.filter(v => v !== null && v !== '' && v !== undefined);
  const ft        = buildFrequencyTable(validVals);
  const missing   = allVals.length - validVals.length;

  document.getElementById('freq-body').innerHTML = ft.map(row =>
    `<tr>
      <td>${row.val}</td>
      <td class="mono">${row.n}</td>
      <td class="mono">${formatNum(row.pct, 2)}%</td>
      <td class="mono">${formatNum(row.validPct, 2)}%</td>
      <td class="mono">${formatNum(row.cumPct, 2)}%</td>
    </tr>`
  ).join('') + (missing > 0
    ? `<tr style="background:var(--amber-dim)">
        <td style="color:var(--amber)">Missing</td>
        <td class="mono">${missing}</td>
        <td class="mono">${formatNum(missing / allVals.length * 100, 2)}%</td>
        <td class="mono">—</td><td class="mono">—</td>
      </tr>`
    : '');
}


/* ─────────────────────────────────────────────────────────────
   CROSSTABS
   ───────────────────────────────────────────────────────────── */
function renderCrosstabs() {
  if (!requireData('ct-gate', 'ct-body')) return;
  document.getElementById('ct-row').innerHTML = appState.cols.map(c => `<option>${c}</option>`).join('');
  document.getElementById('ct-col').innerHTML = appState.cols.slice(1).map(c => `<option>${c}</option>`).join('');
}

function runCrosstabs() {
  const rowVar = document.getElementById('ct-row').value;
  const colVar = document.getElementById('ct-col').value;

  const rowVals = [...new Set(appState.data.map(r => r[rowVar]))];
  const colVals = [...new Set(appState.data.map(r => r[colVar]))];

  // Build contingency table
  const cellCounts = {};
  rowVals.forEach(rv => {
    cellCounts[rv] = {};
    colVals.forEach(cv => { cellCounts[rv][cv] = 0; });
  });
  appState.data.forEach(row => {
    if (cellCounts[row[rowVar]] && colVals.includes(row[colVar])) {
      cellCounts[row[rowVar]][row[colVar]]++;
    }
  });

  // Row and column marginals
  const rowTotals = {};
  rowVals.forEach(rv => { rowTotals[rv] = colVals.reduce((s, cv) => s + cellCounts[rv][cv], 0); });
  const colTotals = {};
  colVals.forEach(cv => { colTotals[cv] = rowVals.reduce((s, rv) => s + cellCounts[rv][cv], 0); });

  const N = appState.rows;
  let chi = 0;
  const df = (rowVals.length - 1) * (colVals.length - 1);

  rowVals.forEach(rv => {
    colVals.forEach(cv => {
      const expected = rowTotals[rv] * colTotals[cv] / N;
      if (expected > 0) chi += (cellCounts[rv][cv] - expected) ** 2 / expected;
    });
  });

  const pValue   = 1 - chiSquareCDF(chi, df);
  const cramersV = Math.sqrt(chi / (N * Math.min(rowVals.length - 1, colVals.length - 1)));

  const tableHtml = `
    <div class="card mb14">
      <div class="card-title mb12">Crosstabulation: <em>${rowVar}</em> × <em>${colVar}</em></div>
      <div class="tbl-wrap mb12">
        <table class="tbl">
          <thead><tr>
            <th>${rowVar} / ${colVar}</th>
            ${colVals.map(cv => `<th>${cv}</th>`).join('')}
            <th>Total</th>
          </tr></thead>
          <tbody>
            ${rowVals.map(rv => `
              <tr>
                <td>${rv}</td>
                ${colVals.map(cv => `<td class="mono">${cellCounts[rv][cv]}</td>`).join('')}
                <td class="mono"><strong>${rowTotals[rv]}</strong></td>
              </tr>`).join('')}
            <tr style="background:var(--bg-raised)">
              <td><strong>Total</strong></td>
              ${colVals.map(cv => `<td class="mono"><strong>${colTotals[cv]}</strong></td>`).join('')}
              <td class="mono"><strong>${N}</strong></td>
            </tr>
          </tbody>
        </table>
      </div>
      <div class="result-block">
        <h4>Chi-Square Test of Independence</h4>
        ${buildTestResultCard([
          ['χ² statistic',  formatNum(chi, 4)],
          ['df',            df],
          ['p-value',       formatPValue(pValue)],
          ['N',             N],
          ["Cramer's V",    formatNum(cramersV, 4)],
          ['Phi',           formatNum(Math.sqrt(chi / N), 4)]
        ], pValue, 0.05)}
      </div>
    </div>`;

  const out = document.getElementById('ct-out');
  out.innerHTML    = tableHtml;
  out.style.display = 'block';
}


/* ─────────────────────────────────────────────────────────────
   COMPARE MEANS — T-TESTS
   ───────────────────────────────────────────────────────────── */
function renderCompareMeans() {
  if (!requireData('cmp-gate', 'cmp-body')) return;
  ['t1-var', 't2-v1', 't2-v2', 'tp-v1', 'tp-v2'].forEach(id => {
    const sel = document.getElementById(id);
    if (sel) sel.innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  });
}

function switchTTestTab(id, el) {
  ['t1', 't2', 'tp'].forEach(t => document.getElementById('ct-' + t).style.display = 'none');
  document.querySelectorAll('#pg-compare .tab').forEach(btn => btn.classList.remove('on'));
  document.getElementById('ct-' + id).style.display = 'block';
  el.classList.add('on');
}

function runOneSampleTTest() {
  const col   = document.getElementById('t1-var').value;
  const mu    = +document.getElementById('t1-mu').value;
  const alpha = +document.getElementById('t1-a').value;
  const { t, df, mean: m, sd, n, se, pValue, cohensD } = Stat.tTest1(getNumericValues(col), mu);

  document.getElementById('t1-out').innerHTML = `
    <div class="card-title mb12">One-Sample T-Test: ${col}</div>
    ${buildTestResultCard([
      ['Variable',              col],
      ['Test Value (μ₀)',       mu],
      ['N',                     n],
      ['Sample Mean',           formatNum(m, 4)],
      ['Std Deviation',         formatNum(sd, 4)],
      ['Std Error of Mean',     formatNum(se, 4)],
      ['95% CI Lower',          formatNum(m - 1.96 * se, 4)],
      ['95% CI Upper',          formatNum(m + 1.96 * se, 4)],
      ['t statistic',           formatNum(t, 4)],
      ['Degrees of Freedom',    df],
      ['p-value (2-tailed)',    formatPValue(pValue)],
      ["Cohen's d",             formatNum(cohensD, 4)]
    ], pValue, alpha)}`;
}

function runIndependentTTest() {
  const col1  = document.getElementById('t2-v1').value;
  const col2  = document.getElementById('t2-v2').value;
  const alpha = +document.getElementById('t2-a').value;
  const { t, df, ma, mb, sa, sb, na, nb, pValue, cohensD } =
    Stat.tTest2(getNumericValues(col1), getNumericValues(col2));

  document.getElementById('t2-out').innerHTML = `
    <div class="card-title mb12">Independent Samples T-Test (Welch's)</div>
    ${buildTestResultCard([
      ['Variable 1',          col1],
      ['Variable 2',          col2],
      ['Mean 1',              formatNum(ma, 4)],
      ['Mean 2',              formatNum(mb, 4)],
      ['Mean Difference',     formatNum(ma - mb, 4)],
      ['SD 1',                formatNum(sa, 4)],
      ['SD 2',                formatNum(sb, 4)],
      ['n₁',                  na],
      ['n₂',                  nb],
      ['t statistic',         formatNum(t, 4)],
      ['df (Welch–Satterthwaite)', df],
      ['p-value (2-tailed)',  formatPValue(pValue)],
      ["Cohen's d",           formatNum(cohensD, 4)]
    ], pValue, alpha)}`;
}

function runPairedTTest() {
  const col1 = document.getElementById('tp-v1').value;
  const col2 = document.getElementById('tp-v2').value;
  const arr1 = getNumericValues(col1);
  const arr2 = getNumericValues(col2);
  const n    = Math.min(arr1.length, arr2.length);
  const { t, df, mean: m, sd, se, pValue } =
    Stat.tTestPaired(arr1.slice(0, n), arr2.slice(0, n));

  document.getElementById('tp-out').innerHTML = `
    <div class="card-title mb12">Paired Samples T-Test</div>
    ${buildTestResultCard([
      ['Variable 1 (Before)', col1],
      ['Variable 2 (After)',  col2],
      ['N pairs',             n],
      ['Mean Difference',     formatNum(m, 4)],
      ['SD of Differences',   formatNum(sd, 4)],
      ['SE',                  formatNum(se, 4)],
      ['t statistic',         formatNum(t, 4)],
      ['df',                  df],
      ['p-value (2-tailed)',  formatPValue(pValue)]
    ], pValue, 0.05)}`;
}


/* ─────────────────────────────────────────────────────────────
   ONE-WAY ANOVA
   ───────────────────────────────────────────────────────────── */
function renderAnova() {
  if (!requireData('anova-gate', 'anova-body')) return;
  document.getElementById('av-dep').innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  document.getElementById('av-fac').innerHTML = appState.cats.map(c => `<option>${c}</option>`).join('');
}

function runAnova() {
  const depVar  = document.getElementById('av-dep').value;
  const facVar  = document.getElementById('av-fac').value;

  // Build groups from the factor variable
  const groupMap = {};
  appState.data.forEach(row => {
    if (!groupMap[row[facVar]]) groupMap[row[facVar]] = [];
    groupMap[row[facVar]].push(+row[depVar] || 0);
  });

  const groupKeys = Object.keys(groupMap);
  const groups    = groupKeys.map(k => groupMap[k]);

  const { F, dfBetween, dfWithin, msBetween, msWithin,
          ssBetween, ssWithin, etaSq, pValue } = Stat.anova(groups);

  // Omega-squared — less biased effect size than eta-squared
  const omegaSq = (ssBetween - dfBetween * msWithin) / (ssBetween + ssWithin + msWithin);

  document.getElementById('anova-out').innerHTML = `
    <div class="card-title mb12">One-Way ANOVA: ${depVar} by ${facVar}</div>
    <table class="tbl mb12">
      <thead><tr><th>Source</th><th>SS</th><th>df</th><th>MS</th><th>F</th><th>p</th></tr></thead>
      <tbody>
        <tr>
          <td>Between groups</td>
          <td class="mono">${formatNum(ssBetween, 3)}</td>
          <td>${dfBetween}</td>
          <td class="mono">${formatNum(msBetween, 3)}</td>
          <td class="mono"><strong>${formatNum(F, 4)}</strong></td>
          <td class="mono"><span class="badge ${sigBadgeClass(pValue)}">${formatPValue(pValue)}</span></td>
        </tr>
        <tr>
          <td>Within groups (error)</td>
          <td class="mono">${formatNum(ssWithin, 3)}</td>
          <td>${dfWithin}</td>
          <td class="mono">${formatNum(msWithin, 3)}</td>
          <td colspan="2"></td>
        </tr>
        <tr style="background:var(--bg-raised)">
          <td><strong>Total</strong></td>
          <td class="mono">${formatNum(ssBetween + ssWithin, 3)}</td>
          <td>${dfBetween + dfWithin}</td>
          <td colspan="3"></td>
        </tr>
      </tbody>
    </table>
    <div class="result-block">
      <h4>Effect Size & Group Means</h4>
      ${buildResultTable([
        ['η² (Eta-squared)',   formatNum(etaSq, 4)],
        ['ω² (Omega-squared)', formatNum(omegaSq, 4)],
        ['k (Groups)',         groupKeys.length],
        ['Group Means',        groupKeys.map((k, i) => `${k}: ${formatNum(Stat.mean(groups[i]), 2)}`).join(' | ')]
      ])}
    </div>
    <div class="insight ${pValue < 0.05 ? 'ins-red' : 'ins-green'} mt12">
      <div class="insight-title">
        ${pValue < 0.05 ? 'Significant group differences found' : 'No significant group differences'}
      </div>
      <div class="insight-body">
        F(${dfBetween}, ${dfWithin}) = ${formatNum(F, 3)}, p = ${formatNum(pValue, 5)}.
        ${pValue < 0.05
          ? 'Post-hoc tests (e.g. Tukey HSD) are recommended to identify which groups differ.'
          : 'Groups do not differ significantly on ' + depVar + '.'}
      </div>
    </div>`;

  document.getElementById('anova-chart-card').style.display = 'block';
  makeChart('ch-anova', {
    type: 'bar',
    data: {
      labels: groupKeys,
      datasets: [{
        label:           'Group Mean',
        data:            groupKeys.map((k, i) => formatNum(Stat.mean(groups[i]), 3)),
        backgroundColor: PALETTE_GENERAL.map(c => c + '80'),
        borderColor:     PALETTE_GENERAL,
        borderWidth:     1.5,
        borderRadius:    5
      }]
    },
    options: { plugins: { legend: { display: false } } }
  });
}


/* ─────────────────────────────────────────────────────────────
   NON-PARAMETRIC TESTS
   ───────────────────────────────────────────────────────────── */
function renderNonParam() {
  if (!requireData('np-gate', 'np-body')) return;
  ['mw-v1', 'mw-v2', 'wx-v1', 'wx-v2', 'kw-dep'].forEach(id => {
    const sel = document.getElementById(id);
    if (sel) sel.innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  });
  document.getElementById('chi-v').innerHTML  = appState.cols.map(c => `<option>${c}</option>`).join('');
  document.getElementById('kw-grp').innerHTML = appState.cats.map(c => `<option>${c}</option>`).join('');
}

function switchNonParamTab(id, el) {
  ['mw', 'wx', 'kw', 'chi'].forEach(t => document.getElementById('np-' + t).style.display = 'none');
  document.querySelectorAll('#pg-nonparam .tab').forEach(btn => btn.classList.remove('on'));
  document.getElementById('np-' + id).style.display = 'block';
  el.classList.add('on');
}

function runMannWhitneyTest() {
  const var1 = document.getElementById('mw-v1').value;
  const var2 = document.getElementById('mw-v2').value;
  const group1 = getNumericValues(var1);
  const group2 = getNumericValues(var2);
  const { U, u1, u2, n1, n2, z, pValue } = Stat.mannWhitneyU(group1, group2);

  document.getElementById('mw-out').innerHTML = `
    <div class="card-title mb12">Mann-Whitney U Test</div>
    ${buildTestResultCard([
      ['Variable 1', var1], ['Variable 2', var2],
      ['U statistic', U], ['U₁', u1], ['U₂', u2],
      ['n₁', n1], ['n₂', n2],
      ['z statistic', formatNum(z, 4)],
      ['p-value (2-tailed)', formatPValue(pValue)]
    ], pValue, 0.05)}`;
}

function runWilcoxonTest() {
  const var1 = document.getElementById('wx-v1').value;
  const var2 = document.getElementById('wx-v2').value;
  const arr1 = getNumericValues(var1);
  const arr2 = getNumericValues(var2);
  const n    = Math.min(arr1.length, arr2.length);
  const { W, n: np, z, pValue } = Stat.wilcoxon(arr1.slice(0, n), arr2.slice(0, n));

  document.getElementById('wx-out').innerHTML = `
    <div class="card-title mb12">Wilcoxon Signed-Rank Test</div>
    ${buildTestResultCard([
      ['Variable 1', var1], ['Variable 2', var2],
      ['W statistic', W], ['n (pairs)', np],
      ['z statistic', formatNum(z, 4)],
      ['p-value (2-tailed)', formatPValue(pValue)]
    ], pValue, 0.05)}`;
}

function runKruskalWallisTest() {
  const dep = document.getElementById('kw-dep').value;
  const grp = document.getElementById('kw-grp').value;

  const groupMap = {};
  appState.data.forEach(row => {
    if (!groupMap[row[grp]]) groupMap[row[grp]] = [];
    groupMap[row[grp]].push(+row[dep] || 0);
  });

  const { H, df, pValue } = Stat.kruskalWallis(Object.values(groupMap));

  document.getElementById('kw-out').innerHTML = `
    <div class="card-title mb12">Kruskal-Wallis H Test</div>
    ${buildTestResultCard([
      ['Dependent variable', dep], ['Grouping variable', grp],
      ['H statistic', formatNum(H, 4)], ['df', df],
      ['k (Groups)', Object.keys(groupMap).length],
      ['p-value', formatPValue(pValue)]
    ], pValue, 0.05)}`;
}

function runChiSquareGOF() {
  const col  = document.getElementById('chi-v').value;
  const vals = appState.data.map(r => String(r[col] || '')).filter(v => v);
  const { chi, df, freq, expected, pValue } = Stat.chiSquareGOF(vals);

  const rows = Object.entries(freq).map(([k, obs]) => `
    <tr>
      <td>${k}</td>
      <td class="mono">${obs}</td>
      <td class="mono">${formatNum(expected, 1)}</td>
      <td class="mono">${formatNum((obs - expected) ** 2 / expected, 4)}</td>
    </tr>`).join('');

  document.getElementById('chi-out').innerHTML = `
    <div class="card-title mb12">Chi-Square Goodness-of-Fit: ${col}</div>
    <div class="tbl-wrap mb12">
      <table class="tbl">
        <thead><tr><th>Category</th><th>Observed</th><th>Expected</th><th>Contribution to χ²</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
    ${buildTestResultCard([
      ['χ² statistic', formatNum(chi, 4)],
      ['df', df], ['p-value', formatPValue(pValue)], ['N', vals.length]
    ], pValue, 0.05)}`;
}


/* ─────────────────────────────────────────────────────────────
   REGRESSION ANALYSIS
   ───────────────────────────────────────────────────────────── */
function renderRegression() {
  if (!requireData('reg-gate', 'reg-body')) return;
  ['sl-y', 'sl-x', 'mr-y'].forEach(id => {
    const sel = document.getElementById(id);
    if (sel) sel.innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  });
  const mrXSel = document.getElementById('mr-xs');
  if (mrXSel) mrXSel.innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  // Default to different X and Y variables
  if (appState.nums.length > 1) document.getElementById('sl-x').selectedIndex = 1;
}

function switchRegressionTab(id, el) {
  ['sl', 'mr'].forEach(t => document.getElementById('rt-' + t).style.display = 'none');
  document.querySelectorAll('#pg-regression .tab').forEach(btn => btn.classList.remove('on'));
  document.getElementById('rt-' + id).style.display = 'block';
  el.classList.add('on');
}

function runSimpleLinearRegression() {
  const yCol = document.getElementById('sl-y').value;
  const xCol = document.getElementById('sl-x').value;
  const xVals = getNumericValues(xCol);
  const yVals = getNumericValues(yCol);

  const { slope, intercept, r2, stdErrEst, stdErrSlope,
          tStat, pValue, adjR2 } = Stat.linearRegression(xVals, yVals);

  const r = Math.sqrt(r2) * (slope >= 0 ? 1 : -1);

  document.getElementById('slr-out').innerHTML = `
    <div class="card-title mb12">Linear Regression: ${yCol} ~ ${xCol}</div>
    <div class="result-block mb12">
      <h4>Model Summary</h4>
      ${buildResultTable([
        ['R',              formatNum(r, 6)],
        ['R²',             formatNum(r2, 6)],
        ['Adjusted R²',    formatNum(adjR2, 6)],
        ['Std Error of Estimate', formatNum(stdErrEst, 6)]
      ])}
    </div>
    <div class="result-block mb12">
      <h4>Coefficients</h4>
      <table class="tbl">
        <thead><tr><th>Term</th><th>B</th><th>Std Error</th><th>t</th><th>p</th></tr></thead>
        <tbody>
          <tr>
            <td>Constant (α)</td>
            <td class="mono">${formatNum(intercept, 6)}</td>
            <td class="mono">—</td><td class="mono">—</td><td class="mono">—</td>
          </tr>
          <tr>
            <td>${xCol} (β)</td>
            <td class="mono">${formatNum(slope, 6)}</td>
            <td class="mono">${formatNum(stdErrSlope, 6)}</td>
            <td class="mono">${formatNum(tStat, 4)}</td>
            <td class="mono"><span class="badge ${sigBadgeClass(pValue)}">${formatPValue(pValue)}</span></td>
          </tr>
        </tbody>
      </table>
    </div>
    <div class="insight ${r2 > .7 ? 'ins-green' : r2 > .4 ? 'ins-blue' : 'ins-amber'} mt12">
      <div class="insight-title">R² = ${formatNum(r2, 4)} — Model explains ${formatNum(r2 * 100, 2)}% of variance in ${yCol}</div>
      <div class="insight-body">ŷ = ${formatNum(slope, 4)} × ${xCol} + ${formatNum(intercept, 4)}. ${r2 > .7 ? 'Excellent fit.' : r2 > .4 ? 'Moderate fit.' : 'Weak fit — consider adding more predictors.'}</div>
    </div>`;

  document.getElementById('slr-eq').textContent = `ŷ = ${formatNum(slope, 4)}x + ${formatNum(intercept, 4)}`;
  document.getElementById('slr-chart-card').style.display = 'block';

  const sortedX = [...xVals].sort((a, b) => a - b);
  makeChart('ch-slr', {
    type: 'scatter',
    data: {
      datasets: [
        {
          label:           'Data points',
          data:            xVals.map((x, i) => ({ x, y: yVals[i] })),
          backgroundColor: 'rgba(77,133,255,0.35)',
          borderColor:     'rgba(77,133,255,0.7)',
          pointRadius: 4, pointHoverRadius: 7
        },
        {
          type:        'line',
          label:       'Regression line',
          data:        sortedX.map(x => ({ x, y: slope * x + intercept })),
          borderColor: '#f0614c',
          borderWidth: 2.5,
          pointRadius: 0,
          fill:        false,
          order:       0
        }
      ]
    },
    options: {
      scales: {
        x: { title: { display: true, text: xCol, color: 'var(--text-muted)', font: { size: 11 } } },
        y: { title: { display: true, text: yCol, color: 'var(--text-muted)', font: { size: 11 } } }
      }
    }
  });
}

function runMultipleRegression() {
  const yCol  = document.getElementById('mr-y').value;
  const xCols = [...document.getElementById('mr-xs').selectedOptions]
    .map(o => o.value)
    .filter(c => c !== yCol);

  if (!xCols.length) { showToast('Select at least one predictor variable', 'err'); return; }

  const Y  = getNumericValues(yCol);
  const Xs = xCols.map(c => getNumericValues(c));
  const n  = Math.min(Y.length, ...Xs.map(x => x.length));

  const { beta, r2, adjR2 } = Stat.multipleRegression(Y.slice(0, n), Xs.map(x => x.slice(0, n)));

  document.getElementById('mr-out').innerHTML = `
    <div class="card">
      <div class="card-title mb12">Multiple Regression: ${yCol} ~ ${xCols.join(' + ')}</div>
      <div class="result-block mb12">
        <h4>Model Summary</h4>
        ${buildResultTable([
          ['R²', formatNum(r2, 6)], ['Adjusted R²', formatNum(adjR2, 6)],
          ['Predictors', xCols.length], ['N', n]
        ])}
      </div>
      <div class="result-block">
        <h4>Coefficients (unstandardised)</h4>
        <table class="tbl">
          <thead><tr><th>Term</th><th>B</th></tr></thead>
          <tbody>
            <tr><td>Constant (α)</td><td class="mono">${formatNum(beta[0], 6)}</td></tr>
            ${xCols.map((c, i) => `<tr><td>${c} (β${i + 1})</td><td class="mono">${formatNum(beta[i + 1], 6)}</td></tr>`).join('')}
          </tbody>
        </table>
      </div>
      <div class="insight ${r2 > .7 ? 'ins-green' : r2 > .4 ? 'ins-blue' : 'ins-amber'} mt12">
        <div class="insight-title">R² = ${formatNum(r2, 4)} — ${formatNum(r2 * 100, 1)}% of variance in ${yCol} explained</div>
        <div class="insight-body">Adjusted R² = ${formatNum(adjR2, 4)}.</div>
      </div>
    </div>`;
}


/* ─────────────────────────────────────────────────────────────
   CORRELATION MATRIX
   ───────────────────────────────────────────────────────────── */
function renderCorrelation() {
  if (!requireData('corr-gate', 'corr-body')) return;

  const cols = appState.nums.slice(0, 8); // limit matrix to 8×8
  ['sc-x', 'sc-y'].forEach((id, i) => {
    const sel = document.getElementById(id);
    sel.innerHTML    = cols.map(c => `<option>${c}</option>`).join('');
    sel.selectedIndex = i % cols.length;
  });

  buildCorrelationMatrix();
  updateScatterPlot();
}

function buildCorrelationMatrix() {
  const method  = document.getElementById('corr-method').value;
  const cols    = appState.nums.slice(0, 8);
  const corrFn  = method === 'Spearman' ? Stat.spearman : Stat.pearson;

  // Compute full correlation matrix
  const matrix = cols.map(c1 => cols.map(c2 => corrFn(getNumericValues(c1), getNumericValues(c2))));

  // Render grid
  let gridHtml = `<div class="corr-grid">
    <div class="corr-row">
      <div style="width:88px"></div>
      ${cols.map(c => `<div class="corr-hdr">${c.slice(0, 6)}</div>`).join('')}
    </div>`;

  matrix.forEach((row, i) => {
    gridHtml += `<div class="corr-row"><div class="corr-lbl">${cols[i].slice(0, 11)}</div>`;
    row.forEach((r, j) => {
      const absR = Math.abs(r);
      const bg   = i === j
        ? 'var(--bg-raised)'
        : r > 0 ? `rgba(77,133,255,${absR * 0.75})` : `rgba(240,97,76,${absR * 0.75})`;
      const color = absR > 0.55 ? '#fff' : absR > 0.3 ? 'var(--text-body)' : 'var(--text-muted)';
      gridHtml += `<div class="corr-cell" style="background:${bg};color:${color}"
        title="${cols[i]} × ${cols[j]}: r = ${formatNum(r, 4)}">${formatNum(r, 2)}</div>`;
    });
    gridHtml += `</div>`;
  });
  document.getElementById('corr-matrix-wrap').innerHTML = gridHtml + '</div>';

  // Build ranked pairs list (only show correlations where |r| > 0.3)
  const pairs = [];
  for (let i = 0; i < cols.length; i++) {
    for (let j = i + 1; j < cols.length; j++) {
      if (Math.abs(matrix[i][j]) > 0.3) {
        pairs.push({ c1: cols[i], c2: cols[j], r: matrix[i][j] });
      }
    }
  }
  pairs.sort((a, b) => Math.abs(b.r) - Math.abs(a.r));

  document.getElementById('corr-pairs-body').innerHTML = pairs.slice(0, 10).map(pair => {
    const strength    = Math.abs(pair.r) > 0.7 ? 'Strong' : Math.abs(pair.r) > 0.4 ? 'Moderate' : 'Weak';
    const badgeClass  = Math.abs(pair.r) > 0.7 ? 'bd-blue' : Math.abs(pair.r) > 0.4 ? 'bd-purple' : 'bd-gray';
    const directionEl = pair.r > 0
      ? `<span style="color:var(--green)">↑ Positive</span>`
      : `<span style="color:var(--red)">↓ Negative</span>`;
    return `<tr>
      <td>${pair.c1}</td><td>${pair.c2}</td>
      <td class="mono">${formatNum(pair.r, 4)}</td>
      <td><span class="badge ${badgeClass}">${strength}</span></td>
      <td>${directionEl}</td>
    </tr>`;
  }).join('');
}

function updateScatterPlot() {
  const cx     = document.getElementById('sc-x').value;
  const cy     = document.getElementById('sc-y').value;
  if (!cx || !cy) return;

  const xVals  = getNumericValues(cx);
  const yVals  = getNumericValues(cy);
  const method = document.getElementById('corr-method').value;
  const r      = method === 'Spearman' ? Stat.spearman(xVals, yVals) : Stat.pearson(xVals, yVals);
  const label  = `${Math.abs(r) > 0.7 ? 'Strong' : Math.abs(r) > 0.4 ? 'Moderate' : 'Weak'} ${r > 0 ? 'positive' : 'negative'} correlation`;

  document.getElementById('sc-rval').textContent = `r = ${formatNum(r, 4)} (${method}) — ${label}`;

  makeChart('ch-scatter', {
    type: 'scatter',
    data: {
      datasets: [{
        label:           `${cx} vs ${cy}`,
        data:            xVals.map((x, i) => ({ x, y: yVals[i] })),
        backgroundColor: 'rgba(77,133,255,0.35)',
        borderColor:     'rgba(77,133,255,0.75)',
        pointRadius: 4, pointHoverRadius: 7
      }]
    },
    options: {
      scales: {
        x: { title: { display: true, text: cx, color: 'var(--text-muted)', font: { size: 11 } } },
        y: { title: { display: true, text: cy, color: 'var(--text-muted)', font: { size: 11 } } }
      }
    }
  });
}


/* ─────────────────────────────────────────────────────────────
   FACTOR ANALYSIS / PCA
   ───────────────────────────────────────────────────────────── */
function renderFactorAnalysis() {
  if (!requireData('fa-gate', 'fa-body')) return;
  document.getElementById('fa-vars').innerHTML = appState.nums.map(c => `<option selected>${c}</option>`).join('');
}

function runPCA() {
  const selectedCols = [...document.getElementById('fa-vars').selectedOptions].map(o => o.value);
  if (selectedCols.length < 2) { showToast('Select at least 2 variables', 'err'); return; }

  const dataMatrix = appState.data.map(row => selectedCols.map(c => +row[c] || 0));
  const { components, eigenvalues, varianceExplained } = Stat.pca(dataMatrix);

  const cumVar = varianceExplained[0] + varianceExplained[1];

  document.getElementById('fa-out').innerHTML = `
    <div class="card">
      <div class="card-title mb12">PCA — ${selectedCols.length} variables</div>
      <div class="result-block mb12">
        <h4>Variance Explained</h4>
        <table class="tbl">
          <thead><tr><th>Component</th><th>Eigenvalue</th><th>% Variance</th><th>Cumulative %</th></tr></thead>
          <tbody>
            <tr><td>PC1</td><td class="mono">${formatNum(eigenvalues[0], 4)}</td><td class="mono">${formatNum(varianceExplained[0], 2)}%</td><td class="mono">${formatNum(varianceExplained[0], 2)}%</td></tr>
            <tr><td>PC2</td><td class="mono">${formatNum(eigenvalues[1], 4)}</td><td class="mono">${formatNum(varianceExplained[1], 2)}%</td><td class="mono">${formatNum(cumVar, 2)}%</td></tr>
          </tbody>
        </table>
      </div>
      <div class="result-block">
        <h4>Component Loadings</h4>
        <table class="tbl">
          <thead><tr><th>Variable</th><th>PC1 Loading</th><th>PC2 Loading</th><th>Communality</th></tr></thead>
          <tbody>
            ${selectedCols.map((c, i) => `
              <tr>
                <td>${c}</td>
                <td class="mono">${formatNum(components[0][i], 4)}</td>
                <td class="mono">${formatNum(components[1][i], 4)}</td>
                <td class="mono">${formatNum(components[0][i] ** 2 + components[1][i] ** 2, 4)}</td>
              </tr>`).join('')}
          </tbody>
        </table>
      </div>
      <div class="insight ins-${cumVar > 60 ? 'green' : 'blue'} mt12">
        <div class="insight-title">PC1 + PC2 explain ${formatNum(cumVar, 1)}% of total variance</div>
        <div class="insight-body">${cumVar > 60 ? 'Good dimensionality reduction.' : 'Consider extracting more components for better coverage.'}</div>
      </div>
    </div>`;
}


/* ─────────────────────────────────────────────────────────────
   MEDICAL MODULE
   Blue theme — focused on patient risk and clinical metrics.
   Primary chart: Age vs Systolic Blood Pressure (established
   clinical relationship — Framingham Heart Study, 1948–)
   ───────────────────────────────────────────────────────────── */

/*
 * WHO BMI classification thresholds (kg/m²)
 * Source: WHO Technical Report Series 894 (2000)
 */
function classifyBMI(bmi) {
  if (bmi < 18.5) return { label: 'Underweight', cls: 'bd-amber' };
  if (bmi < 25.0) return { label: 'Normal',      cls: 'bd-green' };
  if (bmi < 30.0) return { label: 'Overweight',  cls: 'bd-amber' };
  return                  { label: 'Obese',       cls: 'bd-red'   };
}

function renderMedical() {
  const emptyState = `
    <div class="empty">
      <span class="empty-ico">🏥</span>
      <div class="empty-title">Load a medical dataset</div>
      <div class="empty-sub">The Medical module is optimised for patient datasets with clinical variables</div>
      <div class="flex" style="justify-content:center">
        <button class="btn btn-primary" onclick="loadSample('medical')">Load Medical Sample</button>
      </div>
    </div>`;

  if (!appState.data || appState.module !== 'medical') {
    document.getElementById('med-gate').innerHTML = emptyState;
    document.getElementById('med-body').style.display = 'none';
    return;
  }
  document.getElementById('med-gate').innerHTML = '';
  document.getElementById('med-body').style.display = 'block';

  const patients = appState.data;
  const riskScores = patients.map(r => +r.risk_score || 0);

  // Risk level counts
  const lowCount  = patients.filter(r => r.risk_level === 'low').length;
  const medCount  = patients.filter(r => r.risk_level === 'medium').length;
  const highCount = patients.filter(r => r.risk_level === 'high').length;
  const critCount = patients.filter(r => r.risk_level === 'critical').length;
  const smokers   = patients.filter(r => r.smoker === 1).length;
  const diabetics = patients.filter(r => r.diabetic === 1).length;

  document.getElementById('med-tiles').innerHTML = `
    <div class="tile" style="--tile-c:#4d85ff">
      <div class="tile-ico">👥</div>
      <div class="tile-label">Total Patients</div>
      <div class="tile-val">${patients.length}</div>
    </div>
    <div class="tile" style="--tile-c:#5b9bff">
      <div class="tile-ico">📊</div>
      <div class="tile-label">Mean Risk Score</div>
      <div class="tile-val">${formatNum(Stat.mean(riskScores), 1)}</div>
      <div class="tile-note">0–100 additive scale</div>
    </div>
    <div class="tile" style="--tile-c:var(--red)">
      <div class="tile-ico">🚨</div>
      <div class="tile-label">High / Critical Risk</div>
      <div class="tile-val">${highCount + critCount}<small> pts</small></div>
      <div class="tile-note neg">${formatNum((highCount + critCount) / patients.length * 100, 1)}% of cohort</div>
    </div>
    <div class="tile" style="--tile-c:#22c97e">
      <div class="tile-ico">✅</div>
      <div class="tile-label">Low Risk</div>
      <div class="tile-val">${lowCount}<small> pts</small></div>
      <div class="tile-note pos">${formatNum(lowCount / patients.length * 100, 1)}% of cohort</div>
    </div>`;

  /* PRIMARY CHART: Age vs Systolic BP */
  const ages = patients.map(r => +r.age || 0);
  const sbps = patients.map(r => +r.systolic_bp || 0);
  makeChart('ch-med-ageBP', {
    type: 'scatter',
    data: {
      datasets: [{
        label:           'Age vs Systolic BP',
        data:            ages.map((age, i) => ({ x: age, y: sbps[i] })),
        backgroundColor: 'rgba(77,133,255,0.45)',
        borderColor:     '#4d85ff',
        pointRadius: 4, pointHoverRadius: 7
      }]
    },
    options: {
      plugins: { legend: { display: true } },
      scales: {
        x: { title: { display: true, text: 'Age (years)', color: 'var(--text-muted)', font: { size: 11 } } },
        y: { title: { display: true, text: 'Systolic Blood Pressure (mmHg)', color: 'var(--text-muted)', font: { size: 11 } } }
      }
    }
  });

  /* Risk Level Bar Chart */
  makeChart('ch-med-risk', {
    type: 'bar',
    data: {
      labels: ['Low', 'Medium', 'High', 'Critical'],
      datasets: [{
        data:            [lowCount, medCount, highCount, critCount],
        backgroundColor: ['rgba(77,133,255,.5)', 'rgba(91,155,255,.5)', 'rgba(251,146,60,.5)', 'rgba(240,97,76,.5)'],
        borderColor:     ['#4d85ff', '#5b9bff', '#fb923c', '#f0614c'],
        borderWidth: 1.5, borderRadius: 5
      }]
    },
    options: { plugins: { legend: { display: false } } }
  });

  /* Risk Distribution Progress Bars */
  document.getElementById('med-bars').innerHTML = [
    { label: 'Low risk',    n: lowCount,  color: '#4d85ff' },
    { label: 'Medium risk', n: medCount,  color: '#5b9bff' },
    { label: 'High risk',   n: highCount, color: '#fb923c' },
    { label: 'Critical',    n: critCount, color: 'var(--red)' }
  ].map(({ label, n, color }) => `
    <div class="pbar-wrap">
      <div class="pbar-info">
        <span>${label}</span>
        <span>${n} pts · ${formatNum(n / patients.length * 100, 1)}%</span>
      </div>
      <div class="pbar">
        <div class="pbar-fill" style="width:${n / patients.length * 100}%;background:${color}"></div>
      </div>
    </div>`).join('') +
  `<hr style="border:none;border-top:1px solid var(--border);margin:12px 0">
    <div class="flex" style="gap:16px;font-size:12px;color:var(--text-body)">
      <span>🚬 Smokers: <strong style="color:var(--text-hi)">${smokers}</strong> (${formatNum(smokers / patients.length * 100, 1)}%)</span>
      <span>💉 Diabetic: <strong style="color:var(--text-hi)">${diabetics}</strong> (${formatNum(diabetics / patients.length * 100, 1)}%)</span>
    </div>`;

  /* BMI WHO Classification table — module-specific domain logic */
  const bmiCats = { Underweight: 0, Normal: 0, Overweight: 0, Obese: 0 };
  patients.forEach(r => {
    const cat = classifyBMI(+r.bmi).label;
    bmiCats[cat]++;
  });
  document.getElementById('med-bmi-class').innerHTML = `
    <div class="result-block">
      <h4>WHO BMI Classification (n = ${patients.length})</h4>
      <table class="tbl">
        <thead><tr><th>Category</th><th>BMI Range</th><th>N</th><th>%</th></tr></thead>
        <tbody>
          <tr><td><span class="badge bd-amber">Underweight</span></td><td class="mono">&lt;18.5</td><td>${bmiCats.Underweight}</td><td class="mono">${formatNum(bmiCats.Underweight / patients.length * 100, 1)}%</td></tr>
          <tr><td><span class="badge bd-green">Normal</span></td><td class="mono">18.5–24.9</td><td>${bmiCats.Normal}</td><td class="mono">${formatNum(bmiCats.Normal / patients.length * 100, 1)}%</td></tr>
          <tr><td><span class="badge bd-amber">Overweight</span></td><td class="mono">25.0–29.9</td><td>${bmiCats.Overweight}</td><td class="mono">${formatNum(bmiCats.Overweight / patients.length * 100, 1)}%</td></tr>
          <tr><td><span class="badge bd-red">Obese</span></td><td class="mono">≥30.0</td><td>${bmiCats.Obese}</td><td class="mono">${formatNum(bmiCats.Obese / patients.length * 100, 1)}%</td></tr>
        </tbody>
      </table>
      <div class="insight ins-blue mt8" style="font-size:11px">
        <div class="insight-title">Risk Scoring Formula (Additive Weighting)</div>
        <div class="insight-body">
          Score = [Age&gt;65: +20] + [BMI≥30: +15] + [SBP≥140: +20] + 
          [Glucose≥126: +20] + [Smoker: +15] + [Diabetic: +10] + [Cholesterol≥240: +10]
        </div>
      </div>
    </div>`;

  /* BMI vs Risk Scatter */
  const bmis = patients.map(r => +r.bmi || 0);
  makeChart('ch-med-bmi', {
    type: 'scatter',
    data: {
      datasets: [{
        label:           'BMI vs Risk Score',
        data:            bmis.map((b, i) => ({ x: b, y: patients[i].risk_score })),
        backgroundColor: 'rgba(91,155,255,0.35)',
        borderColor:     'rgba(91,155,255,0.7)',
        pointRadius: 3
      }]
    },
    options: {
      scales: {
        x: { title: { display: true, text: 'BMI', color: 'var(--text-muted)', font: { size: 10 } } },
        y: { title: { display: true, text: 'Risk Score', color: 'var(--text-muted)', font: { size: 10 } } }
      }
    }
  });

  /* Diagnosis frequency bar (horizontal) */
  const diagFreq = {};
  patients.forEach(r => { diagFreq[r.diagnosis] = (diagFreq[r.diagnosis] || 0) + 1; });
  const topDiagnoses = Object.entries(diagFreq).sort((a, b) => b[1] - a[1]).slice(0, 8);
  makeChart('ch-med-dx', {
    type: 'bar',
    data: {
      labels: topDiagnoses.map(e => e[0]),
      datasets: [{
        label:           'Count',
        data:            topDiagnoses.map(e => e[1]),
        backgroundColor: 'rgba(77,133,255,0.4)',
        borderColor:     '#4d85ff',
        borderWidth: 1, borderRadius: 3
      }]
    },
    options: { plugins: { legend: { display: false } }, indexAxis: 'y' }
  });

  /* Patient table sorted by risk score descending */
  document.getElementById('med-tbl-body').innerHTML = [...patients]
    .sort((a, b) => b.risk_score - a.risk_score)
    .map(r => `<tr>
      <td>${r.patient_id}</td>
      <td>${r.age}</td>
      <td>${r.gender}</td>
      <td>${r.diagnosis}</td>
      <td class="mono">${r.bmi}</td>
      <td class="mono">${r.systolic_bp}</td>
      <td class="mono">${r.glucose}</td>
      <td class="mono">${r.cholesterol}</td>
      <td>${r.smoker ? '<span class="badge bd-red">Yes</span>' : 'No'}</td>
      <td class="mono"><strong>${r.risk_score}</strong></td>
      <td><span class="badge ${r.risk_level === 'critical' || r.risk_level === 'high' ? 'bd-red' : r.risk_level === 'medium' ? 'bd-amber' : 'bd-blue'}">${r.risk_level}</span></td>
    </tr>`).join('');
}

function sortByRisk() {
  appState.data.sort((a, b) => b.risk_score - a.risk_score);
  renderMedical();
}


/* ─────────────────────────────────────────────────────────────
   PALEONTOLOGY MODULE  (الحفريات)
   Earthy/brown theme.
   Primary chart: Depth vs Fossil Age — tests Steno's Law of
   Superposition (deeper strata = older fossils, 1669).
   ───────────────────────────────────────────────────────────── */
function renderPaleontology() {
  const emptyState = `
    <div class="empty">
      <span class="empty-ico">🦕</span>
      <div class="empty-title">Load a paleontology dataset</div>
      <div class="empty-sub">The Paleontology module provides fossil classification, geological era analysis, and depth-age correlations</div>
      <div class="flex" style="justify-content:center">
        <button class="btn btn-paleo" onclick="loadSample('paleo')">🦕 Load Paleontology Sample</button>
      </div>
    </div>`;

  if (!appState.data || appState.module !== 'paleontology') {
    document.getElementById('paleo-gate').innerHTML = emptyState;
    document.getElementById('paleo-body').style.display = 'none';
    return;
  }
  document.getElementById('paleo-gate').innerHTML = '';
  document.getElementById('paleo-body').style.display = 'block';

  const fossils = appState.data;

  // Aggregate by era, taxon, preservation
  const eraGroups  = {}, taxonGroups = {};
  fossils.forEach(r => {
    eraGroups[r.geological_era]   = (eraGroups[r.geological_era]   || 0) + 1;
    taxonGroups[r.taxon_group]    = (taxonGroups[r.taxon_group]    || 0) + 1;
  });

  const depths     = fossils.map(r => +r.depth_m       || 0);
  const fossilAges = fossils.map(r => +r.fossil_age_mya || 0);

  // Steno's Law check — Spearman is appropriate here (ranked, ordinal nature of depth)
  const stenoRho = Stat.spearman(depths, fossilAges);
  const stenoSupported = stenoRho > 0.1; // positive = deeper is older

  document.getElementById('paleo-tiles').innerHTML = `
    <div class="tile" style="--tile-c:#c8923a">
      <div class="tile-ico">🦴</div>
      <div class="tile-label">Total Fossils</div>
      <div class="tile-val">${fossils.length}</div>
    </div>
    <div class="tile" style="--tile-c:#8b5a2b">
      <div class="tile-ico">⏳</div>
      <div class="tile-label">Mean Fossil Age</div>
      <div class="tile-val">${formatNum(Stat.mean(fossilAges), 1)}<small>Mya</small></div>
    </div>
    <div class="tile" style="--tile-c:#d4a96a">
      <div class="tile-ico">🗻</div>
      <div class="tile-label">Mean Depth</div>
      <div class="tile-val">${formatNum(Stat.mean(depths), 2)}<small>m</small></div>
    </div>
    <div class="tile" style="--tile-c:#7a4f2d">
      <div class="tile-ico">🔬</div>
      <div class="tile-label">Geological Eras</div>
      <div class="tile-val">${Object.keys(eraGroups).length}</div>
    </div>`;

  /* PRIMARY CHART: Depth vs Fossil Age */
  makeChart('ch-paleo-da', {
    type: 'scatter',
    data: {
      datasets: [{
        label:           'Depth (m) vs Fossil Age (Mya)',
        data:            depths.map((dep, i) => ({ x: dep, y: fossilAges[i] })),
        backgroundColor: 'rgba(200,146,58,0.5)',
        borderColor:     '#c8923a',
        pointRadius: 5, pointHoverRadius: 8
      }]
    },
    options: {
      plugins: { legend: { display: true } },
      scales: {
        x: { title: { display: true, text: 'Excavation Depth (m)', color: 'var(--text-muted)', font: { size: 11 } } },
        y: { title: { display: true, text: 'Fossil Age (Million Years Ago)', color: 'var(--text-muted)', font: { size: 11 } } }
      }
    }
  });

  /* Steno's Law of Superposition — domain-specific statistical interpretation */
  document.getElementById('paleo-steno').innerHTML = `
    <div class="result-block">
      <h4>🪨 Steno's Law of Superposition Test (1669)</h4>
      ${buildResultTable([
        ['Test',             'Spearman Rank Correlation (ρ)'],
        ['Hypothesis (H₀)',  'No relationship between depth and fossil age'],
        ['Variable X',       'Excavation Depth (m)'],
        ['Variable Y',       'Fossil Age (Mya)'],
        ['Spearman ρ',       formatNum(stenoRho, 4)],
        ['Interpretation',   stenoRho > 0.5 ? 'Strong support for Law of Superposition' :
                             stenoRho > 0.1 ? 'Moderate support' :
                             stenoRho < 0  ? 'Data contradicts expected layering — check site integrity' :
                             'Weak / no relationship detected']
      ])}
      <div class="insight ${stenoSupported ? 'ins-paleo' : 'ins-amber'} mt8">
        <div class="insight-title">
          ${stenoSupported
            ? `ρ = ${formatNum(stenoRho, 3)} — Law of Superposition ${Math.abs(stenoRho) > 0.5 ? 'strongly' : 'partially'} supported`
            : `ρ = ${formatNum(stenoRho, 3)} — Expected depth-age pattern not detected`}
        </div>
        <div class="insight-body">
          ${stenoSupported
            ? 'Deeper excavation sites tend to yield older fossils, consistent with Steno\'s stratigraphic principle. This validates the sampling approach.'
            : 'The depth-age gradient is weak or absent. Possible causes: site disturbance, erosional mixing, or data collection across multiple geological units.'}
        </div>
      </div>
    </div>`;

  /* Geological Era Bar */
  const eraEntries = Object.entries(eraGroups).sort((a, b) => a[0].localeCompare(b[0]));
  makeChart('ch-paleo-era', {
    type: 'bar',
    data: {
      labels:   eraEntries.map(e => e[0]),
      datasets: [{
        label:           'Fossils',
        data:            eraEntries.map(e => e[1]),
        backgroundColor: PALETTE_PALEO.map(c => c + 'aa'),
        borderColor:     PALETTE_PALEO,
        borderWidth: 1.5, borderRadius: 4
      }]
    },
    options: {
      plugins: { legend: { display: false } },
      scales:  { x: { ticks: { maxRotation: 30 } } }
    }
  });

  /* Taxon Group Doughnut */
  const taxonEntries = Object.entries(taxonGroups).sort((a, b) => b[1] - a[1]).slice(0, 7);
  makeChart('ch-paleo-taxon', {
    type: 'doughnut',
    data: {
      labels:   taxonEntries.map(e => e[0]),
      datasets: [{
        data:            taxonEntries.map(e => e[1]),
        backgroundColor: PALETTE_PALEO.map(c => c + 'cc'),
        borderColor:     PALETTE_PALEO,
        borderWidth: 1.5
      }]
    },
    options: { scales: {}, plugins: { legend: { position: 'right' } } }
  });

  /* Fossil registry table */
  document.getElementById('paleo-tbl-body').innerHTML = fossils.map(r => `
    <tr>
      <td>${r.fossil_id}</td>
      <td>${r.site_name}</td>
      <td>${r.geological_era}</td>
      <td>${r.taxon_group}</td>
      <td class="mono">${r.fossil_age_mya}</td>
      <td class="mono">${r.depth_m}</td>
      <td class="mono">${r.size_cm}</td>
      <td><span class="badge ${r.preservation === 'excellent' ? 'bd-green' : r.preservation === 'good' ? 'bd-blue' : r.preservation === 'fair' ? 'bd-amber' : 'bd-red'}">${r.preservation}</span></td>
      <td style="font-size:10.5px;color:var(--text-muted)">${r.rock_type}</td>
    </tr>`).join('');
}


/* ─────────────────────────────────────────────────────────────
   CHART BUILDER (custom visualisation page)
   ───────────────────────────────────────────────────────────── */
function renderChartBuilder() {
  if (!requireData('charts-gate', 'charts-body')) return;
  document.getElementById('chart-vx').innerHTML = appState.cols.map(c => `<option>${c}</option>`).join('');
  document.getElementById('chart-vy').innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  buildCustomChart();
}

function buildCustomChart() {
  const chartType = document.getElementById('chart-type').value;
  const xVar      = document.getElementById('chart-vx').value;
  const yVar      = document.getElementById('chart-vy').value;

  // Only show Y selector for chart types that need two variables
  const needsY = ['Scatter Plot', 'Line Chart', 'Area Chart'];
  document.getElementById('chart-vy-wrap').style.display = needsY.includes(chartType) ? 'block' : 'none';

  const xVals   = appState.data.map(r => r[xVar]);
  const isNum   = typeof xVals[0] === 'number';
  const palette = appState.module === 'paleontology' ? PALETTE_PALEO : PALETTE_GENERAL;

  if ((chartType === 'Histogram' || chartType === 'Box Plot (approx.)') && isNum) {
    const numericVals = xVals.filter(v => typeof v === 'number');
    if (chartType === 'Histogram') {
      const { labels, counts } = buildHistogram(numericVals);
      makeChart('ch-custom', {
        type: 'bar',
        data: {
          labels,
          datasets: [{ label: xVar, data: counts, backgroundColor: 'rgba(77,133,255,0.45)', borderColor: '#4d85ff', borderWidth: 1, borderRadius: 4 }]
        },
        options: { plugins: { legend: { display: false } } }
      });
    } else {
      // Box plot approximation using 5-number summary
      const sv  = [...numericVals].sort((a, b) => a - b);
      const n   = sv.length;
      const q1  = sv[Math.floor(n * 0.25)];
      const q3  = sv[Math.floor(n * 0.75)];
      const min = sv.reduce((a, b) => Math.min(a, b), sv[0]);
      const max = sv.reduce((a, b) => Math.max(a, b), sv[0]);
      makeChart('ch-custom', {
        type: 'bar',
        data: {
          labels:   ['Min', 'Q1 (25%)', `Median (${formatNum(Stat.median(sv), 1)})`, 'Q3 (75%)', 'Max'],
          datasets: [{
            label:           xVar,
            data:            [min, q1, Stat.median(sv), q3, max],
            backgroundColor: ['rgba(77,133,255,0.3)', 'rgba(77,133,255,0.5)', 'rgba(77,133,255,0.9)', 'rgba(77,133,255,0.5)', 'rgba(77,133,255,0.3)'],
            borderColor:     '#4d85ff',
            borderWidth: 1.5, borderRadius: 4
          }]
        },
        options: { plugins: { legend: { display: false } } }
      });
    }

  } else if (chartType === 'Bar Chart' || chartType === 'Horizontal Bar') {
    const ft = buildFrequencyTable(xVals.map(String)).slice(0, 12);
    makeChart('ch-custom', {
      type: 'bar',
      data: {
        labels:   ft.map(r => r.val),
        datasets: [{ label: 'Count', data: ft.map(r => r.n), backgroundColor: palette.map(c => c + '70'), borderColor: palette, borderWidth: 1.5, borderRadius: 4 }]
      },
      options: { plugins: { legend: { display: false } }, indexAxis: chartType === 'Horizontal Bar' ? 'y' : 'x' }
    });

  } else if (chartType === 'Pie Chart' || chartType === 'Doughnut') {
    const ft = buildFrequencyTable(xVals.map(String)).slice(0, 8);
    makeChart('ch-custom', {
      type: chartType === 'Pie Chart' ? 'pie' : 'doughnut',
      data: {
        labels:   ft.map(r => r.val),
        datasets: [{ data: ft.map(r => r.n), backgroundColor: palette.map(c => c + '88'), borderColor: palette, borderWidth: 1.5 }]
      },
      options: { scales: {} }
    });

  } else if (chartType === 'Scatter Plot') {
    const xNum = getNumericValues(xVar);
    const yNum = getNumericValues(yVar);
    makeChart('ch-custom', {
      type: 'scatter',
      data: {
        datasets: [{
          label:           `${xVar} vs ${yVar}`,
          data:            xNum.map((x, i) => ({ x, y: yNum[i] })),
          backgroundColor: 'rgba(34,201,126,0.4)',
          borderColor:     'rgba(34,201,126,0.7)',
          pointRadius: 4
        }]
      },
      options: {
        scales: {
          x: { title: { display: true, text: xVar, color: 'var(--text-muted)', font: { size: 11 } } },
          y: { title: { display: true, text: yVar, color: 'var(--text-muted)', font: { size: 11 } } }
        }
      }
    });

  } else if (chartType === 'Line Chart' || chartType === 'Area Chart') {
    const xNum = getNumericValues(xVar);
    const yNum = getNumericValues(yVar);
    makeChart('ch-custom', {
      type: 'line',
      data: {
        labels:   xNum.map(v => formatNum(v, 1)),
        datasets: [{
          label:           yVar,
          data:            yNum,
          borderColor:     '#4d85ff',
          backgroundColor: 'rgba(77,133,255,0.1)',
          borderWidth: 2.5,
          tension: 0.4,
          fill:    chartType === 'Area Chart',
          pointRadius: 2
        }]
      }
    });
  }
}


/* ─────────────────────────────────────────────────────────────
   REPORT EXPORT
   ───────────────────────────────────────────────────────────── */
function generateReport() {
  if (!appState.data) { showToast('Load a dataset first', 'err'); return; }

  const title  = document.getElementById('rpt-title').value  || 'StatIQ Analysis Report';
  const author = document.getElementById('rpt-author').value;
  const org    = document.getElementById('rpt-org').value;

  const includeSections = {
    summary:     document.getElementById('rpt-s1').checked,
    descriptive: document.getElementById('rpt-s2').checked,
    correlation: document.getElementById('rpt-s3').checked,
    insights:    document.getElementById('rpt-s4').checked,
    frequencies: document.getElementById('rpt-s5').checked
  };

  let sectionsHtml = '';

  if (includeSections.summary) {
    const cols = appState.nums.slice(0, 8);
    sectionsHtml += `<h2>Summary Statistics</h2>
      <table border="1" cellpadding="6" style="border-collapse:collapse;font-size:12px;width:100%">
        <thead><tr style="background:#f7fafc"><th>Variable</th><th>Mean</th><th>Max</th><th>Min</th><th>Std Dev</th></tr></thead>
        <tbody>
          ${cols.map(c => {
            const v   = getNumericValues(c);
            const min = v.reduce((a, b) => Math.min(a, b), v[0]);
            const max = v.reduce((a, b) => Math.max(a, b), v[0]);
            return `<tr><td>${c}</td><td>${formatNum(Stat.mean(v), 4)}</td><td>${formatNum(max, 4)}</td><td>${formatNum(min, 4)}</td><td>${formatNum(Stat.sd(v), 4)}</td></tr>`;
          }).join('')}
        </tbody>
      </table>`;
  }

  if (includeSections.descriptive) {
    const cols = appState.nums.slice(0, 8);
    sectionsHtml += `<h2>Descriptive Statistics</h2>
      <table border="1" cellpadding="6" style="border-collapse:collapse;font-size:12px;width:100%">
        <thead><tr><th>Variable</th><th>N</th><th>Mean</th><th>Median</th><th>SD</th><th>Variance</th><th>Min</th><th>Max</th><th>Skewness</th><th>Kurtosis</th></tr></thead>
        <tbody>
          ${cols.map(c => {
            const v   = getNumericValues(c);
            const min = v.reduce((a, b) => Math.min(a, b), v[0]);
            const max = v.reduce((a, b) => Math.max(a, b), v[0]);
            return `<tr><td>${c}</td><td>${v.length}</td><td>${formatNum(Stat.mean(v),4)}</td><td>${formatNum(Stat.median(v),4)}</td><td>${formatNum(Stat.sd(v),4)}</td><td>${formatNum(Stat.variance(v),4)}</td><td>${formatNum(min,3)}</td><td>${formatNum(max,3)}</td><td>${formatNum(Stat.skewness(v),4)}</td><td>${formatNum(Stat.kurtosis(v),4)}</td></tr>`;
          }).join('')}
        </tbody>
      </table>`;
  }

  if (includeSections.correlation && appState.nums.length >= 2) {
    const cols = appState.nums.slice(0, 6);
    sectionsHtml += `<h2>Pearson Correlation Matrix</h2>
      <table border="1" cellpadding="6" style="border-collapse:collapse;font-size:12px">
        <thead><tr><th></th>${cols.map(c => `<th>${c}</th>`).join('')}</tr></thead>
        <tbody>
          ${cols.map(c1 => `
            <tr><td><strong>${c1}</strong></td>
              ${cols.map(c2 => {
                const r  = Stat.pearson(getNumericValues(c1), getNumericValues(c2));
                const bg = r > 0.5 ? '#e8f0fe' : r < -0.5 ? '#fde8e8' : '#fff';
                return `<td style="background:${bg}">${formatNum(r, 3)}</td>`;
              }).join('')}
            </tr>`).join('')}
        </tbody>
      </table>`;
  }

  if (includeSections.insights) {
    const insightEls = document.querySelectorAll('#insights-list .insight');
    sectionsHtml += `<h2>Auto-Generated Insights</h2>`;
    insightEls.forEach(el => {
      const t = el.querySelector('.insight-title')?.textContent || '';
      const b = el.querySelector('.insight-body')?.textContent  || '';
      sectionsHtml += `<div style="padding:10px 14px;margin:8px 0;border-left:4px solid #4d85ff;background:#f8f9ff;border-radius:4px"><strong>${t}</strong><br><span style="font-size:12px">${b}</span></div>`;
    });
  }

  if (includeSections.frequencies) {
    appState.cats.slice(0, 3).forEach(col => {
      const ft = buildFrequencyTable(getCategoryValues(col)).slice(0, 10);
      sectionsHtml += `<h3>Frequency Table: ${col}</h3>
        <table border="1" cellpadding="5" style="border-collapse:collapse;font-size:12px">
          <thead><tr><th>Value</th><th>N</th><th>%</th><th>Valid %</th><th>Cumulative %</th></tr></thead>
          <tbody>
            ${ft.map(r => `<tr><td>${r.val}</td><td>${r.n}</td><td>${formatNum(r.pct,1)}%</td><td>${formatNum(r.validPct,1)}%</td><td>${formatNum(r.cumPct,1)}%</td></tr>`).join('')}
          </tbody>
        </table>`;
    });
  }

  const reportHtml = `<!DOCTYPE html>
    <html><head>
      <meta charset="UTF-8">
      <title>${title}</title>
      <style>
        body { font-family: Georgia, serif; max-width: 960px; margin: 40px auto; padding: 0 24px; color: #1a1a2e; line-height: 1.6; }
        h1 { font-size: 30px; color: #0f1117; border-bottom: 3px solid #4d85ff; padding-bottom: 12px; }
        h2 { font-size: 18px; color: #2d3748; margin: 28px 0 12px; }
        h3 { font-size: 14px; margin: 16px 0 8px; }
        table { width: 100%; border-collapse: collapse; margin: 12px 0; }
        th, td { padding: 7px 11px; border: 1px solid #e2e8f0; text-align: left; }
        th { background: #f7fafc; font-weight: 600; }
        .meta { color: #8b93ad; font-size: 12px; }
        footer { margin-top: 40px; border-top: 1px solid #e2e8f0; font-size: 11px; color: #8b93ad; text-align: center; }
      </style>
    </head>
    <body>
      <h1>📊 ${title}</h1>
      <p class="meta">Author: ${author} | Organisation: ${org} | Generated: ${new Date().toLocaleString()} | StatIQ v3.0 | Module: ${appState.module}</p>
      <h2>Dataset Overview</h2>
      <table><tbody>
        <tr><th>Name</th><td>${appState.name}</td></tr>
        <tr><th>Rows</th><td>${appState.rows}</td></tr>
        <tr><th>Columns</th><td>${appState.cols.length}</td></tr>
        <tr><th>Numeric Variables</th><td>${appState.nums.join(', ')}</td></tr>
        <tr><th>Categorical Variables</th><td>${appState.cats.join(', ')}</td></tr>
        <tr><th>Detected Module</th><td>${appState.module}</td></tr>
      </tbody></table>
      ${sectionsHtml}
      <footer>Generated by StatIQ v3.0 — Statistical Analysis Platform</footer>
    </body></html>`;

  const blob = new Blob([reportHtml], { type: 'text/html' });
  const link  = document.createElement('a');
  link.href    = URL.createObjectURL(blob);
  link.download = title.replace(/\s+/g, '_') + '.html';
  link.click();

  showToast('Report downloaded!', 'ok');
  document.getElementById('rpt-preview').innerHTML = `
    <div class="insight ins-green">
      <div class="insight-title">Report exported successfully</div>
      <div class="insight-body">Sections exported: ${Object.entries(includeSections).filter(([,v])=>v).map(([k])=>k).join(', ')}.</div>
    </div>`;
}


/* ─────────────────────────────────────────────────────────────
   SAMPLE DATASET GENERATORS
   These produce realistic mock datasets for demonstration.
   Medical data is loosely based on Framingham Heart Study
   variable distributions. Paleontology data uses ICS 2023
   stratigraphic timescale for era age ranges.
   ───────────────────────────────────────────────────────────── */
function loadSample(type) {
  let data, name, module;

  if (type === 'medical') {
    data   = generateMedicalSample();
    name   = 'Medical Patients';
    module = 'medical';
    setMode('medical');
  } else {
    data   = generatePaleontologySample();
    name   = 'Paleontology Fossils';
    module = 'paleontology';
    setMode('paleo');
  }

  appState.data   = data;
  appState.cols   = Object.keys(data[0]);
  appState.nums   = appState.cols.filter(c => typeof data[0][c] === 'number');
  appState.cats   = appState.cols.filter(c => typeof data[0][c] === 'string');
  appState.rows   = data.length;
  appState.module = module;
  appState.name   = name;

  syncDashboard();
  buildAutoInsights();
  showToast(`${name} loaded — ${appState.rows} records, ${appState.cols.length} variables`, 'ok');
  goPage('home');
}

function generateMedicalSample() {
  const diagnoses = [
    'Hypertension', 'Diabetes T2', 'COPD', 'Coronary Artery Disease',
    'Gastroesophageal Reflux', 'Hyperlipidemia', 'Osteoarthritis',
    'URI', 'Chronic Kidney Disease', 'Heart Failure', 'Diabetes T1', 'Screening'
  ];

  return Array.from({ length: 120 }, (_, i) => {
    const age     = 22 + Math.floor(Math.random() * 58);
    const smoker  = Math.random() > 0.7  ? 1 : 0;
    const diabetic = Math.random() > 0.72 ? 1 : 0;
    const bmi     = +(17 + Math.random() * 23).toFixed(1);
    const sbp     = Math.floor(98 + Math.random() * 78 + (age > 55 ? 14 : 0) + (smoker ? 9 : 0));
    const dbp     = Math.floor(58 + Math.random() * 32);
    const glucose = Math.floor(68 + Math.random() * 85 + (diabetic ? 42 : 0));
    const cholesterol = Math.floor(140 + Math.random() * 125);

    // Additive risk score based on clinical risk factors
    let riskScore = 0;
    if (age > 65)        riskScore += 20;
    if (bmi >= 30)       riskScore += 15;
    if (sbp >= 140)      riskScore += 20;
    if (glucose >= 126)  riskScore += 20;
    if (smoker)          riskScore += 15;
    if (diabetic)        riskScore += 10;
    if (cholesterol >= 240) riskScore += 10;
    riskScore = Math.min(riskScore, 100);

    const riskLevel = riskScore >= 75 ? 'critical' :
                      riskScore >= 50 ? 'high' :
                      riskScore >= 25 ? 'medium' : 'low';

    return {
      patient_id:   'P' + String(i + 1).padStart(3, '0'),
      age,
      gender:       i % 2 === 0 ? 'M' : 'F',
      diagnosis:    diagnoses[Math.floor(Math.random() * diagnoses.length)],
      systolic_bp:  sbp,
      diastolic_bp: dbp,
      glucose,
      bmi,
      cholesterol,
      smoker,
      diabetic,
      risk_score:   riskScore,
      risk_level:   riskLevel
    };
  });
}

function generatePaleontologySample() {
  // ICS 2023 International Stratigraphic Chart — approximate age ranges (Ma)
  const geologicalEras = {
    Cambrian:      [485, 541],
    Ordovician:    [443, 485],
    Silurian:      [419, 443],
    Devonian:      [359, 419],
    Carboniferous: [299, 359],
    Permian:       [252, 299],
    Triassic:      [201, 252],
    Jurassic:      [145, 201],
    Cretaceous:    [66,  145],
    Paleogene:     [23,  66 ],
    Neogene:       [2.6, 23 ]
  };

  const taxonGroups = ['Ammonite', 'Trilobite', 'Brachiopod', 'Bivalve',
                       'Gastropod', 'Echinoderm', 'Cephalopod', 'Fish',
                       'Reptile', 'Dinosaur', 'Mammal', 'Plant'];
  const rockTypes   = ['Limestone', 'Shale', 'Sandstone', 'Mudstone',
                       'Chalk', 'Marl', 'Siltstone', 'Dolomite'];
  const siteNames   = ['Gobi Desert A', 'Messel Pit', 'Burgess Shale', 'Solnhofen',
                       'Green River', 'Paraná Basin', 'Liaoning Zone',
                       'Dinosaur Park', 'Saharan Beds', 'Atlas Mountains'];
  const preservation = ['excellent', 'good', 'fair', 'poor', 'fragment'];

  const eraNames = Object.keys(geologicalEras);

  return Array.from({ length: 100 }, (_, i) => {
    const era             = eraNames[Math.floor(Math.random() * eraNames.length)];
    const [minAge, maxAge] = geologicalEras[era];
    const fossilAge       = +(minAge + Math.random() * (maxAge - minAge)).toFixed(1);

    // Introduce a realistic (imperfect) positive correlation between depth and age
    // Deeper strata genuinely do tend to be older, but real sites have noise
    const baseDepth = (fossilAge / maxAge) * 6 + 0.5;
    const depth     = +(baseDepth + (Math.random() - 0.5) * 2.5).toFixed(2);

    return {
      fossil_id:         'F' + String(i + 1).padStart(3, '0'),
      site_name:         siteNames[Math.floor(Math.random() * siteNames.length)],
      geological_era:    era,
      taxon_group:       taxonGroups[Math.floor(Math.random() * taxonGroups.length)],
      fossil_age_mya:    fossilAge,
      depth_m:           Math.max(0.3, depth),
      size_cm:           +(1 + Math.random() * 85).toFixed(1),
      weight_g:          +(5 + Math.random() * 900).toFixed(1),
      preservation:      preservation[Math.floor(Math.random() * preservation.length)],
      rock_type:         rockTypes[Math.floor(Math.random() * rockTypes.length)],
      excavation_year:   2010 + Math.floor(Math.random() * 15),
      completeness_pct:  Math.floor(10 + Math.random() * 90)
    };
  });
}


/* ─────────────────────────────────────────────────────────────
   SYNC DASHBOARD — update all home page stats after load
   ───────────────────────────────────────────────────────────── */
function syncDashboard() {
  // Sidebar status
  document.getElementById('nb-rows').textContent  = appState.rows;
  document.getElementById('ds-led').className     = 'ds-led on';
  document.getElementById('ds-name').textContent  = appState.name;
  document.getElementById('ds-meta').textContent  = `${appState.rows} rows · ${appState.cols.length} cols`;

  // Home tiles
  document.getElementById('h-rows').textContent  = appState.rows;
  document.getElementById('h-cols').textContent  = appState.cols.length;
  document.getElementById('h-types').textContent = `${appState.nums.length} numeric, ${appState.cats.length} categorical`;

  // Data completeness
  const nullCount = appState.data.reduce((total, row) => {
    return total + appState.cols.filter(c => row[c] === null || row[c] === '' || row[c] === undefined).length;
  }, 0);
  const completeness = Math.round((1 - nullCount / (appState.rows * appState.cols.length)) * 100);
  document.getElementById('h-comp').innerHTML  = `${completeness}<small>%</small>`;
  document.getElementById('h-miss').textContent = nullCount ? `${nullCount} missing cells` : 'No missing values';
  document.getElementById('h-miss').className   = 'tile-note ' + (nullCount ? 'neg' : 'pos');

  const moduleLabel = appState.module === 'medical'      ? '🏥 Medical' :
                      appState.module === 'paleontology'  ? '🦕 Paleontology' : 'General';
  document.getElementById('h-mod').textContent = moduleLabel;

  // Toggle home view
  document.getElementById('home-empty').style.display = 'none';
  document.getElementById('home-data').style.display  = 'block';

  // Variable list panel
  const varListEl = document.getElementById('home-vars');
  varListEl.innerHTML = appState.cols.map(col => {
    const type   = typeof appState.data[0][col];
    const cls    = type === 'number' ? 'vt-n' : 'vt-c';
    const letter = type === 'number' ? 'N' : 'C';
    const extra  = type === 'number'
      ? `μ = ${formatNum(Stat.mean(getNumericValues(col)), 2)}`
      : `${new Set(getCategoryValues(col)).size} unique values`;
    return `<div class="var-item">
      <div class="vtype ${cls}">${letter}</div>
      <span class="vname">${col}</span>
      <span class="vmeta">${extra}</span>
    </div>`;
  }).join('');

  // Data preview table (first 10 rows)
  document.getElementById('prev-head').innerHTML = '<tr>' + appState.cols.map(c => `<th>${c}</th>`).join('') + '</tr>';
  document.getElementById('prev-body').innerHTML = appState.data.slice(0, 10).map(row =>
    '<tr>' + appState.cols.map(c => `<td>${row[c] ?? '—'}</td>`).join('') + '</tr>'
  ).join('');

  // Quick histogram dropdown
  const histSel = document.getElementById('hvar-sel');
  histSel.innerHTML = appState.nums.map(c => `<option>${c}</option>`).join('');
  renderHomeHistogram();

  renderSummaryCard();
}

function renderHomeHistogram() {
  const col = document.getElementById('hvar-sel').value;
  if (!col) return;

  const vals = getNumericValues(col);
  const { labels, counts } = buildHistogram(vals);

  makeChart('ch-home', {
    type: 'bar',
    data: {
      labels,
      datasets: [{
        label:           col,
        data:            counts,
        backgroundColor: 'rgba(77,133,255,0.45)',
        borderColor:     '#4d85ff',
        borderWidth: 1, borderRadius: 4
      }]
    },
    options: { plugins: { legend: { display: false } } }
  });
}

/*
 * Auto-insights: scan the dataset and surface interesting patterns
 * without the user having to run any tests manually.
 * TODO: add outlier detection (z-score > 3 flagging) as another insight type
 */
function buildAutoInsights() {
  if (!appState.data) return;

  const insights = [];

  // Correlation insight — check first pair of numeric variables
  if (appState.nums.length >= 2) {
    const c1 = appState.nums[0];
    const c2 = appState.nums[1];
    const r  = Stat.pearson(getNumericValues(c1), getNumericValues(c2));
    const strength = Math.abs(r) > 0.7 ? 'strong' : Math.abs(r) > 0.4 ? 'moderate' : 'weak';
    const direction = r > 0 ? 'positive' : 'negative';
    insights.push({
      cls:  `ins-${Math.abs(r) > 0.6 ? 'blue' : 'green'}`,
      title: `${strength.charAt(0).toUpperCase() + strength.slice(1)} ${direction} correlation: ${c1} ↔ ${c2}`,
      body:  `Pearson r = ${formatNum(r, 3)}. ${Math.abs(r) > 0.5 ? 'Regression modelling is recommended.' : 'Relationship may warrant further exploration.'}`
    });
  }

  // Medical-specific insights
  if (appState.module === 'medical') {
    const riskCol = appState.nums.find(c => c.includes('risk_score'));
    if (riskCol) {
      const rv  = getNumericValues(riskCol);
      const hi  = rv.filter(v => v >= 50).length;
      insights.push({
        cls:   `ins-${hi / rv.length > 0.3 ? 'red' : 'amber'}`,
        title: `${Math.round(hi / rv.length * 100)}% of patients classified as high/critical risk`,
        body:  `${hi} of ${rv.length} patients have a risk score ≥ 50. Mean: ${formatNum(Stat.mean(rv), 1)}, SD: ${formatNum(Stat.sd(rv), 1)}.`
      });
    }
    const bmiCol = appState.nums.find(c => c.includes('bmi'));
    if (bmiCol) {
      const bv = getNumericValues(bmiCol);
      const ob = bv.filter(v => v >= 30).length;
      insights.push({
        cls:   'ins-amber',
        title: `Obesity prevalence: ${Math.round(ob / bv.length * 100)}% (BMI ≥ 30)`,
        body:  `${ob} patients meet WHO obesity threshold. Mean BMI: ${formatNum(Stat.mean(bv), 1)} ± ${formatNum(Stat.sd(bv), 1)} kg/m².`
      });
    }
  }

  // Paleontology-specific insights
  if (appState.module === 'paleontology') {
    const depthCol = appState.nums.find(c => c.includes('depth'));
    const ageCol   = appState.nums.find(c => c.includes('fossil_age'));
    if (depthCol && ageCol) {
      const rho = Stat.spearman(getNumericValues(depthCol), getNumericValues(ageCol));
      insights.push({
        cls:   'ins-paleo',
        title: `Steno's Law check: Spearman ρ = ${formatNum(rho, 3)} (Depth vs Fossil Age)`,
        body:  rho > 0.3
          ? 'Positive correlation supports Law of Superposition — deeper layers contain older fossils.'
          : 'Weak correlation. Site stratigraphy may be disturbed or dataset spans multiple geological units.'
      });
    }
    const taxonCol = appState.cats.find(c => c.includes('taxon'));
    if (taxonCol) {
      const ft = buildFrequencyTable(getCategoryValues(taxonCol));
      insights.push({
        cls:   'ins-amber',
        title: `Dominant taxon: "${ft[0].val}" (${formatNum(ft[0].pct, 1)}% of specimens)`,
        body:  `${ft[0].n} specimens. ${ft.length} distinct taxon groups identified in dataset.`
      });
    }
  }

  // Strongest correlation across all numeric variable pairs
  if (appState.nums.length > 2) {
    let strongestPair = { r: 0 };
    const limit = Math.min(appState.nums.length, 5);
    for (let i = 0; i < limit; i++) {
      for (let j = i + 1; j < limit; j++) {
        const r = Stat.pearson(getNumericValues(appState.nums[i]), getNumericValues(appState.nums[j]));
        if (Math.abs(r) > Math.abs(strongestPair.r)) {
          strongestPair = { r, c1: appState.nums[i], c2: appState.nums[j] };
        }
      }
    }
    if (strongestPair.c1) {
      insights.push({
        cls:   'ins-purple',
        title: `Strongest pairwise correlation: r = ${formatNum(strongestPair.r, 3)}`,
        body:  `${strongestPair.c1} ↔ ${strongestPair.c2}. ${Math.abs(strongestPair.r) > 0.7 ? 'Strong predictive relationship — regression recommended.' : 'Moderate relationship worth investigating.'}`
      });
    }
  }

  document.getElementById('insights-list').innerHTML = insights.map(ins => `
    <div class="insight ${ins.cls}">
      <div class="insight-title">${ins.title}</div>
      <div class="insight-body">${ins.body}</div>
    </div>`).join('');
}


/* ─────────────────────────────────────────────────────────────
   APP START
   ───────────────────────────────────────────────────────────── */
buildManualGrid();

// Auto-load medical sample on startup so the app looks functional immediately
setTimeout(() => loadSample('medical'), 150);
