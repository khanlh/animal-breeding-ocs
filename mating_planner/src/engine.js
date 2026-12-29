/* Mating engine: pedigree kinship, index against kinship (optimum contributions), Hungarian allocation.
   Same method as optiSel_pig.R (optiSel opticont "max.BV" with ub.pKin + clue::solve_LSAP). */
const Engine = (() => {
  // ped: Map id -> {s, d, sex, y}. Tabular method on the ancestors of ids.
  // Returns K (relationship / 2) for ids, plus F for every ancestor visited.
  function kinship(ped, ids) {
    const order = [], state = new Map();
    for (const root of ids) {                       // parents before offspring, iterative
      const stack = [root];
      while (stack.length) {
        const id = stack[stack.length - 1], st = state.get(id);
        if (st === 2) { stack.pop(); continue; }
        const p = ped.get(id) || {};
        if (st === undefined) {
          state.set(id, 1);
          for (const q of [p.s, p.d]) if (q) {
            if (state.get(q) === 1) throw new Error('Pedigree loop at ' + q);
            if (!state.has(q)) stack.push(q);
          }
        } else { state.set(id, 2); order.push(id); stack.pop(); }
      }
    }
    const n = order.length, ix = new Map(order.map((v, i) => [v, i])), A = Array.from({length: n}, () => new Float64Array(n));
    for (let i = 0; i < n; i++) {
      const p = ped.get(order[i]) || {}, s = p.s ? ix.get(p.s) : -1, d = p.d ? ix.get(p.d) : -1;
      for (let j = 0; j < i; j++) { const v = ((s >= 0 ? A[s][j] : 0) + (d >= 0 ? A[d][j] : 0)) / 2; A[i][j] = v; A[j][i] = v; }
      A[i][i] = 1 + (s >= 0 && d >= 0 ? A[s][d] / 2 : 0);
    }
    const F = new Map(order.map((v, i) => [v, A[i][i] - 1])), k = ids.map(v => ix.get(v));
    return {K: k.map(i => k.map(j => A[i][j] / 2)), F, nAnc: n};
  }

  // Minimise s'Kss s + 2 s'g - lam * s'b with sum(s) = 0.5 and lb <= s <= ub (dams contribute equally).
  function contributions(Kss, g, lb, ub, b = null, lam = 0) {
    const n = g.length, h = g.map((v, i) => v - (b ? lam * b[i] / 2 : 0));
    const project = v => {
      let lo = Math.min(...v) - 1, hi = Math.max(...v) + 1;
      for (let t = 0; t < 70; t++) { const m = (lo + hi) / 2; let q = 0; for (let i = 0; i < n; i++) q += Math.min(ub[i], Math.max(lb[i], v[i] - m)); if (q > 0.5) lo = m; else hi = m; }
      return v.map((x, i) => Math.min(ub[i], Math.max(lb[i], x - hi)));
    };
    const L = 2 * Math.max(...Kss.map(r => r.reduce((a, c) => a + Math.abs(c), 0)));
    let x = project(ub.map((u, i) => (u + lb[i]) / 2)), y = x, t = 1;
    for (let it = 0; it < 3000; it++) {
      const z = project(y.map((v, i) => { let q = h[i]; for (let j = 0; j < n; j++) q += Kss[i][j] * y[j]; return v - 2 * q / L; }));
      const t2 = (1 + Math.sqrt(1 + 4 * t * t)) / 2; let diff = 0;
      y = z.map((v, i) => { diff += Math.abs(v - x[i]); return v + (t - 1) / t2 * (v - x[i]); }); x = z; t = t2;
      if (diff < 1e-11) break;
    }
    return x;
  }

  // One breed. Trade-off between mean index of the offspring (G) and mean kinship of the parents (C).
  // target: {ne} = highest G with C below the kinship ceiling for that Ne, or {deg}: 0 = most index, 90 = least kinship.
  function balance({dams, boars, k, index, min, max, target, points = 13}) {
    const N = dams.length, w = 0.5 / N, avg = (A, B) => A.reduce((t, a) => t + B.reduce((u, c) => u + k(a, c), 0), 0) / (A.length * B.length);
    const Kss = boars.map(a => boars.map(c => k(a, c))), g = boars.map(c => dams.reduce((t, d) => t + k(d, c), 0) * w), b = boars.map(index);
    const Kdd = avg(dams, dams) / 4, Gd = dams.reduce((t, d) => t + index(d), 0) * w, lb = min.map(v => v * w), ub = max.map(v => v * w);
    // current kinship and drift term as optiSel candes(N = 1000), one cohort, each sex counts for half
    const NP = 1000, self = A => A.reduce((t, a) => t + k(a, a), 0) / A.length, off = A => A.length < 2 ? 0 : (avg(A, A) * A.length - self(A)) / (A.length - 1);
    const sex = A => off(A) + (self(A) - off(A)) * 2 / NP, now = (sex(boars) + sex(dams)) / 4 + avg(dams, boars) / 2, drift = (1 - (self(boars) + self(dams)) / 2) / (2 * NP);
    const value = s => { let C = Kdd + drift, G = Gd; for (let i = 0; i < s.length; i++) { G += s[i] * b[i]; C += 2 * s[i] * g[i]; for (let j = 0; j < s.length; j++) C += s[i] * s[j] * Kss[i][j]; } return {s, C, G}; };
    const lo = value(contributions(Kss, g, lb, ub));
    const s = [...lb]; let left = 0.5 - s.reduce((a, c) => a + c, 0);
    boars.map((_, i) => i).sort((i, j) => b[j] - b[i] || g[i] - g[j]).forEach(i => { const q = Math.min(left, ub[i] - s[i]); s[i] += q; left -= q; });
    const hi = value(s), dC = hi.C - lo.C, dG = hi.G - lo.G, ceiling = 1 - (1 - now) * (1 - 1 / (2 * (target.ne || 50)));
    const deg = p => Math.atan2((hi.C - p.C) / dC, (p.G - lo.G) / dG) * 180 / Math.PI;
    const flat = !(dG > 1e-9 && dC > 1e-12), unit = flat ? 0 : dC / dG, at = q => value(contributions(Kss, g, lb, ub, b, unit * 10 ** q));
    const find = below => { let a = -3.5, z = 3.5; for (let t = 0; t < 22; t++) { const m = (a + z) / 2; if (below(at(m))) a = m; else z = m; } return at(a); };
    let pick;
    if (flat) pick = lo;
    else if (target.deg !== undefined) pick = target.deg <= 0.5 ? hi : target.deg >= 89.5 ? lo : find(p => deg(p) >= target.deg);
    else pick = hi.C <= ceiling ? hi : lo.C >= ceiling ? lo : find(p => p.C <= ceiling);
    const front = flat ? [lo] : [lo, ...Array.from({length: points}, (_, i) => at(-1.6 + 3.2 * i / (points - 1))), hi].map(p => ({...p, deg: deg(p)}));
    return {...pick, deg: flat ? 90 : deg(pick), lo, hi, front, now, ceiling, value};
  }

  // Integer matings: floor, then largest remainders, inside [min, max].
  function roundMatings(oc, N, min, max) {
    const w = oc.map(c => 2 * N * c), n = w.map((v, i) => Math.min(max[i], Math.max(min[i], Math.floor(v + 1e-6))));
    let left = N - n.reduce((a, b) => a + b, 0);
    while (left) {
      const up = left > 0; let j = -1;
      for (let i = 0; i < n.length; i++) if (up ? n[i] < max[i] : n[i] > min[i]) if (j < 0 || (up ? w[i] - n[i] > w[j] - n[j] : w[i] - n[i] < w[j] - n[j])) j = i;
      if (j < 0) throw new Error('Not enough boar capacity');
      n[j] += up ? 1 : -1; left += up ? -1 : 1;
    }
    return n;
  }

  // Exact assignment, rows <= columns.
  function hungarian(a) {
    const n = a.length; if (!n) return [];
    const m = a[0].length, u = new Float64Array(n + 1), v = new Float64Array(m + 1), p = new Int32Array(m + 1), way = new Int32Array(m + 1);
    for (let i = 1; i <= n; i++) {
      p[0] = i; let j0 = 0; const minv = new Float64Array(m + 1).fill(Infinity), used = new Uint8Array(m + 1);
      do {
        used[j0] = 1; const i0 = p[j0]; let delta = Infinity, j1 = 0;
        for (let j = 1; j <= m; j++) if (!used[j]) {
          const c = a[i0 - 1][j - 1] - u[i0] - v[j];
          if (c < minv[j]) { minv[j] = c; way[j] = j0; }
          if (minv[j] < delta) { delta = minv[j]; j1 = j; }
        }
        for (let j = 0; j <= m; j++) if (used[j]) { u[p[j]] += delta; v[j] -= delta; } else minv[j] -= delta;
        j0 = j1;
      } while (p[j0]);
      do { const j1 = way[j0]; p[j0] = p[j1]; j0 = j1; } while (j0);
    }
    const ans = Array(n); for (let j = 1; j <= m; j++) if (p[j]) ans[p[j] - 1] = j - 1; return ans;
  }

  // One breed: limits, contributions, whole matings, allocation. locks: Map dam -> boar.
  function optimise({dams, boars, k, index, moves = () => false, cap, minM = 0, penalty = 0, limitF = 0.0625, target = {ne: 50}, locks = new Map(), limits = new Map()}) {
    const N = dams.length, S = boars.length;
    if (!N || !S) throw new Error('Need at least one boar and one dam');
    const held = new Map(); dams.forEach(d => { const b = locks.get(d); if (b) held.set(b, (held.get(b) || 0) + 1); });
    const max = boars.map(b => Math.min(N, Math.max(limits.has(b) ? limits.get(b) : cap, held.get(b) || 0)));
    const min = boars.map((b, i) => Math.min(max[i], Math.max(N >= S * minM ? minM : 0, held.get(b) || 0)));
    const room = max.reduce((a, b) => a + b, 0);
    if (room < N) throw new Error(`Boar capacity is ${room} dams but ${N} dams need mating. Raise the maximum dams per boar.`);
    if (min.reduce((a, b) => a + b, 0) > N) throw new Error('Minimum matings per boar is too high for this number of dams');
    const bal = balance({dams, boars, k, index, min, max, target}), n = roundMatings(bal.s, N, min, max);
    const left = n.map((v, i) => v - (held.get(boars[i]) || 0)), free = dams.filter(d => !locks.get(d)), slots = [];
    left.forEach((v, i) => { for (let c = 0; c < v; c++) slots.push(i); });
    // pairs at or above the F limit cost 1 extra, so they are used only when nothing else fits
    const asg = hungarian(free.map(d => slots.map(i => { const f = k(d, boars[i]); return f + (f >= limitF ? 1 : 0) + (moves(boars[i], d) ? penalty + 1e-7 : 0); })));
    const pick = new Map([...locks].filter(([d]) => dams.includes(d))); free.forEach((d, i) => pick.set(d, boars[slots[asg[i]]]));
    return {pick, n, max, bal, real: bal.value(n.map(v => v / (2 * N)))};
  }
  return {kinship, optimise, balance, contributions, hungarian};
})();
if (typeof module !== 'undefined') module.exports = Engine;
