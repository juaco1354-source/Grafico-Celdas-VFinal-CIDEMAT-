/**
 * Brent's method for root finding.
 * Finds a root of function f in the interval [lower, upper].
 */
export function brent(f: (x: number) => number, lower: number, upper: number, tol: number = 1e-8): number {
  let a = lower, b = upper, c = a, fa = f(a), fb = f(b), fc = fa;
  
  // If the interval doesn't bracket a root, return the one closest to zero
  if (fa * fb >= 0) {
    return Math.abs(fa) < Math.abs(fb) ? a : b;
  }

  let d = b - a, e = d;
  
  for (let i = 0; i < 100; i++) {
    if (fb * fc > 0) {
      c = a; fc = fa; d = b - a; e = d;
    }
    
    if (Math.abs(fc) < Math.abs(fb)) {
      a = b; b = c; c = a;
      fa = fb; fb = fc; fc = fa;
    }
    
    const m = 0.5 * (c - b);
    if (Math.abs(m) <= tol || fb === 0) return b;

    if (Math.abs(e) >= tol && Math.abs(fa) > Math.abs(fb)) {
      const s = fb / fa;
      let p, q;
      
      if (a === c) {
        p = 2 * m * s;
        q = 1 - s;
      } else {
        q = fa / fc;
        const r = fb / fc;
        p = s * (2 * m * q * (q - r) - (b - a) * (r - 1));
        q = (q - 1) * (r - 1) * (s - 1);
      }
      
      if (p > 0) q = -q;
      p = Math.abs(p);
      
      if (2 * p < Math.min(3 * m * q - Math.abs(tol * q), Math.abs(e * q))) {
        e = d; d = p / q;
      } else {
        d = m; e = d;
      }
    } else {
      d = m; e = d;
    }
    
    a = b; fa = fb;
    if (Math.abs(d) > tol) b += d;
    else b += (m > 0 ? tol : -tol);
    fb = f(b);
  }
  
  return b;
}

/**
 * Generates a dense array of numbers between start and end.
 */
export function linspace(start: number, end: number, num: number): number[] {
  const step = (end - start) / (num - 1);
  return Array.from({ length: num }, (_, i) => start + step * i);
}
