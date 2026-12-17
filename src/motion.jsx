// Calm screen (Dec 2026): no reveal fades, tilts, count-ups or step pictures. Operators said the screen was too busy.
// The exports stay so existing imports keep working; the pictures render nothing and numbers show their value at once.
import React from 'react';

// Kept for callers; there is no per-render work any more (no thumbs, reveals, tilt or scroll listeners)
export function useMotion() {}

// A number shown straight away, in Indian grouping (from0 is accepted and ignored)
// eslint-disable-next-line no-unused-vars
export function Num({ v, from0 = false }) {
  return <>{Math.round(Number(v) || 0).toLocaleString('en-IN')}</>;
}

// The 3D classroom and the per-step scenes were hidden on screen; they now render nothing at all
export function Seats3D() { return null; }
export function Scene() { return null; }

// A check mark (or, when someone has no seat, an exclamation mark)
export const DoneMark = ({ bad = false }) => (
  <span className={`donemark ${bad ? 'bad' : ''}`} aria-hidden="true">
    <svg viewBox="0 0 52 52" width="56" height="56"><circle cx="26" cy="26" r="23" />{bad ? <path d="M26 14v15M26 37v.5" /> : <path d="M15 27l7 7 15-16" />}</svg>
  </span>
);
