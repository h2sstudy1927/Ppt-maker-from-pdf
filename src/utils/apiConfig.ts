/**
 * API endpoint helper for Alexandria Studio.
 *
 * Supports three deployment modes without exposing secret keys to the client:
 * 1. Local / AI Studio / Cloud Run full-stack server (same-origin `/api/*`).
 * 2. Static GitHub Pages (`*.github.io`) with an external Express backend URL
 *    provided at build time via `VITE_API_BASE_URL`.
 * 3. Pure static GitHub Pages without a remote backend — skips `/api/*` network
 *    calls cleanly (zero 404 console errors) and routes Command Prompt operations
 *    to the deterministic client-side engine.
 */

const RAW_BASE_URL = (import.meta.env.VITE_API_BASE_URL ?? '').trim();

export function getApiBaseUrl(): string {
  if (!RAW_BASE_URL) return '';
  return RAW_BASE_URL.replace(/\/+$/, '');
}

export function isStaticOnlyHost(): boolean {
  if (getApiBaseUrl()) return false;
  if (typeof window === 'undefined') return false;
  const host = window.location.hostname.toLowerCase();
  return (
    host.endsWith('.github.io') ||
    host === 'github.io' ||
    window.location.protocol === 'file:'
  );
}

export function hasBackendApi(): boolean {
  return !isStaticOnlyHost();
}

export function buildApiUrl(routePath: string): string {
  const normalized = routePath.startsWith('/') ? routePath : `/${routePath}`;
  const base = getApiBaseUrl();
  return base ? `${base}${normalized}` : normalized;
}
