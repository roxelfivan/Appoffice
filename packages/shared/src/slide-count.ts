export const MIN_SLIDE_COUNT = 3;
export const MAX_SLIDE_COUNT = 80;
export const DEFAULT_SLIDE_COUNT = 8;

export function clampSlideCount(count: number): number {
  if (!Number.isFinite(count)) return DEFAULT_SLIDE_COUNT;
  return Math.min(
    MAX_SLIDE_COUNT,
    Math.max(MIN_SLIDE_COUNT, Math.round(count)),
  );
}
