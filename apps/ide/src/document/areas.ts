import type { Area, Position } from "@xlsx-copilot/core";

export function contains(area: Area, { row, col }: Position): boolean {
  return row >= area.top && row <= area.bottom && col >= area.left && col <= area.right;
}

export function covers(outer: Area, inner: Area): boolean {
  return outer.top <= inner.top && outer.bottom >= inner.bottom && outer.left <= inner.left && outer.right >= inner.right;
}

export function intersects(a: Area, b: Area): boolean {
  return a.left <= b.right && b.left <= a.right && a.top <= b.bottom && b.top <= a.bottom;
}
