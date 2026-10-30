// Effect projection source: parsed DrawingML uses either the legacy flat
// effect list or the structured effect DAG. This helper gives renderers one
// payload while preserving an outer shadow declared inside a nested container.

type RecordValue = Record<string, unknown>;

interface EffectCarrier {
  effects?: unknown;
  effectDag?: unknown;
}

function isRecord(value: unknown): value is RecordValue {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function outerShadowIn(value: unknown): RecordValue | undefined {
  if (!isRecord(value)) return undefined;
  if (isRecord(value.outerShadow)) return value.outerShadow;
  const containers = Array.isArray(value.containers) ? value.containers : [];
  for (const container of containers) {
    const shadow = outerShadowIn(container);
    if (shadow) return shadow;
  }
  return undefined;
}

export function effectPayloadOf(carrier: EffectCarrier | undefined): unknown {
  if (!isRecord(carrier?.effectDag)) return carrier?.effects;
  const shadow = outerShadowIn(carrier.effectDag);
  return shadow ? { ...carrier.effectDag, outerShadow: shadow } : carrier.effectDag;
}
