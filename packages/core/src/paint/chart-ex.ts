import type { LayoutDrawingMember } from "@docen/layout";
import { Group, Rect, Text, type IGroup } from "leafer-ui";

type ChartExMember = Extract<LayoutDrawingMember, { kind: "chartEx" }>;
type RecordValue = Record<string, unknown>;

function isRecord(value: unknown): value is RecordValue {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function textOf(value: unknown): string | undefined {
  if (typeof value === "string") return value;
  if (!isRecord(value)) return undefined;
  if (typeof value.text === "string") return value.text;
  if (typeof value.value === "string") return value.value;
  return undefined;
}

function titleOf(value: unknown): string {
  if (!isRecord(value)) return "ChartEx";
  const title =
    textOf(value.title) ?? textOf(isRecord(value.chart) ? value.chart.title : undefined);
  if (title) return title;
  if (isRecord(value.dashboard)) return "Dashboard";
  return "ChartEx";
}

/** Paint the stable editor fallback for a ChartEx model.
 *
 * ChartEx uses a different data contract from ChartSpace and must not be
 * coerced into the ordinary chart painter. The source model remains intact;
 * this member gives the editor a visible, selectable surface until a full
 * ChartEx plot renderer is available. */
export function paintChartExMember(tree: IGroup, member: ChartExMember): void {
  const frame = new Group({ x: member.x, y: member.y, width: member.width, height: member.height });
  frame.add(
    new Rect({
      x: 0,
      y: 0,
      width: member.width,
      height: member.height,
      fill: "#F3F4F6",
      stroke: "#94A3B8",
      strokeWidth: 1,
      cornerRadius: 4,
    }),
  );
  frame.add(
    new Text({
      x: 8,
      y: Math.max(6, member.height / 2 - 10),
      width: Math.max(12, member.width - 16),
      height: 20,
      text: titleOf(member.chartEx),
      fontSize: Math.max(10, Math.min(16, member.width / 12)),
      fill: "#475569",
      textAlign: "center",
      verticalAlign: "middle",
      overflow: "ellipsis",
    }),
  );
  tree.add(frame);
}
