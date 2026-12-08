import type { LayoutDrawingMember, LayoutSmartArtNode } from "@docen/layout";

// Stable SmartArt fallback: the common layout families get real shapes and
// connections; unknown families use an evenly distributed grid. This is not
// PowerPoint's DGM constraint solver, but it keeps parsed decks readable and
// the frame selectable rather than dropping SmartArt on the floor.

type SmartArtMember = Extract<LayoutDrawingMember, { kind: "smartArt" }>;

export interface SmartArtNodeBox {
  x: number;
  y: number;
  width: number;
  height: number;
  text: string;
  fill: string;
  bevel?: LayoutSmartArtNode["bevel"];
  /** Paint/projection glyph size, px. Layout-specific families carry the
   *  PowerPoint default; generic fallbacks keep the old box-derived size. */
  fontSize?: number;
  /** Layout-specific text anchoring; generic fallback boxes keep the old
   *  inset-top-left projection. */
  textAnchor?: "left" | "center";
}

const ACCENTS = ["4472C4", "ED7D31", "70AD47", "FFC000", "5B9BD5", "A5A5A5"];
const CHILD_FILL = "8FAADC";

export const nodesOf = (nodes: readonly LayoutSmartArtNode[] | undefined): LayoutSmartArtNode[] =>
  Array.isArray(nodes) ? nodes : [];

const flatNodesOf = (nodes: readonly LayoutSmartArtNode[]): LayoutSmartArtNode[] =>
  nodes.flatMap((node) => [node, ...flatNodesOf(node.children ?? [])]);

const textOf = (node: LayoutSmartArtNode, index: number): string =>
  node.text || `Item ${index + 1}`;

const fillOf = (node: LayoutSmartArtNode, index: number): string =>
  node.fill ?? ACCENTS[index % ACCENTS.length]!;

export function familyOf(
  layout: string | undefined,
): "process" | "cycle" | "hierarchy" | "list" | "grid" {
  const family = layout?.toLowerCase() ?? "";
  if (family.includes("process") || family.includes("chevron") || family.includes("arrow"))
    return "process";
  if (family.includes("cycle") || family.includes("radial") || family.includes("venn"))
    return "cycle";
  if (family.includes("hierarchy") || family.includes("orgchart")) return "hierarchy";
  if (family.includes("list")) return "list";
  if (family.endsWith("/default") || family === "default") return "list";
  return "grid";
}

const isHierarchy = (family: string): boolean => family === "hierarchy";

function leavesOf(nodes: readonly LayoutSmartArtNode[]): number {
  if (nodes.length === 0) return 1;
  return nodes.reduce(
    (sum, node) => sum + (node.children?.length ? leavesOf(node.children) : 1),
    0,
  );
}

function depthOf(nodes: readonly LayoutSmartArtNode[]): number {
  if (nodes.length === 0) return 0;
  return 1 + Math.max(0, ...nodes.map((node) => depthOf(node.children ?? [])));
}

interface SmartArtLink {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  bendY?: number;
}

interface OrganizationBranch {
  node: LayoutSmartArtNode;
  children: OrganizationPlacement[];
  rows: OrganizationRow[];
  reportOffset: number;
  firstReportRow?: OrganizationRow;
}

interface OrganizationPlacement {
  branch: OrganizationBranch;
  x: number;
  row: number;
}

interface OrganizationRow {
  left: number;
  right: number;
}

const ORGANIZATION_GAP = 0.21;
const ORGANIZATION_STRIDE = 1 + ORGANIZATION_GAP;

function includeOrganizationRows(rows: OrganizationRow[], placement: OrganizationPlacement): void {
  for (const [index, bounds] of placement.branch.rows.entries()) {
    const row = placement.row + index;
    const left = placement.x + bounds.left;
    const right = placement.x + bounds.right;
    const current = rows[row];
    rows[row] = current
      ? { left: Math.min(current.left, left), right: Math.max(current.right, right) }
      : { left, right };
  }
}

function organizationSeparation(
  left: readonly OrganizationRow[],
  right: readonly OrganizationRow[],
): number {
  let distance = 0;
  for (let row = 0; row < Math.min(left.length, right.length); row++) {
    distance = Math.max(distance, left[row]!.right - right[row]!.left + ORGANIZATION_STRIDE);
  }
  return distance;
}

function organizationRow(branches: readonly OrganizationBranch[]): OrganizationPlacement[] {
  const rows: OrganizationRow[] = [];
  const placements = branches.map((branch) => {
    const placement = { branch, x: organizationSeparation(rows, branch.rows), row: 0 };
    includeOrganizationRows(rows, placement);
    return placement;
  });
  const center = (placements.at(-1)?.x ?? 0) / 2;
  for (const placement of placements) placement.x -= center;
  return placements;
}

function organizationAssistants(branches: readonly OrganizationBranch[]): OrganizationPlacement[] {
  if (branches.length === 0) return [];
  if (branches.length === 1) {
    return [{ branch: branches[0]!, x: -ORGANIZATION_STRIDE / 2, row: 1 }];
  }
  const split = Math.ceil(branches.length / 2);
  const left = organizationRow(branches.slice(0, split));
  const right = organizationRow(branches.slice(split));
  const leftEdge = Math.max(
    ...left.map(({ branch, x }) => x + (branch.firstReportRow?.right ?? 0)),
  );
  const rightEdge = Math.min(
    ...right.map(({ branch, x }) => x + (branch.firstReportRow?.left ?? 0)),
  );
  const leftRows: OrganizationRow[] = [];
  const rightRows: OrganizationRow[] = [];
  for (const placement of left) includeOrganizationRows(leftRows, placement);
  for (const placement of right) includeOrganizationRows(rightRows, placement);
  const leftShift = -ORGANIZATION_STRIDE - leftEdge;
  const rightShift = Math.max(
    ORGANIZATION_STRIDE - rightEdge,
    leftShift + organizationSeparation(leftRows, rightRows),
  );
  for (const placement of left) placement.x += leftShift;
  for (const placement of right) placement.x += rightShift;
  const placements = [...left, ...right];
  for (const placement of placements) placement.row = 1;
  return placements;
}

function organizationBranch(node: LayoutSmartArtNode, root = false): OrganizationBranch {
  const assistants: OrganizationBranch[] = [];
  const reports: OrganizationBranch[] = [];
  for (const child of node.children ?? []) {
    const branches = child.role === "assistant" ? assistants : reports;
    branches.push(organizationBranch(child));
  }
  const shallow = [...assistants, ...reports].every((branch) => branch.rows.length === 1);
  const initialStack = !root && node.branch === "initial" && shallow;
  const indent = node.role === "assistant" || assistants.length > 0 ? 0.65 : 0.25;
  let reportOffset = 0;
  if (node.branch === "left") reportOffset = -indent;
  if (node.branch === "right" || initialStack) reportOffset = indent;
  let rowLength = reports.length;
  if (node.branch === "hanging") rowLength = 2;
  if (reportOffset !== 0) rowLength = 1;

  const rows: OrganizationRow[] = [{ left: 0, right: 0 }];
  const children = organizationAssistants(assistants);
  for (const child of children) includeOrganizationRows(rows, child);
  let firstReportRow: OrganizationRow | undefined;
  for (let index = 0; index < reports.length; index += rowLength) {
    const group = organizationRow(reports.slice(index, index + rowLength));
    const row = rows.length;
    for (const child of group) {
      child.x += reportOffset;
      child.row = row;
      children.push(child);
      includeOrganizationRows(rows, child);
    }
    if (index === 0 && group.length > 1) {
      firstReportRow = { left: group[0]!.x, right: group.at(-1)!.x };
    }
  }
  return { node, children, rows, reportOffset, firstReportRow };
}

function organizationBoxes(
  member: SmartArtMember,
  nodes: readonly LayoutSmartArtNode[],
): { boxes: SmartArtNodeBox[]; links: SmartArtLink[] } {
  const roots = organizationRow(nodes.map((node) => organizationBranch(node, true)));
  const rows: OrganizationRow[] = [];
  for (const root of roots) includeOrganizationRows(rows, root);
  const min = Math.min(...rows.map((row) => row.left));
  const max = Math.max(...rows.map((row) => row.right));
  const heightRatio = 0.5;
  const boundsHeight = rows.length * heightRatio + (rows.length - 1) * ORGANIZATION_GAP;
  const width = Math.min(member.width / (max - min + 1), member.height / boundsHeight);
  if (width <= 0) return { boxes: [], links: [] };
  const height = width * heightRatio;
  const rowHeight = width * (heightRatio + ORGANIZATION_GAP);
  const left = (member.width - (max + min) * width) / 2;
  const top = (member.height - boundsHeight * width) / 2;
  const boxes: SmartArtNodeBox[] = [];
  const links: SmartArtLink[] = [];

  function place(branch: OrganizationBranch, x: number, row: number): SmartArtNodeBox {
    const { node, children, reportOffset } = branch;
    const center = left + x * width;
    const box = {
      x: center - width / 2,
      y: top + row * rowHeight,
      width,
      height,
      text: textOf(node, boxes.length),
      fill: fillOf(node, 0),
      ...(node.bevel ? { bevel: node.bevel } : {}),
      fontSize: width * 0.135,
    };
    boxes.push(box);

    let leftAssistant: OrganizationPlacement | undefined;
    let rightAssistant: OrganizationPlacement | undefined;
    for (const child of children) {
      if (child.branch.node.role !== "assistant") continue;
      if (child.x <= -0.5) leftAssistant = child;
      if (child.x >= 0.5) rightAssistant ??= child;
    }
    for (const child of children) {
      const target = place(child.branch, x + child.x, row + child.row);
      const side =
        child === leftAssistant ||
        child === rightAssistant ||
        (child.branch.node.role !== "assistant" && Math.abs(reportOffset) >= 0.5);
      const link = { x1: center, y1: box.y + height, x2: target.x + width / 2, y2: target.y };
      if (side) {
        link.x2 = child.x < 0 ? target.x + width : target.x;
        link.y2 += height / 2;
        links.push({ ...link, bendY: link.y2 });
      } else {
        links.push(link);
      }
    }
    return box;
  }

  for (const root of roots) place(root.branch, root.x, 0);
  return { boxes, links };
}

export function smartArtBoxes(member: SmartArtMember): {
  boxes: SmartArtNodeBox[];
  links: SmartArtLink[];
} {
  const nodes = nodesOf(member.nodes);
  if (nodes.length === 0) return { boxes: [], links: [] };
  const family = familyOf(member.layout);
  const gap = Math.min(18, Math.max(8, member.width * 0.03));

  if (/^orgchart\d*$/i.test(member.layout ?? "")) return organizationBoxes(member, nodes);

  if (member.layout === "hProcess9") {
    const center = member.height * 0.46;
    const slot = member.width / (nodes.length + 1);
    return {
      boxes: nodes.map((node, index) => ({
        x: (index + 1) * slot - member.width * 0.24,
        y: center - member.height * 0.17,
        width: member.width * 0.28,
        height: member.height * 0.35,
        text: textOf(node, index),
        fill: fillOf(node, index),
        fontSize: member.height * 0.204,
        textAnchor: "center",
      })),
      links: [],
    };
  }

  if (member.layout === "pList2") {
    const flat = flatNodesOf(nodes);
    return {
      boxes: flat.map((node, index) => ({
        x: member.width * (index === 0 ? 0.077 : 0.085),
        y: member.height * (index === 0 ? 0.51 : 0.765),
        width: member.width * 0.84,
        height: member.height * (index === 0 ? 0.15 : 0.12),
        text: index === 0 ? textOf(node, index) : `• ${textOf(node, index)}`,
        fill: fillOf(node, index),
        fontSize: member.height * (index === 0 ? 0.15 : 0.118),
        textAnchor: "left",
      })),
      links: [],
    };
  }

  if (family === "process") {
    const width = Math.max(24, (member.width - gap * (nodes.length - 1)) / nodes.length);
    const height = Math.min(84, member.height * 0.48);
    const y = (member.height - height) / 2;
    return {
      boxes: nodes.map((node, index) => ({
        x: index * (width + gap),
        y,
        width,
        height,
        text: textOf(node, index),
        fill: fillOf(node, index),
        fontSize: Math.max(10, Math.min(15, width / 8, height / 3)),
      })),
      links: [],
    };
  }

  if (family === "list") {
    const nodes = flatNodesOf(nodesOf(member.nodes));
    const height = Math.max(24, (member.height - gap * (nodes.length - 1)) / nodes.length);
    const width = Math.min(520, member.width);
    const x = (member.width - width) / 2;
    return {
      boxes: nodes.map((node, index) => ({
        x,
        y: index * (height + gap),
        width,
        height,
        text: textOf(node, index),
        fill: fillOf(node, index),
        fontSize: Math.max(10, Math.min(15, width / 8, height / 3)),
      })),
      links: [],
    };
  }

  if (family === "cycle") {
    const width = Math.min(150, Math.max(48, member.width / 3 - gap));
    const height = Math.min(84, Math.max(36, member.height / 3 - gap));
    const cx = member.width / 2;
    const cy = member.height / 2;
    const rx = Math.max(0, (member.width - width) / 2);
    const ry = Math.max(0, (member.height - height) / 2);
    return {
      boxes: nodes.map((node, index) => {
        const angle = -Math.PI / 2 + (index / nodes.length) * Math.PI * 2;
        return {
          x: cx + Math.cos(angle) * rx - width / 2,
          y: cy + Math.sin(angle) * ry - height / 2,
          width,
          height,
          text: textOf(node, index),
          fill: fillOf(node, index),
          fontSize: Math.max(10, Math.min(15, width / 8, height / 3)),
        };
      }),
      links: [],
    };
  }

  if (isHierarchy(family)) {
    const boxes: SmartArtNodeBox[] = [];
    const links: { x1: number; y1: number; x2: number; y2: number }[] = [];
    const levels = Math.max(1, depthOf(nodes));
    const slots = leavesOf(nodes);
    const slotWidth = member.width / slots;
    const width = Math.min(170, slotWidth - gap);
    const height = Math.max(28, Math.min(68, (member.height - gap * (levels - 1)) / levels));

    const place = (node: LayoutSmartArtNode, level: number, from: number, to: number): number => {
      const children = node.children ?? [];
      const childFrom = from;
      let cursor = childFrom;
      const childCenters: number[] = [];
      for (const child of children) {
        const span = leavesOf([child]);
        const center = place(child, level + 1, cursor, cursor + span - 1);
        childCenters.push(center);
        cursor += span;
      }
      const slot = (from + to) / 2;
      const x = slot * slotWidth + (slotWidth - width) / 2;
      const y = level * (height + gap);
      const index = boxes.length;
      boxes.push({
        x,
        y,
        width,
        height,
        text: textOf(node, index),
        fill: node.fill ?? (children.length > 0 ? ACCENTS[0]! : CHILD_FILL),
        fontSize: Math.max(10, Math.min(15, width / 8, height / 3)),
      });
      for (const childCenter of childCenters) {
        links.push({
          x1: x + width / 2,
          y1: y + height,
          x2: childCenter,
          y2: y + height + gap,
        });
      }
      return x + width / 2;
    };

    let cursor = 0;
    for (const node of nodes) {
      const span = leavesOf([node]);
      place(node, 0, cursor, cursor + span - 1);
      cursor += span;
    }
    return { boxes, links };
  }

  const columns = Math.min(nodes.length, Math.max(1, Math.ceil(Math.sqrt(nodes.length))));
  const rows = Math.ceil(nodes.length / columns);
  const width = Math.max(32, (member.width - gap * (columns - 1)) / columns);
  const height = Math.max(28, (member.height - gap * (rows - 1)) / rows);
  return {
    boxes: nodes.map((node, index) => {
      const column = index % columns;
      const row = Math.floor(index / columns);
      const rowItems = Math.min(columns, nodes.length - row * columns);
      const rowWidth = rowItems * width + (rowItems - 1) * gap;
      return {
        x: (member.width - rowWidth) / 2 + column * (width + gap),
        y: row * (height + gap),
        width,
        height,
        text: textOf(node, index),
        fill: fillOf(node, index),
        fontSize: Math.max(10, Math.min(15, width / 8, height / 3)),
      };
    }),
    links: [],
  };
}
