// The PPTX scene projection: PresentationOptions → flat slide-absolute drawing
// members the core painter paints. Shapes, pictures, lines/connectors,
// groups, text, charts, graphic-frame tables, SmartArt and media frames share
// the format-neutral extraction helpers in @docen/core/geometry. Table
// styles resolve through table-style.ts (tblPr flags, the themed default
// family, tblStyleLst entries); media members carry playable browser URLs.

import {
  gradientStopPositionOf,
  measureEmu,
  SCHEME_SLOTS,
  solidFillOf,
  type ThemeColors,
} from "@docen/core/geometry";
import { transformColor, type ResolvedColor } from "@docen/core/paint";
import { browserFontMetrics, emuToPx } from "@docen/layout";
import { toUint8Array } from "@office-open/core";
import type {
  ColorTransformOptions,
  FillOptions,
  GradientStopOptions,
  SolidFillOptions,
  TextBodyOptions,
  TextListStyleOptions,
  TextStylesOptions,
} from "@office-open/core/drawing";
import type { StyleMatrixReferenceOptions } from "@office-open/core/drawing";
import { resolveRelationshipTarget } from "@office-open/core/opc";
import type {
  ColorMappingOptions,
  FontSchemeOptions,
  FormatSchemeOptions,
  ThemeOptions,
} from "@office-open/core/theme";
import { DEFAULT_COLOR_MAPPING } from "@office-open/core/theme";
import {
  DEFAULT_TEXT_STYLES,
  PLACEHOLDER_TYPE_TO_KEY,
  resolvePlaceholder,
  type LayoutDefinition,
  type MasterDefinition,
  type PresentationOptions,
  type ShapeOptions,
  type SlideChild,
  type SlideOptions,
} from "@office-open/pptx";

import { tilePaintOf } from "./blip-tile";
import { controlMembers } from "./controls";
import { IDENTITY } from "./geometry";
import { patternBackgroundOf } from "./pattern-background";
import { pictureBulletDimensionsOf, pictureSrcOf } from "./pictures";
import { regionsOf } from "./table-style";
import type { PictureBulletSource, ThemeFonts } from "./text";
import { childMembers, type ProjectedSlideMember } from "./walk";

/** One projected presentation: the slide size plus each slide's members. */
export interface ProjectedPresentation {
  /** Slide width in px (96 dpi; EMU ÷ 9525). */
  widthPx: number;
  /** Slide height in px. */
  heightPx: number;
  slides: ProjectedSlide[];
}

type TextLevelStyle = NonNullable<TextListStyleOptions["levels"]>[number];
type MasterChild = NonNullable<MasterDefinition["children"]>[number];

/** Master parts carry named placeholder references in addition to drawable
 *  children; only the latter can project onto a slide. */
function isSlideChild(child: MasterChild): child is SlideChild {
  return !("placeholder" in child) && !("placeholderShape" in child);
}

/** One projected slide. */
export interface ProjectedSlide {
  /** The slide's background paint; absent → the painter's page default. */
  background?: ProjectedSlideBackground;
  /** The slide's children with placeholder geometry and facets resolved for
   *  selection and hit testing; layout templates are excluded. */
  children: SlideChild[];
  /** Slide-absolute drawing members, paint order = document order. */
  members: ProjectedSlideMember[];
}

/** The background forms the painter renders: a solid hex, a gradient's
 *  stops with its linear angle (degrees, OOXML clockwise-from-east) or radial
 *  path, or a picture fill's data URL. */
export type ProjectedSlideBackground =
  | { kind: "solid"; color: string }
  | {
      kind: "gradient";
      stops: { color: string; position: number }[];
      angle?: number;
      path?: "shape" | "circle" | "rect";
    }
  | {
      kind: "image";
      src: string;
      tile?: {
        scale?: { x: number; y: number };
        offset?: { x: number; y: number };
        align?:
          | "top-left"
          | "top"
          | "top-right"
          | "left"
          | "center"
          | "right"
          | "bottom-left"
          | "bottom"
          | "bottom-right";
      };
    };

/** Project a parsed presentation into the paintable shape: sizes are resolved
 *  to px and every slide's children flatten into members. Pure — the input is
 *  not mutated, so callers may re-project on demand. */
export function projectPresentation(pres: PresentationOptions): ProjectedPresentation {
  const { widthPx, heightPx } = slideSizePx(pres.size);
  const size = { widthPx, heightPx };
  const pictureBulletSources = pictureBulletSourcesOf(pres);
  return {
    widthPx,
    heightPx,
    slides: (pres.slides ?? []).map((slide, index) =>
      projectSlide(
        pres,
        slide,
        (pres.firstSlideNum ?? 1) + index,
        pres.slides?.length,
        pres.masters,
        size,
        pictureBulletSources,
      ),
    ),
  };
}
export type { ProjectedSlideMember };

/** The theme bits the projection resolves against: scheme colors, the bg
 * fill style list, and the token → slot color map (the master's clrMap). */
interface ThemeContext {
  themeColors?: ThemeColors;
  formatScheme?: FormatSchemeOptions;
  themeFonts?: ThemeFonts;
  tableStyles?: Record<string, ReturnType<typeof regionsOf>>;
  fillStyles: FillOptions[];
  backgroundFillStyles: FillOptions[];
  lineStyles?: NonNullable<ThemeOptions["formatScheme"]>["lineStyles"];
  colorMapping: ColorMappingOptions;
  masterColorMapping: ColorMappingOptions;
  textStyles?: TextStylesOptions;
}

/** The theme/table-style context for a slide's owning master: its color and
 * font schemes plus the tblStyleLst entries keyed by GUID. */
function tableContextOf(
  pres: PresentationOptions,
  masterName: SlideOptions["master"],
  masters: PresentationOptions["masters"],
  slide: SlideOptions,
): ThemeContext {
  const master = masters?.find((candidate) => candidate.name === masterName) ?? masters?.[0];
  const layout = preferredLayoutOf(slide, master);
  const themeOverride = layout?.themeOverride;
  const scheme = { ...master?.theme?.colorScheme, ...themeOverride?.colorScheme };
  const fontScheme = mergeFontSchemes(master?.theme?.fontScheme, themeOverride?.fontScheme);
  const formatScheme = mergeFormatSchemes(master?.theme?.formatScheme, themeOverride?.formatScheme);
  const themeColorSlots = [...SCHEME_SLOTS, "hyperlink", "followedHyperlink"] as const;
  const themeColors: ThemeColors | undefined = scheme
    ? Object.fromEntries(
        themeColorSlots
          .map((key) => [key, themeColorOf(scheme[key])] as const)
          .filter((entry): entry is [keyof ThemeColors, string] => entry[1] !== undefined),
      )
    : undefined;
  const themeFonts = themeFontsOf(fontScheme);
  const tableStyles = pres.tableStyles?.styles?.length
    ? Object.fromEntries(
        pres.tableStyles.styles.map((style) => [
          style.styleId.toUpperCase(),
          regionsOf(style, themeColors),
        ]),
      )
    : undefined;
  const masterColorMapping = { ...DEFAULT_COLOR_MAPPING, ...master?.colorMapping };
  const colorMapping = applyColorMappingOverride(masterColorMapping, layout?.colorMappingOverride);
  return {
    themeColors,
    formatScheme,
    themeFonts,
    tableStyles,
    fillStyles: formatScheme?.fillStyles ?? [],
    backgroundFillStyles: formatScheme?.backgroundFillStyles ?? [],
    lineStyles: formatScheme?.lineStyles,
    colorMapping,
    masterColorMapping,
    textStyles: master?.textStyles ?? DEFAULT_TEXT_STYLES,
  };
}

function mergeFontSchemes(
  base: FontSchemeOptions | undefined,
  override: FontSchemeOptions | undefined,
): FontSchemeOptions | undefined {
  if (!base) return override;
  if (!override) return base;
  return {
    ...base,
    ...override,
    majorFont: { ...base.majorFont, ...override.majorFont },
    minorFont: { ...base.minorFont, ...override.minorFont },
  };
}

function mergeFormatSchemes(
  base: FormatSchemeOptions | undefined,
  override: FormatSchemeOptions | undefined,
): FormatSchemeOptions | undefined {
  if (!base) return override;
  if (!override) return base;
  return {
    ...base,
    ...override,
    fillStyles: override.fillStyles ?? base.fillStyles,
    lineStyles: override.lineStyles ?? base.lineStyles,
    effectStyles: override.effectStyles ?? base.effectStyles,
    backgroundFillStyles: override.backgroundFillStyles ?? base.backgroundFillStyles,
  };
}

function applyColorMappingOverride(
  base: ColorMappingOptions,
  override: LayoutDefinition["colorMappingOverride"],
): ColorMappingOptions {
  return override?.kind === "override" ? { ...base, ...override.colorMapping } : base;
}

/** A font scheme's non-empty faces; the Office defaults leave ea/cs empty,
 * and an empty face must fall through to the painter's default family. */
function themeFontsOf(scheme: ThemeOptions["fontScheme"]): ThemeFonts | undefined {
  if (!scheme) return undefined;
  const faces = (collection: typeof scheme.majorFont): ThemeFonts["minor"] => {
    if (!collection) return undefined;
    const face = (font: { typeface?: string } | undefined): string | undefined =>
      font?.typeface || undefined;
    const out = {
      latin: face(collection.latin),
      eastAsian: face(collection.eastAsian),
      complexScript: face(collection.complexScript),
    };
    return Object.values(out).some(Boolean) ? out : undefined;
  };
  const major = faces(scheme.majorFont);
  const minor = faces(scheme.minorFont);
  return major || minor ? { major, minor } : undefined;
}

/** One theme slot's hex (a string value or a sysClr's lastClr). */
function themeColorOf(value: string | { lastClr?: string } | undefined): string | undefined {
  if (value === undefined) return undefined;
  const hex = typeof value === "string" ? value : value.lastClr;
  return hex ? hex.replace("#", "").toUpperCase() : undefined;
}

const NAMED_SLIDE_PX = {
  "16:9": { width: 1280, height: 720 },
  "4:3": { width: 960, height: 720 },
} as const;

/** The named slide classes at 96 dpi; an explicit size resolves its EMU.
 *  Absent → 16:9 (PowerPoint's default). */
function slideSizePx(size: PresentationOptions["size"]): { widthPx: number; heightPx: number } {
  if (size === "4:3")
    return { widthPx: NAMED_SLIDE_PX["4:3"].width, heightPx: NAMED_SLIDE_PX["4:3"].height };
  if (size === "16:9" || size === undefined)
    return { widthPx: NAMED_SLIDE_PX["16:9"].width, heightPx: NAMED_SLIDE_PX["16:9"].height };
  return {
    widthPx: emuToPx(measureEmu(size.width) ?? 0),
    heightPx: emuToPx(measureEmu(size.height) ?? 0),
  };
}

function projectSlide(
  pres: PresentationOptions,
  slide: SlideOptions,
  slideNumber: number,
  slideCount: number | undefined,
  masters: PresentationOptions["masters"],
  size: { widthPx: number; heightPx: number },
  pictureBulletSources: ReadonlyMap<string, PictureBulletSource>,
): ProjectedSlide {
  const context = tableContextOf(pres, slide.master, masters, slide);
  const override = slide.colorMappingOverride;
  if (override?.kind === "override") {
    context.colorMapping = { ...context.colorMapping, ...override.colorMapping };
  } else if (override?.kind === "master") {
    context.colorMapping = context.masterColorMapping;
  }
  const background = slideBackgroundOf(slide, masters, context, size);
  const inherited = inheritedSlideChildrenOf(slide, masters);
  const children = inheritPlaceholderGeometry(slide.children ?? [], slide, masters, context);
  const textFieldContext = {
    slideNumber,
    slideCount,
    now: new Date(),
    metrics: typeof document === "undefined" ? undefined : browserFontMetrics,
    pictureBulletSources,
    ...context,
  };
  const inheritedMembers = childMembers(inherited.children, IDENTITY, [], {
    ...textFieldContext,
    pictureBulletSourcePaths: inherited.sourcePaths,
  }).map((member) => {
    delete member.sourceChildIndex;
    return member as ProjectedSlideMember;
  });
  return {
    ...(background ? { background } : {}),
    children,
    members: [
      ...inheritedMembers,
      ...childMembers(children, IDENTITY, [], {
        ...textFieldContext,
        pictureBulletSourcePaths: new Map(children.map((_, index) => [index, slide.sourcePath])),
      }),
      ...controlMembers(slide.controls ?? [], IDENTITY),
    ],
  };
}

function pictureBulletSourcesOf(pres: PresentationOptions): Map<string, PictureBulletSource> {
  const sources = new Map<string, PictureBulletSource>();
  for (const relationship of pres.passthroughRelationships ?? []) {
    if (relationship.targetMode === "External") continue;
    if (!relationship.relationshipType.endsWith("/image")) continue;
    const path = resolveRelationshipTarget(relationship.source, relationship.target);
    const raw = pres.rawParts?.find((part) => part.path.toLowerCase() === path.toLowerCase())?.data;
    if (raw === undefined || typeof raw === "string") continue;
    const bytes = toUint8Array(raw);
    const src = pictureSrcOf(bytes, pictureTypeOf(path));
    if (!src) continue;
    const dimensions = pictureBulletDimensionsOf(bytes, path);
    sources.set(`${relationship.source}\0${relationship.rId}`, {
      aspect: dimensions.width / dimensions.height,
      src,
    });
  }
  return sources;
}

function pictureTypeOf(path: string): string {
  const extension = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
  return extension === "jpeg" ? "jpg" : extension;
}

/** Layout/master shapes drawn beneath a slide. Placeholder shapes are
 * templates and do not render; layout non-placeholders always do, while the
 * master layer respects both the layout's and slide's show-master flags. */
function inheritedSlideChildrenOf(
  slide: SlideOptions,
  masters: PresentationOptions["masters"],
): { children: SlideChild[]; sourcePaths: ReadonlyMap<number, string | undefined> } {
  const owner = masters?.find((master) => master.name === slide.master) ?? masters?.[0];
  const layout = preferredLayoutOf(slide, owner);
  const layoutChildren = layout?.children ?? [];
  const masterShapes = slide.showMasterShapes !== false && layout?.showMasterShapes !== false;
  const masterChildren = masterShapes ? (owner?.children ?? []).filter(isSlideChild) : [];
  const combined = [
    ...layoutChildren.map((child) => ({ child, sourcePath: layout?.sourcePath })),
    ...masterChildren.map((child) => ({ child, sourcePath: owner?.sourcePath })),
  ].filter(({ child }) => {
    const shape = "shape" in child ? child.shape : undefined;
    return placeholderTypeOf(shape) === undefined;
  });
  return {
    children: combined.map(({ child }) => child),
    sourcePaths: new Map(combined.map(({ sourcePath }, index) => [index, sourcePath])),
  };
}

/** Resolve a slide child’s missing geometry from its layout placeholder.
 * Office resolves the layout → master placeholder chain for position,
 * shape facets, text defaults and `sz="0"`. */
function inheritPlaceholderGeometry(
  children: SlideChild[],
  slide: SlideOptions,
  masters: PresentationOptions["masters"],
  context: ThemeContext,
): SlideChild[] {
  const owner = masters?.find((master) => master.name === slide.master) ?? masters?.[0];
  const layout = preferredLayoutOf(slide, owner) ?? owner?.layouts?.[0];
  const layoutShapes = new Map<number, ShapeOptions>();
  for (const child of layout?.children ?? []) {
    if ("shape" in child && placeholderTypeOf(child.shape) !== undefined)
      layoutShapes.set(child.shape.placeholderIndex ?? 0, child.shape);
  }

  const projectChild = (child: SlideChild): SlideChild => {
    if (!("shape" in child) && !("picture" in child)) return child;
    const source = "shape" in child ? child.shape : child.picture;
    const sourceType = placeholderTypeOf(source);
    if (sourceType === undefined) return child;

    const index = source.placeholderIndex ?? 0;
    const template = layoutShapes.get(index);
    const templateType = placeholderTypeOf(template) ?? sourceType;
    const token = placeholderTypeTokenOf(templateType);
    const definition = layout?.placeholders?.[PLACEHOLDER_TYPE_TO_KEY[token]!];
    const useLayout =
      !template || definition === false || (definition?.placeholderIndex ?? 0) === index;
    const baseToken = masterPlaceholderTokenOf(token);
    const masterToken =
      owner?.placeholders?.[PLACEHOLDER_TYPE_TO_KEY[token]!] !== undefined ? token : baseToken;
    const masterPlaceholder = resolvePlaceholder(masterToken, undefined, owner);
    const layoutPlaceholder = resolvePlaceholder(token, useLayout ? layout : undefined, undefined);
    const visibility =
      masterPlaceholder.hidden || layoutPlaceholder.hidden || template?.hidden
        ? { hidden: true }
        : undefined;
    const position: Pick<ShapeOptions, "x" | "y" | "width" | "height"> = {};
    for (const field of ["x", "y", "width", "height"] as const) {
      if (source[field] !== undefined) continue;
      const inherited =
        template?.[field] ??
        layoutPlaceholder.position?.[field] ??
        masterPlaceholder.position?.[field];
      if (inherited !== undefined) position[field] = inherited;
    }

    if ("picture" in child) {
      return { ...child, picture: { ...child.picture, ...position, ...visibility } };
    }
    const { shape } = child;
    const placeholderType =
      typeof shape.placeholder === "string" ? shape.placeholder : templateType;
    const next: ShapeOptions = { ...shape, ...position, ...visibility };
    const inheritedFacets =
      masterPlaceholder.facets || layoutPlaceholder.facets
        ? { ...masterPlaceholder.facets, ...layoutPlaceholder.facets }
        : undefined;
    const facets = template
      ? {
          ...inheritedFacets,
          ...template.properties,
          style: template.style ?? inheritedFacets?.style,
          textBody: template.textBody ?? inheritedFacets?.textBody,
        }
      : inheritedFacets;
    if (facets) {
      next.properties = {
        ...(facets.geometry ? { geometry: facets.geometry } : {}),
        ...(facets.customGeometry ? { customGeometry: facets.customGeometry } : {}),
        ...(facets.fill ? { fill: facets.fill } : {}),
        ...(facets.outline ? { outline: facets.outline } : {}),
        ...(facets.effects ? { effects: facets.effects } : {}),
        ...(facets.scene3d ? { scene3d: facets.scene3d } : {}),
        ...(facets.shape3d ? { shape3d: facets.shape3d } : {}),
        ...shape.properties,
      };
      if (shape.style === undefined && facets.style) next.style = facets.style;
    }

    if (shape.textBody) {
      const inheritedStyles = placeholderTextStylesOf(
        baseToken === "body" ? "body" : placeholderType,
        context,
      );
      const templateBody = facets?.textBody;
      const furniture =
        placeholderType === "date" ||
        placeholderType === "footer" ||
        placeholderType === "slideNumber";
      const inheritableTemplateText = placeholderTextOf(templateBody);
      const inheritTemplateText =
        furniture && placeholderTextOf(shape.textBody) == null
          ? templateBody?.paragraphs?.length
            ? templateBody
            : inheritableTemplateText != null
              ? { ...templateBody, paragraphs: [inheritableTemplateText] }
              : undefined
          : undefined;
      next.textBody = {
        ...shape.textBody,
        ...inheritTemplateText,
        bodyProperties: shape.textBody.bodyProperties ?? templateBody?.bodyProperties,
        ...(shape.textBody.anchor == null &&
        (templateBody?.anchor != null || placeholderType === "centerTitle")
          ? { anchor: templateBody?.anchor ?? "center" }
          : {}),
        ...(shape.textBody.autoFit == null && templateBody?.autoFit != null
          ? { autoFit: templateBody.autoFit }
          : {}),
        listStyle: mergeTextStyles(
          shape.textBody.listStyle,
          mergeTextStyles(templateBody?.listStyle, inheritedStyles),
        ),
      };
    }

    if (
      !next.hidden &&
      (next.x === undefined ||
        next.y === undefined ||
        next.width === undefined ||
        next.height === undefined)
    ) {
      return child;
    }
    return { ...child, shape: next };
  };
  const projected = children.map(projectChild);

  const disabled: Array<"date" | "footer" | "slideNumber"> = [];
  if (slide.headerFooter?.dateTime === false) disabled.push("date");
  if (slide.headerFooter?.footer === false) disabled.push("footer");
  if (slide.headerFooter?.slideNumber === false) disabled.push("slideNumber");
  const owned = new Set<string>(
    projected.flatMap((child) => {
      const shape = "shape" in child ? child.shape : undefined;
      const key = placeholderTypeOf(shape);
      return key === "date" || key === "footer" || key === "slideNumber" ? [key] : [];
    }),
  );
  const injected = headerFooterChildrenOf(slide).filter(({ key }) => !owned.has(key));

  return [
    ...projected.filter((child) => {
      const shape = "shape" in child ? child.shape : undefined;
      const key = placeholderTypeOf(shape);
      return !disabled.includes(key as "date" | "footer" | "slideNumber");
    }),
    ...injected.map(projectChild),
  ];
}

function headerFooterChildrenOf(slide: SlideOptions): Array<SlideChild & { key: string }> {
  const hf = slide.headerFooter;
  if (!hf) return [];
  const shapes: Array<SlideChild & { key: string }> = [];
  if (hf.dateTime) {
    shapes.push({
      key: "date",
      shape: {
        placeholder: "date",
        placeholderIndex: 10,
        placeholderSize: "half",
        textBody: { paragraphs: [{ children: [{ type: "datetimeFigureOut", text: "" }] }] },
      },
    });
  }
  if (hf.footer) {
    shapes.push({
      key: "footer",
      shape: {
        placeholder: "footer",
        placeholderIndex: 11,
        placeholderSize: "quarter",
        textBody: typeof hf.footer === "string" ? { text: hf.footer } : {},
      },
    });
  }
  if (hf.slideNumber) {
    shapes.push({
      key: "slideNumber",
      shape: {
        placeholder: "slideNumber",
        placeholderIndex: 12,
        placeholderSize: "quarter",
        textBody: { paragraphs: [{ children: [{ type: "slidenum", text: "" }] }] },
      },
    });
  }
  return shapes;
}

function placeholderTextOf(body: TextBodyOptions | undefined): string | undefined {
  const paragraphs = body?.paragraphs;
  if (body?.text != null && body.text !== "") return body.text;
  return paragraphs?.flatMap((paragraph) => {
    const value = typeof paragraph === "string" ? paragraph : undefined;
    if (value != null && value !== "") return [value];
    return (typeof paragraph === "object" ? (paragraph.children ?? []) : []).flatMap((child) => {
      if (typeof child === "string") return child === "" ? [] : [child];
      if ("text" in child && child.text != null && child.text !== "") return [child.text];
      return "type" in child && child.text != null && child.text !== "" ? [child.text] : [];
    });
  })[0];
}

function preferredLayoutOf(
  slide: SlideOptions,
  owner: MasterDefinition | undefined,
): LayoutDefinition | undefined {
  const layouts = owner?.layouts ?? [];
  if (slide.layoutKey != null) {
    const keyed = layouts.find(
      (layout) => layout.layoutId != null && slide.layoutKey === `layout:${layout.layoutId}`,
    );
    if (keyed) return keyed;
  }
  if (slide.layout == null) return undefined;
  return layouts.find(
    (layout) =>
      (layout.layoutId != null && slide.layout === `layout:${layout.layoutId}`) ||
      layout.type === slide.layout ||
      layout.name === slide.layout ||
      layout.matchingName === slide.layout,
  );
}

function placeholderTypeOf(
  source: Pick<ShapeOptions, "placeholder" | "placeholderIndex"> | undefined,
) {
  if (typeof source?.placeholder === "string") return source.placeholder;
  return source?.placeholder === true || source?.placeholderIndex != null ? "object" : undefined;
}

function placeholderTypeTokenOf(placeholderType: string) {
  switch (placeholderType) {
    case "centerTitle":
      return "ctrTitle";
    case "date":
      return "dt";
    case "footer":
      return "ftr";
    case "header":
      return "hdr";
    case "slideNumber":
      return "sldNum";
    case "slideImage":
      return "sldImg";
    case "object":
      return "obj";
    case "table":
      return "tbl";
    case "diagram":
      return "dgm";
    case "picture":
      return "pic";
    default:
      return placeholderType;
  }
}

function masterPlaceholderTokenOf(layoutToken: string): string {
  switch (layoutToken) {
    case "ctrTitle":
      return "title";
    case "obj":
    case "subTitle":
    case "chart":
    case "tbl":
    case "dgm":
    case "media":
    case "clipArt":
    case "pic":
      return "body";
    default:
      return layoutToken;
  }
}

function placeholderTextStylesOf(
  key: string | undefined,
  context: ThemeContext,
): TextListStyleOptions | undefined {
  if (key === "title" || key === "ctrTitle" || key === "centerTitle") {
    const styles = context.textStyles?.title;
    if (key !== "centerTitle") return styles;
    return {
      ...styles,
      levels: styles?.levels?.map((level, index) =>
        index === 0 ? { ...level, alignment: "center" } : level,
      ),
    };
  }
  if (key === "body" || key === "subTitle") return context.textStyles?.body;
  return context.textStyles?.other;
}

function mergeTextStyles(
  explicit: TextListStyleOptions | undefined,
  inherited: TextListStyleOptions | undefined,
): TextListStyleOptions | undefined {
  if (!inherited) return explicit;
  if (!explicit) return inherited;
  const levels = Math.max(explicit.levels?.length ?? 0, inherited.levels?.length ?? 0);
  return {
    ...inherited,
    ...explicit,
    defaultParagraph: explicit.defaultParagraph ?? inherited.defaultParagraph,
    levels: Array.from(
      { length: levels },
      (_, level) =>
        mergeParagraphStyle(
          explicit.levels?.[level] ?? undefined,
          inherited.levels?.[level] ?? undefined,
        ) ?? null,
    ),
  };
}

function mergeParagraphStyle(
  explicit: TextLevelStyle | undefined,
  inherited: TextLevelStyle | undefined,
): TextLevelStyle | undefined {
  if (!inherited) return explicit;
  if (!explicit) return inherited;
  return {
    ...inherited,
    ...explicit,
    defaultRunProperties: {
      ...inherited.defaultRunProperties,
      ...explicit.defaultRunProperties,
    },
  };
}

/** The slide's background paint: its own fill/reference, or the master's
 * (slides inherit the master background when they declare none). */
function slideBackgroundOf(
  slide: SlideOptions,
  masters: PresentationOptions["masters"],
  context: ThemeContext,
  size: { widthPx: number; heightPx: number },
): ProjectedSlideBackground | undefined {
  const owner = masters?.find((master) => master.name === slide.master) ?? masters?.[0];
  const layout = preferredLayoutOf(slide, owner);
  const background = slide.background ?? layout?.background ?? owner?.background;
  if (!background) return undefined;
  if (background.fill)
    return backgroundOf(
      resolveFillColors(background.fill, undefined, context),
      size.widthPx,
      size.heightPx,
    );
  if (background.reference)
    return bgRefFill(background.reference, context, size.widthPx, size.heightPx);
  return undefined;
}

/** A p:bgRef selects fillStyleLst from 1 or bgFillStyleLst from 1001. */
function bgRefFill(
  reference: StyleMatrixReferenceOptions,
  context: ThemeContext,
  widthPx: number,
  heightPx: number,
): ProjectedSlideBackground | undefined {
  const { index } = reference;
  if (index === 0 || index === 1000) return undefined;
  const style =
    index < 1000 ? context.fillStyles[index - 1] : context.backgroundFillStyles[index - 1001];
  if (!style) return undefined;
  const phClr = styleColorOf(reference.color, context, undefined);
  return backgroundOf(resolveFillColors(style, phClr, context), widthPx, heightPx);
}

/** One EG_ColorChoice → hex: hex strings pass, scheme tokens resolve through
 * the master's color map into the theme's scheme, phClr takes the style
 * reference's color, then evaluates its color-transform list. */
function resolvedStyleColorOf(
  color: string | SolidFillOptions | undefined,
  context: ThemeContext,
  phClr: string | undefined,
): ResolvedColor | undefined {
  if (typeof color === "string") {
    const hex = color.replace("#", "").toUpperCase();
    return /^[0-9A-F]{6}$/.test(hex) ? { color: hex, alpha: 1 } : undefined;
  }
  // scRGB/hsl carry channels instead of a token — they resolve to nothing here.
  if (color && "value" in color) {
    const token = color.value;
    if (token === "phClr") return phClr ? transformColor(phClr, transformsOf(color)) : undefined;
    if (/^[0-9A-F]{6}$/i.test(token)) return transformColor(token, transformsOf(color));
    // The raw clrMap tokens spell the first four slots short (bg1/tx1/bg2/tx2);
    // the parsed color map keys them long (background1/text1/…).
    const key = LONG_COLOR_TOKEN[token] ?? token;
    const slot = context.colorMapping[key as keyof ColorMappingOptions] ?? token;
    const hex = context.themeColors?.[slot as keyof ThemeColors];
    return hex ? transformColor(hex, transformsOf(color)) : undefined;
  }
  return undefined;
}

function styleColorOf(
  color: string | SolidFillOptions | undefined,
  context: ThemeContext,
  phClr: string | undefined,
): string | undefined {
  return resolvedStyleColorOf(color, context, phClr)?.color;
}

function stylePaintOf(
  color: string | SolidFillOptions | undefined,
  context: ThemeContext,
  phClr: string | undefined,
): string | undefined {
  const resolved = resolvedStyleColorOf(color, context, phClr);
  if (!resolved) return undefined;
  if (resolved.alpha >= 1) return resolved.color;
  const raw = Number.parseInt(resolved.color, 16);
  return `rgba(${(raw >> 16) & 255}, ${(raw >> 8) & 255}, ${raw & 255}, ${resolved.alpha})`;
}

/** The clrMap's short slot spellings → the parsed color map's long keys. */
const LONG_COLOR_TOKEN: Record<string, string> = {
  bg1: "background1",
  tx1: "text1",
  bg2: "background2",
  tx2: "text2",
};

/** Replace every phClr/scheme color in a style-matrix fill with its resolved
 * hex (a shallow structural walk — the fill shapes the projection reads). */
function resolveFillColors(
  fill: FillOptions,
  phClr: string | undefined,
  context: ThemeContext,
): FillOptions {
  if (typeof fill === "string") return fill;
  if (fill.type === "solid") {
    return {
      ...fill,
      color: stylePaintOf(fill.color, context, phClr) ?? fill.color,
    };
  }
  if (fill.type === "gradient") {
    const resolveStops = (stops: readonly GradientStopOptions[]): GradientStopOptions[] =>
      stops.map((stop) => ({
        ...stop,
        color: stylePaintOf(stop.color, context, phClr) ?? stop.color,
      }));
    if ("options" in fill) {
      return {
        type: "gradient",
        options: { ...fill.options, stops: resolveStops(fill.options.stops ?? []) },
      };
    }
    return { ...fill, stops: resolveStops(fill.stops) };
  }
  if (fill.type === "pattern") {
    return {
      ...fill,
      foregroundColor: stylePaintOf(fill.foregroundColor, context, phClr) ?? fill.foregroundColor,
      backgroundColor: stylePaintOf(fill.backgroundColor, context, phClr) ?? fill.backgroundColor,
    };
  }
  return fill;
}

/** A SolidFillOptions wrapper or raw EG_ColorChoice → the resolver. */
function transformsOf(
  color: string | SolidFillOptions | undefined,
): ColorTransformOptions | undefined {
  return typeof color === "object" ? color.transforms : undefined;
}

/** A p:bg fill → the projected paint; exotic fills keep the painter's default. */
function backgroundOf(
  fill: FillOptions,
  widthPx: number,
  heightPx: number,
): ProjectedSlideBackground | undefined {
  if (typeof fill === "string") {
    const color = backgroundColorOf(fill);
    return color ? { kind: "solid", color } : undefined;
  }
  if (fill.type === "solid") {
    const color = backgroundColorOf(fill.color);
    return color ? { kind: "solid", color } : undefined;
  }
  if (fill.type === "gradient") {
    const opts = "options" in fill ? fill.options : fill;
    // Stop colors follow the core color shape (a hex string or a
    // {value} record) — not the docen solid-fill wrapper solidFillOf reads.
    const stopColor = (color: GradientStopOptions["color"]) => {
      if (typeof color === "string") {
        const paint = color.trim();
        if (/^rgba\(/i.test(paint)) return paint;
        return paint.replace("#", "").toUpperCase();
      }
      if (!color || !("value" in color) || typeof color.value !== "string") return undefined;
      return color.value.replace("#", "").toUpperCase();
    };
    const stops = (opts.stops ?? [])
      .map((stop) => ({
        color: stopColor(stop.color) ?? "",
        position: gradientStopPositionOf(stop.position),
      }))
      .filter((stop) => stop.color !== "");
    if (stops.length < 2) return undefined;
    // The shorthand carries angle/path at the top level; the full options
    // form nests them inside shade (linear vs path).
    const shorthand = "options" in fill ? undefined : fill;
    const shade = opts && typeof opts === "object" && "shade" in opts ? opts.shade : undefined;
    const angle = shorthand?.angle ?? (shade && "angle" in shade ? shade.angle : undefined);
    const path = shorthand?.path ?? (shade && "path" in shade ? shade.path : undefined);
    return {
      kind: "gradient",
      stops,
      ...(angle !== undefined ? { angle } : {}),
      ...(path ? { path } : {}),
    };
  }
  if (fill.type === "blip") {
    const src = pictureSrcOf(fill.data, fill.imageType);
    if (!src) return undefined;
    if (!fill.tile) return { kind: "image", src };
    return {
      kind: "image",
      src,
      tile: tilePaintOf(fill.tile),
    };
  }
  if (fill.type === "pattern") {
    const src = patternBackgroundOf(fill, widthPx, heightPx);
    return src ? { kind: "image", src } : undefined;
  }
  return undefined;
}

/** A resolved fill color may now carry alpha as CSS rgba(); hex stays the
 *  painter's canonical RRGGBB form. */
function backgroundColorOf(value: string | SolidFillOptions): string | undefined {
  if (typeof value === "string") {
    if (/^rgba\(/i.test(value)) return value;
  }
  return solidFillOf(value);
}
