import type { FooterBoxes, Footers } from './footers';
import type { MasterTheme } from './themes';
import type { ListMarker } from './lists';
import type { TextEdit } from './edit-text';
import type { FontColorScheme, FontPalette } from './font-colors';

export interface Presentation {
  width: number;
  height: number;
  slides: Slide[];
}

export interface Frame {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number;
  flipX: boolean;
  flipY: boolean;
}

export interface TextStyle {
  size: number;
  font: string;
  eastAsianFont?: string;
  fontRef?: string;
  eastAsianRef?: string;
  color: string;
  colorScheme?: FontColorScheme;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  baseline?: number;
  spacing?: number;
  kerning?: number;
  caps?: 'none' | 'all' | 'small';
  highlight?: string | null;
}

export interface TextRun {
  field?: string;
  text: string;
  style: TextStyle;
}

export interface Paragraph {
  runs: TextRun[];
  defaultStyle?: TextStyle;
  style: TextStyle;
  align: CanvasTextAlign | 'justify' | 'distributed';
  before: number;
  after: number;
  lineSpacing?: { value: number; relative: boolean };
  indent: number;
  firstLineIndent: number;
  rightIndent: number;
  level?: number;
  list?: ListMarker | null;
  markerStyle?: Partial<TextStyle>;
  bullet?: TextRun;
  tabs?: number[];
  tabSize?: number;
}

export interface TextBody {
  /** Resolved list-level defaults, separate from paragraph and run overrides. */
  levels?: Paragraph[];
  direction?: 'horz' | 'eaVert' | 'vert' | 'vert270';
  paragraphs: Paragraph[];
  padding: [top: number, right: number, bottom: number, left: number];
  anchor: string;
  columns?: number;
  columnGap?: number;
  rtlColumns?: boolean;
  wrap: boolean;
  clip?: boolean;
  fontScale?: number;
  lineReduction?: number;
}

export type Insets = [left: number, top: number, right: number, bottom: number];

export interface ImageFill {
  kind: 'image';
  image: HTMLImageElement;
  /** Backgrounds reference either a new upload or an existing part in the current package. */
  embedded?: EmbeddedPicture;
  mediaPart?: string;
  opacity?: number;
  crop: Insets;
  inset: Insets;
  tile?: { scaleX: number; scaleY: number; x: number; y: number; alignment: string; flip: string };
}

type GradientStops = { offset: number; color: string }[];
export type Fill = { kind: 'solid'; color: string } | ImageFill | {
  kind: 'linear';
  angle: number;
  scaled: boolean;
  fixed?: boolean;
  stops: GradientStops;
} | { kind: 'path'; path: 'circle' | 'rect'; focus: Insets; stops: GradientStops; fixed?: boolean }
  | { kind: 'pattern'; preset: string; foreground: string; background: string };

export interface OuterEffect {
  color: string;
  blur: number;
  x: number;
  y: number;
  rotate: boolean;
}

export interface LineEnd {
  type: 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow';
  length: number;
  width: number;
}

export interface Stroke {
  color: string;
  width: number;
  dash: number[];
  cap: CanvasLineCap;
  start?: LineEnd;
  end?: LineEnd;
}

export type Point = [x: number, y: number];

export type PathCommand = { kind: 'move' | 'line'; point: Point }
  | { kind: 'quad'; control: Point; point: Point }
  | { kind: 'cubic'; first: Point; second: Point; point: Point }
  | { kind: 'arc'; center: Point; radii: Point; start: number; end: number }
  | { kind: 'close' };

export interface ShapePath {
  commands: PathCommand[];
  fill: boolean;
  stroke: boolean;
}

export interface Attachment { target: string; site: number }
export interface Shape {
  /** Inherited layout instructions. Never part of the slide's text content. */
  prompt?: TextBody;
  connector?: { start?: Attachment; end?: Attachment };
  kind: 'shape';
  frame: Frame;
  geometry: string;
  adjustments?: Readonly<Record<string, number>>;
  customGeometry?: Element;
  paths?: ShapePath[];
  textBounds?: Pick<Frame, 'x' | 'y' | 'width' | 'height'>;
  textTransform?: Frame;
  fill?: Fill;
  inheritFill?: boolean;
  stroke?: Stroke;
  text?: TextBody;
  textEdits?: readonly TextEdit[];
  effects?: OuterEffect[];
  editableText?: boolean;
  textBox?: boolean;
}

export interface EmbeddedPicture { data: ArrayBuffer; extension: 'png' | 'jpeg' }

export interface Picture {
  geometry?: string;
  adjustments?: Shape['adjustments'];
  kind: 'picture';
  frame: Frame;
  fill: ImageFill;
  effects?: OuterEffect[];
  embedded?: EmbeddedPicture;
}

export interface Group {
  kind: 'group';
  frame: Frame;
  children: SlideObject[];
  fill?: Fill;
  inheritFill?: boolean;
  effects?: OuterEffect[];
  childFrame: { x: number; y: number; width: number; height: number };
  diagramPart?: string;
  diagramFallback?: boolean;
  ungroupable?: boolean;
}

export interface TableCell {
  row: number;
  column: number;
  rowSpan: number;
  colSpan: number;
  source?: { row: number; column: number };
  mergedFrom?: TableCell[];
  fillChanged?: boolean;
  editableText?: boolean;
  textEdits?: readonly TextEdit[];
  x: number;
  y: number;
  width: number;
  height: number;
  fill?: Fill;
  text?: TextBody;
}

export interface TableBand { size: number; source?: number }
export interface TableBorder { stroke?: Stroke; edited?: boolean }
export interface TableGrid {
  rows: TableBand[];
  columns: TableBand[];
  horizontal: TableBorder[][];
  vertical: TableBorder[][];
  incomplete?: boolean;
  structural?: boolean;
  borderChanged?: boolean;
}

export interface Table {
  grid: TableGrid;
  kind: 'table';
  frame: Frame;
  fill?: Fill;
  cells: TableCell[];
  edges: { x1: number; y1: number; x2: number; y2: number; stroke: Stroke }[];
}

export interface ChartSeries {
  name: string;
  color: string;
  pointColors: (string | undefined)[];
  values: (number | null)[];
  markers: boolean;
  drawLine: boolean;
}

export interface Chart {
  kind: 'chart';
  edited?: boolean;
  editRestriction?: string;
  dataLabels?: 'value' | 'category' | 'percent';
  graphSource?: { storage: Uint8Array; embed: Uint8Array };
  excelSource?: { storage: Uint8Array; embed: Uint8Array; locked: boolean[][] };
  sourceData?: { workbook: string; series: Element[] };
  frame: Frame;
  type: 'bar' | 'line' | 'pie' | 'doughnut';
  horizontal: boolean;
  grouping: 'clustered' | 'stacked' | 'percentStacked';
  series: ChartSeries[];
  categories: string[];
  palette: string[];
  varyColors: boolean;
  title?: string;
  legend?: 'l' | 'r' | 't' | 'b' | 'tr';
  firstSliceAngle: number;
  holeSize: number;
  background?: string;
  textColor: string;
  categoryAxis: { visible: boolean; reversed: boolean; labels: boolean; between: boolean };
  valueAxis: { visible: boolean; reversed: boolean; labels: boolean; grid: boolean; min?: number; max?: number; majorUnit?: number; format?: string };
  gaps: 'gap' | 'zero' | 'span';
}

export interface Placeholder { role: string; index: number; inheritedFrame?: Frame }

export type SlideObject = (Shape | Picture | Group | Table | Chart) & {
  name?: string;
  layerName?: string;
  hidden?: boolean;
  locked?: boolean;
  placeholder?: Placeholder;
  linkKey?: string;
  origin?: { path: string; readOnly?: boolean; noGroup?: boolean; copyPart?: string };
};

export interface SlideSection { id: string; name: string }

export interface SlideComment {
  author: string;
  date?: string;
  text: string;
  sourceIndex?: number;
}

export interface Slide {
  /** Native p:txStyles/p:bodyStyle, exposed only on the owning master. */
  bodyLevels?: Paragraph[];
  masterTheme?: MasterTheme;
  /** Present only in the slide master editing session. */
  design?: {
    kind: 'master' | 'layout';
    owner: string;
    uses: number;
    overrides: number;
    footers?: Footers;
    footerBoxes?: FooterBoxes;
    titleLayout?: boolean;
    layoutType?: string;
    freshMaster?: boolean;
    reservedIndices?: number[];
    follow?: boolean;
  };
  notes?: string;
  comments?: SlideComment[];
  commentsLocked?: boolean;
  section?: SlideSection;
  name: string;
  fontPalette?: FontPalette;
  hidden?: boolean;
  background?: Fill;
  inheritedBackground?: Fill;
  customBackground?: boolean;
  layoutPart?: string;
  hideMaster?: boolean;
  masterObjects?: SlideObject[];
  layoutObjects?: SlideObject[];
  objects: SlideObject[];
  omitted: number;
  approximated?: number;
}
