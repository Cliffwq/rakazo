import { Trans, useLingui } from "@lingui/react/macro";
import {
  Button,
  ContextMenu,
  ContextMenuCheckboxItem,
  ContextMenuContent,
  ContextMenuItem,
  ContextMenuSeparator,
  ContextMenuTrigger,
  Dialog,
  DialogContent,
  DialogTitle,
  DropdownMenu,
  DropdownMenuCheckboxItem,
  DropdownMenuContent,
  DropdownMenuGroup,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuRadioGroup,
  DropdownMenuRadioItem,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
  Field,
  FieldLabel,
  Input,
  Popover,
  PopoverTrigger,
} from "@rakazo/ui-web";
import {
  ArrowLeft,
  ChevronDown,
  ChevronsUpDown,
  ClipboardPaste,
  Columns3,
  ContactRound,
  Copy,
  Pencil,
  Plus,
  Redo2,
  Scissors,
  Settings2,
  SlidersHorizontal,
  Undo2,
} from "lucide-react";
import type { ClipboardEvent, CSSProperties, KeyboardEvent, PointerEvent, ReactNode } from "react";
import { useLayoutEffect, useMemo, useRef, useState } from "react";
import { Link } from "react-router-dom";
import { isApplePlatform } from "../shell/shell-shortcuts";
import { readAssignmentClipboardStyles } from "./assignment-clipboard";
import {
  displayDoctorName,
  doctorQualifiers,
  formatAssignmentLabel,
  hasResponsibilityMarker,
  indexAssignmentLabels,
  readDoctorQualifiers,
  resolveAssignmentLabel,
  setDoctorQualifier,
  setResponsibilityMarker,
  splitAssignmentLabel,
} from "./assignment-label";
import { automaticVerticalMerges } from "./automatic-merges";
import { CellChoiceEditor } from "./CellChoiceEditor";
import type { CellPosition, CellRange, CellSelection } from "./cell-selection";
import {
  addCellRange,
  expandMergedRuns,
  isCellSelected,
  selectCellRange,
  selectedVerticalRuns,
  toggleSelectedCell,
} from "./cell-selection";
import type {
  AssignmentAppearance,
  AssignmentRow,
  AssignmentSlot,
  PlannedLeaveDisplay,
  WardDemo,
  WardField,
  WardMonth,
  WardSheet,
  WardSheetSource,
} from "./model";
import {
  assignedDoctor,
  assignmentDoctorIds,
  createAssignmentRow,
  defaultDoctorColumns,
  defaultFieldWidth,
  firstDoctorRow,
  getGroupLeadTitle,
  getWardMonth,
  participantIds,
  plannedLeaveKeys,
  rankDoctorMatches,
  removeWardField,
  replaceWardMonth,
} from "./model";
import type {
  NativeClipboard,
  NativeClipboardCell,
  NativeClipboardMerge,
} from "./native-clipboard";
import {
  cancelNativeCut,
  isWardCutClipboard,
  nativeClipboardFormats,
  readNativeClipboard,
  readWardTsv,
  setNativeClipboard,
  translateClipboardFormula,
  validatePortableFormula,
  wardClipboardToken,
  wardRangeMimeType,
} from "./native-clipboard";
import {
  columnEditSplitsLeave,
  columnMergesAfterEdit,
  moveColumnRange,
} from "./native-column-geometry";
import {
  boundarySplitsMergedRows,
  extendThroughMergedRows,
  rowMergesAfterEdit,
} from "./native-row-geometry";
import { PlannedLeaveCalendar } from "./PlannedLeaveCalendar";
import type { LeaveDays } from "./planned-leave";
import {
  formatPlannedLeave,
  parsePlannedLeave,
  readPlannedLeave,
  updatePlannedLeave,
} from "./planned-leave";
import { SheetLayoutDialog } from "./SheetLayoutDialog";
import {
  indexVerticalMerges,
  nativeSheetRowHeight,
  nativeSheetRowOffsets,
  nativeSheetViewportRanges,
  reconcileVerticalMerges,
  sheetRowProjection,
  sheetSectionBounds,
  sheetViewportRanges,
  virtualSheetRowHeight,
  virtualSheetThreshold,
  visibleVerticalSpan,
} from "./sheet-viewport";
import { sourceCellStyle } from "./source-cell-style";
import {
  expandRangeThroughMerges,
  frozenCellPosition,
  frozenColumnCount,
  indexSourceRectangles,
  sourceVerticalMerges,
} from "./source-geometry";
import { WardAttributes } from "./WardAttributes";
import { WardCellFormatDialog } from "./WardCellFormatDialog";
import { wardCalendarDayLabel } from "./ward-calendar";
import { moveWardCellRange } from "./ward-cell-move";
import { readWardHtmlClipboard } from "./ward-html-clipboard";
import { createWardWorkbookPreview } from "./ward-workbook-preview";
import { addWardXlsxSheet, rewriteWardPendingFormulas, validateWardXlsxEdits } from "./ward-xlsx";
import type { WardXlsxCellFormat } from "./ward-xlsx-cell-style";
import { portableWardCellFormat } from "./ward-xlsx-cell-style";
import type { WardXlsxCellMove, WardXlsxStructureEdit } from "./ward-xlsx-structure";
import type { SheetLayout, VerticalMerge } from "./workbook-layout";
import {
  canCopyPreviousMonth,
  copyPreviousMonth,
  groupStartRows,
  previousMonthKey,
} from "./workbook-layout";
import "./ward-grid.css";

const additionalSheet = "additional-doctors";
const minColumnWidth = 32;
const maxColumnWidth = 1024;
const rowNumberWidth = 42;
const horizontalScrollStep = 32;
const minRowHeight = 12;
const maxRowHeight = 480;
type MergeLayout = Pick<SheetLayout, "merges" | "autoMergeBlocked">;
type NativeEdit = {
  structure?: WardXlsxStructureEdit;
  merges?: WardSheetSource["merges"];
  explicitMerges?: true;
  columns?: NonNullable<WardSheetSource["native"]>["columns"];
};
type CellPaste = Pick<NativeClipboard, "rows" | "merges"> &
  Partial<Pick<NativeClipboard, "workbook" | "month" | "firstRow" | "firstColumn">>;
type RowBounds = { start: number; end: number };
type GridScrollPosition = { top: number; left: number };
type FormatSelection = { keysByRow: Map<string, Set<string>>; label: string };
type Column = {
  key: string;
  label: string;
  width: number;
  ariaLabel?: string;
  slot?: AssignmentSlot;
  leaveFor?: AssignmentSlot;
  importedLeaveKey?: string;
  field?: WardField;
  native?: true;
};

function mergeColumnKey(column: Column) {
  if (column.leaveFor === "additional") return "doctor";
  return column.leaveFor ?? column.key;
}

function leaveColumnKey(slot: AssignmentSlot) {
  return slot === "additional" ? plannedLeaveKeys.additional : `leave-${slot}`;
}

const isLeaveColumnKey = (key: string) => key.startsWith("leave-");

function assignmentIdentity(row: AssignmentRow, slot: AssignmentSlot) {
  const corpId = assignedDoctor(row, slot);
  if (!corpId) return undefined;
  const style = row.appearance?.[slot];
  return JSON.stringify([corpId, style?.suffix ?? "", style?.color ?? "", !!style?.bold]);
}

type PointerSelection = {
  id: number;
  anchor: CellPosition;
  last: CellPosition;
  base: CellSelection;
  additive: boolean;
  x: number;
  y: number;
  clientX: number;
  clientY: number;
  dragged: boolean;
};

type ColumnResize = {
  pointerId: number;
  key: string;
  index: number;
  startX: number;
  startWidth: number;
  direction: 1 | -1;
  frozenCount: number;
};

type RowResize = {
  pointerId: number;
  row: number;
  startY: number;
  startHeight: number;
  frozenCount: number;
};

function clampColumnWidth(width: number) {
  return Math.min(maxColumnWidth, Math.max(minColumnWidth, Math.round(width)));
}

interface WardGridPageProps {
  workbookActions?: ReactNode;
  state: WardDemo;
  month: string;
  onMonthChange: (month: string) => void;
  onChange: (next: WardDemo) => void;
  contactsHref: string;
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
}

function responsibilityMarker(slot?: AssignmentSlot) {
  if (slot === "resident") return "#";
  if (slot === "senior") return "*";
  return undefined;
}

function columnLetter(column: number): string {
  const quotient = Math.floor(column / 26);
  return (quotient ? columnLetter(quotient - 1) : "") + String.fromCharCode(65 + (column % 26));
}

function fieldCellStyle(backgroundColor?: string): CSSProperties | undefined {
  if (!backgroundColor || !/^#[\da-f]{6}$/i.test(backgroundColor)) return;
  const channelAt = (offset: number) => {
    const channel = Number.parseInt(backgroundColor.slice(offset, offset + 2), 16) / 255;
    return channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;
  };
  const luminance = channelAt(1) * 0.2126 + channelAt(3) * 0.7152 + channelAt(5) * 0.0722;
  return { backgroundColor, color: luminance > 0.179 ? "black" : "white" };
}

function cellValue(row: AssignmentRow, column: Column, month: WardMonth, monthKey: string): string {
  if (column.slot) return assignedDoctor(row, column.slot);
  if (column.leaveFor) {
    const leave = month.plannedLeave?.[assignedDoctor(row, column.leaveFor)];
    return column.native && leave === undefined
      ? (row.cells[column.key] ?? "")
      : readPlannedLeave(leave, monthKey).display;
  }
  return row.cells[column.key] ?? "";
}

function nativeCellText(row: AssignmentRow, column: Column, calendarDate1904?: boolean) {
  const value = row.cells[column.key] ?? "";
  const original = row.sourceCells?.[column.key];
  if (calendarDate1904 !== undefined) return wardCalendarDayLabel(value, calendarDate1904) ?? value;
  return original?.nativeValue === value ? (original.text ?? value) : value;
}

function setCell(
  row: AssignmentRow,
  column: Column,
  value: string,
  style?: AssignmentAppearance,
  keepImportedLeave = false,
): AssignmentRow {
  if (column.slot) {
    const appearance = { ...row.appearance };
    const cells = { ...row.cells };
    if (column.importedLeaveKey && !keepImportedLeave) {
      const previousDoctor = assignedDoctor(row, column.slot);
      if (previousDoctor !== value || (!previousDoctor && cells[column.key]))
        delete cells[column.importedLeaveKey];
    }
    delete cells[column.key];
    if (value && style && (style.suffix || style.color || style.bold))
      appearance[column.slot] = style;
    else delete appearance[column.slot];
    if (column.slot === "additional") return { ...row, corpId: value || null, appearance, cells };
    const slots = { ...row.slots, [column.slot]: value };
    if (!value) delete slots[column.slot];
    return { ...row, slots, appearance, cells };
  }
  const cells = { ...row.cells, [column.key]: value };
  if (!value) delete cells[column.key];
  return { ...row, cells };
}

function collectImportedLeave(
  plannedLeave: NonNullable<WardMonth["plannedLeave"]>,
  corpId: string,
  text: string | undefined,
) {
  const raw = text?.trim();
  if (!raw) return;
  const existing = plannedLeave[corpId];
  if (existing === undefined) plannedLeave[corpId] = [raw];
  else if (Array.isArray(existing) && !existing.includes(raw))
    plannedLeave[corpId] = [...existing, raw];
}

function movement(
  key: string,
  shifted: boolean,
  position: CellPosition,
  width: number,
): CellPosition | null {
  switch (key) {
    case "ArrowRight":
      return { ...position, column: position.column + 1 };
    case "ArrowLeft":
      return { ...position, column: position.column - 1 };
    case "ArrowDown":
      return { ...position, row: position.row + 1 };
    case "ArrowUp":
      return { ...position, row: position.row - 1 };
    case "Enter":
      return { ...position, row: position.row + (shifted ? -1 : 1) };
    case "Tab": {
      const next = position.row * width + position.column + (shifted ? -1 : 1);
      return { row: Math.floor(next / width), column: ((next % width) + width) % width };
    }
    default:
      return null;
  }
}

function textValue(column: Column, raw: string): string | null {
  if (column.native) return raw;
  const value = raw.trim();
  if (!value) return "";
  if (column.field?.kind === "group")
    return (
      column.field.options.find((option) => option.toLowerCase() === value.toLowerCase()) ?? null
    );
  if (column.field?.kind === "number")
    return /^[-+]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(value) ? value : null;
  return value;
}

function SheetGrid({
  rows,
  columns,
  state,
  month,
  monthKey,
  source,
  special,
  regularIds,
  layout,
  leaveDisplay,
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  onGroupLeadChange,
  onDoctorColumnChange,
  onFirstDoctorRowChange,
  frozenColumns,
  onFreezeColumns,
  onColumnWidthChange,
  onRowsChange,
  onMoveCells,
  scrollPositions,
  scrollKey,
}: {
  rows: AssignmentRow[];
  columns: Column[];
  state: WardDemo;
  month: WardMonth;
  monthKey: string;
  source?: WardSheetSource;
  special: boolean;
  regularIds: ReadonlySet<string>;
  layout: SheetLayout;
  leaveDisplay: PlannedLeaveDisplay;
  canUndo: boolean;
  canRedo: boolean;
  onUndo: () => void;
  onRedo: () => void;
  onGroupLeadChange: (field: string, group: string, corpId: string) => void;
  onDoctorColumnChange?: (column: Column, enabled: boolean) => void;
  onFirstDoctorRowChange?: (row: number) => void;
  frozenColumns: number;
  onFreezeColumns: (column: string | null) => void;
  onColumnWidthChange: (key: string, width: number) => void;
  scrollPositions: Readonly<{ current: Map<string, GridScrollPosition> }>;
  scrollKey: string;
  onRowsChange: (
    rows: AssignmentRow[],
    plannedLeave?: WardMonth["plannedLeave"],
    mergeLayout?: MergeLayout,
    nativeEdit?: NativeEdit,
  ) => string | undefined;
  onMoveCells: (edit: WardXlsxCellMove) => string | undefined;
}) {
  const { t } = useLingui();
  const native = source?.native;
  const doctorStart = useMemo(
    () => firstDoctorRow({ source, rows, layout }),
    [source, rows, layout],
  );
  const preview = useMemo(() => {
    if (!native) return {};
    try {
      return { workbook: createWardWorkbookPreview(month, state.doctors, monthKey) };
    } catch (error) {
      if (!(error instanceof Error)) throw error;
      return { failed: true };
    }
  }, [month, state.doctors, monthKey, native]);
  const workbookPreview = preview.workbook;
  const previewNotice = preview.failed
    ? t`Open in Excel to see updated formulas and conditional formatting.`
    : native && workbookPreview?.hasUnsupportedFormatting(native.index)
      ? t`Some conditional formats are only shown in Excel.`
      : "";
  const shortcutKey = isApplePlatform() ? "⌘" : "Ctrl+";
  const [selection, setSelection] = useState<CellPosition>({ row: 0, column: 0 });
  const [picked, setPicked] = useState(() => selectCellRange({ row: 0, column: 0 }));
  const anchor = useRef<CellPosition>({ row: 0, column: 0 });
  const keyboardEnd = useRef<CellPosition | null>(null);
  const pointer = useRef<PointerSelection | null>(null);
  const dragFrame = useRef<number | null>(null);
  const [editor, setEditor] = useState<{
    at: CellPosition;
    value: string;
    replace: boolean;
  } | null>(null);
  const [chooser, setChooser] = useState<{
    at: CellPosition;
    query: string;
  } | null>(null);
  const [leaveEditor, setLeaveEditor] = useState<CellPosition | null>(null);
  const [groupEditor, setGroupEditor] = useState<number | null>(null);
  const [moveRows, setMoveRows] = useState<{ start: number; end: number } | null>(null);
  const [moveColumns, setMoveColumns] = useState<{ start: number; end: number } | null>(null);
  const [formatSelection, setFormatSelection] = useState<FormatSelection | null>(null);
  const [moveBefore, setMoveBefore] = useState("");
  const [moveError, setMoveError] = useState("");
  const [message, setMessage] = useState("");
  const [cutHint, setCutHint] = useState("");
  const clipboardTarget = useRef<{ month: WardMonth; row: number; column: number } | null>(null);
  useLayoutEffect(() => {
    clipboardTarget.current = { month, row: selection.row, column: selection.column };
    return () => {
      clipboardTarget.current = null;
    };
  }, [month, selection.row, selection.column]);
  const table = useRef<HTMLTableElement>(null);
  const scrollBox = useRef<HTMLElement>(null);
  const columnResize = useRef<ColumnResize | null>(null);
  const rowResize = useRef<RowResize | null>(null);
  const deferredFocus = useRef<CellPosition | null>(null);
  const deferredGroupFocus = useRef<number | null>(null);
  const [viewport, setViewport] = useState(() => ({
    top: scrollPositions.current.get(scrollKey)?.top ?? 0,
    left: Math.abs(scrollPositions.current.get(scrollKey)?.left ?? 0),
    height: 560,
    width: 0,
  }));
  const widths = useMemo(() => {
    const frozenStyles: CSSProperties & Record<`--ward-freeze-${number}`, string> = {};
    let total = rowNumberWidth;
    let pinned = rowNumberWidth;
    let count = 0;
    const stops = [total];
    for (const [index, column] of columns.entries()) {
      if (
        index === count &&
        index < frozenColumns &&
        (!viewport.width || total + column.width <= viewport.width - minColumnWidth)
      ) {
        frozenStyles[`--ward-freeze-${index}`] =
          `calc(${total}px + var(--ward-freeze-delta-${index}, 0px))`;
        count += 1;
        pinned += column.width;
      }
      total += column.width;
      stops.push(total);
    }
    return { frozenStyles, total, pinned, count, stops };
  }, [columns, frozenColumns, viewport.width]);
  const groupStarts = useMemo(
    () => groupStartRows(rows, native ? undefined : layout.groupBy),
    [rows, native, layout.groupBy],
  );
  const projection = useMemo(
    () => sheetRowProjection(rows.length, groupStarts),
    [rows.length, groupStarts],
  );
  const virtual = native
    ? rows.length > virtualSheetThreshold || rows.length * columns.length > 1_800
    : !source && projection.rows.length > virtualSheetThreshold;
  const offscreenDays = useMemo(() => {
    if (!native || !virtual || !viewport.width || !native.dailyColumns.length)
      return new Set<number>();
    const dayKeys = new Set(native.dailyColumns);
    const left = viewport.left - 192;
    const right = viewport.left + viewport.width + 192;
    return new Set(
      columns.flatMap(({ key }, index) => {
        if (index < widths.count || !dayKeys.has(key)) return [];
        return widths.stops[index + 1]! < left || widths.stops[index]! > right ? [index] : [];
      }),
    );
  }, [native, virtual, viewport.width, viewport.left, columns, widths]);
  const nativeOffsets = useMemo(() => (native ? nativeSheetRowOffsets(rows) : []), [native, rows]);
  const nativeMergedRows = useMemo(() => {
    if (!native || !source?.merges) return [];
    const visible = new Set(columns.map(({ key }) => key));
    const positions = new Map(rows.map(({ id }, index) => [id, index]));
    return source.merges.flatMap(({ columns: keys, rowIds }) => {
      const start = positions.get(rowIds[0] ?? "");
      const end = positions.get(rowIds.at(-1) ?? "");
      return start !== undefined &&
        end !== undefined &&
        end > start &&
        keys.some((key) => visible.has(key))
        ? [{ start, end: end + 1 }]
        : [];
    });
  }, [columns, native, rows, source?.merges]);
  const visibleRanges = !virtual
    ? [{ start: 0, end: projection.rows.length }]
    : native
      ? nativeSheetViewportRanges(
          nativeOffsets,
          viewport.top,
          viewport.height,
          native.frozenRows,
          nativeMergedRows,
          selection.row,
        )
      : sheetViewportRanges(
          projection.rows.length,
          viewport.top,
          viewport.height,
          groupEditor === null
            ? projection.positions[selection.row]
            : (projection.positions[groupEditor] ?? 1) - 1,
        );
  const sectionBounds = useMemo(
    () => sheetSectionBounds(rows.length, groupStarts),
    [rows.length, groupStarts],
  );
  const sourceRectangles = useMemo(() => {
    const visibleKeys = new Set(columns.map(({ key }) => key));
    const spans = native
      ? source?.merges?.map((merge) => ({
          ...merge,
          columns: merge.columns.filter((key) => visibleKeys.has(key)),
        }))
      : leaveDisplay === "column"
        ? source?.merges
        : source?.merges?.map((merge) => ({
            ...merge,
            columns: merge.columns.filter((key) => !isLeaveColumnKey(key)),
          }));
    return indexSourceRectangles(rows, columns, spans);
  }, [rows, columns, native, source, leaveDisplay]);
  const frozenRows = useMemo(() => {
    const count = native?.frozenRows ?? 0;
    return { positions: nativeOffsets.slice(0, count), total: nativeOffsets[count] ?? 0 };
  }, [native?.frozenRows, nativeOffsets]);
  const manualMerges = useMemo(
    () => indexVerticalMerges(rows, layout.merges),
    [rows, layout.merges],
  );
  const merges = useMemo(() => {
    const fixed = layout.merges ?? [];
    if (source) {
      const blocked = new Set(
        layout.autoMergeBlocked?.map((cell) => `${cell.columnKey}:${cell.rowId}`),
      );
      return indexVerticalMerges(rows, [
        ...fixed,
        ...sourceVerticalMerges(source.merges).filter(
          (merge) =>
            !isLeaveColumnKey(merge.columnKey) &&
            !merge.rowIds.some((id) => blocked.has(`${merge.columnKey}:${id}`)),
        ),
      ]);
    }
    const boundaries = new Map(groupStarts);
    if (layout.groupBy) {
      let previous = "";
      for (const [index, row] of rows.entries()) {
        const current = row.cells[layout.groupBy]?.trim() ?? "";
        if (!current && previous) boundaries.set(index, "");
        previous = current;
      }
    }
    const mergeColumns = new Map<string, AssignmentSlot | undefined>();
    for (const column of columns) {
      const slot = column.slot ?? column.leaveFor;
      if (slot !== "additional") mergeColumns.set(mergeColumnKey(column), slot);
    }
    const automatic = automaticVerticalMerges({
      rows,
      columns: [...mergeColumns].map(([key, slot]) => ({
        key,
        identity: (row: AssignmentRow) => {
          if (slot) return assignmentIdentity(row, slot);
          const value = row.cells[key]?.trim();
          if (!value) return undefined;
          return key === "specialty" ? JSON.stringify([row.cells.ward ?? "", value]) : value;
        },
      })),
      groupStarts: boundaries,
      manual: fixed,
      unmerged: layout.autoMergeBlocked,
    });
    return indexVerticalMerges(rows, [...fixed, ...automatic]);
  }, [rows, columns, groupStarts, layout.groupBy, layout.merges, layout.autoMergeBlocked, source]);
  const groupField = state.fields.find(({ id }) => id === layout.groupBy);
  const groupStyle = fieldCellStyle(groupField?.cellColor);
  const groupLeadTitle = groupField ? getGroupLeadTitle(groupField) : "";
  const commonGroupLeads = groupField ? month.groupLeads?.[groupField.id] : undefined;
  const originalGroupLeads = groupField?.id === "team" ? source?.groupLeads : undefined;
  const groupLeads = useMemo(
    () => (originalGroupLeads ? { ...commonGroupLeads, ...originalGroupLeads } : commonGroupLeads),
    [commonGroupLeads, originalGroupLeads],
  );
  const leadInSection = useMemo(() => {
    const found = new Set<number>();
    if (!groupField || !groupLeads) return found;
    const slots = columns.flatMap((column) => (column.slot ? [column.slot] : []));
    for (const [index, row] of rows.entries()) {
      const group = row.cells[groupField.id]?.trim();
      const lead = group && Object.hasOwn(groupLeads, group) ? groupLeads[group] : undefined;
      if (lead && slots.some((slot) => assignedDoctor(row, slot) === lead))
        found.add(sectionBounds.starts[index] ?? index);
    }
    return found;
  }, [columns, groupField, groupLeads, rows, sectionBounds]);
  const columnStyles = useMemo(
    () => columns.map((column) => fieldCellStyle(column.field?.cellColor)),
    [columns],
  );
  const allDoctors = useMemo(
    () => Object.values(state.doctors).sort((left, right) => left.name.localeCompare(right.name)),
    [state.doctors],
  );
  const lookupDoctor = useMemo(() => indexAssignmentLabels(allDoctors), [allDoctors]);
  const activeRow = rows[selection.row];
  const activeColumn = columnAt(selection);
  const activeValue =
    activeRow && activeColumn ? cellValue(activeRow, activeColumn, month, monthKey) : "";
  const activeSource = activeColumn ? activeRow?.sourceCells?.[activeColumn.key] : undefined;
  const activeAppearance = activeColumn?.slot
    ? activeRow?.appearance?.[activeColumn.slot]
    : undefined;
  const marker = responsibilityMarker(activeColumn?.slot);
  const marked = marker && hasResponsibilityMarker(activeAppearance?.suffix, marker);
  const { tags: qualifiers, remaining: activeOtherNotes } = readDoctorQualifiers(
    activeAppearance?.suffix,
  );
  const activeSuffix =
    marker && marked ? setResponsibilityMarker(activeOtherNotes, marker, false) : activeOtherNotes;
  const activeLabel = activeColumn?.slot
    ? formatAssignmentLabel(
        displayDoctorName(
          state.doctors[activeValue]?.name ??
            (activeValue || activeRow?.cells[activeColumn.key] || ""),
        ).name,
        { suffix: activeSuffix },
      )
    : (activeColumn &&
        native &&
        workbookPreview?.formula(native.index, selection.row, activeColumn.key)) ||
      activeValue;
  function addressOfRange({ start, end }: CellRange) {
    const address = ({ column, row }: CellPosition) =>
      `${native ? (columns[column]?.label ?? columnLetter(column)) : columnLetter(column)}${native ? row + 1 : (rows[row]?.sourceRow ?? row + 1)}`;
    return start.row === end.row && start.column === end.column
      ? address(start)
      : `${address(start)}:${address(end)}`;
  }
  const selectedAddress =
    picked.ranges.length === 1 && !picked.overrides.size
      ? addressOfRange(picked.ranges[0]!)
      : t`Multiple selections`;
  const activeMerge =
    activeColumn &&
    !activeColumn.leaveFor &&
    (merges.get(activeColumn.key)?.get(selection.row) ||
      sourceRectangles.get(selection.row)?.get(selection.column));
  const multiPicked =
    picked.ranges.length !== 1 ||
    picked.overrides.size > 0 ||
    picked.ranges.some(({ start, end }) => start.row !== end.row || start.column !== end.column);
  const selectedMergeRuns = useMemo(
    () =>
      selectedVerticalRuns(picked).filter(({ column }) => {
        const field = columns[column];
        return field && !field.leaveFor && field.slot !== "additional";
      }),
    [columns, picked],
  );
  const displayRows = [];
  const rowTop = (position: number) => nativeOffsets[position] ?? position * virtualSheetRowHeight;
  let cursor = 0;
  for (const { start, end } of visibleRanges) {
    if (start > cursor)
      displayRows.push({ gap: rowTop(start) - rowTop(cursor), key: `gap-${cursor}` });
    const first = projection.rows[start];
    const last = projection.rows[end - 1];
    const window = { start: first?.index ?? 0, end: (last?.index ?? 0) - Number(!!last?.group) };
    for (let position = start; position < end; position += 1) {
      const entry = projection.rows[position]!;
      displayRows.push({
        ...entry,
        window,
        key: entry.group ? `group-${rows[entry.index]?.id}` : rows[entry.index]!.id,
      });
    }
    cursor = end;
  }
  if (cursor < projection.rows.length)
    displayRows.push({
      gap: rowTop(projection.rows.length) - rowTop(cursor),
      key: `gap-${cursor}`,
    });

  useLayoutEffect(() => {
    const section = scrollBox.current;
    const saved = scrollPositions.current.get(scrollKey);
    if (section && saved) {
      section.scrollTop = saved.top;
      section.scrollLeft = saved.left;
    }
  }, [scrollKey, scrollPositions]);

  useLayoutEffect(() => {
    const section = scrollBox.current;
    if (!section) return;
    const measure = () => {
      const width = section.clientWidth;
      const height = section.clientHeight;
      setViewport((previous) =>
        previous.width === width && (!virtual || previous.height === height)
          ? previous
          : { ...previous, width, height },
      );
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(section);
    return () => observer.disconnect();
  }, [virtual]);

  useLayoutEffect(
    () => () => {
      if (dragFrame.current !== null) cancelAnimationFrame(dragFrame.current);
    },
    [],
  );

  function updateScroll(top: number, left = viewport.left) {
    const alignedTop = Math.floor(top / virtualSheetRowHeight) * virtualSheetRowHeight;
    const alignedLeft = Math.ceil(Math.abs(left) / horizontalScrollStep) * horizontalScrollStep;
    setViewport((previous) =>
      previous.top === alignedTop && previous.left === alignedLeft
        ? previous
        : { ...previous, top: alignedTop, left: alignedLeft },
    );
  }

  function resizeWidth(drag: ColumnResize, clientX: number) {
    return clampColumnWidth(drag.startWidth + (clientX - drag.startX) * drag.direction);
  }

  function stopColumnResize(event: PointerEvent<HTMLHRElement>, save: boolean) {
    const drag = columnResize.current;
    if (drag?.pointerId !== event.pointerId) return;
    columnResize.current = null;
    table.current?.style.removeProperty(`--ward-resize-width-${drag.index}`);
    table.current?.style.removeProperty("--ward-resize-table-delta");
    for (let index = drag.index + 1; index < drag.frozenCount; index += 1)
      table.current?.style.removeProperty(`--ward-freeze-delta-${index}`);
    scrollBox.current?.removeAttribute("data-resizing-column");
    event.currentTarget.removeAttribute("data-resizing");
    if (!save || event.clientX === drag.startX) return;
    const width = resizeWidth(drag, event.clientX);
    if (width !== drag.startWidth) onColumnWidthChange(drag.key, width);
  }

  function renderResizeHandle(column: Column, index: number, keyboard: boolean) {
    return (
      <hr
        className="ward-grid-column-resize"
        tabIndex={keyboard ? 0 : -1}
        aria-hidden={keyboard ? undefined : true}
        aria-label={t`Resize ${column.ariaLabel ?? column.label}`}
        aria-orientation="vertical"
        aria-valuemin={minColumnWidth}
        aria-valuemax={maxColumnWidth}
        aria-valuenow={Math.round(column.width)}
        onPointerDown={(event) => {
          if (event.button !== 0 || !event.isPrimary || columnResize.current) return;
          event.preventDefault();
          event.currentTarget.setPointerCapture(event.pointerId);
          const direction = getComputedStyle(event.currentTarget).direction === "rtl" ? -1 : 1;
          columnResize.current = {
            pointerId: event.pointerId,
            key: column.key,
            index,
            startX: event.clientX,
            startWidth: column.width,
            direction,
            frozenCount: widths.count,
          };
          for (let next = index + 1; next < widths.count; next += 1) {
            table.current?.style.setProperty(
              `--ward-freeze-delta-${next}`,
              "var(--ward-resize-table-delta, 0px)",
            );
          }
          scrollBox.current?.setAttribute("data-resizing-column", "");
          event.currentTarget.setAttribute("data-resizing", "");
        }}
        onPointerMove={(event) => {
          const drag = columnResize.current;
          if (drag?.pointerId !== event.pointerId) return;
          const width = resizeWidth(drag, event.clientX);
          table.current?.style.setProperty(`--ward-resize-width-${drag.index}`, `${width}px`);
          table.current?.style.setProperty(
            "--ward-resize-table-delta",
            `${width - drag.startWidth}px`,
          );
        }}
        onPointerUp={(event) => stopColumnResize(event, true)}
        onPointerCancel={(event) => stopColumnResize(event, false)}
        onLostPointerCapture={(event) => stopColumnResize(event, false)}
        onKeyDown={(event) => {
          const { key } = event;
          if (key !== "ArrowLeft" && key !== "ArrowRight" && key !== "Home" && key !== "End")
            return;
          event.preventDefault();
          const direction = getComputedStyle(event.currentTarget).direction === "rtl" ? -1 : 1;
          const step = event.shiftKey ? 32 : 8;
          const width =
            key === "Home"
              ? minColumnWidth
              : key === "End"
                ? maxColumnWidth
                : clampColumnWidth(
                    column.width + (key === "ArrowRight" ? step : -step) * direction,
                  );
          if (width !== column.width) onColumnWidthChange(column.key, width);
        }}
      />
    );
  }

  function resizeRow(height: number, row: number) {
    const next = [...rows];
    if (!next[row]) return;
    next[row] = { ...next[row], sourceHeight: height };
    onRowsChange(next);
  }

  function rowResizeHeight(drag: RowResize, clientY: number) {
    return Math.min(
      maxRowHeight,
      Math.max(minRowHeight, Math.round(drag.startHeight + clientY - drag.startY)),
    );
  }

  function stopRowResize(event: PointerEvent<HTMLHRElement>, save: boolean) {
    const drag = rowResize.current;
    if (drag?.pointerId !== event.pointerId) return;
    rowResize.current = null;
    table.current?.style.removeProperty(`--ward-resize-row-${drag.row}`);
    table.current?.style.removeProperty("--ward-row-drag-delta");
    for (let index = drag.row + 1; index < drag.frozenCount; index += 1)
      table.current?.style.removeProperty(`--ward-row-freeze-delta-${index}`);
    if (save && event.clientY !== drag.startY)
      resizeRow(rowResizeHeight(drag, event.clientY), drag.row);
  }

  function renderRowResizeHandle(row: AssignmentRow, index: number) {
    return (
      <hr
        className="ward-grid-row-resize"
        tabIndex={-1}
        aria-label={t`Resize row ${index + 1}`}
        aria-orientation="horizontal"
        aria-valuemin={minRowHeight}
        aria-valuemax={maxRowHeight}
        aria-valuenow={Math.round(nativeSheetRowHeight(row))}
        onPointerDown={(event) => {
          if (event.button !== 0 || !event.isPrimary || rowResize.current) return;
          event.preventDefault();
          event.currentTarget.setPointerCapture(event.pointerId);
          rowResize.current = {
            pointerId: event.pointerId,
            row: index,
            startY: event.clientY,
            startHeight: nativeSheetRowHeight(row),
            frozenCount: frozenRows.positions.length,
          };
          for (let offset = index + 1; offset < frozenRows.positions.length; offset += 1)
            table.current?.style.setProperty(
              `--ward-row-freeze-delta-${offset}`,
              "var(--ward-row-drag-delta, 0px)",
            );
        }}
        onPointerMove={(event) => {
          const drag = rowResize.current;
          if (drag?.pointerId !== event.pointerId) return;
          const height = rowResizeHeight(drag, event.clientY);
          table.current?.style.setProperty(`--ward-resize-row-${drag.row}`, `${height}px`);
          table.current?.style.setProperty(
            "--ward-row-drag-delta",
            `${height - drag.startHeight}px`,
          );
        }}
        onPointerUp={(event) => stopRowResize(event, true)}
        onPointerCancel={(event) => stopRowResize(event, false)}
        onLostPointerCapture={(event) => stopRowResize(event, false)}
      />
    );
  }

  function renderColumnHeader(column: Column, index: number, letters: boolean) {
    const frozen = frozenCellPosition(index, widths.count);
    const backgroundColor = !letters ? source?.headerBackground : undefined;
    const header = (
      <th
        scope="col"
        key={column.key}
        data-freeze={frozen}
        className={letters ? undefined : "text-start"}
        style={{
          backgroundColor,
          insetInlineStart: frozen ? `var(--ward-freeze-${index})` : undefined,
        }}
        onClick={
          native && letters
            ? (event) => {
                if (
                  event.target instanceof Element &&
                  event.target.closest(".ward-grid-column-resize")
                )
                  return;
                selectWorksheetColumn(index, event.shiftKey);
              }
            : undefined
        }
      >
        {letters ? (
          column.native ? (
            column.label
          ) : (
            columnLetter(index)
          )
        ) : (
          <span className="ward-grid-heading-label" title={column.label}>
            {column.label}
          </span>
        )}
        {renderResizeHandle(column, index, letters)}
      </th>
    );
    return (
      <ContextMenu key={column.key}>
        <ContextMenuTrigger render={header} />
        <ContextMenuContent aria-label={column.label}>
          {columnMenuItems(column, index, true)}
        </ContextMenuContent>
      </ContextMenu>
    );
  }

  function columnMenuItems(column: Column, index: number, contextMenu = false) {
    const CheckboxItem = contextMenu ? ContextMenuCheckboxItem : DropdownMenuCheckboxItem;
    const Item = contextMenu ? ContextMenuItem : DropdownMenuItem;
    const Separator = contextMenu ? ContextMenuSeparator : DropdownMenuSeparator;
    return (
      <>
        {onDoctorColumnChange && !column.leaveFor && (
          <>
            <CheckboxItem
              checked={!!column.slot}
              closeOnClick
              onCheckedChange={(enabled) => onDoctorColumnChange(column, enabled)}
            >
              <Trans>Use this column for doctors</Trans>
            </CheckboxItem>
            <Separator />
          </>
        )}
        <Item disabled={index + 1 === frozenColumns} onClick={() => onFreezeColumns(column.key)}>
          <Trans>Freeze through this column</Trans>
        </Item>
        {frozenColumns > 0 && (
          <Item onClick={() => onFreezeColumns(null)}>
            <Trans>Unfreeze columns</Trans>
          </Item>
        )}
        {native && (
          <>
            <Separator />
            <Item onClick={() => updateWorksheetColumn(column.key, "insert", false)}>
              <Trans>Insert column before</Trans>
            </Item>
            <Item onClick={() => updateWorksheetColumn(column.key, "insert", true)}>
              <Trans>Insert column after</Trans>
            </Item>
            <Item onClick={() => openMoveColumns(column.key)}>
              <Trans>Move columns</Trans>
            </Item>
            <Item
              variant="destructive"
              disabled={native.columns.length < 2}
              onClick={() => updateWorksheetColumn(column.key, "delete", false)}
            >
              <Trans>Remove column</Trans>
            </Item>
          </>
        )}
      </>
    );
  }

  function columnAt(at: CellPosition) {
    const column = columns[at.column];
    if (
      native &&
      column &&
      (doctorStart === undefined ||
        at.row < doctorStart ||
        sourceRectangles.get(at.row)?.has(at.column))
    ) {
      return { ...column, slot: undefined, leaveFor: undefined };
    }
    return column;
  }

  function rowStickyTop(rowIndex: number, endRow = rowIndex) {
    const top = frozenRows.positions[rowIndex];
    if (top === undefined || endRow >= frozenRows.positions.length) return undefined;
    return `calc(var(--ward-letter-row) + ${top}px + var(--ward-row-freeze-delta-${rowIndex}, 0px))`;
  }

  function resetPicked(at: CellPosition) {
    anchor.current = at;
    keyboardEnd.current = null;
    setPicked(selectCellRange(at));
  }

  function spanInWindow(at: CellPosition, window: RowBounds) {
    const column = columns[at.column];
    const range = sourceRectangles.get(at.row)?.get(at.column);
    const span = range
      ? { start: range.startRow, end: range.endRow }
      : column && merges.get(mergeColumnKey(column))?.get(at.row);
    if (!span) return { start: at.row, end: at.row };
    return visibleVerticalSpan(
      span,
      {
        start: sectionBounds.starts[at.row] ?? at.row,
        end: sectionBounds.ends[at.row] ?? at.row,
      },
      window,
    );
  }

  function textSpillWidth(row: AssignmentRow, rowIndex: number, columnIndex: number) {
    const frozen = columnIndex < widths.count;
    const startOfScrollablePane = widths.pinned + Math.max(0, viewport.left - horizontalScrollStep);
    let end = columnIndex + 1;
    for (; end < columns.length; end++) {
      if (frozen && end >= widths.count && widths.stops[end + 1]! <= startOfScrollablePane)
        continue;
      const column = columns[end]!;
      if (
        row.cells[column.key] ||
        row.slots?.[column.key] ||
        sourceRectangles.get(rowIndex)?.has(end) ||
        merges.get(mergeColumnKey(column))?.has(rowIndex) ||
        (native && workbookPreview?.formula(native.index, rowIndex, column.key))
      )
        break;
    }
    const edge =
      frozen && end >= widths.count
        ? Math.max(widths.pinned, widths.stops[end]! - viewport.left)
        : widths.stops[end]!;
    if (edge > widths.stops[columnIndex + 1]!) return edge - widths.stops[columnIndex]! - 16;
  }

  function visibleCell(at: CellPosition) {
    const position = projection.positions[at.row];
    const window = visibleRanges.find(
      ({ start, end }) => position !== undefined && position >= start && position < end,
    );
    const first = window && projection.rows[window.start];
    const last = window && projection.rows[window.end - 1];
    const row =
      first && last
        ? spanInWindow(at, { start: first.index, end: last.index - Number(!!last.group) }).start
        : at.row;
    const column = sourceRectangles.get(at.row)?.get(at.column)?.startColumn ?? at.column;
    return table.current?.querySelector<HTMLButtonElement>(`button[data-cell="${row}:${column}"]`);
  }

  function focusCell(at: CellPosition) {
    const cell = visibleCell(at);
    if (cell) {
      setSelection(at);
      cell.focus();
      return;
    }
    const position = projection.positions[at.row];
    if (position === undefined || !scrollBox.current) return;
    deferredFocus.current = at;
    const placeholder = offscreenCell(at);
    if (placeholder) {
      placeholder.scrollIntoView({ block: "nearest", inline: "nearest" });
      setSelection(at);
      return;
    }
    scrollBox.current.scrollTop = rowTop(position);
    updateScroll(scrollBox.current.scrollTop);
    setSelection(at);
  }

  function offscreenCell(at: CellPosition) {
    return table.current?.querySelector<HTMLTableCellElement>(
      `td[data-deferred-day][data-grid-row="${at.row}"][data-grid-column="${at.column}"]`,
    );
  }

  function pointerCell(target: Element | null, y?: number): CellPosition | undefined {
    const cell = target?.closest<HTMLTableCellElement>("[data-grid-column][data-grid-row]");
    if (!cell || !table.current?.contains(cell)) return;
    let row = Number(cell.dataset.gridRow);
    const column = Number(cell.dataset.gridColumn);
    if (y !== undefined && cell.rowSpan > 1) {
      let sibling = cell.parentElement?.nextElementSibling;
      for (let offset = 1; offset < cell.rowSpan && sibling; offset += 1) {
        if (sibling.getBoundingClientRect().top > y) break;
        row += 1;
        sibling = sibling.nextElementSibling;
      }
    }
    return { row, column };
  }

  function startPointerSelection(event: PointerEvent<HTMLElement>) {
    if (event.button !== 0 || !event.isPrimary || !(event.target instanceof Element)) return;
    const at = pointerCell(event.target);
    if (!at || event.target.closest("input")) return;
    const additive = event.ctrlKey || event.metaKey;
    const start = event.shiftKey ? anchor.current : at;
    pointer.current = {
      id: event.pointerId,
      anchor: start,
      last: at,
      base: picked,
      additive,
      x: event.clientX,
      y: event.clientY,
      clientX: event.clientX,
      clientY: event.clientY,
      dragged: false,
    };
    anchor.current = start;
    keyboardEnd.current = null;
    setSelection(at);
    setPicked(
      event.shiftKey
        ? additive
          ? addCellRange(picked, start, at)
          : selectCellRange(start, at)
        : additive
          ? toggleSelectedCell(picked, at)
          : selectCellRange(at),
    );
    if (!event.target.closest("button[data-cell]")) visibleCell(at)?.focus();
  }

  function movePointerSelection(event: PointerEvent<HTMLElement>) {
    const gesture = pointer.current;
    if (!gesture || gesture.id !== event.pointerId || !event.buttons) return;
    if (!gesture.dragged) {
      if (Math.hypot(event.clientX - gesture.x, event.clientY - gesture.y) < 4) return;
      gesture.dragged = true;
      event.currentTarget.setPointerCapture(event.pointerId);
    }
    event.preventDefault();
    gesture.clientX = event.clientX;
    gesture.clientY = event.clientY;
    updateDragSelection(gesture);
    if (dragFrame.current === null) dragFrame.current = requestAnimationFrame(scrollDrag);
  }

  function updateDragSelection(gesture: PointerSelection) {
    const box = scrollBox.current?.getBoundingClientRect();
    const grid = table.current?.getBoundingClientRect();
    if (!box || !grid) return;
    const x = Math.max(box.left + 42, Math.min(box.right - 2, grid.right - 2, gesture.clientX));
    const heading = table.current?.tHead?.offsetHeight ?? 0;
    const y = Math.max(
      box.top + heading + 1,
      Math.min(box.bottom - 2, grid.bottom - 2, gesture.clientY),
    );
    const at = pointerCell(document.elementFromPoint(x, y), y);
    if (!at || (at.row === gesture.last.row && at.column === gesture.last.column)) return;
    gesture.last = at;
    setPicked(
      gesture.additive
        ? addCellRange(gesture.base, gesture.anchor, at)
        : selectCellRange(gesture.anchor, at),
    );
  }

  function scrollDrag() {
    dragFrame.current = null;
    const gesture = pointer.current;
    const box = scrollBox.current;
    if (!gesture?.dragged || !box) return;
    const rect = box.getBoundingClientRect();
    const top = rect.top + (table.current?.tHead?.offsetHeight ?? 0);
    const distance = (point: number, low: number, high: number) => {
      const zone = 24;
      if (point < low + zone) return -Math.min(24, low + zone - point);
      if (point > high - zone) return Math.min(24, point - high + zone);
      return 0;
    };
    const dx = distance(gesture.clientX, rect.left + 42, rect.right);
    const dy = distance(gesture.clientY, top, rect.bottom);
    if (!dx && !dy) return;
    const { scrollTop, scrollLeft } = box;
    box.scrollBy(dx, dy);
    if (box.scrollTop === scrollTop && box.scrollLeft === scrollLeft) return;
    updateDragSelection(gesture);
    dragFrame.current = requestAnimationFrame(scrollDrag);
  }

  function stopPointerSelection(event: PointerEvent<HTMLElement>) {
    if (pointer.current?.id !== event.pointerId) return;
    pointer.current = null;
    if (dragFrame.current !== null) cancelAnimationFrame(dragFrame.current);
    dragFrame.current = null;
  }

  function editCell(at: CellPosition, initial?: string) {
    const column = columnAt(at);
    const row = rows[at.row];
    if (!column || !row) return;
    setMessage("");
    if (column.leaveFor) {
      if (initial) return;
      if (assignedDoctor(row, column.leaveFor)) setLeaveEditor(at);
      else setMessage(t`Select a doctor before entering Planned Leave.`);
      return;
    }
    if (column.slot || column.field?.kind === "group") {
      const appearance = column.slot ? row.appearance?.[column.slot] : undefined;
      const id = column.slot ? assignedDoctor(row, column.slot) : "";
      setChooser({
        at,
        query:
          initial ??
          (appearance?.suffix
            ? formatAssignmentLabel(state.doctors[id]?.name ?? id, appearance)
            : column.slot
              ? (row.cells[column.key] ?? "")
              : ""),
      });
      return;
    }
    setEditor({
      at,
      value:
        initial ??
        (native && workbookPreview?.formula(native.index, at.row, column.key)) ??
        cellValue(row, column, month, monthKey),
      replace: initial === undefined,
    });
  }

  function candidates(at: CellPosition, sourceRows = rows) {
    const current = sourceRows[at.row];
    if (special) {
      const occupied = new Set(
        sourceRows.filter((row) => row.id !== current?.id).flatMap(assignmentDoctorIds),
      );
      return allDoctors.filter(
        (doctor) => !occupied.has(doctor.corpId) && !regularIds.has(doctor.corpId),
      );
    }
    return allDoctors;
  }

  function updateCell(at: CellPosition, value: string, query?: string) {
    const column = columnAt(at);
    const row = rows[at.row];
    if (!column || !row) return;
    const normalized = column.slot ? value : textValue(column, value);
    if (normalized === null) {
      setMessage(t`Invalid value for ${column.label}.`);
      return;
    }
    setMessage("");
    const previousValue =
      (!column.slot && !column.leaveFor && native
        ? workbookPreview?.formula(native.index, at.row, column.key)
        : undefined) ?? cellValue(row, column, month, monthKey);
    const unchanged = normalized === previousValue;
    const previousAppearance = column.slot && unchanged ? row.appearance?.[column.slot] : undefined;
    const doctor = column.slot && normalized ? state.doctors[normalized] : undefined;
    const exact = doctor && query ? resolveAssignmentLabel([doctor], query) : null;
    const suffix = exact ? exact.suffix : splitAssignmentLabel(query ?? "").suffix;
    if (
      unchanged &&
      previousAppearance?.suffix === suffix &&
      !(column.slot && row.cells[column.key])
    )
      return;
    if (column.leaveFor) {
      writeLeave(assignedDoctor(row, column.leaveFor), {});
      return;
    }
    const span = merges.get(column.key)?.get(at.row);
    const next = [...rows];
    const plannedLeave = { ...month.plannedLeave };
    let replacedImportedLeave = false;
    for (let index = span?.start ?? at.row; index <= (span?.end ?? at.row); index += 1) {
      const previous = next[index]!;
      const rawName = previous.cells[column.key];
      const keepImportedLeave =
        !!doctor && !!rawName && resolveAssignmentLabel([doctor], rawName)?.corpId === normalized;
      next[index] = setCell(
        previous,
        column,
        normalized,
        { ...previousAppearance, suffix },
        keepImportedLeave,
      );
      if (column.importedLeaveKey) {
        const rawLeave = previous.cells[column.importedLeaveKey];
        if (keepImportedLeave) collectImportedLeave(plannedLeave, normalized, rawLeave);
        else if (rawLeave && !next[index]?.cells[column.importedLeaveKey])
          replacedImportedLeave = true;
      }
    }
    if (replacedImportedLeave)
      setMessage(t`Previous Planned Leave was cleared from this assignment. Check the dates.`);
    onRowsChange(next, plannedLeave);
  }

  function mergeSelection() {
    if (native) {
      mergeNativeSelection();
      return;
    }
    const runs = expandMergedRuns(selectedMergeRuns, (column, row) => {
      const key = columns[column]?.key;
      return key ? merges.get(key)?.get(row) : undefined;
    }).filter(({ startRow, endRow }) => startRow < endRow);
    if (!runs.length) {
      setMessage(t`Select consecutive cells in a column to merge.`);
      return;
    }
    const next = [...rows];
    const replaced = new Set<VerticalMerge>();
    const additions: VerticalMerge[] = [];

    for (const { column: index, startRow: low, endRow: high } of runs) {
      const column = columns[index]!;
      const grouped = merges.get(column.key);
      const existing = grouped?.get(low);
      if (existing?.start === low && existing.end === high) continue;
      if (high > (sectionBounds.ends[low] ?? high)) {
        setMessage(t`Select cells within the same group to merge.`);
        return;
      }
      const selectedRows = rows.slice(low, high + 1);
      if (selectedRows.length < 2) continue;
      const values = new Map<string, { value: string; appearance?: AssignmentAppearance }>();
      for (const [offset, row] of selectedRows.entries()) {
        const rowIndex = low + offset;
        if (sourceRectangles.get(rowIndex)?.has(index)) {
          setMessage(t`The selection includes a cell merged across columns.`);
          return;
        }
        const span = grouped?.get(rowIndex);
        if (span) replaced.add(span.merge);
        const value = cellValue(row, column, month, monthKey);
        if (!value && column.slot && row.cells[column.key]?.trim()) {
          setMessage(t`Match the existing names to doctors before merging this range.`);
          return;
        }
        if (!value) continue;
        const appearance = column.slot ? row.appearance?.[column.slot] : undefined;
        const identity = column.slot ? (assignmentIdentity(row, column.slot) ?? value) : value;
        values.set(identity, { value, appearance });
      }
      if (values.size > 1) {
        setMessage(t`The selected cells contain different values.`);
        return;
      }
      const source = values.values().next().value;
      if (source) {
        for (let row = low; row <= high; row += 1)
          next[row] = setCell(next[row]!, column, source.value, source.appearance);
      }
      additions.push({ columnKey: column.key, rowIds: selectedRows.map(({ id }) => id) });
    }
    if (!additions.length) {
      setMessage("");
      return;
    }
    const blocked = new Map(
      layout.autoMergeBlocked?.map((cell) => [`${cell.columnKey}:${cell.rowId}`, cell]),
    );
    if (source) {
      for (const { columnKey, rowIds } of replaced) {
        for (const rowId of rowIds) blocked.set(`${columnKey}:${rowId}`, { columnKey, rowId });
      }
    }
    onRowsChange(next, undefined, {
      merges: [
        ...reconcileVerticalMerges(rows, layout.merges).filter((merge) => !replaced.has(merge)),
        ...additions,
      ],
      ...(blocked.size > 0 && { autoMergeBlocked: [...blocked.values()] }),
    });
    setMessage("");
  }

  function unmergeSelection() {
    if (native) {
      unmergeNativeSelection();
      return;
    }
    const targets = new Set<VerticalMerge>();
    for (const { column, startRow, endRow } of selectedMergeRuns) {
      const key = columns[column]?.key;
      const spans = key && merges.get(key);
      if (!spans) continue;
      for (let row = startRow; row <= endRow; row += 1) {
        const span = spans.get(row);
        if (span) targets.add(span.merge);
      }
    }
    if (!targets.size) return;
    const blocked = new Map(
      layout.autoMergeBlocked?.map((cell) => [`${cell.columnKey}:${cell.rowId}`, cell]),
    );
    for (const { columnKey, rowIds } of targets)
      for (const rowId of rowIds) blocked.set(`${columnKey}:${rowId}`, { columnKey, rowId });
    onRowsChange(rows, undefined, {
      merges: reconcileVerticalMerges(rows, layout.merges).filter((merge) => !targets.has(merge)),
      autoMergeBlocked: [...blocked.values()],
    });
  }

  function nativeMergesTouching(rowIds: ReadonlySet<string>, columnKeys: ReadonlySet<string>) {
    return (source?.merges ?? []).filter(
      (merge) =>
        merge.rowIds.some((id) => rowIds.has(id)) &&
        merge.columns.some((key) => columnKeys.has(key)),
    );
  }

  function mergeNativeSelection() {
    if (!native) return;
    const selectedRange = rectangularSelection();
    if (!selectedRange) {
      setMessage(t`Select a rectangular range to merge.`);
      return;
    }
    const range = expandRangeThroughMerges(
      selectedRange,
      rows,
      columns,
      native.columns,
      source?.merges ?? [],
    );
    if (!range) {
      setMessage(t`Show the hidden columns before merging through this range.`);
      return;
    }
    const { start, end } = range;
    const selected = columns.slice(start.column, end.column + 1);
    const occupied = rows.slice(start.row, end.row + 1);
    const first = selected[0];
    if (!first || !occupied.length || selected.length * occupied.length < 2) return;
    if (
      selected.some(({ leaveFor }) => leaveFor) ||
      (selected.length > 1 && selected.some(({ slot }) => slot))
    ) {
      setMessage(t`Merge doctor cells vertically. Their Planned Leave follows the doctor.`);
      return;
    }
    const rowIds = occupied.map(({ id }) => id);
    const columnKeys = selected.map(({ key }) => key);
    const leave = first.slot && native.leavePartners[first.slot];
    const targets = nativeMergesTouching(
      new Set(rowIds),
      new Set(leave ? [...columnKeys, leave] : columnKeys),
    );
    const brokenMerge = targets.some(
      (merge) =>
        merge.rowIds.some((id) => !rowIds.includes(id)) ||
        merge.columns.some((key) => !columnKeys.includes(key) && key !== leave),
    );
    if (brokenMerge) {
      setMessage(t`Select the complete merged range before combining it.`);
      return;
    }
    const anchor = cellValue(occupied[0]!, first, month, monthKey);
    const conflicting = occupied.some((row, offset) =>
      selected.some((column, index) => {
        if (!offset && !index) return false;
        const value = cellValue(row, column, month, monthKey) || row.cells[column.key];
        return !!value && !(offset && selected.length === 1 && !!first.slot && value === anchor);
      }),
    );
    if (conflicting) {
      setMessage(t`Move the value to the upper-left cell and clear other values before merging.`);
      return;
    }
    onRowsChange(rows, undefined, undefined, {
      merges: [
        ...(source?.merges ?? []).filter((merge) => !targets.includes(merge)),
        { columns: columnKeys, rowIds },
        ...(leave ? [{ columns: [leave], rowIds }] : []),
      ],
    });
    setMessage("");
  }

  function unmergeNativeSelection() {
    const targets = new Set(
      selectedMergeRuns.flatMap(({ column, startRow, endRow }) => {
        const key = columns[column]?.key;
        if (!key) return [];
        const leave = native?.leavePartners[key];
        const keys = new Set(leave ? [key, leave] : [key]);
        const rowsSelected = new Set(rows.slice(startRow, endRow + 1).map(({ id }) => id));
        return nativeMergesTouching(rowsSelected, keys);
      }),
    );
    if (!targets.size) return;
    onRowsChange(rows, undefined, undefined, {
      merges: (source?.merges ?? []).filter((merge) => !targets.has(merge)),
    });
  }

  function writeLeave(corpId: string, days: LeaveDays) {
    if (!corpId) return;
    onRowsChange(rows, updatePlannedLeave(month.plannedLeave, corpId, days));
  }

  function toggleResponsibility() {
    if (!marker) return;
    changeDoctorSuffix((suffix) => setResponsibilityMarker(suffix, marker, !marked));
  }

  function changeDoctorSuffix(change: (suffix: string | undefined) => string | undefined) {
    if (!activeColumn?.slot || !activeValue) return;
    const span = merges.get(activeColumn.key)?.get(selection.row);
    const next = [...rows];
    for (
      let index = span?.start ?? selection.row;
      index <= (span?.end ?? selection.row);
      index += 1
    ) {
      const row = next[index]!;
      const appearance = row.appearance?.[activeColumn.slot];
      next[index] = setCell(row, activeColumn, activeValue, {
        ...appearance,
        suffix: change(appearance?.suffix),
      });
    }
    onRowsChange(next);
  }

  function closeEditor(at: CellPosition, restore: CellPosition | null, save: boolean) {
    if (!editor) return;
    deferredFocus.current = restore;
    if (restore) {
      setSelection(restore);
      resetPicked(restore);
    }
    if (save) updateCell(at, editor.value);
    setEditor(null);
  }

  function handleKeys(event: KeyboardEvent<HTMLButtonElement>, at: CellPosition) {
    const key = event.key.toLowerCase();
    if (key === "escape") {
      cancelNativeCut();
      setCutHint("");
    }
    if (
      native &&
      (event.ctrlKey || event.metaKey) &&
      !event.altKey &&
      !event.shiftKey &&
      (key === "b" || key === "i")
    ) {
      event.preventDefault();
      toggleFontStyle(key === "b" ? "bold" : "italic");
      return;
    }
    if ((event.ctrlKey || event.metaKey) && !event.altKey && (key === "z" || key === "y")) {
      event.preventDefault();
      if (key === "y" || event.shiftKey) onRedo();
      else onUndo();
      return;
    }
    const arrow = ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"].includes(event.key);
    const rectangle = sourceRectangles.get(at.row)?.get(at.column);
    const column = columns[at.column];
    const merged = rectangle || (column && merges.get(mergeColumnKey(column))?.get(at.row));
    const span = merged && spanInWindow(at, { start: 0, end: rows.length - 1 });
    const logical =
      span &&
      selection.column === at.column &&
      selection.row >= span.start &&
      selection.row <= span.end
        ? selection
        : at;
    const from =
      span && event.key === "ArrowDown"
        ? { ...at, row: span.end }
        : span && event.key === "ArrowUp"
          ? { ...at, row: span.start }
          : rectangle && event.key === "ArrowRight"
            ? { ...logical, column: rectangle.endColumn }
            : logical;
    if (event.shiftKey && arrow) {
      event.preventDefault();
      const next = movement(event.key, true, keyboardEnd.current ?? from, columns.length);
      if (!next) return;
      const end = {
        row: Math.max(0, Math.min(rows.length - 1, next.row)),
        column: Math.max(0, Math.min(columns.length - 1, next.column)),
      };
      keyboardEnd.current = end;
      setPicked(selectCellRange(anchor.current, end));
      const target = visibleCell(end) ?? offscreenCell(end);
      if (target) target.scrollIntoView({ block: "nearest", inline: "nearest" });
      else if (scrollBox.current) {
        scrollBox.current.scrollTop = rowTop(projection.positions[end.row] ?? 0);
        updateScroll(scrollBox.current.scrollTop);
      }
      return;
    }
    const next = movement(event.key, event.shiftKey, from, columns.length);
    if (next) {
      if (event.key === "Tab" && (next.row < 0 || next.row >= rows.length)) return;
      event.preventDefault();
      if (
        next.row >= 0 &&
        next.row < rows.length &&
        next.column >= 0 &&
        next.column < columns.length
      ) {
        resetPicked(next);
        focusCell(next);
      }
      return;
    }
    if (event.key === "Delete" || event.key === "Backspace") {
      event.preventDefault();
      if (multiPicked || !isCellSelected(picked, at)) clearPicked();
      else updateCell(at, "");
      return;
    }
    if (
      event.key === "F2" ||
      (!event.ctrlKey && !event.altKey && !event.metaKey && event.key.length === 1)
    ) {
      event.preventDefault();
      editCell(at, event.key.length === 1 ? event.key.trim() : undefined);
    }
  }

  function clearPicked() {
    const next = [...rows];
    const leave = { ...month.plannedLeave };
    let changed = false;
    for (const { column: index, startRow, endRow } of selectedVerticalRuns(picked)) {
      const column = columns[index];
      if (!column) continue;
      for (let row = startRow; row <= endRow && row < rows.length; row += 1) {
        const original = rows[row]!;
        if (column.leaveFor) {
          const corpId = assignedDoctor(original, column.leaveFor);
          if (!corpId || (!native && !Object.hasOwn(leave, corpId))) continue;
          if (native) leave[corpId] = {};
          else delete leave[corpId];
          changed = true;
          continue;
        }
        const span = merges.get(column.key)?.get(row);
        for (let member = span?.start ?? row; member <= (span?.end ?? row); member += 1) {
          const current = next[member];
          if (
            !current ||
            (!cellValue(current, column, month, monthKey) && !current.cells[column.key])
          )
            continue;
          next[member] = setCell(current, column, "");
          changed = true;
        }
        if (span) row = span.end;
      }
    }
    if (changed) onRowsChange(next, leave);
  }

  function copySelection(data: DataTransfer, cut = false) {
    if (!activeRow || !activeColumn) return;
    setCutHint("");
    const range = rectangularSelection();
    if (!range) {
      setMessage(t`Select a continuous range to copy.`);
      return;
    }
    if (native && month.nativeWorkbook) {
      const expanded = expandRangeThroughMerges(
        range,
        rows,
        columns,
        native.columns,
        source?.merges ?? [],
      );
      if (!expanded) {
        setMessage(t`Show the hidden columns before copying through this range.`);
        return;
      }
      copyNativeRange(data, expanded, cut);
      return;
    }
    if (cut) return;
    const { start, end } = range;
    const text = rows
      .slice(start.row, end.row + 1)
      .map((row, offset) =>
        columns
          .slice(start.column, end.column + 1)
          .map((_, columnOffset) => {
            const field = columnAt({
              row: start.row + offset,
              column: start.column + columnOffset,
            });
            if (!field) return "";
            const value = cellValue(row, field, month, monthKey);
            return field.slot
              ? formatAssignmentLabel(
                  state.doctors[value]?.name ?? (value || row.cells[field.key] || ""),
                  row.appearance?.[field.slot],
                )
              : value;
          })
          .join("\t"),
      )
      .join("\n");
    data.setData("text/plain", text);
  }

  function copyPicked(event: ClipboardEvent<HTMLTableElement>, cut = false) {
    if (event.target instanceof HTMLInputElement) return;
    event.preventDefault();
    copySelection(event.clipboardData, cut);
  }

  function rectangularSelection(): CellRange | null {
    const runs = selectedVerticalRuns(picked);
    const first = runs[0];
    if (
      !first ||
      runs.some(
        ({ column, startRow, endRow }, index) =>
          column !== first.column + index || startRow !== first.startRow || endRow !== first.endRow,
      )
    )
      return null;
    return {
      start: { row: first.startRow, column: first.column },
      end: { row: first.endRow, column: first.column + runs.length - 1 },
    };
  }

  function getFormatSelection(): FormatSelection | undefined {
    if (!native) return;
    const keysByRow = new Map<string, Set<string>>();
    function add(rowId: string, key: string) {
      const keys = keysByRow.get(rowId);
      if (keys) keys.add(key);
      else keysByRow.set(rowId, new Set([key]));
    }
    for (const { column, startRow, endRow } of selectedVerticalRuns(picked)) {
      const key = columns[column]?.key;
      if (!key) continue;
      for (let index = startRow; index <= endRow && index < rows.length; index++)
        add(rows[index]!.id, key);
    }
    for (const merge of source?.merges ?? []) {
      if (
        merge.rowIds.some((rowId) => merge.columns.some((key) => keysByRow.get(rowId)?.has(key)))
      ) {
        for (const rowId of merge.rowIds) for (const key of merge.columns) add(rowId, key);
      }
    }
    if (!keysByRow.size) return;
    if (picked.ranges.length === 1 && !picked.overrides.size)
      return { keysByRow, label: selectedAddress };
    const count = Array.from(keysByRow.values()).reduce((sum, keys) => sum + keys.size, 0);
    return { keysByRow, label: t`(${count} selected)` };
  }

  function openCellFormat() {
    const targets = getFormatSelection();
    if (targets) {
      setFormatSelection(targets);
      setMessage("");
    }
  }

  function toggleFontStyle(property: "bold" | "italic") {
    const targets = getFormatSelection();
    if (!targets) return;
    const enable = rows.some((row) => {
      const keys = targets.keysByRow.get(row.id);
      if (!keys) return false;
      for (const key of keys) {
        const cell = row.sourceCells?.[key];
        if (!(cell?.nativeFormat?.[property] ?? cell?.[property])) return true;
      }
      return false;
    });
    setMessage(applyCellFormat(targets, { [property]: enable }) ?? "");
  }

  function applyCellFormat(targets: FormatSelection, format: WardXlsxCellFormat) {
    if (!Object.keys(format).length) return;
    const next = rows.map((row) => {
      const keys = targets.keysByRow.get(row.id);
      if (!keys) return row;
      const sourceCells = { ...row.sourceCells };
      for (const key of keys) {
        const original = sourceCells[key];
        sourceCells[key] = {
          ...original,
          nativeFormat: { ...original?.nativeFormat, ...format },
        };
      }
      return { ...row, sourceCells };
    });
    return onRowsChange(next);
  }

  function copyNativeRange(data: DataTransfer, { start, end }: CellRange, cut: boolean) {
    if (!native || !month.nativeWorkbook) return;
    const cutSheet =
      cut && month.sheets.find(({ source }) => source?.native?.index === native.index);
    if (cut && !cutSheet) return;
    const pickedColumns = columns.slice(start.column, end.column + 1);
    const pickedRows = rows.slice(start.row, end.row + 1);
    if (pickedColumns.length * pickedRows.length > 50_000) {
      setMessage(t`Select a smaller range to copy.`);
      return;
    }
    const rowIndexes = new Map(pickedRows.map(({ id }, index) => [id, index]));
    const columnIndexes = new Map(pickedColumns.map(({ key }, index) => [key, index]));
    const firstPhysical = native.columns.findIndex(({ key }) => key === pickedColumns[0]?.key);
    if (
      pickedColumns.some(({ key }, index) => native.columns[firstPhysical + index]?.key !== key)
    ) {
      setMessage(t`Show the hidden columns before selecting across them.`);
      return;
    }
    const sourceMerges = nativeMergesTouching(
      new Set(rowIndexes.keys()),
      new Set(columnIndexes.keys()),
    );
    const merged: NativeClipboardMerge[] = [];
    for (const { rowIds, columns: mergedColumns } of sourceMerges) {
      const top = rowIndexes.get(rowIds[0]!);
      const left = columnIndexes.get(mergedColumns[0]!);
      if (
        top === undefined ||
        left === undefined ||
        rowIds.some((id, offset) => rowIndexes.get(id) !== top + offset) ||
        mergedColumns.some((key, offset) => columnIndexes.get(key) !== left + offset)
      ) {
        setMessage(t`Select the complete merged range to copy its formatting.`);
        return;
      }
      merged.push({ top, left, height: rowIds.length, width: mergedColumns.length });
    }
    const copied = pickedRows.map((row, dy) =>
      pickedColumns.map((base, dx): NativeClipboardCell => {
        const column = columnAt({ row: start.row + dy, column: start.column + dx }) ?? base;
        const corpId = column.slot ? assignedDoctor(row, column.slot) || undefined : undefined;
        const rowIndex = start.row + dy;
        const value =
          workbookPreview?.formula(native.index, rowIndex, column.key) ??
          row.cells[column.key] ??
          "";
        const appearance = column.slot ? row.appearance?.[column.slot] : undefined;
        const leave = column.leaveFor ? cellValue(row, column, month, monthKey) : undefined;
        return {
          value,
          display: corpId
            ? formatAssignmentLabel(state.doctors[corpId]?.name ?? corpId, appearance)
            : (leave ??
              workbookPreview?.calculated(native.index, rowIndex, column.key)?.text ??
              nativeCellText(
                row,
                column,
                rowIndex === native.calendarHeader && native.dailyColumns.includes(column.key)
                  ? native.calendarDate1904 === true
                  : undefined,
              )),
          corpId,
          appearance,
          style: row.sourceCells?.[column.key],
        };
      }),
    );
    const token = setNativeClipboard({
      workbook: month.nativeWorkbook.bytes,
      month: monthKey,
      sheet: native.index,
      firstRow: start.row,
      firstColumn: firstPhysical,
      rows: copied,
      merges: merged,
      ...(cutSheet && { cut: { source: cutSheet, edits: month.nativeWorkbook.edits } }),
    });
    data.setData(wardRangeMimeType, token);
    const { html, text } = nativeClipboardFormats(copied, merged, {
      token,
      firstRow: start.row,
      firstColumn: firstPhysical,
      cut,
    });
    data.setData("text/html", html);
    data.setData("text/plain", text);
    setMessage("");
    if (cut) setCutHint(t`Select a destination, then click Paste or press ${shortcutKey}V.`);
  }

  function pasteNativeRange(origin: CellPosition, clip: CellPaste) {
    if (!native) return;
    const width = clip.rows[0]?.length ?? 0;
    const height = clip.rows.length;
    const next = [...rows];
    const targetColumns = columns.slice(origin.column, origin.column + width);
    if (!width || targetColumns.length !== width) {
      setMessage(t`Add more columns before pasting this range.`);
      return;
    }
    const firstPhysical = native.columns.findIndex(({ key }) => key === targetColumns[0]?.key);
    if (
      targetColumns.some(({ key }, offset) => native.columns[firstPhysical + offset]?.key !== key)
    ) {
      setMessage(t`Show the hidden columns before pasting through this range.`);
      return;
    }
    while (next.length < origin.row + height) next.push(createAssignmentRow());
    const targetRows = next.slice(origin.row, origin.row + height);
    const rowIds = new Set(targetRows.map(({ id }) => id));
    const columnKeys = new Set(targetColumns.map(({ key }) => key));
    const merged = nativeMergesTouching(rowIds, columnKeys);
    if (
      merged.some(
        ({ rowIds: ids, columns: keys }) =>
          ids.some((id) => !rowIds.has(id)) || keys.some((key) => !columnKeys.has(key)),
      )
    ) {
      setMessage(t`The destination splits a merged range. Select another cell.`);
      return;
    }
    const sameWorkbook = clip.workbook === month.nativeWorkbook?.bytes;
    const imported = !clip.workbook;
    const worksheets = new Set(month.sheets.map(({ name }) => name.toLowerCase()));
    const plannedLeave = { ...month.plannedLeave };
    const leaveEdits = new Map<string, string>();
    const matchDoctor = indexAssignmentLabels(allDoctors);
    for (const [dy, sourceRow] of clip.rows.entries()) {
      const rowIndex = origin.row + dy;
      let row = next[rowIndex]!;
      for (const [dx, value] of sourceRow.entries()) {
        const base = targetColumns[dx]!;
        const column = columnAt({ row: rowIndex, column: origin.column + dx }) ?? base;
        const directText = translateClipboardFormula(
          value.value,
          origin.row - (clip.firstRow ?? origin.row),
          firstPhysical - (clip.firstColumn ?? firstPhysical),
        );
        if (column.leaveFor) {
          const doctor = assignedDoctor(row, column.leaveFor);
          const text = imported || clip.month === monthKey ? value.display : "";
          if (imported && doctor) {
            const days = parsePlannedLeave(text, monthKey);
            if (!days) {
              setMessage(t`Planned Leave needs dates such as 1-2, 3AM, 4-5.`);
              return;
            }
            const formatted = formatPlannedLeave(days);
            const previous = leaveEdits.get(doctor);
            if (previous && formatted && formatted !== previous) {
              setMessage(
                t`The pasted range has different Planned Leave dates for the same doctor.`,
              );
              return;
            }
            if (previous === undefined || formatted) {
              plannedLeave[doctor] = days;
              leaveEdits.set(doctor, formatted);
            }
          }
          row = setCell(row, { ...column, leaveFor: undefined }, text);
        } else if (column.slot) {
          const match = !value.corpId && value.display ? matchDoctor(value.display) : null;
          row =
            value.corpId && Object.hasOwn(state.doctors, value.corpId)
              ? setCell(row, column, value.corpId, value.appearance)
              : match?.corpId
                ? setCell(row, column, match.corpId, { suffix: match.suffix })
                : setCell(setCell(row, column, ""), { ...column, slot: undefined }, value.display);
        } else {
          if (!sameWorkbook && !value.corpId) validatePortableFormula(directText, worksheets);
          row = setCell(row, column, value.corpId ? value.display : directText);
        }
        const original = row.sourceCells?.[column.key];
        row = {
          ...row,
          sourceCells: {
            ...row.sourceCells,
            [column.key]: {
              ...(value.style ?? {}),
              text: undefined,
              nativeValue: original?.nativeValue,
              nativeStyleId: sameWorkbook ? (value.style?.nativeStyleId ?? "0") : "0",
              nativeFormat: sameWorkbook
                ? value.style?.nativeFormat
                : portableWardCellFormat(value.style),
            },
          },
        };
      }
      next[rowIndex] = row;
    }
    const shapes = clip.merges.map(({ top, left, height, width }) => ({
      rowIds: targetRows.slice(top, top + height).map(({ id }) => id),
      columns: targetColumns.slice(left, left + width).map(({ key }) => key),
    }));
    const structure: WardXlsxStructureEdit | undefined =
      next.length > rows.length
        ? {
            sheet: native.index,
            axis: "row",
            kind: "insert",
            start: rows.length,
            count: next.length - rows.length,
          }
        : undefined;
    const issue = onRowsChange(next, plannedLeave, undefined, {
      structure,
      explicitMerges: true,
      merges: [...(source?.merges ?? []).filter((shape) => !merged.includes(shape)), ...shapes],
    });
    setMessage(issue ?? "");
  }

  function paste(event: ClipboardEvent<HTMLTableElement>) {
    if (event.target instanceof HTMLInputElement) return;
    event.preventDefault();
    const target = event.target instanceof Element ? event.target.closest("[data-cell]") : null;
    const [targetRow, targetColumn] = (target?.getAttribute("data-cell") ?? "")
      .split(":")
      .map(Number);
    const origin =
      target && targetRow !== undefined && targetColumn !== undefined
        ? { row: targetRow, column: targetColumn }
        : selection;
    pasteSelection(
      origin,
      event.clipboardData.getData("text/plain"),
      event.clipboardData.getData("text/html"),
      event.clipboardData.getData(wardRangeMimeType),
    );
  }

  function pasteSelection(origin: CellPosition, raw: string, html: string, token: string) {
    try {
      const copied = readNativeClipboard(token || wardClipboardToken(html));
      if (copied?.cut) {
        if (
          !native ||
          !month.nativeWorkbook ||
          copied.workbook !== month.nativeWorkbook.bytes ||
          copied.month !== monthKey
        ) {
          setMessage(
            t`Paste cut cells within this workbook. Use Copy to paste into another workbook.`,
          );
          return;
        }
        const sourceSheet = month.sheets.find(
          ({ source }) => source?.native?.index === copied.sheet,
        );
        if (sourceSheet !== copied.cut.source || month.nativeWorkbook.edits !== copied.cut.edits) {
          cancelNativeCut(copied.token);
          setCutHint("");
          setMessage(t`The cut range changed. Select it and cut it again.`);
          return;
        }
        const width = copied.rows[0]?.length ?? 0;
        const targetColumns = columns.slice(origin.column, origin.column + width);
        const first = native.columns.findIndex(({ key }) => key === targetColumns[0]?.key);
        if (
          targetColumns.length !== width ||
          first < 0 ||
          targetColumns.some(({ key }, index) => native.columns[first + index]?.key !== key)
        ) {
          setMessage(t`Choose a destination with enough visible columns for the cut range.`);
          return;
        }
        const problem = onMoveCells({
          kind: "moveCells",
          sheet: copied.sheet,
          destinationSheet: native.index,
          from: { row: copied.firstRow, column: copied.firstColumn },
          to: { row: origin.row, column: first },
          width,
          height: copied.rows.length,
        });
        setMessage(problem ?? "");
        if (!problem) {
          cancelNativeCut(copied.token);
          setCutHint("");
          setSelection(origin);
          setPicked(
            selectCellRange(origin, {
              row: origin.row + copied.rows.length - 1,
              column: origin.column + width - 1,
            }),
          );
          deferredFocus.current = origin;
        }
        return;
      }
      if (isWardCutClipboard(html)) {
        setMessage(t`The cut range is no longer available. Select it and cut it again.`);
        return;
      }
      const edits = readWardTsv(raw);
      if (native) {
        const firstPhysical = native.columns.findIndex(
          ({ key }) => key === columns[origin.column]?.key,
        );
        if (firstPhysical < 0) return;
        const rich =
          copied ?? readWardHtmlClipboard(html, edits, { ...origin, column: firstPhysical });
        if (rich) {
          pasteNativeRange(origin, rich);
          return;
        }
      }
      if (raw) pastePlainRows(origin, edits, html);
      else setMessage(t`The clipboard has no cells to paste.`);
    } catch (error) {
      setMessage(error instanceof Error ? error.message : t`Could not paste these cells.`);
    }
  }

  async function triggerClipboard(action: "copy" | "cut" | "paste") {
    if (action === "paste") {
      if (!navigator.clipboard?.read) {
        setMessage(t`Select a destination and press ${shortcutKey}V to paste.`);
        return;
      }
      const target = clipboardTarget.current;
      try {
        const items = await navigator.clipboard.read();
        const type = `web ${wardRangeMimeType}`;
        const read = async (format: string) => {
          const item = items.find(({ types }) => types.includes(format));
          return item ? (await item.getType(format)).text() : "";
        };
        const [raw, html, token] = await Promise.all([
          read("text/plain"),
          read("text/html"),
          read(type),
        ]);
        if (target === clipboardTarget.current) pasteSelection(selection, raw, html, token);
      } catch {
        setMessage(t`Select a destination and press ${shortcutKey}V to paste.`);
      }
      return;
    }
    const data = new DataTransfer();
    copySelection(data, action === "cut");
    if (!data.types.length) return;
    const token = data.getData(wardRangeMimeType);
    try {
      if (!navigator.clipboard?.write || typeof ClipboardItem !== "function") throw new Error();
      const content: Record<string, Blob> = {};
      for (const type of ["text/plain", "text/html"])
        if (data.types.includes(type)) content[type] = new Blob([data.getData(type)], { type });
      const customType = `web ${wardRangeMimeType}`;
      if (token && ClipboardItem.supports?.(customType))
        content[customType] = new Blob([token], { type: wardRangeMimeType });
      await navigator.clipboard.write([new ClipboardItem(content)]);
    } catch {
      if (action === "cut") cancelNativeCut(token);
      setCutHint("");
      const shortcut = `${shortcutKey}${action === "cut" ? "X" : "C"}`;
      setMessage(t`Select cells and press ${shortcut} to use the clipboard.`);
    }
  }

  function pastePlainRows(origin: CellPosition, edits: string[][], html: string) {
    const next = [...rows];
    const leaveEdits = new Map<string, LeaveDays>();
    if (edits.length > 500) {
      setMessage(t`Paste up to 500 rows at a time.`);
      return;
    }
    const styles = readAssignmentClipboardStyles(html, edits);
    const occupied = new Map<string, number>();
    if (special) {
      for (const { corpId } of rows)
        if (corpId) occupied.set(corpId, (occupied.get(corpId) ?? 0) + 1);
    }
    for (const [offset, line] of edits.entries()) {
      const row = origin.row + offset;
      next[row] ??= createAssignmentRow();
      const cells = [...line.entries()].filter(
        ([distance]) => origin.column + distance < columns.length,
      );
      cells.sort(
        ([left], [right]) =>
          Number(!!columns[origin.column + left]?.leaveFor) -
          Number(!!columns[origin.column + right]?.leaveFor),
      );
      for (const [distance, rawValue] of cells) {
        const column = origin.column + distance;
        const field = columnAt({ row, column });
        if (!field) break;
        const previousDoctor = next[row]?.corpId;
        const eligible = special
          ? (id: string) =>
              !regularIds.has(id) && (occupied.get(id) ?? 0) <= Number(previousDoctor === id)
          : undefined;
        const assignment = field.slot ? lookupDoctor(rawValue, eligible) : null;
        const value = field.slot ? (assignment?.corpId ?? null) : textValue(field, rawValue);
        if (value === null) {
          const address = `${columnLetter(column)}${row + 1}`;
          setMessage(
            field.slot
              ? t`${address}: Select a matching doctor for ${rawValue}.`
              : t`${address}: Invalid value for ${field.label}.`,
          );
          return;
        }
        if (!field.leaveFor) {
          const batch = edits.length > 1 || cells.length > 1;
          const span = (batch && !native ? manualMerges : merges).get(field.key)?.get(row);
          if (batch && (span || (native && sourceRectangles.get(row)?.has(column)))) {
            setMessage(t`Split merged cells before pasting a range over them.`);
            return;
          }
          if (field.slot === "additional") {
            if (previousDoctor)
              occupied.set(previousDoctor, (occupied.get(previousDoctor) ?? 1) - 1);
            if (value) occupied.set(value, (occupied.get(value) ?? 0) + 1);
          }
          const appearance = {
            ...styles[offset]?.[distance],
            suffix: assignment?.suffix,
          };
          for (let targetRow = span?.start ?? row; targetRow <= (span?.end ?? row); targetRow += 1)
            next[targetRow] = setCell(next[targetRow]!, field, value, appearance);
          continue;
        }
        const corpId = assignedDoctor(next[row], field.leaveFor);
        const address = `${columnLetter(column)}${row + 1}`;
        if (!corpId) {
          if (!value) continue;
          setMessage(t`${address}: Select a doctor before entering Planned Leave.`);
          return;
        }
        const days = parsePlannedLeave(value, monthKey);
        if (!days) {
          setMessage(t`${address}: Enter dates in this month, for example 1-2, 3AM, 4-5.`);
          return;
        }
        const previous = leaveEdits.get(corpId);
        if (
          previous &&
          value &&
          Object.keys(previous).length &&
          formatPlannedLeave(previous) !== formatPlannedLeave(days)
        ) {
          const name = state.doctors[corpId]?.name ?? corpId;
          setMessage(t`${address}: More than one Planned Leave value for ${name}.`);
          return;
        }
        leaveEdits.set(corpId, value ? days : (previous ?? days));
      }
    }
    setMessage("");
    const plannedLeave = { ...month.plannedLeave };
    for (const [corpId, days] of leaveEdits) {
      if (native || Object.keys(days).length) plannedLeave[corpId] = days;
      else delete plannedLeave[corpId];
    }
    if (native && next.length > rows.length) {
      const structure: WardXlsxStructureEdit = {
        sheet: native.index,
        axis: "row",
        kind: "insert",
        start: rows.length,
        count: next.length - rows.length,
      };
      const issue = onRowsChange(next, plannedLeave, undefined, {
        structure,
        merges: rowMergesAfterEdit(rows, source?.merges ?? [], next, structure),
      });
      if (issue) setMessage(issue);
      return;
    }
    onRowsChange(next, plannedLeave);
  }

  function closeChooser(
    value: string | undefined,
    key?: string,
    backwards = false,
    query?: string,
  ) {
    if (!chooser) return;
    if (key !== "Blur") {
      const next = key ? movement(key, backwards, chooser.at, columns.length) : null;
      const restore = next && next.row >= 0 && next.row < rows.length ? next : chooser.at;
      deferredFocus.current = restore;
      setSelection(restore);
      resetPicked(restore);
    }
    if (value !== undefined) updateCell(chooser.at, value, query);
    setChooser(null);
  }

  function insertRow(index: number) {
    const next = [...rows];
    next.splice(index, 0, createAssignmentRow());
    if (native) {
      const problem = changeNativeRows(next, {
        kind: "insert",
        axis: "row",
        sheet: native.index,
        start: index,
        count: 1,
      });
      if (problem) return setMessage(problem);
    } else onRowsChange(next);
    const at = { ...selection, row: index };
    resetPicked(at);
    setSelection(at);
    deferredFocus.current = at;
  }

  function changeNativeRows(next: AssignmentRow[], structure: WardXlsxStructureEdit) {
    return onRowsChange(next, undefined, undefined, {
      structure,
      merges: rowMergesAfterEdit(rows, source?.merges ?? [], next, structure),
    });
  }

  function selectWorksheetRow(row: number, extend: boolean) {
    const at = { row, column: 0 };
    const start = extend ? { ...anchor.current, column: 0 } : at;
    if (!extend) anchor.current = at;
    setSelection(at);
    setPicked(selectCellRange(start, { row, column: columns.length - 1 }));
  }

  function selectWorksheetColumn(column: number, extend: boolean) {
    const at = { row: 0, column };
    const start = extend ? { row: 0, column: anchor.current.column } : at;
    if (!extend) anchor.current = at;
    setSelection(at);
    setPicked(selectCellRange(start, { column, row: Math.max(0, rows.length - 1) }));
  }

  function updateWorksheetColumn(key: string, kind: "insert" | "delete", after: boolean) {
    if (!native) return;
    const position = native.columns.findIndex((column) => column.key === key);
    if (position < 0) return;
    const start = position + Number(after);
    const problem = changeNativeColumns(
      { sheet: native.index, axis: "column", kind, start, count: 1 },
      kind === "insert" ? { key: crypto.randomUUID(), width: 96 } : undefined,
    );
    setMessage(problem ?? "");
  }

  function changeNativeColumns(
    structure: WardXlsxStructureEdit,
    inserted?: NonNullable<WardSheetSource["native"]>["columns"][number],
  ) {
    if (!native) return undefined;
    const next = moveColumnRange(structure, native.columns, inserted);
    if (columnEditSplitsLeave(next, native.leavePartners))
      return t`Keep a Planned Leave column beside its doctor column.`;
    const nextMerges = columnMergesAfterEdit(native.columns, source?.merges ?? [], next, structure);
    if (!nextMerges) return t`This edit would split a merged range or move its anchor.`;
    let nextRows = rows;
    if (structure.kind === "delete") {
      const key = native.columns[structure.start]!.key;
      nextRows = rows.map((row) => {
        const cells = { ...row.cells };
        const sourceCells = { ...row.sourceCells };
        const slots = { ...row.slots };
        const appearance = { ...row.appearance };
        delete cells[key];
        delete sourceCells[key];
        delete slots[key];
        delete appearance[key];
        return { ...row, cells, sourceCells, slots, appearance };
      });
    }
    return onRowsChange(nextRows, undefined, undefined, {
      structure,
      merges: nextMerges,
      columns: next,
    });
  }

  function openMoveColumns(key: string) {
    if (!native) return;
    const position = native.columns.findIndex((column) => column.key === key);
    if (position < 0) return;
    const visibleIndex = columns.findIndex((column) => column.key === key);
    const range = picked.ranges.find(
      ({ start, end }) =>
        start.row === 0 &&
        end.row === rows.length - 1 &&
        start.column <= visibleIndex &&
        visibleIndex <= end.column,
    );
    let start = range
      ? native.columns.findIndex((column) => column.key === columns[range.start.column]?.key)
      : position;
    let end = range
      ? native.columns.findIndex((column) => column.key === columns[range.end.column]?.key)
      : position;
    for (const [doctor, leave] of Object.entries(native.leavePartners)) {
      const left = native.columns.findIndex((column) => column.key === doctor);
      const right = native.columns.findIndex((column) => column.key === leave);
      if (left >= 0 && right >= 0 && left <= end && right >= start) {
        start = Math.min(start, left);
        end = Math.max(end, right);
      }
    }
    setMoveColumns({ start, end });
    setMoveBefore("");
    setMoveError("");
  }

  function submitMoveColumns() {
    if (!moveColumns || !native) return;
    const address = moveBefore.trim().toUpperCase();
    const before = /^[A-Z]{1,3}$/.test(address)
      ? [...address].reduce((column, letter) => column * 26 + letter.charCodeAt(0) - 64, 0) - 1
      : -1;
    if (before < 0 || before > native.columns.length) {
      setMoveError(t`Enter a column from A to ${columnLetter(native.columns.length)}.`);
      return;
    }
    const { start, end } = moveColumns;
    if (before < start || before > end + 1) {
      const problem = changeNativeColumns({
        sheet: native.index,
        axis: "column",
        kind: "move",
        start,
        count: end - start + 1,
        before,
      });
      if (problem) return setMoveError(problem);
    }
    setMoveColumns(null);
  }

  function nativePickedRows() {
    const indexes = picked.ranges.flatMap(({ start, end }) => [start.row, end.row]);
    const start = Math.min(...indexes);
    const end = Math.max(...indexes);
    return extendThroughMergedRows(rows, source?.merges ?? [], { start, end });
  }

  function removeSelectedRows() {
    if (!activeRow) return;
    const { start, end } = native
      ? nativePickedRows()
      : { start: selection.row, end: selection.row };
    const count = end - start + 1;
    const next = rows.filter((_row, index) => index < start || index > end);
    if (native) {
      const problem = changeNativeRows(next, {
        kind: "delete",
        axis: "row",
        sheet: native.index,
        start,
        count,
      });
      if (problem) return setMessage(problem);
    } else onRowsChange(next);
    const at = { ...selection, row: Math.max(0, Math.min(start, next.length - 1)) };
    resetPicked(at);
    setSelection(at);
  }

  function submitMoveRows() {
    if (!moveRows || !native) return;
    const before = Number(moveBefore) - 1;
    if (!Number.isInteger(before) || before < 0 || before > rows.length) {
      setMoveError(t`Enter a row from 1 to ${rows.length + 1}.`);
      return;
    }
    const { start, end } = moveRows;
    if (start <= before && before <= end + 1) {
      setMoveRows(null);
      return;
    }
    if (boundarySplitsMergedRows(rows, source?.merges ?? [], before)) {
      setMoveError(t`This destination splits a merged range. Choose another row.`);
      return;
    }
    const next = [...rows];
    const count = end - start + 1;
    const moved = next.splice(start, count);
    const destination = before > end ? before - count : before;
    next.splice(destination, 0, ...moved);
    const problem = changeNativeRows(next, {
      kind: "move",
      axis: "row",
      sheet: native.index,
      start,
      count,
      before,
    });
    if (problem) {
      setMoveError(problem);
      return;
    }
    const at = { column: selection.column, row: destination };
    resetPicked(at);
    setSelection(at);
    deferredFocus.current = at;
    setMoveRows(null);
  }

  return (
    <>
      <section
        aria-label={t`Worksheet editing tools`}
        className="ward-edit-tools border-y border-border bg-muted/40 px-3 py-1"
      >
        <div className="ward-tool-group">
          <Button
            variant="ghost"
            size="sm"
            disabled={!canUndo}
            onClick={onUndo}
            title={t`Undo (${shortcutKey}Z)`}
          >
            <Undo2 aria-hidden="true" data-icon="inline-start" />
            <Trans>Undo</Trans>
          </Button>
          <Button
            variant="ghost"
            size="sm"
            disabled={!canRedo}
            onClick={onRedo}
            title={t`Redo (${shortcutKey}Shift+Z)`}
          >
            <Redo2 aria-hidden="true" data-icon="inline-start" />
            <Trans>Redo</Trans>
          </Button>
        </div>
        {native && (
          <div className="ward-tool-group">
            <Button
              variant="ghost"
              size="sm"
              disabled={!activeRow}
              onClick={() => void triggerClipboard("cut")}
              title={t`Cut selected cells (${shortcutKey}X)`}
            >
              <Scissors aria-hidden="true" data-icon="inline-start" />
              <Trans>Cut</Trans>
            </Button>
            <Button
              variant="ghost"
              size="sm"
              disabled={!activeRow}
              onClick={() => void triggerClipboard("copy")}
              title={t`Copy selected cells (${shortcutKey}C)`}
            >
              <Copy aria-hidden="true" data-icon="inline-start" />
              <Trans>Copy</Trans>
            </Button>
            <Button
              variant="ghost"
              size="sm"
              disabled={!activeColumn}
              onClick={() => void triggerClipboard("paste")}
              title={t`Paste at the selected cell (${shortcutKey}V)`}
            >
              <ClipboardPaste aria-hidden="true" data-icon="inline-start" />
              <Trans>Paste</Trans>
            </Button>
          </div>
        )}
        <div className="ward-tool-group">
          {native && (
            <>
              <Button
                variant="ghost"
                size="sm"
                disabled={!activeRow}
                className="font-bold aria-pressed:bg-accent"
                aria-pressed={
                  multiPicked
                    ? undefined
                    : !!(activeSource?.nativeFormat?.bold ?? activeSource?.bold)
                }
                onClick={() => toggleFontStyle("bold")}
                title={t`Bold (${shortcutKey}B)`}
              >
                <Trans>Bold</Trans>
              </Button>
              <Button
                variant="ghost"
                size="sm"
                disabled={!activeRow}
                className="italic aria-pressed:bg-accent"
                aria-pressed={
                  multiPicked
                    ? undefined
                    : !!(activeSource?.nativeFormat?.italic ?? activeSource?.italic)
                }
                onClick={() => toggleFontStyle("italic")}
                title={t`Italic (${shortcutKey}I)`}
              >
                <Trans>Italic</Trans>
              </Button>
              <Button variant="ghost" size="sm" disabled={!activeRow} onClick={openCellFormat}>
                <Trans>Format cells</Trans>
              </Button>
            </>
          )}
          <Button
            variant="ghost"
            size="sm"
            disabled={!multiPicked || !selectedMergeRuns.length}
            onClick={mergeSelection}
          >
            <Trans>Merge cells</Trans>
          </Button>
          <Button
            variant="ghost"
            size="sm"
            disabled={!activeMerge && (!multiPicked || !selectedMergeRuns.length)}
            onClick={unmergeSelection}
          >
            <Trans>Unmerge cells</Trans>
          </Button>
        </div>
        <div className="ward-tool-group">
          <DropdownMenu>
            <DropdownMenuTrigger render={<Button variant="ghost" size="sm" />}>
              <Trans>Edit rows</Trans>
              <ChevronDown aria-hidden="true" data-icon="inline-end" />
            </DropdownMenuTrigger>
            <DropdownMenuContent className="w-max">
              <DropdownMenuItem disabled={!activeRow} onClick={() => insertRow(selection.row)}>
                <Trans>Insert row above</Trans>
              </DropdownMenuItem>
              <DropdownMenuItem disabled={!activeRow} onClick={() => insertRow(selection.row + 1)}>
                <Trans>Insert row below</Trans>
              </DropdownMenuItem>
              <DropdownMenuItem onClick={() => insertRow(rows.length)}>
                <Trans>Add row at end</Trans>
              </DropdownMenuItem>
              {native && (
                <DropdownMenuItem
                  disabled={!activeRow}
                  onClick={() => {
                    setMoveRows(nativePickedRows());
                    setMoveBefore("");
                    setMoveError("");
                  }}
                >
                  <Trans>Move rows</Trans>
                </DropdownMenuItem>
              )}
              {onFirstDoctorRowChange && (
                <>
                  <DropdownMenuSeparator />
                  <DropdownMenuGroup>
                    {doctorStart !== undefined && (
                      <DropdownMenuLabel>
                        <Trans>Doctor names start at row {doctorStart + 1}</Trans>
                      </DropdownMenuLabel>
                    )}
                    {doctorStart !== selection.row && activeRow && (
                      <DropdownMenuItem onClick={() => onFirstDoctorRowChange(selection.row)}>
                        <Trans>Start doctor names at row {selection.row + 1}</Trans>
                      </DropdownMenuItem>
                    )}
                  </DropdownMenuGroup>
                </>
              )}
              <DropdownMenuSeparator />
              <DropdownMenuItem
                disabled={!activeRow}
                variant="destructive"
                onClick={removeSelectedRows}
              >
                {native ? <Trans>Delete selected rows</Trans> : <Trans>Delete selected row</Trans>}
              </DropdownMenuItem>
            </DropdownMenuContent>
          </DropdownMenu>
          {columns[selection.column] && (
            <DropdownMenu>
              <DropdownMenuTrigger render={<Button variant="ghost" size="sm" />}>
                <Trans>Edit column</Trans>
                <ChevronDown aria-hidden="true" data-icon="inline-end" />
              </DropdownMenuTrigger>
              <DropdownMenuContent className="w-max">
                {columnMenuItems(columns[selection.column]!, selection.column)}
              </DropdownMenuContent>
            </DropdownMenu>
          )}
        </div>
        {activeColumn?.slot && activeValue && (
          <div className="ward-tool-group">
            <DropdownMenu>
              <DropdownMenuTrigger render={<Button variant="ghost" size="sm" />}>
                <Trans>Edit doctor details</Trans>
                <ChevronDown aria-hidden="true" data-icon="inline-end" />
              </DropdownMenuTrigger>
              <DropdownMenuContent className="w-max">
                {marker && activeValue && (
                  <DropdownMenuItem onClick={toggleResponsibility}>
                    {marker === "#" ? (
                      marked ? (
                        <Trans>Remove Intern mentor</Trans>
                      ) : (
                        <Trans>Mark as Intern mentor</Trans>
                      )
                    ) : marked ? (
                      <Trans>Remove Ward physician</Trans>
                    ) : (
                      <Trans>Mark as Ward physician</Trans>
                    )}
                  </DropdownMenuItem>
                )}
                {activeColumn?.slot &&
                  activeValue &&
                  doctorQualifiers.map((qualifier) => {
                    const enabled = qualifiers.has(qualifier);
                    return (
                      <DropdownMenuItem
                        key={qualifier}
                        onClick={() =>
                          changeDoctorSuffix((suffix) =>
                            setDoctorQualifier(suffix, qualifier, !enabled),
                          )
                        }
                      >
                        {enabled ? (
                          <Trans>Remove {qualifier}</Trans>
                        ) : (
                          <Trans>Add {qualifier}</Trans>
                        )}
                      </DropdownMenuItem>
                    );
                  })}
                {leaveDisplay !== "column" && activeColumn?.slot && activeValue && (
                  <DropdownMenuItem onClick={() => setLeaveEditor(selection)}>
                    <Trans>Edit Planned Leave</Trans>
                  </DropdownMenuItem>
                )}
              </DropdownMenuContent>
            </DropdownMenu>
          </div>
        )}
      </section>
      <div className="flex shrink-0 items-center gap-2 border-b border-border bg-background px-3 py-1">
        <output
          className="min-w-12 shrink-0 rounded border border-border px-1.5 py-0.5 text-center font-mono text-caption"
          aria-label={t`Selected cells`}
        >
          {activeRow && activeColumn ? selectedAddress : "—"}
        </output>
        <button
          type="button"
          className="flex min-w-0 flex-1 items-center gap-2 rounded px-1.5 py-0.5 text-start text-body-sm text-muted-foreground hover:bg-accent focus-visible:outline-2 focus-visible:outline-ring"
          disabled={!activeRow || !activeColumn}
          onClick={() => editCell(selection)}
          aria-label={t`Edit selected cell`}
          title={t`Edit selected cell (F2)`}
        >
          <Pencil aria-hidden="true" size={13} className="shrink-0" />
          <span className="truncate">{activeLabel || <Trans>Edit selected cell</Trans>}</span>
        </button>
      </div>
      {(message || cutHint || previewNotice) && (
        <p
          role={message ? "alert" : "status"}
          className={`shrink-0 border-b border-border px-3 py-1.5 text-body-sm ${message ? "text-destructive" : "text-muted-foreground"}`}
        >
          {message || cutHint || previewNotice}
        </p>
      )}
      {formatSelection && (
        <WardCellFormatDialog
          rangeLabel={formatSelection.label}
          onApply={(format) => applyCellFormat(formatSelection, format)}
          onClose={() => setFormatSelection(null)}
        />
      )}
      {moveRows && (
        <Dialog
          open
          onOpenChange={(open) => {
            if (!open) setMoveRows(null);
          }}
        >
          <DialogContent>
            <DialogTitle>
              <Trans>Move rows</Trans>
            </DialogTitle>
            <form
              className="flex flex-col gap-4"
              onSubmit={(event) => {
                event.preventDefault();
                submitMoveRows();
              }}
            >
              <Field>
                <FieldLabel htmlFor="ward-move-row">
                  <Trans>
                    Move rows ${moveRows.start + 1}–${moveRows.end + 1} before
                  </Trans>
                </FieldLabel>
                <Input
                  id="ward-move-row"
                  type="number"
                  size="sm"
                  min={1}
                  max={rows.length + 1}
                  value={moveBefore}
                  required
                  onChange={(event) => setMoveBefore(event.target.value)}
                />
              </Field>
              {moveError && (
                <p role="alert" className="text-body-sm text-destructive">
                  {moveError}
                </p>
              )}
              <div className="flex justify-end gap-2">
                <Button type="button" variant="ghost" onClick={() => setMoveRows(null)}>
                  <Trans>Cancel</Trans>
                </Button>
                <Button type="submit">
                  <Trans>Move</Trans>
                </Button>
              </div>
            </form>
          </DialogContent>
        </Dialog>
      )}
      {moveColumns && (
        <Dialog
          open
          onOpenChange={(open) => {
            if (!open) setMoveColumns(null);
          }}
        >
          <DialogContent>
            <DialogTitle>
              <Trans>Move columns</Trans>
            </DialogTitle>
            <form
              className="flex flex-col gap-4"
              onSubmit={(event) => {
                event.preventDefault();
                submitMoveColumns();
              }}
            >
              <Field>
                <FieldLabel htmlFor="ward-move-column">
                  <Trans>
                    Move columns ${columnLetter(moveColumns.start)}–${columnLetter(moveColumns.end)}{" "}
                    before
                  </Trans>
                </FieldLabel>
                <Input
                  id="ward-move-column"
                  size="sm"
                  required
                  value={moveBefore}
                  onChange={(event) => setMoveBefore(event.target.value)}
                />
              </Field>
              {moveError && (
                <p role="alert" className="text-body-sm text-destructive">
                  {moveError}
                </p>
              )}
              <div className="flex justify-end gap-2">
                <Button type="button" variant="ghost" onClick={() => setMoveColumns(null)}>
                  <Trans>Cancel</Trans>
                </Button>
                <Button type="submit">
                  <Trans>Move</Trans>
                </Button>
              </div>
            </form>
          </DialogContent>
        </Dialog>
      )}
      <section
        ref={scrollBox}
        className="ward-grid-scroll min-h-32 flex-1 overflow-auto"
        aria-label={t`Assignment worksheet`}
        data-theme={source ? "light" : undefined}
        data-native={!!native || undefined}
        style={
          {
            "--ward-row-height": `${virtualSheetRowHeight}px`,
            "--ward-native-frozen-height": `${frozenRows.total}px`,
            scrollPaddingInlineStart: widths.pinned,
          } as CSSProperties
        }
        onScroll={(event) => {
          const { scrollTop, scrollLeft } = event.currentTarget;
          scrollPositions.current.set(scrollKey, { top: scrollTop, left: scrollLeft });
          if (virtual || (native && widths.count))
            updateScroll(virtual ? scrollTop : viewport.top, scrollLeft);
        }}
        onPointerDown={startPointerSelection}
        onPointerMove={movePointerSelection}
        onPointerUp={stopPointerSelection}
        onPointerCancel={stopPointerSelection}
        onLostPointerCapture={(event) => {
          if (event.target === event.currentTarget) stopPointerSelection(event);
        }}
      >
        <table
          className="ward-grid"
          data-virtual={virtual || undefined}
          data-source-format={source ? true : undefined}
          aria-rowcount={projection.rows.length + (native ? 1 : 2)}
          style={
            {
              width: `calc(${widths.total}px + var(--ward-resize-table-delta, 0px))`,
              ...widths.frozenStyles,
              ...(source?.headingFont && { fontFamily: `"${source.headingFont}", serif` }),
            } as CSSProperties
          }
          ref={table}
          onPaste={paste}
          onCopy={copyPicked}
          onCut={(event) => copyPicked(event, true)}
        >
          {!!source?.titleLines.length && (
            <caption className="ward-grid-source-title">
              {source.titleLines.map((line, index) => (
                <span key={line} className={index === 1 ? "ward-grid-source-month" : undefined}>
                  {line}
                </span>
              ))}
            </caption>
          )}
          <colgroup>
            <col style={{ width: rowNumberWidth }} />
            {columns.map((column, index) => (
              <col
                key={column.key}
                style={{ width: `var(--ward-resize-width-${index}, ${column.width}px)` }}
              />
            ))}
          </colgroup>
          <thead>
            <tr className="ward-grid-letters">
              <th scope="col" className="ward-grid-row-number">
                #
              </th>
              {columns.map((column, index) => renderColumnHeader(column, index, true))}
            </tr>
            {!native && (
              <tr className="ward-grid-headings">
                <th scope="col" className="ward-grid-row-number">
                  <span className="sr-only">
                    <Trans>Row</Trans>
                  </span>
                </th>
                {columns.map((column, index) => renderColumnHeader(column, index, false))}
              </tr>
            )}
          </thead>
          <tbody>
            {displayRows.map((entry) => {
              if ("gap" in entry && entry.gap !== undefined) {
                return (
                  <tr key={entry.key} inert className="ward-grid-spacer">
                    <td colSpan={columns.length + 1} style={{ height: entry.gap }} />
                  </tr>
                );
              }
              if (!("index" in entry) || entry.index === undefined) return null;
              if (entry.group) {
                const leads = groupLeads;
                const leadId =
                  leads && Object.hasOwn(leads, entry.group) ? leads[entry.group] : undefined;
                const leadName = leadId && state.doctors[leadId]?.name;
                const displayedLead = leadName ? displayDoctorName(leadName) : null;
                const editingLead = !!groupField && groupEditor === entry.index;
                return (
                  <tr
                    key={entry.key}
                    className="ward-grid-group"
                    aria-rowindex={(projection.positions[entry.index] ?? entry.index) + 2}
                  >
                    <td
                      colSpan={columns.length + 1}
                      style={
                        source?.groupBackgrounds &&
                        Object.hasOwn(source.groupBackgrounds, entry.group)
                          ? { backgroundColor: source.groupBackgrounds[entry.group] }
                          : groupStyle
                      }
                    >
                      <div className="ward-grid-group-label">
                        <span>{entry.group}</span>
                        {editingLead && groupField && entry.group ? (
                          <div className="w-48">
                            <CellChoiceEditor
                              label={t`${groupLeadTitle} for ${entry.group}`}
                              initialQuery={leadName || ""}
                              choices={allDoctors.map((doctor) => ({
                                value: doctor.corpId,
                                label: doctor.name,
                                detail: doctor.corpId,
                                keywords: doctor.aliases,
                              }))}
                              canMove={() => false}
                              onFinish={(value, key) => {
                                if (value !== undefined && entry.group)
                                  onGroupLeadChange(groupField.id, entry.group, value);
                                if (key !== "Blur") deferredGroupFocus.current = entry.index;
                                setGroupEditor(null);
                              }}
                            />
                          </div>
                        ) : (
                          groupLeadTitle && (
                            <>
                              {displayedLead && !leadInSection.has(entry.index) && (
                                <span className="ward-grid-doctor-details text-body-sm font-normal">
                                  <span>{displayedLead.name}</span>
                                  <span className="ward-grid-tags">
                                    <span className="ward-grid-tag">{groupLeadTitle}</span>
                                    {[...displayedLead.tags].map((tag) => (
                                      <span key={tag} className="ward-grid-tag">
                                        {tag}
                                      </span>
                                    ))}
                                  </span>
                                </span>
                              )}
                              <Button
                                type="button"
                                variant="ghost"
                                size="icon-xs"
                                className="ward-grid-edit-group-lead"
                                aria-label={t`Edit ${groupLeadTitle} for ${entry.group}`}
                                title={t`Edit ${groupLeadTitle}`}
                                ref={(node) => {
                                  if (node && deferredGroupFocus.current === entry.index) {
                                    deferredGroupFocus.current = null;
                                    node.focus();
                                  }
                                }}
                                onClick={() => setGroupEditor(entry.index)}
                              >
                                <Pencil aria-hidden="true" />
                              </Button>
                            </>
                          )
                        )}
                      </div>
                    </td>
                  </tr>
                );
              }
              const rowIndex = entry.index;
              const row = rows[rowIndex]!;
              const stickyTop = rowStickyTop(rowIndex);
              return (
                <tr
                  key={entry.key}
                  className="ward-grid-detail"
                  aria-rowindex={(projection.positions[rowIndex] ?? rowIndex) + (native ? 2 : 3)}
                  style={
                    native
                      ? {
                          height: `var(--ward-resize-row-${rowIndex}, ${nativeSheetRowHeight(row)}px)`,
                        }
                      : undefined
                  }
                >
                  <th
                    scope="row"
                    className="ward-grid-row-number"
                    data-active={selection.row === rowIndex || undefined}
                    data-freeze-row={stickyTop ? true : undefined}
                    style={stickyTop ? { insetBlockStart: stickyTop } : undefined}
                  >
                    {native ? (
                      <>
                        <button
                          type="button"
                          className="ward-grid-row-button"
                          aria-label={t`Select row ${rowIndex + 1}`}
                          onClick={(event) => selectWorksheetRow(rowIndex, event.shiftKey)}
                        >
                          {rowIndex + 1}
                        </button>
                        {renderRowResizeHandle(row, rowIndex)}
                      </>
                    ) : (
                      (row.sourceRow ?? rowIndex + 1)
                    )}
                  </th>
                  {columns.map((baseColumn, columnIndex) => {
                    const at = { row: rowIndex, column: columnIndex };
                    const column = columnAt(at) ?? baseColumn;
                    const rectangle = sourceRectangles.get(rowIndex)?.get(columnIndex);
                    if (rectangle && rectangle.startColumn !== columnIndex) return null;
                    const lastColumn = rectangle?.endColumn ?? columnIndex;
                    const frozen = frozenCellPosition(lastColumn, widths.count);
                    const visibleSpan = spanInWindow(at, entry.window);
                    if (visibleSpan.start !== rowIndex) return null;
                    const rowSpan = visibleSpan.end - rowIndex + 1;
                    const cellTop = rowStickyTop(rowIndex, visibleSpan.end);
                    const selected =
                      selection.column >= columnIndex &&
                      selection.column <= lastColumn &&
                      selection.row >= rowIndex &&
                      selection.row <= visibleSpan.end;
                    if (
                      !selected &&
                      rowSpan === 1 &&
                      lastColumn === columnIndex &&
                      offscreenDays.has(columnIndex)
                    ) {
                      return (
                        <td
                          key={column.key}
                          data-deferred-day
                          data-grid-row={rowIndex}
                          data-grid-column={columnIndex}
                          aria-hidden="true"
                        />
                      );
                    }
                    let inRange = false;
                    if (multiPicked || !selected) {
                      for (let row = rowIndex; row <= visibleSpan.end; row += 1) {
                        for (let col = columnIndex; col <= lastColumn; col += 1) {
                          if (isCellSelected(picked, { row, column: col })) inRange = true;
                        }
                        if (inRange) break;
                      }
                    }
                    const editing = editor?.at.row === rowIndex && editor.at.column === columnIndex;
                    const choosing =
                      chooser?.at.row === rowIndex && chooser.at.column === columnIndex;
                    const rowLabel = native ? rowIndex + 1 : (row.sourceRow ?? rowIndex + 1);
                    const label = t`${column.ariaLabel ?? column.label}, row ${rowLabel}`;
                    const sourceCell = row.sourceCells?.[column.key];
                    const conditionalFormat =
                      native &&
                      workbookPreview?.conditionalStyle(native.index, rowIndex, column.key);
                    const baseStyle = sourceCell?.nativeFormat
                      ? { ...sourceCell, ...sourceCell.nativeFormat }
                      : sourceCell;
                    const original = conditionalFormat
                      ? { ...baseStyle, ...conditionalFormat }
                      : baseStyle;
                    const cellStyle = sourceCellStyle(original) ?? columnStyles[columnIndex];
                    const leaveDoctor = column.leaveFor ? assignedDoctor(row, column.leaveFor) : "";
                    const canonicalLeave = month.plannedLeave?.[leaveDoctor];
                    const inheritedLeave =
                      native && column.leaveFor ? nativeCellText(row, column) : "";
                    const leave = column.leaveFor
                      ? readPlannedLeave(
                          canonicalLeave ?? (inheritedLeave ? [inheritedLeave] : undefined),
                          monthKey,
                        )
                      : null;
                    const displayedLeave =
                      !native || (leaveDoctor && canonicalLeave !== undefined)
                        ? leave?.display
                        : undefined;
                    const calculated =
                      native && !column.slot && !column.leaveFor
                        ? workbookPreview?.calculated(native.index, rowIndex, column.key)
                        : undefined;
                    const value = column.slot
                      ? assignedDoctor(row, column.slot)
                      : (displayedLeave ??
                        (native
                          ? (calculated?.text ??
                            nativeCellText(
                              row,
                              column,
                              rowIndex === native.calendarHeader &&
                                native.dailyColumns.includes(column.key)
                                ? native.calendarDate1904 === true
                                : undefined,
                            ))
                          : (original?.text ?? row.cells[column.key] ?? "")));
                    const appearance = column.slot ? row.appearance?.[column.slot] : undefined;
                    const unmatchedDoctor =
                      !!column.slot && !value && !!row.cells[column.key]?.trim();
                    const displayedDoctor = column.slot
                      ? displayDoctorName(
                          state.doctors[value]?.name ?? (value || row.cells[column.key] || ""),
                        )
                      : null;
                    const tags: string[] = [];
                    const { tags: notes, remaining } = readDoctorQualifiers(appearance?.suffix);
                    const cellMarker = responsibilityMarker(column.slot);
                    const hasRole = cellMarker && hasResponsibilityMarker(remaining, cellMarker);
                    if (hasRole)
                      tags.push(cellMarker === "#" ? t`Intern mentor` : t`Ward physician`);
                    const group = groupField && row.cells[groupField.id]?.trim();
                    if (
                      column.slot &&
                      value &&
                      group &&
                      groupLeadTitle &&
                      groupLeads &&
                      Object.hasOwn(groupLeads, group) &&
                      groupLeads[group] === value
                    )
                      tags.push(groupLeadTitle);
                    if (displayedDoctor) tags.push(...displayedDoctor.tags);
                    for (const note of notes) {
                      if (!tags.includes(note)) tags.push(note);
                    }
                    const suffix =
                      cellMarker && hasRole
                        ? setResponsibilityMarker(remaining, cellMarker, false)
                        : remaining;
                    const shown = displayedDoctor
                      ? formatAssignmentLabel(displayedDoctor.name, { suffix })
                      : value;
                    const spillWidth =
                      native &&
                      original?.align === "left" &&
                      !original.wrapText &&
                      !original.shrinkToFit &&
                      rowSpan === 1 &&
                      lastColumn === columnIndex &&
                      !column.slot &&
                      !column.leaveFor &&
                      shown &&
                      !shown.includes("\n")
                        ? textSpillWidth(row, rowIndex, columnIndex)
                        : undefined;
                    const wrappedFontSize =
                      native && rowSpan === 1 && shown.includes("\n")
                        ? Math.min(original?.fontSize ?? 13, (nativeSheetRowHeight(row) - 3) / 2.24)
                        : undefined;
                    const calendarOpen =
                      leaveEditor?.column === columnIndex &&
                      leaveEditor.row >= rowIndex &&
                      leaveEditor.row <= visibleSpan.end;
                    const doctorLeave =
                      column.slot && value && (leaveDisplay === "below-name" || calendarOpen)
                        ? readPlannedLeave(month.plannedLeave?.[value], monthKey)
                        : null;
                    const inlineLeave = leaveDisplay === "below-name" ? doctorLeave?.display : "";
                    const calendarLeave = leaveDoctor ? leave : calendarOpen ? doctorLeave : null;
                    const cellDetails = [shown, ...tags, inlineLeave].filter(Boolean).join(", ");
                    const cellLabel = shown ? `${label}: ${cellDetails}` : label;
                    const button = (
                      <button
                        type="button"
                        className="ward-grid-cell justify-between"
                        data-cell={`${rowIndex}:${columnIndex}`}
                        tabIndex={selected ? 0 : -1}
                        aria-label={cellLabel}
                        title={
                          unmatchedDoctor
                            ? t`Match this name to the Doctor Contact List: ${shown}`
                            : leave?.needsReview
                              ? t`Review previous Planned Leave: ${shown}`
                              : calculated?.live === false
                                ? t`Open in Excel to recalculate: ${shown}`
                                : shown
                                  ? cellDetails
                                  : undefined
                        }
                        ref={(node) => {
                          if (
                            node &&
                            deferredFocus.current &&
                            deferredFocus.current.column >= columnIndex &&
                            deferredFocus.current.column <= lastColumn &&
                            deferredFocus.current.row >= rowIndex &&
                            deferredFocus.current.row <= visibleSpan.end
                          ) {
                            deferredFocus.current = null;
                            node.focus();
                          }
                        }}
                        onFocus={() => {
                          setSelection((previous) =>
                            previous.column >= columnIndex &&
                            previous.column <= lastColumn &&
                            previous.row >= rowIndex &&
                            previous.row <= visibleSpan.end
                              ? previous
                              : at,
                          );
                        }}
                        onKeyDown={(event) => handleKeys(event, at)}
                      >
                        <span
                          className={
                            tags.length || inlineLeave ? "ward-grid-doctor-details" : "contents"
                          }
                        >
                          <span className={inlineLeave ? "ward-grid-doctor-inline" : "contents"}>
                            <span
                              className={
                                spillWidth
                                  ? "ward-grid-spilled-text"
                                  : source
                                    ? "ward-grid-source-value"
                                    : leave || suffix
                                      ? "ward-grid-wrapped-value"
                                      : "truncate"
                              }
                              data-review={unmatchedDoctor || leave?.needsReview || undefined}
                              style={{
                                fontSize: wrappedFontSize,
                                maxInlineSize: spillWidth,
                                textDecorationLine: cellStyle?.textDecorationLine,
                                ...(appearance && {
                                  color:
                                    !native || original?.color === undefined
                                      ? appearance.color
                                      : undefined,
                                  fontWeight:
                                    (!native || original?.bold === undefined) && appearance.bold
                                      ? 700
                                      : undefined,
                                }),
                              }}
                            >
                              {shown}
                            </span>
                            {inlineLeave && (
                              <span
                                className="ward-grid-inline-leave"
                                data-review={doctorLeave?.needsReview || undefined}
                              >
                                {inlineLeave}
                              </span>
                            )}
                          </span>
                          {!!tags.length && (
                            <span className="ward-grid-tags">
                              {tags.map((tag) => (
                                <span key={tag} className="ward-grid-tag">
                                  {tag}
                                </span>
                              ))}
                            </span>
                          )}
                        </span>
                        {(column.slot
                          ? !tags.length && !inlineLeave
                          : column.field?.kind === "group") && (
                          <ChevronsUpDown
                            size={12}
                            aria-hidden="true"
                            className="ward-grid-chooser shrink-0 text-muted-foreground"
                          />
                        )}
                      </button>
                    );
                    return (
                      <td
                        key={column.key}
                        rowSpan={rowSpan > 1 ? rowSpan : undefined}
                        colSpan={
                          lastColumn > columnIndex ? lastColumn - columnIndex + 1 : undefined
                        }
                        data-grid-row={rowIndex}
                        data-grid-column={columnIndex}
                        onDoubleClick={(event) => {
                          if (!(event.target instanceof HTMLInputElement)) editCell(at);
                        }}
                        data-active={selected || undefined}
                        data-range={inRange || undefined}
                        data-merged={
                          !!rectangle ||
                          merges.get(mergeColumnKey(column))?.has(rowIndex) ||
                          undefined
                        }
                        data-freeze={frozen}
                        data-freeze-row={cellTop ? true : undefined}
                        data-source-align={original?.align}
                        data-source-vertical-align={original?.verticalAlign}
                        data-text-spill={spillWidth ? true : undefined}
                        data-field-color={cellStyle?.backgroundColor ? true : undefined}
                        style={
                          frozen || cellTop
                            ? {
                                ...cellStyle,
                                insetInlineStart: frozen
                                  ? `var(--ward-freeze-${columnIndex})`
                                  : undefined,
                                insetBlockStart: cellTop,
                              }
                            : cellStyle
                        }
                      >
                        {choosing ? (
                          <CellChoiceEditor
                            label={label}
                            initialQuery={chooser.query}
                            suggestDoctors={
                              column.slot
                                ? (name) =>
                                    rankDoctorMatches(
                                      { corpId: "", name, aliases: [] },
                                      state.doctors,
                                    ).map(({ doctor }) => doctor.corpId)
                                : undefined
                            }
                            choices={
                              column.slot
                                ? candidates(at).map((doctor) => ({
                                    value: doctor.corpId,
                                    label: doctor.name,
                                    detail: doctor.corpId,
                                    keywords: doctor.aliases,
                                  }))
                                : (column.field?.options ?? []).map((value) => ({
                                    value,
                                    label: value,
                                  }))
                            }
                            canMove={(key, backwards) => {
                              const next = movement(key, backwards, at, columns.length);
                              return !!next && next.row >= 0 && next.row < rows.length;
                            }}
                            onFinish={closeChooser}
                          />
                        ) : editing ? (
                          <input
                            className="ward-grid-cell ward-grid-edit"
                            aria-label={label}
                            value={editor.value}
                            onChange={(event) =>
                              setEditor({ ...editor, value: event.target.value, replace: false })
                            }
                            onBlur={() => closeEditor(at, null, true)}
                            ref={(node) => {
                              if (node && document.activeElement !== node) {
                                node.focus();
                                if (editor.replace) node.select();
                              }
                            }}
                            onKeyDown={(event) => {
                              if (event.key === "Escape") {
                                event.preventDefault();
                                closeEditor(at, at, false);
                              } else if (event.key === "Tab" || event.key === "Enter") {
                                const next = movement(
                                  event.key,
                                  event.shiftKey,
                                  at,
                                  columns.length,
                                );
                                if (
                                  event.key === "Tab" &&
                                  next &&
                                  (next.row < 0 || next.row >= rows.length)
                                )
                                  return;
                                event.preventDefault();
                                closeEditor(
                                  at,
                                  next && next.row >= 0 && next.row < rows.length ? next : at,
                                  true,
                                );
                              }
                            }}
                          />
                        ) : calendarLeave ? (
                          <Popover
                            open={calendarOpen}
                            onOpenChange={(open) => {
                              if (!open && calendarOpen) setLeaveEditor(null);
                            }}
                          >
                            <PopoverTrigger render={button} />
                            {calendarOpen && (
                              <PlannedLeaveCalendar
                                month={monthKey}
                                initialDays={calendarLeave.days}
                                previousText={
                                  calendarLeave.needsReview ? calendarLeave.display : undefined
                                }
                                onApply={(days) => {
                                  writeLeave(leaveDoctor || value, days);
                                  setLeaveEditor(null);
                                }}
                                onCancel={() => setLeaveEditor(null)}
                              />
                            )}
                          </Popover>
                        ) : (
                          button
                        )}
                      </td>
                    );
                  })}
                </tr>
              );
            })}
            {!rows.length && (
              <tr>
                <td
                  colSpan={columns.length + 1}
                  className="px-4 py-6 text-body-sm text-muted-foreground"
                >
                  {special ? (
                    <Trans>No additional doctors this month.</Trans>
                  ) : (
                    <Trans>No assignments on this sheet.</Trans>
                  )}
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </section>
    </>
  );
}

function WorkbookTab({
  children,
  selected,
  onClick,
}: {
  children: ReactNode;
  selected: boolean;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      role="tab"
      aria-selected={selected}
      onClick={onClick}
      className="ward-workbook-tab shrink-0 px-3.5 py-2 text-body-sm"
    >
      {children}
    </button>
  );
}

export function WardGridPage({
  workbookActions,
  state,
  month,
  onMonthChange,
  onChange,
  contactsHref,
  canUndo,
  canRedo,
  onUndo,
  onRedo,
}: WardGridPageProps) {
  const { i18n, t } = useLingui();
  const [activeSheet, setActiveSheet] = useState("");
  const [showDaily, setShowDaily] = useState(false);
  const [workbookError, setWorkbookError] = useState("");
  const [layoutOpen, setLayoutOpen] = useState(false);
  const [fieldsOpen, setFieldsOpen] = useState(false);
  const [addSheetOpen, setAddSheetOpen] = useState(false);
  const [sheetName, setSheetName] = useState("");
  const [sheetError, setSheetError] = useState("");
  const scrollPositions = useRef(new Map<string, GridScrollPosition>());
  const current = useMemo(() => {
    const { hasOnlyPlannedLeave: _hasOnlyPlannedLeave, ...workbook } = getWardMonth(state, month);
    return workbook;
  }, [state, month]);
  const leaveDisplay = state.plannedLeaveDisplay ?? "column";
  const sheet = current.sheets.find((entry) => entry.id === activeSheet) ?? current.sheets[0];
  const special = activeSheet === additionalSheet;
  const native = special ? undefined : sheet?.source?.native;
  const sheetId = special ? additionalSheet : (sheet?.id ?? "");
  const regularIds = useMemo(
    () => new Set(current.sheets.flatMap((entry) => entry.rows.flatMap(assignmentDoctorIds))),
    [current.sheets],
  );
  const rows = special
    ? current.special.filter((row) => !row.corpId || !regularIds.has(row.corpId))
    : (sheet?.rows ?? []);
  const ward = state.fields.find((field) => field.id === "ward");
  const specialty = state.fields.find((field) => field.id === "specialty");
  const rowFields = state.fields.filter(({ id }) => id !== "rank");
  const fields = rowFields.filter((field) => field.id !== "ward" && field.id !== "specialty");
  const defaultLayout: SheetLayout = native
    ? { doctorColumns: [] }
    : special
      ? { hiddenColumns: ["ward", "specialty", "team"] }
      : {
          hiddenColumns: ["team", "priority"],
          ...(rowFields.some(({ id, kind }) => id === "team" && kind === "group") && {
            groupBy: "team",
          }),
        };
  const savedLayout = (special ? current.specialLayout : sheet?.layout) ?? defaultLayout;
  const doctorColumns = new Set<string>(savedLayout.doctorColumns ?? defaultDoctorColumns);
  const groupFields = rowFields.filter(
    (field) => field.kind === "group" && (special || !doctorColumns.has(field.id)),
  );
  const layout =
    savedLayout.groupBy && !groupFields.some(({ id }) => id === savedLayout.groupBy)
      ? { ...savedLayout, groupBy: undefined }
      : savedLayout;
  const allColumns: Column[] = native
    ? native.columns.map(({ key, width }, index) => ({
        key,
        width,
        label: columnLetter(index),
        native: true,
      }))
    : special
      ? [
          { key: "doctor", label: t`Doctor`, slot: "additional", width: 206 },
          { key: "notes", label: t`Reason`, width: 200 },
        ]
      : [
          { key: "intern", label: t`Intern`, width: 138 },
          { key: "resident", label: t`Resident / Junior AC`, width: 163 },
          { key: "senior", label: t`Senior`, width: 155 },
        ];
  if (!special && !native) {
    if (specialty) {
      allColumns.unshift({
        key: specialty.id,
        label: specialty.label,
        field: specialty,
        width: specialty.columnWidth ?? defaultFieldWidth(specialty.id),
      });
    }
    if (ward) {
      allColumns.unshift({
        key: ward.id,
        label: ward.label,
        field: ward,
        width: ward.columnWidth ?? defaultFieldWidth(ward.id),
      });
    }
  }
  if (!native)
    allColumns.push(
      ...(special ? rowFields : fields).map((field) => ({
        key: field.id,
        label: field.label,
        width: field.columnWidth ?? defaultFieldWidth(field.id),
        field,
      })),
    );
  const byKey = new Map(allColumns.map((column) => [column.key, column]));
  const hidden = new Set(layout.hiddenColumns);
  for (const column of native?.columns ?? []) if (column.hidden) hidden.add(column.key);
  if (native && !showDaily) for (const key of native.dailyColumns) hidden.add(key);
  const nativeLeaveFor = new Map(
    Object.entries(native?.leavePartners ?? {})
      .filter(([key]) => doctorColumns.has(key))
      .map(([doctor, leave]) => [leave, doctor]),
  );
  if (native && leaveDisplay !== "column") for (const key of nativeLeaveFor.keys()) hidden.add(key);
  const ordered = native
    ? allColumns
    : [...new Set([...(layout.columnOrder ?? []), ...byKey.keys()])].flatMap(
        (key) => byKey.get(key) ?? [],
      );
  const configured = ordered.filter(({ key }) => !hidden.has(key));
  const columnSlot = (base: Column) =>
    special ? base.slot : doctorColumns.has(base.key) ? base.key : undefined;
  function applyColumnLayout(column: Column): Column {
    const label = layout.columnLabels?.[column.key];
    return {
      ...column,
      label: label ?? column.label,
      ariaLabel: label ?? column.ariaLabel,
      width: layout.columnWidths?.[column.key] ?? column.width,
    };
  }
  const columns = (configured.length ? configured : allColumns.slice(0, 1)).flatMap((base) => {
    const slot = columnSlot(base);
    const column = applyColumnLayout({
      ...base,
      slot,
      leaveFor: nativeLeaveFor.get(base.key),
      importedLeaveKey: slot ? native?.leavePartners[slot] : undefined,
    });
    if (native || leaveDisplay !== "column" || !slot) return [column];
    return [
      column,
      applyColumnLayout({
        key: leaveColumnKey(slot),
        leaveFor: slot,
        label: t`Planned leave`,
        ariaLabel: t`Planned Leave for ${column.label}`,
        width: special ? 138 : 122,
      }),
    ];
  });
  const frozenColumns = frozenColumnCount(
    columns.map(({ key }) => key),
    ordered.flatMap((column) => {
      const slot = columnSlot(column);
      return slot && !native ? [column.key, leaveColumnKey(slot)] : [column.key];
    }),
    layout.frozenThrough,
  );
  const participantCount = useMemo(() => participantIds(current).size, [current]);
  const copyLabel = canCopyPreviousMonth(state, month)
    ? new Intl.DateTimeFormat(i18n.locale, {
        month: "long",
        year: "numeric",
        timeZone: "UTC",
      }).format(new Date(`${previousMonthKey(month)}-01T00:00:00Z`))
    : null;

  function changeRows(
    next: AssignmentRow[],
    plannedLeave = current.plannedLeave,
    mergeLayout?: MergeLayout,
    nativeEdit?: NativeEdit,
  ) {
    const blocked = mergeLayout?.autoMergeBlocked ?? layout.autoMergeBlocked;
    const rowIds = blocked?.length ? new Set(next.map(({ id }) => id)) : undefined;
    const updatedLayout =
      mergeLayout || layout.merges?.length || blocked?.length
        ? {
            ...layout,
            merges: reconcileVerticalMerges(next, mergeLayout?.merges ?? layout.merges),
            autoMergeBlocked: blocked?.filter(({ rowId }) => rowIds?.has(rowId)),
          }
        : undefined;
    if (special) {
      const hidden = current.special.filter((row) => row.corpId && regularIds.has(row.corpId));
      onChange(
        replaceWardMonth(state, month, {
          ...current,
          ...(updatedLayout && { specialLayout: updatedLayout }),
          plannedLeave,
          special: [...next, ...hidden],
        }),
      );
    } else {
      const operation = nativeEdit?.structure;
      const rowOperation = operation?.axis === "row" ? operation : undefined;
      const anchor = layout.firstDoctorRowId;
      const rowLayout =
        rowOperation && anchor && !next.some(({ id }) => id === anchor)
          ? { ...(updatedLayout ?? layout), firstDoctorRowId: next[rowOperation.start]?.id ?? null }
          : updatedLayout;
      function movedRow(index: number | undefined) {
        if (index === undefined) return;
        const id = rows[index]?.id;
        const position = next.findIndex((row) => row.id === id);
        return position >= 0 ? position : undefined;
      }
      const nativeColumns = nativeEdit?.columns;
      const columnKeys = nativeColumns && new Set(nativeColumns.map(({ key }) => key));
      const columnLayout = columnKeys && {
        ...(updatedLayout ?? layout),
        doctorColumns: layout.doctorColumns?.filter((key) => columnKeys.has(key)),
        frozenThrough:
          layout.frozenThrough && !columnKeys.has(layout.frozenThrough)
            ? (nativeColumns?.[Math.max(0, (operation?.start ?? 0) - 1)]?.key ?? null)
            : layout.frozenThrough,
      };
      const nativeWorkbook =
        operation && current.nativeWorkbook
          ? {
              ...current.nativeWorkbook,
              edits: [...current.nativeWorkbook.edits, operation],
            }
          : current.nativeWorkbook;
      let sheets = current.sheets.map((entry) =>
        entry.id === sheetId
          ? {
              ...entry,
              ...(rowLayout && { layout: rowLayout }),
              ...(columnLayout && { layout: columnLayout }),
              rows: next,
              ...(entry.source?.native &&
                nativeEdit?.merges && {
                  source: {
                    ...entry.source,
                    merges: nativeEdit.merges,
                    native: {
                      ...entry.source.native,
                      ...(nativeColumns &&
                        columnKeys && {
                          columns: nativeColumns,
                          dailyColumns: entry.source.native.dailyColumns.filter((key) =>
                            columnKeys.has(key),
                          ),
                          leavePartners: Object.fromEntries(
                            Object.entries(entry.source.native.leavePartners).filter(
                              ([key, leave]) => columnKeys.has(key) && columnKeys.has(leave),
                            ),
                          ),
                        }),
                      ...((!operation || nativeEdit.explicitMerges) && {
                        mergesEdited: true as const,
                      }),
                      ...(rowOperation && {
                        calendarHeader: movedRow(entry.source.native.calendarHeader),
                        calendarWeekdayRow: movedRow(entry.source.native.calendarWeekdayRow),
                        ...(movedRow(entry.source.native.calendarHeader) === undefined && {
                          dailyColumns: [],
                        }),
                      }),
                      ...(operation?.kind === "insert" &&
                        operation.axis === "row" &&
                        operation.start < entry.source.native.frozenRows && {
                          frozenRows: entry.source.native.frozenRows + operation.count,
                        }),
                      ...(operation?.kind === "delete" &&
                        operation.axis === "row" &&
                        operation.start < entry.source.native.frozenRows && {
                          frozenRows: Math.max(
                            operation.start,
                            entry.source.native.frozenRows - operation.count,
                          ),
                        }),
                    },
                  },
                }),
            }
          : entry,
      );
      if (operation && nativeWorkbook) {
        try {
          sheets = rewriteWardPendingFormulas(sheets, operation);
          validateWardXlsxEdits(nativeWorkbook, nativeWorkbook.edits);
        } catch (error) {
          return error instanceof Error
            ? error.message
            : t`This edit cannot be saved in the Excel workbook.`;
        }
      }
      if (rowOperation && layout.doctorColumns?.length) {
        const dates = { ...plannedLeave };
        const keys = layout.doctorColumns;
        sheets = sheets.map((entry) =>
          entry.id === sheetId ? matchDoctorRows(entry, keys, dates) : entry,
        );
        plannedLeave = dates;
      }
      onChange(
        replaceWardMonth(state, month, {
          ...current,
          plannedLeave,
          sheets,
          ...(nativeWorkbook && { nativeWorkbook }),
        }),
      );
    }
  }

  function moveCells(edit: WardXlsxCellMove) {
    try {
      const moved = moveWardCellRange(current, edit);
      if (moved !== current) onChange(replaceWardMonth(state, month, moved));
    } catch (error) {
      return error instanceof Error ? error.message : t`Could not move these cells.`;
    }
  }

  function changeGroupLead(fieldId: string, group: string, corpId: string) {
    const existing = current.groupLeads?.[fieldId];
    const previous = existing && Object.hasOwn(existing, group) ? (existing[group] ?? "") : "";
    const sourceHasLead =
      fieldId === "team" &&
      current.sheets.some(
        (entry) => entry.source?.groupLeads && Object.hasOwn(entry.source.groupLeads, group),
      );
    if (previous === corpId && !sourceHasLead) return;
    const groups = { ...existing, [group]: corpId };
    if (!corpId) delete groups[group];
    onChange(
      replaceWardMonth(state, month, {
        ...current,
        ...(sourceHasLead && {
          sheets: current.sheets.map((entry) => {
            if (!entry.source?.groupLeads || !Object.hasOwn(entry.source.groupLeads, group))
              return entry;
            const groupLeads = { ...entry.source.groupLeads };
            delete groupLeads[group];
            return { ...entry, source: { ...entry.source, groupLeads } };
          }),
        }),
        groupLeads: { ...current.groupLeads, [fieldId]: groups },
      }),
    );
  }

  function changeDoctorColumn(column: Column, enabled: boolean) {
    if (!sheet || special || doctorColumns.has(column.key) === enabled) return;
    const first = firstDoctorRow(sheet);
    if (enabled && first === undefined) {
      setWorkbookError(
        t`Select the first doctor row, then choose Start doctor names in Edit rows.`,
      );
      return;
    }
    const selected = new Set(doctorColumns);
    if (enabled) selected.add(column.key);
    else selected.delete(column.key);
    updateDoctorScope(
      {
        ...layout,
        doctorColumns: [...selected],
        groupBy: layout.groupBy === column.key ? undefined : layout.groupBy,
        ...(native && first !== undefined && { firstDoctorRowId: sheet.rows[first]?.id }),
      },
      [column.key],
    );
  }

  function changeFirstDoctorRow(index: number) {
    const first = sheet?.rows[index];
    if (!first) return;
    updateDoctorScope({ ...layout, firstDoctorRowId: first.id }, [...doctorColumns]);
  }

  function matchDoctorRows(
    entry: WardSheet,
    keys: readonly string[],
    plannedLeave: NonNullable<WardMonth["plannedLeave"]>,
  ) {
    const native = entry.source?.native;
    const start = firstDoctorRow(entry) ?? entry.rows.length;
    const selected = new Set(entry.layout?.doctorColumns);
    const lookup = indexAssignmentLabels(Object.values(state.doctors));
    const columns = native?.columns ?? keys.map((key) => ({ key }));
    const positions = new Map(columns.map(({ key }, index) => [key, index]));
    const rectangles = native && indexSourceRectangles(entry.rows, columns, entry.source?.merges);
    const rows = entry.rows.map((original, index) => {
      let row = original;
      for (const key of keys) {
        const column = { key, label: key, width: 0, slot: key };
        const doctorId = assignedDoctor(row, key);
        if (index >= start && selected.has(key)) {
          if (doctorId || rectangles?.get(index)?.has(positions.get(key)!)) continue;
          const raw = row.cells[key];
          const match = raw ? lookup(raw) : undefined;
          if (!match?.corpId) continue;
          const leaveKey = native?.leavePartners[key];
          if (leaveKey) collectImportedLeave(plannedLeave, match.corpId, row.cells[leaveKey]);
          row = setCell(row, column, match.corpId, { suffix: match.suffix }, true);
        } else if (doctorId) {
          const text = formatAssignmentLabel(
            state.doctors[doctorId]?.name ?? doctorId,
            row.appearance?.[key],
          );
          row = setCell(
            setCell(row, column, "", undefined, true),
            { ...column, slot: undefined },
            text,
          );
        }
      }
      return row;
    });
    return { ...entry, rows };
  }

  function updateDoctorScope(nextLayout: SheetLayout, keys: readonly string[]) {
    if (!sheet) return;
    setWorkbookError("");
    const plannedLeave = { ...current.plannedLeave };
    const updated = matchDoctorRows({ ...sheet, layout: nextLayout }, keys, plannedLeave);
    onChange(
      replaceWardMonth(state, month, {
        ...current,
        plannedLeave,
        sheets: current.sheets.map((entry) => (entry.id === sheet.id ? updated : entry)),
      }),
    );
  }

  function updateLayout(next: SheetLayout, name?: string): string | undefined {
    if (special) {
      onChange(replaceWardMonth(state, month, { ...current, specialLayout: next }));
      return;
    }
    const label = name?.trim();
    if (!sheet || !label) return t`Enter a sheet name.`;
    if (
      label.toLowerCase() === "additional doctors" ||
      current.sheets.some(
        (entry) => entry.id !== sheet.id && entry.name.toLowerCase() === label.toLowerCase(),
      )
    )
      return t`A sheet with this name already exists.`;
    const sheets = current.sheets.map((entry) =>
      entry.id === sheet.id ? { ...entry, name: label, layout: next } : entry,
    );
    onChange(replaceWardMonth(state, month, { ...current, sheets }));
  }

  function addSheet() {
    const name = sheetName.trim();
    if (!name) return;
    if (
      current.sheets.some((entry) => entry.name.toLowerCase() === name.toLowerCase()) ||
      name.toLowerCase() === "additional doctors"
    ) {
      setSheetError(t`A sheet with this name already exists.`);
      return;
    }
    if (current.nativeWorkbook) {
      try {
        const edited = addWardXlsxSheet(current, name);
        onChange(replaceWardMonth(state, month, edited));
        setActiveSheet(edited.sheets.at(-1)?.id ?? "");
        setAddSheetOpen(false);
      } catch (error) {
        setSheetError(error instanceof Error ? error.message : t`Could not add the Excel sheet.`);
      }
      return;
    }
    const created = { id: crypto.randomUUID(), name, rows: [] };
    onChange(replaceWardMonth(state, month, { ...current, sheets: [...current.sheets, created] }));
    setActiveSheet(created.id);
    setAddSheetOpen(false);
  }

  return (
    <main className="flex h-full min-h-0 flex-col overflow-hidden bg-background text-foreground">
      <header className="ward-workbook-header">
        <div className="ward-workbook-title">
          <Button
            variant="ghost"
            size="sm"
            aria-label={t`Back to Agents`}
            render={<Link to="/app" />}
          >
            <ArrowLeft aria-hidden="true" data-icon="inline-start" />
            <Trans>Agents</Trans>
          </Button>
          <h1 className="whitespace-nowrap text-heading3 font-semibold">
            <Trans>Ward Assignment</Trans>
          </h1>
          <Input
            type="month"
            size="sm"
            aria-label={t`Assignment month`}
            className="w-36"
            value={month}
            onChange={(event) => {
              if (event.target.value) onMonthChange(event.target.value);
            }}
          />
          {copyLabel && (
            <Button
              size="sm"
              variant="outline"
              onClick={() => {
                setWorkbookError("");
                try {
                  onChange(copyPreviousMonth(state, month));
                } catch (error) {
                  setWorkbookError(
                    error instanceof Error ? error.message : t`This workbook could not be copied.`,
                  );
                }
              }}
            >
              <Trans>Copy {copyLabel} workbook</Trans>
            </Button>
          )}
        </div>
        <div className="ward-workbook-actions">
          {workbookActions}
          <Button variant="ghost" size="sm" render={<Link to={contactsHref} />}>
            <ContactRound aria-hidden="true" data-icon="inline-start" />
            <Trans>Doctor Contact List</Trans>
          </Button>
          <DropdownMenu>
            <DropdownMenuTrigger render={<Button variant="ghost" size="sm" />}>
              <SlidersHorizontal aria-hidden="true" data-icon="inline-start" />
              <Trans>Worksheet view</Trans>
              <ChevronDown aria-hidden="true" data-icon="inline-end" />
            </DropdownMenuTrigger>
            <DropdownMenuContent align="end" className="w-max">
              {native && native.dailyColumns.length > 0 && (
                <>
                  <DropdownMenuCheckboxItem checked={showDaily} onCheckedChange={setShowDaily}>
                    <Trans>Show daily columns</Trans>
                  </DropdownMenuCheckboxItem>
                  <DropdownMenuSeparator />
                </>
              )}
              <DropdownMenuRadioGroup
                value={leaveDisplay}
                onValueChange={(value) => {
                  if (value === "column" || value === "below-name" || value === "hidden")
                    onChange({ ...state, plannedLeaveDisplay: value });
                }}
              >
                <DropdownMenuLabel>
                  <Trans>Planned Leave on all sheets</Trans>
                </DropdownMenuLabel>
                <DropdownMenuRadioItem value="column">
                  <Trans>Right of each name</Trans>
                </DropdownMenuRadioItem>
                <DropdownMenuRadioItem value="below-name">
                  <Trans>Below each name</Trans>
                </DropdownMenuRadioItem>
                <DropdownMenuRadioItem value="hidden">
                  <Trans>Hide in worksheet</Trans>
                </DropdownMenuRadioItem>
              </DropdownMenuRadioGroup>
              {!native && (
                <>
                  <DropdownMenuSeparator />
                  <DropdownMenuItem onClick={() => setLayoutOpen(true)}>
                    <Columns3 aria-hidden="true" />
                    <Trans>Edit sheet layout</Trans>
                  </DropdownMenuItem>
                </>
              )}
              {!current.nativeWorkbook && (
                <DropdownMenuItem onClick={() => setFieldsOpen(true)}>
                  <Settings2 aria-hidden="true" />
                  <Trans>Manage fields</Trans>
                </DropdownMenuItem>
              )}
            </DropdownMenuContent>
          </DropdownMenu>
        </div>
      </header>
      {workbookError && (
        <p role="alert" className="border-b border-border px-3 py-2 text-body-sm text-destructive">
          {workbookError}
        </p>
      )}
      <SheetGrid
        key={`${month}:${sheetId}:${columns.map(({ key }) => key).join(",")}:${layout.groupBy ?? ""}`}
        rows={rows}
        scrollPositions={scrollPositions}
        scrollKey={`${month}:${sheetId}`}
        columns={columns}
        state={state}
        month={current}
        monthKey={month}
        source={special ? undefined : sheet?.source}
        special={special}
        layout={layout}
        leaveDisplay={leaveDisplay}
        regularIds={regularIds}
        canUndo={canUndo}
        canRedo={canRedo}
        onUndo={onUndo}
        onRedo={onRedo}
        onGroupLeadChange={changeGroupLead}
        onDoctorColumnChange={special ? undefined : changeDoctorColumn}
        onFirstDoctorRowChange={native ? changeFirstDoctorRow : undefined}
        frozenColumns={frozenColumns}
        onFreezeColumns={(column) =>
          updateLayout({ ...layout, frozenThrough: column }, sheet?.name)
        }
        onColumnWidthChange={(key, width) =>
          updateLayout(
            { ...layout, columnWidths: { ...layout.columnWidths, [key]: width } },
            sheet?.name,
          )
        }
        onRowsChange={changeRows}
        onMoveCells={moveCells}
      />
      <footer className="flex min-w-0 shrink-0 items-center gap-2 border-t border-border bg-muted/60 pe-3">
        <div
          role="tablist"
          aria-label={t`Assignment sheets`}
          className="flex min-w-0 items-stretch overflow-x-auto"
        >
          {current.sheets.map((entry) => (
            <WorkbookTab
              selected={!special && sheetId === entry.id}
              onClick={() => setActiveSheet(entry.id)}
              key={entry.id}
            >
              {entry.name}
            </WorkbookTab>
          ))}
          <WorkbookTab selected={special} onClick={() => setActiveSheet(additionalSheet)}>
            <Trans>Additional doctors</Trans>
          </WorkbookTab>
        </div>
        <div className="ms-auto flex shrink-0 items-center gap-2 py-1">
          <Button
            variant="ghost"
            size="sm"
            onClick={() => {
              setSheetName("");
              setSheetError("");
              setAddSheetOpen(true);
            }}
          >
            <Plus aria-hidden="true" data-icon="inline-start" />
            <Trans>Add sheet</Trans>
          </Button>
          <span className="hidden text-caption text-muted-foreground sm:inline">
            <Trans>{participantCount} participating doctors</Trans>
          </span>
        </div>
      </footer>
      {layoutOpen && (
        <SheetLayoutDialog
          columns={allColumns}
          groupFields={groupFields}
          layout={layout}
          sheetName={special ? undefined : sheet?.name}
          onApply={updateLayout}
          onClose={() => setLayoutOpen(false)}
        />
      )}
      {fieldsOpen && (
        <WardAttributes
          fields={state.fields}
          onChange={(next) => {
            onChange({ ...state, fields: next });
          }}
          onDelete={(id) => onChange(removeWardField(state, id))}
          onClose={() => setFieldsOpen(false)}
        />
      )}
      {addSheetOpen && (
        <Dialog open onOpenChange={setAddSheetOpen}>
          <DialogContent>
            <DialogTitle>
              <Trans>Add sheet</Trans>
            </DialogTitle>
            <form
              onSubmit={(event) => {
                event.preventDefault();
                addSheet();
              }}
              className="space-y-4"
            >
              <Field>
                <FieldLabel htmlFor="ward-sheet-name">
                  <Trans>Sheet name</Trans>
                </FieldLabel>
                <Input
                  id="ward-sheet-name"
                  value={sheetName}
                  required
                  maxLength={42}
                  onChange={(event) => setSheetName(event.target.value)}
                />
              </Field>
              {sheetError && (
                <p role="alert" className="text-body-sm text-destructive">
                  {sheetError}
                </p>
              )}
              <div className="flex justify-end">
                <Button type="submit">
                  <Trans>Add sheet</Trans>
                </Button>
              </div>
            </form>
          </DialogContent>
        </Dialog>
      )}
    </main>
  );
}
