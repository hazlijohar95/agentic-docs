import { initWasm, useXlsxViewerController, XlsxViewer, type XlsxViewerProps } from "@extend-ai/react-xlsx";
import { type KeyboardEvent as ReactKeyboardEvent, type RefObject, useCallback, useEffect, useImperativeHandle, useMemo, useRef, useState } from "react";
import type { ChangeWorkbook, Outcome } from "./ai/assistant.ts";
import { describeChanges, describeWorkbook, readForModel } from "./ai/outline.ts";
import { loadSettings, recipient, saveSettings } from "./ai/settings.ts";
import { type Action, AskBox } from "./AskBox.tsx";
import { AssistantPanel, type Proposal } from "./AssistantPanel.tsx";
import { DocumentPane, type Extracting } from "./DocumentPane.tsx";
import { FiguresPanel } from "./FiguresPanel.tsx";
import type { CellRef, Command, Job, Publication } from "./jobs/job.ts";
import type { Operation } from "./jobs/operations.ts";
import { publishNamed } from "./jobs/named-publication.ts";
import { PublishError, publishOpen, refuseName, refuseStructure } from "./jobs/publish.ts";
import { openDocument, type SourceDocument } from "./lib/document.ts";
import { findFigures, type FoundFigure } from "./lib/find-figures.ts";
import type { OutputKind } from "./lib/kinds.ts";
import { type Cells, labelOf, type NamedFigure, readCells, readNamedFigures, referenceTo, suggestLabel } from "./lib/named-figures.ts";
import { type ReviewCell, type ReviewColumn, type ReviewTable, reviewTable } from "./lib/review.ts";
import { cellKey, countOverwritten, fitColumns, holdsInserted, insertTable, moveSources, parseCellKey, type SourcedCells, toA1 } from "./lib/sheet.ts";
import { type Axis, reverse, type Structure } from "./lib/structure.ts";
import { address, type CellContent, type Difference, readValue, sheetNamed } from "./lib/workbook.ts";
import type { Figure, Figures } from "./office/figures.ts";
import type { OpenWorkbook } from "./outputs/OutputScreen.tsx";
import { ReviewPanel } from "./ReviewPanel.tsx";
import { SourceStrip } from "./SourceStrip.tsx";
import { useAssistant } from "./useAssistant.ts";
import { saveLabel, useSaving } from "./useSaving.ts";
import { ChecksView } from "./views/ChecksView.tsx";
import { InputsView } from "./views/InputsView.tsx";
import { ReportView } from "./views/ReportView.tsx";
import { Mark } from "./Mark.tsx";

const CHECK_TINT = "#ffe9a8";
const TOP_LEFT = { row: 0, col: 0 };
const MOST_SUGGESTIONS = 3;

export type Panel = "assistant" | "figures" | "documents";
const PANELS: { id: Panel; title: string }[] = [
  { id: "assistant", title: "Assistant" },
  { id: "figures", title: "Figures" },
  { id: "documents", title: "Documents" },
];

/**
 * The grid's editor stays on its cell after Enter, so the next entry would replace the one just made. Handing the key
 * to the grid once the editor has closed moves the selection as Excel does, over hidden and merged rows too.
 */
function moveAfterEnter(event: ReactKeyboardEvent<HTMLElement>) {
  if (event.key !== "Enter" || event.altKey || event.nativeEvent.isComposing || !(event.target instanceof HTMLTextAreaElement)) return;
  const grid = event.target.closest('[role="grid"]');
  const { shiftKey } = event;
  setTimeout(() => grid?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", shiftKey, bubbles: true })));
}

type View = "sheet" | "report" | "inputs" | "checks";
const VIEWS: { id: View; title: string; detail: string; words: string[] }[] = [
  { id: "sheet", title: "Sheet", detail: "Work in the cells.", words: ["grid", "cells", "excel", "table"] },
  { id: "report", title: "Report", detail: "Read the result with a chart and comments.", words: ["chart", "summary", "present", "board", "graph"] },
  { id: "inputs", title: "Inputs", detail: "Change the assumptions in a form.", words: ["assumptions", "settings", "limits", "threshold", "currency", "period"] },
  { id: "checks", title: "Checks", detail: "See what still needs attention.", words: ["errors", "review", "checklist", "validate", "problems"] },
];

/** Rows or columns that were added or deleted, under the id of their undo step, with the sources that went with them. */
interface Restructured {
  turn: string;
  changes: Structure[];
  gone: SourcedCells;
  isUndone: boolean;
}

interface Review {
  documentId: string;
  tables: ReviewTable[];
  active: number;
}

interface Props {
  id: string;
  /** When it was last saved in this browser, or null. */
  savedAt: number | null;
  file: ArrayBuffer;
  fileName: string;
  job: Job | null;
  /** The sheet to open on, or null for the one the file was saved on. */
  firstSheet: string | null;
  /** Formulas that calculate differently here than in the program that saved the file. */
  differences: Difference[];
  /** Kinds of content in the opened file that this app can't keep. */
  lost: string[];
  initialPanel: Panel;
  initialDocuments: SourceDocument[];
  initialSourcedCells: SourcedCells;
  /** Documents dropped on the page. */
  incoming: File[];
  visible: boolean;
  /** Who the app's server asks for people without a model of their own. Null when it has no model, undefined while that isn't known. */
  serverModel: string | null | undefined;
  /** Whether the account has every change. */
  inAccount: boolean;
  onOpenFile: () => void;
  /** Makes a document or slides about the workbook saved under this id. */
  onPublish: (kind: OutputKind, publication: Publication, id: string) => void;
  /** What is open beside the workbook, or null. */
  output: OutputKind | null;
  /** Tells what the workbook says now, after every change. */
  onFigures: (workbook: OpenWorkbook) => void;
  /** Puts a figure of the workbook saved under this id in the file beside it. */
  onInsert: (key: string, figure: Figure, id: string) => Promise<void>;
  /** Saves now and tells whether every change is safe. */
  saveRef: RefObject<(() => Promise<boolean>) | null>;
  onSplit: (id: string) => void;
}

export function Workspace({
  id,
  savedAt,
  file,
  fileName,
  job,
  firstSheet,
  differences,
  lost,
  initialPanel,
  initialDocuments,
  initialSourcedCells,
  incoming,
  visible,
  serverModel,
  inAccount,
  onOpenFile,
  onPublish,
  output,
  onFigures,
  onInsert,
  saveRef,
  onSplit,
}: Props) {
  const [view, setView] = useState<View>("sheet");
  const [panel, setPanel] = useState<Panel | null>(initialPanel);
  const [warned, setWarned] = useState(false);
  const [lossSeen, setLossSeen] = useState(false);
  const [asking, setAsking] = useState(false);
  const [proposal, setProposal] = useState<(Proposal & { revision: number }) | null>(null);
  /** Tells the assistant what came of its proposal, while that waits for a yes. */
  const answer = useRef<((outcome: Outcome) => void) | null>(null);
  const [settings, setSettings] = useState(loadSettings);
  const sentTo = recipient(settings, serverModel);
  const [choosingModel, setChoosingModel] = useState(false);
  const [busy, setBusy] = useState(false);
  const [target, setTarget] = useState<CellRef | null>(firstSheet ? { sheet: firstSheet, row: 0, col: 0 } : null);
  const [documents, setDocuments] = useState(initialDocuments);
  const [shownPage, setShownPage] = useState<{ documentId: string; page: number; highlight: ReviewCell | null } | null>(null);
  const [extracting, setExtracting] = useState<Extracting | null>(null);
  const [review, setReview] = useState<Review | null>(null);
  const [sourcedCells, setSourcedCells] = useState(initialSourcedCells);
  const sheetArea = useRef<HTMLDivElement>(null);
  const [restructured, setRestructured] = useState<Restructured[]>([]);
  const [error, setError] = useState<string | null>(null);

  const controller = useXlsxViewerController({ file, fileName });
  const { activeCell, activeSheet, subscribeToRevision, workbook } = controller;
  const worksheet = controller.getActiveWorksheet();

  // Edits, undo and redo change cells in place, so what depends on cell contents is recomputed per revision.
  const [revision, setRevision] = useState(0);
  useEffect(() => subscribeToRevision(() => setRevision((current) => current + 1)), [subscribeToRevision]);

  const touched = controller.canUndo || controller.canRedo || warned || lossSeen || documents !== initialDocuments || sourcedCells !== initialSourcedCells;
  const { state: saveState, save, keep } = useSaving({
    id,
    savedAt,
    touched,
    version: useMemo(() => ({}), [revision, documents, sourcedCells, warned, lossSeen]),
    contents: async (id) => {
      const bytes = await controller.getXlsxBytes();
      if (!bytes) throw new Error("The workbook is still loading.");
      return {
        kind: "workbook",
        id,
        fileName,
        file: new Blob([new Uint8Array(bytes)]),
        sheet: activeSheet?.name ?? null,
        documents: documents.map(({ id, name, blob }) => ({ id, name, blob })),
        sourcedCells: [...sourcedCells],
        differences: warned ? [] : differences,
        lost: lossSeen ? [] : lost,
      };
    },
    onSplit,
  });
  useImperativeHandle(saveRef, () => save, [save]);

  /** What the job says about the workbook as it is now. */
  const state = useMemo(() => {
    if (!workbook || !job) return null;
    const blocked = new Map(job.commands.map((command) => [command, command.blocked(workbook)]));
    return {
      blocked,
      suggestions: job.commands.filter((command) => !blocked.get(command) && command.suggest(workbook)).slice(0, MOST_SUGGESTIONS),
      checks: job.checks(workbook),
      report: job.report(workbook),
      problem: job.problem(workbook),
      inputs: job.inputs.map((field) => {
        const sheet = sheetNamed(workbook, field.sheet);
        return { field, value: sheet && readValue(sheet, field.row, field.col) };
      }),
    };
  }, [workbook, job, revision]);
  /** The figures people named, everything that can be written, and why nothing can be written from the workbook yet, or null. */
  const [figures, published, unpublished] = useMemo((): [NamedFigure[], Figures, string | null] => {
    if (!workbook) return [[], {}, "The workbook is still loading."];
    try {
      return [readNamedFigures(workbook), publishOpen(workbook, fileName).publication.figures, null];
    } catch (cause) {
      if (!(cause instanceof PublishError)) throw cause;
      return [readNamedFigures(workbook), {}, cause.code === "unknown_job" ? "Name a figure first. Select its cells and open Figures." : cause.message];
    }
  }, [workbook, fileName, revision]);
  useEffect(() => {
    if (workbook) onFigures({ id, fileName, figures: published });
  }, [workbook, id, fileName, published, onFigures]);
  useEffect(() => {
    if (output) setPanel("figures");
  }, [output]);
  const failedChecks = state?.checks.filter(({ passed }) => !passed) ?? [];

  const withdraw = useCallback((reason: string) => {
    setProposal(null);
    answer.current?.({ text: reason, ends: true });
    answer.current = null;
  }, []);
  // A proposal describes the workbook it was made from, so any later edit withdraws it.
  const currentProposal = proposal?.revision === revision ? proposal : null;
  useEffect(() => {
    if (proposal && !currentProposal) withdraw("Not applied, because the workbook was changed in the meantime.");
  }, [proposal, currentProposal, withdraw]);

  useEffect(() => {
    if (!visible) return;
    const onKey = (event: KeyboardEvent) => {
      if (event.key.toLowerCase() !== "k" || !(event.metaKey || event.ctrlKey)) return;
      event.preventDefault();
      setAsking(true);
    };
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
  }, [visible]);

  // The grid takes keys from the whole page until something outside it is pressed. Left hidden like that, it would act on
  // keys meant for a document or slides, and Delete would empty a cell nobody sees.
  useEffect(() => {
    if (!visible) document.body.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true }));
  }, [visible]);

  // The cell can only be selected once its sheet is the active one.
  useEffect(() => {
    if (!target || !activeSheet) return;
    if (activeSheet.name === target.sheet) {
      controller.revealRange({ start: target, end: target });
      setTarget(null);
      return;
    }
    const index = controller.tabs.findIndex((tab) => tab.name === target.sheet);
    if (index < 0) setTarget(null);
    else controller.setActiveTabIndex(index);
  }, [target, activeSheet, controller]);

  const showCell = ({ sheet, row, col }: CellRef) => {
    setView("sheet");
    setTarget({ sheet, row, col });
  };

  const attempt = async (work: () => Promise<void>) => {
    if (busy) return;
    setBusy(true);
    setError(null);
    try {
      await work();
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The change could not be made.");
    } finally {
      setBusy(false);
    }
  };

  /** Every change that isn't typed into the grid goes through here, as one undo step. Ends on `sheet`, or stays where it is. */
  const operate = async (operations: Operation[], by: Proposal["by"], sheet?: string) => {
    const [engine, { runOperations, structuresOf }] = await Promise.all([initWasm(), import("./jobs/operations.ts")]);
    const changes = structuresOf(operations);
    const turn = crypto.randomUUID();
    await controller.transformWorkbook((bytes, active) => ({ bytes: runOperations(engine, bytes, operations, { job, by }), activeSheetName: sheet ?? active }), turn);
    if (!changes.length) return;
    const moved = changes.reduce(moveSources, sourcedCells);
    if (sourcedCells.size) setSourcedCells(moved);
    const kept = new Set(moved.values());
    setRestructured((current) => [...current, { turn, changes, gone: new Map([...sourcedCells].filter(([, sourced]) => !kept.has(sourced))), isUndone: false }]);
  };

  /** Shows what operations would do and waits for a yes. */
  const propose = async (title: string, detail: string | null, operations: Operation[], by: Proposal["by"]) => {
    const [engine, { previewOperations }, bytes] = await Promise.all([initWasm(), import("./jobs/operations.ts"), controller.getXlsxBytes()]);
    if (!bytes) throw new Error("The workbook is still loading.");
    const preview = previewOperations(engine, bytes, operations, { job, by });
    withdraw("Not applied, because the person chose something else.");
    setPanel("assistant");
    setProposal({ title, detail, operations, by, ...preview, revision });
  };
  const proposeCommand = ({ id, title, detail }: Command) => attempt(() => propose(title, detail, [{ do: "run_command", command: id }], "person"));

  // The assistant goes on once its change is on the screen, because it may read the cells right away.
  const [settled, setSettled] = useState<(() => void) | null>(null);
  useEffect(() => {
    settled?.();
  }, [settled]);

  const apply = ({ operations, by, changes }: Proposal) =>
    attempt(async () => {
      const settle = answer.current;
      answer.current = null;
      setProposal(null);
      const first = changes.find(({ removed }) => !removed);
      try {
        await operate(operations, by, (first ?? changes[0])?.sheet);
      } catch (cause) {
        settle?.({ text: `Not applied. ${cause instanceof Error ? cause.message : ""}`, ends: true });
        throw cause;
      }
      setView("sheet");
      if (first && by === "program") setTarget(first);
      setSettled(() => () => settle?.({ text: describeChanges(changes), ends: false }));
    });

  const publish = (kind: OutputKind) =>
    attempt(async () => {
      if (!workbook) return;
      const { publication } = publishOpen(workbook, fileName);
      // The new file finds its figures again through the saved workbook.
      const id = await keep();
      if (!id) throw new Error("The workbook could not be saved, so nothing can be linked to it.");
      onPublish(kind, publication, id);
    });

  const range = controller.selection ?? (activeCell && { start: activeCell, end: activeCell });
  const [fromRow, fromCol, toRow, toCol] = range ? [Math.min(range.start.row, range.end.row), Math.min(range.start.col, range.end.col), Math.max(range.start.row, range.end.row), Math.max(range.start.col, range.end.col)] : [];
  const sheetName = activeSheet?.name;
  const selectedCells = useMemo(
    (): Cells | null => (sheetName === undefined || fromRow === undefined || fromCol === undefined || toRow === undefined || toCol === undefined ? null : { sheet: sheetName, start: { row: fromRow, col: fromCol }, end: { row: toRow, col: toCol } }),
    [sheetName, fromRow, fromCol, toRow, toCol],
  );
  const suggestion = useMemo(
    () => (panel === "figures" && workbook && selectedCells ? suggestLabel(workbook, selectedCells, figures.map(({ key }) => key)) : ""),
    [panel, workbook, selectedCells, figures],
  );
  /** While nothing is named or made, the panel offers what stands out instead of an empty list. */
  const start = useMemo(() => {
    if (!workbook || job || figures.length || output || panel !== "figures") return null;
    const found = findFigures(workbook);
    return found.length ? { workbook, found } : null;
  }, [workbook, job, figures, output, panel, revision]);
  const refuse = useCallback((key: string, cells: Cells) => (workbook ? refuseName(workbook, key, cells) : null), [workbook, revision]);

  const writeName = async (key: string, cells: Cells | null) => {
    await operate([{ do: "name_figure", name: key, cells: cells && referenceTo(cells) }], "person");
    if (cells) setTarget({ sheet: cells.sheet, ...cells.start });
  };
  const nameFigure = (key: string, cells: Cells | null) => attempt(() => writeName(key, cells));

  const startWith = (kind: OutputKind, found: FoundFigure[], about: string) =>
    attempt(async () => {
      await operate(found.map(({ key, cells }) => ({ do: "name_figure", name: key, cells: referenceTo(cells) })), "person");
      const id = await keep();
      if (!id) throw new Error("The workbook could not be saved, so nothing can be linked to it.");
      onPublish(kind, publishNamed(fileName, found, about), id);
    });

  /** Puts a figure in the file beside the workbook, and names its cells first when they have no name yet. */
  const insertFigure = (key: string, cells: Cells | null) =>
    attempt(async () => {
      // Naming cells replaces the workbook, so they are read before that.
      const content = cells && workbook && readCells(workbook, cells).content;
      const figure = content ? { label: labelOf(key), content } : published[key];
      if (!figure) throw new Error("The workbook has no value for this figure.");
      if (cells) await writeName(key, cells);
      const id = await keep();
      if (!id) throw new Error("The workbook could not be saved, so nothing can be linked to it.");
      await onInsert(key, figure, id);
    });

  const restructure = (change: Structure) =>
    attempt(async () => {
      const { toOperation } = await import("./jobs/operations.ts");
      // The menu took the keys from the grid. Without them ⌘Z would do nothing.
      sheetArea.current?.querySelector<HTMLElement>('[role="grid"]')?.focus({ preventScroll: true });
      await operate([toOperation(change)], "person");
      setTarget({ sheet: change.sheet, row: 0, col: 0, ...(activeCell ?? {}), [change.axis]: change.at });
    });

  const writeInput = ({ sheet, row, col }: CellRef, value: CellContent) =>
    attempt(() => operate([{ do: "write", at: referenceTo({ sheet, start: { row, col }, end: { row, col } }), rows: [[typeof value === "string" ? `'${value}` : value]] }], "person"));

  // Undo and redo can also come from the grid itself. The sources of the cells have to go back and forth with them.
  const { undoTurnId, redoTurnId } = controller;
  useEffect(() => {
    const step = restructured.find(({ turn, isUndone }) => turn === (isUndone ? undoTurnId : redoTurnId));
    if (!step) return;
    const { changes, gone, isUndone } = step;
    setRestructured((current) => current.map((item) => (item === step ? { ...item, isUndone: !isUndone } : item)));
    setSourcedCells((current) => {
      if (!current.size && !gone.size) return current;
      return isUndone ? changes.reduce(moveSources, current) : new Map([...changes.map(reverse).reduceRight(moveSources, current), ...gone]);
    });
  }, [restructured, undoTurnId, redoTurnId]);

  /** What can be done with the rows or columns of the selection. */
  const structureActions = (axis: Axis, { sheet, start, end }: Cells): { id: string; label: string; change: Structure }[] => {
    const [at, last] = [start[axis], end[axis]];
    const count = last - at + 1;
    const [one, before, after] = axis === "row" ? ["row", "above", "below"] : ["column", "left", "right"];
    const what = count === 1 ? one : `${count} ${one}s`;
    const insert = { sheet, axis, kind: "insert", count } as const;
    return [
      { id: `insert-${one}-before`, label: `Insert ${what} ${before}`, change: { ...insert, at, like: at } },
      { id: `insert-${one}-after`, label: `Insert ${what} ${after}`, change: { ...insert, at: last + 1, like: last } },
      { id: `delete-${one}`, label: `Delete ${what}`, change: { sheet, axis, kind: "delete", at, count } },
    ];
  };

  /** Whole rows are selected across every column on the screen, and that says nothing about columns. */
  const isAcross = (axis: Axis, { start, end }: Cells) => start[axis] === 0 && end[axis] > 0 && end[axis] > ((axis === "row" ? activeSheet?.maxUsedRow : activeSheet?.maxUsedCol) ?? 0);
  const cellActions = (cells: Cells) => (["row", "col"] as const).map((axis) => (isAcross(axis, cells) ? [] : structureActions(axis, cells)));

  const menuActions: NonNullable<XlsxViewerProps["getContextMenuActions"]> = ({ kind, sheetName: sheet, selection: { start, end } }) => {
    if (kind !== "cell" && kind !== "row" && kind !== "column") return [];
    const cells: Cells = {
      sheet,
      start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
      end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
    };
    // A heading is only about its own rows or columns. A cell has both, so its menu leaves out "below" and "right".
    const actions = kind === "cell" ? cellActions(cells).flatMap(([before, , remove]) => (before && remove ? [before, remove] : [])) : structureActions(kind === "row" ? "row" : "col", cells);
    return actions.map(({ id, label, change }) => ({ id, label, disabled: busy || !!refuseStructure(job, change), run: () => void restructure(change) }));
  };

  const assistant = useAssistant(
    settings,
    () => {
      if (!workbook) throw new Error("The workbook is still loading.");
      return describeWorkbook(workbook, { job, selection: selectedCells, figures, failedChecks });
    },
    {
      read: (cells) => {
        if (!workbook) throw new Error("The workbook is still loading.");
        return readForModel(workbook, cells);
      },
      change: async ({ title, operations }: ChangeWorkbook) => {
        await propose(title, null, operations, "program");
        return new Promise((resolve) => {
          answer.current = resolve;
        });
      },
    },
  );
  const stopAssistant = () => {
    assistant.stop();
    if (answer.current) withdraw("Not applied, because the person stopped.");
  };

  const activeDocument = documents.find((document) => document.id === shownPage?.documentId) ?? null;
  const selectedKey = activeSheet && activeCell ? cellKey(activeSheet.name, activeCell) : null;
  const selected = selectedKey ? (sourcedCells.get(selectedKey) ?? null) : null;

  // Selecting a sheet cell turns the document to the place its value came from.
  useEffect(() => {
    if (selected) setShownPage({ documentId: selected.documentId, page: selected.source.page, highlight: selected.source });
  }, [selected]);

  /** Cells on this sheet that still hold a doubtful value nobody has confirmed. */
  const toCheck = useMemo(() => {
    const open = new Set<string>();
    if (!worksheet || !activeSheet) return open;
    for (const [key, sourced] of sourcedCells) {
      const { sheetName, cell } = parseCellKey(key);
      if (sheetName !== activeSheet.name || sourced.source.status !== "check" || sourced.confirmed) continue;
      if (holdsInserted(worksheet, cell, sourced)) open.add(key);
    }
    return open;
    // `revision` stands for the worksheet's contents, which change without a new worksheet object.
  }, [worksheet, activeSheet, sourcedCells, revision]);

  const getCellStyle = useCallback<NonNullable<XlsxViewerProps["getCellStyle"]>>(
    ({ cell, sheetName }) => (toCheck.has(cellKey(sheetName, cell)) ? { backgroundColor: CHECK_TINT } : undefined),
    [toCheck],
  );

  const table = review?.tables[review.active];
  const destination = activeCell ?? TOP_LEFT;
  const overwritten = useMemo(
    () => (worksheet && table ? countOverwritten(worksheet, table, destination) : 0),
    [worksheet, destination, table, revision],
  );

  const clearHighlight = () => setShownPage((current) => current && { ...current, highlight: null });

  const openDocuments = async (files: File[]) => {
    setError(null);
    try {
      for (const source of files) {
        const document = await openDocument(source);
        setDocuments((current) => [...current, document]);
        setShownPage({ documentId: document.id, page: 1, highlight: null });
        setPanel("documents");
      }
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The file could not be opened.");
    }
  };

  useEffect(() => {
    if (incoming.length) void openDocuments(incoming);
  }, [incoming]);

  const extract = async (instructions: string) => {
    if (!activeDocument || extracting) return;
    const { id: documentId, blob, pages } = activeDocument;
    const abort = new AbortController();
    setError(null);
    setExtracting({ documentId, rows: 0, cancel: () => abort.abort() });
    try {
      const onRows = (rows: number) => setExtracting((current) => current && { ...current, rows });
      const { extractTables } = await import("./ai/connect.ts");
      const { tables } = await extractTables(settings, blob, { instructions, onRows, signal: abort.signal });
      const filled = tables.filter((item) => item.rows.length > 0 && item.columns.length > 0);
      if (!filled.length) throw new Error("No tables were found in this document.");
      setReview({ documentId, tables: filled.map((item) => reviewTable(item, pages)), active: 0 });
      setView("sheet");
    } catch (cause) {
      if (!abort.signal.aborted) setError(cause instanceof Error ? cause.message : "The extraction failed.");
    } finally {
      setExtracting(null);
    }
  };

  const changeColumn = (index: number, change: Partial<ReviewColumn>) => {
    setReview(
      (current) =>
        current && {
          ...current,
          tables: current.tables.map((item, position) =>
            position === current.active
              ? { ...item, columns: item.columns.map((column, at) => (at === index ? { ...column, ...change } : column)) }
              : item,
          ),
        },
    );
  };

  const insert = () => {
    if (!review || !table) return;
    setError(null);
    try {
      fitColumns(controller, table, destination);
      const touched = insertTable(controller, table, destination, review.documentId);
      setSourcedCells((current) => {
        const next = new Map(current);
        for (const [key, sourced] of touched) {
          if (sourced) next.set(key, sourced);
          else next.delete(key);
        }
        return next;
      });
      const tables = review.tables.filter((item) => item !== table);
      setReview(tables.length ? { ...review, tables, active: 0 } : null);
      clearHighlight();
      if (tables.length) controller.selectCell({ row: destination.row + table.rows.length + 2, col: destination.col });
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The table could not be inserted.");
    }
  };

  const selectNextCheck = () => {
    const cells = [...toCheck].map((key) => parseCellKey(key).cell).sort((a, b) => a.row - b.row || a.col - b.col);
    const next = cells.find((cell) => !activeCell || cell.row > activeCell.row || (cell.row === activeCell.row && cell.col > activeCell.col));
    const target = next ?? cells[0];
    if (!target) return;
    controller.selectCell(target);
    controller.revealRange({ start: target, end: target });
  };

  const confirmSelected = () => {
    if (selectedKey && selected) setSourcedCells(new Map(sourcedCells).set(selectedKey, { ...selected, confirmed: true }));
  };

  const views = VIEWS.filter(({ id }) => id === "sheet" || job);
  const actions: Action[] = [
    ...(job?.commands ?? []).map((command) => ({ ...command, blocked: state?.blocked.get(command) ?? null, run: () => void proposeCommand(command) })),
    ...views.filter(({ id }) => id !== view).map((item) => ({ ...item, title: `Go to ${item.title.toLowerCase()}`, blocked: null, run: () => setView(item.id) })),
    { id: "memo", title: "Write a memo", detail: "A Word document with the figures of this workbook.", words: ["word", "docx", "letter", "summary", "document"], blocked: unpublished, run: () => void publish("document") },
    { id: "slides", title: "Make slides", detail: "PowerPoint slides with the figures of this workbook.", words: ["powerpoint", "pptx", "deck", "presentation", "board"], blocked: unpublished, run: () => void publish("slides") },
    { id: "figures", title: "Name a figure", detail: "Use the selected cells in a memo or on slides.", words: ["link", "number", "cells", "range", "connect", "insert", "pull"], blocked: null, run: () => { setView("sheet"); setPanel("figures"); } },
    {
      id: "document",
      title: "Add figures from a document",
      detail: "Turn a PDF, scan or photo into rows.",
      words: ["extract", "import", "invoice", "receipt", "statement", "pdf", "image", "table", "upload"],
      blocked: null,
      run: () => setPanel("documents"),
    },
    ...(selectedCells ? cellActions(selectedCells).flat() : []).map(({ id, label, change }) => ({
      id,
      title: label,
      detail: change.kind === "insert" ? "Formulas and linked figures follow their cells." : "Formulas and linked figures follow the cells that are left.",
      words: ["add", "new", "remove", "row", "rows", "column", "columns", "line", "structure"],
      blocked: refuseStructure(job, change),
      run: () => { setView("sheet"); void restructure(change); },
    })),
    { id: "add-sheet", title: "Add a sheet", detail: "Adds an empty sheet to this workbook.", words: ["new", "tab"], blocked: null, run: () => { setView("sheet"); controller.addSheet(); } },
    { id: "open", title: "Open a file", detail: "A workbook, a Word document or slides.", words: ["workbook", "import", "excel", "xlsx", "docx", "pptx", "upload"], blocked: null, run: onOpenFile },
    { id: "download", title: "Download as Excel", detail: "Gives you an .xlsx file with the formulas.", words: ["export", "save", "xlsx"], blocked: controller.canExport ? null : "The workbook is still loading.", run: () => void controller.exportXlsx() },
  ];

  return (
    <div className="workspace" inert={!visible}>
      <header>
        <a className="home-link" href="#" title="All jobs">
          <Mark /> Agentic Docs
        </a>
        <span className="workbook-name">{fileName}</span>
        <span className="save-state" role="status">
          {saveLabel(saveState, inAccount)}
        </span>
        {job && (
          <nav className="tabs views" aria-label="Views">
            {views.map(({ id, title }) => (
              <button key={id} type="button" className="tab" aria-pressed={view === id} onClick={() => setView(id)}>
                {title}
                {id === "checks" && failedChecks.length > 0 && <span className="count">{failedChecks.length}</span>}
              </button>
            ))}
          </nav>
        )}
        <button type="button" className="ask-open" onClick={() => setAsking(true)}>
          Ask or search <kbd>{/Mac|iPhone|iPad/.test(navigator.userAgent) ? "⌘K" : "Ctrl K"}</kbd>
        </button>
        <button type="button" className="button" disabled={busy || !controller.canUndo} onClick={controller.undo}>
          Undo
        </button>
        <button type="button" className="button" disabled={busy || !controller.canRedo} onClick={controller.redo}>
          Redo
        </button>
        <button type="button" className="button" disabled={!controller.canExport} onClick={() => void controller.exportXlsx()}>
          Download
        </button>
        <div className="tabs panel-tabs">
          {PANELS.map(({ id, title }) => (
            <button key={id} type="button" className="tab" aria-pressed={panel === id} onClick={() => setPanel(panel === id ? null : id)}>
              {title}
            </button>
          ))}
        </div>
      </header>
      {error && (
        <div className="notice notice-error" role="alert">
          {error}
          <button type="button" className="button" onClick={() => setError(null)}>
            Dismiss
          </button>
        </div>
      )}
      {saveState === "failed" && (
        <div className="notice notice-error" role="alert">
          This workbook could not be saved in the browser. Download it to keep your changes.
          <button type="button" className="button" onClick={() => void save()}>
            Try again
          </button>
        </div>
      )}
      {lost.length > 0 && !lossSeen && (
        <div className="notice notice-check" role="alert">
          <span>
            <strong>This app can't keep everything in this workbook.</strong> A downloaded copy won't have all of its {new Intl.ListFormat("en").format(lost)}. Your original file isn't changed, so keep it.
          </span>
          <button type="button" className="button" onClick={() => setLossSeen(true)}>
            Dismiss
          </button>
        </div>
      )}
      {differences[0] && !warned && (
        <div className="notice notice-check" role="alert">
          <span>
            <strong>
              {differences.length} {differences.length === 1 ? "formula calculates" : "formulas calculate"} differently here than in the saved file.
            </strong>{" "}
            {differences[0].sheet}!{address(differences[0].row, differences[0].col)} was saved as {differences[0].saved ?? "empty"} and becomes {differences[0].here ?? "empty"} when this workbook recalculates.
            Keep your original file. Formulas that use today's date can also cause this.
          </span>
          <button type="button" className="button" onClick={() => showCell(differences[0]!)}>
            Show cell
          </button>
          <button type="button" className="button" onClick={() => setWarned(true)}>
            Dismiss
          </button>
        </div>
      )}
      <main data-panel={panel ?? "none"}>
        <div className="content">
          <div className="sheet-area" inert={view !== "sheet"}>
            {review && table && (
              <ReviewPanel
                tables={review.tables}
                active={review.active}
                selected={table.rows.flat().find((cell) => cell && cell === shownPage?.highlight) ?? null}
                destination={toA1(destination)}
                overwritten={overwritten}
                onActivate={(active) => {
                  setReview({ ...review, active });
                  clearHighlight();
                }}
                onColumnChange={changeColumn}
                onSelect={(cell) => setShownPage({ documentId: review.documentId, page: cell.page, highlight: cell })}
                onInsert={insert}
                onClose={() => setReview(null)}
              />
            )}
            {sourcedCells.size > 0 && (
              <SourceStrip
                address={activeCell && toA1(activeCell)}
                sourced={selected}
                unchanged={!!worksheet && !!activeCell && !!selected && holdsInserted(worksheet, activeCell, selected)}
                documentName={documents.find((document) => document.id === selected?.documentId)?.name ?? null}
                remaining={toCheck.size}
                onConfirm={confirmSelected}
                onNext={selectNextCheck}
              />
            )}
            <div className="sheet" ref={sheetArea} onKeyDownCapture={moveAfterEnter}>
              <XlsxViewer controller={controller} height="100%" rounded={false} showDefaultToolbar={false} selectionColor="#1018eb" getCellStyle={getCellStyle} getContextMenuActions={menuActions} />
            </div>
            <div className="sheet-tabs">
              <div className="tabs">
                {controller.tabs.map((tab, index) => (
                  <button
                    key={tab.name}
                    type="button"
                    className="tab"
                    aria-pressed={index === controller.activeTabIndex}
                    onClick={() => controller.setActiveTabIndex(index)}
                  >
                    {tab.name}
                  </button>
                ))}
              </div>
              <button type="button" className="button" onClick={() => controller.addSheet()}>
                Add sheet
              </button>
            </div>
          </div>
          {/* The other views lie over the sheet, which stays mounted so that it keeps its scroll position. */}
          {state && view !== "sheet" && (
            <div className="view">
              {view === "report" && <ReportView report={state.report} problem={state.problem} onSelect={showCell} onPublish={(kind) => void publish(kind)} />}
              {view === "inputs" && (
                <InputsView
                  fields={state.inputs}
                  onChange={(field, value) => void writeInput(field, value)}
                />
              )}
              {view === "checks" && <ChecksView checks={state.checks} onSelect={showCell} />}
            </div>
          )}
        </div>
        {panel === "assistant" && (
          <AssistantPanel
            assistant={assistant}
            settings={settings}
            recipient={sentTo}
            hasServerModel={serverModel !== null}
            choosing={choosingModel}
            onChoosing={setChoosingModel}
            onSettings={(next) => {
              stopAssistant();
              if (!saveSettings(next)) setError("This browser doesn't keep the choice of model, so it is only used until you close the page.");
              setSettings(next);
            }}
            onStop={stopAssistant}
            suggestions={state?.suggestions ?? []}
            failedChecks={failedChecks}
            proposal={currentProposal}
            busy={busy}
            onPropose={(command) => void proposeCommand(command)}
            onApply={() => currentProposal && void apply(currentProposal)}
            onCancel={() => withdraw("The person decided against this change.")}
            onOpenChecks={() => setView("checks")}
            onOpenDocuments={() => setPanel("documents")}
            onSearch={() => setAsking(true)}
          />
        )}
        {panel === "figures" && (
          <FiguresPanel
            figures={figures}
            selection={selectedCells}
            suggestion={suggestion}
            busy={busy}
            unpublished={unpublished}
            refuse={refuse}
            onName={(key, cells) => void nameFigure(key, cells)}
            onSelect={({ sheet, start }) => showCell({ sheet, ...start })}
            onPublish={(kind) => void publish(kind)}
            workbook={id}
            output={output}
            published={published}
            onInsert={(key, cells) => void insertFigure(key, cells)}
            start={start}
            onStart={(kind, found, about) => void startWith(kind, found, about)}
          />
        )}
        {panel === "documents" && (
          <DocumentPane
            documents={documents}
            active={activeDocument}
            page={shownPage?.page ?? 1}
            highlight={shownPage?.highlight ?? null}
            extracting={extracting}
            recipient={sentTo}
            onChooseModel={() => {
              setPanel("assistant");
              setChoosingModel(true);
            }}
            onOpen={(files) => void openDocuments(files)}
            onActivate={(document) => setShownPage({ documentId: document.id, page: 1, highlight: null })}
            onPage={(page) => setShownPage((current) => current && { ...current, page })}
            onExtract={(instructions) => void extract(instructions)}
          />
        )}
      </main>
      {asking && (
        <AskBox
          actions={actions}
          askBlocked={assistant.isRunning ? "The assistant is still working on your last question." : null}
          onAsk={(question) => {
            setPanel("assistant");
            if (sentTo) return assistant.ask(question);
            // It waits there until there is a model to ask.
            assistant.setQuestion(question);
            setChoosingModel(true);
          }}
          onClose={() => setAsking(false)}
        />
      )}
    </div>
  );
}
