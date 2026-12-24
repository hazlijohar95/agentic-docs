import { DocxEditorViewer, type ParsedDocxDocument, parseDocxForViewer, useDocxEditor, useDocxParagraphStyles } from "@extend-ai/react-docx";
import { type MouseEvent, useEffect, useImperativeHandle, useRef, useState } from "react";
import { keepLinks } from "../office/keep-links.ts";
import { type EditorProps, messageOf } from "./editor.ts";

/** One file given to the Word editor. The editor's own undo history starts over with each. */
interface Loaded {
  key: number;
  file: Uint8Array;
  document: ParsedDocxDocument;
  /** The file it replaced, for undo. */
  previous: Loaded | null;
}

const load = async (file: Uint8Array, previous: Loaded | null): Promise<Loaded> => ({
  key: (previous?.key ?? 0) + 1,
  file,
  document: await parseDocxForViewer(new Uint8Array(file).buffer),
  previous,
});

export default function DocumentEditor(props: EditorProps) {
  const { file, onError } = props;
  const [loaded, setLoaded] = useState<Loaded | null>(null);

  useEffect(() => {
    let current = true;
    load(file, null).then(
      (next) => current && setLoaded(next),
      (cause: unknown) => current && onError(messageOf(cause, "The document could not be opened.")),
    );
    return () => {
      current = false;
    };
  }, [file, onError]);

  if (!loaded) return <p className="opening">Opening the document</p>;
  return <Editor key={loaded.key} {...props} loaded={loaded} onLoad={setLoaded} />;
}

/** Word's own list styles. The editor's list command types the markers as text, which isn't a list in Word. */
const LISTS = [
  { label: "Bullets", style: "ListBullet" },
  { label: "Numbers", style: "ListNumber" },
];

/** Keeps the text selected while a button in the toolbar is pressed. */
const keepSelection = (event: MouseEvent) => event.preventDefault();

function Editor({ loaded, onLoad, handleRef, onState }: EditorProps & { loaded: Loaded; onLoad: (next: Loaded) => void }) {
  const editor = useDocxEditor({ document: loaded.document });
  const { paragraphStyles, selectedParagraphStyleId, setParagraphStyle } = useDocxParagraphStyles(editor);
  const { model, canRedo } = editor;
  const edited = editor.canUndo || canRedo;
  const canUndo = editor.canUndo || !!loaded.previous;

  useEffect(() => onState({ version: model, changed: edited || loaded.key > 1, canUndo, canRedo }), [onState, model, edited, loaded, canUndo, canRedo]);

  /** The file as it last left the editor, with its links to the workbook. */
  const last = useRef(loaded.file);
  const bytes = async () => {
    if (!edited) return loaded.file;
    last.current = keepLinks(new Uint8Array(await editor.getDocxBytes()), last.current, loaded.file);
    return last.current;
  };
  useImperativeHandle(handleRef, () => ({
    bytes,
    replace: async (file) => {
      // Undo goes back to what was on the screen, which may be newer than what was loaded.
      const before = edited ? await load(await bytes(), loaded.previous) : loaded;
      onLoad({ ...(await load(file, before)), key: loaded.key + 1 });
    },
    undo: () => {
      if (editor.canUndo) editor.undo();
      else if (loaded.previous) onLoad({ ...loaded.previous, key: loaded.key + 1 });
    },
    redo: editor.redo,
  }));

  const style = editor.selectedRunStyle;
  const marks = [
    { label: "Bold", sign: "B", pressed: !!style?.bold, run: editor.toggleBold },
    { label: "Italic", sign: "I", pressed: !!style?.italic, run: editor.toggleItalic },
    { label: "Underline", sign: "U", pressed: !!style?.underline, run: editor.toggleUnderline },
  ];
  return (
    <>
      <div className="output-tools" role="toolbar" aria-label="Formatting">
        <select aria-label="Paragraph style" value={selectedParagraphStyleId ?? ""} onChange={(event) => setParagraphStyle(event.target.value || undefined)}>
          {!selectedParagraphStyleId && <option value="">Style</option>}
          {paragraphStyles
            .filter(({ name }) => !/^(header|footer)$/i.test(name))
            .map(({ id, name }) => (
              <option key={id} value={id}>
                {name.charAt(0).toUpperCase() + name.slice(1)}
              </option>
            ))}
        </select>
        {marks.map(({ label, sign, pressed, run }) => (
          <button key={label} type="button" className={`button mark-${sign}`} aria-label={label} title={label} aria-pressed={pressed} onMouseDown={keepSelection} onClick={run}>
            {sign}
          </button>
        ))}
        {LISTS.map(({ label, style }) => {
          const pressed = selectedParagraphStyleId === style;
          return (
            <button
              key={style}
              type="button"
              className="button"
              aria-pressed={pressed}
              disabled={!paragraphStyles.some(({ id }) => id === style)}
              onMouseDown={keepSelection}
              onClick={() => setParagraphStyle(pressed ? "Normal" : style)}
            >
              {label}
            </button>
          );
        })}
        <button type="button" className="button" onMouseDown={keepSelection} onClick={editor.insertTable}>
          Insert table
        </button>
      </div>
      <div className="output-page">
        <DocxEditorViewer editor={editor} mode="edit" defaultZoom="automatic" />
      </div>
    </>
  );
}
