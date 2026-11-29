/**
 * The Writer ribbon, file actions, status and panels for one document.
 * The app shell places them; this hook decides what they do.
 */
import { EngineError, type El } from '@office-zero/engine-client';
import type { Dialogs } from '@office-zero/platform';
import type { RibbonGalleryItem, RibbonGroup, RibbonItem, RibbonTab } from '@office-zero/ui';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Baseline,
  Bold,
  Columns3,
  Eraser,
  FileDown,
  Highlighter,
  ImagePlus,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link2,
  List,
  ListOrdered,
  Printer,
  Redo2,
  Replace,
  Rows3,
  Ruler,
  ScanLine,
  Search,
  SeparatorHorizontal,
  Strikethrough,
  Subscript,
  Superscript,
  Table2,
  TableCellsMerge,
  TableCellsSplit,
  Trash2,
  Underline,
  Undo2,
  Unlink,
  type LucideIcon,
} from 'lucide-react';
import { redo, undo } from 'prosemirror-history';
import {
  addColumnAfter,
  addColumnBefore,
  addRowAfter,
  addRowBefore,
  deleteColumn,
  deleteRow,
  deleteTable,
  mergeCells,
  splitCell,
} from 'prosemirror-tables';
import { useMemo, useState, type ReactNode } from 'react';
import type { WriterController } from './controller';
import {
  alignmentOf,
  clearFormatting,
  countWords,
  effectivePpr,
  effectiveRpr,
  inTable,
  insertImage,
  insertPageBreak,
  insertTable,
  linkRange,
  listKindAt,
  removeLink,
  setAlignment,
  setColor,
  setFont,
  setFontSize,
  setHighlight,
  setLineSpacing,
  setLink,
  setMargins,
  setOrientation,
  setPaperSize,
  setStyle,
  setVerticalAlign,
  styleAt,
  toggleList,
  toggleRunProp,
  toggleUnderline,
  indent,
} from './editor/commands';
import { HIGHLIGHT_NAMES, highlightColor, runDeclarations } from './editor/css';
import { buildDisplayList } from './editor/display';
import { pageAt } from './editor/layout';
import { buildPrintPages, printPages } from './editor/print';
import {
  MARGIN_PRESETS,
  PAPER_SIZES,
  marginPresetOf,
  paperSizeOf,
  type MarginPreset,
  type PaperSize,
} from './editor/sections';
import { FindBar, LinkDialog, TableDialog } from './panels';
import { useController } from './WriterEditor';
import { attr, child, numberAttr, onOff, val } from './model/props';

const FONTS = [
  'Aptos',
  'Arial',
  'Calibri',
  'Calibri Light',
  'Cambria',
  'Consolas',
  'Courier New',
  'Garamond',
  'Georgia',
  'Segoe UI',
  'Tahoma',
  'Times New Roman',
  'Trebuchet MS',
  'Verdana',
];

const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

const COLORS: { value: string | null; label: string }[] = [
  { value: null, label: 'Automatic' },
  { value: '#000000', label: 'Black' },
  { value: '#404040', label: 'Dark grey' },
  { value: '#7f7f7f', label: 'Grey' },
  { value: '#c00000', label: 'Dark red' },
  { value: '#ff0000', label: 'Red' },
  { value: '#ffc000', label: 'Orange' },
  { value: '#ffff00', label: 'Yellow' },
  { value: '#92d050', label: 'Light green' },
  { value: '#00b050', label: 'Green' },
  { value: '#00b0f0', label: 'Light blue' },
  { value: '#0070c0', label: 'Blue' },
  { value: '#002060', label: 'Dark blue' },
  { value: '#7030a0', label: 'Purple' },
  { value: '#1f4e79', label: 'Navy' },
  { value: '#833c0b', label: 'Brown' },
];

const HIGHLIGHT_LABELS: Record<string, string> = {
  yellow: 'Yellow',
  green: 'Bright green',
  cyan: 'Turquoise',
  magenta: 'Pink',
  blue: 'Blue',
  red: 'Red',
  darkBlue: 'Dark blue',
  darkCyan: 'Teal',
  darkGreen: 'Green',
  darkMagenta: 'Violet',
  darkRed: 'Dark red',
  darkYellow: 'Dark yellow',
  darkGray: 'Dark grey',
  lightGray: 'Light grey',
  black: 'Black',
  white: 'White',
};

/** Styles offered first in the gallery, in Word's order. */
const GALLERY_ORDER = [
  'Normal',
  'NoSpacing',
  'Title',
  'Subtitle',
  'Heading1',
  'Heading2',
  'Heading3',
  'Quote',
  'ListParagraph',
];

const LINE_SPACINGS = [1, 1.08, 1.15, 1.5, 2, 2.5, 3];

export interface WriterActions {
  dialogs: Dialogs;
  /** Shows an error to the user. */
  onError: (error: unknown) => void;
  /** Shows a message to the user. */
  onNotice: (text: string) => void;
  /** The document's title, for the PDF. */
  title: string;
  /** Folder to suggest in dialogs. */
  folder?: string;
}

export interface WriterUi {
  /** Groups for the Home tab, after the shell's own. */
  homeGroups: RibbonGroup[];
  /** Further tabs: Insert, Layout and, inside a table, Table. */
  tabs: RibbonTab[];
  /** Actions for the File menu. */
  fileActions: { id: string; label: string; detail: string; icon: LucideIcon; run: () => void }[];
  /** Panels and dialogs to show over the workspace. */
  panels: ReactNode;
  status: string[];
  /** Keyboard shortcuts the shell should pass on: Ctrl+F, Ctrl+H, Ctrl+P. */
  onShortcut: (key: string) => boolean;
}

function button(
  id: string,
  label: string,
  icon: LucideIcon,
  run: () => void,
  pressed?: boolean,
  size: 'large' | 'small' = 'small',
): RibbonItem {
  return { id, label, icon, run, size, ...(pressed === undefined ? {} : { pressed }) };
}

const brk = (id: string): RibbonItem => ({ kind: 'break', id });

function formatSize(points: number): string {
  return Number.isInteger(points) ? String(points) : points.toFixed(1).replace(/\.0$/, '');
}

export function useWriter(controller: WriterController, actions: WriterActions): WriterUi {
  useController(controller);
  const [find, setFind] = useState<null | { replace: boolean }>(null);
  const [dialog, setDialog] = useState<null | 'table' | 'link'>(null);
  const [lastColor, setLastColor] = useState<string | null>('#c00000');
  const [lastHighlight, setLastHighlight] = useState<string | null>('yellow');
  const state = controller.editorState;
  const context = controller.context;
  const run = (command: Parameters<WriterController['run']>[0]) => controller.run(command);

  const rpr = effectiveRpr(state, context);
  const ppr = effectivePpr(state, context);
  const rfonts = child(rpr, 'w:rFonts');
  const themed = attr(rfonts, 'w:asciiTheme');
  const font = themed
    ? ((themed.startsWith('major')
        ? controller.document.majorFont
        : controller.document.minorFont) ?? 'Calibri')
    : (attr(rfonts, 'w:ascii') ?? attr(rfonts, 'w:hAnsi') ?? 'Calibri');
  const size = (numberAttr(child(rpr, 'w:sz'), 'w:val') ?? 20) / 2;
  const alignment = alignmentOf(ppr);
  const list = listKindAt(state, context);
  const styleId = styleAt(state, context);
  const tableHere = inTable(state);
  const section = state.doc.attrs.section as El[];
  const paper = paperSizeOf(section);
  const margins = marginPresetOf(section);
  const lineValue = numberAttr(child(ppr, 'w:spacing'), 'w:line');
  const lineRule = attr(child(ppr, 'w:spacing'), 'w:lineRule') ?? 'auto';
  const currentSpacing = lineRule === 'auto' && lineValue ? lineValue / 240 : null;

  const gallery = useMemo<RibbonGalleryItem[]>(() => {
    const styles = context.styles.document.styles.styles.filter(
      (style) =>
        style.kind === 'paragraph' &&
        (style.quick || GALLERY_ORDER.includes(style.id)) &&
        !style.hidden,
    );
    styles.sort((a, b) => {
      const ai = GALLERY_ORDER.indexOf(a.id);
      const bi = GALLERY_ORDER.indexOf(b.id);
      return (ai < 0 ? 100 + (a.priority ?? 99) : ai) - (bi < 0 ? 100 + (b.priority ?? 99) : bi);
    });
    return styles.map((style) => {
      const resolved = context.styles.resolve(style.id).rpr;
      const preview: Record<string, string> = {};
      for (const declaration of runDeclarations(resolved)) {
        const [name, value] = declaration.split(/:(.*)/s) as [string, string];
        if (name === 'font-size') {
          const points = Number.parseFloat(value);
          preview.fontSize = `${Math.min(15, Math.max(10, points))}pt`;
        } else if (
          name === 'color' ||
          name === 'font-weight' ||
          name === 'font-style' ||
          name === 'font-family'
        ) {
          preview[name.replace(/-(.)/g, (_, c: string) => c.toUpperCase())] = value.replace(
            /var\(--oz-font-(major|minor)\)/,
            (_, which: string) =>
              `"${which === 'major' ? (controller.document.majorFont ?? 'Calibri Light') : (controller.document.minorFont ?? 'Calibri')}", sans-serif`,
          );
        }
      }
      return { id: style.id, label: style.name.replace(/^heading (\d)$/, 'Heading $1'), preview };
    });
  }, [context, controller.document]);

  const insertPicture = async () => {
    try {
      const path = await actions.dialogs.openPicture({ defaultFolder: actions.folder });
      if (!path) return;
      const added = await controller.addImageFile(path);
      const name =
        path
          .split(/[\\/]/)
          .pop()
          ?.replace(/\.[^.]+$/, '') ?? '';
      placePicture(added, name);
    } catch (error) {
      actions.onError(error);
    }
  };

  const columnWidth = () => {
    const geometry = controller.layout.sections[controller.layout.sections.length - 1]!;
    return geometry.width - geometry.left - geometry.right;
  };

  const placePicture = (added: { key: string; width: number; height: number }, descr: string) => {
    run(insertImage({ ...added, descr }, columnWidth()));
  };
  controller.onPictureAdded = placePicture;
  controller.onError = actions.onError;

  const stage = () => controller.editorView?.dom.closest<HTMLElement>('[data-oz-stage]') ?? null;

  const displayList = () => {
    const element = stage();
    if (!element)
      throw new EngineError('io', 'The document is not on screen, so it cannot be exported.');
    return buildDisplayList(element, controller.layout, scaleOf(element), actions.title);
  };

  const exportPdf = async () => {
    try {
      const path = await actions.dialogs.savePdf({
        defaultName: `${actions.title.replace(/\.[^.]+$/, '')}.pdf`,
        defaultFolder: actions.folder,
      });
      if (!path) return;
      await controller.exportPdf(displayList(), path);
      actions.onNotice(`Exported ${path.split(/[\\/]/).pop()}.`);
    } catch (error) {
      actions.onError(error);
    }
  };

  const print = async () => {
    try {
      const pages = await buildPrintPages(displayList(), (name) => controller.mediaUrl(name));
      await printPages(pages);
    } catch (error) {
      actions.onError(error);
    }
  };

  const newList = (kind: 'bullet' | 'decimal') => () => {
    run(
      toggleList(kind, {
        context,
        newList: (k) => controller.newList(k),
      }),
    );
  };

  const highlightSwatches = HIGHLIGHT_NAMES.map((name) => ({
    value: highlightColor(name)!,
    label: HIGHLIGHT_LABELS[name] ?? name,
  }));

  const homeGroups: RibbonGroup[] = [
    {
      id: 'undo',
      label: 'Undo',
      commands: [
        button('undo', 'Undo (Ctrl+Z)', Undo2, () => run(undo)),
        brk('undo-break'),
        button('redo', 'Redo (Ctrl+Y)', Redo2, () => run(redo)),
      ],
    },
    {
      id: 'font',
      label: 'Font',
      commands: [
        {
          kind: 'select',
          id: 'font-name',
          label: 'Font',
          value: font,
          width: 150,
          options: FONTS.map((name) => ({ value: name, label: name })),
          onChange: (name) => run(setFont(name)),
        },
        {
          kind: 'select',
          id: 'font-size',
          label: 'Font size',
          value: formatSize(size),
          width: 58,
          editable: true,
          options: SIZES.map((points) => ({
            value: formatSize(points),
            label: formatSize(points),
          })),
          onChange: (value) => {
            const points = Number.parseFloat(value);
            if (points > 0 && points <= 1638) run(setFontSize(points));
            else controller.focus();
          },
        },
        button('clear-formatting', 'Clear formatting', Eraser, () => run(clearFormatting())),
        brk('font-break'),
        button(
          'bold',
          'Bold (Ctrl+B)',
          Bold,
          () => run(toggleRunProp('w:b', context)),
          onOff(rpr, 'w:b') === true,
        ),
        button(
          'italic',
          'Italic (Ctrl+I)',
          Italic,
          () => run(toggleRunProp('w:i', context)),
          onOff(rpr, 'w:i') === true,
        ),
        button(
          'underline',
          'Underline (Ctrl+U)',
          Underline,
          () => run(toggleUnderline(context)),
          (val(rpr, 'w:u') ?? 'none') !== 'none',
        ),
        button(
          'strike',
          'Strikethrough',
          Strikethrough,
          () => run(toggleRunProp('w:strike', context)),
          onOff(rpr, 'w:strike') === true,
        ),
        button(
          'subscript',
          'Subscript',
          Subscript,
          () => run(setVerticalAlign('subscript', context)),
          val(rpr, 'w:vertAlign') === 'subscript',
        ),
        button(
          'superscript',
          'Superscript',
          Superscript,
          () => run(setVerticalAlign('superscript', context)),
          val(rpr, 'w:vertAlign') === 'superscript',
        ),
        {
          kind: 'color',
          id: 'font-color',
          label: 'Font colour',
          icon: Baseline,
          current: lastColor,
          swatches: COLORS,
          onPick: (value) => {
            setLastColor(value);
            run(setColor(value));
          },
        },
        {
          kind: 'color',
          id: 'highlight',
          label: 'Highlight',
          icon: Highlighter,
          current: lastHighlight ? (highlightColor(lastHighlight) ?? null) : null,
          swatches: [{ value: null, label: 'No highlight' }, ...highlightSwatches],
          onPick: (value) => {
            const name = value
              ? (HIGHLIGHT_NAMES.find((n) => highlightColor(n) === value) ?? null)
              : null;
            setLastHighlight(name);
            run(setHighlight(name));
          },
        },
      ],
    },
    {
      id: 'paragraph',
      label: 'Paragraph',
      commands: [
        button('bullets', 'Bullets', List, newList('bullet'), list === 'bullet'),
        button('numbering', 'Numbering', ListOrdered, newList('decimal'), list === 'decimal'),
        button('outdent', 'Decrease indent', IndentDecrease, () => run(indent(-1))),
        button('indent', 'Increase indent', IndentIncrease, () => run(indent(1))),
        {
          kind: 'menu',
          id: 'line-spacing',
          label: 'Line spacing',
          icon: Rows3,
          items: LINE_SPACINGS.map((value) => ({
            id: `spacing-${value}`,
            label: value
              .toFixed(value === 1 || value === 2 || value === 3 ? 1 : 2)
              .replace(/0$/, '')
              .replace(/\.$/, '.0'),
            checked: currentSpacing !== null && Math.abs(currentSpacing - value) < 0.01,
            run: () => run(setLineSpacing(value)),
          })),
        },
        brk('paragraph-break'),
        button(
          'align-left',
          'Align left (Ctrl+L)',
          AlignLeft,
          () => run(setAlignment('left')),
          alignment === 'left',
        ),
        button(
          'align-center',
          'Centre (Ctrl+E)',
          AlignCenter,
          () => run(setAlignment('center')),
          alignment === 'center',
        ),
        button(
          'align-right',
          'Align right (Ctrl+R)',
          AlignRight,
          () => run(setAlignment('right')),
          alignment === 'right',
        ),
        button(
          'align-justify',
          'Justify (Ctrl+J)',
          AlignJustify,
          () => run(setAlignment('both')),
          alignment === 'both',
        ),
      ],
    },
    {
      id: 'styles',
      label: 'Styles',
      commands: [
        {
          kind: 'gallery',
          id: 'style-gallery',
          label: 'Styles',
          items: gallery,
          current: styleId ?? null,
          onPick: (id) => run(setStyle(id, context)),
        },
      ],
    },
    {
      id: 'editing',
      label: 'Editing',
      commands: [
        button(
          'find',
          'Find (Ctrl+F)',
          Search,
          () => setFind({ replace: false }),
          undefined,
          'large',
        ),
        button(
          'replace',
          'Replace (Ctrl+H)',
          Replace,
          () => setFind({ replace: true }),
          undefined,
          'large',
        ),
      ],
    },
  ];

  const tableSizes = [
    [2, 2],
    [3, 3],
    [4, 4],
    [3, 5],
    [5, 5],
  ] as const;

  const tabs: RibbonTab[] = [
    {
      id: 'insert',
      label: 'Insert',
      groups: [
        {
          id: 'tables',
          label: 'Tables',
          commands: [
            {
              kind: 'menu',
              id: 'insert-table',
              label: 'Table',
              icon: Table2,
              size: 'large',
              items: [
                ...tableSizes.map(([columns, rows]) => ({
                  id: `table-${columns}x${rows}`,
                  label: `${columns} columns × ${rows} rows`,
                  run: () => run(insertTable(rows, columns, Math.round(columnWidth() * 15))),
                })),
                { id: 'table-custom', label: 'Choose the size…', run: () => setDialog('table') },
              ],
            },
          ],
        },
        {
          id: 'illustrations',
          label: 'Illustrations',
          commands: [
            button('picture', 'Picture', ImagePlus, () => void insertPicture(), undefined, 'large'),
          ],
        },
        {
          id: 'links',
          label: 'Links',
          commands: [
            button('link', 'Link', Link2, () => setDialog('link'), undefined, 'large'),
            ...(linkRange(state)
              ? [
                  button(
                    'unlink',
                    'Remove link',
                    Unlink,
                    () => run(removeLink()),
                    undefined,
                    'large',
                  ),
                ]
              : []),
          ],
        },
        {
          id: 'pages',
          label: 'Pages',
          commands: [
            button(
              'page-break',
              'Page break (Ctrl+Enter)',
              SeparatorHorizontal,
              () => run(insertPageBreak()),
              undefined,
              'large',
            ),
          ],
        },
      ],
    },
    {
      id: 'layout',
      label: 'Layout',
      groups: [
        {
          id: 'page-setup',
          label: 'Page setup',
          commands: [
            {
              kind: 'menu',
              id: 'margins',
              label: 'Margins',
              icon: Ruler,
              size: 'large',
              items: (Object.keys(MARGIN_PRESETS) as MarginPreset[]).map((key) => ({
                id: `margins-${key}`,
                label: MARGIN_PRESETS[key].label,
                checked: margins === key,
                run: () => run(setMargins(key)),
              })),
            },
            {
              kind: 'menu',
              id: 'orientation',
              label: 'Orientation',
              icon: ScanLine,
              size: 'large',
              items: [
                {
                  id: 'portrait',
                  label: 'Portrait',
                  checked: !paper.landscape,
                  run: () => run(setOrientation(false)),
                },
                {
                  id: 'landscape',
                  label: 'Landscape',
                  checked: paper.landscape,
                  run: () => run(setOrientation(true)),
                },
              ],
            },
            {
              kind: 'menu',
              id: 'size',
              label: 'Size',
              icon: Columns3,
              size: 'large',
              items: (Object.keys(PAPER_SIZES) as PaperSize[]).map((key) => ({
                id: `size-${key}`,
                label: PAPER_SIZES[key].label,
                checked: paper.size === key,
                run: () => run(setPaperSize(key)),
              })),
            },
          ],
        },
      ],
    },
    ...(tableHere
      ? [
          {
            id: 'table',
            label: 'Table',
            contextual: true,
            groups: [
              {
                id: 'rows-columns',
                label: 'Rows and columns',
                commands: [
                  {
                    kind: 'button' as const,
                    id: 'row-above',
                    label: 'Insert above',
                    icon: Rows3,
                    showLabel: true,
                    run: () => run(addRowBefore),
                  },
                  {
                    kind: 'button' as const,
                    id: 'row-below',
                    label: 'Insert below',
                    icon: Rows3,
                    showLabel: true,
                    run: () => run(addRowAfter),
                  },
                  brk('rows-break'),
                  {
                    kind: 'button' as const,
                    id: 'column-left',
                    label: 'Insert left',
                    icon: Columns3,
                    showLabel: true,
                    run: () => run(addColumnBefore),
                  },
                  {
                    kind: 'button' as const,
                    id: 'column-right',
                    label: 'Insert right',
                    icon: Columns3,
                    showLabel: true,
                    run: () => run(addColumnAfter),
                  },
                ],
              },
              {
                id: 'delete',
                label: 'Delete',
                commands: [
                  {
                    kind: 'menu' as const,
                    id: 'delete-menu',
                    label: 'Delete',
                    icon: Trash2,
                    size: 'large' as const,
                    items: [
                      { id: 'delete-row', label: 'Delete rows', run: () => run(deleteRow) },
                      {
                        id: 'delete-column',
                        label: 'Delete columns',
                        run: () => run(deleteColumn),
                      },
                      { id: 'delete-table', label: 'Delete table', run: () => run(deleteTable) },
                    ],
                  },
                ],
              },
              {
                id: 'merge',
                label: 'Merge',
                commands: [
                  button(
                    'merge-cells',
                    'Merge cells',
                    TableCellsMerge,
                    () => run(mergeCells),
                    undefined,
                    'large',
                  ),
                  button(
                    'split-cell',
                    'Split cell',
                    TableCellsSplit,
                    () => run(splitCell),
                    undefined,
                    'large',
                  ),
                ],
              },
            ],
          },
        ]
      : []),
  ];

  const fileActions: WriterUi['fileActions'] = [
    ...(controller.canExportPdf
      ? [
          {
            id: 'export-pdf',
            label: 'Export as PDF',
            detail: 'Save the pages as a PDF file, laid out as they are on screen.',
            icon: FileDown,
            run: () => void exportPdf(),
          },
        ]
      : []),
    {
      id: 'print',
      label: 'Print',
      detail: 'Print the document with the system print dialog.',
      icon: Printer,
      run: () => void print(),
    },
  ];

  const view = controller.editorView;
  const pages = controller.layout.pages.length;
  const page = view ? Math.min(pages, pageAt(view, state.selection.head)) : 1;
  const words = useMemo(() => countWords(state.doc), [state.doc]);
  const status = [
    `Page ${page} of ${pages}`,
    `${words.toLocaleString()} ${words === 1 ? 'word' : 'words'}`,
  ];

  const panels = (
    <>
      {find ? (
        <FindBar
          controller={controller}
          replace={find.replace}
          onClose={() => {
            setFind(null);
            controller.focus();
          }}
        />
      ) : null}
      {dialog === 'table' ? (
        <TableDialog
          onClose={() => {
            setDialog(null);
            controller.focus();
          }}
          onInsert={(rows, columns) => {
            setDialog(null);
            run(insertTable(rows, columns, Math.round(columnWidth() * 15)));
          }}
        />
      ) : null}
      {dialog === 'link' ? (
        <LinkDialog
          initial={linkRange(state)?.url ?? ''}
          onClose={() => {
            setDialog(null);
            controller.focus();
          }}
          onApply={(url) => {
            setDialog(null);
            run(setLink(url));
          }}
        />
      ) : null}
    </>
  );

  const onShortcut = (key: string) => {
    if (key === 'f') setFind({ replace: false });
    else if (key === 'h') setFind({ replace: true });
    else if (key === 'p') void print();
    else if (key === 'k') setDialog('link');
    else return false;
    return true;
  };

  return { homeGroups, tabs, fileActions, panels, status, onShortcut };
}

function scaleOf(stage: HTMLElement): number {
  const rect = stage.getBoundingClientRect();
  return stage.offsetWidth > 0 ? rect.width / stage.offsetWidth : 1;
}
