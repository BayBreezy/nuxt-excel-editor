<script setup lang="ts" generic="Row extends Record<string, unknown> = Record<string, unknown>">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, shallowRef, toRaw, watch } from 'vue'
import type { IRange, IWorkbookData } from '@univerjs/core'
import { useRuntimeConfig } from '#app'
import { themeOwner } from './theme-owner'
import type { FeatureOptions } from './presets'
import type {
  ActiveSheetChangeEvent,
  CellChangeEvent,
  ExcelEditorFeature,
  ExcelEditorLocale,
  CellPosition,
  EditorAppearance,
  EditorTheme,
  EditorToolbar,
  ExcelColumn,
  RecordChangeEvent,
  RecordValidationError,
  SelectionChangeEvent,
  WorkbookFileFormat,
  WorkbookFileNotice,
  WorkbookSnapshot,
} from './types'

defineOptions({ inheritAttrs: false })

const props = withDefaults(
  defineProps<{
    /** Workbook snapshot (workbook mode). Use a shallow ref. */
    modelValue?: WorkbookSnapshot
    /** Row objects (records mode). Records mode is on when `columns` is set. */
    rows?: Row[]
    /** Column definitions. Setting them switches the editor to records mode. */
    columns?: ExcelColumn<Row>[]
    /** Row field that identifies a record, such as `id`. */
    rowKey?: string
    /** Sheet tab name in records mode. */
    sheetName?: string
    /** Allow viewing and downloads only. */
    readonly?: boolean
    /** Light or dark palette. `auto` follows the host page. Defaults to the module option. */
    appearance?: EditorAppearance
    /** Design system to read colors, radius and fonts from. Defaults to the module option. */
    theme?: EditorTheme
    /** Show the Univer ribbon, or pick its layout. */
    toolbar?: EditorToolbar
    /** Show the formula bar. Set before mount. */
    formulaBar?: boolean
    /** Show the sheet tabs footer. Set before mount. */
    sheetTabs?: boolean
    /** Enable the right-click menu. Set before mount. */
    contextMenu?: boolean
    /** Show the built-in file bar. Hide it to use only your own controls. */
    fileBar?: boolean
    /** Editor height, for example `600` or `'70vh'`. Same as `--nee-height`. */
    height?: number | string
    /** Download name without extension. Defaults to the workbook name. */
    filename?: string
    /** File types offered by the open dialog and accepted by drop. */
    accept?: string
    /** Import a dropped XLSX or CSV file. */
    dropzone?: boolean
    /** UI language. Must be one of the module's `locales`. */
    locale?: ExcelEditorLocale
    /** Refresh the palette when the page's theme classes or color scheme change. */
    watchTheme?: boolean
    /** Subset of the module's bundled features to enable in this editor. Set before mount. */
    features?: ExcelEditorFeature[]
    /** Options passed to individual Univer presets. Set before mount. */
    featureOptions?: FeatureOptions
  }>(),
  {
    toolbar: true,
    formulaBar: true,
    sheetTabs: true,
    contextMenu: true,
    fileBar: true,
    accept: '.xlsx,.csv',
    dropzone: true,
    watchTheme: true,
  },
)

type FileBarScope = {
  ready: boolean
  busy: boolean
  readonly: boolean
  filename: string
  open: () => void
  download: (format: WorkbookFileFormat) => Promise<void>
  undo: () => Promise<boolean>
  redo: () => Promise<boolean>
}

defineSlots<{
  'file-bar'?: (scope: FileBarScope) => unknown
  feedback?: (scope: { error: string; notices: WorkbookFileNotice[]; errors: RecordValidationError[] }) => unknown
  loading?: () => unknown
  dropzone?: () => unknown
}>()

const emit = defineEmits<{
  'update:modelValue': [snapshot: WorkbookSnapshot]
  'update:rows': [rows: Row[]]
  'rows-change': [change: RecordChangeEvent<Row>]
  validate: [errors: RecordValidationError[]]
  'file-notices': [notices: WorkbookFileNotice[]]
  error: [error: Error]
  ready: [api: Editor['univerAPI']]
  'selection-change': [event: SelectionChangeEvent]
  'cell-change': [event: CellChangeEvent]
  'cell-click': [event: CellPosition]
  'active-sheet-change': [event: ActiveSheetChangeEvent]
}>()

type Engine = typeof import('./engine')
type Editor = ReturnType<Engine['createEditor']>
type Workbook = ReturnType<Editor['univerAPI']['createWorkbook']>

// `setEditable(false)` alone only flips Univer's workbook flag; clearing cells with Delete and
// typing into a selected cell still go through. Viewer mode turns off the edit permission points.
function lockWorkbook(target: Workbook, readonly: boolean) {
  target.setEditable(!readonly)
  void target.getWorkbookPermission().setMode(readonly ? 'viewer' : 'editor')
}
type Records = typeof import('./records')

const config = useRuntimeConfig().public.excelEditor
const root = ref<HTMLElement>()
const container = ref<HTMLElement>()
const colorProbe = ref<HTMLElement>()
const fileInput = ref<HTMLInputElement>()
const workbook = shallowRef<Workbook>()
const busy = ref(false)
const importing = ref(false)
const dragging = ref(false)
const errorMessage = ref('')
const notices = ref<WorkbookFileNotice[]>([])
const errors = ref<RecordValidationError[]>([])
const ready = ref(false)
const mounted = ref(false)
const systemDark = ref(false)
const workbookName = ref('')

const recordsMode = computed(() => props.columns !== undefined)
const theme = computed<EditorTheme>(() => props.theme ?? config?.theme ?? 'auto')
const appearance = computed<EditorAppearance>(() => props.appearance ?? config?.appearance ?? 'auto')
// Before mount, `auto` is resolved by CSS (`.dark` ancestor or the OS preference).
const resolvedAppearance = computed(() =>
  appearance.value !== 'auto' ? appearance.value : mounted.value ? (systemDark.value ? 'dark' : 'light') : 'auto',
)
const downloadName = computed(
  () => (props.filename || workbookName.value || 'workbook').replace(/[\\/:*?"<>|]+/g, '-').trim() || 'workbook',
)
const rootStyle = computed(() =>
  props.height === undefined
    ? undefined
    : { '--nee-height': typeof props.height === 'number' ? `${props.height}px` : props.height },
)

let echoedSnapshot: WorkbookSnapshot | undefined
let lastRowsSignature: string | undefined
let lastRows: Row[] = []
let engine: Engine | undefined
let records: Records | undefined
let editor: Editor | undefined
let currentTheme: ReturnType<Engine['readTheme']> | undefined
const disposers: { dispose(): void }[] = []
let pendingUpdate: ReturnType<typeof setTimeout> | undefined
let lastSnapshot = ''
let replacing = false
let disposed = false
let revision = 0
let themeFrame = 0
let themeSignature = ''

const instance = {}

function reportError(cause: unknown) {
  const error = cause instanceof Error ? cause : new Error(String(cause))
  errorMessage.value = error.message
  emit('error', error)
}

function getSnapshot(): WorkbookSnapshot {
  if (!workbook.value) throw new Error('The editor is still loading.')
  return { version: 1, workbook: workbook.value.save(), activeSheetId: workbook.value.getActiveSheet().getSheetId() }
}

function rowsSignature(rows: readonly Row[] | undefined) {
  return JSON.stringify(rows ?? [])
}

function plainRows(rows: readonly Row[] | undefined) {
  return (toRaw(rows) ?? []).map((row) => toRaw(row)) as Row[]
}

function runValidation(rows: readonly Row[]) {
  if (!records || !props.columns) return
  errors.value = records.validateRecords(rows, props.columns)
  emit('validate', errors.value)
}

function publishRecords(snapshot: WorkbookSnapshot) {
  if (!records || !props.columns) return
  const result = records.snapshotToRecords(snapshot, props.columns, lastRows, props.rowKey)
  if (!result.added.length && !result.updated.length && !result.removed.length) return
  lastRows = result.rows
  lastRowsSignature = rowsSignature(result.rows)
  emit('update:rows', result.rows)
  emit('rows-change', { added: result.added, updated: result.updated, removed: result.removed })
  runValidation(result.rows)
}

function publishSnapshot() {
  clearTimeout(pendingUpdate)
  pendingUpdate = undefined
  if (!workbook.value || replacing) return
  const serialized = JSON.stringify(getSnapshot())
  if (serialized === lastSnapshot) return
  lastSnapshot = serialized
  const snapshot: WorkbookSnapshot = JSON.parse(serialized)
  if (recordsMode.value) {
    publishRecords(snapshot)
    return
  }
  echoedSnapshot = snapshot
  emit('update:modelValue', snapshot)
}

function replaceWorkbook(snapshot?: WorkbookSnapshot) {
  if (!editor) return
  if (
    snapshot &&
    (snapshot.version !== 1 ||
      !snapshot.workbook?.sheetOrder?.length ||
      !snapshot.workbook.sheetOrder.every((id) => snapshot.workbook.sheets?.[id]))
  ) {
    throw new Error('Invalid workbook snapshot.')
  }

  const data: Partial<IWorkbookData> = snapshot
    ? JSON.parse(JSON.stringify(snapshot.workbook))
    : { name: 'Untitled workbook' }
  const api = editor.univerAPI
  const previous = workbook.value
  const previousData = previous ? JSON.parse(JSON.stringify(previous.save())) : undefined
  clearTimeout(pendingUpdate)
  pendingUpdate = undefined
  replacing = true
  try {
    if (previous && data.id === previous.getId()) {
      api.disposeUnit(previous.getId())
      workbook.value = undefined
    }
    const next = api.createWorkbook(data)
    if (snapshot?.activeSheetId && next.getSheetBySheetId(snapshot.activeSheetId)) {
      next.setActiveSheet(snapshot.activeSheetId)
    }
    lockWorkbook(next, props.readonly)
    if (workbook.value) api.disposeUnit(workbook.value.getId())
    workbook.value = next
  } catch (error) {
    if (!workbook.value && previousData) {
      workbook.value = api.createWorkbook(previousData)
      lockWorkbook(workbook.value, props.readonly)
    }
    throw error
  } finally {
    replacing = false
  }
  workbookName.value = workbook.value?.getName() ?? ''
  lastSnapshot = JSON.stringify(getSnapshot())
  revision++
}

function loadRows(rows: readonly Row[] | undefined, publish = false) {
  if (!records || !props.columns) return
  const plain = plainRows(rows)
  replaceWorkbook(
    records.recordsToSnapshot(plain, props.columns, {
      rowKey: props.rowKey,
      sheetName: props.sheetName,
      name: props.filename ?? props.sheetName,
    }),
  )
  lastRows = plain
  lastRowsSignature = rowsSignature(plain)
  runValidation(plain)
  if (publish) emit('update:rows', plain)
}

/** Map an imported sheet onto the columns by header label or field name. */
function rowsFromImport(snapshot: WorkbookSnapshot): Row[] {
  const columns = props.columns ?? []
  const sheet = snapshot.workbook.sheets[snapshot.activeSheetId ?? snapshot.workbook.sheetOrder[0]!]
  const cells = sheet?.cellData ?? {}
  const header = cells[0] ?? {}
  const names = Object.entries(header).map(
    ([index, cell]) =>
      [
        Number(index),
        String(cell?.v ?? '')
          .trim()
          .toLowerCase(),
      ] as const,
  )
  const positions = columns.map((column) => {
    const wanted = [column.label, column.field].filter(Boolean).map((name) => name!.toLowerCase())
    return names.find(([, name]) => wanted.includes(name))?.[0]
  })
  if (positions.every((position) => position === undefined)) {
    throw new Error('The file has no header row that matches the columns.')
  }
  const rows: Row[] = []
  const lastRow = Math.max(0, ...Object.keys(cells).map(Number))
  for (let index = 1; index <= lastRow; index++) {
    const row = {} as Row
    let empty = true
    columns.forEach((column, columnIndex) => {
      const position = positions[columnIndex]
      if (position === undefined) return
      const value = records!.fromCell(column, cells[index]?.[position])
      if (value !== undefined) {
        empty = false
        ;(row as Record<string, unknown>)[column.field] = value
      }
    })
    if (!empty) rows.push(row)
  }
  return rows
}

async function refreshTheme(force = true) {
  if (!engine || !editor || !container.value || !colorProbe.value) return
  if (appearance.value === 'auto') {
    systemDark.value = engine.detectDark(root.value ?? container.value)
    await nextTick()
  }
  if (!editor || !container.value || !colorProbe.value) return
  const next = engine.readTheme(container.value, colorProbe.value)
  const cellText = engine.readCellText(colorProbe.value)
  const signature = JSON.stringify(next) + cellText
  // Repainting is expensive; skip it when the palette did not change.
  if (!force && signature === themeSignature) return
  themeSignature = signature
  currentTheme = next
  engine.setCellTextColor(editor.univer, cellText)
  editor.univerAPI.setTheme(currentTheme)
  themeOwner.current = instance
}

let keyboardEditing = false

function onInteract() {
  if (!keyboardEditing && editor && engine) {
    keyboardEditing = true
    engine.enableKeyboardEditing(editor.univer, workbook.value?.getId())
  }
  claimGlobalTheme()
}

function claimGlobalTheme() {
  if (themeOwner.current === instance || !editor || !currentTheme) return
  editor.univerAPI.setTheme(currentTheme)
  themeOwner.current = instance
}

function scheduleThemeRefresh() {
  cancelAnimationFrame(themeFrame)
  themeFrame = requestAnimationFrame(() => {
    refreshTheme(false).catch(reportError)
  })
}

function watchHostTheme() {
  if (!props.watchTheme) return
  const observer = new MutationObserver(scheduleThemeRefresh)
  const attributeFilter = ['class', 'style', 'data-theme', 'data-mode', 'data-color-mode', 'data-color-scheme']
  observer.observe(document.documentElement, { attributes: true, attributeFilter })
  observer.observe(document.body, { attributes: true, attributeFilter })
  // Classes or inline tokens set on the editor itself.
  if (root.value) observer.observe(root.value, { attributes: true, attributeFilter: ['class', 'style'] })
  const media = window.matchMedia?.('(prefers-color-scheme: dark)')
  media?.addEventListener('change', scheduleThemeRefresh)
  disposers.push({
    dispose() {
      observer.disconnect()
      media?.removeEventListener('change', scheduleThemeRefresh)
    },
  })
}

async function importFile(file: File) {
  if (import.meta.server) throw new Error('File import is available in the browser.')
  if (busy.value) throw new Error('A file operation is already in progress.')
  if (props.readonly) throw new Error('This workbook is read-only.')
  if (!ready.value) throw new Error('The editor is still loading.')

  const currentRevision = revision
  busy.value = true
  importing.value = true
  errorMessage.value = ''
  try {
    const { readWorkbookFile } = await import('./files')
    const result = await readWorkbookFile(file, {
      maxFileSize: config?.maxFileSize,
      features: props.features ?? config?.features,
    })
    if (disposed || props.readonly || currentRevision !== revision) {
      throw new Error('The workbook changed before import finished.')
    }
    if (recordsMode.value) {
      const rows = rowsFromImport(result.snapshot)
      const previous = lastRows
      loadRows(rows, true)
      emit('rows-change', { added: lastRows, updated: [], removed: previous })
    } else {
      replaceWorkbook(result.snapshot)
      echoedSnapshot = undefined
      lastSnapshot = ''
      publishSnapshot()
    }
    notices.value = result.notices
    emit('file-notices', result.notices)
    return result
  } finally {
    importing.value = false
    busy.value = false
  }
}

async function exportFile(format: WorkbookFileFormat): Promise<Blob> {
  if (import.meta.server) throw new Error('File export is available in the browser.')
  if (busy.value) throw new Error('A file operation is already in progress.')
  const currentWorkbook = workbook.value
  if (!editor || !currentWorkbook) throw new Error('The editor is still loading.')

  busy.value = true
  errorMessage.value = ''
  try {
    const files = await import('./files')
    await editor.univerAPI.getFormula().onCalculationResultApplied(10_000)
    if (currentWorkbook !== workbook.value || disposed) {
      throw new Error('The workbook changed before export finished.')
    }
    if (format === 'csv') {
      return files.writeCsvFile(currentWorkbook.getActiveSheet().getDataRange().getDisplayValues())
    }
    const result = await files.writeWorkbookFile(getSnapshot())
    // Records mode rebuilds its validation on load; that is not a lost feature.
    const reported = recordsMode.value
      ? result.notices.filter((notice) => !notice.feature.startsWith('Data validation'))
      : result.notices
    if (currentWorkbook === workbook.value && !disposed) {
      notices.value = reported
      emit('file-notices', reported)
    }
    return result.file
  } finally {
    busy.value = false
  }
}

async function download(format: WorkbookFileFormat, filename = downloadName.value) {
  const blob = await exportFile(format)
  if (disposed) return
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = `${filename}.${format}`
  link.click()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

function openFilePicker() {
  if (ready.value && !busy.value && !props.readonly) fileInput.value?.click()
}

async function openFile(event: Event) {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  input.value = ''
  if (!file) return
  try {
    await importFile(file)
  } catch (error) {
    if (!disposed) reportError(error)
  }
}

async function downloadFile(format: WorkbookFileFormat) {
  try {
    await download(format)
  } catch (error) {
    if (!disposed) reportError(error)
  }
}

async function undo() {
  return editor ? editor.univerAPI.undo() : false
}

async function redo() {
  return editor ? editor.univerAPI.redo() : false
}

// Drag and drop

const SPREADSHEET_TYPES = new Set([
  'text/csv',
  'application/vnd.ms-excel',
  'application/csv',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
])

function canDrop(event: DragEvent) {
  if (!props.dropzone || props.readonly || !ready.value || busy.value) return false
  const items = Array.from(event.dataTransfer?.items ?? [])
  return items.some((item) => item.kind === 'file' && SPREADSHEET_TYPES.has(item.type))
}

function onDragOver(event: DragEvent) {
  if (!canDrop(event)) return
  event.preventDefault()
  event.stopPropagation()
  if (event.dataTransfer) event.dataTransfer.dropEffect = 'copy'
  dragging.value = true
}

function onDragLeave(event: DragEvent) {
  if (!root.value?.contains(event.relatedTarget as Node | null)) dragging.value = false
}

async function onDrop(event: DragEvent) {
  dragging.value = false
  if (!canDrop(event)) return
  event.preventDefault()
  event.stopPropagation()
  const file = event.dataTransfer?.files?.[0]
  if (!file) return
  try {
    await importFile(file)
  } catch (error) {
    if (!disposed) reportError(error)
  }
}

// Records-mode edit guards

const STRUCTURE_COMMANDS =
  /^sheet\.command\.(?:insert-col|insert-multi-cols|remove-col|move-cols|set-col-hidden|set-selected-cols-visible|set-col-visible|insert-range-move-right|delete-range-move-left|split-text-to-columns|insert-sheet|remove-sheet|copy-sheet|set-worksheet-order|set-worksheet-hidden)/
const ROW_COMMANDS =
  /^sheet\.command\.(?:insert-row-before|insert-multi-rows-above|remove-row|move-rows|set-rows-hidden)/
const VALUE_COMMANDS =
  /set-range-values|clear-selection-(?:content|all)|auto-clear-content|paste|auto-fill|refill|copy-down|copy-right|delete-range-move-up|insert-range-move-down|move-range|toggle-cell-checkbox|text-to-number/

function readonlyColumns() {
  return new Set((props.columns ?? []).flatMap((column, index) => (column.readonly ? [index] : [])))
}

function selectedRanges(): IRange[] {
  try {
    return (
      workbook.value
        ?.getActiveSheet()
        .getSelection()
        ?.getActiveRangeList()
        .map((range) => range.getRange()) ?? []
    )
  } catch {
    return []
  }
}

function blocksRecordsCommand(id: string) {
  if (STRUCTURE_COMMANDS.test(id)) return true
  const ranges = selectedRanges()
  if (ROW_COMMANDS.test(id)) return ranges.some((range) => range.startRow <= 0)
  if (!VALUE_COMMANDS.test(id)) return false
  const locked = readonlyColumns()
  return ranges.some(
    (range) =>
      range.startRow <= 0 || [...locked].some((column) => column >= range.startColumn && column <= range.endColumn),
  )
}

function bindEvents(currentEngine: Engine) {
  if (!editor) return
  const api = editor.univerAPI
  const Event = api.Event
  disposers.push(
    api.addEvent(Event.CommandExecuted, ({ type }) => {
      // Univer's mutation commands update the workbook, including undo and redo.
      if (type !== currentEngine.CommandType.MUTATION || replacing) return
      clearTimeout(pendingUpdate)
      pendingUpdate = setTimeout(publishSnapshot, 50)
    }),
  )
  // Univer sets up the first workbook's permission points while it starts, after `createWorkbook`
  // returns, and that overwrites the lock applied there.
  disposers.push(
    api.addEvent(Event.LifeCycleChanged, ({ stage }) => {
      if (stage >= api.Enum.LifecycleStages.Rendered && workbook.value) lockWorkbook(workbook.value, props.readonly)
    }),
  )
  disposers.push(
    api.addEvent(Event.BeforeCommandExecute, (event) => {
      if (replacing || !recordsMode.value || event.type !== currentEngine.CommandType.COMMAND) return
      if (blocksRecordsCommand(event.id)) event.cancel = true
    }),
  )
  disposers.push(
    api.addEvent(Event.BeforeSheetEditStart, (event) => {
      if (!recordsMode.value) return
      if (event.row === 0 || props.columns?.[event.column]?.readonly || event.column >= (props.columns?.length ?? 0)) {
        event.cancel = true
      }
    }),
  )
  disposers.push(
    api.addEvent(Event.SelectionChanged, ({ worksheet, selections }) => {
      if (!replacing) emit('selection-change', { sheetId: worksheet.getSheetId(), ranges: selections })
    }),
  )
  disposers.push(
    api.addEvent(Event.SheetValueChanged, ({ effectedRanges }) => {
      if (replacing || !effectedRanges.length) return
      emit('cell-change', {
        sheetId: effectedRanges[0]!.getSheetId(),
        ranges: effectedRanges.map((range) => range.getRange()),
      })
    }),
  )
  disposers.push(
    api.addEvent(Event.CellClicked, ({ worksheet, row, column }) => {
      emit('cell-click', { sheetId: worksheet.getSheetId(), row, column })
    }),
  )
  disposers.push(
    api.addEvent(Event.ActiveSheetChanged, ({ activeSheet }) => {
      if (!replacing)
        emit('active-sheet-change', { sheetId: activeSheet.getSheetId(), name: activeSheet.getSheetName() })
    }),
  )
}

onMounted(async () => {
  if (import.meta.server) return
  mounted.value = true
  try {
    ;[engine, records] = await Promise.all([
      import('./engine'),
      recordsMode.value ? import('./records') : Promise.resolve(undefined),
    ])
    if (disposed || !container.value || !colorProbe.value) return
    if (appearance.value === 'auto') {
      systemDark.value = engine.detectDark(root.value ?? container.value)
      await nextTick()
      if (disposed || !container.value || !colorProbe.value) return
    }
    currentTheme = engine.readTheme(container.value, colorProbe.value)
    const cellText = engine.readCellText(colorProbe.value)
    themeSignature = JSON.stringify(currentTheme) + cellText
    editor = engine.createEditor({
      container: container.value,
      theme: currentTheme,
      locale: (props.locale ?? config?.locale ?? 'en-US').replace('-', ''),
      toolbar: props.toolbar,
      formulaBar: props.formulaBar,
      sheetTabs: props.sheetTabs,
      contextMenu: props.contextMenu,
      features: props.features,
      featureOptions: props.featureOptions,
    })
    themeOwner.current = instance
    try {
      if (recordsMode.value) loadRows(props.rows)
      else if (props.modelValue) replaceWorkbook(props.modelValue)
      else replaceWorkbook()
    } catch (error) {
      reportError(error)
      replaceWorkbook()
    }
    // Sheet services start with the first workbook.
    engine.setCellTextColor(editor.univer, cellText)
    bindEvents(engine)
    watchHostTheme()
    ready.value = true
    emit('ready', editor.univerAPI)
  } catch (error) {
    reportError(error)
  }
})

watch(
  () => props.modelValue,
  (snapshot) => {
    if (!ready.value || recordsMode.value) return
    const echo = snapshot && toRaw(snapshot) === echoedSnapshot
    echoedSnapshot = undefined
    if (echo) return
    try {
      replaceWorkbook(snapshot)
      notices.value = []
      errorMessage.value = ''
    } catch (error) {
      reportError(error)
    }
  },
)
watch(
  () => props.rows,
  (rows) => {
    if (!ready.value || !recordsMode.value || rowsSignature(rows) === lastRowsSignature) return
    try {
      loadRows(rows)
      notices.value = []
      errorMessage.value = ''
    } catch (error) {
      reportError(error)
    }
  },
  { deep: true },
)
watch(
  () => [props.columns, props.rowKey, props.sheetName] as const,
  async () => {
    if (!ready.value || !recordsMode.value) return
    records ??= await import('./records')
    try {
      loadRows(lastRows)
    } catch (error) {
      reportError(error)
    }
  },
  { deep: true },
)
watch(
  () => props.readonly,
  (readonly) => workbook.value && lockWorkbook(workbook.value, readonly),
)
watch(
  () => props.toolbar,
  (toolbar) => {
    if (!editor) return
    editor.univerAPI.setUIVisible(editor.univerAPI.Enum.BuiltInUIPart.TOOLBAR, toolbar !== false)
    if (typeof toolbar === 'string') editor.univerAPI.setRibbonType(toolbar)
  },
)
watch(() => [appearance.value, theme.value], scheduleThemeRefresh, { flush: 'post' })

onBeforeUnmount(() => {
  if (pendingUpdate) publishSnapshot()
  disposed = true
  ready.value = false
  cancelAnimationFrame(themeFrame)
  for (const disposer of disposers.splice(0)) disposer.dispose()
  editor?.univer.dispose()
  if (themeOwner.current === instance) themeOwner.current = undefined
  workbook.value = undefined
})

defineExpose({
  /** The current workbook snapshot. */
  getSnapshot,
  /** Import an XLSX or CSV file. In records mode, columns are matched by header. */
  importFile,
  /** Export the workbook as XLSX, or the active sheet as CSV. */
  exportFile,
  /** Export and save a file in the browser. */
  download,
  /** Re-read CSS tokens and repaint. Runs automatically when the page theme changes. */
  refreshTheme,
  undo,
  redo,
  /** Univer's facade API for anything the component does not wrap. */
  getUniverAPI: () => editor?.univerAPI,
  /** Univer's facade for the current workbook. */
  getWorkbook: () => workbook.value,
  /** Current rows in records mode. */
  getRows: () =>
    records && props.columns && workbook.value
      ? records.snapshotToRecords(getSnapshot(), props.columns, lastRows, props.rowKey).rows
      : [...lastRows],
  /** Replace the rows in records mode. Emits `update:rows`. */
  setRows: (rows: Row[]) => loadRows(rows, true),
  /** Validation errors from the last records-mode change. */
  getErrors: () => errors.value,
})
</script>

<template>
  <section
    ref="root"
    class="nee-editor"
    v-bind="$attrs"
    :style="rootStyle"
    data-nee-slot="root"
    :data-nee-theme="theme"
    :data-nee-appearance="resolvedAppearance"
    :data-nee-mode="recordsMode ? 'records' : 'workbook'"
    :aria-busy="!errorMessage && (!ready || busy)"
    @focusin="onInteract"
    @pointerdown.capture="onInteract"
    @dragover.capture="onDragOver"
    @dragenter.capture="onDragOver"
    @dragleave="onDragLeave"
    @drop.capture="onDrop"
  >
    <span ref="colorProbe" class="nee-theme-probe" aria-hidden="true" />
    <div
      v-if="fileBar || $slots['file-bar']"
      class="nee-file-bar"
      data-nee-slot="file-bar"
      role="group"
      aria-label="Workbook files"
    >
      <slot
        name="file-bar"
        :ready="ready"
        :busy="busy"
        :readonly="!!readonly"
        :filename="downloadName"
        :open="openFilePicker"
        :download="downloadFile"
        :undo="undo"
        :redo="redo"
      >
        <button
          v-if="!readonly"
          type="button"
          class="nee-button nee-button-primary"
          :disabled="!ready || busy"
          @click="openFilePicker"
        >
          Open file
        </button>
        <button type="button" class="nee-button" :disabled="!ready || busy" @click="downloadFile('xlsx')">
          Download XLSX
        </button>
        <button type="button" class="nee-button" :disabled="!ready || busy" @click="downloadFile('csv')">
          Download CSV
        </button>
      </slot>
      <span v-if="!ready && !errorMessage" data-nee-slot="loading" role="status">Loading spreadsheet…</span>
    </div>
    <input ref="fileInput" hidden type="file" :accept="accept" @change="openFile" />
    <slot name="feedback" :error="errorMessage" :notices="notices" :errors="errors">
      <p v-if="errorMessage" class="nee-feedback nee-error" data-nee-slot="error" role="alert">{{ errorMessage }}</p>
      <ul
        v-if="notices.length"
        class="nee-feedback"
        data-nee-slot="notices"
        aria-label="File compatibility"
        aria-live="polite"
      >
        <li v-for="notice in notices" :key="`${notice.sheet}:${notice.feature}`">
          {{ notice.sheet ? `${notice.sheet} — ` : '' }}{{ notice.feature }}
        </li>
      </ul>
      <ul
        v-if="errors.length"
        class="nee-feedback nee-warning"
        data-nee-slot="errors"
        aria-label="Validation errors"
        aria-live="polite"
      >
        <li v-for="error in errors.slice(0, 20)" :key="`${error.index}:${error.field}`">
          Row {{ error.index + 1 }} · {{ error.message }}
        </li>
        <li v-if="errors.length > 20">{{ errors.length - 20 }} more</li>
      </ul>
    </slot>
    <div class="nee-workbook-frame">
      <!-- Univer owns this element's children. -->
      <div ref="container" class="nee-workbook" data-nee-slot="workbook" :inert="importing" />
      <div v-if="!ready && !errorMessage" class="nee-loading" data-nee-slot="loading-overlay">
        <slot name="loading">
          <div class="nee-skeleton" aria-hidden="true" />
        </slot>
      </div>
    </div>
    <div v-if="dragging" class="nee-dropzone" data-nee-slot="dropzone">
      <slot name="dropzone">Drop an XLSX or CSV file to open it</slot>
    </div>
  </section>
</template>
