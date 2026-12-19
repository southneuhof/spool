import { defineComponent, h, onScopeDispose, readonly, ref, shallowRef, toValue, type MaybeRefOrGetter, type PropType } from 'vue'
import { preparePrint, runPrint, type ExportStyles, type PageOrientation, type PreparedPrint } from '../print'
import { downloadXlsx, exportCellText, exportSheetName, serializeXlsxValue, type ExportCell, type ExportFieldsDocument, type ExportTableDocument, type XlsxValue } from '../xlsx'

function cellMetadata(cell: ExportCell, xlsxMetadata: boolean) {
  return {
    class: cell.class,
    style: { textAlign: cell.align },
    ...(xlsxMetadata ? { 'data-xlsx-value': cell.value === undefined ? undefined : serializeXlsxValue(cell.value), 'data-xlsx-format': cell.numberFormat, 'data-xlsx-link': cell.hyperlink } : {}),
  }
}

export const ExportTable = defineComponent({
  name: 'ExportTable',
  props: { document: { type: Object as PropType<ExportTableDocument>, required: true }, xlsxMetadata: { type: Boolean, default: true } },
  setup: (props, { slots }) => () => h('table', { 'data-xlsx-sheet': exportSheetName(props.document) }, [
    props.document.title ? h('caption', props.document.title) : null,
    h('thead', [h('tr', props.document.columns.map(column => h('th', { scope: 'col', key: column.id, class: column.class }, column.label)))]),
    h('tbody', props.document.rows.map((row, index) => h('tr', { key: row.id ?? index }, props.document.columns.map(column => {
      const cell = row.cells[column.id] ?? { value: null }
      return h('td', { key: column.id, ...cellMetadata(cell, props.xlsxMetadata) }, slots.cell?.({ row, column, cell, index }) ?? exportCellText(cell))
    })))),
  ]),
})

export const ExportFields = defineComponent({
  name: 'ExportFields',
  props: { document: { type: Object as PropType<ExportFieldsDocument>, required: true }, xlsxMetadata: { type: Boolean, default: true } },
  setup: (props, { slots }) => () => h('table', { 'data-xlsx-sheet': exportSheetName(props.document) }, [
    props.document.title ? h('caption', props.document.title) : null,
    h('tbody', props.document.fields.map((field, index) => h('tr', { key: field.id }, [
      h('th', { scope: 'row' }, field.label),
      h('td', cellMetadata(field, props.xlsxMetadata), slots.value?.({ field, index }) ?? exportCellText(field)),
    ]))),
  ]),
})

export interface UsePrintOptions {
  target: MaybeRefOrGetter<HTMLElement | null | undefined>
  styles?: ExportStyles | undefined
  title?: string | undefined
  orientation?: PageOrientation | undefined
}

export function usePrint(options: UsePrintOptions) {
  const state = ref<'idle' | 'preparing' | 'ready' | 'printing' | 'error'>('idle')
  const error = shallowRef<unknown>(null)
  let current: PreparedPrint | undefined
  let controller: AbortController | undefined
  function dispose() { controller?.abort(); current?.dispose(); current = undefined; state.value = 'idle' }
  async function prepare() {
    dispose()
    const active = (controller = new AbortController())
    state.value = 'preparing'
    error.value = null
    try {
      const target = toValue(options.target)
      if (!target) throw new Error('The export target is not mounted.')
      const result = await preparePrint({ target, signal: active.signal, orientation: options.orientation, styles: options.styles, title: options.title })
      if (active.signal.aborted) { result.dispose(); active.signal.throwIfAborted() }
      current = result
      state.value = 'ready'
      return result
    } catch (cause) { if (!active.signal.aborted) { error.value = cause; state.value = 'error' }; throw cause }
  }
  async function print() {
    const prepared = await prepare()
    state.value = 'printing'
    try { runPrint(prepared, dispose) } catch (cause) { error.value = cause; state.value = 'error'; throw cause }
  }
  onScopeDispose(dispose)
  return { state, error, prepare, print, dispose }
}

export const PrintHeader = defineComponent({
  name: 'PrintHeader',
  props: { repeat: { type: String as PropType<'once' | 'every-page'>, default: 'once' } },
  setup: (props, { slots }) => () => h('header', { 'data-print-header': props.repeat }, slots.default?.()),
})
export const PrintFooter = defineComponent({
  name: 'PrintFooter',
  props: { repeat: { type: String as PropType<'every-page'>, default: 'every-page' } },
  setup: (props, { slots }) => () => h('footer', { 'data-print-footer': props.repeat }, slots.default?.()),
})
export const PrintPageBreak = defineComponent({
  name: 'PrintPageBreak',
  setup: () => () => h('div', { 'data-print-break': '', 'aria-hidden': 'true', style: { height: '0', breakBefore: 'page' } }),
})
export const PrintKeepTogether = defineComponent({
  name: 'PrintKeepTogether',
  setup: (_, { slots }) => () => h('section', { 'data-print-keep': '', style: { breakInside: 'avoid' } }, slots.default?.()),
})

export const XlsxSheet = defineComponent({
  name: 'XlsxSheet', inheritAttrs: false,
  props: { name: { type: String, required: true }, frozenRows: { type: Number, default: 0 }, frozenColumns: { type: Number, default: 0 } },
  setup: (props, { slots, attrs }) => () => h('section', { ...attrs, 'data-xlsx-sheet': props.name, 'data-xlsx-frozen-rows': props.frozenRows, 'data-xlsx-frozen-columns': props.frozenColumns }, slots.default?.()),
})
export const XlsxCell = defineComponent({
  name: 'XlsxCell', inheritAttrs: false,
  props: { value: { type: [String, Number, Boolean, Date, Object] as PropType<XlsxValue>, default: undefined }, numberFormat: String, header: Boolean },
  setup: (props, { slots, attrs }) => () => h(props.header ? 'th' : 'td', { ...attrs, ...(props.value !== undefined ? { 'data-xlsx-value': serializeXlsxValue(props.value) } : {}), ...(props.numberFormat ? { 'data-xlsx-format': props.numberFormat } : {}) }, slots.default?.() ?? exportCellText({ value: props.value ?? null })),
})
export const XlsxColumn = defineComponent({
  name: 'XlsxColumn', inheritAttrs: false,
  props: { width: Number, minWidth: Number, maxWidth: Number, numberFormat: String },
  setup: (props, { attrs }) => () => h('col', { ...attrs, 'data-xlsx-width': props.width, 'data-xlsx-min-width': props.minWidth, 'data-xlsx-max-width': props.maxWidth, 'data-xlsx-format': props.numberFormat }),
})
export const XlsxTable = defineComponent({
  name: 'XlsxTable', inheritAttrs: false,
  props: { name: String, filters: { type: Boolean, default: true } },
  setup: (props, { attrs, slots }) => () => h('table', { ...attrs, 'data-xlsx-table': props.name, 'data-xlsx-filters': String(props.filters) }, slots.default?.()),
})

export interface UseXlsxOptions {
  target: MaybeRefOrGetter<HTMLElement | null | undefined>
  filename?: MaybeRefOrGetter<string> | undefined
  styles?: ExportStyles | undefined
  orientation?: PageOrientation | undefined
}

export function useXlsx(options: UseXlsxOptions) {
  const pending = ref(false)
  const error = ref<Error | null>(null)
  let operation: Promise<void> | undefined
  let controller: AbortController | undefined
  onScopeDispose(() => controller?.abort())
  const download = (): Promise<void> => {
    if (operation) return operation
    const target = toValue(options.target)
    if (!target) { error.value = new Error('The XLSX export target is not mounted.'); return Promise.reject(error.value) }
    pending.value = true
    error.value = null
    controller = new AbortController()
    operation = downloadXlsx(target, { signal: controller.signal, orientation: options.orientation, filename: options.filename ? toValue(options.filename) : undefined, styles: options.styles })
      .catch((cause: unknown) => { const failure = cause instanceof Error ? cause : new Error(String(cause)); error.value = failure; throw failure })
      .finally(() => { pending.value = false; operation = undefined })
    return operation
  }
  return { download, pending: readonly(pending), error: readonly(error) }
}
