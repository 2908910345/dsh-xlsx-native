/**
 * dsh-xlsx-native — Client half.
 *
 * Registers one keyed `tool.call.toolview` view per workbook tool so a call
 * renders as a spreadsheet card instead of raw JSON:
 *
 * - `xlsx_read` / `xlsx_inspect` / `xlsx_calc` — a bounded table preview and
 *   the sheet/shape summary.
 * - `xlsx_edit` / `xlsx_batch` — a before → after diff with changed cells
 *   highlighted, the backup timeline, and a one-click "restore" action that
 *   runs the `/xlsx-rollback` Host command through the Client Remote channel.
 * - `xlsx_backup` — the backup list as a timeline with per-row restore.
 * - `xlsx_audit` — the audit trail as a timeline.
 *
 * The view never parses the workbook; it reads the JSON the Host tool already
 * returned, so it stays honest about what the tool reported.
 */

window.__ModuleLoader__.load({
  id: 'dsh-xlsx-native',
  factory(require) {
    const React = require('react')
    const h = React.createElement

    const COLORS = {
      text: 'var(--dsw-alias-label-primary)',
      muted: 'var(--dsw-alias-label-secondary)',
      border: 'var(--dsw-alias-border-l1)',
      surface: 'var(--dsw-alias-bg-layer-1)',
      surface2: 'var(--dsw-alias-bg-layer-2)',
      ok: 'var(--dsw-alias-state-success-primary)',
      warn: 'var(--dsw-alias-state-warn-primary)',
      bad: 'var(--dsw-alias-state-error-primary)',
      accent: 'var(--dsw-alias-brand-primary)',
    }

    function isZh() {
      try {
        return String(navigator.language || '').toLowerCase().startsWith('zh')
      } catch {
        return false
      }
    }
    const L = isZh()
      ? {
        changes: '处变更', cells: '单元格', formulas: '公式', styles: '样式', structural: '结构', rows: '行', cols: '列',
        before: '修改前', after: '修改后', noChanges: '没有实际变化的编辑', backup: '备份', restore: '回滚', restoring: '正在回滚…',
        restored: '已回滚', failed: '失败', identical: '视觉一致', differs: '视觉有差异', baseline: '基线', captured: '已保存基线',
        sheet: '工作表', range: '区域', rowsShown: '显示前 {n} 行', more: '还有 {n} 行', audit: '审计', who: '操作者', when: '时间',
        file: '文件', empty: '（空）', error: '错误', retryable: '可重试', expand: '展开原始结果',
      }
      : {
        changes: 'change(s)', cells: 'cells', formulas: 'formulas', styles: 'styles', structural: 'structural', rows: 'rows', cols: 'cols',
        before: 'before', after: 'after', noChanges: 'no changes were applied', backup: 'backup', restore: 'Restore', restoring: 'Restoring…',
        restored: 'restored', failed: 'failed', identical: 'visually identical', differs: 'visual difference', baseline: 'baseline', captured: 'baseline captured',
        sheet: 'sheet', range: 'range', rowsShown: 'first {n} rows', more: '{n} more rows', audit: 'audit', who: 'actor', when: 'when',
        file: 'file', empty: '(empty)', error: 'error', retryable: 'retryable', expand: 'Show raw result',
      }

    function textOf(content) {
      if (!Array.isArray(content)) return ''
      let out = ''
      for (const part of content) {
        if (part && part.type === 'text' && typeof part.text === 'string') out += part.text
      }
      return out
    }

    function parsePayload(props) {
      const block = props.block
      if (!block) return { payload: null, raw: '', isError: false, error: null }
      if (props.phase === 'result') {
        const raw = textOf(block.content)
        let payload = null
        try {
          payload = JSON.parse(raw)
        } catch { /* not JSON */ }
        return { payload, raw, isError: block.isError === true, error: block.error }
      }
      const argsRaw = block.argsRaw ?? block.call?.argsRaw
      return { payload: null, raw: '', isError: false, error: null, argsRaw }
    }

    function argsOf(props) {
      const block = props.block
      const raw = block?.argsRaw ?? block?.call?.argsRaw ?? ''
      try {
        return JSON.parse(raw)
      } catch {
        return {}
      }
    }

    const chipStyle = {
      display: 'inline-flex', alignItems: 'center', gap: 4, padding: '1px 8px', borderRadius: 999,
      border: `1px solid ${COLORS.border}`, background: COLORS.surface2, color: COLORS.muted,
      fontSize: 11, lineHeight: '18px', whiteSpace: 'nowrap',
    }
    const sectionTitle = { fontSize: 11, fontWeight: 600, color: COLORS.muted, margin: '8px 0 4px' }

    function Chip({ children, color, title }) {
      return h('span', { title, style: color ? { ...chipStyle, color, borderColor: color } : chipStyle }, children)
    }

    function Card({ title, summary, pathLabel, path, openFile, children }) {
      return h('div', {
        style: {
          border: `1px solid ${COLORS.border}`, borderRadius: 8, background: COLORS.surface,
          padding: '8px 10px', margin: '2px 0', color: COLORS.text, fontSize: 12,
        },
      },
        h('div', { style: { display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap' } },
          h('span', { style: { fontWeight: 600 } }, title),
          pathLabel
            ? h('button', {
              type: 'button',
              onClick: () => openFile?.(path),
              style: { background: 'none', border: 'none', padding: 0, color: COLORS.accent, cursor: 'pointer', fontSize: 12 },
              title: path,
            }, pathLabel)
            : null,
          summary,
        ),
        children,
      )
    }

    function columnIndex(letters) {
      let value = 0
      for (const character of letters) value = value * 26 + (character.charCodeAt(0) - 64)
      return value
    }

    function refAt(range, row, column) {
      const match = /^([A-Z]+)(\d+)/u.exec(String(range ?? ''))
      if (match === null) return undefined
      const startColumn = columnIndex(match[1])
      const startRow = Number(match[2])
      let col = startColumn + column
      let label = ''
      while (col > 0) {
        const remainder = (col - 1) % 26
        label = String.fromCharCode(65 + remainder) + label
        col = Math.floor((col - 1) / 26)
      }
      return `${label}${startRow + row}`
    }

    function typeAt(types, range, row, column) {
      if (types === undefined || types === null) return undefined
      if (Array.isArray(types)) return Array.isArray(types[row]) ? types[row][column] : undefined
      const ref = refAt(range, row, column)
      return ref === undefined ? undefined : types[ref]
    }

    function Table({ values, types, range }) {
      const rows = Array.isArray(values) ? values : []
      const shown = rows.slice(0, 25)
      const width = shown.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0)
      if (width === 0) return h('div', { style: { color: COLORS.muted, padding: '4px 0' } }, L.empty)
      return h('div', { style: { overflowX: 'auto', marginTop: 6 } },
        h('table', { style: { borderCollapse: 'collapse', fontSize: 11, tableLayout: 'auto' } },
          h('tbody', null,
            shown.map((row, r) => h('tr', { key: r },
              h('td', { style: { color: COLORS.muted, padding: '2px 6px', borderBottom: `1px solid ${COLORS.border}`, textAlign: 'right' } }, r + 1),
              Array.from({ length: Math.min(width, 14) }, (_, c) => h('td', {
                key: c,
                style: {
                  padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}`, whiteSpace: 'nowrap',
                  maxWidth: 320, overflow: 'hidden', textOverflow: 'ellipsis',
                  color: typeAt(types, range, r, c) === 'date' || typeAt(types, range, r, c) === 'error' ? COLORS.accent : COLORS.text,
                },
              }, formatCell(Array.isArray(row) ? row[c] : undefined))),
            )),
          ),
        ),
        rows.length > shown.length ? h('div', { style: { color: COLORS.muted, marginTop: 4, fontSize: 11 } }, L.more.replace('{n}', String(rows.length - shown.length))) : null,
      )
    }

    function formatCell(value) {
      if (value === null || value === undefined) return ''
      if (typeof value === 'object') {
        if (Array.isArray(value)) return value.join(', ')
        if (value.error) return String(value.error)
        if (value.v !== undefined) return String(value.v)
        return JSON.stringify(value)
      }
      return String(value)
    }

    function summaryChips(payload) {
      const changes = payload?.changes
      const chips = []
      if (changes && typeof changes === 'object') {
        if (changes.cells !== undefined) chips.push(Chip({ children: `${changes.cells} ${L.cells}` }))
        if (changes.formulas) chips.push(Chip({ children: `${changes.formulas} ${L.formulas}` }))
        if (changes.styles) chips.push(Chip({ children: `${changes.styles} ${L.styles}` }))
        if (changes.structural) chips.push(Chip({ children: `${changes.structural} ${L.structural}` }))
      }
      if (changes === undefined && payload?.values === undefined && payload?.sheets !== undefined) {
        chips.push(Chip({ children: `${payload.sheets.length} sheet(s)` }))
      }
      return chips
    }

    function DiffTable({ diff }) {
      if (!Array.isArray(diff) || diff.length === 0) return null
      return h('div', { style: { overflowX: 'auto', marginTop: 6 } },
        h('table', { style: { borderCollapse: 'collapse', fontSize: 11, minWidth: '100%' } },
          h('thead', null, h('tr', null,
            h('th', { style: { textAlign: 'left', color: COLORS.muted, fontWeight: 500, padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}` } }, `${L.sheet} · ${L.range}`),
            h('th', { style: { textAlign: 'left', color: COLORS.muted, fontWeight: 500, padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}` } }, L.before),
            h('th', { style: { textAlign: 'left', color: COLORS.muted, fontWeight: 500, padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}` } }, L.after),
          )),
          h('tbody', null,
            diff.slice(0, 30).map((entry, index) => h('tr', { key: index },
              h('td', { style: { padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}`, whiteSpace: 'nowrap' } }, `${entry.sheet}!${entry.ref}`),
              h('td', { style: { padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}`, background: 'rgba(220, 70, 70, 0.10)', textDecoration: 'line-through', maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' } }, formatSnapshot(entry.from)),
              h('td', { style: { padding: '2px 8px', borderBottom: `1px solid ${COLORS.border}`, background: 'rgba(60, 165, 90, 0.12)', maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' } }, formatSnapshot(entry.to)),
            )),
            diff.length > 30 ? h('tr', null, h('td', { colSpan: 3, style: { color: COLORS.muted, padding: '2px 8px' } }, `+${diff.length - 30}`)) : null,
          ),
        ),
      )
    }

    function formatSnapshot(snapshot) {
      if (snapshot === null || snapshot === undefined) return ''
      if (typeof snapshot !== 'object') return String(snapshot)
      if (snapshot.f !== undefined) return String(snapshot.f)
      return snapshot.v === null || snapshot.v === undefined ? '' : String(snapshot.v)
    }

    /** Run `xlsx-rollback` through whichever Client Remote channel is present. */
    function rollback(ctx, sessionId, path, backup) {
      const line = `/xlsx-rollback ${JSON.stringify({ path, backup })}`
      try {
        const scope = ctx.sessions?.scope?.(sessionId)
        const remote = scope?.remote ?? ctx.remote
        const execute = remote?.commands?.execute
        if (typeof execute === 'function') return execute.call(remote.commands, sessionId, line, [])
      } catch { /* fall through */ }
      return Promise.reject(new Error('the command channel is unavailable'))
    }

    function RestoreButton({ ctx, sessionId, path, backup, label }) {
      const [state, setState] = React.useState('idle')
      if (!sessionId || !backup) return null
      const onClick = async () => {
        setState('running')
        try {
          const result = await rollback(ctx, sessionId, path, backup)
          const ok = result === undefined || result?.ok !== false
          setState(ok ? 'ok' : 'error')
        } catch {
          setState('error')
        }
      }
      return h('button', {
        type: 'button',
        disabled: state === 'running',
        onClick,
        style: {
          padding: '2px 8px', borderRadius: 6, border: `1px solid ${COLORS.border}`, cursor: state === 'running' ? 'progress' : 'pointer',
          background: COLORS.surface2, color: state === 'error' ? COLORS.bad : state === 'ok' ? COLORS.ok : COLORS.text,
          fontSize: 11, lineHeight: '18px',
        },
      }, state === 'running' ? L.restoring : state === 'ok' ? L.restored : state === 'error' ? L.failed : (label ?? L.restore))
    }

    function BackupTimeline({ ctx, sessionId, path, backups }) {
      if (!Array.isArray(backups) || backups.length === 0) return null
      return h('div', null,
        h('div', { style: sectionTitle }, `${L.backup} (${backups.length})`),
        h('div', { style: { display: 'flex', flexDirection: 'column', gap: 2 } },
          backups.slice(0, 10).map((item, index) => h('div', {
            key: item.id ?? index,
            style: { display: 'flex', alignItems: 'center', gap: 8, fontSize: 11, color: COLORS.muted, padding: '2px 0' },
          },
            h('span', { style: { width: 6, height: 6, borderRadius: 999, background: index === 0 ? COLORS.accent : COLORS.border, flex: 'none' } }),
            h('span', { style: { color: COLORS.text } }, formatTime(item.createdAt)),
            h('span', null, item.id ?? ''),
            h('span', null, `${Math.round((item.bytes ?? 0) / 1024)} KB`),
            h(RestoreButton, { ctx, sessionId, path, backup: item.id }),
          )),
        ),
      )
    }

    function formatTime(value) {
      if (typeof value !== 'string') return ''
      const date = new Date(value)
      if (Number.isNaN(date.getTime())) return value
      return date.toLocaleString()
    }

    function VisualSummary({ visual }) {
      if (!visual || typeof visual !== 'object') return null
      if (visual.skipped) return h('div', { style: { ...sectionTitle, color: COLORS.warn } }, `visual: ${visual.reason}`)
      if (visual.capturedBaseline) return h('div', { style: { ...sectionTitle, color: COLORS.muted } }, L.captured)
      if (visual.identical === true) return h('div', { style: { ...sectionTitle, color: COLORS.ok } }, L.identical)
      if (visual.identical === false) {
        const percent = typeof visual.changedRatio === 'number' ? (visual.changedRatio * 100).toFixed(2) : '?'
        return h('div', { style: { ...sectionTitle, color: COLORS.warn } }, `${L.differs}: ${percent}%`)
      }
      return null
    }

    /* ---------------------------- views ---------------------------- */

    function ReadView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const args = argsOf(props)
      const path = args.path ?? payload?.file?.path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const filePath = payload.file?.path ?? path
      return h(Card, {
        title: 'Excel · read',
        pathLabel: pathLabelOf(filePath),
        path: filePath,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          payload.sheet ? Chip({ children: payload.sheet }) : null,
          payload.range ? Chip({ children: payload.range }) : null,
          payload.values ? Chip({ children: `${payload.values.length}×${maxWidthOf(payload.values)}` }) : null,
          payload.converted ? Chip({ children: `converted from .${payload.sourceFormat ?? 'xls'}`, color: COLORS.warn }) : null,
        ),
      }, h(Table, { values: payload.values, types: payload.types, range: payload.range }))
    }

    function InspectView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const args = argsOf(props)
      const path = payload?.file?.path ?? args.path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const sheets = Array.isArray(payload.sheets) ? payload.sheets : []
      return h(Card, {
        title: 'Excel · inspect',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: `${sheets.length} sheet(s)` }),
          payload.features?.tables ? Chip({ children: `${payload.features.tables} table(s)` }) : null,
          payload.features?.charts ? Chip({ children: `${payload.features.charts} chart(s)` }) : null,
          payload.converted ? Chip({ children: `converted from .${payload.sourceFormat ?? 'xls'}`, color: COLORS.warn }) : null,
        ),
      },
        sheets.length > 0 && h('div', { style: { display: 'flex', flexDirection: 'column', gap: 2, marginTop: 6 } },
          sheets.slice(0, 20).map((sheet, index) => h('div', { key: sheet.name ?? index, style: { display: 'flex', gap: 8, fontSize: 11, color: COLORS.muted } },
            h('span', { style: { color: COLORS.text, minWidth: 100 } }, sheet.name),
            h('span', null, sheet.usedRange ?? sheet.range ?? ''),
            h('span', null, sheet.visibility && sheet.visibility !== 'visible' ? sheet.visibility : ''),
            h('span', null, sheet.tables ? `${sheet.tables} table(s)` : ''),
          )),
        ))
    }

    function EditView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const args = argsOf(props)
      const path = payload?.path ?? args.path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const dry = payload.dryRun === true
      const unchanged = payload.unchanged === true
      return h(Card, {
        title: dry ? 'Excel · dry run' : 'Excel · edit',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          ...summaryChips(payload),
          payload.convertedFrom ? Chip({ children: `from .${payload.sourceFormat ?? 'xls'}`, color: COLORS.warn }) : null,
          dry ? Chip({ children: 'dry run', color: COLORS.warn }) : null,
          unchanged ? Chip({ children: L.noChanges }) : null,
          payload.backup ? Chip({ children: L.backup }) : null,
        ),
      },
        unchanged ? null : h(DiffTable, { diff: payload.diff }),
        payload.preview && Array.isArray(payload.preview.sheets)
          ? payload.preview.sheets.slice(0, 2).map((sheet, index) => h('div', { key: index },
            h('div', { style: sectionTitle }, `${sheet.sheet} · ${sheet.range}`),
            h(Table, { values: sheet.values, types: sheet.types, range: sheet.range }),
          ))
          : null,
        h(VisualSummary, { visual: payload.visual }),
        Array.isArray(payload.backups) && payload.backups.length > 0
          ? h(BackupTimeline, { ctx: props._ctx, sessionId: props._sessionId, path: payload.path ?? path, backups: payload.backups })
          : payload.backup
            ? h('div', { style: { marginTop: 6, display: 'flex', alignItems: 'center', gap: 8 } },
              h('span', { style: { fontSize: 11, color: COLORS.muted } }, `${L.backup}: ${basenameOf(payload.backup)}`),
              h(RestoreButton, { ctx: props._ctx, sessionId: props._sessionId, path: payload.path ?? path, backup: basenameOf(payload.backup) }),
            )
            : null,
      )
    }

    function BackupView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const args = argsOf(props)
      const path = payload?.file ?? args.path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      return h(Card, {
        title: 'Excel · backups',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: Chip({ children: `${Array.isArray(payload.backups) ? payload.backups.length : 0} ${L.backup}` }),
      }, h(BackupTimeline, { ctx: props._ctx, sessionId: props._sessionId, path, backups: payload.backups }))
    }

    function AuditView(props) {
      const { payload, raw, isError } = parsePayload(props)
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, props })
      const entries = Array.isArray(payload.entries) ? payload.entries : []
      return h(Card, {
        title: 'Excel · audit',
        summary: Chip({ children: `${entries.length}/${payload.total ?? entries.length}` }),
      },
        h('div', { style: { display: 'flex', flexDirection: 'column', gap: 3, marginTop: 6 } },
          entries.slice(0, 20).map((entry, index) => h('div', { key: index, style: { display: 'flex', gap: 8, fontSize: 11, color: COLORS.muted, flexWrap: 'wrap' } },
            h('span', { style: { color: COLORS.text } }, formatTime(entry.ts)),
            h('span', null, entry.tool ?? ''),
            h('span', { style: { maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' } }, entry.path ?? ''),
            h('span', null, entry.changes?.cells !== undefined ? `${entry.changes.cells} ${L.cells}` : ''),
            h('span', null, entry.actor?.sessionId ? `session ${String(entry.actor.sessionId).slice(0, 12)}` : ''),
          )),
        ),
      )
    }

    function VisualView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.file?.path ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const cmp = payload.comparison
      return h(Card, {
        title: 'Excel · visual',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: payload.action ?? 'compare' }),
          payload.view?.sheet ? Chip({ children: payload.view.sheet }) : null,
          cmp ? Chip({ children: cmp.identical ? L.identical : `${(cmp.changedRatio * 100).toFixed(2)}%`, color: cmp.identical ? COLORS.ok : COLORS.warn }) : null,
        ),
      }, h(VisualSummary, { visual: cmp ? { identical: cmp.identical, changedRatio: cmp.changedRatio } : undefined }))
    }

    function ConvertView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.output ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      return h(Card, {
        title: 'Excel · convert',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: `${Math.round((payload.bytes ?? 0) / 1024)} KB` }),
          payload.overwrite ? Chip({ children: 'replaced', color: COLORS.warn }) : null,
        ),
      }, h('div', { style: { fontSize: 11, color: COLORS.muted, marginTop: 4 } }, payload.source ?? ''))
    }

    function CalcView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.file?.path ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const mismatch = Array.isArray(payload.mismatch) ? payload.mismatch : []
      return h(Card, {
        title: 'Excel · calc',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: `${payload.checked ?? 0} checked` }),
          Chip({ children: `${mismatch.length} mismatch`, color: mismatch.length > 0 ? COLORS.bad : COLORS.ok }),
          payload.unsupportedCount ? Chip({ children: `${payload.unsupportedCount} unsupported`, color: COLORS.warn }) : null,
        ),
      },
        mismatch.length > 0 && h('div', { style: { display: 'flex', flexDirection: 'column', gap: 2, marginTop: 6 } },
          mismatch.slice(0, 12).map((entry, index) => h('div', { key: index, style: { display: 'flex', gap: 8, fontSize: 11, color: COLORS.muted, flexWrap: 'wrap' } },
            h('span', { style: { color: COLORS.bad } }, `${entry.sheet}!${entry.ref}`),
            h('span', null, String(entry.formula ?? '')),
            h('span', null, `cached ${formatCell(entry.cached)}`),
            h('span', { style: { color: COLORS.ok } }, `computed ${formatCell(entry.computed)}`),
          )),
        ))
    }

    function BatchView(props) {
      const { payload, raw, isError } = parsePayload(props)
      if (!payload || isError || payload.error !== undefined) return h(ErrorOrRaw, { payload, raw, props })
      const results = Array.isArray(payload.results) ? payload.results : []
      return h(Card, {
        title: 'Excel · batch',
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: `${payload.summary?.succeeded ?? 0}/${payload.summary?.total ?? results.length}` }),
          (payload.summary?.failed ?? 0) > 0 ? Chip({ children: `${payload.summary.failed} failed`, color: COLORS.bad }) : null,
          payload.dryRun ? Chip({ children: 'dry run', color: COLORS.warn }) : null,
        ),
      },
        h('div', { style: { display: 'flex', flexDirection: 'column', gap: 3, marginTop: 6 } },
          results.slice(0, 20).map((item, index) => h('div', { key: index, style: { display: 'flex', gap: 8, fontSize: 11, color: COLORS.muted, flexWrap: 'wrap' } },
            h('span', { style: { width: 6, height: 6, borderRadius: 999, marginTop: 6, background: item.ok ? COLORS.ok : COLORS.bad, flex: 'none' } }),
            h('span', { style: { color: COLORS.text, maxWidth: 280, overflow: 'hidden', textOverflow: 'ellipsis' } }, basenameOf(item.path)),
            h('span', null, item.ok ? `${item.result?.changes?.cells ?? 0} ${L.cells}` : (item.error?.code ?? '')),
            !item.ok && item.error?.message ? h('span', { style: { color: COLORS.bad } }, item.error.message) : null,
          )),
        ),
      )
    }

    function JobView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.path ?? payload?.file?.path ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const status = payload.status ?? 'done'
      return h(Card, {
        title: 'Excel · job',
        pathLabel: path ? pathLabelOf(path) : null,
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: status, color: status === 'running' ? COLORS.warn : COLORS.ok }),
          payload.job_id ? Chip({ children: String(payload.job_id) }) : null,
          payload.changes?.cells !== undefined ? Chip({ children: `${payload.changes.cells} ${L.cells}` }) : null,
          payload.idempotentReplay ? Chip({ children: 'replay', color: COLORS.muted }) : null,
        ),
      }, payload.note ? h('div', { style: { marginTop: 6, fontSize: 11, color: COLORS.muted } }, payload.note) : null)
    }

    function ExportView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.output ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      return h(Card, {
        title: 'Excel · export',
        pathLabel: pathLabelOf(path),
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: String(payload.format ?? 'pdf').toUpperCase() }),
          Chip({ children: `${Math.round((payload.bytes ?? 0) / 1024)} KB` }),
          payload.overwrite ? Chip({ children: 'replaced', color: COLORS.warn }) : null,
          payload.missingFonts?.length ? Chip({ children: `${payload.missingFonts.length} missing font(s)`, color: COLORS.warn }) : null,
        ),
      }, h('div', { style: { fontSize: 11, color: COLORS.muted, marginTop: 4 } }, payload.source ?? ''))
    }

    function ProfileView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.file?.path ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      const sheets = Array.isArray(payload.sheets) ? payload.sheets : []
      const issueCount = sheets.reduce((total, sheet) => total + (Array.isArray(sheet.issues) ? sheet.issues.length : 0), 0)
      const candidateCount = sheets.reduce((total, sheet) => total + (Array.isArray(sheet.candidates) ? sheet.candidates.length : 0), 0)
      return h(Card, {
        title: 'Excel · profile',
        pathLabel: path ? pathLabelOf(path) : null,
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: `${sheets.length} sheet(s)` }),
          Chip({ children: `${candidateCount} candidate(s)` }),
          issueCount > 0 ? Chip({ children: `${issueCount} data issue(s)`, color: COLORS.warn }) : null,
        ),
      }, h('div', { style: { display: 'flex', flexDirection: 'column', gap: 3, marginTop: 6 } },
        sheets.slice(0, 6).map(sheet => h('div', { key: sheet.name, style: { display: 'flex', gap: 8, fontSize: 11, color: COLORS.muted, flexWrap: 'wrap' } },
          h('span', { style: { color: COLORS.text, fontWeight: 600 } }, sheet.name),
          h('span', null, sheet.primary ? `${sheet.primary.range} · header row ${sheet.primary.headerRow} · ${sheet.primary.confidence}` : 'no table candidate'),
          Array.isArray(sheet.issues) && sheet.issues.length > 0 ? h('span', { style: { color: COLORS.warn } }, `${sheet.issues.length} issue(s)`) : null,
        )),
      ))
    }

    function AnalyzeView(props) {
      const { payload, raw, isError } = parsePayload(props)
      const path = payload?.file?.path ?? argsOf(props).path
      if (!payload || isError || payload.ok === false) return h(ErrorOrRaw, { payload, raw, path, props })
      if (payload.mode === 'delivery' && payload.delivery) {
        const delivery = payload.delivery
        const summary = delivery.summary ?? {}
        const status = delivery.status ?? 'warn'
        const color = status === 'pass' ? COLORS.ok : status === 'block' ? COLORS.bad : COLORS.warn
        return h(Card, {
          title: 'Excel · delivery check',
          pathLabel: path ? pathLabelOf(path) : null,
          path,
          openFile: props.openFile,
          summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
            Chip({ children: status, color }),
            Chip({ children: `${summary.block ?? 0} blocking` }),
            Chip({ children: `${summary.warn ?? 0} warning(s)` }),
            (summary.notChecked ?? 0) > 0 ? Chip({ children: `${summary.notChecked} not checked`, color: COLORS.warn }) : null,
          ),
        }, Array.isArray(delivery.notChecked) && delivery.notChecked.length > 0
          ? h('div', { style: { marginTop: 6, fontSize: 11, color: COLORS.warn } }, delivery.notChecked.join(' · '))
          : null)
      }
      const summary = payload.summary ?? {}
      return h(Card, {
        title: 'Excel · analyze',
        pathLabel: path ? pathLabelOf(path) : null,
        path,
        openFile: props.openFile,
        summary: h('span', { style: { display: 'inline-flex', gap: 4, flexWrap: 'wrap' } },
          Chip({ children: `${summary.formulaCells ?? 0} formula(s)` }),
          (summary.formulaConstants ?? 0) > 0 ? Chip({ children: `${summary.formulaConstants} constant formula(s)`, color: COLORS.warn }) : null,
          (summary.hardcodedOverrides ?? 0) > 0 ? Chip({ children: `${summary.hardcodedOverrides} override(s)`, color: COLORS.warn }) : null,
          (summary.layoutIssues ?? 0) > 0 ? Chip({ children: `${summary.layoutIssues} layout issue(s)`, color: COLORS.warn }) : null,
          summary.printPages !== undefined ? Chip({ children: `${summary.printPages} page(s)` }) : null,
        ),
      }, Array.isArray(summary.unsupportedFunctions) && summary.unsupportedFunctions.length > 0
        ? h('div', { style: { marginTop: 6, fontSize: 11, color: COLORS.warn } },
          `unsupported: ${summary.unsupportedFunctions.join(', ')}`)
        : null)
    }

    function ErrorOrRaw({ payload, raw, path, props }) {
      const error = payload?.error
      return h(Card, {
        title: 'Excel',
        pathLabel: path ? pathLabelOf(path) : null,
        path,
        openFile: props?.openFile,
        summary: error ? Chip({ children: error.code, color: COLORS.bad }) : null,
      },
        error ? h('div', { style: { marginTop: 6, color: COLORS.bad, fontSize: 12 } }, error.message ?? '') : null,
        error?.hint ? h('div', { style: { marginTop: 2, color: COLORS.muted, fontSize: 11 } }, error.hint) : null,
        error?.retryable ? h('div', { style: { marginTop: 2, color: COLORS.warn, fontSize: 11 } }, L.retryable) : null,
        raw ? h('details', { style: { marginTop: 6 } },
          h('summary', { style: { cursor: 'pointer', color: COLORS.muted, fontSize: 11 } }, L.expand),
          h('pre', { style: { maxHeight: 240, overflow: 'auto', fontSize: 10, whiteSpace: 'pre-wrap', wordBreak: 'break-word' } }, raw),
        ) : null,
      )
    }

    function pathLabelOf(path) {
      if (typeof path !== 'string' || path === '') return null
      return basenameOf(path)
    }

    function basenameOf(path) {
      if (typeof path !== 'string') return ''
      const parts = path.split(/[\\/]/u)
      return parts[parts.length - 1] || path
    }

    function maxWidthOf(values) {
      return values.reduce((max, row) => Math.max(max, Array.isArray(row) ? row.length : 0), 0)
    }

    /* --------------------------- plugin ---------------------------- */

    const VIEWS = {
      xlsx_read: ReadView,
      xlsx_inspect: InspectView,
      xlsx_calc: CalcView,
      xlsx_edit: EditView,
      xlsx_create: EditView,
      xlsx_batch: BatchView,
      xlsx_backup: BackupView,
      xlsx_audit: AuditView,
      xlsx_visual: VisualView,
      xlsx_convert: ConvertView,
      xlsx_job: JobView,
      xlsx_export: ExportView,
      xlsx_analyze: AnalyzeView,
      xlsx_profile: ProfileView,
    }

    return {
      inject: ['slots', 'sessions'],
      apply(ctx) {
        ctx.slots.inject('tool.call.toolview', function* () {
          for (const [key, View] of Object.entries(VIEWS)) {
            yield ctx.slots.register({ name: 'tool.call.toolview', key }, props =>
              h(View, { ...props, _ctx: ctx, _sessionId: props.sessionId }))
          }
        })
      },
    }
  },
})
