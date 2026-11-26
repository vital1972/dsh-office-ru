/**
 * Browser half: the "Office" section in Settings. It reads the plugin's own
 * Loader entry through `remote.settings.describe()` and writes with
 * `remote.settings.mutate()`; every field is volatile and each change saves
 * itself. The live status (installed apps, open documents) comes from the
 * host route in ../index.ts.
 */
import * as React from 'react'
import { DEFAULTS, ENTRY_ID, resolveConfig, type Settings } from '../settings.js'
import { ACCENT, ACCENT_INK, AccentPicker, installAccent } from './accent.js'
import { registerNavIcon } from './nav-icon.js'

const STATUS_ROUTE = '/api/dsh-office/status'

type RemoteResult<T> = { ok: true; value: T } | { ok: false; error: { code?: string; message: string } }
interface NamespaceView { ns: string; value: unknown; revision: number }

interface ClientContext {
  effect(execute: () => (() => void) | void, label?: string): void
  slots: {
    inject(name: string, register: () => unknown): void
    register(meta: Record<string, unknown>, render: (props: unknown) => unknown): unknown
  }
  remote: {
    $on?(event: string, listener: (...args: unknown[]) => void): () => void
    settings: {
      describe(): Promise<RemoteResult<{ writable: boolean; namespaces: NamespaceView[] }>>
      mutate(ns: string, ops: { op: 'set' | 'unset'; path: string[]; value?: unknown }[], expectedRevision?: number): Promise<RemoteResult<unknown>>
    }
  }
}

interface AppStatus { app: 'word' | 'excel' | 'ppt'; suite?: string; installed: boolean; running: boolean; version?: string; error?: string; documents: Array<{ name: string; path: string | null; saved: boolean }> }
interface Status { ok: boolean; error?: string; apps?: AppStatus[] }

const APP_NAMES = { word: 'Word', excel: 'Excel', ppt: 'PowerPoint' } as const
const WPS_NAMES = { word: 'WPS Writer', excel: 'WPS Spreadsheets', ppt: 'WPS Presentation' } as const
const SUITES = [['auto', 'Авто'], ['office', 'Microsoft Office'], ['wps', 'WPS Office']] as const
const WIDTHS = [800, 1100, 1400, 1800]

const h = React.createElement

const S: Record<string, React.CSSProperties> = {
  page: { display: 'grid', gap: 20, maxWidth: 880, paddingBottom: 32, color: 'var(--dsw-alias-label-primary, inherit)' },
  title: { margin: 0, fontSize: 20, fontWeight: 600 },
  subtitle: { margin: '6px 0 0', fontSize: 13, lineHeight: 1.6, color: 'var(--dsw-alias-label-secondary, #666)' },
  card: { display: 'grid', gap: 14, padding: 16, borderRadius: 'var(--dsw-radius-lg, 12px)', border: '1px solid var(--dsw-alias-border-l2, rgba(127,127,127,.25))' },
  cardTitle: { margin: 0, fontSize: 15, fontWeight: 600 },
  hint: { margin: 0, fontSize: 12, lineHeight: 1.55, color: 'var(--dsw-alias-label-tertiary, #888)' },
  toggleRow: { display: 'flex', gap: 12, alignItems: 'flex-start', justifyContent: 'space-between' },
  toggleText: { display: 'grid', gap: 4, fontSize: 13, fontWeight: 500 },
  error: { fontSize: 12, color: 'var(--dsw-alias-state-error-primary, #d33)' },
  ok: { fontSize: 12, color: 'var(--dsw-alias-state-success-primary, #2a2)' },
  statusLine: { display: 'flex', gap: 8, alignItems: 'baseline', fontSize: 13 },
  dot: { width: 8, height: 8, borderRadius: 4, flex: '0 0 auto', alignSelf: 'center' },
  chips: { display: 'flex', gap: 8, flexWrap: 'wrap' },
  secondary: { padding: '6px 12px', fontSize: 12, borderRadius: 'var(--dsw-radius-md, 8px)', border: '1px solid var(--dsw-alias-border-l2, rgba(127,127,127,.3))', background: 'transparent', color: 'inherit', cursor: 'pointer' },
}

function Switch({ checked, disabled, label, onChange }: { checked: boolean; disabled: boolean; label: string; onChange(value: boolean): void }) {
  return h('button', {
    type: 'button', role: 'switch', 'aria-checked': checked, 'aria-label': label, disabled,
    onClick: () => onChange(!checked),
    style: {
      flex: '0 0 auto', width: 40, height: 22, borderRadius: 11, border: 'none', padding: 2, cursor: disabled ? 'default' : 'pointer',
      background: checked ? ACCENT : 'var(--dsw-alias-border-l3, rgba(127,127,127,.35))', opacity: disabled ? 0.5 : 1, transition: 'background .15s',
    },
  }, h('span', { style: { display: 'block', width: 18, height: 18, borderRadius: 9, background: checked ? ACCENT_INK : '#fff', transform: checked ? 'translateX(18px)' : 'none', transition: 'transform .15s' } }))
}

function OfficeSection({ ctx }: { ctx: ClientContext }) {
  const [loaded, setLoaded] = React.useState(false)
  const [writable, setWritable] = React.useState(false)
  const [view, setView] = React.useState<NamespaceView | undefined>(undefined)
  const [settings, setSettings] = React.useState<Settings>(DEFAULTS)
  const [message, setMessage] = React.useState<{ kind: 'ok' | 'error'; text: string } | null>(null)
  const [status, setStatus] = React.useState<Status | null>(null)
  const [checking, setChecking] = React.useState(false)

  const load = React.useCallback(async () => {
    try {
      const result = await ctx.remote.settings.describe()
      if (!result.ok) throw new Error(result.error.message)
      const found = result.value.namespaces.find(item => item.ns === ENTRY_ID)
      setWritable(result.value.writable)
      setView(found)
      setSettings(resolveConfig(found?.value))
    } catch (error) {
      setMessage({ kind: 'error', text: `Не удалось прочитать настройки: ${(error as Error).message}` })
    } finally {
      setLoaded(true)
    }
  }, [ctx])

  const refreshStatus = React.useCallback(async () => {
    setChecking(true)
    try {
      const response = await fetch(STATUS_ROUTE, { credentials: 'same-origin' })
      setStatus(await response.json() as Status)
    } catch {
      setStatus({ ok: false, error: 'Нет связи с плагином' })
    } finally {
      setChecking(false)
    }
  }, [])

  React.useEffect(() => {
    void load()
    void refreshStatus()
    return ctx.remote.$on?.('settings/document-updated', (ns: unknown) => { if (ns === ENTRY_ID) void load() }) ?? undefined
  }, [ctx, load, refreshStatus])

  const disabled = !writable || view === undefined

  // Each change saves itself: there is no Save button to forget.
  const change = async <K extends keyof Settings>(key: K, value: Settings[K]) => {
    if (view === undefined) return
    setSettings(previous => ({ ...previous, [key]: value }))
    try {
      const result = await ctx.remote.settings.mutate(ENTRY_ID, [{ op: 'set', path: [key], value }], view.revision)
      if (!result.ok) throw new Error(result.error.message)
      setMessage({ kind: 'ok', text: 'Сохранено, применится при следующем вызове' })
    } catch (error) {
      setMessage({ kind: 'error', text: `Не удалось сохранить: ${(error as Error).message}` })
    }
    await load()
  }

  if (!loaded) return h('div', { style: S.page }, 'Загрузка…')

  return h('div', { style: S.page },
    h('div', null,
      h('h2', { style: S.title }, 'Office'),
      h('p', { style: S.subtitle }, 'ИИ правит документ прямо в открытых Word, Excel или PowerPoint на этом компьютере: изменения сразу видны в окне, и вы можете редактировать одновременно. Окно не обязано быть на переднем плане. Файл записывается только при сохранении.'),
    ),
    view === undefined ? h('div', { style: S.error }, 'Настройки этого плагина не найдены (возможно, плагин не включён).') : null,
    view !== undefined && !writable ? h('div', { style: S.error }, 'Настройки доступны только для чтения.') : null,

    h('section', { style: S.card },
      h('div', { style: { display: 'flex', justifyContent: 'space-between', alignItems: 'center' } },
        h('h3', { style: S.cardTitle }, 'Состояние приложений'),
        h('button', { type: 'button', style: S.secondary, disabled: checking, onClick: () => { void refreshStatus() } }, checking ? 'Проверка…' : 'Проверить снова'),
      ),
      status === null ? h('p', { style: S.hint }, 'Проверка…')
        : !status.ok ? h('div', { style: S.error }, `Служба управления недоступна: ${status.error ?? ''}`)
        : (status.apps ?? []).map(app => h('div', { key: `${app.suite ?? 'office'}-${app.app}`, style: S.statusLine },
          h('span', { style: { ...S.dot, background: !app.installed ? '#999' : app.running ? '#2a2' : ACCENT } }),
          h('span', { style: { minWidth: 86, fontWeight: 500 } }, (app.suite === 'wps' ? WPS_NAMES : APP_NAMES)[app.app]),
          h('span', { style: { ...S.hint, fontSize: 13 } },
            !app.installed ? 'не установлено'
              : !app.running ? 'установлено, не запущено (запустится по необходимости)'
              : app.documents.length === 0 ? 'запущено, документы не открыты'
              : `запущено: ${app.documents.map(doc => doc.name + (doc.saved ? '' : ' (не сохранён)')).join(', ')}`),
        )),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Офисный пакет', h('span', { style: { ...S.hint, fontWeight: 400 } }, '«Авто»: если установлен Microsoft Office — открывать в нём, иначе в WPS. Уже открытый документ всегда правится в той программе, где он открыт. В WPS Writer формулы — редактируемые родные формулы; WPS Presentation не умеет вставлять формулы: там формула — векторная картинка поверх текста, её нельзя редактировать, а после перемещения надписи текст придётся переписать через ИИ. Если на слайдах много формул, лучше PowerPoint.')),
        h('div', { style: { display: 'flex', gap: 6, flexShrink: 0 } }, SUITES.map(([value, label]) => h('button', {
          key: value, type: 'button', disabled, onClick: () => { void change('suite', value) },
          style: { ...S.secondary, ...(settings.suite === value ? { background: ACCENT, color: '#fff', borderColor: ACCENT } : {}) },
        }, label))),
      ),
      h('p', { style: S.hint }, 'На компьютере должен быть установлен Microsoft Office или WPS Office. В Word пачку правок ИИ можно отменить одним Ctrl+Z; в Excel и PowerPoint отмена через Ctrl+Z не работает. Если вы печатаете в ячейке или у вас открыт диалог, ИИ подождёт.'),
    ),

    h('section', { style: S.card },
      h('h3', { style: S.cardTitle }, 'Поведение'),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Тихий режим', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'Всё делается в фоне: окна Word, Excel и PowerPoint не открываются, мини-карточка не показывается, текст вставляется целиком. ИИ по-прежнему отрисовывает страницы для проверки; в конце хода открытые в фоне документы сохраняются и закрываются. Ваши уже открытые документы правятся в своих окнах, просто без прокрутки и карточки. Пока режим включён, «Следовать за правками», «Печать по буквам» и «Мини-карточка» не действуют.')),
        h(Switch, { checked: settings.silent, disabled, label: 'Тихий режим', onChange: value => { void change('silent', value) } }),
      ),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Следовать за правками ИИ', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'Окно само прокручивается туда, где ИИ вносит правку (Word — к абзацу, Excel — к ячейкам, PowerPoint — к слайду), искать вручную не нужно. Если выключить, правки идут молча: ИИ работает как обычно, но не трогает ваш вид. Захотите посмотреть — нажмите «Смотреть» на мини-карточке: окно документа выходит на передний план и начинает следовать, кнопка становится «Просмотр»; стоит переключиться на другое окно — подсветка гаснет, нажмите ещё раз, чтобы вернуться.')),
        h(Switch, { checked: settings.follow, disabled, label: 'Следовать за правками ИИ', onChange: value => { void change('follow', value) } }),
      ),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Печать по буквам', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'Текст появляется постепенно, как при наборе, а не вставляется блоком; таблицы заполняются построчно. Каждый абзац занимает примерно на 0,3 с дольше; выключите — будет быстрее всего.')),
        h(Switch, { checked: settings.typing, disabled, label: 'Печать по буквам', onChange: value => { void change('typing', value) } }),
      ),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Мини-карточка', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'Когда ИИ берётся править документ, в правом нижнем углу экрана появляется карточка: какой документ правится, на каком пункте, и два переключателя — «Смотреть» и «Быстро» (горит «Быстро» — вставка целиком, погас — по буквам); нажатие действует сразу, даже для текущей пачки правок. Карточку можно перетаскивать, фокус она не забирает; в конце хода ИИ исчезает. Переключатели, тронутые на карточке, действуют до конца этого запуска.')),
        h(Switch, { checked: settings.card, disabled, label: 'Мини-карточка', onChange: value => { void change('card', value) } }),
      ),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Визуальная проверка перед выдачей', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'При сохранении, если ИИ ещё не смотрел готовый результат, документ автоматически собирается в обзорный лист с номерами страниц (до 6 страниц на лист), и ИИ просматривает его, а найденные огрехи правит до выдачи. Расходует больше токенов.')),
        h(Switch, { checked: settings.finalCheck, disabled, label: 'Визуальная проверка перед выдачей', onChange: value => { void change('finalCheck', value) } }),
      ),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Работать в настоящем Office', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'Встроенные в DSH навыки office-docx и office-pptx создают файл скриптом: процесс не виден, формулы и вёрстку решает скрипт. Пока опция включена, ИИ при первой попытке загрузить эти навыки направляется обратно в этот плагин (только если соответствующее приложение Office установлено); если ему это действительно нужно и он попросит снова — пропускается. Таблицы сюда не входят: анализ данных по умолчанию идёт кодом и встроенным навыком office-xlsx, а в окне Excel или WPS Spreadsheets ИИ работает, только если вы прямо об этом попросите.')),
        h(Switch, { checked: settings.preferLive, disabled, label: 'Работать в настоящем Office', onChange: value => { void change('preferLive', value) } }),
      ),
      h('div', { style: S.toggleRow },
        h('div', { style: S.toggleText }, 'Показывать документ на переднем плане', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'Если выключить, документ всё равно откроется — просто не перехватит ваше текущее окно.')),
        h(Switch, { checked: settings.showOnOpen, disabled, label: 'Показывать документ на переднем плане', onChange: value => { void change('showOnOpen', value) } }),
      ),
      h('div', { style: { display: 'grid', gap: 8 } },
        h('div', { style: S.toggleText }, 'Ширина картинки для проверки вёрстки', h('span', { style: { ...S.hint, fontWeight: 400 } }, 'После правок ИИ отрисовывает страницы и слайды в картинки, чтобы проверить вёрстку. Чем больше, тем чётче и тем больше токенов.')),
        h('div', { style: S.chips }, WIDTHS.map(width => h('button', {
          key: width, type: 'button', disabled, onClick: () => { void change('renderWidth', width) },
          style: { ...S.secondary, ...(settings.renderWidth === width ? { background: ACCENT, borderColor: ACCENT, color: ACCENT_INK } : {}) },
        }, `${width} px${width === DEFAULTS.renderWidth ? ' (по умолчанию)' : ''}`))),
      ),
      message === null ? null : h('span', { style: message.kind === 'ok' ? S.ok : S.error }, message.text),
    ),

    h(AccentPicker, null),
  )
}

export const inject = ['slots', 'remote', 'remote.settings']

export function apply(ctx: ClientContext): void {
  ctx.effect(() => installAccent(), 'office: accent colour')
  ctx.effect(() => registerNavIcon('Office'), 'office: settings nav icon')
  ctx.slots.inject('settings.section', () => ctx.slots.register({
    name: 'settings.section',
    id: ENTRY_ID,
    order: 62,
    label: () => 'Office',
  }, () => h(OfficeSection, { ctx })))
}
