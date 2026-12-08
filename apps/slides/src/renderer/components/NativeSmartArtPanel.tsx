// Modified by TandemFolio contributors. See docs/migration/provenance.md.
import { useEffect, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import {
  diagramLayouts,
  diagramOutline,
  type NativeDiagramEdit,
  type NativeDiagramInfo,
} from '../../shared/native-smartart'
import { t } from '../i18n/locale'
import { DGM_COLOR_CHOICES } from '../../../../../packages/pptx-engine/src/dgm-colors'

const nodeButtons = [
  ['addBefore', 'ribbonSmartArtAddShapeBefore'],
  ['addAfter', 'ribbonSmartArtAddShapeAfter'],
  ['addBelow', 'ribbonSmartArtAddShapeBelow'],
  ['addAbove', 'ribbonSmartArtAddShapeAbove'],
  ['promote', 'ribbonIndentDec'],
  ['demote', 'ribbonIndentInc'],
  ['delete', 'appCtxDelete'],
] as const

export function NativeSmartArtPanel({
  index,
  id,
  slide,
  width,
  onChange,
}: {
  index: number
  id: string
  slide: RenderSlide
  width: number
  onChange: (index: number, slide: RenderSlide) => void
}) {
  const [open, setOpen] = useState(false)
  const [info, setInfo] = useState<NativeDiagramInfo | null>(null)
  const [key, setKey] = useState('0')
  const [text, setText] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  useEffect(() => {
    let live = true
    if (open)
      void window.slidesApi.getNativeSmartArt(index, id).then(
        (data) => {
          if (live) setInfo(data)
        },
        () => {
          if (live) setError(t('appSmartArtUnavailable'))
        },
      )
    return () => {
      live = false
    }
  }, [open, index, id, slide])
  const nodes = info ? diagramOutline(info.items) : []
  const selected = nodes.find((node) => node.path.join('.') === key) ?? nodes[0]
  useEffect(() => {
    setText(selected?.text ?? '')
  }, [selected?.text, key])
  async function edit(change: NativeDiagramEdit) {
    if (busy) return
    setBusy(true)
    setError('')
    try {
      const result = await window.slidesApi.editNativeSmartArt(index, id, change, width)
      if (!result) {
        setError(t('appSmartArtUnavailable'))
        return
      }
      if (result.path.length) setKey(result.path.join('.'))
      onChange(index, result.slide)
    } catch {
      setError(t('appSmartArtUnavailable'))
    } finally {
      setBusy(false)
    }
  }
  return (
    <>
      <button type="button" className="rb-small" onClick={() => setOpen(true)}>
        {t('ribbonTabSmartArtDesign')}
      </button>
      {open && (
        <div className="modal-backdrop" onClick={() => !busy && setOpen(false)}>
          <div
            className="modal chart-data-modal"
            role="dialog"
            aria-label={t('ribbonTabSmartArtDesign')}
            onClick={(e) => e.stopPropagation()}
          >
            <h3>{t('ribbonTabSmartArtDesign')}</h3>
            <label>
              {t('ribbonSmartArtTextPane')}{' '}
              <select
                disabled={busy}
                value={selected?.path.join('.') ?? ''}
                onChange={(e) => setKey(e.target.value)}
              >
                {nodes.map((node) => (
                  <option key={node.path.join('.')} value={node.path.join('.')}>
                    {node.path.map((i) => i + 1).join('.')}. {node.text}
                  </option>
                ))}
              </select>
            </label>
            {selected && (
              <>
                <label>
                  {t('ribbonShapeGroupText')}{' '}
                  <textarea
                    value={text}
                    onChange={(e) => setText(e.target.value)}
                    maxLength={32767}
                  />
                </label>
                <button
                  disabled={busy || text === selected.text}
                  onClick={() => void edit({ action: 'setText', path: selected.path, text })}
                >
                  {t('ribbonApply')}
                </button>
                {!info?.textOnly && (
                  <div className="modal-actions">
                    {nodeButtons.map(([action, label]) => (
                      <button
                        key={action}
                        disabled={busy}
                        onClick={() => void edit({ action, path: selected.path })}
                      >
                        {t(label)}
                      </button>
                    ))}
                  </div>
                )}
              </>
            )}
            {info && !info.textOnly && (
              <>
                <label>
                  {t('ribbonSmartArtChangeLayout')}{' '}
                  <select
                    disabled={busy}
                    value={info.layout ?? ''}
                    onChange={(e) =>
                      void edit({
                        action: 'setLayout',
                        layout: e.target.value as (typeof diagramLayouts)[number],
                      })
                    }
                  >
                    {diagramLayouts.map((layout) => (
                      <option key={layout} value={layout}>
                        {layout.replace(/([a-z])([A-Z])/g, '$1 $2')}
                      </option>
                    ))}
                  </select>
                </label>
                <label>
                  {t('ribbonChangeColors')}{' '}
                  <select
                    disabled={busy}
                    value={info.colors ?? ''}
                    onChange={(e) => void edit({ action: 'setColors', colors: e.target.value })}
                  >
                    <option value="" disabled>
                      —
                    </option>
                    {DGM_COLOR_CHOICES.map((c) => (
                      <option key={c.key} value={c.key}>
                        {c.title}
                      </option>
                    ))}
                  </select>
                </label>
              </>
            )}
            {error && <p role="alert">{error}</p>}
            <div className="modal-actions">
              <button disabled={busy} onClick={() => setOpen(false)}>
                {t('paneCsdClose')}
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  )
}
