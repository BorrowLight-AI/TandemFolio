/* Modified by TandemFolio contributors. See docs/migration/provenance.md. */
import { useState, useSyncExternalStore } from 'react'
import { formatAddress } from '../domain/cell-address'
import { useI18n } from './i18n/locale'
import { spellingEnabled, subscribeSpelling } from './spellcheck-pref'
import {
  isThreadNote,
  worksheetThreads,
  type CommentChange,
  type ThreadNote,
} from './threaded-comments'
import type { UniverWorksheet } from './univer-state'

type Apply = (address: string, change: CommentChange) => boolean

function Composer({
  label,
  prompt,
  initial = '',
  submit,
  cancel,
}: {
  label: string
  prompt: string
  initial?: string
  submit(text: string): boolean
  cancel?: () => void
}) {
  const { t } = useI18n()
  const [text, setText] = useState(initial)
  const proofing = useSyncExternalStore(subscribeSpelling, spellingEnabled)
  return (
    <form
      onSubmit={(event) => {
        event.preventDefault()
        if (text.trim() && submit(text)) setText('')
      }}
    >
      <textarea
        spellCheck={proofing}
        aria-label={prompt}
        placeholder={prompt}
        maxLength={32_767}
        rows={2}
        value={text}
        onChange={(event) => setText(event.target.value)}
      />
      <button disabled={!text.trim()}>{label}</button>
      {cancel && (
        <button type="button" onClick={cancel}>
          {t('appThreadCancel')}
        </button>
      )}
    </form>
  )
}

function ThreadCard({
  note,
  apply,
  select,
}: {
  note: ThreadNote
  apply: Apply
  select(address: string): void
}) {
  const { t, dateLocale } = useI18n()
  const [editing, setEditing] = useState<string | null>(null)
  const address = formatAddress(note.row, note.col)
  const { thread } = note
  return (
    <article aria-label={address}>
      <header>
        <button onClick={() => select(address)}>{address}</button>
        {thread.done && <span>{t('appThreadResolved')}</span>}
      </header>
      {[{ ...thread, text: note.note }, ...thread.replies].map((message) => {
        const date = new Date(message.dT)
        return (
          <div className="xlsx-comment-message" key={message.id}>
            <strong>{message.author}</strong>{' '}
            <time dateTime={message.dT}>
              {Number.isFinite(date.getTime()) ? date.toLocaleString(dateLocale) : message.dT}
            </time>
            {editing === message.id && !thread.done ? (
              <Composer
                initial={message.text}
                prompt={t('appThreadEdit')}
                label={t('appThreadSave')}
                cancel={() => setEditing(null)}
                submit={(text) => {
                  if (!apply(address, { kind: 'edit', messageId: message.id, text })) return false
                  setEditing(null)
                  return true
                }}
              />
            ) : (
              <>
                <p>{message.text}</p>
                {!thread.done && (
                  <button onClick={() => setEditing(message.id)}>{t('appThreadEdit')}</button>
                )}
              </>
            )}
          </div>
        )
      })}
      {!thread.done && (
        <Composer
          prompt={t('appThreadReplyPlaceholder')}
          label={t('appThreadReply')}
          submit={(text) => apply(address, { kind: 'reply', text })}
        />
      )}
      <footer>
        <button onClick={() => apply(address, { kind: 'set_resolved', resolved: !thread.done })}>
          {t(thread.done ? 'appThreadReopen' : 'appThreadResolve')}
        </button>
        <button onClick={() => apply(address, { kind: 'remove' })}>
          {t('appThreadDeleteThread')}
        </button>
      </footer>
    </article>
  )
}

export function ThreadedCommentsPane({
  sheet,
  address,
  apply,
  close,
}: {
  sheet: UniverWorksheet
  address: string
  apply: Apply
  close(): void
}) {
  const { t } = useI18n()
  const threads = worksheetThreads(sheet)
  const selected = sheet.getRange(address).getNote()
  return (
    <aside aria-label={t('appCommentsPaneTitle')} className="xlsx-comments-pane">
      <header>
        <h2>{t('appCommentsPaneTitle')}</h2>
        <button aria-label={t('appClose')} onClick={close}>
          ×
        </button>
      </header>
      {!isThreadNote(selected) && (
        <section key={address} aria-label={address}>
          <strong>{address}</strong>
          {selected ? (
            <p>{t('appThreadCellHasNote')}</p>
          ) : (
            <Composer
              prompt={t('appThreadNewPlaceholder')}
              label={t('appThreadPost')}
              submit={(text) => apply(address, { kind: 'add', text })}
            />
          )}
        </section>
      )}
      {threads.map((note) => (
        <ThreadCard
          key={note.id}
          note={note}
          apply={apply}
          select={(ref) => sheet.getRange(ref).activate()}
        />
      ))}
    </aside>
  )
}
