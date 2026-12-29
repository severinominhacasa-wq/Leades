import { useEffect, useState } from 'react'
import type { GreetingTemplate } from './lib/whatsapp'

type Props = {
  templates: GreetingTemplate[]
  onSave: (slot: number, body: string, isActive: boolean) => Promise<boolean>
}

const DIGITS_BY_SLOT = ['0 ou 5', '1 ou 6', '2 ou 7', '3 ou 8', '4 ou 9']

export default function WhatsAppTemplates({ templates, onSave }: Props) {
  const [drafts, setDrafts] = useState<GreetingTemplate[]>(templates)
  const [saving, setSaving] = useState<number | null>(null)
  const [feedback, setFeedback] = useState('')

  useEffect(() => setDrafts(templates), [templates])

  function update(slot: number, patch: Partial<GreetingTemplate>) {
    setDrafts(current => current.map(item => item.slot === slot ? { ...item, ...patch } : item))
  }

  async function save(item: GreetingTemplate) {
    setSaving(item.slot)
    setFeedback('')
    const ok = await onSave(item.slot, item.body, item.is_active)
    setFeedback(ok ? `Mensagem ${item.slot} salva.` : 'Não foi possível salvar. Tente novamente.')
    setSaving(null)
  }

  return (
    <section className="greeting-settings">
      <div className="greeting-settings-heading">
        <div>
          <p className="eyebrow">ATENDIMENTO PERSONALIZADO</p>
          <h2>Saudações do WhatsApp</h2>
          <p>Edite as cinco mensagens. O sistema escolhe uma pelo último dígito do telefone.</p>
        </div>
        <span className="greeting-settings-icon">✳</span>
      </div>
      <div className="greeting-rule">
        <strong>Distribuição automática</strong>
        <span>0/5 → 1 · 1/6 → 2 · 2/7 → 3 · 3/8 → 4 · 4/9 → 5</span>
      </div>
      <div className="greeting-template-list">
        {drafts.slice().sort((a, b) => a.slot - b.slot).map(item => (
          <article className="greeting-template-card" key={item.slot}>
            <div className="greeting-template-top">
              <div>
                <span className="greeting-slot">MENSAGEM {item.slot}</span>
                <h3>Telefone terminado em {DIGITS_BY_SLOT[item.slot - 1]}</h3>
              </div>
              <label className="greeting-active-toggle">
                <input type="checkbox" checked={item.is_active} onChange={event => update(item.slot, { is_active: event.target.checked })} />
                <span>{item.is_active ? 'Ativa' : 'Inativa'}</span>
              </label>
            </div>
            <textarea rows={4} value={item.body} onChange={event => update(item.slot, { body: event.target.value })} aria-label={`Texto da mensagem ${item.slot}`} />
            <p className="greeting-hint">Variáveis disponíveis: <code>{'{nome}'}</code> e <code>{'{empreendimento}'}</code>. Se o nome não existir, a saudação fica natural.</p>
            <div className="greeting-template-actions">
              <span>Prévia: {item.body.replaceAll('{nome}', 'Maria').replaceAll('{empreendimento}', 'Reserva do Vale')}</span>
              <button className="button primary" type="button" disabled={saving === item.slot || !item.body.trim()} onClick={() => void save(item)}>
                {saving === item.slot ? 'Salvando…' : 'Salvar mensagem'}
              </button>
            </div>
          </article>
        ))}
      </div>
      {feedback && <div className="notice-bar" role="status">{feedback}</div>}
      <p className="greeting-privacy-note">O botão apenas abre o WhatsApp com o texto preenchido. Você revisa e envia manualmente.</p>
    </section>
  )
}
