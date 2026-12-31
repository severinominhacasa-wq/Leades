import { useCallback, useEffect, useMemo, useState } from 'react'
import { supabase } from './lib/supabase'
import WhatsAppAgentControls from './WhatsAppAgentControls'

type ClientOption = {
  id: string
  full_name: string
  phone: string | null
  whatsapp_is_non_client?: boolean
}

type WhatsAppContact = {
  id: string
  owner_id: string
  client_id: string | null
  display_name: string | null
  phone_e164: string | null
  chat_jid: string
  phone_jid: string | null
  lid: string | null
  is_non_client: boolean
  updated_at: string
}

type WhatsAppMessage = {
  id: string
  body: string | null
  message_type: string
  has_media: boolean
  occurred_at: string
  received_at: string
  processing_status: string
}

type Props = {
  ownerId: string
  clients: ClientOption[]
}

function formatPhone(value: string | null) {
  if (!value) return 'Telefone ainda não identificado'
  const digits = value.replace(/\D/g, '')
  if (digits.startsWith('55') && digits.length >= 12) {
    const local = digits.slice(2)
    return `+55 (${local.slice(0, 2)}) ${local.length === 11 ? local.slice(2, 7) : local.slice(2, 6)}-${local.length === 11 ? local.slice(7) : local.slice(6)}`
  }
  return value
}

function formatDate(value: string) {
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return 'Data não informada'
  return new Intl.DateTimeFormat('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }).format(date)
}

export default function WhatsAppConversations({ ownerId, clients }: Props) {
  const [contacts, setContacts] = useState<WhatsAppContact[]>([])
  const [messages, setMessages] = useState<WhatsAppMessage[]>([])
  const [selectedId, setSelectedId] = useState<string | null>(null)
  const [search, setSearch] = useState('')
  const [draftName, setDraftName] = useState('')
  const [loading, setLoading] = useState(true)
  const [loadingMessages, setLoadingMessages] = useState(false)
  const [saving, setSaving] = useState(false)
  const [feedback, setFeedback] = useState('')

  const selected = contacts.find(contact => contact.id === selectedId) ?? null
  const linkedClient = selected?.client_id ? clients.find(client => client.id === selected.client_id) ?? null : null

  const loadContacts = useCallback(async () => {
    if (!supabase) return
    setLoading(true)
    const { data, error } = await supabase
      .from('whatsapp_contacts')
      .select('id,owner_id,client_id,display_name,phone_e164,chat_jid,phone_jid,lid,is_non_client,updated_at')
      .eq('owner_id', ownerId)
      .order('updated_at', { ascending: false })
      .limit(500)
    if (error) {
      setFeedback('Não foi possível carregar os contatos: ' + error.message)
    } else {
      const rows = (data ?? []) as WhatsAppContact[]
      setContacts(rows)
      setSelectedId(current => current && rows.some(row => row.id === current) ? current : rows[0]?.id ?? null)
    }
    setLoading(false)
  }, [ownerId])

  const loadMessages = useCallback(async (contactId: string) => {
    if (!supabase) return
    setLoadingMessages(true)
    const { data, error } = await supabase
      .from('whatsapp_messages_temp')
      .select('id,body,message_type,has_media,occurred_at,received_at,processing_status')
      .eq('owner_id', ownerId)
      .eq('contact_id', contactId)
      .order('occurred_at', { ascending: true })
      .limit(500)
    if (error) {
      setFeedback('Não foi possível carregar as mensagens: ' + error.message)
      setMessages([])
    } else {
      setMessages((data ?? []) as WhatsAppMessage[])
    }
    setLoadingMessages(false)
  }, [ownerId])

  useEffect(() => { void loadContacts() }, [loadContacts])

  useEffect(() => {
    if (selected) {
      setDraftName(selected.display_name ?? '')
      void loadMessages(selected.id)
    } else {
      setDraftName('')
      setMessages([])
    }
  }, [selectedId, selected?.id, loadMessages])

  const filteredContacts = useMemo(() => {
    const term = search.trim().toLocaleLowerCase('pt-BR')
    if (!term) return contacts
    return contacts.filter(contact =>
      [contact.display_name ?? '', contact.phone_e164 ?? '', contact.chat_jid, contact.lid ?? '']
        .join(' ').toLocaleLowerCase('pt-BR').includes(term)
    )
  }, [contacts, search])

  async function saveContact(patch: Partial<Pick<WhatsAppContact, 'display_name' | 'is_non_client' | 'client_id'>>) {
    if (!supabase || !selected) return
    setSaving(true)
    setFeedback('')
    const { error } = await supabase
      .from('whatsapp_contacts')
      .update({ ...patch, updated_at: new Date().toISOString() })
      .eq('id', selected.id)
      .eq('owner_id', ownerId)
    if (error) {
      setFeedback('Não foi possível salvar o contato: ' + error.message)
      setSaving(false)
      return
    }

    const next = { ...selected, ...patch, updated_at: new Date().toISOString() }
    if (next.client_id && (patch.is_non_client !== undefined || patch.client_id !== undefined)) {
      const { error: clientError } = await supabase
        .from('clients')
        .update({ whatsapp_is_non_client: next.is_non_client, updated_at: new Date().toISOString() })
        .eq('id', next.client_id)
        .eq('owner_id', ownerId)
      if (clientError) setFeedback('Contato salvo, mas não foi possível sincronizar a classificação no cadastro do cliente: ' + clientError.message)
    }
    setContacts(current => current.map(contact => contact.id === selected.id ? next : contact))
    setFeedback(current => current || 'Contato atualizado.')
    setSaving(false)
  }

  async function chooseClient(clientId: string) {
    if (!selected) return
    await saveContact({ client_id: clientId || null })
  }

  async function saveName() {
    await saveContact({ display_name: draftName.trim() || null })
  }

  const messagesByContact = messages.length
  const visibleContacts = filteredContacts

  return (
    <section className="wa-conversations">
      <WhatsAppAgentControls />
      <div className="wa-conversations-heading">
        <div>
          <p className="section-kicker">ATENDIMENTO WHATSAPP</p>
          <h2>Conversas</h2>
          <p>Contatos recebidos pelo WhatsApp, mesmo antes de serem cadastrados como clientes.</p>
        </div>
        <button className="button secondary" type="button" onClick={() => { void loadContacts().then(() => { if (selected) void loadMessages(selected.id) }) }} disabled={loading || loadingMessages}>↻ Atualizar</button>
      </div>

      {feedback && <div className="notice-bar" role="status">{feedback}<button type="button" onClick={() => setFeedback('')} aria-label="Fechar aviso">×</button></div>}

      <div className="wa-conversations-layout">
        <aside className="wa-contact-list">
          <div className="wa-contact-search">
            <input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar nome ou telefone…" aria-label="Buscar conversa" />
          </div>
          {loading ? <div className="wa-empty">Carregando contatos…</div> : visibleContacts.length === 0 ? (
            <div className="wa-empty">
              <strong>Nenhuma conversa encontrada</strong>
              <span>As novas mensagens aparecerão aqui quando a captura estiver ativa.</span>
            </div>
          ) : visibleContacts.map(contact => (
            <button
              type="button"
              key={contact.id}
              className={contact.id === selectedId ? 'wa-contact-item active' : 'wa-contact-item'}
              onClick={() => setSelectedId(contact.id)}
            >
              <span className="wa-contact-avatar">{(contact.display_name?.trim() || 'C').slice(0, 1).toUpperCase()}</span>
              <span className="wa-contact-summary">
                <strong>{contact.display_name?.trim() || 'Contato sem nome'}</strong>
                <span>{formatPhone(contact.phone_e164)}</span>
                {contact.is_non_client && <small>Não é cliente / contato pessoal</small>}
              </span>
            </button>
          ))}
        </aside>

        <section className="wa-conversation-detail">
          {!selected ? (
            <div className="wa-empty wa-detail-empty"><strong>Selecione uma conversa</strong><span>O histórico será exibido nesta área.</span></div>
          ) : (
            <>
              <header className="wa-detail-header">
                <div>
                  <p className="section-kicker">CONTATO SELECIONADO</p>
                  <h3>{selected.display_name?.trim() || 'Contato sem nome'}</h3>
                  <span>{formatPhone(selected.phone_e164)}</span>
                </div>
                <span className="wa-message-count">{messagesByContact} mensagem(ns)</span>
              </header>

              <div className="wa-contact-editor">
                <label>Nome do contato
                  <input value={draftName} onChange={event => setDraftName(event.target.value)} onBlur={() => { if (draftName !== (selected.display_name ?? '')) void saveName() }} placeholder="Digite o nome quando souber" />
                </label>
                <label>Associar ao cliente
                  <select value={selected.client_id ?? ''} onChange={event => void chooseClient(event.target.value)}>
                    <option value="">Ainda não associado</option>
                    {clients.map(client => <option key={client.id} value={client.id}>{client.full_name} {client.phone ? `· ${client.phone}` : ''}</option>)}
                  </select>
                </label>
                <label className="wa-personal-toggle">
                  <input type="checkbox" checked={selected.is_non_client} onChange={event => void saveContact({ is_non_client: event.target.checked })} disabled={saving} />
                  <span><strong>Não é cliente / contato pessoal</strong><small>Quando marcado, o programa de captura deverá deixar de registrar novas mensagens deste número no histórico profissional.</small></span>
                </label>
              </div>

              <div className="wa-message-history">
                {loadingMessages ? <div className="wa-empty">Carregando mensagens…</div> : messages.length === 0 ? (
                  <div className="wa-empty"><strong>Sem mensagens registradas</strong><span>As mensagens recebidas serão exibidas aqui.</span></div>
                ) : messages.map(message => (
                  <article className="wa-message-incoming" key={message.id}>
                    <p>{message.body || (message.has_media ? 'Mensagem com mídia não exibida nesta versão.' : 'Mensagem sem texto.')}</p>
                    <footer>{formatDate(message.occurred_at || message.received_at)} · {message.processing_status === 'pending' ? 'Aguardando associação' : message.processing_status}</footer>
                  </article>
                ))}
              </div>
              <p className="wa-history-note">Histórico recebido em modo de consulta. O envio pela sessão conectada será integrado na próxima etapa; nenhuma mensagem é enviada automaticamente.</p>
            </>
          )}
        </section>
      </div>
    </section>
  )
}
