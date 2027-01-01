import { useCallback, useEffect, useMemo, useState } from 'react'
import { supabase } from './lib/supabase'

type ClientOption = { id: string; full_name: string; phone: string | null; whatsapp_is_non_client?: boolean }
type LeadOption = { client_id: string | null }
type WhatsAppContact = {
  id: string; owner_id: string; client_id: string | null; display_name: string | null
  phone_e164: string | null; chat_jid: string; phone_jid: string | null; lid: string | null
  is_non_client: boolean; updated_at: string
}
type WhatsAppMessage = {
  id: string; body: string | null; message_type: string; has_media: boolean
  occurred_at: string; received_at: string; processing_status: string
}
type Props = { ownerId: string; clients: ClientOption[]; leads: LeadOption[] }

function digits(value: string | null | undefined) { return (value ?? '').replace(/\D/g, '') }
function phoneKeys(value: string | null | undefined) {
  const raw = digits(value)
  const keys = new Set<string>()
  if (!raw) return keys
  keys.add(raw)
  if (raw.startsWith('55') && (raw.length === 12 || raw.length === 13)) keys.add(raw.slice(2))
  else if (raw.length === 10 || raw.length === 11) keys.add('55' + raw)
  return keys
}
function phonesMatch(left: string | null, right: string | null) {
  const a = phoneKeys(left); const b = phoneKeys(right)
  return [...a].some(value => b.has(value))
}
function formatPhone(value: string | null) {
  if (!value) return 'Telefone ainda não identificado'
  const raw = value.trim(); const number = digits(raw)
  if (number.startsWith('55') && (number.length === 12 || number.length === 13)) {
    const local = number.slice(2)
    return `+55 (${local.slice(0, 2)}) ${local.length === 11 ? local.slice(2, 7) : local.slice(2, 6)}-${local.length === 11 ? local.slice(7) : local.slice(6)}`
  }
  return raw
}
function formatDate(value: string) {
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return 'Data não informada'
  return new Intl.DateTimeFormat('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }).format(date)
}
function contactLabel(contact: WhatsAppContact) {
  const name = contact.display_name?.trim() ?? ''
  if (name && digits(name).length < 10) return name
  return `Cliente sem nome — ${formatPhone(contact.phone_e164)}`
}
function messageStatusLabel(message: WhatsAppMessage) {
  if (message.processing_status === 'matched') return 'Associação confirmada'
  if (message.processing_status === 'ignored') return 'Ignorada'
  if (message.processing_status === 'imported') return 'Importada'
  if (message.processing_status === 'pending' && message.message_type === 'chat') return 'Aguardando identificação'
  if (message.processing_status === 'pending' && message.has_media) return 'Mídia pendente de tratamento'
  if (message.processing_status === 'pending') return 'Notificação pendente de classificação'
  return message.processing_status
}

export default function WhatsAppConversations({ ownerId, clients, leads }: Props) {
  const [contacts, setContacts] = useState<WhatsAppContact[]>([])
  const [messages, setMessages] = useState<WhatsAppMessage[]>([])
  const [selectedId, setSelectedId] = useState<string | null>(null)
  const [search, setSearch] = useState('')
  const [draftName, setDraftName] = useState('')
  const [draftClientId, setDraftClientId] = useState('')
  const [loading, setLoading] = useState(true)
  const [loadingMessages, setLoadingMessages] = useState(false)
  const [saving, setSaving] = useState(false)
  const [feedback, setFeedback] = useState('')
  const [totalMessages, setTotalMessages] = useState(0)
  const [messagesWithoutContact, setMessagesWithoutContact] = useState(0)
  const [pendingMessages, setPendingMessages] = useState(0)

  const selected = contacts.find(contact => contact.id === selectedId) ?? null
  const linkedClient = selected?.client_id ? clients.find(client => client.id === selected.client_id) ?? null : null
  const leadClientIds = useMemo(() => new Set(leads.map(lead => lead.client_id).filter((id): id is string => Boolean(id))), [leads])
  const possibleMatches = useMemo(() => {
    if (!selected || selected.client_id || !selected.phone_e164) return []
    return clients.filter(client => client.phone && phonesMatch(selected.phone_e164, client.phone))
  }, [selected, clients])
  const pendingContacts = contacts.filter(contact => !contact.client_id && !contact.is_non_client)
  const possibleMatchCount = pendingContacts.filter(contact =>
    clients.filter(client => client.phone && phonesMatch(contact.phone_e164, client.phone)).length === 1
  ).length

  const loadContacts = useCallback(async () => {
    if (!supabase) return
    setLoading(true)
    const [contactResult, messageCountResult, orphanResult, pendingResult] = await Promise.all([
      supabase.from('whatsapp_contacts')
        .select('id,owner_id,client_id,display_name,phone_e164,chat_jid,phone_jid,lid,is_non_client,updated_at')
        .eq('owner_id', ownerId).order('updated_at', { ascending: false }).limit(500),
      supabase.from('whatsapp_messages_temp')
        .select('id', { count: 'exact', head: true }).eq('owner_id', ownerId),
      supabase.from('whatsapp_messages_temp')
        .select('id', { count: 'exact', head: true }).eq('owner_id', ownerId).is('contact_id', null),
      supabase.from('whatsapp_messages_temp')
        .select('id', { count: 'exact', head: true }).eq('owner_id', ownerId).eq('processing_status', 'pending'),
    ])
    if (contactResult.error || messageCountResult.error || orphanResult.error || pendingResult.error) {
      setFeedback('Não foi possível concluir a verificação: ' + (contactResult.error?.message ?? messageCountResult.error?.message ?? orphanResult.error?.message ?? pendingResult.error?.message ?? 'erro desconhecido'))
    } else {
      const rows = (contactResult.data ?? []) as WhatsAppContact[]
      setContacts(rows)
      setSelectedId(current => current && rows.some(row => row.id === current) ? current : rows[0]?.id ?? null)
      setTotalMessages(messageCountResult.count ?? 0)
      setMessagesWithoutContact(orphanResult.count ?? 0)
      setPendingMessages(pendingResult.count ?? 0)
    }
    setLoading(false)
  }, [ownerId])

  const loadMessages = useCallback(async (contactId: string) => {
    if (!supabase) return
    setLoadingMessages(true)
    const { data, error } = await supabase.from('whatsapp_messages_temp')
      .select('id,body,message_type,has_media,occurred_at,received_at,processing_status')
      .eq('owner_id', ownerId).eq('contact_id', contactId)
      .order('occurred_at', { ascending: true }).limit(500)
    if (error) {
      setFeedback('Não foi possível carregar as mensagens: ' + error.message)
      setMessages([])
    } else setMessages((data ?? []) as WhatsAppMessage[])
    setLoadingMessages(false)
  }, [ownerId])

  useEffect(() => { void loadContacts() }, [loadContacts])
  useEffect(() => {
    if (selected) {
      setDraftName(selected.display_name ?? '')
      setDraftClientId(selected.client_id ?? '')
      void loadMessages(selected.id)
    } else {
      setDraftName(''); setDraftClientId(''); setMessages([])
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
    setSaving(true); setFeedback('')
    const { error } = await supabase.from('whatsapp_contacts')
      .update({ ...patch, updated_at: new Date().toISOString() })
      .eq('id', selected.id).eq('owner_id', ownerId)
    if (error) {
      setFeedback('Não foi possível salvar o contato: ' + error.message)
      setSaving(false); return
    }
    const next = { ...selected, ...patch, updated_at: new Date().toISOString() }
    setContacts(current => current.map(contact => contact.id === selected.id ? next : contact))
    setFeedback('Contato atualizado.'); setSaving(false)
  }
  async function confirmAssociation() {
    if (!supabase || !selected || !draftClientId) {
      setFeedback('Escolha um cliente antes de confirmar a associação.')
      return
    }
    const client = clients.find(item => item.id === draftClientId)
    if (!client) {
      setFeedback('O cliente selecionado não está disponível na lista atual.')
      return
    }

    setSaving(true)
    setFeedback('')
    const { data, error } = await supabase.functions.invoke('whatsapp-agent-control', {
      body: {
        action: 'confirm_contact_association',
        contact_id: selected.id,
        client_id: client.id,
      },
    })
    if (error || data?.error) {
      setFeedback(data?.error || 'Não foi possível confirmar a associação. Tente novamente.')
      setSaving(false)
      return
    }

    setFeedback(`Associação confirmada. ${data?.matched_messages ?? 0} mensagem(ns) pendente(s) vinculada(s) ao cliente.`)
    setSaving(false)
    await loadContacts()
    await loadMessages(selected.id)
  }
  async function saveName() { await saveContact({ display_name: draftName.trim() || null }) }
  const selectedIsLead = Boolean(selected?.client_id && leadClientIds.has(selected.client_id))

  return (
    <section className="wa-conversations">
      <div className="wa-conversations-heading">
        <div>
          <p className="section-kicker">ATENDIMENTO WHATSAPP</p>
          <h2>Conversas</h2>
          <p>Contatos recebidos pelo WhatsApp, mesmo antes de serem cadastrados como clientes.</p>
        </div>
        <button className="button secondary" type="button" onClick={() => { void loadContacts().then(() => { if (selected) void loadMessages(selected.id) }) }} disabled={loading || loadingMessages}>↻ Atualizar</button>
      </div>
      <div className="notice-bar" role="status">
        <strong>Identificação de contatos:</strong> {pendingContacts.length} aguardando confirmação · {possibleMatchCount} possível(is) correspondência(s) no CRM.
        <br />
        <strong>Integridade:</strong> {totalMessages} mensagens · {pendingMessages} aguardando revisão · {messagesWithoutContact} sem contato.
        {messagesWithoutContact > 0 ? ' Há mensagens que precisam de revisão.' : ' Nenhuma mensagem sem contato foi encontrada.'}
      </div>
      {feedback && <div className="notice-bar" role="status">{feedback}<button type="button" onClick={() => setFeedback('')} aria-label="Fechar aviso">×</button></div>}
      <div className="wa-conversations-layout">
        <aside className="wa-contact-list">
          <div className="wa-contact-search">
            <input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar nome ou telefone…" aria-label="Buscar conversa" />
          </div>
          {loading ? <div className="wa-empty">Carregando contatos…</div> : filteredContacts.length === 0 ? (
            <div className="wa-empty"><strong>Nenhuma conversa encontrada</strong><span>As novas mensagens aparecerão aqui quando a captura estiver ativa.</span></div>
          ) : filteredContacts.map(contact => {
            const candidateCount = !contact.client_id && !contact.is_non_client
              ? clients.filter(client => client.phone && phonesMatch(contact.phone_e164, client.phone)).length : 0
            return (
              <button type="button" key={contact.id}
                className={contact.id === selectedId ? 'wa-contact-item active' : 'wa-contact-item'}
                onClick={() => setSelectedId(contact.id)}>
                <span className="wa-contact-avatar">{contactLabel(contact).slice(0, 1).toUpperCase()}</span>
                <span className="wa-contact-summary">
                  <strong>{contact.client_id ? (clients.find(client => client.id === contact.client_id)?.full_name ?? contactLabel(contact)) : contactLabel(contact)}</strong>
                  <span>{formatPhone(contact.phone_e164)}</span>
                  {contact.is_non_client ? <small>Contato pessoal / não cliente</small> : contact.client_id ? <small>{leadClientIds.has(contact.client_id) ? 'Lead da carteira' : 'Cliente cadastrado'}</small> : <small>{candidateCount === 1 ? 'Possível correspondência no CRM' : candidateCount > 1 ? 'Mais de uma correspondência — revisar' : 'Identificação pendente'}</small>}
                </span>
              </button>
            )
          })}
        </aside>
        <section className="wa-conversation-detail">
          {!selected ? (
            <div className="wa-empty wa-detail-empty"><strong>Selecione uma conversa</strong><span>O histórico será exibido nesta área.</span></div>
          ) : (
            <>
              <header className="wa-detail-header">
                <div>
                  <p className="section-kicker">CONTATO SELECIONADO</p>
                  <h3>{linkedClient?.full_name ?? contactLabel(selected)}</h3>
                  <span>{formatPhone(selected.phone_e164)}</span>
                </div>
                <span className="wa-message-count">{messages.length} mensagem(ns)</span>
              </header>
              <div className="wa-contact-editor">
                <label>Nome do contato
                  <input value={draftName} onChange={event => setDraftName(event.target.value)} onBlur={() => { if (draftName !== (selected.display_name ?? '')) void saveName() }} placeholder="Digite o nome quando souber" />
                </label>
                {!selected.client_id && !selected.is_non_client && (
                  <label>Possível cliente no CRM — confirme antes de associar
                    <select value={draftClientId} onChange={event => setDraftClientId(event.target.value)}>
                      <option value="">Selecione o cliente após verificar a identidade</option>
                      {possibleMatches.map(client => <option key={client.id} value={client.id}>{client.full_name} {client.phone ? `· ${client.phone}` : ''}</option>)}
                      {clients.filter(client => !possibleMatches.some(match => match.id === client.id)).map(client => <option key={client.id} value={client.id}>{client.full_name} {client.phone ? `· ${client.phone}` : ''}</option>)}
                    </select>
                    <button className="button primary" type="button" onClick={() => void confirmAssociation()} disabled={saving || !draftClientId}>Confirmar associação ao cliente</button>
                  </label>
                )}
                {selected.client_id && <div className="notice-bar"><strong>{selectedIsLead ? 'Lead da carteira' : 'Cliente cadastrado'}</strong><span> Associação confirmada: {linkedClient?.full_name ?? 'cliente vinculado'}.</span></div>}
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
                    <footer>{formatDate(message.occurred_at || message.received_at)} · {messageStatusLabel(message)}</footer>
                  </article>
                ))}
              </div>
              <p className="wa-history-note">Histórico recebido em modo de consulta. Nenhuma mensagem é enviada automaticamente.</p>
            </>
          )}
        </section>
      </div>
    </section>
  )
}
