import { useEffect, useMemo, useState } from 'react'
import type { FormEvent, KeyboardEvent, PointerEvent as ReactPointerEvent, ReactNode } from 'react'
import type { Session } from '@supabase/supabase-js'
import ExcelJS from '@andreeewill/exceljs'
import { isSupabaseConfigured, supabase } from './lib/supabase'
import WhatsAppTemplates from './WhatsAppTemplates'
import WhatsAppConversations from './WhatsAppConversations'
import WhatsAppAgentControls from './WhatsAppAgentControls'
import { buildWhatsAppUrl, DEFAULT_GREETING_TEMPLATES, type GreetingTemplate } from './lib/whatsapp'

type Client = {
  id: string
  owner_id: string
  full_name: string
  email: string | null
  phone: string | null
  source: string | null
  notes: string | null
  do_not_contact: boolean
  whatsapp_is_non_client: boolean
  created_at: string
  updated_at: string
  deleted_at: string | null
}

type Lead = {
  id: string
  owner_id: string
  client_id: string | null
  source: string
  status: string
  priority: string
  interest_summary: string | null
  next_step: string | null
  received_at: string | null
  first_contact_due_at: string | null
  first_contact_at: string | null
  mrv_status: string | null
  created_at: string
  updated_at: string
}

type ImportKind = 'new' | 'update' | 'conflict'

type SheetColumnKey = 'index' | 'name' | 'whatsapp' | 'phone' | 'email' | 'source' | 'status' | 'priority' | 'interest' | 'nextStep' | 'date'

const DEFAULT_COLUMN_WIDTHS: Record<SheetColumnKey, number> = {
  index: 44,
  name: 215,
  whatsapp: 112,
  phone: 145,
  email: 215,
  source: 145,
  status: 185,
  priority: 120,
  interest: 230,
  nextStep: 220,
  date: 120,
}

const MIN_COLUMN_WIDTHS: Record<SheetColumnKey, number> = {
  index: 42,
  name: 130,
  whatsapp: 85,
  phone: 105,
  email: 120,
  source: 90,
  status: 135,
  priority: 90,
  interest: 130,
  nextStep: 130,
  date: 95,
}

const COLUMN_WIDTHS_STORAGE_KEY = 'leades-sheet-column-widths-v1'
const COLUMN_ORDER_STORAGE_KEY = 'leades-sheet-column-order-v1'

type MovableColumnKey = Exclude<SheetColumnKey, 'index'>

const DEFAULT_COLUMN_ORDER: MovableColumnKey[] = ['name', 'whatsapp', 'phone', 'email', 'source', 'status', 'priority', 'interest', 'nextStep', 'date']

const COLUMN_LABELS: Record<MovableColumnKey, string> = {
  name: 'Cliente / Lead',
  whatsapp: 'WhatsApp',
  phone: 'Telefone',
  email: 'E-mail',
  source: 'Origem',
  status: 'Estado',
  priority: 'Prioridade',
  interest: 'Interesse',
  nextStep: 'Próximo passo',
  date: 'Cadastrado',
}

// Ignora chaves desconhecidas ou repetidas e acrescenta colunas que ainda não estavam salvas.
function loadColumnOrder(): MovableColumnKey[] {
  try {
    const parsed: unknown = JSON.parse(localStorage.getItem(COLUMN_ORDER_STORAGE_KEY) ?? '[]')
    const saved = Array.isArray(parsed) ? DEFAULT_COLUMN_ORDER.filter(key => parsed.includes(key)).sort((a, b) => parsed.indexOf(a) - parsed.indexOf(b)) : []
    return [...saved, ...DEFAULT_COLUMN_ORDER.filter(key => !saved.includes(key))]
  } catch {
    return DEFAULT_COLUMN_ORDER
  }
}

type ImportCandidate = {
  rowNumber: number
  full_name: string
  email: string | null
  phone: string | null
  source: string | null
  notes: string | null
  do_not_contact: boolean | null
  status: string | null
  priority: string | null
  interest_summary: string | null
  next_step: string | null
  clientId?: string
  leadId?: string
  kind: ImportKind
  message: string
  hasLeadData: boolean
}

const STATUS_OPTIONS = [
  ['novo', 'Novo'],
  ['aceite_pendente', 'Aceite pendente'],
  ['em_analise', 'Em análise'],
  ['primeiro_contato', 'Primeiro contato'],
  ['qualificacao', 'Qualificação'],
  ['selecao_empreendimento', 'Seleção de empreendimento'],
  ['apresentacao', 'Apresentação'],
  ['acompanhamento', 'Acompanhamento'],
  ['visita', 'Visita'],
  ['negociacao', 'Negociação'],
  ['documentacao', 'Documentação'],
  ['convertido', 'Convertido'],
  ['perdido', 'Perdido'],
  ['arquivado', 'Arquivado'],
] as const

const PRIORITY_OPTIONS = [
  ['baixa', 'Baixa'],
  ['normal', 'Normal'],
  ['alta', 'Alta'],
  ['critica', 'Crítica'],
] as const

function normalize(value: string) {
  return value.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim()
}

function normalizeHeader(value: string) {
  return normalize(value).replace(/[^a-z0-9]+/g, ' ').trim()
}

function onlyDigits(value: string) {
  return value.replace(/\D/g, '')
}

function statusLabel(value: string | null | undefined) {
  return STATUS_OPTIONS.find(([key]) => key === value)?.[1] ?? value ?? 'Sem etapa'
}

function priorityLabel(value: string | null | undefined) {
  return PRIORITY_OPTIONS.find(([key]) => key === value)?.[1] ?? value ?? 'Normal'
}

function mapStatus(value: string) {
  const key = normalizeHeader(value).replace(/ /g, '_')
  const aliases: Record<string, string> = {
    novo_lead: 'novo',
    aguardando_contato: 'novo',
    primeiro_contato_realizado: 'primeiro_contato',
    em_atendimento: 'primeiro_contato',
    visita_agendada: 'visita',
    em_negociacao: 'negociacao',
    convertido: 'convertido',
    perdido: 'perdido',
    arquivado: 'arquivado',
  }
  const mapped = aliases[key] ?? key
  return STATUS_OPTIONS.some(([status]) => status === mapped) ? mapped : null
}

function mapPriority(value: string) {
  const key = normalizeHeader(value)
  const mapped = key === 'critica' || key === 'critico' ? 'critica' : key
  return PRIORITY_OPTIONS.some(([priority]) => priority === mapped) ? mapped : null
}

function formatDate(value: string | null | undefined) {
  if (!value) return '—'
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return '—'
  return new Intl.DateTimeFormat('pt-BR', { day: '2-digit', month: '2-digit', year: 'numeric' }).format(date)
}

function currentFileDate() {
  return new Intl.DateTimeFormat('sv-SE').format(new Date())
}

function TextCell({
  value,
  placeholder,
  onSave,
  className = '',
  type = 'text',
}: {
  value: string | null
  placeholder?: string
  onSave: (value: string) => Promise<boolean>
  className?: string
  type?: 'text' | 'email' | 'tel'
}) {
  const [draft, setDraft] = useState(value ?? '')

  useEffect(() => setDraft(value ?? ''), [value])

  async function save() {
    const next = draft.trim()
    if (next === (value ?? '')) return
    const ok = await onSave(next)
    if (!ok) setDraft(value ?? '')
  }

  function handleKeyDown(event: KeyboardEvent<HTMLInputElement>) {
    if (event.key === 'Enter') event.currentTarget.blur()
    if (event.key === 'Escape') {
      setDraft(value ?? '')
      event.currentTarget.blur()
    }
  }

  return (
    <input
      className={`sheet-input ${className}`}
      value={draft}
      type={type}
      placeholder={placeholder ?? '—'}
      aria-label="Editar célula"
      onChange={event => setDraft(event.target.value)}
      onBlur={() => void save()}
      onKeyDown={handleKeyDown}
    />
  )
}

function SelectCell({
  value,
  options,
  onSave,
  className = '',
}: {
  value: string
  options: readonly (readonly [string, string])[]
  onSave: (value: string) => Promise<boolean>
  className?: string
}) {
  return (
    <select
      className={`sheet-select ${className}`}
      value={value}
      onChange={event => void onSave(event.target.value)}
      aria-label="Alterar valor da célula"
    >
      {options.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
    </select>
  )
}

function ToggleCell({ checked, onSave }: { checked: boolean; onSave: (value: boolean) => Promise<boolean> }) {
  return (
    <button
      type="button"
      className={checked ? 'toggle-cell checked' : 'toggle-cell'}
      aria-label={checked ? 'Marcar como permitido contatar' : 'Marcar como não contatar'}
      title={checked ? 'Não contatar' : 'Pode contatar conforme consentimento'}
      onClick={() => void onSave(!checked)}
    >
      {checked ? 'Sim' : 'Não'}
    </button>
  )
}

function App() {
  const [session, setSession] = useState<Session | null>(null)
  const [authLoading, setAuthLoading] = useState(true)
  const [signingIn, setSigningIn] = useState(false)
  const [email, setEmail] = useState('')
  const [password, setPassword] = useState('')
  const [authError, setAuthError] = useState('')
  const [clients, setClients] = useState<Client[]>([])
  const [leads, setLeads] = useState<Lead[]>([])
  const [loadingData, setLoadingData] = useState(false)
  const [search, setSearch] = useState('')
  const [stageFilter, setStageFilter] = useState('all')
  const [priorityFilter, setPriorityFilter] = useState('all')
  const [sourceFilter, setSourceFilter] = useState('all')
  const [recordTypeFilter, setRecordTypeFilter] = useState('all')
  const [sortField, setSortField] = useState<'full_name' | 'phone' | 'source' | 'status' | 'priority' | 'created_at' | 'recordType'>('created_at')
  const [sortDirection, setSortDirection] = useState<'asc' | 'desc'>('desc')
  const [notice, setNotice] = useState('')
  const [lastSync, setLastSync] = useState<Date | null>(null)
  const [showNewModal, setShowNewModal] = useState(false)
  const [createAsLead, setCreateAsLead] = useState(true)
  const [newName, setNewName] = useState('')
  const [newEmail, setNewEmail] = useState('')
  const [newPhone, setNewPhone] = useState('')
  const [newSource, setNewSource] = useState('manual')
  const [newNotes, setNewNotes] = useState('')
  const [newFollowUpDate, setNewFollowUpDate] = useState('')
  const [savingNew, setSavingNew] = useState(false)
  const [importBusy, setImportBusy] = useState(false)
  const [importPreview, setImportPreview] = useState<ImportCandidate[] | null>(null)
  const [importFileName, setImportFileName] = useState('')
  const [showGreetingSettings, setShowGreetingSettings] = useState(false)
  const [showConversations, setShowConversations] = useState(false)
  const [greetingTemplates, setGreetingTemplates] = useState<GreetingTemplate[]>([])
  const [columnWidths, setColumnWidths] = useState<Record<SheetColumnKey, number>>(() => {
    try {
      const saved = localStorage.getItem(COLUMN_WIDTHS_STORAGE_KEY)
      if (!saved) return DEFAULT_COLUMN_WIDTHS
      const parsed = JSON.parse(saved) as Partial<Record<SheetColumnKey, number>>
      return Object.fromEntries(Object.entries(DEFAULT_COLUMN_WIDTHS).map(([key, width]) => {
        const candidate = parsed[key as SheetColumnKey]
        const minimum = MIN_COLUMN_WIDTHS[key as SheetColumnKey]
        return [key, typeof candidate === 'number' && Number.isFinite(candidate) ? Math.max(minimum, Math.min(520, candidate)) : width]
      })) as Record<SheetColumnKey, number>
    } catch {
      return DEFAULT_COLUMN_WIDTHS
    }
  })

  const [columnOrder, setColumnOrder] = useState<MovableColumnKey[]>(loadColumnOrder)
  const [draggedColumn, setDraggedColumn] = useState<MovableColumnKey | null>(null)
  const [dropColumn, setDropColumn] = useState<MovableColumnKey | null>(null)

  useEffect(() => {
    try {
      localStorage.setItem(COLUMN_ORDER_STORAGE_KEY, JSON.stringify(columnOrder))
    } catch {
      // A ordem continua valendo nesta sessão quando o armazenamento não está disponível.
    }
  }, [columnOrder])

  function moveColumn(key: MovableColumnKey, target: MovableColumnKey) {
    setColumnOrder(current => {
      const from = current.indexOf(key)
      const to = current.indexOf(target)
      if (from < 0 || to < 0 || from === to) return current
      const next = [...current]
      next.splice(from, 1)
      next.splice(to, 0, key)
      return next
    })
  }

  function startColumnDrag(event: ReactPointerEvent<HTMLButtonElement>, key: MovableColumnKey) {
    if (event.button !== 0) return
    event.preventDefault()
    const handle = event.currentTarget
    const pointerId = event.pointerId
    let target: MovableColumnKey | null = null

    const onPointerMove = (moveEvent: PointerEvent) => {
      if (moveEvent.pointerId !== pointerId) return
      const header = document.elementFromPoint(moveEvent.clientX, moveEvent.clientY)?.closest<HTMLElement>('th[data-column]')
      target = (header?.dataset.column as MovableColumnKey | undefined) ?? null
      setDropColumn(target)
    }
    const finish = (endEvent: PointerEvent) => {
      if (endEvent.pointerId !== pointerId) return
      handle.removeEventListener('pointermove', onPointerMove)
      handle.removeEventListener('pointerup', finish)
      handle.removeEventListener('pointercancel', finish)
      if (endEvent.type === 'pointerup' && target) moveColumn(key, target)
      setDraggedColumn(null)
      setDropColumn(null)
    }

    setDraggedColumn(key)
    handle.setPointerCapture(pointerId)
    handle.addEventListener('pointermove', onPointerMove)
    handle.addEventListener('pointerup', finish)
    handle.addEventListener('pointercancel', finish)
  }

  function handleColumnKey(event: KeyboardEvent<HTMLButtonElement>, key: MovableColumnKey) {
    if (event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return
    event.preventDefault()
    const target = columnOrder[columnOrder.indexOf(key) + (event.key === 'ArrowLeft' ? -1 : 1)]
    if (target) moveColumn(key, target)
  }

  useEffect(() => {
    try {
      localStorage.setItem(COLUMN_WIDTHS_STORAGE_KEY, JSON.stringify(columnWidths))
    } catch {
      // Column sizing remains available for this session when storage is unavailable.
    }
  }, [columnWidths])

  function startColumnResize(event: ReactPointerEvent<HTMLSpanElement>, key: SheetColumnKey) {
    event.preventDefault()
    event.stopPropagation()
    const handle = event.currentTarget
    const pointerId = event.pointerId
    const startX = event.clientX
    const startWidth = columnWidths[key]

    const onPointerMove = (moveEvent: PointerEvent) => {
      if (moveEvent.pointerId !== pointerId) return
      const nextWidth = Math.max(MIN_COLUMN_WIDTHS[key], Math.min(520, Math.round(startWidth + moveEvent.clientX - startX)))
      setColumnWidths(current => current[key] === nextWidth ? current : { ...current, [key]: nextWidth })
    }
    const cleanup = () => {
      handle.removeEventListener('pointermove', onPointerMove)
      handle.removeEventListener('pointerup', cleanup)
      handle.removeEventListener('pointercancel', cleanup)
    }

    handle.setPointerCapture(pointerId)
    handle.addEventListener('pointermove', onPointerMove)
    handle.addEventListener('pointerup', cleanup, { once: true })
    handle.addEventListener('pointercancel', cleanup, { once: true })
  }

  function resetColumnWidths() {
    if (!window.confirm('Voltar à ordem e às larguras originais das colunas?')) return
    setColumnWidths(DEFAULT_COLUMN_WIDTHS)
    setColumnOrder(DEFAULT_COLUMN_ORDER)
  }

  useEffect(() => {
    const client = supabase
    if (!client) {
      setAuthLoading(false)
      return
    }
    let active = true
    const { data: authListener } = client.auth.onAuthStateChange((event, nextSession) => {
      if (!active || event === 'INITIAL_SESSION') return
      setSession(nextSession)
    })

    const restoreSession = async () => {
      try {
        const { data: { session: storedSession }, error } = await client.auth.getSession()
        if (error) throw error
        if (!storedSession) {
          if (active) setSession(null)
          return
        }
        const { data: { user }, error: userError } = await client.auth.getUser()
        if (userError || !user) {
          await client.auth.signOut()
          if (active) setSession(null)
          return
        }
        if (active) setSession(storedSession)
      } catch (error) {
        if (active) {
          setSession(null)
          setAuthError(error instanceof Error ? error.message : 'Não foi possível validar a sessão.')
        }
      } finally {
        if (active) setAuthLoading(false)
      }
    }

    void restoreSession()
    return () => {
      active = false
      authListener.subscription.unsubscribe()
    }
  }, [])

  async function loadData(showMessage = false) {
    if (!supabase || !session?.user.id) return
    setLoadingData(true)
    const [clientResult, leadResult, greetingResult] = await Promise.all([
      supabase
        .from('clients')
        .select('id,owner_id,full_name,email,phone,source,notes,do_not_contact,whatsapp_is_non_client,created_at,updated_at,deleted_at')
        .is('deleted_at', null)
        .order('updated_at', { ascending: false })
        .limit(1000),
      supabase
        .from('leads')
        .select('id,owner_id,client_id,source,status,priority,interest_summary,next_step,received_at,first_contact_due_at,first_contact_at,mrv_status,created_at,updated_at')
        .order('created_at', { ascending: false })
        .limit(1000),
      supabase
        .from('whatsapp_greeting_templates')
        .select('id,owner_id,slot,body,is_active')
        .order('slot', { ascending: true }),
    ])

    if (clientResult.error || leadResult.error) {
      setNotice('Falha ao carregar os dados: ' + (clientResult.error?.message ?? leadResult.error?.message ?? 'erro desconhecido'))
    } else {
      setClients((clientResult.data ?? []) as Client[])
      setLeads((leadResult.data ?? []) as Lead[])
      setLastSync(new Date())
      if (greetingResult.error) {
        setNotice('Não foi possível carregar as saudações: ' + greetingResult.error.message)
      } else {
        let loaded = (greetingResult.data ?? []) as GreetingTemplate[]
        const missing = DEFAULT_GREETING_TEMPLATES
          .filter(template => !loaded.some(item => item.slot === template.slot))
          .map(template => ({ ...template, owner_id: session.user.id }))
        if (missing.length) {
          const { error: seedError } = await supabase
            .from('whatsapp_greeting_templates')
            .upsert(missing, { onConflict: 'owner_id,slot', ignoreDuplicates: true })
          if (seedError) setNotice('Não foi possível preparar as saudações: ' + seedError.message)
          const refreshed = await supabase
            .from('whatsapp_greeting_templates')
            .select('id,owner_id,slot,body,is_active')
            .order('slot', { ascending: true })
          if (!refreshed.error) loaded = (refreshed.data ?? []) as GreetingTemplate[]
        }
        setGreetingTemplates(loaded)
      }
      if (showMessage) setNotice('Dados atualizados com sucesso.')
    }
    setLoadingData(false)
  }

  useEffect(() => {
    if (session?.user.id) {
      void loadData()
    } else {
      setClients([])
      setLeads([])
      setGreetingTemplates([])
    }
    // loadData is intentionally invoked when the authenticated user changes.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [session?.user.id])

  async function signIn(event: FormEvent) {
    event.preventDefault()
    if (!supabase) return
    setSigningIn(true)
    setAuthError('')
    const { error } = await supabase.auth.signInWithPassword({ email: email.trim(), password })
    if (error) setAuthError(error.message)
    setSigningIn(false)
  }

  async function signOut() {
    if (!supabase) return
    await supabase.auth.signOut()
    setPassword('')
  }

  async function saveClient(id: string, patch: Partial<Pick<Client, 'full_name' | 'email' | 'phone' | 'source' | 'notes' | 'do_not_contact' | 'whatsapp_is_non_client'>>) {
    if (!supabase) return false
    if (patch.full_name !== undefined && !patch.full_name.trim()) {
      setNotice('O nome do cliente não pode ficar vazio.')
      return false
    }
    const { error } = await supabase
      .from('clients')
      .update({ ...patch, updated_at: new Date().toISOString() })
      .eq('id', id)
    if (error) {
      setNotice('Não foi possível salvar o cliente: ' + error.message)
      return false
    }
    if (patch.whatsapp_is_non_client !== undefined) {
      const { error: contactError } = await supabase
        .from('whatsapp_contacts')
        .update({ is_non_client: patch.whatsapp_is_non_client, updated_at: new Date().toISOString() })
        .eq('client_id', id)
      if (contactError) setNotice('Cadastro atualizado, mas não foi possível sincronizar a classificação no WhatsApp: ' + contactError.message)
    }
    setClients(current => current.map(client => client.id === id ? { ...client, ...patch, updated_at: new Date().toISOString() } : client))
    if (patch.whatsapp_is_non_client === undefined) setNotice('Alteração salva.')
    return true
  }

  async function saveLead(id: string, patch: Partial<Pick<Lead, 'status' | 'priority' | 'interest_summary' | 'next_step'>>) {
    if (!supabase) return false
    const { error } = await supabase
      .from('leads')
      .update({ ...patch, updated_at: new Date().toISOString() })
      .eq('id', id)
    if (error) {
      setNotice('Não foi possível salvar o lead: ' + error.message)
      return false
    }
    setLeads(current => current.map(lead => lead.id === id ? { ...lead, ...patch, updated_at: new Date().toISOString() } : lead))
    setNotice('Alteração salva.')
    return true
  }

  function openNewModal() {
    setCreateAsLead(true)
    setNewName('')
    setNewEmail('')
    setNewPhone('')
    setNewSource('manual')
    setNewNotes('')
    setNewFollowUpDate('')
    setShowNewModal(true)
  }

  async function createRecord(event: FormEvent) {
    event.preventDefault()
    if (!supabase || !session?.user.id) return
    const normalizedEmail = normalize(newEmail)
    const normalizedPhone = onlyDigits(newPhone)
    const duplicate = clients.find(client =>
      (normalizedEmail && normalize(client.email ?? '') === normalizedEmail) ||
      (normalizedPhone.length >= 8 && onlyDigits(client.phone ?? '') === normalizedPhone)
    )
    if (duplicate) {
      setNotice(`Já existe um cliente com esse e-mail ou telefone: ${duplicate.full_name}. Abra o cadastro existente para evitar duplicidade.`)
      return
    }

    setSavingNew(true)
    const { data: client, error: clientError } = await supabase
      .from('clients')
      .insert({
        owner_id: session.user.id,
        full_name: newName.trim(),
        email: newEmail.trim() || null,
        phone: newPhone.trim() || null,
        source: newSource || null,
        notes: newNotes.trim() || null,
        consent_email: false,
        consent_whatsapp: false,
        do_not_contact: false,
      })
      .select('id')
      .single()

    if (clientError || !client) {
      setNotice('Não foi possível cadastrar o cliente: ' + (clientError?.message ?? 'registro não retornado'))
      setSavingNew(false)
      return
    }

    if (createAsLead) {
      const { error: leadError } = await supabase.from('leads').insert({
        owner_id: session.user.id,
        client_id: client.id,
        source: newSource || 'manual',
        status: 'novo',
        priority: 'normal',
        received_at: new Date().toISOString(),
        first_contact_due_at: newFollowUpDate ? new Date(newFollowUpDate + 'T12:00:00').toISOString() : null,
      })
      if (leadError) {
        setNotice('Cliente cadastrado, mas não foi possível criar o lead: ' + leadError.message)
      } else {
        setNotice('Cliente e lead cadastrados com sucesso.')
      }
    } else {
      setNotice('Cliente cadastrado com sucesso.')
    }
    setSavingNew(false)
    setShowNewModal(false)
    await loadData()
  }

  async function saveGreetingTemplate(slot: number, body: string, isActive: boolean) {
    if (!supabase || !session?.user.id) return false
    const { data, error } = await supabase
      .from('whatsapp_greeting_templates')
      .update({ body: body.trim(), is_active: isActive, updated_at: new Date().toISOString() })
      .eq('owner_id', session.user.id)
      .eq('slot', slot)
      .select('id,owner_id,slot,body,is_active')
      .single()
    if (error || !data) {
      setNotice('Não foi possível salvar a saudação: ' + (error?.message ?? 'registro não encontrado'))
      return false
    }
    setGreetingTemplates(current => current.map(item => item.slot === slot ? data as GreetingTemplate : item))
    return true
  }

  function openWhatsApp(client: Client, development?: string | null) {
    if (client.do_not_contact) {
      setNotice('Este cliente está marcado como “Não contatar”.')
      return
    }
    const url = buildWhatsAppUrl(client.phone, client.full_name, development, greetingTemplates)
    if (!url) {
      setNotice('Confira o telefone e se a saudação correspondente está ativa.')
      return
    }
    window.open(url, '_blank', 'noopener,noreferrer')
  }

  const clientById = useMemo(() => new Map(clients.map(client => [client.id, client])), [clients])
  const latestLeadByClient = useMemo(() => {
    const result = new Map<string, Lead>()
    for (const lead of leads) {
      if (lead.client_id && !result.has(lead.client_id)) result.set(lead.client_id, lead)
    }
    return result
  }, [leads])

  const combinedRecords = useMemo(() => {
    const leadRows = leads.map(lead => {
      const client = lead.client_id ? clientById.get(lead.client_id) ?? null : null
      return {
        id: `lead:${lead.id}`,
        recordType: 'lead' as const,
        client,
        lead,
        full_name: client?.full_name ?? 'LEAD SEM CLIENTE',
        phone: client?.phone ?? null,
        email: client?.email ?? null,
        source: lead.source ?? client?.source ?? null,
        status: lead.status,
        priority: lead.priority,
        interest_summary: lead.interest_summary,
        next_step: lead.next_step,
        created_at: lead.created_at,
      }
    })
    const clientsWithoutLead = clients
      .filter(client => !leads.some(lead => lead.client_id === client.id))
      .map(client => ({
        id: `client:${client.id}`,
        recordType: 'cliente' as const,
        client,
        lead: null,
        full_name: client.full_name,
        phone: client.phone,
        email: client.email,
        source: client.source,
        status: 'sem_lead',
        priority: '',
        interest_summary: null,
        next_step: null,
        created_at: client.created_at,
      }))
    return [...leadRows, ...clientsWithoutLead]
  }, [clients, leads, clientById])

  const filteredRecords = useMemo(() => {
    const query = normalize(search)
    return combinedRecords
      .filter(record => {
        const matchText = !query || normalize([
          record.full_name, record.email ?? '', record.phone ?? '', record.source ?? '',
          record.interest_summary ?? '', record.next_step ?? '',
        ].join(' ')).includes(query)
        const matchStage = stageFilter === 'all' || record.status === stageFilter
        const matchPriority = priorityFilter === 'all' || record.priority === priorityFilter
        const matchSource = sourceFilter === 'all' || normalize(record.source ?? '') === normalize(sourceFilter)
        const matchType = recordTypeFilter === 'all' || record.recordType === recordTypeFilter
        return matchText && matchStage && matchPriority && matchSource && matchType
      })
      .sort((a, b) => {
        const left = a[sortField] ?? ''
        const right = b[sortField] ?? ''
        const comparison = sortField === 'created_at'
          ? new Date(String(left)).getTime() - new Date(String(right)).getTime()
          : String(left).localeCompare(String(right), 'pt-BR', { numeric: true, sensitivity: 'base' })
        return sortDirection === 'asc' ? comparison : -comparison
      })
  }, [combinedRecords, search, stageFilter, priorityFilter, sourceFilter, recordTypeFilter, sortField, sortDirection])

  async function exportExcel(templateOnly = false) {
    const workbook = new ExcelJS.Workbook()
    workbook.creator = 'Leades'
    workbook.created = new Date()
    const sheet = workbook.addWorksheet('Clientes e Leads')
    const columns = [
      { header: 'Nome', key: 'full_name', width: 30 },
      { header: 'Telefone', key: 'phone', width: 18 },
      { header: 'E-mail', key: 'email', width: 30 },
      { header: 'Origem', key: 'source', width: 20 },
      { header: 'Estado', key: 'status', width: 25 },
      { header: 'Prioridade', key: 'priority', width: 14 },
      { header: 'Interesse', key: 'interest_summary', width: 36 },
      { header: 'Próximo passo', key: 'next_step', width: 32 },
      { header: 'Tipo', key: 'record_type', width: 14 },
      { header: 'Cadastrado em', key: 'created_at', width: 20 },
    ]
    sheet.columns = columns
    const rows = filteredRecords.map(record => ({
      full_name: record.full_name,
      phone: record.phone ?? '',
      email: record.email ?? '',
      source: record.source ?? '',
      status: record.lead ? statusLabel(record.status) : 'Cliente sem lead',
      priority: record.lead ? priorityLabel(record.priority) : '',
      interest_summary: record.interest_summary ?? '',
      next_step: record.next_step ?? '',
      record_type: record.recordType === 'lead' ? 'Lead' : 'Cliente',
      created_at: record.created_at ? new Date(record.created_at) : '',
    }))
    if (!templateOnly) sheet.addRows(rows)
    sheet.getRow(1).height = 26
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } }
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF183A32' } }
    sheet.getRow(1).alignment = { vertical: 'middle' }
    sheet.views = [{ state: 'frozen', ySplit: 1, xSplit: 1 }]
    sheet.autoFilter = { from: 'A1', to: 'J1' }
    if (!templateOnly && rows.length > 0) {
      sheet.eachRow((row, rowNumber) => {
        if (rowNumber > 1) row.alignment = { vertical: 'middle', wrapText: true }
      })
    }
    const output = await workbook.xlsx.writeBuffer()
    const blob = new Blob([Uint8Array.from(output as unknown as Iterable<number>)], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    const url = URL.createObjectURL(blob)
    const anchor = document.createElement('a')
    anchor.href = url
    anchor.download = `leades-clientes-leads-${templateOnly ? 'modelo' : currentFileDate()}.xlsx`
    anchor.click()
    URL.revokeObjectURL(url)
    setNotice(templateOnly ? 'Modelo Excel criado.' : `Planilha exportada com ${rows.length} linha(s).`)
  }

  async function previewImport(file: File) {
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      setNotice('Selecione um arquivo .xlsx do Excel.')
      return
    }
    if (file.size > 12 * 1024 * 1024) {
      setNotice('O arquivo ultrapassa o limite de 12 MB. Divida a planilha em arquivos menores.')
      return
    }
    try {
      const workbook = new ExcelJS.Workbook()
      await workbook.xlsx.load(await file.arrayBuffer(), {
        maxCompressionRatio: 1000,
        maxEntrySize: 20 * 1024 * 1024,
        maxUncompressedSize: 100 * 1024 * 1024,
      })
      const sheet = workbook.worksheets[0]
      if (!sheet || sheet.rowCount < 2) {
        setNotice('A primeira aba precisa ter cabeçalho na primeira linha e pelo menos um registro.')
        return
      }
      if (sheet.rowCount > 501) {
        setNotice('Para manter a importação segura, envie no máximo 500 linhas por vez.')
        return
      }

      const headers = new Map<string, number>()
      const headerRow = sheet.getRow(1)
      for (let index = 1; index <= headerRow.cellCount; index++) {
        const raw = headerRow.getCell(index).text
        const normalized = normalizeHeader(raw)
        if (normalized) headers.set(normalized, index)
      }

      const findColumn = (...names: string[]) => {
        for (const name of names) {
          const value = headers.get(normalizeHeader(name))
          if (value) return value
        }
        return 0
      }
      const cols = {
        name: findColumn('nome', 'nome completo', 'nome do cliente', 'cliente', 'name'),
        email: findColumn('e-mail', 'email', 'correio eletronico'),
        phone: findColumn('telefone', 'celular', 'whatsapp', 'fone'),
        source: findColumn('origem', 'fonte', 'source'),
        notes: findColumn('observacoes', 'observacao', 'notas'),
        doNotContact: findColumn('nao contatar', 'nao ligar', 'bloqueado'),
        status: findColumn('etapa', 'status', 'status do lead'),
        priority: findColumn('prioridade', 'priority'),
        interest: findColumn('interesse', 'resumo do interesse'),
        nextStep: findColumn('proximo passo', 'proxima acao', 'next step'),
      }
      if (!cols.name) {
        setNotice('Não encontrei a coluna obrigatória "Nome". Baixe o modelo Excel para conferir os cabeçalhos.')
        return
      }

      const seen = new Set<string>()
      const candidates: ImportCandidate[] = []
      for (let rowNumber = 2; rowNumber <= sheet.rowCount; rowNumber++) {
        const row = sheet.getRow(rowNumber)
        const cellText = (column: number) => {
          if (!column) return ''
          const cell = row.getCell(column)
          const value = cell.value
          if (value === null || value === undefined) return ''
          if (value instanceof Date) return value.toISOString()
          if (typeof value === 'object' && 'text' in value) return String(value.text ?? '').trim()
          return String(value).trim()
        }
        const fullName = cellText(cols.name)
        const emailValue = cellText(cols.email)
        const phoneValue = cellText(cols.phone)
        const sourceValue = cellText(cols.source)
        const notesValue = cellText(cols.notes)
        const statusValue = cellText(cols.status)
        const priorityValue = cellText(cols.priority)
        const interestValue = cellText(cols.interest)
        const nextStepValue = cellText(cols.nextStep)
        const doNotContactValue = normalize(cellText(cols.doNotContact))
        if (!fullName && !emailValue && !phoneValue) continue
        if (!fullName) {
          candidates.push({
            rowNumber, full_name: '', email: emailValue || null, phone: phoneValue || null,
            source: sourceValue || null, notes: notesValue || null, do_not_contact: null,
            status: null, priority: null, interest_summary: interestValue || null, next_step: nextStepValue || null,
            kind: 'conflict', message: 'Nome obrigatório não informado.', hasLeadData: false,
          })
          continue
        }

        const emailKey = normalize(emailValue)
        const phoneKey = onlyDigits(phoneValue)
        const nameKey = normalize(fullName)
        const identity = emailKey ? `e:${emailKey}` : phoneKey.length >= 8 ? `p:${phoneKey}` : `n:${nameKey}`
        const alreadySeen = seen.has(identity)
        seen.add(identity)

        const emailMatch = emailKey ? clients.find(client => normalize(client.email ?? '') === emailKey) : undefined
        const phoneMatch = phoneKey.length >= 8 ? clients.find(client => onlyDigits(client.phone ?? '') === phoneKey) : undefined
        const nameMatch = clients.find(client => normalize(client.full_name) === nameKey)
        const conflictMatch = emailMatch && phoneMatch && emailMatch.id !== phoneMatch.id
        const existing = emailMatch ?? phoneMatch
        const nameOnlyConflict = !existing && Boolean(nameMatch)
        const foundLead = existing ? latestLeadByClient.get(existing.id) : undefined
        const mappedStatus = statusValue ? mapStatus(statusValue) : null
        const mappedPriority = priorityValue ? mapPriority(priorityValue) : null
        const hasLeadData = Boolean(statusValue || priorityValue || interestValue || nextStepValue)
        let kind: ImportKind = existing ? 'update' : 'new'
        let message = existing ? 'Cliente já existe: atualizar campos informados.' : 'Novo cliente: adicionar à base.'
        if (conflictMatch) {
          kind = 'conflict'
          message = 'E-mail e telefone apontam para clientes diferentes. Revise manualmente.'
        } else if (alreadySeen) {
          kind = 'conflict'
          message = 'Esta identificação aparece mais de uma vez neste arquivo.'
        } else if (nameOnlyConflict && nameMatch) {
          kind = 'conflict'
          message = `Já existe alguém chamado ${nameMatch.full_name}. Inclua e-mail ou telefone para confirmar a correspondência.`
        } else if (hasLeadData && statusValue && !mappedStatus) {
          message += ' Etapa não reconhecida; a etapa atual será mantida.'
        } else if (hasLeadData && priorityValue && !mappedPriority) {
          message += ' Prioridade não reconhecida; a prioridade atual será mantida.'
        }

        candidates.push({
          rowNumber,
          full_name: fullName,
          email: emailValue || null,
          phone: phoneValue || null,
          source: sourceValue || null,
          notes: notesValue || null,
          do_not_contact: cols.doNotContact && doNotContactValue ? ['sim', 'true', '1', 's'].includes(doNotContactValue) : null,
          status: mappedStatus,
          priority: mappedPriority,
          interest_summary: interestValue || null,
          next_step: nextStepValue || null,
          clientId: existing?.id,
          leadId: foundLead?.id,
          kind,
          message,
          hasLeadData,
        })
      }

      if (candidates.length === 0) {
        setNotice('Não encontrei linhas com dados para importar.')
        return
      }
      setImportFileName(file.name)
      setImportPreview(candidates)
    } catch (error) {
      setNotice('Não foi possível ler o arquivo: ' + (error instanceof Error ? error.message : 'arquivo inválido'))
    }
  }

  async function commitImport() {
    if (!supabase || !session?.user.id || !importPreview) return
    setImportBusy(true)
    let createdClients = 0
    let updatedClients = 0
    let createdLeads = 0
    let updatedLeads = 0
    let skipped = 0
    let errors = 0

    for (const row of importPreview) {
      if (row.kind === 'conflict') {
        skipped++
        continue
      }
      let clientId = row.clientId
      const clientPatch: Record<string, unknown> = {}
      if (row.full_name) clientPatch.full_name = row.full_name
      if (row.email) clientPatch.email = row.email
      if (row.phone) clientPatch.phone = row.phone
      if (row.source) clientPatch.source = row.source
      if (row.notes) clientPatch.notes = row.notes
      if (row.do_not_contact !== null) clientPatch.do_not_contact = row.do_not_contact

      if (clientId) {
        const { error } = await supabase.from('clients').update({ ...clientPatch, updated_at: new Date().toISOString() }).eq('id', clientId)
        if (error) {
          errors++
          continue
        }
        updatedClients++
      } else {
        const { data, error } = await supabase
          .from('clients')
          .insert({
            owner_id: session.user.id,
            full_name: row.full_name,
            email: row.email,
            phone: row.phone,
            source: row.source ?? 'importacao_excel',
            notes: row.notes,
            do_not_contact: row.do_not_contact ?? false,
            consent_email: false,
            consent_whatsapp: false,
          })
          .select('id')
          .single()
        if (error || !data) {
          errors++
          continue
        }
        clientId = data.id
        createdClients++
      }

      if (row.hasLeadData && clientId) {
        const leadPatch: Record<string, unknown> = {}
        if (row.status) leadPatch.status = row.status
        if (row.priority) leadPatch.priority = row.priority
        if (row.interest_summary) leadPatch.interest_summary = row.interest_summary
        if (row.next_step) leadPatch.next_step = row.next_step

        if (row.leadId) {
          const { error } = await supabase.from('leads')
            .update({ ...leadPatch, updated_at: new Date().toISOString() })
            .eq('id', row.leadId)
          if (error) errors++
          else updatedLeads++
        } else {
          const { error } = await supabase.from('leads').insert({
            owner_id: session.user.id,
            client_id: clientId,
            source: row.source ?? 'importacao_excel',
            status: row.status ?? 'novo',
            priority: row.priority ?? 'normal',
            interest_summary: row.interest_summary,
            next_step: row.next_step,
            received_at: new Date().toISOString(),
          })
          if (error) errors++
          else createdLeads++
        }
      }
    }

    setImportBusy(false)
    setImportPreview(null)
    await loadData()
    setNotice(`Importação concluída: ${createdClients} clientes novos, ${updatedClients} atualizados, ${createdLeads} leads novos, ${updatedLeads} leads atualizados, ${skipped} ignorados e ${errors} erro(s).`)
  }

  const sourceOptions = Array.from(new Set([...clients.map(client => client.source), ...leads.map(lead => lead.source)].filter((source): source is string => Boolean(source)))).sort()

  if (!isSupabaseConfigured) {
    return (
      <main className="setup-screen">
        <section className="setup-card">
          <div className="brand-icon">L</div>
          <p className="eyebrow">CONFIGURAÇÃO NECESSÁRIA</p>
          <h1>Conecte o Leades ao Supabase</h1>
          <p>Configure as variáveis <code>VITE_SUPABASE_URL</code> e <code>VITE_SUPABASE_PUBLISHABLE_KEY</code> no ambiente de publicação.</p>
          <p className="muted">Use a chave publicável do projeto CRM MRV. Não utilize chaves secretas no navegador.</p>
        </section>
      </main>
    )
  }

  if (authLoading) {
    return <main className="loading-screen"><div className="loader" /><p>Validando acesso seguro…</p></main>
  }

  if (!session) {
    return (
      <main className="login-screen">
        <section className="login-aside">
          <div className="brand-lockup"><span className="brand-icon">L</span><span>LEADES</span></div>
          <div className="login-message">
            <p className="eyebrow">SUA CARTEIRA, ORGANIZADA</p>
            <h1>Clareza para cuidar de cada oportunidade.</h1>
            <p>Uma planilha viva para acompanhar clientes, leads e próximos passos em um só lugar.</p>
          </div>
          <div className="login-foot">AMBIENTE PRIVADO · DADOS PROTEGIDOS POR USUÁRIO</div>
        </section>
        <section className="login-form-area">
          <form className="login-card" onSubmit={signIn}>
            <span className="login-mark">L</span>
            <p className="eyebrow">BEM-VINDO AO LEADES</p>
            <h2>Entrar na sua carteira</h2>
            <p className="muted">Use o e-mail e a senha da sua conta Supabase CRM MRV.</p>
            <label>E-mail
              <input type="email" value={email} onChange={event => setEmail(event.target.value)} required autoComplete="username" />
            </label>
            <label>Senha
              <input type="password" value={password} onChange={event => setPassword(event.target.value)} required autoComplete="current-password" />
            </label>
            {authError && <div className="inline-error" role="alert">{authError}</div>}
            <button className="button primary full" type="submit" disabled={signingIn}>
              {signingIn ? 'Verificando…' : 'Entrar'}
              <span>→</span>
            </button>
            <p className="login-hint">O cadastro de usuários é administrado pelo responsável do CRM. Não há cadastro público.</p>
          </form>
        </section>
      </main>
    )
  }

  return (
    <main className="app-layout">
      <aside className="sidebar">
        <div className="brand-lockup"><span className="brand-icon">L</span><span>LEADES</span></div>
        <div className="sidebar-caption">GESTÃO COMERCIAL</div>
        <button className={!showGreetingSettings && !showConversations ? 'side-link active' : 'side-link'} onClick={() => { setShowGreetingSettings(false); setShowConversations(false) }} title="Clientes e Leads" aria-label="Clientes e Leads">
          <span className="side-symbol">▦</span><span className="side-link-label">Planilha</span>
        </button>
        <button className={showGreetingSettings ? 'side-link active' : 'side-link'} onClick={() => { setShowGreetingSettings(true); setShowConversations(false) }} title="Saudações WhatsApp" aria-label="Saudações WhatsApp">
          <span className="side-symbol">✉</span><span className="side-link-label">WhatsApp</span>
        </button>
        <button className={showConversations ? 'side-link active' : 'side-link'} onClick={() => { setShowGreetingSettings(false); setShowConversations(true) }} title="Conversas WhatsApp" aria-label="Conversas WhatsApp">
          <span className="side-symbol">☏</span><span className="side-link-label">Conversas</span>
        </button>
        <div className="sidebar-note">
          <span className="note-icon">↗</span>
          <strong>Planilha conectada</strong>
          <p>As alterações são salvas diretamente no Supabase.</p>
        </div>
        <div className="sidebar-bottom">
          <div className="account-avatar">{(session.user.email ?? 'U').slice(0, 1).toUpperCase()}</div>
          <div className="account-text">
            <strong>Minha conta</strong>
            <span>{session.user.email}</span>
          </div>
          <button className="signout-button" onClick={() => void signOut()} title="Sair da conta">↗</button>
        </div>
      </aside>

      <section className="workspace">
        <header className="topbar">
          <div>
            <p className="eyebrow">PAINEL DE GESTÃO</p>
            <h1>{showGreetingSettings ? 'Saudações WhatsApp' : showConversations ? 'Conversas WhatsApp' : 'Clientes e Leads'}</h1>
            <p className="topbar-subtitle">{showGreetingSettings ? 'Personalize as mensagens de primeiro contato.' : showConversations ? 'Acompanhe as mensagens recebidas e organize seus contatos.' : 'Todos os registros em uma única planilha.'}</p>
          </div>
          <div className="topbar-actions">
            <span className="connection-pill"><i /> Supabase conectado</span>
            {!showGreetingSettings && !showConversations && <button className="button primary" onClick={openNewModal}>＋ Novo cadastro</button>}
          </div>
        </header>

        <div className="page-content">
          {showGreetingSettings ? (
            <WhatsAppTemplates templates={greetingTemplates} onSave={saveGreetingTemplate} />
          ) : showConversations ? (
            <>
              <WhatsAppAgentControls />
              <WhatsAppConversations ownerId={session.user.id} clients={clients} leads={leads} />
            </>
          ) : (
            <>
          <section className="sheet-panel">
            <div className="sheet-heading">
              <div>
                <div className="section-kicker">BASE OPERACIONAL</div>
                <h2>Planilha de clientes e leads</h2>
                <p>Edite os dados diretamente nas células. Arraste um título para mudar a ordem e a borda para ajustar a largura.</p>
              </div>
              <div className="sheet-tools">
                <label className="file-button">
                  <span>⇧</span> Importar Excel
                  <input type="file" accept=".xlsx" onChange={event => {
                    const file = event.target.files?.[0]
                    if (file) void previewImport(file)
                    event.currentTarget.value = ''
                  }} />
                </label>
                <button className="button secondary" onClick={() => void exportExcel(false)}>↓ Exportar Excel</button>
                <button className="button ghost" onClick={() => void exportExcel(true)}>Modelo .xlsx</button>
                <button className="button ghost reset-columns" onClick={resetColumnWidths} title="Restaurar a ordem e as larguras originais das colunas">↔ Redefinir colunas</button>
              </div>
            </div>

            <div className="sheet-subbar">
              <div className="sheet-summary-counts">
                <span>CLIENTES <b>{clients.length}</b></span>
                <span>LEADS <b>{leads.length}</b></span>
                <span>TOTAL <b>{combinedRecords.length}</b></span>
              </div>
              <div className="sync-note">
                <span className={loadingData ? 'sync-dot busy' : 'sync-dot'} />
                {loadingData ? 'Sincronizando…' : lastSync ? `Atualizado às ${lastSync.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}` : 'Aguardando dados'}
                <button className="refresh-button" onClick={() => void loadData(true)} disabled={loadingData} title="Atualizar dados">↻</button>
              </div>
            </div>

            <div className="filters-row">
              <div className="search-box">
                <span>⌕</span>
                <input value={search} onChange={event => setSearch(event.target.value)} placeholder="Buscar nome, e-mail, telefone…" aria-label="Buscar na planilha" />
                {search && <button onClick={() => setSearch('')} title="Limpar busca">×</button>}
              </div>
              <select value={stageFilter} onChange={event => setStageFilter(event.target.value)} aria-label="Filtrar por estado">
                <option value="all">Todos os estados</option>
                <option value="sem_lead">Cliente sem lead</option>
                {STATUS_OPTIONS.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
              </select>
              <select value={priorityFilter} onChange={event => setPriorityFilter(event.target.value)} aria-label="Filtrar por prioridade">
                <option value="all">Todas as prioridades</option>
                {PRIORITY_OPTIONS.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
              </select>
              <select value={sourceFilter} onChange={event => setSourceFilter(event.target.value)} aria-label="Filtrar por origem">
                <option value="all">Todas as origens</option>
                {sourceOptions.map(source => <option key={source} value={source}>{source}</option>)}
              </select>
              <select value={recordTypeFilter} onChange={event => setRecordTypeFilter(event.target.value)} aria-label="Filtrar tipo de registro">
                <option value="all">Clientes e leads</option>
                <option value="cliente">Somente clientes</option>
                <option value="lead">Somente leads</option>
              </select>
              <select value={sortField} onChange={event => setSortField(event.target.value as typeof sortField)} aria-label="Ordenar por">
                <option value="full_name">Ordenar: nome</option>
                <option value="phone">Ordenar: telefone</option>
                <option value="source">Ordenar: origem</option>
                <option value="status">Ordenar: estado</option>
                <option value="priority">Ordenar: prioridade</option>
                <option value="created_at">Ordenar: cadastro</option>
                <option value="recordType">Ordenar: tipo</option>
              </select>
              <button className="sort-direction" type="button" onClick={() => setSortDirection(current => current === 'asc' ? 'desc' : 'asc')} aria-label={sortDirection === 'asc' ? 'Mudar para ordem descendente' : 'Mudar para ordem ascendente'} title={sortDirection === 'asc' ? 'Ordem ascendente' : 'Ordem descendente'}>
                {sortDirection === 'asc' ? '↑ ASC' : '↓ DESC'}
              </button>
              <div className="result-count"><strong>{filteredRecords.length}</strong> de {combinedRecords.length} registros</div>
            </div>

            {notice && <div className="notice-bar" role="status"><span>✓</span>{notice}<button onClick={() => setNotice('')} aria-label="Fechar aviso">×</button></div>}

            <div className="table-viewport">
              {loadingData ? (
                <div className="table-empty"><div className="loader small" />Carregando sua carteira…</div>
              ) : (
                <table className="data-grid combined-grid">
                  <colgroup>
                    <col style={{ width: columnWidths.index }} />
                    {columnOrder.map(key => <col key={key} style={{ width: columnWidths[key] }} />)}
                  </colgroup>
                  <thead>
                    <tr>
                      <th className="row-index resizable-header" style={{ width: columnWidths.index }}>#<span className="column-resizer" role="separator" aria-orientation="vertical" aria-label="Redimensionar coluna de numeração" title="Arraste para redimensionar" onPointerDown={event => startColumnResize(event, 'index')} /></th>
                      {columnOrder.map(key => (
                        <th
                          key={key}
                          data-column={key}
                          className={`resizable-header${draggedColumn === key ? ' dragging' : ''}${draggedColumn && dropColumn === key && draggedColumn !== key ? ' drop-target' : ''}`}
                          style={{ width: columnWidths[key] }}
                        >
                          <button type="button" className="column-mover" title="Arraste para mudar a ordem (ou use as setas do teclado)" aria-label={`Mover coluna ${COLUMN_LABELS[key]}`} onPointerDown={event => startColumnDrag(event, key)} onKeyDown={event => handleColumnKey(event, key)}>⠿ {COLUMN_LABELS[key]}</button>
                          <span className="column-resizer" role="separator" aria-orientation="vertical" aria-label={`Redimensionar coluna ${COLUMN_LABELS[key]}`} title="Arraste para redimensionar" onPointerDown={event => startColumnResize(event, key)} />
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRecords.map((record, index) => (
                      <tr key={record.id} className={`record-row status-${record.status}`}>
                        <td className="row-index">{index + 1}</td>
                        {columnOrder.map(key => ({
                          name: (
                          <td key="name" className="name-cell">
                            {record.client
                              ? <TextCell value={record.client.full_name} onSave={value => saveClient(record.client!.id, { full_name: value })} />
                              : <span className="missing-client">LEAD SEM CLIENTE VINCULADO</span>}
                          </td>
                          ),
                          whatsapp: (
                          <td key="whatsapp">{record.client
                            ? <button type="button" className="whatsapp-row-button" onClick={() => openWhatsApp(record.client!, record.lead?.interest_summary)} disabled={!record.client.phone || record.client.do_not_contact} title="Abrir WhatsApp com saudação personalizada">WhatsApp ↗</button>
                            : <span className="muted-cell">—</span>}
                          </td>
                          ),
                          phone: (
                          <td key="phone">{record.client ? <div className="phone-cell-editor"><TextCell value={record.client.phone} type="tel" onSave={value => saveClient(record.client!.id, { phone: value || null })} /><label className="wa-non-client-cell" title="Quando marcado, o número deixa de ser tratado como contato comercial"><input type="checkbox" checked={record.client.whatsapp_is_non_client} onChange={event => void saveClient(record.client!.id, { whatsapp_is_non_client: event.target.checked })} /><span>Não é cliente / pessoal</span></label></div> : '—'}</td>
                          ),
                          email: (
                          <td key="email">{record.client ? <TextCell value={record.client.email} type="email" onSave={value => saveClient(record.client!.id, { email: value || null })} /> : '—'}</td>
                          ),
                          source: (
                          <td key="source">{record.client ? <TextCell value={record.client.source} onSave={value => saveClient(record.client!.id, { source: value || null })} /> : record.source ?? '—'}</td>
                          ),
                          status: (
                          <td key="status">{record.lead
                            ? <SelectCell value={record.lead.status} options={STATUS_OPTIONS} onSave={value => saveLead(record.lead!.id, { status: value })} className="stage-select" />
                            : <span className="stage-badge stage-sem-lead">CLIENTE</span>}
                          </td>
                          ),
                          priority: (
                          <td key="priority">{record.lead
                            ? <SelectCell value={record.lead.priority} options={PRIORITY_OPTIONS} onSave={value => saveLead(record.lead!.id, { priority: value })} className={`priority-select priority-${record.lead.priority}`} />
                            : <span className="muted-cell">—</span>}
                          </td>
                          ),
                          interest: (
                          <td key="interest">{record.lead
                            ? <TextCell value={record.lead.interest_summary} placeholder="Adicionar interesse" onSave={value => saveLead(record.lead!.id, { interest_summary: value || null })} />
                            : <span className="muted-cell">—</span>}
                          </td>
                          ),
                          nextStep: (
                          <td key="nextStep">{record.lead
                            ? <TextCell value={record.lead.next_step} placeholder="Definir próximo passo" onSave={value => saveLead(record.lead!.id, { next_step: value || null })} />
                            : <span className="muted-cell">—</span>}
                          </td>
                          ),
                          date: (
                          <td key="date" className="date-cell">{formatDate(record.created_at)}</td>
                          ),
                        } satisfies Record<MovableColumnKey, ReactNode>)[key])}
                      </tr>
                    ))}
                    {filteredRecords.length === 0 && <tr><td colSpan={11}><div className="empty-state"><strong>Nenhum registro encontrado</strong><span>Altere os filtros ou cadastre um novo cliente/lead.</span></div></td></tr>}
                  </tbody>
                </table>
              )}
            </div>

            <div className="sheet-footer">
              <span><i className="saved-indicator" /> Alterações salvas diretamente no banco</span>
              <span>Exibindo {filteredRecords.length} de {combinedRecords.length} registros</span>
            </div>
          </section>

          <footer className="app-footer">
            <span>LEADES · Gestão de carteira</span>
            <span>Conectado ao Supabase CRM MRV · Acesso por usuário</span>
          </footer>
            </>
          )}
        </div>
      </section>

      {showNewModal && (
        <div className="modal-backdrop" role="presentation" onMouseDown={event => { if (event.target === event.currentTarget) setShowNewModal(false) }}>
          <form className="modal-card" onSubmit={createRecord}>
            <div className="modal-heading">
              <div><p className="eyebrow">NOVO CADASTRO</p><h2>{createAsLead ? 'Cadastrar lead' : 'Cadastrar cliente'}</h2></div>
              <button type="button" className="close-button" onClick={() => setShowNewModal(false)}>×</button>
            </div>
            <label>Nome completo<input value={newName} onChange={event => setNewName(event.target.value)} required autoFocus /></label>
            <div className="form-columns">
              <label>Telefone<input type="tel" value={newPhone} onChange={event => setNewPhone(event.target.value)} placeholder="(00) 00000-0000" /></label>
              <label>E-mail<input type="email" value={newEmail} onChange={event => setNewEmail(event.target.value)} placeholder="cliente@email.com" /></label>
            </div>
            <label>Origem
              <select value={newSource} onChange={event => setNewSource(event.target.value)}>
                <option value="manual">Cadastro manual</option>
                <option value="indicacao">Indicação</option>
                <option value="site">Site</option>
                <option value="whatsapp">WhatsApp</option>
                <option value="campanha">Campanha</option>
                <option value="importacao_excel">Importação Excel</option>
              </select>
            </label>
            <label>Observações iniciais<textarea rows={3} value={newNotes} onChange={event => setNewNotes(event.target.value)} placeholder="Anotações sobre o contato…" /></label>
            {createAsLead && <label>Data do próximo contato
              <input type="date" value={newFollowUpDate} onChange={event => setNewFollowUpDate(event.target.value)} />
            </label>}
            <label className="checkbox-line"><input type="checkbox" checked={createAsLead} onChange={event => setCreateAsLead(event.target.checked)} /><span>Também criar uma oportunidade na aba Leads</span></label>
            <p className="modal-note">O cadastro não autoriza mensagens automáticas. Os consentimentos permanecem desativados até serem registrados.</p>
            <div className="modal-actions">
              <button type="button" className="button secondary" onClick={() => setShowNewModal(false)}>Cancelar</button>
              <button type="submit" className="button primary" disabled={savingNew}>{savingNew ? 'Salvando…' : 'Salvar cadastro'}</button>
            </div>
          </form>
        </div>
      )}

      {importPreview && (
        <div className="modal-backdrop" role="presentation" onMouseDown={event => { if (event.target === event.currentTarget && !importBusy) setImportPreview(null) }}>
          <section className="modal-card import-modal">
            <div className="modal-heading">
              <div><p className="eyebrow">IMPORTAÇÃO DE PLANILHA</p><h2>Conferir antes de importar</h2><p className="muted">{importFileName}</p></div>
              <button type="button" className="close-button" onClick={() => setImportPreview(null)} disabled={importBusy}>×</button>
            </div>
            <div className="import-summary">
              <div><strong>{importPreview.filter(row => row.kind === 'new').length}</strong><span>Novos</span></div>
              <div><strong>{importPreview.filter(row => row.kind === 'update').length}</strong><span>Atualizações</span></div>
              <div><strong>{importPreview.filter(row => row.kind === 'conflict').length}</strong><span>Revisar / ignorar</span></div>
            </div>
            <div className="preview-table-wrap">
              <table className="preview-table">
                <thead><tr><th>Linha</th><th>Nome</th><th>E-mail / Telefone</th><th>Ação</th><th>Observação</th></tr></thead>
                <tbody>
                  {importPreview.slice(0, 12).map(row => (
                    <tr key={row.rowNumber}>
                      <td>{row.rowNumber}</td>
                      <td>{row.full_name || '—'}</td>
                      <td>{row.email || row.phone || '—'}</td>
                      <td><span className={`import-tag ${row.kind}`}>{row.kind === 'new' ? 'Novo' : row.kind === 'update' ? 'Atualizar' : 'Ignorar'}</span></td>
                      <td>{row.message}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {importPreview.length > 12 && <p className="preview-more">E mais {importPreview.length - 12} linha(s) na importação.</p>}
            </div>
            <p className="modal-note">Campos vazios não apagam dados existentes. Linhas ambíguas ou repetidas são ignoradas. A importação não remove nenhum registro.</p>
            <div className="modal-actions">
              <button type="button" className="button secondary" onClick={() => setImportPreview(null)} disabled={importBusy}>Cancelar</button>
              <button type="button" className="button primary" onClick={() => void commitImport()} disabled={importBusy || importPreview.every(row => row.kind === 'conflict')}>
                {importBusy ? 'Importando…' : 'Confirmar importação'}
              </button>
            </div>
          </section>
        </div>
      )}
    </main>
  )
}

export default App
