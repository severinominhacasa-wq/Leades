import { useEffect, useMemo, useState } from 'react'
import type { FormEvent, KeyboardEvent } from 'react'
import type { Session } from '@supabase/supabase-js'
import ExcelJS from '@andreeewill/exceljs'
import { isSupabaseConfigured, supabase } from './lib/supabase'
import WhatsAppTemplates from './WhatsAppTemplates'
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

type TabName = 'leads' | 'clients'
type ImportKind = 'new' | 'update' | 'conflict'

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

const CLIENT_COLUMNS = [
  { header: 'Nome', key: 'full_name', width: 30 },
  { header: 'E-mail', key: 'email', width: 30 },
  { header: 'Telefone', key: 'phone', width: 18 },
  { header: 'Origem', key: 'source', width: 20 },
  { header: 'Observações', key: 'notes', width: 42 },
  { header: 'Não contatar', key: 'do_not_contact', width: 15 },
  { header: 'Criado em', key: 'created_at', width: 20 },
]

const LEAD_COLUMNS = [
  { header: 'Nome', key: 'full_name', width: 28 },
  { header: 'E-mail', key: 'email', width: 28 },
  { header: 'Telefone', key: 'phone', width: 18 },
  { header: 'Origem', key: 'source', width: 18 },
  { header: 'Etapa', key: 'status', width: 24 },
  { header: 'Prioridade', key: 'priority', width: 14 },
  { header: 'Interesse', key: 'interest_summary', width: 36 },
  { header: 'Próximo passo', key: 'next_step', width: 32 },
  { header: 'Recebido em', key: 'received_at', width: 20 },
]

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
  const [activeTab, setActiveTab] = useState<TabName>('leads')
  const [search, setSearch] = useState('')
  const [stageFilter, setStageFilter] = useState('all')
  const [priorityFilter, setPriorityFilter] = useState('all')
  const [sourceFilter, setSourceFilter] = useState('all')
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
  const [greetingTemplates, setGreetingTemplates] = useState<GreetingTemplate[]>([])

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
        .select('id,owner_id,full_name,email,phone,source,notes,do_not_contact,created_at,updated_at,deleted_at')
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

  async function saveClient(id: string, patch: Partial<Pick<Client, 'full_name' | 'email' | 'phone' | 'source' | 'notes' | 'do_not_contact'>>) {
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
    setClients(current => current.map(client => client.id === id ? { ...client, ...patch, updated_at: new Date().toISOString() } : client))
    setNotice('Alteração salva.')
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
    setCreateAsLead(activeTab === 'leads')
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

  const filteredClients = useMemo(() => {
    const query = normalize(search)
    return clients.filter(client => {
      const matchText = !query || normalize([
        client.full_name, client.email ?? '', client.phone ?? '', client.source ?? '', client.notes ?? '',
      ].join(' ')).includes(query)
      const matchSource = sourceFilter === 'all' || (client.source ?? '').toLowerCase() === sourceFilter
      return matchText && matchSource
    })
  }, [clients, search, sourceFilter])

  const filteredLeads = useMemo(() => {
    const query = normalize(search)
    return leads.filter(lead => {
      const client = lead.client_id ? clientById.get(lead.client_id) : undefined
      const matchText = !query || normalize([
        client?.full_name ?? '', client?.email ?? '', client?.phone ?? '', lead.source, lead.interest_summary ?? '', lead.next_step ?? '',
      ].join(' ')).includes(query)
      const matchStage = stageFilter === 'all' || lead.status === stageFilter
      const matchPriority = priorityFilter === 'all' || lead.priority === priorityFilter
      return matchText && matchStage && matchPriority
    })
  }, [leads, clientById, search, stageFilter, priorityFilter])

  const visibleCount = activeTab === 'leads' ? filteredLeads.length : filteredClients.length

  async function exportExcel(templateOnly = false) {
    const workbook = new ExcelJS.Workbook()
    workbook.creator = 'Leades'
    workbook.created = new Date()
    const isLeadTab = activeTab === 'leads'
    const sheet = workbook.addWorksheet(isLeadTab ? 'Leads' : 'Clientes')
    const columns = isLeadTab ? LEAD_COLUMNS : CLIENT_COLUMNS
    sheet.columns = columns
    const rows = isLeadTab
      ? filteredLeads.map(lead => {
          const client = lead.client_id ? clientById.get(lead.client_id) : undefined
          return {
            full_name: client?.full_name ?? 'Lead sem cliente',
            email: client?.email ?? '',
            phone: client?.phone ?? '',
            source: lead.source ?? '',
            status: statusLabel(lead.status),
            priority: priorityLabel(lead.priority),
            interest_summary: lead.interest_summary ?? '',
            next_step: lead.next_step ?? '',
            received_at: lead.received_at ? new Date(lead.received_at) : '',
          }
        })
      : filteredClients.map(client => ({
          full_name: client.full_name,
          email: client.email ?? '',
          phone: client.phone ?? '',
          source: client.source ?? '',
          notes: client.notes ?? '',
          do_not_contact: client.do_not_contact ? 'Sim' : 'Não',
          created_at: client.created_at ? new Date(client.created_at) : '',
        }))

    if (!templateOnly) sheet.addRows(rows)
    sheet.getRow(1).height = 26
    sheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } }
    sheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF183A32' } }
    sheet.getRow(1).alignment = { vertical: 'middle' }
    sheet.views = [{ state: 'frozen', ySplit: 1, xSplit: 1 }]
    sheet.autoFilter = { from: 'A1', to: `${String.fromCharCode(64 + columns.length)}1` }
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
    anchor.download = `leades-${isLeadTab ? 'leads' : 'clientes'}-${templateOnly ? 'modelo' : currentFileDate()}.xlsx`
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

  const activeClients = clients.length
  const activeLeads = leads.filter(lead => !['convertido', 'perdido', 'arquivado'].includes(lead.status)).length
  const pendingLeads = leads.filter(lead => ['novo', 'aceite_pendente'].includes(lead.status)).length
  const overdueLeads = leads.filter(lead => lead.first_contact_due_at && !lead.first_contact_at && new Date(lead.first_contact_due_at).getTime() < Date.now()).length
  const sourceOptions = Array.from(new Set(clients.map(client => client.source).filter((source): source is string => Boolean(source)))).sort()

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
        <button className={activeTab === 'leads' && !showGreetingSettings ? 'side-link active' : 'side-link'} onClick={() => { setShowGreetingSettings(false); setActiveTab('leads'); setSearch('') }}>
          <span className="side-symbol">◈</span> Leads <b>{leads.length}</b>
        </button>
        <button className={activeTab === 'clients' && !showGreetingSettings ? 'side-link active' : 'side-link'} onClick={() => { setShowGreetingSettings(false); setActiveTab('clients'); setSearch('') }}>
          <span className="side-symbol">▦</span> Clientes <b>{clients.length}</b>
        </button>
        <button className={showGreetingSettings ? 'side-link active' : 'side-link'} onClick={() => setShowGreetingSettings(true)}>
          <span className="side-symbol">✉</span> Saudações WhatsApp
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
            <h1>{showGreetingSettings ? 'Saudações WhatsApp' : activeTab === 'leads' ? 'Leads' : 'Clientes'}</h1>
            <p className="topbar-subtitle">{showGreetingSettings ? 'Personalize as mensagens de primeiro contato.' : 'Sua carteira comercial em formato de planilha.'}</p>
          </div>
          <div className="topbar-actions">
            <span className="connection-pill"><i /> Supabase conectado</span>
            {!showGreetingSettings && <button className="button primary" onClick={openNewModal}>＋ {activeTab === 'leads' ? 'Novo lead' : 'Novo cliente'}</button>}
          </div>
        </header>

        <div className="page-content">
          {showGreetingSettings ? (
            <WhatsAppTemplates templates={greetingTemplates} onSave={saveGreetingTemplate} />
          ) : (
            <>
          <section className="metrics-grid">
            <article className="metric-card">
              <div className="metric-icon green">▦</div>
              <div><span>Clientes ativos</span><strong>{activeClients}</strong><small>Cadastros na carteira</small></div>
            </article>
            <article className="metric-card">
              <div className="metric-icon blue">◈</div>
              <div><span>Leads em andamento</span><strong>{activeLeads}</strong><small>Oportunidades não encerradas</small></div>
            </article>
            <article className="metric-card">
              <div className="metric-icon amber">◷</div>
              <div><span>Novos leads</span><strong>{pendingLeads}</strong><small>Aguardando primeiro avanço</small></div>
            </article>
            <article className="metric-card">
              <div className="metric-icon red">!</div>
              <div><span>Retornos atrasados</span><strong>{overdueLeads}</strong><small>Primeiro contato vencido</small></div>
            </article>
          </section>

          <section className="sheet-panel">
            <div className="sheet-heading">
              <div>
                <div className="section-kicker">BASE OPERACIONAL</div>
                <h2>{activeTab === 'leads' ? 'Planilha de leads' : 'Planilha de clientes'}</h2>
                <p>{activeTab === 'leads' ? 'Edite a etapa, prioridade e próximo passo direto nas células.' : 'Edite dados de contato e origem sem abrir outra tela.'}</p>
              </div>
              <div className="sheet-tools">
                <label className="file-button">
                  <span>⇧</span> Importar Excel
                  <input
                    type="file"
                    accept=".xlsx"
                    onChange={event => {
                      const file = event.target.files?.[0]
                      if (file) void previewImport(file)
                      event.currentTarget.value = ''
                    }}
                  />
                </label>
                <button className="button secondary" onClick={() => void exportExcel(false)}>↓ Exportar Excel</button>
                <button className="button ghost" onClick={() => void exportExcel(true)}>Modelo .xlsx</button>
              </div>
            </div>

            <div className="sheet-subbar">
              <div className="sheet-tabs">
                <button className={activeTab === 'leads' ? 'sheet-tab active' : 'sheet-tab'} onClick={() => { setActiveTab('leads'); setStageFilter('all'); setPriorityFilter('all') }}>
                  Leads <span>{leads.length}</span>
                </button>
                <button className={activeTab === 'clients' ? 'sheet-tab active' : 'sheet-tab'} onClick={() => { setActiveTab('clients'); setSourceFilter('all') }}>
                  Clientes <span>{clients.length}</span>
                </button>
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
              {activeTab === 'leads' ? (
                <>
                  <select value={stageFilter} onChange={event => setStageFilter(event.target.value)} aria-label="Filtrar por etapa">
                    <option value="all">Todas as etapas</option>
                    {STATUS_OPTIONS.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
                  </select>
                  <select value={priorityFilter} onChange={event => setPriorityFilter(event.target.value)} aria-label="Filtrar por prioridade">
                    <option value="all">Todas as prioridades</option>
                    {PRIORITY_OPTIONS.map(([key, label]) => <option key={key} value={key}>{label}</option>)}
                  </select>
                </>
              ) : (
                <select value={sourceFilter} onChange={event => setSourceFilter(event.target.value)} aria-label="Filtrar por origem">
                  <option value="all">Todas as origens</option>
                  {sourceOptions.map(source => <option key={source} value={source}>{source}</option>)}
                </select>
              )}
              <div className="result-count"><strong>{visibleCount}</strong> registro(s)</div>
            </div>

            {notice && <div className="notice-bar" role="status"><span>✓</span>{notice}<button onClick={() => setNotice('')} aria-label="Fechar aviso">×</button></div>}

            <div className="table-viewport">
              {loadingData ? (
                <div className="table-empty"><div className="loader small" />Carregando sua carteira…</div>
              ) : activeTab === 'leads' ? (
                <table className="data-grid">
                  <thead>
                    <tr>
                      <th className="row-index">#</th>
                      <th>Cliente</th>
                      <th>Telefone</th>
                      <th>E-mail</th>
                      <th>Etapa CRM</th>
                      <th>Prioridade</th>
                      <th>Interesse</th>
                      <th>Próximo passo</th>
                      <th>Recebido</th>
                      <th>Retorno</th>
                      <th>WhatsApp</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredLeads.map((lead, index) => {
                      const client = lead.client_id ? clientById.get(lead.client_id) : undefined
                      return (
                        <tr key={lead.id}>
                          <td className="row-index">{index + 1}</td>
                          <td className="name-cell">
                            {client ? (
                              <TextCell value={client.full_name} onSave={value => saveClient(client.id, { full_name: value })} />
                            ) : <span className="missing-client">Lead sem cliente vinculado</span>}
                          </td>
                          <td>{client ? <TextCell value={client.phone} type="tel" onSave={value => saveClient(client.id, { phone: value || null })} /> : '—'}</td>
                          <td>{client ? <TextCell value={client.email} type="email" onSave={value => saveClient(client.id, { email: value || null })} /> : '—'}</td>
                          <td><SelectCell value={lead.status} options={STATUS_OPTIONS} onSave={value => saveLead(lead.id, { status: value })} className="stage-select" /></td>
                          <td><SelectCell value={lead.priority} options={PRIORITY_OPTIONS} onSave={value => saveLead(lead.id, { priority: value })} className={`priority-select priority-${lead.priority}`} /></td>
                          <td><TextCell value={lead.interest_summary} placeholder="Adicionar interesse" onSave={value => saveLead(lead.id, { interest_summary: value || null })} /></td>
                          <td><TextCell value={lead.next_step} placeholder="Definir próximo passo" onSave={value => saveLead(lead.id, { next_step: value || null })} /></td>
                          <td className="date-cell">{formatDate(lead.received_at)}</td>
                          <td className="date-cell">{formatDate(lead.first_contact_due_at)}</td>
                          <td><button type="button" className="whatsapp-row-button" onClick={() => client && openWhatsApp(client, lead.interest_summary)} disabled={!client || !client.phone || client.do_not_contact} title="Abrir WhatsApp com saudação personalizada">WhatsApp ↗</button></td>
                        </tr>
                      )
                    })}
                    {filteredLeads.length === 0 && <tr><td colSpan={11}><div className="empty-state"><strong>Nenhum lead encontrado</strong><span>Altere os filtros ou cadastre um novo lead.</span></div></td></tr>}
                  </tbody>
                </table>
              ) : (
                <table className="data-grid">
                  <thead>
                    <tr>
                      <th className="row-index">#</th>
                      <th>Nome completo</th>
                      <th>Telefone</th>
                      <th>E-mail</th>
                      <th>Origem</th>
                      <th>Lead vinculado</th>
                      <th>Observações</th>
                      <th>Não contatar</th>
                      <th>Cadastrado</th>
                      <th>WhatsApp</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredClients.map((client, index) => {
                      const linkedLead = latestLeadByClient.get(client.id)
                      return (
                        <tr key={client.id}>
                          <td className="row-index">{index + 1}</td>
                          <td className="name-cell"><TextCell value={client.full_name} onSave={value => saveClient(client.id, { full_name: value })} /></td>
                          <td><TextCell value={client.phone} type="tel" onSave={value => saveClient(client.id, { phone: value || null })} /></td>
                          <td><TextCell value={client.email} type="email" onSave={value => saveClient(client.id, { email: value || null })} /></td>
                          <td><TextCell value={client.source} onSave={value => saveClient(client.id, { source: value || null })} /></td>
                          <td>{linkedLead ? <span className={`stage-badge stage-${linkedLead.status}`}>{statusLabel(linkedLead.status)}</span> : <span className="muted-cell">Sem lead</span>}</td>
                          <td><TextCell value={client.notes} placeholder="Adicionar observação" onSave={value => saveClient(client.id, { notes: value || null })} /></td>
                          <td><ToggleCell checked={client.do_not_contact} onSave={value => saveClient(client.id, { do_not_contact: value })} /></td>
                          <td className="date-cell">{formatDate(client.created_at)}</td>
                          <td><button type="button" className="whatsapp-row-button" onClick={() => openWhatsApp(client, linkedLead?.interest_summary)} disabled={!client.phone || client.do_not_contact} title="Abrir WhatsApp com saudação personalizada">WhatsApp ↗</button></td>
                        </tr>
                      )
                    })}
                    {filteredClients.length === 0 && <tr><td colSpan={10}><div className="empty-state"><strong>Nenhum cliente encontrado</strong><span>Altere a busca ou cadastre um novo cliente.</span></div></td></tr>}
                  </tbody>
                </table>
              )}
            </div>

            <div className="sheet-footer">
              <span><i className="saved-indicator" /> Alterações salvas diretamente no banco</span>
              <span>Exibindo {visibleCount} de {activeTab === 'leads' ? leads.length : clients.length} registros</span>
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
