import { useCallback, useEffect, useState } from 'react'
import { supabase } from './lib/supabase'

type AgentStatus = {
  paired: boolean
  online?: boolean
  device_name?: string
  desired_state?: 'running' | 'stopped'
  reported_state?: 'offline' | 'stopped' | 'starting' | 'running' | 'error' | 'needs_pairing'
  last_seen_at?: string | null
  last_error?: string | null
}

type AgentResponse = {
  ok?: boolean
  paired?: boolean
  code?: string
  expires_at?: string
  desired_state?: 'running' | 'stopped'
  error?: string
} & Partial<AgentStatus>

function stateLabel(status: AgentStatus | null) {
  if (!status?.paired) return 'Computador não vinculado'
  if (!status.online) return 'Agente offline'
  switch (status.reported_state) {
    case 'running': return 'Captura ativa'
    case 'starting': return 'Iniciando captura'
    case 'needs_pairing': return 'WhatsApp precisa de novo pareamento'
    case 'error': return 'Erro na captura'
    default: return 'Captura parada'
  }
}

function dateLabel(value?: string | null) {
  if (!value) return 'Ainda não recebeu sinal'
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return 'Horário indisponível'
  return new Intl.DateTimeFormat('pt-BR', { dateStyle: 'short', timeStyle: 'short' }).format(date)
}

export default function WhatsAppAgentControls() {
  const [status, setStatus] = useState<AgentStatus | null>(null)
  const [pairingCode, setPairingCode] = useState('')
  const [busy, setBusy] = useState(false)
  const [feedback, setFeedback] = useState('')

  const loadStatus = useCallback(async () => {
    if (!supabase) return
    const { data, error } = await supabase.functions.invoke<AgentResponse>('whatsapp-agent-control', {
      body: { action: 'status' },
    })
    if (error) {
      setFeedback('Não foi possível consultar o agente. Verifique a conexão do CRM.')
      return
    }
    if (data?.error) {
      setFeedback(data.error)
      return
    }
    setStatus(data as AgentStatus)
  }, [])

  useEffect(() => {
    void loadStatus()
    const interval = window.setInterval(() => { void loadStatus() }, 10000)
    return () => window.clearInterval(interval)
  }, [loadStatus])

  async function createPairingCode() {
    if (!supabase) return
    setBusy(true)
    setFeedback('')
    setPairingCode('')
    const { data, error } = await supabase.functions.invoke<AgentResponse>('whatsapp-agent-control', {
      body: { action: 'pair_start' },
    })
    if (error || data?.error || !data?.code) {
      setFeedback(data?.error ?? error?.message ?? 'Não foi possível gerar o código.')
    } else {
      setPairingCode(data.code)
      setFeedback('Código válido por 10 minutos. Use-o uma única vez no Ubuntu.')
    }
    setBusy(false)
  }

  async function sendCommand(desired_state: 'running' | 'stopped') {
    if (!supabase) return
    setBusy(true)
    setFeedback('')
    const { data, error } = await supabase.functions.invoke<AgentResponse>('whatsapp-agent-control', {
      body: { action: 'command', desired_state },
    })
    if (error || data?.error) {
      setFeedback(data?.error ?? error?.message ?? 'Não foi possível enviar o comando.')
    } else {
      setFeedback(desired_state === 'running'
        ? 'Comando de início enviado. Aguardando o Ubuntu responder.'
        : 'Comando para parar a captura enviado. A sessão do WhatsApp será preservada.')
      await loadStatus()
    }
    setBusy(false)
  }

  return (
    <section className="wa-agent-control" aria-label="Controle da captura WhatsApp">
      <div className="wa-agent-heading">
        <div>
          <p className="section-kicker">CONEXÃO LOCAL</p>
          <h3>Captura do WhatsApp</h3>
          <p>Controle o programa que funciona no seu computador Ubuntu.</p>
        </div>
        <span className={status?.online ? 'wa-agent-indicator online' : 'wa-agent-indicator'}>
          <span />{stateLabel(status)}
        </span>
      </div>

      {status?.paired ? (
        <>
          <div className="wa-agent-details">
            <span><strong>Computador:</strong> {status.device_name || 'Ubuntu'}</span>
            <span><strong>Último sinal:</strong> {dateLabel(status.last_seen_at)}</span>
          </div>
          {status.last_error && <p className="wa-agent-error">{status.last_error}</p>}
          <div className="wa-agent-actions">
            <button type="button" className="button primary" onClick={() => void sendCommand('running')} disabled={busy || !status.online || status.reported_state === 'running'}>
              ▶ Iniciar captura
            </button>
            <button type="button" className="button secondary" onClick={() => void sendCommand('stopped')} disabled={busy || !status.online || status.reported_state === 'stopped'}>
              ■ Parar captura
            </button>
            <button type="button" className="button secondary" onClick={() => void loadStatus()} disabled={busy}>
              ↻ Verificar status
            </button>
          </div>
          {!status.online && <p className="wa-agent-help">O agente está offline. Abra o computador Ubuntu e confira se o serviço está instalado e iniciado.</p>}
        </>
      ) : (
        <div className="wa-agent-pairing">
          <p>Para controlar a captura pelo painel, vincule este computador uma única vez.</p>
          <button type="button" className="button primary" onClick={() => void createPairingCode()} disabled={busy}>
            {busy ? 'Gerando código…' : 'Vincular computador Ubuntu'}
          </button>
          <button type="button" className="button secondary" onClick={() => void loadStatus()} disabled={busy}>
            ↻ Verificar status
          </button>
          {pairingCode && (
            <div className="wa-agent-code">
              <span>Código de vinculação (uso único)</span>
              <strong>{pairingCode}</strong>
              <p>No Ubuntu, dentro da pasta do laboratório, execute <code>npm run agent:setup</code> e informe este código. Ele expira em 10 minutos.</p>
            </div>
          )}
        </div>
      )}

      {feedback && <p className="wa-agent-feedback" role="status">{feedback}</p>}
      <p className="wa-agent-safety">Parar a captura não desconecta o WhatsApp, não apaga a sessão autenticada e não envia mensagens.</p>
    </section>
  )
}
