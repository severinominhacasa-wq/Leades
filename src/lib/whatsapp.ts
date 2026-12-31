export type GreetingTemplate = {
  id: string
  owner_id: string
  slot: number
  body: string
  is_active: boolean
}

export const DEFAULT_GREETING_TEMPLATES = [
  { slot: 1, body: 'Olá, {nome}! Tudo bem? Aqui é Severino, da equipe MRV. Vi seu interesse no empreendimento {empreendimento}. Gostaria de ajudar você com as opções de financiamento pela Caixa. Podemos conversar?', is_active: true },
  { slot: 2, body: 'Olá, {nome}! Como vai? Sou Severino, consultor da MRV. Estou entrando em contato para ajudar você a encontrar as melhores condições para conquistar seu apartamento no empreendimento {empreendimento}. Podemos conversar?', is_active: true },
  { slot: 3, body: 'Oi, {nome}! Tudo bem? Aqui é Severino, da MRV. Vi que você demonstrou interesse no empreendimento {empreendimento}. Posso ajudar você a entender como funciona o financiamento pela Caixa Econômica Federal.', is_active: true },
  { slot: 4, body: 'Olá, {nome}! Seja bem-vindo(a)! Sou Severino, da equipe MRV. Gostaria de apresentar as oportunidades do empreendimento {empreendimento} e ajudar você a dar o primeiro passo para conquistar seu apartamento.', is_active: true },
  { slot: 5, body: 'Oi, {nome}! Tudo certo? Aqui é Severino, da MRV. Estou passando para saber se você ainda tem interesse em conhecer as condições de financiamento do empreendimento {empreendimento}. Estou à disposição para ajudar!', is_active: true },
] as const

export function greetingSlotForPhone(phone: string | null | undefined): number | null {
  const digits = (phone ?? '').replace(/\D/g, '')
  if (!digits) return null
  const last = Number(digits.slice(-1))
  if (last === 0 || last === 5) return 1
  if (last === 1 || last === 6) return 2
  if (last === 2 || last === 7) return 3
  if (last === 3 || last === 8) return 4
  if (last === 4 || last === 9) return 5
  return null
}

export function buildWhatsAppUrl(
  phone: string | null | undefined,
  fullName: string | null | undefined,
  development: string | null | undefined,
  templates: GreetingTemplate[],
): string | null {
  const rawDigits = (phone ?? '').replace(/\D/g, '')
  const number = rawDigits.length === 10 || rawDigits.length === 11
    ? '55' + rawDigits
    : rawDigits.startsWith('55') && (rawDigits.length === 12 || rawDigits.length === 13)
      ? rawDigits
      : null
  if (!number) return null

  const slot = greetingSlotForPhone(rawDigits)
  const template = templates.find(item => item.slot === slot && item.is_active)
  if (!template) return null

  const firstName = (fullName ?? '').trim().split(/\s+/)[0]
  const greeting = firstName
    ? template.body.replaceAll('{nome}', firstName)
    : template.body.replaceAll('{nome}', '').replace(/\s+([,!.?])/g, '$1').replace(/\s{2,}/g, ' ').trim()
  const message = greeting.replaceAll('{empreendimento}', (development ?? '').trim() || 'de seu interesse')
  return 'https://wa.me/' + number + '?text=' + encodeURIComponent(message)
}
