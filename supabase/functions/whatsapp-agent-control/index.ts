import { createClient } from "https://esm.sh/@supabase/supabase-js@2";

const corsHeaders = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Headers": "authorization, x-client-info, apikey, content-type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
};

const json = (body: unknown, status = 200) =>
  new Response(JSON.stringify(body), {
    status,
    headers: { ...corsHeaders, "Content-Type": "application/json" },
  });

const encoder = new TextEncoder();
const hash = async (value: string) => {
  const digest = await crypto.subtle.digest("SHA-256", encoder.encode(value));
  return Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
};
const randomHex = (bytes: number) => {
  const value = crypto.getRandomValues(new Uint8Array(bytes));
  return Array.from(value, (byte) => byte.toString(16).padStart(2, "0")).join("");
};

const supabaseUrl = Deno.env.get("SUPABASE_URL")!;
const anonKey = Deno.env.get("SUPABASE_ANON_KEY")!;
const serviceKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY")!;
const admin = createClient(supabaseUrl, serviceKey, {
  auth: { persistSession: false, autoRefreshToken: false },
});

async function authenticatedUser(request: Request) {
  const header = request.headers.get("Authorization") ?? "";
  const token = header.replace(/^Bearer\s+/i, "").trim();
  if (!token) return null;
  const client = createClient(supabaseUrl, anonKey, {
    global: { headers: { Authorization: `Bearer ${token}` } },
    auth: { persistSession: false, autoRefreshToken: false },
  });
  const { data, error } = await client.auth.getUser(token);
  return error ? null : data.user;
}

async function deviceFromToken(token: string) {
  if (!token || token.length < 40) return null;
  const tokenHash = await hash(token);
  const { data, error } = await admin
    .from("whatsapp_agent_devices")
    .select("id,owner_id,desired_state")
    .eq("token_hash", tokenHash)
    .is("revoked_at", null)
    .maybeSingle();
  return error ? null : data;
}

async function handle(request: Request) {
  if (request.method === "OPTIONS") return new Response("ok", { headers: corsHeaders });
  if (request.method !== "POST") return json({ error: "Método não permitido." }, 405);

  let body: Record<string, unknown>;
  try {
    body = await request.json();
  } catch {
    return json({ error: "Corpo JSON inválido." }, 400);
  }

  const action = String(body.action ?? "");

  if (action === "pair_exchange") {
    const code = String(body.code ?? "").replace(/\D/g, "");
    if (!/^\d{8}$/.test(code)) return json({ error: "Código de vinculação inválido." }, 400);
    const codeHash = await hash(code);
    const now = new Date().toISOString();
    const { data: candidate, error: findError } = await admin
      .from("whatsapp_agent_pairing_codes")
      .select("id,owner_id")
      .eq("code_hash", codeHash)
      .is("used_at", null)
      .gt("expires_at", now)
      .maybeSingle();
    if (findError || !candidate) return json({ error: "Código expirado ou já utilizado. Gere outro no painel." }, 401);

    const { data: consumed, error: consumeError } = await admin
      .from("whatsapp_agent_pairing_codes")
      .update({ used_at: now })
      .eq("id", candidate.id)
      .is("used_at", null)
      .gt("expires_at", now)
      .select("id")
      .maybeSingle();
    if (consumeError || !consumed) return json({ error: "Código já utilizado. Gere outro no painel." }, 409);

    const deviceToken = randomHex(32);
    const tokenHash = await hash(deviceToken);
    await admin
      .from("whatsapp_agent_devices")
      .update({ revoked_at: now, desired_state: "stopped", updated_at: now })
      .eq("owner_id", candidate.owner_id)
      .is("revoked_at", null);

    const { error: insertError } = await admin.from("whatsapp_agent_devices").insert({
      owner_id: candidate.owner_id,
      device_name: "Computador Ubuntu",
      token_hash: tokenHash,
      desired_state: "stopped",
      reported_state: "stopped",
    });
    if (insertError) return json({ error: "Não foi possível registrar este computador." }, 500);

    return json({
      ok: true,
      device_token: deviceToken,
      endpoint_url: `${supabaseUrl}/functions/v1/whatsapp-agent-control`,
    });
  }

  if (action === "poll") {
    const device = await deviceFromToken(String(body.device_token ?? ""));
    if (!device) return json({ error: "Dispositivo não autorizado." }, 401);
    const reported = String(body.reported_state ?? "starting");
    const allowed = ["stopped", "starting", "running", "error", "needs_pairing"];
    const state = allowed.includes(reported) ? reported : "error";
    const lastError = typeof body.last_error === "string" ? body.last_error.slice(0, 500) : null;
    const deviceName = typeof body.device_name === "string" ? body.device_name.slice(0, 100) : "Computador Ubuntu";
    const { data, error } = await admin
      .from("whatsapp_agent_devices")
      .update({
        reported_state: state,
        last_seen_at: new Date().toISOString(),
        last_error: lastError,
        device_name: deviceName,
        updated_at: new Date().toISOString(),
      })
      .eq("id", device.id)
      .select("desired_state")
      .single();
    if (error) return json({ error: "Não foi possível atualizar o status." }, 500);
    return json({ desired_state: data.desired_state, server_time: new Date().toISOString() });
  }

  if (action === "ingest_message") {
    const device = await deviceFromToken(String(body.device_token ?? ""));
    if (!device) return json({ error: "Dispositivo não autorizado." }, 401);

    const chatJid = typeof body.chat_jid === "string" ? body.chat_jid.slice(0, 180) : "";
    const externalId = typeof body.external_message_id === "string" ? body.external_message_id.slice(0, 250) : "";
    const text = typeof body.body === "string" ? body.body.slice(0, 12000) : "";
    if (!chatJid || !externalId || !text.trim()) return json({ error: "Mensagem sem identificador ou texto." }, 400);

    const phone = typeof body.phone_e164 === "string" ? body.phone_e164.slice(0, 24) : null;
    let contactQuery = admin.from("whatsapp_contacts")
      .select("id,is_non_client")
      .eq("owner_id", device.owner_id)
      .eq("chat_jid", chatJid)
      .maybeSingle();
    let { data: contact, error: contactError } = await contactQuery;
    if (contactError) return json({ error: "Não foi possível consultar o contato." }, 500);

    if (!contact && phone) {
      const byPhone = await admin.from("whatsapp_contacts")
        .select("id,is_non_client")
        .eq("owner_id", device.owner_id)
        .eq("phone_e164", phone)
        .maybeSingle();
      if (byPhone.error) return json({ error: "Não foi possível consultar o telefone." }, 500);
      contact = byPhone.data;
    }

    if (contact?.is_non_client) return json({ ok: true, skipped: "contact_marked_non_client" });

    if (!contact) {
      const { data: created, error: createError } = await admin.from("whatsapp_contacts")
        .insert({
          owner_id: device.owner_id,
          chat_jid: chatJid,
          phone_e164: phone,
          phone_jid: typeof body.phone_jid === "string" ? body.phone_jid.slice(0, 180) : null,
          lid: typeof body.lid === "string" ? body.lid.slice(0, 180) : null,
          display_name: typeof body.contact_name === "string" && body.contact_name.trim() ? body.contact_name.trim().slice(0, 160) : (phone ? `Cliente sem nome ${phone}` : "Cliente sem nome"),
        })
        .select("id,is_non_client")
        .single();
      if (createError?.code === "23505") {
        const retry = await admin.from("whatsapp_contacts")
          .select("id,is_non_client")
          .eq("owner_id", device.owner_id)
          .eq("chat_jid", chatJid)
          .maybeSingle();
        if (retry.error || !retry.data) return json({ error: "Conflito ao registrar contato." }, 409);
        contact = retry.data;
      } else if (createError || !created) {
        return json({ error: "Não foi possível registrar o contato." }, 500);
      } else {
        contact = created;
      }
    }

    if (contact.is_non_client) return json({ ok: true, skipped: "contact_marked_non_client" });

    const { error: messageError } = await admin.from("whatsapp_messages_temp").insert({
      owner_id: device.owner_id,
      contact_id: contact.id,
      external_message_id: externalId,
      chat_jid: chatJid,
      lid: typeof body.lid === "string" ? body.lid.slice(0, 180) : null,
      phone_jid: typeof body.phone_jid === "string" ? body.phone_jid.slice(0, 180) : null,
      phone_e164: phone,
      contact_name: typeof body.contact_name === "string" ? body.contact_name.slice(0, 160) : null,
      profile_name: typeof body.profile_name === "string" ? body.profile_name.slice(0, 160) : null,
      message_type: "chat",
      body: text,
      has_media: false,
      occurred_at: typeof body.occurred_at === "string" && !Number.isNaN(Date.parse(body.occurred_at))
        ? new Date(body.occurred_at).toISOString()
        : new Date().toISOString(),
      processing_status: "pending",
      metadata: { source: "whatsapp-web.js", capture_agent: "local-agent-v1" },
    });

    if (messageError?.code === "23505") return json({ ok: true, duplicate: true });
    if (messageError) return json({ error: "Não foi possível salvar a mensagem." }, 500);
    return json({ ok: true, saved: true });
  }

  const user = await authenticatedUser(request);
  if (!user) return json({ error: "Sessão do CRM inválida ou expirada." }, 401);

  if (action === "confirm_contact_association") {
    const contactId = typeof body.contact_id === "string" ? body.contact_id : "";
    const clientId = typeof body.client_id === "string" ? body.client_id : "";
    const uuidPattern = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-8][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;
    if (!uuidPattern.test(contactId) || !uuidPattern.test(clientId)) {
      return json({ error: "Contato ou cliente inválido." }, 400);
    }

    const { data: client, error: clientError } = await admin.from("clients")
      .select("id")
      .eq("id", clientId)
      .eq("owner_id", user.id)
      .is("deleted_at", null)
      .maybeSingle();
    if (clientError) return json({ error: "Não foi possível validar o cliente selecionado." }, 500);
    if (!client) return json({ error: "O cliente selecionado não pertence a esta conta ou não está disponível." }, 404);

    const { data: contact, error: contactError } = await admin.from("whatsapp_contacts")
      .select("id,client_id,is_non_client")
      .eq("id", contactId)
      .eq("owner_id", user.id)
      .maybeSingle();
    if (contactError) return json({ error: "Não foi possível consultar o contato WhatsApp." }, 500);
    if (!contact) return json({ error: "Contato WhatsApp não encontrado nesta conta." }, 404);
    if (contact.is_non_client) return json({ error: "Este contato está classificado como pessoal / não cliente." }, 409);
    if (contact.client_id && contact.client_id !== clientId) {
      return json({ error: "Este contato já está associado a outro cliente. Revise a associação antes de continuar." }, 409);
    }

    if (!contact.client_id) {
      const { data: updatedContact, error: updateContactError } = await admin.from("whatsapp_contacts")
        .update({ client_id: clientId, updated_at: new Date().toISOString() })
        .eq("id", contactId)
        .eq("owner_id", user.id)
        .is("client_id", null)
        .select("id")
        .maybeSingle();
      if (updateContactError) return json({ error: "Não foi possível confirmar a associação do contato." }, 500);
      if (!updatedContact) {
        return json({ error: "O contato foi alterado por outra ação. Atualize a tela e confira a associação." }, 409);
      }
    }

    const { data: matchedMessages, error: messagesError } = await admin.from("whatsapp_messages_temp")
      .update({ processing_status: "matched" })
      .eq("owner_id", user.id)
      .eq("contact_id", contactId)
      .eq("message_type", "chat")
      .eq("processing_status", "pending")
      .select("id");
    if (messagesError) {
      return json({
        error: "O contato foi associado, mas não foi possível atualizar o status das mensagens. Repita a confirmação para concluir.",
        association_saved: true,
      }, 500);
    }

    return json({ ok: true, association_saved: true, matched_messages: matchedMessages?.length ?? 0 });
  }

  if (action === "pair_start") {
    const now = new Date();
    const expiresAt = new Date(now.getTime() + 10 * 60 * 1000).toISOString();
    const code = String(crypto.getRandomValues(new Uint32Array(1))[0] % 100000000).padStart(8, "0");
    const codeHash = await hash(code);
    await admin.from("whatsapp_agent_pairing_codes")
      .update({ used_at: now.toISOString() })
      .eq("owner_id", user.id)
      .is("used_at", null);
    const { error } = await admin.from("whatsapp_agent_pairing_codes").insert({
      owner_id: user.id,
      code_hash: codeHash,
      expires_at: expiresAt,
    });
    if (error) return json({ error: "Não foi possível gerar o código de vinculação." }, 500);
    return json({ ok: true, code, expires_at: expiresAt });
  }

  if (action === "status") {
    const { data, error } = await admin.from("whatsapp_agent_devices")
      .select("id,device_name,desired_state,reported_state,last_seen_at,last_error")
      .eq("owner_id", user.id)
      .is("revoked_at", null)
      .maybeSingle();
    if (error) return json({ error: "Não foi possível consultar o status." }, 500);
    if (!data) return json({ paired: false });
    const online = Boolean(data.last_seen_at && Date.now() - Date.parse(data.last_seen_at) < 20000);
    return json({ paired: true, online, ...data });
  }

  if (action === "command") {
    const desired = body.desired_state;
    if (desired !== "running" && desired !== "stopped") {
      return json({ error: "Comando inválido." }, 400);
    }
    const { data: device, error: findError } = await admin.from("whatsapp_agent_devices")
      .select("id")
      .eq("owner_id", user.id)
      .is("revoked_at", null)
      .maybeSingle();
    if (findError) return json({ error: "Não foi possível localizar o computador." }, 500);
    if (!device) return json({ error: "Vincule o computador Ubuntu primeiro." }, 404);
    const { error } = await admin.from("whatsapp_agent_devices")
      .update({ desired_state: desired, updated_at: new Date().toISOString() })
      .eq("id", device.id);
    if (error) return json({ error: "Não foi possível enviar o comando." }, 500);
    return json({ ok: true, desired_state: desired });
  }

  return json({ error: "Ação não reconhecida." }, 400);
}

Deno.serve(async (request) => {
  try {
    return await handle(request);
  } catch {
    return json({ error: "Erro interno ao processar a solicitação." }, 500);
  }
});
