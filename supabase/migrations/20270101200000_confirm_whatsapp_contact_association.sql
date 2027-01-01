-- Confirma associação e atualiza mensagens pendentes em uma única transação.
-- A função é chamada exclusivamente pela Edge Function usando service_role.
create or replace function public.confirm_whatsapp_contact_association(
  p_owner_id uuid,
  p_contact_id uuid,
  p_client_id uuid
)
returns jsonb
language plpgsql
security invoker
set search_path = ''
as $$
declare
  v_client_id uuid;
  v_contact_client_id uuid;
  v_is_non_client boolean;
  v_matched_count integer := 0;
begin
  select c.id
    into v_client_id
    from public.clients as c
   where c.id = p_client_id
     and c.owner_id = p_owner_id
     and c.deleted_at is null
   for key share;

  if not found then
    return jsonb_build_object(
      'ok', false,
      'status', 404,
      'error', 'O cliente selecionado não pertence a esta conta ou não está disponível.'
    );
  end if;

  select wc.client_id, wc.is_non_client
    into v_contact_client_id, v_is_non_client
    from public.whatsapp_contacts as wc
   where wc.id = p_contact_id
     and wc.owner_id = p_owner_id
   for update;

  if not found then
    return jsonb_build_object(
      'ok', false,
      'status', 404,
      'error', 'Contato WhatsApp não encontrado nesta conta.'
    );
  end if;

  if v_is_non_client then
    return jsonb_build_object(
      'ok', false,
      'status', 409,
      'error', 'Este contato está classificado como pessoal / não cliente.'
    );
  end if;

  if v_contact_client_id is not null and v_contact_client_id <> p_client_id then
    return jsonb_build_object(
      'ok', false,
      'status', 409,
      'error', 'Este contato já está associado a outro cliente. Revise a associação antes de continuar.'
    );
  end if;

  update public.whatsapp_contacts
     set client_id = p_client_id,
         updated_at = pg_catalog.now()
   where id = p_contact_id
     and owner_id = p_owner_id
     and (client_id is null or client_id = p_client_id);

  update public.whatsapp_messages_temp
     set processing_status = 'matched'
   where owner_id = p_owner_id
     and contact_id = p_contact_id
     and message_type = 'chat'
     and processing_status = 'pending';

  get diagnostics v_matched_count = row_count;

  return jsonb_build_object(
    'ok', true,
    'association_saved', true,
    'matched_messages', v_matched_count
  );
end;
$$;

revoke all on function public.confirm_whatsapp_contact_association(uuid, uuid, uuid) from public;
revoke all on function public.confirm_whatsapp_contact_association(uuid, uuid, uuid) from anon, authenticated;
grant execute on function public.confirm_whatsapp_contact_association(uuid, uuid, uuid) to service_role;
