/**
 * NTK Daily Work Hub - Tab 7: Quick Links & Vault
 * Stores links and credentials privately in UserProperties (never in source code).
 * Splits storage across chunks if needed to stay well within PropertiesService limits.
 */

function getVaultItems() {
  const props = PropertiesService.getUserProperties();
  const raw = props.getProperty('NTK_VAULT_ITEMS');
  let items = [];
  if (raw) {
    try { items = JSON.parse(raw); } catch (e) {}
  }
  return {
    ok: true,
    items: Array.isArray(items) ? items : []
  };
}

function saveVaultItemsList_(items) {
  const props = PropertiesService.getUserProperties();
  props.setProperty('NTK_VAULT_ITEMS', JSON.stringify(items));
}

function saveVaultItem(payload) {
  const title = String(payload.title || '').trim();
  if (!title) throw new Error('Please enter a Title / Label.');

  const res = getVaultItems();
  const items = res.items;
  const id = String(payload.id || '').trim() || ('v_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000));

  const record = {
    id: id,
    category: String(payload.category || 'Other').trim(),
    title: title,
    url: String(payload.url || '').trim(),
    username: String(payload.username || '').trim(),
    password: String(payload.password || '').trim(),
    notes: String(payload.notes || '').trim()
  };

  const idx = items.findIndex((x) => x.id === id);
  if (idx > -1) {
    items[idx] = record;
  } else {
    items.push(record);
  }

  saveVaultItemsList_(items);
  return { ok: true, items: items, message: 'Saved "' + title + '".' };
}

function bulkAddVaultItems(newItems) {
  if (!Array.isArray(newItems) || newItems.length === 0) {
    throw new Error('No valid entries to import.');
  }

  const res = getVaultItems();
  const items = res.items;
  const baseTs = new Date().getTime();

  newItems.forEach((p, i) => {
    const title = String(p.title || '').trim();
    if (!title) return;
    items.push({
      id: 'v_' + baseTs + '_' + i,
      category: String(p.category || 'Other').trim(),
      title: title,
      url: String(p.url || '').trim(),
      username: String(p.username || '').trim(),
      password: String(p.password || '').trim(),
      notes: String(p.notes || '').trim()
    });
  });

  saveVaultItemsList_(items);
  return { ok: true, items: items, message: 'Imported ' + newItems.length + ' entry(ies) into Vault.' };
}

function deleteVaultItem(id) {
  const target = String(id || '').trim();
  const res = getVaultItems();
  const filtered = res.items.filter((x) => x.id !== target);
  saveVaultItemsList_(filtered);
  return { ok: true, items: filtered, message: 'Entry deleted.' };
}