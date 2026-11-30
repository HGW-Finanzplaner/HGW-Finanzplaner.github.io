export const ADVISOR_IDENTITY_SETTING_KEY = "advisorIdentity";

function clean(value) {
  return String(value || "").trim();
}

export function advisorIdentityKey(value = {}) {
  const identity = value && typeof value === "object" ? value : {};
  const existingKey = clean(identity.key);
  if (existingKey) return existingKey.toLowerCase();
  const tenantId = clean(identity.tenantId || identity.idTokenClaims?.tid).toLowerCase();
  const accountId = clean(identity.accountId || identity.localAccountId || identity.idTokenClaims?.oid || identity.homeAccountId).toLowerCase();
  return tenantId && accountId ? `${tenantId}:${accountId}` : "";
}

export function normalizeMicrosoftAdvisorIdentity(account = {}, options = {}) {
  const tenantId = clean(account.tenantId || account.idTokenClaims?.tid).toLowerCase();
  const accountId = clean(account.localAccountId || account.idTokenClaims?.oid || account.homeAccountId).toLowerCase();
  const key = advisorIdentityKey({ tenantId, accountId });
  if (!key) throw new Error("Das Microsoft-Konto besitzt keine eindeutige Beraterkennung");
  return {
    version: 1,
    key,
    tenantId,
    accountId,
    homeAccountId: clean(account.homeAccountId),
    username: clean(account.username),
    displayName: clean(account.name) || clean(account.username) || "Microsoft-Beraterkonto",
    boundAt: options.boundAt || new Date().toISOString()
  };
}

export function sameAdvisorIdentity(first, second) {
  const firstKey = advisorIdentityKey(first);
  const secondKey = advisorIdentityKey(second);
  return Boolean(firstKey && secondKey && firstKey === secondKey);
}

export function workspaceAdvisorIdentity(workspace = {}) {
  const setting = (workspace.settings || []).find((entry) => entry?.key === ADVISOR_IDENTITY_SETTING_KEY);
  return setting?.value || null;
}

export function advisorIdentityLabel(identity = {}) {
  return clean(identity.displayName) || clean(identity.username) || "Gebundenes Beraterkonto";
}
