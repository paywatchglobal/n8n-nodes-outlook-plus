import { readFileSync, statSync } from 'node:fs';

/**
 * Workflow-bound workload identities: the identity registry.
 *
 * Shared code: keep this file identical in every package that ships the
 * paywatchWorkloadIdentityApi credential.
 *
 * Setting: n8n runs on Kubernetes with Azure workload identity, and several Entra managed
 * identities are federated to the n8n pods' ServiceAccount, so the pod could act as any of them.
 * A client ID is not a secret: if a credential could name any client ID, anyone able to create a
 * credential could act as any identity. The registry closes that gap. It is a JSON file the
 * operator writes (for example from Terraform) and mounts read-only into the pods; nothing in the
 * n8n UI can change it. Per identity it lists the client ID, the n8n workflows allowed to use it,
 * and per resource type the accounts or mailboxes it may be pointed at:
 *
 *   {
 *     "version": 1,
 *     "tenantId": "<uuid>",
 *     "identities": {
 *       "<name>": {
 *         "clientId": "<uuid>",
 *         "workflowIds": ["<n8n workflow id>"],
 *         "cosmos": { "endpoints": ["https://<account>.documents.azure.com:443/"] },
 *         "blob": { "endpoints": ["https://<account>.blob.core.windows.net/"] },
 *         "mail": { "mailboxes": ["<address>"] }
 *       }
 *     }
 *   }
 *
 * A token is only issued when ALL of these hold:
 *   - the registry file is configured and valid,
 *   - the credential names an identity that exists in the registry,
 *   - the running workflow's ID is bound to that identity,
 *   - the requested resource type and account/mailbox are granted to that identity,
 *   - the token scope is the one allowed for that resource type.
 * Azure RBAC (and, for mail, Exchange RBAC for Applications) on the identity remains the real
 * permission boundary; these checks stop one workflow from borrowing another workflow's identity.
 * Nothing here relies on the code or the registry being secret.
 */

export const BINDINGS_FILE_ENV = 'N8N_WORKLOAD_IDENTITY_REGISTRY_FILE';
export const CREDENTIAL_NAME = 'paywatchWorkloadIdentityApi';

export type Resource = 'cosmos' | 'blob' | 'mail';

/** The only token scope each resource type may request. */
export const RESOURCE_SCOPES: Record<Resource, string> = {
	cosmos: 'https://cosmos.azure.com/.default',
	blob: 'https://storage.azure.com/.default',
	mail: 'https://graph.microsoft.com/.default',
};

const RESOURCE_LABELS: Record<Resource, string> = {
	cosmos: 'Cosmos DB',
	blob: 'Blob Storage',
	mail: 'Mail',
};

// Key of the granted list in the registry JSON.
const LIST_KEYS: Record<Resource, string> = {
	cosmos: 'endpoints',
	blob: 'endpoints',
	mail: 'mailboxes',
};

// Exact (normalised) form the registry must use.
const ENTRY_PATTERNS: Record<Resource, RegExp> = {
	cosmos: /^https:\/\/[a-z0-9][a-z0-9-]{1,48}\.documents\.azure\.com:443\/$/,
	blob: /^https:\/\/[a-z0-9]{3,24}\.blob\.core\.windows\.net\/$/,
	mail: /^[a-z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)+$/,
};

export interface ResourceGrant {
	/** Granted accounts (cosmos, blob) or mailboxes (mail), normalised. */
	endpoints: string[];
}

export interface IdentityBinding {
	clientId: string;
	workflowIds: string[];
	cosmos?: ResourceGrant;
	blob?: ResourceGrant;
	mail?: ResourceGrant;
}

export interface BindingRegistry {
	version: 1;
	tenantId: string;
	identities: Record<string, IdentityBinding>;
}

// Generic on purpose: no naming convention is imposed. Cannot start with '_' (no __proto__).
const IDENTITY_NAME = /^[A-Za-z0-9][A-Za-z0-9_.-]{0,127}$/;
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const WORKFLOW_ID = /^[A-Za-z0-9]{1,64}$/;

export class IdentityBindingError extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'IdentityBindingError';
	}
}

const fail = (message: string): never => {
	throw new IdentityBindingError(message);
};

const isStringArray = (value: unknown): value is string[] =>
	Array.isArray(value) && value.every((v) => typeof v === 'string');

const hasOwn = (obj: object, key: string): boolean =>
	Object.prototype.hasOwnProperty.call(obj, key);

function parseGrant(name: string, resource: Resource, value: unknown): ResourceGrant {
	const key = LIST_KEYS[resource];
	const list = (value as Record<string, unknown> | null)?.[key];
	if (!isStringArray(list) || list.length === 0) {
		fail(`Identity ${name} ${resource}.${key} must be a non-empty string array`);
	}
	for (const e of list as string[]) {
		if (!ENTRY_PATTERNS[resource].test(e)) {
			fail(`Identity ${name} has an invalid ${RESOURCE_LABELS[resource]} entry "${e}"`);
		}
	}
	return { endpoints: [...(list as string[])] };
}

/** Validate an untrusted parsed registry. Throws on anything unexpected rather than guessing. */
export function parseRegistry(raw: unknown): BindingRegistry {
	if (!raw || typeof raw !== 'object') fail('Identity registry is not a JSON object');
	const { version, tenantId, identities } = raw as Record<string, unknown>;
	if (version !== 1) fail(`Unsupported identity registry version ${String(version)}`);
	if (typeof tenantId !== 'string' || !UUID.test(tenantId))
		fail('Identity registry tenantId is not a UUID');
	if (!identities || typeof identities !== 'object' || Array.isArray(identities)) {
		fail('Identity registry "identities" must be an object');
	}

	const parsed: Record<string, IdentityBinding> = {};
	const workflowOwner = new Map<string, string>();

	for (const [name, value] of Object.entries(identities as Record<string, unknown>)) {
		if (!IDENTITY_NAME.test(name)) fail(`Invalid identity name "${name}"`);
		if (!value || typeof value !== 'object') fail(`Identity ${name} is not an object`);
		const entry = value as Record<string, unknown>;
		// Grants for resource types this package does not know (added by newer packages) are
		// ignored: they give nothing here, and rejecting them would break older node versions.
		const { clientId, workflowIds } = entry;

		if (typeof clientId !== 'string' || !UUID.test(clientId))
			fail(`Identity ${name} has an invalid clientId`);
		if (!isStringArray(workflowIds) || workflowIds.length === 0) {
			fail(`Identity ${name} must list at least one workflow ID`);
		}
		for (const id of workflowIds as string[]) {
			if (!WORKFLOW_ID.test(id)) fail(`Identity ${name} has an invalid workflow ID "${id}"`);
			const owner = workflowOwner.get(id);
			if (owner) fail(`Workflow ${id} is bound to both ${owner} and ${name}`);
			workflowOwner.set(id, name);
		}

		const binding: IdentityBinding = {
			clientId: clientId as string,
			workflowIds: [...(workflowIds as string[])],
		};
		for (const resource of Object.keys(RESOURCE_SCOPES) as Resource[]) {
			if (hasOwn(entry, resource) && entry[resource] !== undefined) {
				binding[resource] = parseGrant(name, resource, entry[resource]);
			}
		}
		parsed[name] = binding;
	}

	return { version: 1, tenantId: tenantId as string, identities: parsed };
}

// Re-read the file only when it changes (ConfigMap updates swap the mounted file).
let cache: { path: string; mtimeMs: number; size: number; registry: BindingRegistry } | undefined;

export function loadRegistry(path = process.env[BINDINGS_FILE_ENV]): BindingRegistry {
	if (!path) {
		fail(
			`Workload identity is not configured on this n8n instance (${BINDINGS_FILE_ENV} is not set)`,
		);
	}
	const file = path as string;
	let stat;
	try {
		stat = statSync(file);
	} catch {
		return fail('The identity registry file cannot be read');
	}
	if (cache && cache.path === file && cache.mtimeMs === stat.mtimeMs && cache.size === stat.size) {
		return cache.registry;
	}
	let raw: unknown;
	try {
		raw = JSON.parse(readFileSync(file, 'utf8'));
	} catch {
		return fail('The identity registry file is not valid JSON');
	}
	const registry = parseRegistry(raw);
	cache = { path: file, mtimeMs: stat.mtimeMs, size: stat.size, registry };
	return registry;
}

/** True once the instance has a registry: legacy self-service identity modes are then refused. */
export function registryConfigured(): boolean {
	return Boolean(process.env[BINDINGS_FILE_ENV]);
}

export interface AuthorizedIdentity {
	identity: string;
	clientId: string;
	tenantId: string;
	resource: Resource;
	/** Accounts or mailboxes of `resource` granted to the identity. */
	endpoints: string[];
}

/** Check that `workflowId` may use `identity` for `resource`. Returns the binding or throws. */
export function authorize(
	registry: BindingRegistry,
	identity: string,
	workflowId: string | undefined,
	resource: Resource,
): AuthorizedIdentity {
	const name = (identity || '').trim();
	if (!IDENTITY_NAME.test(name)) fail(`"${name}" is not a valid identity name`);
	const binding = hasOwn(registry.identities, name) ? registry.identities[name] : undefined;
	if (!binding) return fail(`Identity ${name} is not in this instance's identity registry`);
	if (!workflowId) fail(`Identity ${name} can only be used from a saved workflow`);
	if (!binding.workflowIds.includes(workflowId as string)) {
		fail(`Workflow ${workflowId} is not bound to identity ${name}`);
	}
	const grant = binding[resource];
	if (!grant) return fail(`Identity ${name} has no ${RESOURCE_LABELS[resource]} access`);
	return {
		identity: name,
		clientId: binding.clientId,
		tenantId: registry.tenantId,
		resource,
		endpoints: [...grant.endpoints],
	};
}

/**
 * Pick the account or mailbox to use: the requested one if it is granted, or the only granted one
 * when none is requested. Comparison is on the normalised form the registry uses.
 */
export function resolveEndpoint(auth: AuthorizedIdentity, requested?: string): string {
	const want = (requested || '').trim();
	if (!want) {
		if (auth.endpoints.length === 1) return auth.endpoints[0];
		return fail(
			`Identity ${auth.identity} may use several ${RESOURCE_LABELS[auth.resource]} targets; choose one: ${auth.endpoints.join(', ')}`,
		);
	}
	const normalised = normaliseEndpoint(auth.resource, want);
	if (!auth.endpoints.includes(normalised)) {
		fail(`Identity ${auth.identity} may not use ${want}; granted: ${auth.endpoints.join(', ')}`);
	}
	return normalised;
}

export function normaliseEndpoint(resource: Resource, value: string): string {
	if (resource === 'mail') return value.trim().toLowerCase();
	let parsed: URL;
	try {
		parsed = new URL(value.trim());
	} catch {
		return fail(`"${value}" is not a URL`);
	}
	if (parsed.protocol !== 'https:') fail(`"${value}" must use https`);
	const host = parsed.hostname.toLowerCase();
	return resource === 'cosmos' ? `https://${host}:443/` : `https://${host}/`;
}
