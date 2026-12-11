import { createHash } from 'node:crypto';

import type { TokenCredential } from '@azure/core-auth';
import { ClientCertificateCredential, ClientSecretCredential } from '@azure/identity';
import type {
	IDataObject,
	IExecuteFunctions,
	IHttpRequestMethods,
	IHttpRequestOptions,
	JsonObject,
} from 'n8n-workflow';
import { NodeApiError, NodeOperationError } from 'n8n-workflow';

import { normaliseEndpoint, resolveEndpoint } from '../shared/bindings';
import {
	authorize,
	CREDENTIAL_NAME,
	getScopedCredential,
	GRAPH_SCOPE,
	IdentityBindingError,
	loadRegistry,
} from '../shared/workloadIdentity';

export const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
export const APP_CREDENTIAL_NAME = 'outlookPlusAppApi';
export const WORKLOAD_IDENTITY_MODE = 'paywatchWorkloadIdentity';

type Context = Pick<
	IExecuteFunctions,
	'getCredentials' | 'getNode' | 'getNodeParameter' | 'getWorkflow' | 'helpers'
>;

export interface GraphAccess {
	/** Normalised (lower-case) mailbox address every request is made for. */
	mailbox: string;
	token: string;
}

interface AppCredentials {
	tenantId: string;
	clientId: string;
	authMethod?: 'certificate' | 'clientSecret';
	clientSecret?: string;
	certificate?: string;
	privateKey?: string;
	privateKeyPassphrase?: string;
	allowedMailboxes?: string;
}

const MAILBOX_SPLIT = /[\s,;]+/;

/** Parse and validate the app credential's allow-list. */
export function parseAllowedMailboxes(value: string | undefined): string[] {
	const list = String(value ?? '')
		.split(MAILBOX_SPLIT)
		.map((m) => m.trim())
		.filter(Boolean)
		.map((m) => normaliseEndpoint('mail', m));
	const invalid = list.find((m) => !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(m));
	if (invalid)
		throw new IdentityBindingError(`"${invalid}" in Allowed Mailboxes is not an address`);
	if (list.length === 0) {
		throw new IdentityBindingError('The credential has no Allowed Mailboxes');
	}
	return [...new Set(list)];
}

/** The requested mailbox if allowed, or the only allowed one when none is requested. */
export function pickMailbox(allowed: string[], requested: string | undefined): string {
	const want = (requested ?? '').trim();
	if (!want) {
		if (allowed.length === 1) return allowed[0];
		throw new IdentityBindingError(
			`This credential may use several mailboxes; choose one: ${allowed.join(', ')}`,
		);
	}
	const normalised = normaliseEndpoint('mail', want);
	if (!allowed.includes(normalised)) {
		throw new IdentityBindingError(
			`Mailbox ${want} is not allowed for this credential; allowed: ${allowed.join(', ')}`,
		);
	}
	return normalised;
}

type AppCredentialFactory = (creds: AppCredentials) => TokenCredential;

const defaultAppFactory: AppCredentialFactory = (creds) =>
	creds.authMethod === 'clientSecret'
		? new ClientSecretCredential(creds.tenantId, creds.clientId, creds.clientSecret ?? '')
		: new ClientCertificateCredential(creds.tenantId, creds.clientId, {
				certificate: `${(creds.privateKey ?? '').trim()}\n${(creds.certificate ?? '').trim()}\n`,
				...(creds.privateKeyPassphrase ? { certificatePassword: creds.privateKeyPassphrase } : {}),
			});

let createAppCredential = defaultAppFactory;
const appCredentials = new Map<string, TokenCredential>();

/** Test hook: replace how app-registration credentials are built (and clear the cache). */
export function setAppCredentialFactoryForTests(factory?: AppCredentialFactory): void {
	createAppCredential = factory ?? defaultAppFactory;
	appCredentials.clear();
}

function appCredential(creds: AppCredentials): TokenCredential {
	// Keyed on a hash of everything that identifies the credential, so a rotated secret or
	// certificate gets a new client and no secret is kept as a map key.
	const key = createHash('sha256')
		.update(
			JSON.stringify([
				creds.tenantId,
				creds.clientId,
				creds.authMethod,
				creds.clientSecret,
				creds.certificate,
				creds.privateKey,
				creds.privateKeyPassphrase,
			]),
		)
		.digest('hex');
	let credential = appCredentials.get(key);
	if (!credential) {
		credential = createAppCredential(creds);
		appCredentials.set(key, credential);
	}
	return credential;
}

function authenticationMode(context: Context): string {
	try {
		return context.getNodeParameter('authentication', 0) as string;
	} catch {
		return WORKLOAD_IDENTITY_MODE;
	}
}

/**
 * The mailbox and a Microsoft Graph token for this node, in either mode. The mailbox must be
 * granted: by the identity registry (workload identity) or the credential's Allowed Mailboxes
 * (app registration). The token is only ever requested for the Graph `.default` scope.
 */
export async function getGraphAccess(
	context: Context,
	requestedMailbox: string | undefined,
): Promise<GraphAccess> {
	try {
		if (authenticationMode(context) === WORKLOAD_IDENTITY_MODE) {
			const credentials = (await context.getCredentials(CREDENTIAL_NAME)) as { identity?: string };
			const auth = authorize(
				loadRegistry(),
				credentials.identity ?? '',
				context.getWorkflow().id,
				'mail',
			);
			const mailbox = resolveEndpoint(auth, requestedMailbox);
			const accessToken = await getScopedCredential(auth, [GRAPH_SCOPE]).getToken(GRAPH_SCOPE);
			if (!accessToken) {
				throw new IdentityBindingError(`Entra issued no token for identity ${auth.identity}`);
			}
			return { mailbox, token: accessToken.token };
		}

		const creds = (await context.getCredentials(APP_CREDENTIAL_NAME)) as unknown as AppCredentials;
		const mailbox = pickMailbox(parseAllowedMailboxes(creds.allowedMailboxes), requestedMailbox);
		const accessToken = await appCredential(creds).getToken([GRAPH_SCOPE]);
		if (!accessToken) throw new IdentityBindingError('Entra issued no token for the app');
		return { mailbox, token: accessToken.token };
	} catch (error) {
		if (error instanceof IdentityBindingError) {
			throw new NodeOperationError(context.getNode(), error.message);
		}
		throw error;
	}
}

/** URL-path-safe segment (message, folder and attachment IDs, mailbox addresses). */
export const seg = (value: string): string => encodeURIComponent(String(value).trim());

export function mailboxPath(access: GraphAccess, path: string): string {
	return `${GRAPH_BASE}/users/${seg(access.mailbox)}${path}`;
}

export async function graphRequest(
	context: Context,
	access: GraphAccess,
	method: IHttpRequestMethods,
	url: string,
	body?: IDataObject,
	qs?: IDataObject,
): Promise<IDataObject> {
	// Only ever send the token to Graph (nextLink URLs come from the response).
	if (!url.startsWith(`${GRAPH_BASE}/`)) {
		throw new NodeOperationError(context.getNode(), 'Refusing a request outside Microsoft Graph');
	}
	const options: IHttpRequestOptions = {
		method,
		url,
		headers: { Authorization: `Bearer ${access.token}` },
		json: true,
	};
	if (body) options.body = body;
	if (qs && Object.keys(qs).length) options.qs = qs;
	try {
		return ((await context.helpers.httpRequest(options)) ?? {}) as IDataObject;
	} catch (error) {
		throw new NodeApiError(context.getNode(), error as JsonObject);
	}
}

/** GET a Graph collection, following @odata.nextLink until `limit` items (0 = all). */
export async function graphGetAll(
	context: Context,
	access: GraphAccess,
	url: string,
	qs: IDataObject,
	limit: number,
): Promise<IDataObject[]> {
	const items: IDataObject[] = [];
	let next: string | undefined = url;
	let query: IDataObject | undefined = qs;
	while (next) {
		const page = await graphRequest(context, access, 'GET', next, undefined, query);
		items.push(...((page.value as IDataObject[]) ?? []));
		if (limit && items.length >= limit) return items.slice(0, limit);
		next = page['@odata.nextLink'] as string | undefined;
		query = undefined; // nextLink already carries the query
	}
	return items;
}

/** OData string literal. */
export const odataString = (value: string): string => `'${String(value).replace(/'/g, "''")}'`;

export interface MessageFilters {
	unreadOnly?: boolean;
	hasAttachments?: boolean;
	from?: string;
	subjectContains?: string;
	receivedAfter?: string;
	receivedBefore?: string;
	custom?: string;
}

function isoDate(context: Context, value: string, name: string): string {
	const date = new Date(value);
	if (Number.isNaN(date.getTime())) {
		throw new NodeOperationError(context.getNode(), `${name} is not a valid date: ${value}`);
	}
	return date.toISOString();
}

/** Build a Graph $filter from the node's filters. */
export function buildMessageFilter(context: Context, f: MessageFilters): string | undefined {
	const parts: string[] = [];
	if (f.receivedAfter)
		parts.push(`receivedDateTime ge ${isoDate(context, f.receivedAfter, 'Received After')}`);
	if (f.receivedBefore)
		parts.push(`receivedDateTime le ${isoDate(context, f.receivedBefore, 'Received Before')}`);
	if (f.unreadOnly) parts.push('isRead eq false');
	if (f.hasAttachments) parts.push('hasAttachments eq true');
	if (f.from) parts.push(`from/emailAddress/address eq ${odataString(f.from.trim())}`);
	if (f.subjectContains) parts.push(`contains(subject, ${odataString(f.subjectContains)})`);
	if (f.custom?.trim()) parts.push(`(${f.custom.trim()})`);
	return parts.length ? parts.join(' and ') : undefined;
}

export const recipients = (value: unknown): IDataObject[] =>
	(Array.isArray(value) ? value.map(String) : String(value ?? '').split(/[,;]/))
		.map((a) => a.trim())
		.filter(Boolean)
		.map((address) => ({ emailAddress: { address } }));

/** Graph's limit for an attachment sent inline in sendMail (larger ones need an upload session). */
export const MAX_INLINE_ATTACHMENT_BYTES = 3 * 1024 * 1024;
