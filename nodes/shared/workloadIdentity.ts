import type { AccessToken, GetTokenOptions, TokenCredential } from '@azure/core-auth';
import { WorkloadIdentityCredential } from '@azure/identity';

import type { AuthorizedIdentity } from './bindings';
import { IdentityBindingError, RESOURCE_SCOPES } from './bindings';

// Shared code: keep identical in every package that ships the paywatchWorkloadIdentityApi
// credential. bindings.ts decides WHO may use an identity; this file turns an authorized identity
// into an @azure/identity TokenCredential limited to that resource's token scope.
export {
	authorize,
	BINDINGS_FILE_ENV,
	CREDENTIAL_NAME,
	IdentityBindingError,
	loadRegistry,
	parseRegistry,
	registryConfigured,
} from './bindings';
export type { AuthorizedIdentity, BindingRegistry, IdentityBinding, Resource } from './bindings';

export const COSMOS_SCOPE = RESOURCE_SCOPES.cosmos;
export const BLOB_SCOPE = RESOURCE_SCOPES.blob;
export const GRAPH_SCOPE = RESOURCE_SCOPES.mail;

/**
 * TokenCredential that only ever asks Entra for the scopes it was built with, so an SDK (or a
 * future caller) cannot turn a Cosmos-bound identity into a token for another resource.
 */
export class ScopedTokenCredential implements TokenCredential {
	constructor(
		private readonly inner: TokenCredential,
		private readonly allowedScopes: readonly string[],
		private readonly identity: string,
	) {}

	async getToken(
		scopes: string | string[],
		options?: GetTokenOptions,
	): Promise<AccessToken | null> {
		const requested = Array.isArray(scopes) ? scopes : [scopes];
		const denied = requested.filter((s) => !this.allowedScopes.includes(s));
		if (requested.length === 0 || denied.length > 0) {
			throw new IdentityBindingError(
				`Identity ${this.identity} may not request token scope(s) ${denied.join(', ') || '(none)'}`,
			);
		}
		return this.inner.getToken(requested, options);
	}
}

// One WorkloadIdentityCredential per identity for the life of the process; @azure/identity
// caches and refreshes the access tokens.
const credentials = new Map<string, TokenCredential>();

type CredentialFactory = (options: {
	tenantId: string;
	clientId: string;
	tokenFilePath: string;
}) => TokenCredential;

const defaultFactory: CredentialFactory = (options) => new WorkloadIdentityCredential(options);
let createCredential = defaultFactory;

/** Test hook: replace how the underlying credential is built (and clear the cache). */
export function setCredentialFactoryForTests(factory?: CredentialFactory): void {
	createCredential = factory ?? defaultFactory;
	credentials.clear();
}

export function federatedTokenFile(): string {
	const file = process.env.AZURE_FEDERATED_TOKEN_FILE;
	if (!file) {
		throw new IdentityBindingError(
			'No federated token file: AZURE_FEDERATED_TOKEN_FILE is not set (is the pod labelled azure.workload.identity/use: "true"?)',
		);
	}
	return file as string;
}

export function getScopedCredential(
	auth: AuthorizedIdentity,
	allowedScopes: readonly string[],
): TokenCredential {
	const key = `${auth.tenantId}|${auth.clientId}`;
	let inner = credentials.get(key);
	if (!inner) {
		inner = createCredential({
			tenantId: auth.tenantId,
			clientId: auth.clientId,
			tokenFilePath: federatedTokenFile(),
		});
		credentials.set(key, inner);
	}
	return new ScopedTokenCredential(inner, allowedScopes, auth.identity);
}
