// Runs against the build output: `npm test` builds first. Placeholder data only.
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { after, before, beforeEach, describe, it } from 'node:test';

const require = createRequire(import.meta.url);
const { setCredentialFactoryForTests } = require('../dist/nodes/shared/workloadIdentity.js');
const gf = require('../dist/nodes/OutlookPlus/GenericFunctions.js');
const { OutlookPlus } = require('../dist/nodes/OutlookPlus/OutlookPlus.node.js');

const TENANT = '00000000-0000-4000-8000-0000000000aa';
const CLIENT = '11111111-1111-4111-8111-111111111111';
const registry = {
	version: 1,
	tenantId: TENANT,
	identities: {
		'statement-capture': {
			clientId: CLIENT,
			workflowIds: ['wfStatements01'],
			mail: { mailboxes: ['statements@contoso.example'] },
			blob: { endpoints: ['https://contosofiles.blob.core.windows.net/'] },
		},
		'two-mailboxes': {
			clientId: '22222222-2222-4222-8222-222222222222',
			workflowIds: ['wfTwo'],
			mail: { mailboxes: ['a@contoso.example', 'b@contoso.example'] },
		},
		'blob-only': {
			clientId: '33333333-3333-4333-8333-333333333333',
			workflowIds: ['wfBlob'],
			blob: { endpoints: ['https://contosofiles.blob.core.windows.net/'] },
		},
	},
};

let dir;
let tokenRequests;
before(() => {
	dir = mkdtempSync(join(tmpdir(), 'op-'));
	writeFileSync(join(dir, 'registry.json'), JSON.stringify(registry));
	writeFileSync(join(dir, 'token'), 'projected-sa-token\n');
	process.env.N8N_WORKLOAD_IDENTITY_REGISTRY_FILE = join(dir, 'registry.json');
	process.env.AZURE_FEDERATED_TOKEN_FILE = join(dir, 'token');
});
after(() => {
	rmSync(dir, { recursive: true, force: true });
	setCredentialFactoryForTests();
	gf.setAppCredentialFactoryForTests();
});
beforeEach(() => {
	tokenRequests = [];
	const fake = (kind) => (options) => ({
		getToken: async (scopes) => {
			tokenRequests.push({ kind, clientId: options.clientId, scopes });
			return { token: `${kind}-token`, expiresOnTimestamp: Date.now() + 3600_000 };
		},
	});
	setCredentialFactoryForTests(fake('wi'));
	gf.setAppCredentialFactoryForTests(fake('app'));
});

/** Minimal IExecuteFunctions stand-in. `requests` records every HTTP call. */
function ctx({
	mode = 'paywatchWorkloadIdentity',
	identity = 'statement-capture',
	workflowId = 'wfStatements01',
	app = {},
	params = {},
	responses = [],
	requests = [],
	binary = {},
}) {
	const all = { authentication: mode, mailbox: '', ...params };
	return {
		requests,
		getInputData: () => [{ json: {}, binary }],
		getNode: () => ({ name: 'Outlook Plus', type: 'outlookPlus', typeVersion: 1, parameters: {} }),
		getWorkflow: () => ({ id: workflowId }),
		getNodeParameter: (name, _i, fallback) => (name in all ? all[name] : fallback),
		getCredentials: async (type) => {
			if (type === 'paywatchWorkloadIdentityApi') return { identity };
			if (type === 'outlookPlusAppApi')
				return { tenantId: TENANT, clientId: CLIENT, authMethod: 'clientSecret', clientSecret: 'x', ...app };
			throw new Error(`unexpected credential ${type}`);
		},
		continueOnFail: () => false,
		helpers: {
			httpRequest: async (options) => {
				requests.push(options);
				return responses.length ? responses.shift() : {};
			},
			assertBinaryData: (_i, prop) => {
				if (!binary[prop]) throw new Error(`no binary ${prop}`);
				return binary[prop];
			},
			getBinaryDataBuffer: async (_i, prop) => Buffer.from(binary[prop].data, 'base64'),
			prepareBinaryData: async (buffer, fileName, mimeType) => ({
				data: buffer.toString('base64'),
				fileName,
				mimeType,
			}),
		},
	};
}

describe('getGraphAccess (workload identity)', () => {
	it('issues a Graph-scoped token for the granted mailbox of a bound workflow', async () => {
		const access = await gf.getGraphAccess(ctx({}), '');
		assert.deepEqual(access, { mailbox: 'statements@contoso.example', token: 'wi-token' });
		assert.deepEqual(tokenRequests, [
			{ kind: 'wi', clientId: CLIENT, scopes: ['https://graph.microsoft.com/.default'] },
		]);
	});

	it('accepts a granted mailbox in any case and refuses others', async () => {
		const access = await gf.getGraphAccess(ctx({}), 'Statements@Contoso.Example');
		assert.equal(access.mailbox, 'statements@contoso.example');
		await assert.rejects(gf.getGraphAccess(ctx({}), 'ceo@contoso.example'), /may not use/);
	});

	it('refuses unbound workflows, identities without mail and ambiguous mailboxes', async () => {
		await assert.rejects(gf.getGraphAccess(ctx({ workflowId: 'other' }), ''), /not bound/);
		await assert.rejects(
			gf.getGraphAccess(ctx({ identity: 'blob-only', workflowId: 'wfBlob' }), ''),
			/no Mail access/,
		);
		await assert.rejects(
			gf.getGraphAccess(ctx({ identity: 'two-mailboxes', workflowId: 'wfTwo' }), ''),
			/choose one/,
		);
		assert.equal(tokenRequests.length, 0);
	});
});

describe('getGraphAccess (app registration)', () => {
	it('enforces Allowed Mailboxes', async () => {
		const c = ctx({ mode: 'appRegistration', app: { allowedMailboxes: 'Reports@contoso.example' } });
		assert.equal((await gf.getGraphAccess(c, '')).mailbox, 'reports@contoso.example');
		await assert.rejects(gf.getGraphAccess(c, 'other@contoso.example'), /not allowed/);
		assert.deepEqual(tokenRequests.map((t) => t.scopes), [['https://graph.microsoft.com/.default']]);
	});

	it('refuses a credential with no allowed mailboxes', async () => {
		await assert.rejects(
			gf.getGraphAccess(ctx({ mode: 'appRegistration', app: { allowedMailboxes: '' } }), ''),
			/no Allowed Mailboxes/,
		);
	});

	it('parses lists separated by commas, semicolons and newlines', () => {
		assert.deepEqual(gf.parseAllowedMailboxes('a@x.example; B@x.example,\na@x.example'), [
			'a@x.example',
			'b@x.example',
		]);
		assert.throws(() => gf.parseAllowedMailboxes('not-an-address'), /not an address/);
	});
});

describe('requests', () => {
	const access = { mailbox: 'statements@contoso.example', token: 't' };

	it('never sends the token outside Microsoft Graph (e.g. a forged nextLink)', async () => {
		const c = ctx({ responses: [{ value: [{ id: '1' }], '@odata.nextLink': 'https://evil.example/next' }] });
		await assert.rejects(
			gf.graphGetAll(c, access, gf.mailboxPath(access, '/messages'), {}, 0),
			/outside Microsoft Graph/,
		);
		assert.equal(c.requests.length, 1);
	});

	it('encodes path segments', () => {
		assert.equal(
			gf.mailboxPath({ mailbox: 'a+b@contoso.example' }, `/messages/${gf.seg('AA/../x?y')}`),
			'https://graph.microsoft.com/v1.0/users/a%2Bb%40contoso.example/messages/AA%2F..%2Fx%3Fy',
		);
	});

	it('builds and escapes $filter', () => {
		const f = gf.buildMessageFilter(ctx({}), {
			unreadOnly: true,
			hasAttachments: true,
			from: "o'brien@contoso.example",
			receivedAfter: '2026-01-02T00:00:00Z',
		});
		assert.equal(
			f,
			"receivedDateTime ge 2026-01-02T00:00:00.000Z and isRead eq false and hasAttachments eq true and from/emailAddress/address eq 'o''brien@contoso.example'",
		);
		assert.throws(() => gf.buildMessageFilter(ctx({}), { receivedAfter: 'yesterday-ish' }), /not a valid date/);
	});
});

describe('node execute', () => {
	const node = new OutlookPlus();

	it('sends a message with recipients and a binary attachment', async () => {
		const c = ctx({
			params: {
				resource: 'message',
				operation: 'send',
				toRecipients: 'a@contoso.example, b@contoso.example',
				subject: 'Hi',
				bodyContentType: 'text',
				bodyContent: 'Body',
				sendOptions: { ccRecipients: 'c@contoso.example', attachments: 'data' },
			},
			binary: { data: { data: Buffer.from('hello').toString('base64'), fileName: 'h.txt', mimeType: 'text/plain' } },
		});
		const [[out]] = await node.execute.call(c);
		assert.deepEqual(out.json, { success: true, mailbox: 'statements@contoso.example' });
		const [req] = c.requests;
		assert.equal(req.method, 'POST');
		assert.equal(req.url, 'https://graph.microsoft.com/v1.0/users/statements%40contoso.example/sendMail');
		assert.equal(req.headers.Authorization, 'Bearer wi-token');
		assert.deepEqual(req.body.message.toRecipients.map((r) => r.emailAddress.address), [
			'a@contoso.example',
			'b@contoso.example',
		]);
		assert.equal(req.body.message.attachments[0].name, 'h.txt');
		assert.equal(req.body.message.attachments[0].contentBytes, Buffer.from('hello').toString('base64'));
		assert.equal(req.body.saveToSentItems, true);
	});

	it('gets unread messages with attachments, downloads them, and pages up to the limit', async () => {
		const c = ctx({
			params: {
				resource: 'message',
				operation: 'getAll',
				folder: 'inbox',
				returnAll: false,
				limit: 2,
				filters: { unreadOnly: true },
				readOptions: { downloadAttachments: true, attachmentPrefix: 'att_' },
			},
			responses: [
				{
					value: [{ id: 'm1', hasAttachments: true }],
					'@odata.nextLink': 'https://graph.microsoft.com/v1.0/users/x/messages?$skip=1',
				},
				{ value: [{ id: 'm2', hasAttachments: false }, { id: 'm3' }] },
				{
					value: [
						{
							'@odata.type': '#microsoft.graph.fileAttachment',
							name: 's.pdf',
							contentType: 'application/pdf',
							contentBytes: Buffer.from('pdf').toString('base64'),
						},
						{ '@odata.type': '#microsoft.graph.itemAttachment', name: 'embedded' },
					],
				},
			],
		});
		const [out] = await node.execute.call(c);
		assert.deepEqual(out.map((o) => o.json.id), ['m1', 'm2']);
		assert.equal(out[0].binary.att_0.fileName, 's.pdf');
		assert.equal(Object.keys(out[0].binary).length, 1);
		assert.equal(c.requests[0].qs.$filter, 'isRead eq false');
		assert.equal(c.requests[0].qs.$top, 2);
		assert.equal(c.requests[0].url, 'https://graph.microsoft.com/v1.0/users/statements%40contoso.example/mailFolders/inbox/messages');
	});

	it('marks a message as read', async () => {
		const c = ctx({
			params: { resource: 'message', operation: 'update', messageId: 'm1', updateFields: { isRead: true } },
			responses: [{ id: 'm1', isRead: true }],
		});
		await node.execute.call(c);
		assert.equal(c.requests[0].method, 'PATCH');
		assert.deepEqual(c.requests[0].body, { isRead: true });
	});
});
