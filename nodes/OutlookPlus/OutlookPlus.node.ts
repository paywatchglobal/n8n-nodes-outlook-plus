import type {
	ICredentialsDecrypted,
	ICredentialTestFunctions,
	IDataObject,
	IExecuteFunctions,
	INodeCredentialTestResult,
	INodeExecutionData,
	INodeType,
	INodeTypeDescription,
} from 'n8n-workflow';
import { NodeConnectionTypes, NodeOperationError } from 'n8n-workflow';

import { loadRegistry } from '../shared/workloadIdentity';
import type { GraphAccess, MessageFilters } from './GenericFunctions';
import {
	buildMessageFilter,
	getGraphAccess,
	graphGetAll,
	graphRequest,
	mailboxPath,
	MAX_INLINE_ATTACHMENT_BYTES,
	parseAllowedMailboxes,
	recipients,
	seg,
} from './GenericFunctions';

const DEFAULT_FIELDS =
	'id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,hasAttachments,importance,categories,flag,bodyPreview,parentFolderId,conversationId,webLink';

const show = (resource: string, operation: string[]) => ({
	show: { resource: [resource], operation },
});

export class OutlookPlus implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'Outlook Plus',
		name: 'outlookPlus',
		icon: { light: 'file:mail.svg', dark: 'file:mail.svg' },
		group: ['transform'],
		version: 1,
		subtitle: '={{$parameter["operation"] + ": " + $parameter["resource"]}}',
		description:
			'Send and read Outlook / Exchange Online mail through Microsoft Graph, as an app or a workflow-bound workload identity, limited to allowed mailboxes',
		defaults: { name: 'Outlook Plus' },
		usableAsTool: true,
		inputs: [NodeConnectionTypes.Main],
		outputs: [NodeConnectionTypes.Main],
		credentials: [
			{
				name: 'paywatchWorkloadIdentityApi',
				required: true,
				testedBy: 'workloadIdentityTest',
				displayOptions: { show: { authentication: ['paywatchWorkloadIdentity'] } },
			},
			{
				name: 'outlookPlusAppApi',
				required: true,
				testedBy: 'appRegistrationTest',
				displayOptions: { show: { authentication: ['appRegistration'] } },
			},
		],
		properties: [
			{
				displayName: 'Authentication',
				name: 'authentication',
				type: 'options',
				noDataExpression: true,
				options: [
					{
						name: 'Workload Identity (Workflow-Bound)',
						value: 'paywatchWorkloadIdentity',
						description:
							"The n8n pod's Azure workload identity, bound to this workflow by the instance's identity registry. No secret.",
					},
					{
						name: 'App Registration',
						value: 'appRegistration',
						description: 'Certificate or client secret of an Entra app registration',
					},
				],
				default: 'paywatchWorkloadIdentity',
			},
			{
				displayName: 'Mailbox',
				name: 'mailbox',
				type: 'string',
				default: '',
				placeholder: 'reports@example.com',
				description:
					'Mailbox to act on. Leave empty when exactly one mailbox is allowed. Must be one of the allowed mailboxes.',
			},
			{
				displayName: 'Resource',
				name: 'resource',
				type: 'options',
				noDataExpression: true,
				options: [
					{ name: 'Message', value: 'message' },
					{ name: 'Attachment', value: 'attachment' },
				],
				default: 'message',
			},

			// ---------------- Message ----------------
			{
				displayName: 'Operation',
				name: 'operation',
				type: 'options',
				noDataExpression: true,
				displayOptions: { show: { resource: ['message'] } },
				options: [
					{ name: 'Get', value: 'get', action: 'Get a message' },
					{ name: 'Get Many', value: 'getAll', action: 'Get many messages' },
					{ name: 'Move', value: 'move', action: 'Move a message' },
					{ name: 'Send', value: 'send', action: 'Send a message' },
					{ name: 'Update', value: 'update', action: 'Update a message' },
				],
				default: 'send',
			},

			// Send
			{
				displayName: 'To',
				name: 'toRecipients',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'a@example.com, b@example.com',
				description: 'Comma-separated recipient addresses',
				displayOptions: show('message', ['send']),
			},
			{
				displayName: 'Subject',
				name: 'subject',
				type: 'string',
				default: '',
				displayOptions: show('message', ['send']),
			},
			{
				displayName: 'Body Content Type',
				name: 'bodyContentType',
				type: 'options',
				options: [
					{ name: 'HTML', value: 'html' },
					{ name: 'Text', value: 'text' },
				],
				default: 'html',
				displayOptions: show('message', ['send']),
			},
			{
				displayName: 'Body',
				name: 'bodyContent',
				type: 'string',
				typeOptions: { rows: 5 },
				default: '',
				displayOptions: show('message', ['send']),
			},
			{
				displayName: 'Additional Fields',
				name: 'sendOptions',
				type: 'collection',
				placeholder: 'Add Field',
				default: {},
				displayOptions: show('message', ['send']),
				options: [
					{
						displayName: 'Attachments (Binary Properties)',
						name: 'attachments',
						type: 'string',
						default: '',
						placeholder: 'data, report',
						description: 'Comma-separated names of binary properties to attach (each up to 3 MB)',
					},
					{
						displayName: 'BCC',
						name: 'bccRecipients',
						type: 'string',
						default: '',
						description: 'Comma-separated addresses',
					},
					{
						displayName: 'CC',
						name: 'ccRecipients',
						type: 'string',
						default: '',
						description: 'Comma-separated addresses',
					},
					{
						displayName: 'Importance',
						name: 'importance',
						type: 'options',
						options: [
							{ name: 'High', value: 'high' },
							{ name: 'Low', value: 'low' },
							{ name: 'Normal', value: 'normal' },
						],
						default: 'normal',
					},
					{
						displayName: 'Reply To',
						name: 'replyTo',
						type: 'string',
						default: '',
						description: 'Comma-separated addresses',
					},
					{
						displayName: 'Save to Sent Items',
						name: 'saveToSentItems',
						type: 'boolean',
						default: true,
					},
				],
			},

			// Get / Update / Move
			{
				displayName: 'Message ID',
				name: 'messageId',
				type: 'string',
				default: '',
				required: true,
				displayOptions: show('message', ['get', 'update', 'move']),
			},

			// Get Many
			{
				displayName: 'Folder',
				name: 'folder',
				type: 'string',
				default: 'inbox',
				description:
					'Well-known folder name (inbox, archive, sentitems, deleteditems, drafts, junkemail) or a folder ID. Empty searches the whole mailbox.',
				displayOptions: show('message', ['getAll']),
			},
			{
				displayName: 'Return All',
				name: 'returnAll',
				type: 'boolean',
				default: false,
				description: 'Whether to return all results or only up to a given limit',
				displayOptions: show('message', ['getAll']),
			},
			{
				displayName: 'Limit',
				name: 'limit',
				type: 'number',
				typeOptions: { minValue: 1 },
				default: 50,
				description: 'Max number of results to return',
				displayOptions: {
					show: { resource: ['message'], operation: ['getAll'], returnAll: [false] },
				},
			},
			{
				displayName: 'Filters',
				name: 'filters',
				type: 'collection',
				placeholder: 'Add Filter',
				default: {},
				displayOptions: show('message', ['getAll']),
				options: [
					{
						displayName: 'Custom OData Filter',
						name: 'custom',
						type: 'string',
						default: '',
						placeholder: "importance eq 'high'",
						description: 'Extra Microsoft Graph $filter expression, combined with AND',
					},
					{
						displayName: 'From',
						name: 'from',
						type: 'string',
						default: '',
						description: 'Sender address',
					},
					{
						displayName: 'Has Attachments',
						name: 'hasAttachments',
						type: 'boolean',
						default: true,
					},
					{
						displayName: 'Received After',
						name: 'receivedAfter',
						type: 'dateTime',
						default: '',
					},
					{
						displayName: 'Received Before',
						name: 'receivedBefore',
						type: 'dateTime',
						default: '',
					},
					{
						displayName: 'Subject Contains',
						name: 'subjectContains',
						type: 'string',
						default: '',
					},
					{
						displayName: 'Unread Only',
						name: 'unreadOnly',
						type: 'boolean',
						default: true,
					},
				],
			},
			{
				displayName: 'Options',
				name: 'readOptions',
				type: 'collection',
				placeholder: 'Add Option',
				default: {},
				displayOptions: show('message', ['get', 'getAll']),
				options: [
					{
						displayName: 'Attachment Prefix',
						name: 'attachmentPrefix',
						type: 'string',
						default: 'attachment_',
						description: 'Prefix of the binary property names for downloaded attachments',
					},
					{
						displayName: 'Download Attachments',
						name: 'downloadAttachments',
						type: 'boolean',
						default: false,
						description: 'Whether to download file attachments as binary data',
					},
					{
						displayName: 'Fields',
						name: 'fields',
						type: 'string',
						default: '',
						placeholder: DEFAULT_FIELDS,
						description:
							'Comma-separated message properties to return. Empty returns a useful default set.',
					},
					{
						displayName: 'Include Body',
						name: 'includeBody',
						type: 'boolean',
						default: false,
						description: 'Whether to add the full body to the default fields',
					},
				],
			},

			// Update
			{
				displayName: 'Update Fields',
				name: 'updateFields',
				type: 'collection',
				placeholder: 'Add Field',
				default: {},
				displayOptions: show('message', ['update']),
				options: [
					{
						displayName: 'Categories',
						name: 'categories',
						type: 'string',
						default: '',
						description: 'Comma-separated category names (replaces existing ones)',
					},
					{
						displayName: 'Flag Status',
						name: 'flagStatus',
						type: 'options',
						options: [
							{ name: 'Complete', value: 'complete' },
							{ name: 'Flagged', value: 'flagged' },
							{ name: 'Not Flagged', value: 'notFlagged' },
						],
						default: 'flagged',
					},
					{
						displayName: 'Importance',
						name: 'importance',
						type: 'options',
						options: [
							{ name: 'High', value: 'high' },
							{ name: 'Low', value: 'low' },
							{ name: 'Normal', value: 'normal' },
						],
						default: 'normal',
					},
					{
						displayName: 'Is Read',
						name: 'isRead',
						type: 'boolean',
						default: true,
					},
				],
			},

			// Move
			{
				displayName: 'Destination Folder',
				name: 'destinationFolder',
				type: 'string',
				default: 'archive',
				required: true,
				description: 'Well-known folder name (inbox, archive, deleteditems, …) or a folder ID',
				displayOptions: show('message', ['move']),
			},

			// ---------------- Attachment ----------------
			{
				displayName: 'Operation',
				name: 'operation',
				type: 'options',
				noDataExpression: true,
				displayOptions: { show: { resource: ['attachment'] } },
				options: [
					{ name: 'Download', value: 'download', action: 'Download an attachment' },
					{ name: 'Get Many', value: 'getAll', action: 'Get many attachments of a message' },
				],
				default: 'getAll',
			},
			{
				displayName: 'Message ID',
				name: 'messageId',
				type: 'string',
				default: '',
				required: true,
				displayOptions: { show: { resource: ['attachment'] } },
			},
			{
				displayName: 'Attachment ID',
				name: 'attachmentId',
				type: 'string',
				default: '',
				required: true,
				displayOptions: show('attachment', ['download']),
			},
			{
				displayName: 'Put Output File in Field',
				name: 'binaryPropertyName',
				type: 'string',
				default: 'data',
				displayOptions: show('attachment', ['download']),
			},
		],
	};

	methods = {
		credentialTest: {
			// No workflow context here, so no token is minted: check the registry entry only. The
			// workflow binding is enforced when the node runs.
			async workloadIdentityTest(
				this: ICredentialTestFunctions,
				credential: ICredentialsDecrypted,
			): Promise<INodeCredentialTestResult> {
				try {
					const identity = String(
						(credential.data as { identity?: string } | undefined)?.identity ?? '',
					).trim();
					const identities = loadRegistry().identities;
					const binding = Object.prototype.hasOwnProperty.call(identities, identity)
						? identities[identity]
						: undefined;
					if (!binding) {
						return {
							status: 'Error',
							message: `Identity "${identity}" is not in this instance's identity registry`,
						};
					}
					const mail = binding.mail?.endpoints.join(', ') || 'none';
					return {
						status: 'OK',
						message: `Identity found. Mailboxes: ${mail}. Bound to ${binding.workflowIds.length} workflow(s).`,
					};
				} catch (error) {
					return { status: 'Error', message: (error as Error).message };
				}
			},
			async appRegistrationTest(
				this: ICredentialTestFunctions,
				credential: ICredentialsDecrypted,
			): Promise<INodeCredentialTestResult> {
				try {
					const allowed = parseAllowedMailboxes(
						(credential.data as { allowedMailboxes?: string } | undefined)?.allowedMailboxes,
					);
					return {
						status: 'OK',
						message: `Allowed mailboxes: ${allowed.join(', ')}. Sign-in is checked on the first run.`,
					};
				} catch (error) {
					return { status: 'Error', message: (error as Error).message };
				}
			},
		},
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();
		const out: INodeExecutionData[] = [];
		const accessByMailbox = new Map<string, GraphAccess>();

		for (let i = 0; i < items.length; i++) {
			try {
				const resource = this.getNodeParameter('resource', i) as string;
				const operation = this.getNodeParameter('operation', i) as string;
				const requested = (this.getNodeParameter('mailbox', i, '') as string).trim();
				let access = accessByMailbox.get(requested);
				if (!access) {
					access = await getGraphAccess(this, requested);
					accessByMailbox.set(requested, access);
				}

				const results = await runOperation(this, access, resource, operation, i);
				out.push(...results.map((r) => ({ ...r, pairedItem: { item: i } })));
			} catch (error) {
				if (this.continueOnFail()) {
					out.push({ json: { error: (error as Error).message }, pairedItem: { item: i } });
					continue;
				}
				throw error;
			}
		}
		return [out];
	}
}

function selectFields(ctx: IExecuteFunctions, i: number): string {
	const opts = ctx.getNodeParameter('readOptions', i, {}) as IDataObject;
	const custom = String(opts.fields ?? '').trim();
	if (custom) return custom;
	return opts.includeBody ? `${DEFAULT_FIELDS},body` : DEFAULT_FIELDS;
}

async function attachmentsAsBinary(
	ctx: IExecuteFunctions,
	access: GraphAccess,
	messageId: string,
	prefix: string,
): Promise<INodeExecutionData['binary']> {
	const list = await graphGetAll(
		ctx,
		access,
		mailboxPath(access, `/messages/${seg(messageId)}/attachments`),
		{},
		0,
	);
	const binary: NonNullable<INodeExecutionData['binary']> = {};
	let n = 0;
	for (const a of list) {
		if (a['@odata.type'] !== '#microsoft.graph.fileAttachment' || !a.contentBytes) continue;
		binary[`${prefix}${n++}`] = await ctx.helpers.prepareBinaryData(
			Buffer.from(a.contentBytes as string, 'base64'),
			a.name as string,
			a.contentType as string,
		);
	}
	return binary;
}

async function runOperation(
	ctx: IExecuteFunctions,
	access: GraphAccess,
	resource: string,
	operation: string,
	i: number,
): Promise<INodeExecutionData[]> {
	const node = ctx.getNode();

	if (resource === 'message' && operation === 'send') {
		const opts = ctx.getNodeParameter('sendOptions', i, {}) as IDataObject;
		const to = recipients(ctx.getNodeParameter('toRecipients', i));
		if (to.length === 0)
			throw new NodeOperationError(node, 'At least one recipient is required', { itemIndex: i });
		const message: IDataObject = {
			subject: ctx.getNodeParameter('subject', i, '') as string,
			body: {
				contentType: ctx.getNodeParameter('bodyContentType', i, 'html') as string,
				content: ctx.getNodeParameter('bodyContent', i, '') as string,
			},
			toRecipients: to,
		};
		if (opts.ccRecipients) message.ccRecipients = recipients(opts.ccRecipients);
		if (opts.bccRecipients) message.bccRecipients = recipients(opts.bccRecipients);
		if (opts.replyTo) message.replyTo = recipients(opts.replyTo);
		if (opts.importance) message.importance = opts.importance;

		const props = String(opts.attachments ?? '')
			.split(',')
			.map((p) => p.trim())
			.filter(Boolean);
		if (props.length) {
			message.attachments = [];
			for (const prop of props) {
				const meta = ctx.helpers.assertBinaryData(i, prop);
				const buffer = await ctx.helpers.getBinaryDataBuffer(i, prop);
				if (buffer.length > MAX_INLINE_ATTACHMENT_BYTES) {
					throw new NodeOperationError(
						node,
						`Attachment "${meta.fileName ?? prop}" is larger than 3 MB, which sendMail does not accept`,
						{ itemIndex: i },
					);
				}
				(message.attachments as IDataObject[]).push({
					'@odata.type': '#microsoft.graph.fileAttachment',
					name: meta.fileName ?? prop,
					contentType: meta.mimeType,
					contentBytes: buffer.toString('base64'),
				});
			}
		}
		await graphRequest(ctx, access, 'POST', mailboxPath(access, '/sendMail'), {
			message,
			saveToSentItems: opts.saveToSentItems !== false,
		});
		return [{ json: { success: true, mailbox: access.mailbox } }];
	}

	if (resource === 'message' && (operation === 'get' || operation === 'getAll')) {
		const opts = ctx.getNodeParameter('readOptions', i, {}) as IDataObject;
		const qs: IDataObject = { $select: selectFields(ctx, i) };
		let messages: IDataObject[];
		if (operation === 'get') {
			const id = ctx.getNodeParameter('messageId', i) as string;
			messages = [
				await graphRequest(
					ctx,
					access,
					'GET',
					mailboxPath(access, `/messages/${seg(id)}`),
					undefined,
					qs,
				),
			];
		} else {
			const folder = (ctx.getNodeParameter('folder', i, '') as string).trim();
			const returnAll = ctx.getNodeParameter('returnAll', i, false) as boolean;
			const limit = returnAll ? 0 : (ctx.getNodeParameter('limit', i, 50) as number);
			const filter = buildMessageFilter(
				ctx,
				ctx.getNodeParameter('filters', i, {}) as MessageFilters,
			);
			if (filter) qs.$filter = filter;
			else qs.$orderby = 'receivedDateTime desc';
			qs.$top = limit && limit < 100 ? limit : 100;
			const path = folder ? `/mailFolders/${seg(folder)}/messages` : '/messages';
			messages = await graphGetAll(ctx, access, mailboxPath(access, path), qs, limit);
		}
		const results: INodeExecutionData[] = [];
		for (const m of messages) {
			const item: INodeExecutionData = { json: m };
			if (opts.downloadAttachments && m.hasAttachments !== false) {
				item.binary = await attachmentsAsBinary(
					ctx,
					access,
					m.id as string,
					String(opts.attachmentPrefix ?? 'attachment_'),
				);
			}
			results.push(item);
		}
		return results;
	}

	if (resource === 'message' && operation === 'update') {
		const id = ctx.getNodeParameter('messageId', i) as string;
		const f = ctx.getNodeParameter('updateFields', i, {}) as IDataObject;
		const body: IDataObject = {};
		if (f.isRead !== undefined) body.isRead = f.isRead;
		if (f.importance) body.importance = f.importance;
		if (f.flagStatus) body.flag = { flagStatus: f.flagStatus };
		if (f.categories !== undefined) {
			body.categories = String(f.categories)
				.split(',')
				.map((c) => c.trim())
				.filter(Boolean);
		}
		if (!Object.keys(body).length)
			throw new NodeOperationError(node, 'Choose at least one field to update', { itemIndex: i });
		const res = await graphRequest(
			ctx,
			access,
			'PATCH',
			mailboxPath(access, `/messages/${seg(id)}`),
			body,
		);
		return [{ json: res }];
	}

	if (resource === 'message' && operation === 'move') {
		const id = ctx.getNodeParameter('messageId', i) as string;
		const destinationId = (ctx.getNodeParameter('destinationFolder', i) as string).trim();
		const res = await graphRequest(
			ctx,
			access,
			'POST',
			mailboxPath(access, `/messages/${seg(id)}/move`),
			{ destinationId },
		);
		return [{ json: res }];
	}

	if (resource === 'attachment') {
		const messageId = ctx.getNodeParameter('messageId', i) as string;
		if (operation === 'getAll') {
			const list = await graphGetAll(
				ctx,
				access,
				mailboxPath(access, `/messages/${seg(messageId)}/attachments`),
				{ $select: 'id,name,contentType,size,isInline,lastModifiedDateTime' },
				0,
			);
			return list.map((a) => ({ json: { ...a, messageId } }));
		}
		if (operation === 'download') {
			const attachmentId = ctx.getNodeParameter('attachmentId', i) as string;
			const prop = ctx.getNodeParameter('binaryPropertyName', i, 'data') as string;
			const a = await graphRequest(
				ctx,
				access,
				'GET',
				mailboxPath(access, `/messages/${seg(messageId)}/attachments/${seg(attachmentId)}`),
			);
			if (a['@odata.type'] !== '#microsoft.graph.fileAttachment' || !a.contentBytes) {
				throw new NodeOperationError(node, 'Only file attachments can be downloaded', {
					itemIndex: i,
				});
			}
			const { contentBytes, ...json } = a;
			return [
				{
					json: { ...json, messageId },
					binary: {
						[prop]: await ctx.helpers.prepareBinaryData(
							Buffer.from(contentBytes as string, 'base64'),
							a.name as string,
							a.contentType as string,
						),
					},
				},
			];
		}
	}

	throw new NodeOperationError(node, `Unsupported operation ${resource}.${operation}`, {
		itemIndex: i,
	});
}
