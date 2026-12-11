import type { ICredentialType, INodeProperties } from 'n8n-workflow';

/**
 * Outlook Plus with an Entra app registration (client credentials, application permissions).
 *
 * Microsoft Graph application permissions such as Mail.ReadWrite reach every mailbox in the
 * tenant unless Exchange RBAC for Applications (or an application access policy) narrows them.
 * Allowed Mailboxes is a second, node-side limit: the node refuses any other mailbox, whatever
 * the app could reach.
 */
export class OutlookPlusAppApi implements ICredentialType {
	name = 'outlookPlusAppApi';

	displayName = 'Outlook Plus (App Registration) API';

	icon = { light: 'file:mail.svg', dark: 'file:mail.svg' } as const;

	documentationUrl = 'https://github.com/paywatchglobal/n8n-nodes-outlook-plus#app-registration';

	properties: INodeProperties[] = [
		{
			displayName: 'Tenant ID',
			name: 'tenantId',
			type: 'string',
			default: '',
			required: true,
			description: 'The Microsoft Entra tenant ID',
		},
		{
			displayName: 'Client ID',
			name: 'clientId',
			type: 'string',
			default: '',
			required: true,
			description: 'The Application (client) ID of the app registration',
		},
		{
			displayName: 'Authentication',
			name: 'authMethod',
			type: 'options',
			options: [
				{ name: 'Certificate', value: 'certificate' },
				{ name: 'Client Secret', value: 'clientSecret' },
			],
			default: 'certificate',
			description: 'How the app registration proves its identity to Microsoft Entra ID',
		},
		{
			displayName: 'Client Secret',
			name: 'clientSecret',
			type: 'string',
			typeOptions: { password: true },
			default: '',
			required: true,
			displayOptions: { show: { authMethod: ['clientSecret'] } },
		},
		{
			displayName: 'Certificate (PEM)',
			name: 'certificate',
			type: 'string',
			typeOptions: { rows: 4, password: true },
			default: '',
			required: true,
			displayOptions: { show: { authMethod: ['certificate'] } },
			placeholder: '-----BEGIN CERTIFICATE-----',
			description: 'The public certificate uploaded to the app registration. RSA only.',
		},
		{
			displayName: 'Private Key (PEM)',
			name: 'privateKey',
			type: 'string',
			typeOptions: { rows: 4, password: true },
			default: '',
			required: true,
			displayOptions: { show: { authMethod: ['certificate'] } },
			placeholder: '-----BEGIN PRIVATE KEY-----',
		},
		{
			displayName: 'Private Key Passphrase',
			name: 'privateKeyPassphrase',
			type: 'string',
			typeOptions: { password: true },
			default: '',
			displayOptions: { show: { authMethod: ['certificate'] } },
			description: 'Only needed when the private key is encrypted',
		},
		{
			displayName: 'Allowed Mailboxes',
			name: 'allowedMailboxes',
			type: 'string',
			default: '',
			required: true,
			placeholder: 'reports@example.com, invoices@example.com',
			description:
				'Comma-separated mailbox addresses this credential may use. The node refuses any other mailbox. Also limit the app itself with Exchange RBAC for Applications.',
		},
	];
}
