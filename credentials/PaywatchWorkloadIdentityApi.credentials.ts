import type { ICredentialType, INodeProperties } from 'n8n-workflow';

/**
 * Workload Identity (workflow-bound): the n8n pod's Azure workload identity, narrowed to one
 * identity from the operator's identity registry.
 *
 * This credential holds no secret and no client ID. It only names the identity; the client ID,
 * the workflows allowed to use it and the resources it may reach come from the identity registry
 * mounted into the n8n pods (see nodes/shared/bindings.ts). The node checks the running workflow
 * against that registry before it asks Entra for a token.
 *
 * Deliberately there is no `authenticate` block: that keeps this credential out of the generic
 * HTTP Request node, which could not enforce the workflow binding.
 */
export class PaywatchWorkloadIdentityApi implements ICredentialType {
	icon = { light: 'file:mail.svg', dark: 'file:mail.svg' } as const;
	name = 'paywatchWorkloadIdentityApi';
	displayName = 'Workload Identity (Workflow-Bound) API';
	documentationUrl =
		'https://github.com/paywatchglobal/n8n-nodes-azure-cosmos-plus#workload-identity-workflow-bound';
	properties: INodeProperties[] = [
		{
			displayName:
				"No secrets are stored here. The identity only works in workflows the instance's identity registry binds to it, and only for the accounts or mailboxes granted to it there. Ask your n8n operator to bind a new workflow.",
			name: 'notice',
			type: 'notice',
			default: '',
		},
		{
			displayName: 'Identity',
			name: 'identity',
			type: 'string',
			default: '',
			required: true,
			placeholder: 'e.g. invoice-sync',
			description: "Name of the identity in this n8n instance's identity registry",
		},
	];
}
