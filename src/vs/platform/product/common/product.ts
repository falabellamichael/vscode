/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { env } from '../../../base/common/process.js';
import { IProductConfiguration } from '../../../base/common/product.js';
import { ISandboxConfiguration } from '../../../base/parts/sandbox/common/sandboxTypes.js';

interface IPackageConfiguration {
	readonly version: string;
	readonly copilotRuntimeVersion?: string;
	readonly dependencies?: Readonly<Record<string, string>>;
}

function getDependencyVersion(packageConfiguration: IPackageConfiguration, packageName: string): string | undefined {
	return packageConfiguration.dependencies?.[packageName]?.replace(/^[~^]/, '');
}

/**
 * @deprecated It is preferred that you use `IProductService` if you can. This
 * allows web embedders to override our defaults. But for things like `product.quality`,
 * the use is fine because that property is not overridable.
 */
let product: IProductConfiguration;

// Native sandbox environment
const vscodeGlobal = (globalThis as { vscode?: { context?: { configuration(): ISandboxConfiguration | undefined } } }).vscode;
if (typeof vscodeGlobal !== 'undefined' && typeof vscodeGlobal.context !== 'undefined') {
	const configuration: ISandboxConfiguration | undefined = vscodeGlobal.context.configuration();
	if (configuration) {
		product = configuration.product;
	} else {
		throw new Error('Sandbox: unable to resolve product configuration from preload script.');
	}
}
// _VSCODE environment
else if (globalThis._VSCODE_PRODUCT_JSON && globalThis._VSCODE_PACKAGE_JSON) {
	// Obtain values from product.json and package.json-data
	product = globalThis._VSCODE_PRODUCT_JSON as unknown as IProductConfiguration;
	const packageConfiguration = globalThis._VSCODE_PACKAGE_JSON as unknown as IPackageConfiguration;

	// Running out of sources
	if (env['VSCODE_DEV'] && env['VSCODE_SIGNAL_C_PRIMARY'] !== '1') {
		Object.assign(product, {
			nameShort: `${product.nameShort} Dev`,
			nameLong: `${product.nameLong} Dev`,
			dataFolderName: `${product.dataFolderName}-dev`,
			serverDataFolderName: product.serverDataFolderName ? `${product.serverDataFolderName}-dev` : undefined
		});
	}

	// Version is added during built time, but we still
	// want to have it running out of sources so we
	// read it from package.json only when we need it.
	if (!product.version) {
		Object.assign(product, {
			version: packageConfiguration.version
		});
	}

	if (!product.copilotVersions) {
		const sdk = getDependencyVersion(packageConfiguration, '@microsoft/copilot-sdk');
		if (packageConfiguration.copilotRuntimeVersion && sdk) {
			Object.assign(product, { copilotVersions: { runtime: packageConfiguration.copilotRuntimeVersion, sdk } });
		}
	}
}

// Web environment or unknown
else {

	// Built time configuration (do NOT modify)
	// eslint-disable-next-line local/code-no-dangerous-type-assertions
	product = { /*BUILD->INSERT_PRODUCT_CONFIGURATION*/ } as unknown as IProductConfiguration;

	// Running out of sources
	if (Object.keys(product).length === 0) {
		Object.assign(product, {
			version: '1.104.0-dev',
			nameShort: 'Signal-C Dev',
			nameLong: 'Signal-C Dev',
			applicationName: 'signal-c',
			dataFolderName: '.signal-c',
			urlProtocol: 'signal-c',
			reportIssueUrl: 'https://github.com/falabellamichael/vscode/issues/new',
			licenseName: 'MIT',
			licenseUrl: 'https://github.com/microsoft/vscode/blob/main/LICENSE.txt',
			serverLicenseUrl: 'https://github.com/microsoft/vscode/blob/main/LICENSE.txt',
			defaultChatAgent: {
				extensionId: 'GitHub.copilot',
				chatExtensionId: 'GitHub.copilot-chat',
				chatExtensionOutputId: 'GitHub.copilot-chat.GitHub Copilot Chat.log',
				chatExtensionOutputExtensionStateCommand: 'github.copilot.debug.extensionState',
				documentationUrl: 'https://aka.ms/github-copilot-overview',
				termsStatementUrl: 'https://aka.ms/github-copilot-terms-statement',
				privacyStatementUrl: 'https://aka.ms/github-copilot-privacy-statement',
				skusDocumentationUrl: 'https://aka.ms/github-copilot-plans',
				optimizeUsageDocumentationUrl: 'https://aka.ms/token-usage-tips',
				publicCodeMatchesUrl: 'https://aka.ms/github-copilot-match-public-code',
				managePlanUrl: 'https://aka.ms/github-copilot-manage-plan',
				upgradePlanUrl: 'https://aka.ms/github-copilot-upgrade-plan',
				signUpUrl: 'https://aka.ms/github-sign-up',
				provider: {
					default: {
						id: 'github',
						name: 'GitHub',
					},
					enterprise: {
						id: 'github-enterprise',
						name: 'GHE',
					},
					google: {
						id: 'google',
						name: 'Google',
					},
					apple: {
						id: 'apple',
						name: 'Apple',
					},
					microsoft: {
						id: 'microsoft',
						name: 'Microsoft',
					}
				},
				providerExtensionId: 'vscode.github-authentication',
				providerUriSetting: 'github-enterprise.uri',
				providerScopes: [
					['read:user', 'user:email', 'repo', 'workflow'],
					['user:email'],
					['read:user']
				],
				entitlementUrl: 'https://api.github.com/copilot_internal/user',
				entitlementSignupLimitedUrl: 'https://api.github.com/copilot_internal/subscribe_limited_user',
				chatQuotaExceededContext: 'github.copilot.chat.quotaExceeded',
				completionsQuotaExceededContext: 'github.copilot.completions.quotaExceeded',
				walkthroughCommand: 'github.copilot.open.walkthrough',
				completionsMenuCommand: 'github.copilot.toggleStatusMenu',
				chatRefreshTokenCommand: 'github.copilot.refreshToken',
				generateCommitMessageCommand: 'github.copilot.git.generateCommitMessage',
				resolveMergeConflictsCommand: 'github.copilot.git.resolveMergeConflicts',
				completionsAdvancedSetting: 'github.copilot.advanced',
				completionsEnablementSetting: 'github.copilot.enable',
				nextEditSuggestionsSetting: 'github.copilot.nextEditSuggestions.enabled',
				tokenEntitlementUrl: 'https://api.github.com/copilot_internal/v2/token',
				mcpRegistryDataUrl: 'https://api.github.com/copilot/mcp_registry',
				mcpConnectorsUrl: 'https://api.github.com/copilot-connectors/api/v1',
				managedSettingsUrl: 'https://api.github.com/copilot_internal/managed_settings'
			}
		});
	}
}

export default product;
