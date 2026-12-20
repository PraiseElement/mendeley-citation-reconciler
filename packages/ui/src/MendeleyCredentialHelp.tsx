import { ChevronDownIcon, ExternalLinkIcon } from './icons.js';

export interface MendeleyCredentialHelpProps {
  redirectUri: string;
}

export function MendeleyCredentialHelp({ redirectUri }: MendeleyCredentialHelpProps) {
  return (
    <details className="mcr-ui-disclosure">
      <summary>
        <span>How to obtain Mendeley API credentials</span>
        <ChevronDownIcon className="mcr-ui-disclosure-chevron" />
      </summary>
      <div className="mcr-ui-disclosure-body">
        <ol className="mcr-ui-steps">
          <li>
            Sign in at{' '}
            <a
              href="https://dev.mendeley.com/myapps.html"
              target="_blank"
              rel="noopener noreferrer"
              style={{ color: 'var(--mcr-brand)', fontWeight: 600 }}
            >
              dev.mendeley.com <ExternalLinkIcon />
            </a>{' '}
            with your Mendeley / Elsevier account.
          </li>
          <li>
            Under <strong>Register a new app</strong>, enter any application name and description.
          </li>
          <li>
            Set the <strong>Redirect URL</strong> to:{' '}
            <code className="mcr-ui-code">{redirectUri}</code>
          </li>
          <li>
            Click <strong>Generate secret</strong>, copy the secret, and submit the form to receive
            your numeric <strong>Client ID</strong>.
          </li>
          <li>
            Open <strong>Advanced Settings</strong> below to paste your Client ID and Client Secret
            (kept strictly in memory for this session only), then click{' '}
            <strong>Connect to Mendeley</strong>.
          </li>
        </ol>
      </div>
    </details>
  );
}
