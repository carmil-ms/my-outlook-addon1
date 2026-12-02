# Copy message link for Outlook

A sideloadable Outlook add-in with a **Copy message link** message-toolbar button.
It reads `Office.context.mailbox.item.internetMessageId` (the MIME `Message-Id`),
keeps or adds its surrounding angle brackets, URL-encodes the complete value,
and copies:

```text
https://outlook.office365.com/mail/deeplink?InternetMessageID=%3Cmessage%40example.com%3E
```

Encoding `@` as `%40` is equivalent to leaving it unescaped. The decoded
`InternetMessageID` includes `<` and `>`.

## Copy formats

The pane's **Copy as** selector offers three versions:

- **Bare link**: the Outlook deep-link URL.
- **HTML `<a>` tag**: `<a href="URL" target="_blank">TEXT</a>`.
- **Markdown link**: `[TEXT](URL)`.

Opening the pane still attempts to copy the bare link automatically. Selecting
another format updates the preview; click **Copy HTML** or **Copy Markdown** to
copy that source text. The **Open in Outlook** action always uses the bare URL.

HTML and Markdown link text is `yyyy-MM-dd - Sender - Subject`, capped at 50
Unicode code points without an added ellipsis. The date comes from Outlook's
`dateTimeCreated` in UTC. The sender uses the From display name, falling back to
the From email address if the name is empty after sanitizing. HTML/Markdown
delimiters are removed from the label, and whitespace is normalized. An empty
subject is omitted. If date or sender metadata is unavailable, the pane shows
an error for labeled formats; the bare link remains available.

HTML and Markdown are copied as literal source, not a rendered rich-text
clipboard entry. Message-ID punctuation is URL-encoded so the same URL is safe
inside either format.

## GitHub Pages hosting

`manifest.xml` targets the intended GitHub Pages site for
[carmil-ms/my-outlook-addon1](https://github.com/carmil-ms/my-outlook-addon1):
<https://carmil-ms.github.io/my-outlook-addon1/taskpane.html>.

The URL becomes usable only after the files are uploaded and GitHub Pages is
enabled. Publish `index.html`, `taskpane.html`, `taskpane.css`, `taskpane.js`,
`message-link.js`, `manifest.xml`, and `assets/` at the Pages site root.
In the repository's **Settings > Pages**, choose **Deploy from a branch** and
select the branch containing those files with **/ (root)** as the folder.
No backend or custom response headers are required.

Once deployed, sideload `manifest.xml`. GitHub Pages provides HTTPS, so local
Node.js, PowerShell, and certificate setup are not required for hosted use.
Office.js still loads from Microsoft's CDN, and Outlook's clipboard permissions
still apply.

## Run locally

For local development, sideload `manifest.local.xml` instead of `manifest.xml`.

### IIS Express HTTPS (port 44300)

The local manifest targets `https://localhost:44300`. The IIS Express test
artifacts are in `tests\iisexpress\`: `iisexpress.config` and
`Start-IISExpress.ps1`. The configuration is derived from the installed IIS
Express template and uses a static-file application pool for the
`OutlookMessageLink` site. The launcher resolves both the config and output
directory relative to itself, so it can be called from any working directory.
The config remains excluded from Git as a local test artifact. The launcher does
not change the default IIS Express configuration.

```powershell
Set-Location '<path-to-addon>\output'
& '.\tests\iisexpress\Start-IISExpress.ps1'
```

Keep that process running while using the add-in. The earlier HTTP site on port
3000 can remain unchanged. IIS Express uses the existing development certificate
binding for port 44300; this configuration does not install or trust certificates.

Open <https://localhost:44300/taskpane.html> in Edge and confirm it loads without
a certificate warning. If necessary, inspect the IIS Express localhost development
certificate and explicitly trust its public certificate for your Windows account.
Then remove and reinstall the custom Outlook add-in using `manifest.local.xml`.
The manifest version is incremented so the local endpoint change is identifiable.
The hosted manifest and GitHub deployment are unchanged.

#### Repairing the diagnosed certificate-key failure

If certificate tools report `Keyset does not exist` for the certificate bound
to port 44300, `tests\iisexpress\Repair-LocalHttps.ps1` can replace that broken
binding. Run it explicitly from an elevated PowerShell window; it is never
called automatically by the launcher.

```powershell
& '.\tests\iisexpress\Repair-LocalHttps.ps1'
```

The repair checks the expected old certificate thumbprint before changing
anything, creates a non-exportable localhost server key in `LocalMachine\My`,
and updates only the existing port 44300 binding. It preserves the old
certificate and other ports. Its log is written to
`$env:TEMP\Repair-LocalHttps.log`; the public `localhost.cer` file is written
alongside the script. No private key is exported.

Then, in PowerShell running as the Windows user who uses Edge and Outlook:

```powershell
Import-Certificate -FilePath '.\tests\iisexpress\localhost.cer' -CertStoreLocation 'Cert:\CurrentUser\Root'
```

Only trust the public certificate after confirming that its thumbprint matches
the new port 44300 binding. A successful HTTPS request without bypassing
certificate validation is required before testing the add-in in Outlook.

### Optional bundled Node server (port 3000)

The bundled Node server still uses port 3000. Before using it instead of IIS
Express, change every `https://localhost:44300` URL in `manifest.local.xml` to
`https://localhost:3000` and reinstall that manifest. The Node server does not
use `tests\iisexpress\iisexpress.config`.

Requires Node.js 22+ and PowerShell 7 (`pwsh`) on Windows. No npm dependencies,
account credentials, Graph permissions, or build tool downloads are required.

```powershell
Set-Location '<path-to-addon>\output'
npm run build
npm start
```

Keep the server running while using the add-in. It listens only on loopback,
serves an allowlist of add-in files, and does not log or store message data.
Office.js loads from Microsoft's CDN.

### Trust the Node server's local HTTPS certificate

The server creates a short-lived localhost certificate and keeps its private
key **only in memory**. The public certificate is saved as `localhost.cer`
inside this folder. No secrets or private keys are written to OneDrive.

After starting the server, in another PowerShell window, inspect the public
certificate before explicitly trusting it for your Windows account:

```powershell
Set-Location '<path-to-addon>\output'
$cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new((Join-Path $PWD 'localhost.cer'))
$cert | Format-List Subject, Thumbprint, NotBefore, NotAfter
Import-Certificate -FilePath '.\localhost.cer' -CertStoreLocation 'Cert:\CurrentUser\Root'
```

Trusting a development certificate is a user-controlled Windows configuration
change; the add-in/server does not do it automatically. Follow your organization's
policy. Visit <https://localhost:3000> and confirm it loads without a certificate
warning before sideloading. Outside Outlook, the page correctly says to open it
from a message.

**Every server restart creates a new certificate**, so trust the new public
certificate after restarting. To remove an old certificate, use the thumbprint
you inspected (replace `EXACT_THUMBPRINT`):

```powershell
Remove-Item 'Cert:\CurrentUser\Root\EXACT_THUMBPRINT'
```

This deliberate development-only approach avoids storing private keys in the
OneDrive-hosted output folder. `manifest.local.xml` retains the localhost URLs;
`manifest.xml` uses the GitHub Pages URLs. The local server and certificate are
not needed when using the hosted manifest.

## Sideload

1. Open <https://aka.ms/olksideload> or <https://outlook.cloud.microsoft/mail/inclientstore>.
2. Select **My add-ins** > **Custom Addins** > **Add a custom add-in** > **Add from File**.
3. Choose this folder's `manifest.xml` for GitHub Pages hosting, or
   `manifest.local.xml` for the local server, and accept the installation prompt.
4. Open a received or sent email in Outlook with the reading pane enabled.
5. Select **Copy message link** in the message toolbar/ribbon. Depending on the
   client and toolbar configuration it may appear under **Apps** or **...**.
6. The pane attempts to copy immediately. If Outlook or the browser blocks it,
   click **Copy link** in the pane to provide a direct user gesture. If clipboard
   access remains blocked, the URL is selected for Ctrl+C (Command+C on Mac).

## Behavior and limitations

- Uses the XML add-in-only manifest for manual file sideloading. Targets message
  read mode in Outlook on the web and supported Windows/Mac desktop clients;
  there is no mobile command or compose command.
- Requests only `ReadItem`. It does not modify email, call Graph, or request mailbox-wide access.
- Outlook's browser/webview controls clipboard permissions. A guaranteed invisible,
  single-click copy cannot be promised on all clients. The visible pane provides
  an explicit retry and manual-copy fallback; success is shown only when a copy
  API reports success.
- If the pane is already open, use its **Copy link** button to copy again.
  The current Outlook item is re-read on every click. The pane is not pinnable.
- Missing or malformed Internet Message IDs produce an error, not a fabricated link.
  Recently sent items may not expose their Internet Message ID yet; wait and
  reopen the message rather than copying a different kind of item identifier.
- Pasting/opening the URL navigates to Outlook on the web using the exact endpoint
  requested; it is not a native desktop `outlook:` URI.
- The signed-in account must have access to the message in the relevant mailbox.
  Links do not grant access. Shared-mailbox and cross-account resolution depend
  on Outlook's deep-link support and are not guaranteed.
- Local automated checks cannot establish whether a signed-in Outlook client
  installs the manifest, permits clipboard writes, or resolves a real message.

## Checks

```powershell
npm test
```

After sideloading, copy a real message link, paste it into a text editor, verify
the `InternetMessageID` decodes to the full MIME Message-ID including brackets,
and open it in a browser signed into the same mailbox. Confirm the selected
message opens. Repeat on the Outlook clients you intend to use.

## Microsoft references

- [Sideload Outlook add-ins for testing](https://learn.microsoft.com/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing)
- [Outlook add-in quickstart](https://learn.microsoft.com/office/dev/add-ins/quickstarts/outlook-quickstart-yo)
- [MessageRead.internetMessageId](https://learn.microsoft.com/javascript/api/outlook/office.messageread#outlook-office-messageread-internetmessageid-member)
- [Create add-in commands](https://learn.microsoft.com/office/dev/add-ins/develop/create-addin-commands)
