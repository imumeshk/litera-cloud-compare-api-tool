# Security policy

## Supported versions

Only the latest release receives fixes.

## Reporting a vulnerability

Please **do not open a public issue** for a security problem.

Report it privately: open the **Security** tab of this repository, choose **Report a vulnerability** and describe:

- what you found and why it matters (for example: the API key could be read, a request from another web page could reach the local add-in server, a file could be written outside the intended folder);
- the version (shown in the support bundle's `system-info.txt`), your Windows and PowerShell versions, and the steps to reproduce it.

Please **never include a real API key, real document contents or an unreviewed support bundle** in a report. Use test data and a test key.

This is a community project maintained on a best-effort basis; there is no guaranteed response time, but reports are taken seriously.

## Areas that matter most

- Storage and logging of the Litera API key (Windows DPAPI, never logged, masked in the HTTP trace).
- The add-in server on `https://localhost`: loopback-only listener, per-session token, `Host` / `Origin` checks, the self-signed certificate and where it is trusted.
- Writing result files (folder templates must never escape the chosen output folder).
- The generated Word and Outlook manifests and the registry entries the tool can create (Word catalog / sideload, sign-in entry).

## Hardening tips for users

- Keep the `Data` folder private; it holds your settings and the encrypted API key.
- Use an API key with the narrowest scope your Litera administrator can give you, and rotate it if you suspect it was exposed.
- Turn on *Clean uploads* and *Delete results* in Settings if documents should not stay on the Litera server.
