### Standalone Asset & Telemetry Agent

A decentralized, agent-based hardware tracking solution built for environments lacking traditional MDM/RMM infrastructure. It utilizes a PowerShell GUI client deployed to endpoints to harvest local telemetry, which is securely posted to a Google Apps Script webhook for central aggregation.

**Architecture & Components:**
* **`deploy_asset_agent.bat`**: An administrative wrapper that provisions the target endpoint, configures local environment variables, enforces directory ACLs via `icacls`, and deploys a global shortcut to the Public Desktop.
* **`asset_client.ps1`**: A GUI-driven PowerShell script utilizing WMI/CIM classes to harvest hardware telemetry (CPU, BIOS, MAC/IP, BitLocker status). It writes the user-provided Asset Tag to the local registry for persistence and transmits the JSON payload securely to the backend.
* **`asset_backend.gs`**: A Google Apps Script acting as the webhook receiver. It authenticates inbound payloads via token validation, parses the telemetry into structured Google Sheets, and utilizes an advanced bi-directional trigger to move decommissioned hardware into an archive table.

**Advanced Printer Mapping Logic:**
The backend script contains specialized logic to map peripheral deployments across branches. It distinguishes between pure Network Printers, local USB printers, and Shared USB printers (linking network PCs back to the host PC's IP address rather than duplicating printer rows).

**Usage:**
Update the `$GAS_URL` and `$SECRET` variables to match your Google Workspace Apps Script deployment. Run `deploy_asset_agent.bat` as Administrator on the target endpoint to install the persistent agent.