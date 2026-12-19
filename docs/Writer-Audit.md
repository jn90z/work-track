## Who last saved a file?

Work Track distinguishes three sources: **audited writer** (server Security log), **document last saved by** (embedded metadata), and **file owner** (security descriptor). They are never used as substitutes for one another.

### Windows server audit — applies to CAD, PDF, Office and every other file type

Windows Server can record authenticated accounts that use file-write access when successful File System auditing and a matching audit entry (SACL) are already configured. This is the primary way to attribute writes to arbitrary files across the SMB share. A file timestamp alone does not contain the account that modified it.

**Ask your IT team:**

- Which actual Windows server hosts the share (not just a DFS alias)?
- What server-local directory exactly corresponds to the mapped folder you intend to scan? For example, client `X:\Engineering` might correspond to `D:\Shares\Engineering` on FILE01.
- Is successful File System auditing enabled, and are the in-scope folders configured to audit successful file data writes/appends with inheritance?
- Can IT provide scoped, authorized read access to the Security log or export the relevant Security log events to an EVTX file? How far back do retained events go?

Work Track does not enable auditing, modify folder SACLs, request elevated credentials or install services. Have IT configure and approve any changes to server audit policy; audit volume, retention and employee privacy must be considered.

In the GUI, select your scan folder, click **Settings...**, enable **Use authorized Windows Server file-write audit records**, enter the actual file server computer name and matching server-local folder, and optionally browse to an IT-provided Security EVTX export. Leave EVTX blank to read the remote Security log with your current Windows credentials. Verify the path mapping, then scan. Changing the scan folder requires a new mapping or explicit confirmation to scan without audit evidence.

The tool reads existing Security event 4663 records from the time range represented by matched files. It filters for file-data write/append access, matches the server and exact path, and correlates the event timestamp to the last-write timestamp within a configurable ±120-second default window (1–900 seconds). If one account qualifies, the latest qualifying event from that account is displayed, with its record ID, time, server, SID and path in CSV. Multiple qualifying accounts are flagged as **Conflicting audited accounts** and no writer is assigned.

**Interpretation:** "Correlated server write" is evidence of a recorded file-data write, not a guarantee that it is the user who completed the last save. Network/application behavior, timestamp preservation, service accounts, temporary-file replacement/renames, clock differences and log retention can prevent reliable attribution. Events referencing other paths, stale events, read-only events, attribute-only writes and events from other servers are excluded. No matching event means unknown, not that nobody edited the file. Auditing cannot reconstruct missing past events. Direct remote reading requires authorized access and appropriate event-log RPC connectivity. EVTX export should be made by trusted IT staff and kept private.

### Embedded Office metadata — supplementary

For modern Office ZIP-based formats (Word, Excel, PowerPoint, Visio, including supported macro-enabled formats), Work Track reads only the conventional `docProps/core.xml` package entry and extracts `lastModifiedBy` and the embedded modification time without launching Office or executing macros. This is an application-supplied name, can be stale or changed, and is not a verified Windows account. Old binary Office formats, PDF and arbitrary CAD formats are not assumed to contain a reliable last editor. Disable this option for a faster audit-only scan; encrypted or malformed Office packages may show unavailable metadata.

The NTFS/security owner may be a creator, service account, administrator, group or subsequently assigned owner. Ownership is **not evidence of who last saved the file**.

## References

- [Windows event 4663 — audited object access](https://learn.microsoft.com/windows/security/threat-protection/auditing/event-4663)
- [Audit File System](https://learn.microsoft.com/windows/security/threat-protection/auditing/audit-file-system)
- [GetNamedSecurityInfoW](https://learn.microsoft.com/windows/win32/api/aclapi/nf-aclapi-getnamedsecurityinfow)
