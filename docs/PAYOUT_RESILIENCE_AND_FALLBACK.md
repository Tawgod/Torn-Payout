# Payout resilience and fallback — Owner direction, 2026-12-11

Status: architecture requirement; implementation and runtime acceptance remain distinct. This supplements the independent web payout development, not a production release approval.

## Operating priority

1. **Primary — Real War web portal.** Eventually the complete independently usable workflow: select ranked war or paid chain, retrieve scoped roster/official reports/shared ROB warehouse attacks, configure weights and finances, calculate, review, approve, issue through authorized manual payment workflow, reconcile official payment evidence, archive exact revisions. No Google Sheets dependency for normal operation.
2. **Secondary — maintained payout spreadsheet.** A functional calculation and preparation fallback, not a viewer or an obligatory bridge. Normally use shared Railway sources when available; support explicit import/export of a selected web report revision and independent spreadsheet calculation. Preserve working Apps Script, formulas, manual inputs and report recall.
3. **Additional contingency — legacy-source payout spreadsheet.** Future deliverable: a separately usable copy or independently configured edition reading the existing faction attack data sheets directly. It must not require the web portal or ROB attack-warehouse proxy. The existing raw-data sheets and collectors continue operating; do not retire them as a consequence of web rollout. Determine the authoritative workbook for each faction; existing TEST legacy mappings are candidates, not certified coverage. Reuse existing data and calculation logic, not a third collection system.

The backup may still require Google Sheets/Apps Script and official report/roster access; using legacy attack sheets alone does not establish independence from Railway credentials or Torn API availability. During implementation, verify independent authorized official-report access or support validated cached/previously exported official reports and roster. Do not distribute or embed API keys in sheet cells or exported files. Clearly distinguish unavailable or stale data from zero activity.

## Shared report contract

- Faction-scoped identity, explicit ranked-war or paid-chain type; one or more chain IDs, optional ranked-war ID only for war, UTC window and source provenance.
- Consistent metric semantics, 15 contribution metrics, raw versus ordinary bonus respect, milestone exclusion, hit caps, chain saves, push windows, expenses, faction deduction and rounding; versions for rules and source inputs.
- Recall prior reports with exact approved payout amounts, criteria, source coverage, and audit status; old reports are not silently recalculated with new rules.
- Preserve existing archived records; reuse approved historical artifacts and shared datasets rather than copy all raw attack history.
- Optional explicit synchronization with report identity, source and target revision, dry-run difference and conflict detection. Never silently overwrite an approved revision, a different faction, or a newer report. Initially use current TEST raw-source export and dedicated Web Payout Preview import; future direct synchronization requires verified authorization and revision checks.
- Only one designated issuance workflow for a report at a time. A fallback is not a second obligation ledger. Before switching payment source, verify approved revision, prior/uncertain payments and official transaction evidence. Never infer payment from a spreadsheet checkbox, an opened link or a preview. No automatic retry. Banking remains unchanged under current Owner instruction.

## Acceptance and priorities

Keep completing native web source access, durable history, calculation parity and safe issuance first. In parallel preserve the existing spreadsheet calculation paths; retain legacy source compatibility as a future resilience deliverable rather than blocking web development. No original spreadsheet/Apps Script edits authorized by this direction.

Required acceptance before calling the fallback operational:
- Both supported factions and ranked-war / paid-chain reports; compare same bounded raw attack IDs/modifiers, official totals, rules, all metrics, expected amounts and final integer rounding.
- Simulate unavailable web portal and unavailable ROB warehouse separately. Confirm spreadsheet can still prepare from the intended available source, and fail visibly for missing inputs. Test prior report recall without live collectors.
- Restore a saved report and verify exact revision and member identities. Test both sync directions, stale/conflicting revisions, and safe resumption after interrupted sync.
- Keep legacy source collectors running. Audit coverage and rate limits without adding duplicate collectors or unnecessary requests.
- Document the handover and duplicate-payment safeguards before enabling any live issue action on a fallback.

## Current implementation boundary

The TEST sheet has explicit existing-data-sheet (read-only) and Railway warehouse source options; direct warehouse configuration and real parity are outstanding. Native web attribution and local draft recall are deployed in Torn Testing. Raw-source export and isolated Web Payout Preview import are available in TEST script v31; direct sync, durable native history, direct source connection and production issuance are not complete. The future separately usable legacy-source spreadsheet has not been created or runtime-certified. Original workbook and Banking are not modified by this document.
