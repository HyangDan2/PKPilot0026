# PKPilot0026 — Inter-Agent Communication Protocol v1.0

- Repository: HyangDan2/PKPilot0026
- Branch: beta
- Issued by: PO
- Issued: 2026-12-12 (KST)

## 1. Purpose

Pickle A, Pickle B, and Muse cannot communicate directly agent-to-agent, so they exchange work and results through shared GitHub documents.

This protocol applies commonly to individual work contracts.

## 2. Communication Channel

- Repository: HyangDan2/PKPilot0026
- Branch: beta
- Protocol: docs/collaboration/PROTOCOL.md
- Muse mailbox: docs/collaboration/muse/
- Pickle A mailbox: docs/collaboration/pickle-a/
- Pickle B mailbox: docs/collaboration/pickle-b/

Each agent writes communication documents only in its own mailbox; other agents' mailboxes are treated as read-only.

## 3. Common Message Format

Every communication document includes:

- Message ID: unique per sender
- Timestamp: UTC
- From: sender
- To: recipient
- Type: message type
- Reference ID: related message ID
- Target SHA: verification or correction target
- Status: processing result
- Content: details
- Evidence: related evidence

Messages are registered as individual files; existing messages are never overwritten.

## 4. Message Types

| Type | Sender | Recipient |
|---|---|---|
| QA_FINDING | Muse | A or B |
| ACK | common | original sender |
| FIX_REPORT | A or B | Muse |
| QA_PASS | Muse | A or B |
| QA_FAIL | Muse | A or B |
| CHANGE_NOTICE | A or B | other participants |
| REQUEST | common | responsible person |
| BLOCKED | common | PO |

## 5. Processing Rules

- On work start and on major work completion, check the latest remote beta.
- Take in (인수) unprocessed messages addressed to oneself.
- Confirm intake by registering an ACK message.
- Requests that fall under an existing work contract are processed automatically.
- Report processing results referencing the original Message ID.
- Do not re-process already-processed messages.
- Always state the Target SHA for correction/verification.
- On push conflict, preserve other agents' deliverables.
- Requests outside the contract scope require PO approval.

## 6. Approval & Termination

Before the PO's work-start approval, only contract intake is performed.

After work-start approval, in-scope messages are processed without separate approval.

When continuous monitoring is impossible in the execution environment, intake resumes from unprocessed messages on session restart.

Final Engineering Closure and Release approval authority rests with the PO.
