# ADR-8: Approval thresholds for AI operations

Status: Accepted (approved before E0; recorded in E0)

## Decision
An AI operation needs **human approval** before it is applied when any of these holds:

| Trigger | Threshold |
|---|---|
| Modified existing elements | more than 10 |
| Slides touched | more than 3 |
| Removed elements | more than 5 |
| Reference report | any non-empty `referenceReport` |

- Risk is **aggregated across an AI operation group**: the counts of all operations in the group are added before comparing with the thresholds, so splitting a change into small steps does not avoid approval.
- **High-impact destructive actions also need human confirmation**, whatever the counts.

## Why
Small edits should flow; large, wide or destructive changes, and changes that leave dangling references, should be seen by the person who owns the deck first.

## Consequences
- The thresholds are limits, not targets: "more than" means 11, 4 and 6 are the first values that trigger approval.
- Any non-empty `referenceReport` triggers approval however small the change.
- E0 adds no AI operation code, so nothing enforces these yet. The values are recorded here so the phase that implements the gate does not choose its own.

## Open
What counts as "high-impact destructive" beyond the removal threshold, and the shape of `referenceReport`.
