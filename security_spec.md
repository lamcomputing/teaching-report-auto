# OEA Báo Cáo — Firestore Security Specification (Phase 0)

## 1. Data Invariants
1. **Master Source of Truth**: `/workspaces/{workspaceId}` is the parent resource (`oea_main`). All subcollection documents (`teacherInputs`, `targetReports`, `classProfiles`, `sessions`) MUST reference an existing parent workspace (`exists(...)` on create, `get(...)` Master Gate on read/write) and bind `data.workspaceId == workspaceId`.
2. **Verified Identity**: All writes require a signed-in user with `request.auth.token.email_verified == true`.
3. **Immutable Ownership & Timestamps**: `ownerId` (on Workspace), `workspaceId` (on subcollections), and `createdAt` are immutable after creation. Every create sets `createdAt == request.time && updatedAt == request.time`; every update sets `updatedAt == request.time`.
4. **Strict Key & Size Boundaries**: No shadow/ghost fields allowed (`keys().hasAll(...) && keys().hasOnly(...)` + `affectedKeys().hasOnly(...)`). Every string and array enforces explicit max size limits.
5. **No Blanket List / No PII Leakage**: `/workspaces` forbids `list` (only single-doc `get` on known IDs); subcollection `list` queries strictly bind `resource.data.workspaceId == workspaceId` and evaluate parent workspace access. No emails, phone numbers, or addresses are stored in Firestore documents.

## 2. The "Dirty Dozen" Payloads (Expected: PERMISSION_DENIED)
1. **Unauthenticated read**: `get /workspaces/oea_main` with `auth: null` -> DENIED.
2. **Unverified email write**: `set /workspaces/oea_main` with `email_verified: false` -> DENIED.
3. **Admin email spoof**: `delete /workspaces/oea_main` with `email: 'hieult.oeavietnam@gmail.com', email_verified: false` -> DENIED.
4. **Shadow/Ghost field injection**: `create /workspaces/oea_main/teacherInputs/gv_01` with extra key `isAdmin: true` -> DENIED.
5. **Identity spoofing (`updatedBy`)**: `create /workspaces/oea_main/sessions/s1` with `updatedBy: 'other_uid'` != `request.auth.uid` -> DENIED.
6. **Orphaned subcollection write**: `create /workspaces/nonexistent_ws/teacherInputs/gv_01` -> DENIED (parent workspace does not exist).
7. **Cross-workspace `workspaceId` mismatch**: `create /workspaces/oea_main/sessions/s1` with `workspaceId: 'other_ws'` -> DENIED.
8. **ID Poisoning**: `create /workspaces/oea_main/sessions/${'a'.repeat(200)}` or invalid chars `../hack` -> DENIED by `isValidId()`.
9. **Resource Exhaustion (Value Poisoning)**: `update /workspaces/oea_main/sessions/s1` setting `finalComment` to 10KB string (> 2500 chars) -> DENIED.
10. **Immutable field tampering**: `update /workspaces/oea_main` attempting to change `ownerId` or `createdAt` -> DENIED.
11. **Client timestamp forgery**: `create /workspaces/oea_main/teacherInputs/gv_01` with client-supplied `createdAt` != `request.time` -> DENIED.
12. **Blanket workspace scraping**: `list /workspaces` -> DENIED (`allow list: if false`).
