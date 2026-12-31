# Security Specification — TirtaMeter DATA2025

## 1. Data Invariants
1. Every document in `DATA2025/{recordId}` belongs strictly to one authenticated, email-verified user (`ownerId == request.auth.uid`).
2. `ownerId` and `createdAt` are immutable after creation; `updatedAt` must always equal `request.time`.
3. `createdAt` on creation must equal `request.time`.
4. All document IDs (`recordId`, `userId`) must satisfy `^[a-zA-Z0-9_\-]+$` with length `<= 128`.
5. Exact schema keys are enforced via `hasAll` and `hasOnly` — no shadow/ghost fields are allowed.
6. Every numeric field (`meterAwal`, `meterAkhir`, `pemakaian`, `tarif`, `lampu`, `admin`, `tagihan`) is bounded (`>= 0`, `<= 999999999`), with `meterAkhir` permitting `null` for rollover control sheets.
7. Every string field is strictly length-bounded matching `firebase-blueprint.json`.
8. `allow list` on `DATA2025` explicitly enforces `resource.data.ownerId == request.auth.uid`; blanket signed-in reads are forbidden.
9. `pengaturan/{userId}` can only be read or written when `userId == request.auth.uid` and `email_verified == true`.
10. `tarifGolongan` array in `pengaturan` is bounded to `<= 20` items with first-element map shape verification.

## 2. The "Dirty Dozen" Payloads (Expected: PERMISSION_DENIED)
1. **Unauthenticated read/write** to `/DATA2025/rec_1` without `request.auth`.
2. **Unverified email write**: `request.auth.token.email_verified == false` creating `/DATA2025/rec_1`.
3. **Identity spoofing**: Creating `/DATA2025/rec_1` with `ownerId: "other_user_uid"` != `request.auth.uid`.
4. **Shadow/ghost field injection**: Creating `/DATA2025/rec_1` with extra field `isAdmin: true`.
5. **Immutable field mutation**: Updating `ownerId` or `createdAt` on an existing `/DATA2025/rec_1`.
6. **Client timestamp forgery**: Creating `/DATA2025/rec_1` with `createdAt` set to a spoofed past timestamp instead of `request.time`.
7. **ID poisoning**: Creating `/DATA2025/` with a 200-char ID or invalid characters (`../bad$id`).
8. **String overflow (Denial of Wallet)**: Setting `alamat` to a 5,000-character string or `nama` to 1,000 characters.
9. **Value poisoning**: Setting `tagihan: "gratis"` (wrong type) or `meterAwal: -50` (negative number).
10. **Blanket list scraping**: Querying `/DATA2025` without `where('ownerId', '==', auth.uid)`.
11. **Cross-tenant PII get**: Reading `/DATA2025/other_rec` belonging to another user.
12. **Array flooding in settings**: Setting `tarifGolongan` to 100 items or injecting non-map elements in `/pengaturan/{userId}`.
