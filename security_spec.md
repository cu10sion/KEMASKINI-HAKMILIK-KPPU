# Spesifikasi Keselamatan Firestore (`security_spec.md`)

## 1. Invarian Data (Data Invariants)
1. **Pengasingan Pemilikan Ketat**: Semua koleksi berada di bawah `/users/{userId}/...` dan hanya boleh diakses oleh pemilik sah yang telah disahkan e-melnya (`request.auth != null && request.auth.token.email_verified == true && request.auth.uid == userId`).
2. **Integriti Identiti**: Setiap dokumen mesti mengandungi `ownerId == request.auth.uid` dan `ownerId` tidak boleh diubah selepas penciptaan (`incoming().ownerId == existing().ownerId`).
3. **Kunci Pemboleh Ubah Laluan (ID Poisoning Guard)**: Semua ID dokumen (`userId`, `configId`, `pdfId`, `rowKey`) dan ID rujukan mesti mematuhi `^[a-zA-Z0-9_\-]+$` dengan panjang 1–128 aksara.
4. **Saiz & Skema Ketat (Anti Shadow Fields & Denial of Wallet)**: Setiap entiti mempunyai fungsi `isValid*` yang menyemak `hasAll(...)` dan `hasOnly(...)`, had panjang `.size()` pada setiap `string`, serta had maksimum elemen pada setiap `list`/`map`.
5. **Integriti Masa Pelayan**: `createdAt` dan `updatedAt` wajib sama dengan `request.time` semasa `create`; `createdAt` kekal abadi semasa `update` dan `updatedAt == request.time`.
6. **Penguncian Keadaan Terminal**: Untuk `crossCheckRows` dan `extractedRows`, rekod dengan `synced == true` tidak boleh diubah suai lagi (`existing().synced == false`).

## 2. Muatan Uji "Dirty Dozen" (12 Serangan yang Wajib Ditolak `PERMISSION_DENIED`)
1. **Akses Tanpa Log Masuk**: Mencuba `get`/`list`/`create` pada `/users/userA/workspaceConfig/default` tanpa `request.auth` -> DITOLAK.
2. **Pengguna Tidak Disahkan E-mel**: Mencuba `create` dengan `request.auth.token.email_verified == false` -> DITOLAK.
3. **Akses Rentas Pengguna (Cross-Tenant Read/Write)**: Pengguna `userB` cuba membaca atau menyenaraikan `/users/userA/processedPdfs` -> DITOLAK.
4. **Pemalsuan Identiti (`ownerId` Spoofing)**: Pengguna `userA` cuba mencipta dokumen di `/users/userA/processedPdfs/file1` dengan `ownerId: "userB"` -> DITOLAK.
5. **Medan Bayangan (Shadow Field Injection)**: Menambah medan tidak dibenarkan seperti `isAdmin: true` atau `role: "superadmin"` dalam payload `workspaceConfig` -> DITOLAK oleh `hasOnly(...)`.
6. **Keracunan ID Laluan (Path ID Poisoning)**: Mencuba `create` pada `/users/userA/crossCheckRows/bad$id` atau ID melebihi 128 aksara -> DITOLAK oleh `isValidId()`.
7. **Keracunan Saiz Rentetan (Denial of Wallet)**: Menghantar `customInstructions` > 2000 aksara atau `evidence` > 1000 aksara -> DITOLAK oleh semakan `.size()`.
8. **Tatasusunan Tidak Terhad (Unbounded List)**: Menghantar `columns` > 30 item atau `alternativeIdentifiers` > 15 item -> DITOLAK.
9. **Pemalsuan Cap Masa Klien**: Menghantar `createdAt` atau `updatedAt` menggunakan tarikh klien dan bukannya `request.time` -> DITOLAK.
10. **Pengubahsuaian Medan Abadi (`createdAt` / `ownerId`)**: Cuba mengubah `createdAt` atau `ownerId` semasa `update` -> DITOLAK.
11. **Kemas Kini Luar Tindakan (`affectedKeys` Bypass)**: Cuba menukar `fileId` atau `fileName` semasa `update` pada `crossCheckRows` -> DITOLAK oleh `affectedKeys().hasOnly(...)`.
12. **Mengubah Rekod Terminal (`synced: true`)**: Cuba menukar `newHakmilikId` atau mengembalikan `synced: false` pada dokumen `crossCheckRows` yang sudah `synced == true` -> DITOLAK.
