# 🚢 Release Checklist

<p align="left">
  <img alt="Authority" src="https://img.shields.io/badge/Authority-Repository-217346">
  <img alt="Scope" src="https://img.shields.io/badge/Scope-Navigation_only-orange">
</p>

> **Applies to:** `v1.2.2` &nbsp;·&nbsp; **Reviewed commit:** [`029d3d4`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/029d3d4a2fd33413009852b69c2602e03602a621)

This page is a pointer, not a procedure.

---

## 🧭 Where the release process lives

| Document | Holds |
| --- | --- |
| [`RELEASING.md`](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/RELEASING.md) | The authoritative release process and its invariants |
| [`docs/RELEASE_CERTIFICATION_TEMPLATE.md`](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/docs/RELEASE_CERTIFICATION_TEMPLATE.md) | The execution and evidence record for one release |
| This page | Navigation only |

> [!NOTE]
> The certification template is present on `main` at
> [`e4a3303`](https://github.com/danielep71/VBA-DATETIMEPICKER/commit/e4a3303479e4fbb8040bb680926df4620b311bd1)
> (verified 2026-10-29). The former release-branch-only warning is historical.
> This navigation update does not advance the earlier whole-page review stamp
> or certify a release.

---

## ✅ Checklist

1. Confirm the release blockers are resolved.
2. Follow [`RELEASING.md`](https://github.com/danielep71/VBA-DATETIMEPICKER/blob/main/RELEASING.md) for the complete procedure.
3. Record certification evidence in a copy of `docs/RELEASE_CERTIFICATION_TEMPLATE.md`.
4. Where this page and the repository documents differ, **the repository documents are authoritative**.
5. For the unreleased `v1.2.3` work, see
   [#122](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/122).
   [#63](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/63) and
   [#54](https://github.com/danielep71/VBA-DATETIMEPICKER/issues/54) preserve the
   earlier `v1.2.2` certification and documentation history.

---

## ❓ Why this page is thin

<p align="left">
  <img alt="Reason" src="https://img.shields.io/badge/Reason-Drift_prevention-blue">
</p>

This page previously restated the release procedure in full: source-file checks,
naming, build and publish steps, hashing, and a regression matrix.

The wiki is a separate repository. It cannot be updated atomically with a pull
request, so a procedure duplicated here drifts out of step with the one actually
followed — and the copy people read is the one that is wrong.

The rules most likely to drift, and therefore deliberately **not** repeated here:

```text
diff semantics between the previous tag and the candidate
the required build and test order
rebuild, package retest and re-hash when candidate source changes
annotated tag object versus tag target identity
package test matrices
hash procedure
```

Each of those lives in exactly one place, and that place is the repository.

---

## 📚 Related

- [[Testing and Demo Guide|Testing-and-Demo-Guide]] — running the regression pack
- [[Installation and Import|Installation-and-Import]] — what a consumer installs
- [[Public API|Public-API]] — the supported surface a release publishes
