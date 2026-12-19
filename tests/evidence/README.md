<a id="host-evidence-records"></a>

# 🖥️ Host evidence records

**K-NSFR** · [Overview](../../README.md) · [Documentation](../../README.md#documentation) · [Host evidence](../../docs/validation/HOST_EVIDENCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../../README.md#status)

This folder holds one JSON record per tested commit, named
`<candidate SHA>.json`, and `sync/` holds the
[synchronization records](../../docs/validation/HOST_EVIDENCE.md#synchronization-record)
of the template round trip (#195). `fixtures/` holds
the [fixture records](../../docs/validation/HOST_EVIDENCE.md#fixture-record)
of the registered fixtures run by the engine (#138).
`operation/` holds the
[operation records](../../docs/validation/HOST_EVIDENCE.md#operation-record)
of the engine's success, primary error and failed restore cases (#137).
[Host evidence](../../docs/validation/HOST_EVIDENCE.md)
defines the record and how to make one; the `host-evidence` gate validates
every record here against the Git history.

| Record | Host | Result |
| --- | --- | --- |
| [`5231985`](523198552eee8296b1dfa4e72344c2a8e5d55cfd.json) | Windows 11 Enterprise 25H2, Microsoft 365 Apps build 20430.20180, 64-bit; recorded 2026-11-09 | PASS (#12, #14) |
| [`dec4ad5`](dec4ad555db1240f8c2f0361c5de47e36f059528.json) | The same host; recorded 2026-11-09 | PASS, the first run of `tools/host/Verify-NSFR-Branch.ps1` (#14) |
| [`87d4618`](87d461818831636be270c42db8d45c835c9d6e6b.json) | The same host; recorded 2026-11-10 | PASS, the v0.1.0 release candidate (#22) |
| [`sync/e85af34`](sync/e85af345d203cd50e0ebe9ecda09622af2704530.json) | Windows 11 Enterprise 25H2, OS build 26200.9974, Microsoft 365 Apps build 20527.20194, 64-bit; recorded 2026-12-11 | PASS, the template and synchronization round trip (#195) |
| [`sync/658717c`](sync/658717c99c7905a62f83df8521ce0e9233fa497d.json) | The same host; recorded 2026-12-19 | PASS, the round trip with the twelve components of the admitted engine (#137) |
| [`operation/658717c`](operation/658717c99c7905a62f83df8521ce0e9233fa497d.json) | The same host; recorded 2026-12-19 | PASS, the four operation and cleanup cases (#137) |
| [`fixtures/ca1be29`](fixtures/ca1be29217e02d0fe3f875a593648332535ba120.json) | The same host; recorded 2026-12-19 | PASS, both registered fixtures, `FX-0001` and `FX-0002` (#138) |
