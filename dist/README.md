# dist/

This folder is where the packaged build output of the add-in is written locally.
In a fresh clone it holds only this README.

The add-in is built from the VBA source under [`../src`](../src), together with
the [`../demo`](../demo) modules and the [`../test`](../test) harness that the
add-in and the demo workbook carry (see
[`../RELEASING.md`](../RELEASING.md)). It is intentionally **not tracked in git** — it's a binary build artifact, so it's
excluded via `.gitignore`.

To get the add-in, download the latest release asset from the
[Releases page](https://github.com/danielep71/VBA-DATETIMEPICKER/releases). The
demo workbook is published there too, and from `v1.4.0` the starter workbook,
`DATETIMEPICKER-starter-vX.Y.Z.xlsm`. At `v1.3.0` the assets are:

```text
DATETIMEPICKER.v1.3.0.xlam
DATETIMEPICKER-demo-v1.3.0.xlsm
```

Take the exact names from the Release page rather than assuming them. From
`v1.2.0` onward each release lists a SHA-256 for its assets — verify it before
enabling macros.

Installing, enabling, validating and removing a published `.xlam` is described in
[`../INSTALLATION.md`](../INSTALLATION.md).
