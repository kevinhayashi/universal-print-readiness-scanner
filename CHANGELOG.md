# Changelog

All notable changes to this project are documented in this file.
This project adheres to [Semantic Versioning](https://semver.org/).

## [1.0.1] - 2026-06-08

### Fixed

- Universal Print matching now recognizes printers that report a bare numeric model number (for example Canon iR-ADV 4945 and iR-ADV 527), which were previously shown as "Not in list." Added a brand-gated numeric model match as a lower-priority fallback so a number only matches within the same manufacturer.

## [1.0.0] - 2026-06-05

Initial public release.

### Features

- Single-file, zero-install PowerShell scanner with a local, loopback-only web UI (no admin rights, no modules, no Net-SNMP install).
- Concurrent multi-subnet sweep, with an optional ICMP discovery phase that also wakes sleeping printers so they aren't missed.
- SNMP v2c with automatic SNMPv1 fallback per host, spoken directly over UDP using hand-built BER/ASN.1 packets.
- Per-device collection: IP, MAC (IF-MIB `ifPhysAddress`), manufacturer, model, serial, name/location/contact, page count, and which SNMP version answered.
- Universal Print readiness matching against Microsoft's published list (bundled and refreshable via `up-models.txt`), with series-aware and model-number token matching to handle abbreviated device names.
- Printer detection via Printer-MIB presence with a keyword fallback; an "all devices" mode to list every SNMP responder.
- Single-IP diagnostic (ping plus SNMP detail) and CSV export.
