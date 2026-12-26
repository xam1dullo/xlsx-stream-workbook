# Security Policy

## Supported Versions

| Version | Supported |
| --- | --- |
| `2.x` | Yes |
| `1.x` | Security fixes only (upgrade to `2.x` recommended) |

## Reporting a Vulnerability

Please report suspected security vulnerabilities privately through [GitHub Security Advisories](https://github.com/xam1dullo/xlsx-stream-workbook/security/advisories/new). Do not open a public GitHub issue for security reports.

Include as much of the following as you can:

- Affected `xlsx-stream-workbook` version and Node.js version
- Minimal reproduction code or input payload
- Description of the impact and any suggested mitigation

### Response Timeline

- **Acknowledgement**: within 72 hours
- **Initial assessment / remediation plan**: within 7 days

Coordinated disclosure is preferred; credit will be given in the advisory and release notes unless you prefer to remain anonymous.

## Security Guarantees (2.x)

The following guarantees apply to `2.x` releases (which replaced the `1.x` third-party writer and archiver dependencies with native Node.js built-ins):

- **No formula execution**: String cells are always serialized as explicitly typed inline strings (`<c t="inlineStr"><is><t>...</t></is></c>`) and never as `<f>` formula elements. Leading `=`, `+`, `-`, or `@` characters are stored strictly as literal text.
- **Strict XML and OOXML validation**: XML 1.0 illegal control characters are encoded per ECMA-376 `ST_Xstring` (`_xHHHH_`) with literal `_xHHHH_` sequences self-escaped (`_x005F_xHHHH_`). Unpaired UTF-16 surrogates, non-finite numbers, invalid or out-of-range dates, and strings over 32,767 characters are rejected at write time.
- **Zero runtime dependencies**: No third-party runtime packages are installed or executed at runtime, eliminating transitive supply-chain exposure in production.
