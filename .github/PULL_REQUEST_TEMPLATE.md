<!-- Edit data/free-domains.csv directly (plain text, opens in Excel). One row per suffix. CI validates automatically. -->

## Change type

- [ ] Add a suffix
- [ ] Correct an existing entry
- [ ] Mark a status change (Registration paused / Active / Discontinued)
- [ ] Other

## New entry

Fill in the template row below and **append it to the end of `data/free-domains.csv`** (column order matches the header row; commas inside fields are escaped automatically). Skip this section for corrections.

```
example.org,Example Provider,Yes,Yes,Free; conditions and renewal policy explained,https://example.org/register,None,None,https://example.org/terms,https://example.org/privacy,Active,Community project,one-line note,2026-12-31
```

| Column | Meaning |
| --- | --- |
| Domain | Suffix listed in the PSL PRIVATE section |
| Provider | Operating organization (per site footer / terms / PSL submitter comment) |
| In PSL / NS Delegation | `Yes` or `No` only |
| Conditions & Renewal | Account requirements, review flow, quotas, renewal / recycling policy |
| Apply URL | Official registration entry point |
| Whois / RDAP | Working channel URL after probing; write `None` if there is none |
| Terms / Privacy | Official URLs; note the location if there is no separate page |
| Status | `Active` / `Registration paused` / `Discontinued` |
| Category | `Nonprofit organization` / `Community project` / `Dynamic DNS` |
| Listed | The date you verified everything, `YYYY-MM-DD` |

## Verification checklist (CI re-checks these automatically)

- [ ] The suffix is listed in the official [PSL file](https://publicsuffix.org/list/public_suffix_list.dat) (grep evidence welcome)
- [ ] Registration is currently free and open (or the status is honestly marked)
- [ ] Conditions / renewal policy come from the provider's official site or GitHub (sources below)
- [ ] Whois / RDAP were actually probed; unreachable channels are marked `None`
- [ ] Terms and privacy URLs point to official pages

## Sources

- Source 1:
- Source 2:
