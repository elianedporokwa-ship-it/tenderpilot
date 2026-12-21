[README.md](https://github.com/user-attachments/files/36632108/README.md)
# TenderPilot

**Bilingual tender screening for Hungarian cleaning companies**

A small supplier can spend time reading a tender before finding a single requirement that rules it out. TenderPilot looks for two comparable conditions, shows the source wording alongside English, and lets the supplier decide whether a closer review is worthwhile.

**Try it in a minute** — Download the repository and open [docs/index.html](docs/index.html) in a browser. The demo runs offline with fictional figures. It uses the same screening and report functions as the Google Sheets project. No Google account, API key or inbox connection is needed for the demo.

## A decision you can reproduce

A fictional library contract asks for at least HUF 500 million of combined net cleaning revenue over three years and a reference covering **more than** 5,000 m². Move the sliders in the demo and preview the bilingual report.

| Supplier input | Result | Reason |
| --- | --- | --- |
| HUF 300 million | HUF 200 million short | The stated minimum is HUF 500 million. |
| HUF 500 million | Threshold met | Equality satisfies “at least”. |
| 5,000 m² | Threshold missed | The reference must exceed 5,000 m². |
| 5,250 m² | Threshold met | The area is 250 m² above the threshold. |

Meeting both checks leaves other eligibility conditions open. A human must verify the procurement documents.

## How it works

```mermaid
flowchart TD
    A["TED active competition notices"] --> B["Normalize and check IDs, lots and dates"]
    B --> C["Select exact Hungarian excerpts"]
    B --> D["Owner workbook with all results"]
    C --> E["Parse supported numeric requirements"]
    E --> F["Compare with the approved supplier profile"]
    F --> G["Bilingual subscriber report"]
    H["Owner approves a subscriber"] --> I{"Reply, expired trial or duplicate?"}
    I -->|Yes| J["Hold or skip"]
    I -->|No| G
    G --> K["Send one private Gmail message per subscriber"]
```

- **Data ingestion.** Google Apps Script queries the TED Search API for active competition notices from Hungarian buyers under CPV 9091*. It checks pagination and aborts incomplete results.
- **Evidence.** Optional Cloudflare Workers AI selects candidate excerpts from public criteria. Exact source matching rejects invented figures. Narrow Hungarian text rules handle revenue and reference area. Google LanguageApp translates public text. Numeric comparisons use the original wording.
- **Delivery.** The owner approves the initial message and the exact wording of one follow-up. At the daily check, Gmail activity can pause delivery. Reports require separate approval and a company profile or a choice to receive general alerts.
- **Isolation.** The private report may contain a workbook link and owner-specific assumptions. Subscriber messages use a separate renderer that accepts only selected public fields and that recipient’s comparison.
- **Recovery.** Before requesting delivery, the script stores a hold. If Gmail times out after accepting a message, the next run leaves the address on hold. This trades an occasional manual check for a lower risk of double sending.

## Reproduce the checks

Use a recent Node.js release. The suite uses built-in modules and simulated services. Run from the repository root.

```sh
node tests/test.cjs
node tests/demo.cjs
```

The main suite counts **194 offline assertions** across data ingestion, AI fallback, bilingual formatting, per-contact approvals, duplicate suppression, trial expiry, delivery uncertainty and profile separation. The demo suite exercises the two numeric boundaries, email preview, five delivery scenarios and reset using a minimal DOM. It does not test browser layout. Rebuild the demo after changing the source with `node tools/build-demo.cjs`.

| Path | Purpose |
| --- | --- |
| [src/Code.gs](src/Code.gs) | Full bound Apps Script with fictional prospect names and a neutral signature |
| [SETUP.md](SETUP.md) | Private installation, quotas, smoke test and recovery |
| [tests/test.cjs](tests/test.cjs) | Local Google service mocks and end-to-end workflow simulations |
| [tests/demo.cjs](tests/demo.cjs) | Offline checks on the bundled HTML |
| [docs/index.html](docs/index.html) | Standalone interactive example for GitHub Pages |
| [tools](tools) | Rebuild script and HTML template |

## What remains unproven

This is a prototype. Offline checks cannot establish live Gmail delivery, search indexing speed, AI accuracy across all tenders, customer demand, revenue or time saved. The feed covers TED. It can miss domestic-only opportunities in Hungary’s EKR system. Multi-lot notices, missing dates and same-day deadlines stay out of automatic subscriber emails.

A useful pilot would compare extracted requirements with a human review of a dated sample, record missed notices and false matches, and measure review time before and after using the tool. Report the sample size alongside the results.

## References

[TED Search API](https://docs.ted.europa.eu/api/latest/search.html) · [Google Apps Script quotas](https://developers.google.com/apps-script/guides/services/quotas) · [Gmail service](https://developers.google.com/apps-script/reference/gmail/gmail-app) · [Cloudflare Workers AI pricing](https://developers.cloudflare.com/workers-ai/platform/pricing/)

The public edition uses AI-assisted code, fictional leads and simulated mailboxes. No live customer records or service credentials are bundled.
