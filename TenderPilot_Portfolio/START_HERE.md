# Turn TenderPilot into a portfolio project

Keep this file outside GitHub. The **tenderpilot** folder beside it is the public project. The separate personal script belongs in your private Sheet.

## 1. Try it yourself on your Mac

Open the **tenderpilot** folder, then **docs → index.html** in a browser. Set revenue to HUF 500 million and area to exactly 5,000 m². Revenue meets the minimum. The area fails because the tender says “more than”. Move it to 5,250 m². Preview the bilingual email, then choose **Reply** to see how the automation pauses.

If you have Node installed, open the **tenderpilot** folder in VS Code. In **Terminal → New Terminal** run these commands to reproduce the checks.

```sh
node tests/test.cjs
node tests/demo.cjs
```

The code uses built-in Node modules. The shipped demo needs no installation.

## 2. Publish the sample project

1. Sign in at [GitHub](https://github.com/new). Create an empty public repository named **tenderpilot**. Leave GitHub’s starter files unchecked.
2. Use **uploading an existing file** or **Add file → Upload files**. Drag the contents of **tenderpilot** into the upload area. At the repository root you should see README.md, SETUP.md, docs, src, tests and tools. Keep the folder hierarchy. Include .gitignore if visible. Do not upload the ZIP, this guide, your private script, spreadsheets, tokens or real emails.
3. Commit the files to **main**. Check that the README renders and that **docs/index.html** is one level below the root.
4. In **Settings → Pages**, choose **Deploy from a branch**, select **main** and **/docs**, then save. Use GitHub’s displayed link after deployment. The static demo uses fictional figures. The Google Sheet remains private.
5. Open that link in a private browser window. Test the sliders, five email scenarios and preview. Add the working link to the repository’s **About** website field and at the top of the README. Pin the repository to your GitHub profile.
6. Add the demo to LinkedIn Featured. Put the repository link next to the project on your CV.

**Suggested GitHub description**

Bilingual Hungarian tender screening with verifiable source excerpts, supplier-specific comparisons and approval-based Gmail automation.

## 3. Record a 45-second walkthrough

| Seconds | Show | Say |
| --- | --- | --- |
| 0–10 | Initial demo | A cleaning company needs to decide which tenders deserve a closer look. This example starts HUF 200 million below the minimum. |
| 10–22 | Move both sliders to the thresholds | The revenue minimum allows equality. The area condition is stricter, so exactly 5,000 square metres still fails. |
| 22–32 | Increase area and preview the email | The supplier sees Hungarian evidence and English side by side. The final eligibility decision stays with a person. |
| 32–45 | Choose Day 5, then Reply | The first email requires approval. After five days of silence one reminder can go out. A detected reply pauses automation. |

Record only the fictional demo. On macOS, Shift + Command + 5 opens the recording controls.

## 4. Explain your contribution honestly

**CV entry**

**TenderPilot — Bilingual procurement screening | Google Apps Script, JavaScript, REST APIs, Gmail, Cloudflare Workers AI**

- Built an AI-assisted prototype to screen Hungarian cleaning tenders against supplier revenue and reference-area requirements, with side-by-side Hungarian and English evidence.
- Integrated approval-based Gmail follow-ups and subscriber reports with duplicate suppression and reply checks. Validated the workflow using 194 offline assertions.

Use the second bullet once you have run the checks and can explain them. Keep “prototype” until you have a working pilot. If asked how you built it, say which parts you used AI to implement and which installation, testing, domain choices and revisions you handled yourself.

**Interview talking point**

“I let AI select source passages, then check that the text actually exists. The numeric comparison is ordinary JavaScript. If the evidence is unclear, the user sees a manual-review result. The hardest email case is a timeout after Gmail may already have accepted a send. I chose to hold that address until the owner checks Sent.”

**Measure a real outcome next**

Manually review a sample of 20 current or historical notices. Track the number with comparable requirements, correct extractions, missed thresholds, false matches and median minutes per review. Save only aggregate figures for your portfolio. Share the denominator, time period and mistakes alongside any improvement. Never invent revenue, customers or time savings.

[GitHub Pages publishing instructions](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)
