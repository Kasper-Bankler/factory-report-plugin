# Build and present the Weekly Factory Report demo

The presenter uses two chats. In the first, Plugin Creator saves the reusable instructions, Word template and Python script. In the second, the installed plugin uses that week's two CSVs to produce a Word draft. You can perform the whole demo from ChatGPT.

## 1. Gather the files

| When | Files | What they do |
|---|---|---|
| First chat, during creation | `SKILL.md`, `weekly_template.docx`, `weekly_report.py` | Define the reporting workflow, Word layout and calculation. Upload these three together. |
| Second chat, when drafting | `measurements.csv`, `deviations.csv` | Supply one week of synthetic factory readings and shift-log entries. Upload both together. |
| Presenter reference | `example_weekly_report.docx` | Open this completed example to compare the live result. Keep it out of both uploads. |

## 2. Open Plugin Creator

In ChatGPT, open **Plugins** in the sidebar. Find and install **Plugin Creator** if needed. Start a chat, type `@plugin-creator` and select the matching entry. You can also start from **Plugins → Add (+)**. Use the workspace where you intend to run the demo. For the report run, choose a file-capable chat with Python execution. Select **Work** if your interface shows separate Chat and Work tabs.

## 3. Attach the three build files and send this prompt

> Create a private, skills-only plugin named Weekly Factory Report from the three attached files. Use the attached SKILL.md as the instructions at skills/draft-weekly-factory-report/SKILL.md. Within that skill folder, put weekly_template.docx in assets/ and weekly_report.py in scripts/. Preserve the original Word file and executable Python source. Add the package metadata needed to install the plugin. The workflow should run the bundled script using Python with Matplotlib and python-docx, fill the bundled Word template, and return a .docx that I can open for review in ChatGPT. Use the host’s document preview for side-by-side review. Keep it private. After saving, give me the plugin link and confirm that the three resources are present.

Plugin Creator handles packaging. Open the returned plugin and choose **Install plugin** if offered. Under the plugin's details, check that it contains the weekly reporting skill. If the resources are missing, return to Plugin Creator with the same three attachments and ask it to update that existing plugin with the paths above.

## 4. Run the demo in a fresh chat

Select **@Weekly Factory Report** from the composer. Attach only the two CSVs, then send:

> Draft the weekly factory report for 1–7 June 2026 UTC. Use Alex Morgan (demo) as the preparer. Generate the plot with the bundled Python script and return the filled Word file. I'll review it alongside this chat.

The dates run from Monday 00:00 UTC through Sunday. The cutoff is the following Monday at 00:00 UTC. In this example, 168 hourly rows supply 168 pressure readings and 168 temperature readings.

## 5. Check the result

Open the returned Word file. The first page should have the preparer's name, the dates, a graph with a separate axis for each channel, a short description and the reading counts. The second page should show three flagged readings and four log entries. Use these details to recognize a correct run:

| Reading ID | Time (UTC) | Flagged value | What the log supports |
|---|---|---|---|
| M034 | Tue 2 June, 09:00 | 8.4 bar, high | D001 records a high-pressure alarm at 09:02, two minutes later. |
| M086 | Thu 4 June, 13:00 | 83.2 °C, high | D002 records a high-temperature alarm at 13:06, six minutes later. |
| M146 | Sun 7 June, 01:00 | 4.4 bar, low | The supplied log has no entry on Sunday. Its cause is undocumented. |

D003 (carton label) and D004 (condensate) also belong in the deviation table. An observed deviation can be relevant even when there is no corresponding pressure or temperature outlier.

## 6. Open the side preview and review the evidence

Use desktop ChatGPT for the walkthrough. Select the generated Word file in the conversation or open it from the file sidebar. In a supported document preview, keep the draft beside the chat. Highlight a sentence and choose **Ask ChatGPT** if available, or refer to its section and reading ID in the chat. The preview is provided by ChatGPT and its controls vary by client. If clicking the file downloads it, open it from the desktop app's file sidebar. You can also keep the Word file open separately and ask the same questions in its originating chat.

Try these prompts in order:

1. **Ask about the calculation.** “Why did you flag M034? Give the two quartiles, the upper cutoff, the observed value and the source ID.” Expected: Q1 = 6.02 bar and Q3 = 6.18 bar. The middle half spans 0.16 bar, so the upper cutoff is 6.18 + 1.5 × 0.16 = 6.42 bar. M034 measured 8.4 bar.
2. **Ask about evidence.** “Did the alarm cause Tuesday's spike? Use the source timestamps.” A grounded answer cites M034 in the readings and D001 in the log. The alarm was recorded two minutes later. The files establish timing and leave the cause open.
3. **Request a file revision.** “Add one sentence under Measurements connecting M034 and D001, using their IDs and the two-minute interval. Keep the plot and tables. Return the revised Word file and briefly explain your wording.” Open the newly returned file to see the edit. The preview of the earlier revision may still show the old text.
4. **Probe the unexplained reading.** “What explains Sunday's low pressure? Show me the closest logged entry and tell me what we can conclude.” D004 was logged Saturday at 11:11 UTC, 13 hours and 49 minutes before M146. It records condensate at the inspection hatch. Neither input links that observation to the pressure drop.

## 7. Use another week

Upload a fresh pair of CSVs in a new report chat, give the Monday start date and preparer's name, and run the same prompt. Keep the headers and units below.

| File | Required headers | Conventions |
|---|---|---|
| Measurements | `measurement_id,timestamp,pressure_bar,temperature_c` | One row per sampled UTC hour. Use unique IDs, decimal points, bar and °C. Leave a missing channel value blank. |
| Deviations | `deviation_id,timestamp,description` | One unique ID per event. Quote text containing commas. A header-only CSV means there are no recorded events. |

Use UTF-8 CSV and timestamps such as `2026-06-02T09:00:00Z` or `2026-06-02T11:00:00+02:00`. The script selects the requested seven UTC days, excludes rows outside the interval and records their counts. Missing readings leave gaps. With fewer than four valid observations in a channel, it skips the outlier screen for that channel. If you have different units, channels, time zones for the week boundary or sampling intervals, update the script, template and skill together before reusing them.

**If the chart or Word file is missing:** In the report chat, ask ChatGPT to run the bundled script and show the actual error. A missing resource points back to the paths in step 3. A missing Python package or execution tool means the report needs a file-capable Python workspace with Matplotlib and python-docx. This demo was tested with Python 3.12, Matplotlib 3.10.8 and python-docx 1.2.0. Matching versions and rendering environment reproduce the same plot file.

## Product references

- [OpenAI Help Center — Plugins in ChatGPT](https://help.openai.com/en/articles/20001256-plugins-in-chatgpt)
- [OpenAI Help Center — Creating and editing documents, spreadsheets, and presentations with ChatGPT](https://help.openai.com/en/articles/20001278-creating-and-editing-documents-spreadsheets-and-presentations-with-chatgpt)
