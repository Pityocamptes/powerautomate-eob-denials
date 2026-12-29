# EOB Denial Automation (Power Automate Desktop)

Four Power Automate Desktop flows that take EOB PDFs to worked denials, with a queue built in Access. The dispatcher reads each PDF and queues its claim lines. The performer runs a denial agent on each line: rules or a local AI model choose the action, and code writes the note from a template. The reporter emails an Excel workbook of the results and lists what has to be processed by hand. The reviewer records what people decided and closes those lines. All data is fake.

This is the Power Automate version of [uipath-eob-denial-automation](https://github.com/Pityocamptes/uipath-eob-denial-automation). Both run the same agent from [eob-denial-agent](https://github.com/Pityocamptes/eob-denial-agent), so you need a copy of that repo on the same PC. The rules, prompts and checker stay there.

It runs on the free version of Power Automate Desktop with a personal Microsoft account.

| Flow | Role | What it does |
|---|---|---|
| `1-dispatcher.txt` | dispatcher | Reads the text of each PDF, checks that the lines add up to the claim totals, and adds one queue row per claim line. |
| `2-performer.txt` | performer | Takes one line at a time, runs `work_line.py` on it and records the result. |
| `3-reporter.txt` | reporter | Fills in an Excel template with everything not reported yet, plus what is still open, and emails it from Outlook. |
| `4-reviewer.txt` | reviewer | Reads the answers people typed into the workbook, checks them and closes those lines in the queue. |

The flows handle the queue, the files, the retries and the email. Small Python scripts read the EOB text, load the generated denials, call the agent, build the workbook, read the answers and check a test run against the answer key. They use only what comes with Python.

## The queue

The free version of Power Automate has no work queues, so this one is an Access database, `data\queue.accdb`. It does the jobs an Orchestrator queue does:

| In Orchestrator | Here |
|---|---|
| Enforce unique references | A unique index on `LineRef` (`file\|line`) |
| New, In Progress, Successful, Failed | `New`, `InProgress`, `Done`, `NeedsPerson`, `Failed`, `Reviewed` |
| Auto Retry | The line goes back to `New` until `max_tries`. Retries wait until the other lines are done. |
| Retry Item | `scripts\retry_line.ps1 "EOB_08_Summit.pdf\|1"` |
| Queue view | `scripts\show_queue.ps1` |

There is no locking between robots, so **run only one performer at a time**.

## Running it again

Every flow is safe to rerun, including after a crash partway through.

| If this happened | On the next run |
|---|---|
| A PDF is finished and hasn't changed | The dispatcher skips it. |
| The dispatcher stopped partway through a PDF | It reads the PDF again and adds only the missing lines. |
| The performer stopped partway through a line | It puts the line back and works it again. |
| The model isn't running | The performer stops before it takes a line. |
| Several lines in a row hit errors | The performer stops after `stop_after_errors`. |
| Everything was already reported | The reporter sends nothing. |
| The reporter stopped after sending but before saving that | It repeats that report. It never loses one. |
| The reviewer already recorded an answer | It skips it. |
| The reviewer stopped partway | It records the rest. |

## What goes to a person

| Outcome | Processed by hand? |
|---|---|
| Needs a decision | Yes. A fact is missing, or no rule covers it. |
| Fix the note | Yes. The checker found a problem in the note, or there is no template for it. |
| Failed | Yes: use `retry_line.ps1`, or work it by hand. |
| PDF not read | Yes. It is a scan, or its lines don't add up to the claim totals. |
| Check before use | A quick read. There is a note to send, or the model chose the action. |
| Settled by rules | No review. The action still has to be entered in the billing system. |

Patient names are in the workbook, not in the email text.

## How a person answers

1. Open the report workbook and go to the **Needs a person** sheet.
2. Fill in the yellow columns:

| Column | What to put |
|---|---|
| Your action | Pick from the list. **Leave it blank if you haven't decided.** |
| Your note | Optional |
| Could the robot have known? | **Yes** only if everything needed was already on the claim line. **No** if you had to look something up. |

3. Use **Save As** to put the workbook in `data\reviewed`, then run flow 4. Saving over the copy in `data\reports` doesn't count, so you can stop partway and come back. The next report lists those lines as closed.

What flow 4 does with the answers:

- **A blank stays open.** The line is listed again in the first report on a later day, with how many days it has been open.
- **An answer it can't use changes nothing.** That covers an unknown action, a line that isn't in the queue, a line that isn't waiting for a person, or a line that was worked again after the report was made. The log says why.
- **The first answer counts.** If another workbook disagrees, the log says so and the first answer stays.
- **Only the model's mistakes become overrides.** Sending a line to a person because a fact was missing is the right call, not a mistake. An override is saved only if the person says the robot could have known, the action is different, and the model made the decision. If a rule made it, the log says to check the policy.

Overrides go to `data\overrides_to_add.csv`. To make them test cases, add them to the agent repo and run its `add_cases.py`:

```powershell
cd C:\Users\YourName\Projects\eob-denial-agent
Get-Content ..\powerautomate-eob-denials\data\overrides_to_add.csv -Encoding UTF8 | Select-Object -Skip 1 | Add-Content overrides.csv -Encoding UTF8
python add_cases.py
```

Old workbooks can stay in `data\reviewed`, but their unused answers are logged again on every run. Remove them once they're sorted out.

## Status

**All four flows run on my PC,** with the local model, the Access queue and classic Outlook.

**The reviewer,** run on December 29 with 20 lines waiting for a person:

| Test | Result |
|---|---|
| Two answers, and one note with no action | 2 lines closed, 1 not used, 18 still open |
| Overrides saved | 1. The other answer needed something that wasn't on the line, so it didn't count as a mistake. |
| Run the reviewer again | Nothing closed, 2 already recorded |
| Next report | 2 closed by a person, 18 still waiting |

Then the harder cases, in Power Automate on the same queue. The counts were predicted before each run, and all of them matched:

| Test | Result |
|---|---|
| Four more workbooks: 13 answers, a damaged file and an old report | 6 lines closed, 1 answer already recorded, 6 answers and both files refused, 12 still open |
| Why the 6 answers were refused | An action that isn't on the list, a reason that no longer matched the queue, a line that isn't in the queue, a line that was already done, and two that disagreed with a recorded answer |
| Notes | One with quotes, a percent sign, accents and SQL came through intact, and so did one with 2,993 characters |
| Run it again | Nothing closed |

Then I had it stopped partway, with all 18 open lines answered, and checked the Access file after each stop:

| Stopped | What was in the queue | Overrides |
|---|---|---|
| While saving the queue for the script | Nothing changed | None added |
| After the script, before any line was closed | Nothing changed | All 6 saved |
| Partway through closing lines | 12 of 18 closed, matching the log | Still 6, none repeated |
| Not stopped | All 18 closed, each with the right action | Still 6 |
| Run again | Nothing closed, 20 already recorded | Still 6 |

No other line was touched. The queue was put back after each set of tests. In a simulator, with SQLite in place of Access, it was stopped at 98 points, and a rerun finished correctly each time.

**The 14 sample PDFs.** Their only denials that need a note are CO-97, and rules decide the action on every line.

| Test | Result |
|---|---|
| Dispatch | 75 lines queued from 12 PDFs. The 2 scans went to a person. |
| Run the dispatcher again | 0 lines added, all 14 PDFs already done |
| Work all 75 lines | 72 done, 3 to a person, 0 failed, in about 15 minutes |
| Actions against the answer key | 0 wrong of 75 |
| Billed total in the workbook | $182,858.56, which matches the answer key |
| Email the report | Arrived, and listed the 3 lines and 2 PDFs that need a person |
| Run the reporter again | Nothing new, so no email |

That run was before the agent wrote notes from templates, so the model wrote the CO-97 notes. The checker held one back for the made-up word "nonphysiciary", and 3 of the 12 it passed read badly. With the template, the held line went through on a retry in 2 seconds, with no model call.

**The 49 generated denials.** These cover the other codes, and they are what puts the model to work. They were run twice, before and after the agent stopped letting the model write notes:

| Test | Model wrote 20 of the notes (Dec 27) | Code writes every note (Dec 28) |
|---|---|---|
| Work all 49 lines | 31 done, 18 to a person, 0 failed | the same |
| Time | about 15 minutes | 9.4 minutes |
| Actions against the answer key | 48 of 49 match, 0 wrong | the same |
| Lines the answer key sends to a person | 17 of 17 went to a person | the same |
| Notes that passed the checker | 24 of 24 | 24 of 24 |
| Notes that read badly | 6 | 0 |

The one line that didn't match was the same both times, and it was a safe miss: the model sent it to a person when it could have been corrected. The model decided 26 of the 49 lines, and rules decided the rest.

**Why the model stopped writing notes.** Passing the checker wasn't enough. All 20 of its notes passed, and none had a wrong number, date or code, but 6 read badly:

- 3 used the denial code as the line's name ("line CO-16").
- 2 said the code was denied, not the line.
- 1 said the corrected claim includes a provider name that nobody had filled in yet.

Every note is still marked to be read before it is sent, because a person has to fill in the blanks, such as an authorization number.

To measure it again after the agent changes, run `scripts\retry_test_lines.ps1`, then the performer, then `python scripts\check_run.py`.

The flows were also run through a simulator with a stand-in model. It stopped the dispatcher at 47 points and the performer at 16, and a rerun finished the work correctly each time.

## Setup

`C:\Users\YourName\Projects` below stands for wherever you keep your projects.

**1. What you need**

- Windows with [Power Automate Desktop](https://learn.microsoft.com/power-automate/desktop-flows/install), signed in.
- Microsoft Access or another 64-bit Office install that includes the Access database engine.
- Classic Outlook, only to send the email. The new Outlook app doesn't work with these actions.
- The sample PDFs, in `Input\EOB` in [uipath-eob-document-understanding](https://github.com/Pityocamptes/uipath-eob-document-understanding).

**2. Set up the agent and try it with the real model.** Its README covers the virtual environment and Ollama. If this fails, the performer won't work.

```powershell
cd C:\Users\YourName\Projects\eob-denial-agent
.venv\Scripts\python.exe work_line.py --check
```

**3. Make your settings file and the queue.** If you already have a queue, run `setup_queue.ps1` again. It adds the new columns and keeps your lines.

```powershell
cd C:\Users\YourName\Projects\powerautomate-eob-denials
Copy-Item config.example.json config.json
powershell -ExecutionPolicy Bypass -File scripts\setup_queue.ps1
```

**4. Change the settings in `config.json`.** Keep the backslashes doubled.

| Setting | What it is |
|---|---|
| `pdf_folder` | The PDFs to process |
| `agent_folder` | Your copy of the agent repo |
| `python_exe` | `.venv\Scripts\python.exe` in the agent repo |
| `facts_file` | `denial_test_lines.csv` in the agent repo |
| `load_test_lines` | `yes` also queues the 49 generated denials, which cover the codes the PDFs don't have. Use `no` for real work. |
| `max_tries` | How many times to try a line before it counts as failed |
| `stop_after_errors` | Stop the performer after this many errors in a row |
| `lines_per_run` | 0 for the whole queue, or a small number for a test |
| `send_email` | `no` saves the workbook and sends nothing. `yes` sends it. |
| `mail_account` | The Outlook account to send from |
| `report_to` | Who gets the report |
| `show_messages` | `yes` shows a message box when a flow finishes. Use `no` for unattended runs. |

**5. Change one folder in each flow.** The first `SET Root TO` line in each file in `flows` is the project folder on my PC. Change it to yours, with the backslashes doubled. It is the only location inside the flows.

**6. Create the four flows.** For each file in `flows`:

1. In Power Automate, create a flow in **Sequence** mode with **Power Fx off**.
2. Copy the whole file, click the empty area of the designer and press **Ctrl+V**.
3. Check that there are no errors, then save.

If nothing appears when you paste, paste about 30 lines at a time to find the one your version doesn't accept.

**7. Run them in order:** dispatcher, performer, reporter. Run the reviewer once someone has saved a workbook in `data\reviewed`. To see the AI model decide something, set `load_test_lines` to `yes`. For a first try, set `lines_per_run` to 3 and leave `send_email` as `no`. Open classic Outlook before you turn sending on.

Logs are in `data\logs`, one file per flow.

## Limits

- **Scans aren't read.** The flows use the built-in PDF text action, so a scan goes to a person. The UiPath version reads scans with Document Understanding.
- **Only two payer layouts.** `read_eob.py` is written for the Acme and Summit samples. Any other layout goes to a person.
- **The generated denials aren't on any PDF.** They use the sample claims' numbers and patients.
- **Facts come from a file.** An EOB doesn't say which modifier was right. The dispatcher reads that from `denial_test_lines.csv`. A real version would get it from the billing system.
- **The reviewer closes claim lines, not PDFs.** A PDF that couldn't be read is reported once, with no follow-up.
- **Closed means decided, not done.** Someone still has to enter the action in the billing system and fix or send the note.
- **It doesn't record who answered,** only what they chose and when it was read.
- **The report is a plain email attachment.** With real patient data it would need encryption, or a link to a secured folder.
- **The free version runs attended,** started by hand.
