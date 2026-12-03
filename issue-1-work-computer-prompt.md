# Codex prompt for the work computer

Copy everything below this line into a Codex chat opened in the MDOT Standards Monitor repository on the work computer.

---

Continue [issue #1](https://github.com/colewinstead/mdot-standards-monitor/issues/1) using the Ponytail skill. The implementation was prepared on my personal computer. Confirm the transferred checkout includes the changes to `monitor.py` and its tests before proceeding. Do not access work Outlook or send any emails. Preserve the scheduled task's production configuration, recipients, and saved baseline during verification.

1. **Check the transferred code.** Run `py -3.14 -m unittest discover -s tests` and `py -3.14 .\monitor.py local-test`. The tests cover private grouped download warnings, silent repeats, recovery, manual link replacement counts, PDF validation, and the AI summary and fallback paths with mocked delivery.
2. **Verify the actual RWD CADD Manual under the scheduled account.** Run `py -3.14 .\monitor.py check --dry-run` under the same Windows account, session, and network conditions as the scheduled task. Inspect the manual coverage result and the comparison against the saved baseline. The checked document must be the readable manual PDF itself and have a fresh download timestamp and fingerprint. A form, sign-in page, access-denied result, or the ProjectWise training PDF leaves manual coverage unverified. If needed, investigate only an authorized download or approved sign-in path. Preserve the last good baseline if access remains unavailable.
3. **Set up the OpenAI API on the work computer.** Confirm the work-approved OpenAI API project, the model, and which document excerpts and drawing images may be sent. Ask me to resolve any credential choice before provisioning or configuring a secret. Give the scheduled Windows account secure access to `OPENAI_API_KEY`. Keep the credential out of chat, source control, and logs. Set `MDOT_SUMMARY_MODEL` in the test process for the approved model.
4. **Run a synthetic live API check.** Run `py -3.14 .\monitor.py local-test --with-api` in the scheduled account context. Open the local HTML report and compare the AI summary against the synthetic before-and-after evidence, including the visual-only drawing change. Verify that the scheduled process will inherit the intended settings. Leave production summaries disabled until the approved data scope and the synthetic result are confirmed.

Report the offline tests, live manual coverage, and live synthetic API result under separate headings. If any check is blocked, identify the specific access, configuration, or policy needed.
