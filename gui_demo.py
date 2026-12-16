"""Simulated backend for `python gui.py --demo`.

It exercises the whole interface (progress stages, questions, file picker,
results table, stopping) without Chrome, Excel, Genie or IMPACT, so the
window can be tried on any computer.
"""

import time
from pathlib import Path

import interaction


def _pause(seconds):
    """Sleep in small slices so Stop is noticed quickly."""
    end = time.time() + seconds
    while time.time() < end:
        interaction.check_cancel()
        time.sleep(0.1)


class DemoBackend:
    def __init__(self):
        self._open = False

    def open(self):
        print("Opening Chrome and the system... (demo)")
        _pause(1.2)
        self._open = True

    def is_open(self):
        return self._open

    def close(self, close_chrome):
        self._open = False

    # ---------------- options ----------------

    def run_option(self, option):
        if option in (1, 2, 3):
            manual = []
            if option in (1, 2):
                manual = interaction.ask_text(
                    "Add ISINs or CUSIPs manually (optional). They are added "
                    "to the securities extracted from the TUR and run "
                    "together with them. Separate them with spaces, commas "
                    "or new lines."
                ).split()
                if manual:
                    print(f"{len(manual)} manual code(s) will be added: "
                          + ", ".join(manual))
            answer = interaction.ask_choice(
                "Leave Chrome on the first page of the table. "
                "When it is ready, continue.",
                [("go", "Continue", ""), ("cancel", "Cancel", "c")],
            )
            if answer != "go":
                print("The process was not started.")
                return
            self._extraction()
            if option == 3:
                return
            self._bloombot_to_impact(auto_save=(option == 2))
        elif option == 6:
            self._daily_recap()
        elif option == 4:
            self._choose_and_run(
                "Choose the filtered Excel (TUR_requests_filtered.xlsx)", True
            )
        elif option == 5:
            self._choose_and_run(
                "Choose the BLOOMBOT XLS (GIMP*.xls)", False
            )

    def _daily_recap(self):
        manual = interaction.ask_text(
            "Add ISINs or CUSIPs manually (optional). They are added to the "
            "securities recorded today and run together with them. Separate "
            "them with spaces, commas or new lines."
        ).split()
        answer = interaction.ask_choice(
            f"Daily recap for 16/12/2026: 3 run(s) recorded, 14 HBSI code(s) "
            f"from the day and {len(manual)} manual, 22 screenshot(s). "
            "Continue?",
            [("go", "Continue", ""), ("cancel", "Cancel", "c")],
        )
        if answer != "go":
            return
        folder = Path.cwd() / "Daily Recap" / "Recap_demo"
        interaction.emit("evidence_folder", folder)
        interaction.step("extract", "Building the Word document with the screenshots")
        print(f"Word document: {folder / 'Daily_Recap_2026-12-16.docx'} (22 screenshot(s)).")
        _pause(1.2)
        interaction.step("bloombot", "Sending the codes to BLOOMBOT")
        print("14 codes sent to BLOOMBOT - GDS.")
        _pause(1.0)
        interaction.step("prestaging", "Waiting for the BLOOMBOT files and filling the PreStaging File")
        _pause(1.0)
        interaction.step("sanctions", "Running the Sanctions Check in Genie")
        print("Clicked 'Perform Sanctions Check'.")
        _pause(1.0)
        interaction.step("review", "Reviewing the Sanctions Check PDF")
        print("Sanctions Check: all 14 securities say PASS.")

    def _extraction(self):
        folder = Path.cwd() / "TUR Evidence_demo"
        interaction.emit("evidence_folder", folder)
        for page in range(1, 4):
            interaction.step("extract", f"Reading the TUR table: page {page}")
            print(f"[Page {page}] Rows extracted: 25")
            print(f"Screenshot saved: TUR_page_{page:03d}.png")
            _pause(0.8)
        print("EXTRACTION FINISHED")

    def _bloombot_to_impact(self, auto_save):
        interaction.step("bloombot", "Sending the codes to BLOOMBOT")
        print("6 codes sent to BLOOMBOT - GDS.")
        _pause(1.0)
        interaction.step(
            "prestaging",
            "Waiting for the BLOOMBOT files and filling the PreStaging File",
        )
        print("File moved: GIMP271126090000_6.xls")
        print("6 securities (7 rows) pasted into 'PreStaging File' and file saved.")
        _pause(1.2)
        interaction.step("sanctions", "Running the Sanctions Check in Genie")
        print("Clicked 'Perform Sanctions Check'.")
        _pause(1.2)
        interaction.step("review", "Reviewing the Sanctions Check PDF")
        print("!! SANCTIONS CHECK: 1 SECURITY(IES) WITHOUT PASS - NOT TOUCHED")
        print("Warning: row 5 SEDOL S000005: no result")
        _pause(0.8)
        self._impact(auto_save)

    def _choose_and_run(self, title_text, ask_save_mode):
        chosen = interaction.choose_file(title_text, Path.cwd())
        if chosen is None:
            print("No file was chosen.")
            return
        print(f"File chosen: {chosen.name}")
        interaction.emit("evidence_folder", chosen.parent)
        auto_save = interaction.confirm(
            "Save each security in IMPACT automatically?", default=False
        )
        if ask_save_mode:
            self._bloombot_to_impact(auto_save)
        else:
            self._impact(auto_save)

    def _impact(self, auto_save):
        rows = [
            ("US0000000011", "5/80"), ("US0000000022", "8/04"),
            ("XS0000000033", "EUR 3/01"),
        ]
        results = []
        for i, (isin, skeleton) in enumerate(rows, start=1):
            interaction.check_cancel()
            interaction.step(
                "impact", f"Creating security {i} of {len(rows)}: {isin}"
            )
            print("=" * 60)
            print(f"IMPACT: security {i} of {len(rows)} - {isin} [{skeleton}]")
            print("=" * 60)
            _pause(1.2)
            if auto_save:
                print("Security saved automatically.")
                results.append(("Created (auto-saved)", isin, ""))
                continue
            answer = interaction.ask_choice(
                f"{isin} [{skeleton}] is ready on NSEX05. "
                "Review it and save it by hand in IMPACT.",
                [("saved", "I saved it", ""),
                 ("skip", "I did not save it (skip)", "n"),
                 ("stop", "Stop", "q")],
            )
            if answer == "stop":
                results.append(("Not taken", isin, "interrupted by you"))
                break
            results.append(
                ("Saved (confirmed by you)", isin, "") if answer == "saved"
                else ("Prepared, not saved", isin, "")
            )
        results.append(("Not taken", "US0000000044",
                        "Sanctions Check NO PASS: row 5 SEDOL S000005: no result"))
        results.append(("Not taken", "GB0000000055",
                        "does not meet any skeleton (5/80, 8/04, EUR 3/01)"))
        results.append(("Error", "XS0000000066",
                        "Unhandled error in NSEX02: SOMETHING UNEXPECTED"))
        print("IMPACT SUMMARY")
        interaction.emit("impact_results", results)
