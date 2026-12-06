"""The machine-wide Excel runner lock (#524).

Two parts. The workflows: every job on the Excel runner takes the lock right
after its checkout and releases it in a last step that always runs. The
script ci/ExcelRunnerLock.ps1: taking, waiting, taking over an abandoned lock,
refusing another job's lock, and the wait for an Excel that is already open.

The script cases need PowerShell (pwsh) but neither a runner nor Excel: the
owner of a lock is a process the test starts, and "Excel" is the name of
another one. GitHub's Ubuntu runners have pwsh; without it they are skipped.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "ci" / "ExcelRunnerLock.ps1"
WORKFLOWS = sorted((ROOT / ".github" / "workflows").glob("*.yml"))
PWSH = shutil.which("pwsh")

ACQUIRE = r"powershell -NoProfile -ExecutionPolicy Bypass -File ci\ExcelRunnerLock.ps1 -Acquire"
RELEASE = r"powershell -NoProfile -ExecutionPolicy Bypass -File ci\ExcelRunnerLock.ps1 -Release"
MAX_WAIT_MINUTES = 100          # 90 for the lock and 10 for an open Excel


def excel_jobs(text: str) -> dict[str, str]:
    """The jobs of a workflow that run on the Excel runner, by name."""
    body = text[text.index("\njobs:\n") + len("\njobs:\n"):]
    parts = re.split(r"^  ([A-Za-z0-9_-]+):[ \t]*$", body, flags=re.MULTILINE)
    jobs = dict(zip(parts[1::2], parts[2::2]))
    return {name: job for name, job in jobs.items()
            if re.search(r"^\s+(runs-on: \[self-hosted|- self-hosted)", job, re.MULTILINE)}


def steps(job: str) -> list[str]:
    """The steps of a job, each as its own text, comments dropped."""
    lines = [line for line in job[job.index("    steps:\n"):].split("\n")[1:]
             if not line.strip().startswith("#")]
    return [s for s in re.split(r"^      - ", "\n".join(lines), flags=re.MULTILINE) if s.strip()]


def problems(text: str) -> list[str]:
    """Every way the Excel jobs of a workflow break the lock rule."""
    found = []
    for name, job in excel_jobs(text).items():
        all_steps = steps(job)
        if len(all_steps) < 3 or "actions/checkout@" not in all_steps[0]:
            found.append(f"{name}: the first step is not the checkout")
            continue
        if ACQUIRE not in all_steps[1]:
            found.append(f"{name}: the lock is not taken right after the checkout")
        last = all_steps[-1]
        if RELEASE not in last:
            found.append(f"{name}: the last step does not release the lock")
        elif not re.search(r"^\s*if: always\(\)$", last, re.MULTILINE):
            found.append(f"{name}: the release step does not always run")
        if sum(ACQUIRE in s for s in all_steps) != 1 or sum(RELEASE in s for s in all_steps) != 1:
            found.append(f"{name}: the lock is not taken and released exactly once")
        timeout = re.search(r"^    timeout-minutes: (.*)$", job, re.MULTILINE)
        numbers = [int(n) for n in re.findall(r"\b\d+\b", timeout.group(1))] if timeout else []
        if not numbers or min(numbers[-2:]) <= MAX_WAIT_MINUTES:
            found.append(f"{name}: the timeout leaves no time after the longest wait for the lock")
    return found


class WorkflowTests(unittest.TestCase):
    def test_every_excel_job_takes_and_releases_the_lock(self):
        seen = 0
        for path in WORKFLOWS:
            text = path.read_text(encoding="utf-8")
            seen += len(excel_jobs(text))
            self.assertEqual(problems(text), [], path.name)
        self.assertGreaterEqual(seen, 8, "the Excel jobs were not found")

    def test_the_rule_catches_each_omission(self):
        good = (ROOT / ".github" / "workflows" / "demo-shell.yml").read_text(encoding="utf-8")
        self.assertEqual(problems(good), [])
        mutations = {
            "not taken": good.replace(ACQUIRE, "echo no lock"),
            "not released": good.replace(RELEASE, "echo no release"),
            "release may be skipped": good.replace("        if: always()\n        shell: cmd\n        run: " + RELEASE,
                                                   "        shell: cmd\n        run: " + RELEASE),
            "short timeout": re.sub(r"(self-hosted, Windows, X64, excel\]\n(?:    #.*\n)*    timeout-minutes: )\d+",
                                    r"\g<1>100", good),
        }
        for label, text in mutations.items():
            with self.subTest(label):
                self.assertNotEqual(text, good)
                self.assertNotEqual(problems(text), [])


def run(directory: str, *arguments: str, timeout: int = 120) -> subprocess.CompletedProcess:
    environment = dict(os.environ, GITHUB_REPOSITORY="owner/repository", GITHUB_RUN_ID="42", GITHUB_JOB="job")
    return subprocess.run([PWSH, "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-LockDirectory", directory,
                           "-PollSeconds", "1", "-ExcelProcessName", "no-such-process-524", *arguments],
                          capture_output=True, text=True, timeout=timeout, env=environment)


@unittest.skipIf(PWSH is None, "pwsh is not on PATH; the lock script cases are skipped")
class ScriptTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.mkdtemp(prefix="excel-runner-lock-")
        self.addCleanup(shutil.rmtree, self.directory, ignore_errors=True)
        self.lock = Path(self.directory, "excel.lock")
        self.me = str(os.getpid())

    def other(self) -> subprocess.Popen:
        """A live process to hold a lock, as another job's Runner.Worker would."""
        process = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(300)"])
        self.addCleanup(process.wait)
        self.addCleanup(process.kill)
        return process

    def test_takes_and_releases(self):
        taken = run(self.directory, "-Acquire", "-OwnerProcessId", self.me)
        self.assertEqual(taken.returncode, 0, taken.stdout + taken.stderr)
        holder = json.loads(self.lock.read_text(encoding="utf-8"))
        self.assertEqual((holder["pid"], holder["repository"], holder["run_id"]),
                         (os.getpid(), "owner/repository", "42"))
        again = run(self.directory, "-Acquire", "-OwnerProcessId", self.me)
        self.assertEqual(again.returncode, 0, again.stdout)
        self.assertIn("already held by this job", again.stdout)
        released = run(self.directory, "-Release", "-OwnerProcessId", self.me)
        self.assertEqual(released.returncode, 0)
        self.assertFalse(self.lock.exists(), released.stdout)

    def test_a_held_lock_is_neither_taken_nor_released_by_another_job(self):
        holder = self.other()
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", str(holder.pid)).returncode, 0)
        before = self.lock.read_text(encoding="utf-8")
        refused = run(self.directory, "-Acquire", "-OwnerProcessId", self.me, "-WaitMinutes", "0")
        self.assertEqual(refused.returncode, 1, refused.stdout)
        self.assertIn("owner/repository run 42", refused.stdout)
        released = run(self.directory, "-Release", "-OwnerProcessId", self.me)
        self.assertEqual(released.returncode, 0)
        self.assertIn("not released", released.stdout)
        self.assertEqual(self.lock.read_text(encoding="utf-8"), before)

    def test_waits_for_the_holder_and_takes_over_when_its_process_is_gone(self):
        holder = self.other()
        self.assertEqual(run(self.directory, "-Acquire", "-OwnerProcessId", str(holder.pid)).returncode, 0)
        environment = dict(os.environ, GITHUB_REPOSITORY="owner/second", GITHUB_RUN_ID="43")
        waiting = subprocess.Popen(
            [PWSH, "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-LockDirectory", self.directory,
             "-PollSeconds", "1", "-ExcelProcessName", "no-such-process-524", "-Acquire",
             "-OwnerProcessId", self.me, "-WaitMinutes", "2"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, env=environment)
        time.sleep(5)
        self.assertIsNone(waiting.poll(), "the second job did not wait")
        holder.kill()
        holder.wait()
        output, errors = waiting.communicate(timeout=60)
        self.assertEqual(waiting.returncode, 0, output + errors)
        self.assertIn("Waiting for the Excel runner lock", output)
        self.assertIn("taken over", output)
        self.assertEqual(json.loads(self.lock.read_text(encoding="utf-8"))["repository"], "owner/second")

    def test_an_unreadable_lock_is_taken_over(self):
        self.lock.write_text("not a lock", encoding="utf-8")
        taken = run(self.directory, "-Acquire", "-OwnerProcessId", self.me)
        self.assertEqual(taken.returncode, 0, taken.stdout + taken.stderr)
        self.assertEqual(json.loads(self.lock.read_text(encoding="utf-8"))["pid"], os.getpid())

    def test_an_open_excel_fails_the_job_and_frees_the_lock(self):
        name = "pwsh"       # a process that is certainly running: the script itself
        failed = subprocess.run(
            [PWSH, "-NoProfile", "-NonInteractive", "-File", str(SCRIPT), "-LockDirectory", self.directory,
             "-PollSeconds", "1", "-ExcelProcessName", name, "-Acquire", "-OwnerProcessId", self.me,
             "-ExcelWaitMinutes", "0"], capture_output=True, text=True, timeout=120)
        self.assertEqual(failed.returncode, 1, failed.stdout + failed.stderr)
        self.assertIn("Excel is open on the runner", failed.stdout)
        self.assertFalse(self.lock.exists(), failed.stdout)

    def test_one_mode_is_required(self):
        self.assertEqual(run(self.directory, "-OwnerProcessId", self.me).returncode, 2)
        self.assertEqual(run(self.directory, "-Acquire", "-Release", "-OwnerProcessId", self.me).returncode, 2)


if __name__ == "__main__":
    unittest.main()
