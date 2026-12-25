"""Run a release's checks: the benchmark alone, then every other check at once.

Usage::

    uv run python -m tools.release_checks --previous VERSION [--golden-baseline FILE]
        [--save-golden FILE] [--consumer NAME=REPO@REV ...] [--linux 3.11,3.14]
        [--scan COMMAND ...] [--linux-lock DIR] [--work DIR]

A consumer is a package that depends on xlformat (sheetmosaic, xlrecalc, xlcraft): ``NAME``
labels its jobs, ``REPO`` is the path of its local git repository (such as ``../sheetmosaic``)
and ``REV`` a revision there (a tag such as ``v0.8.0``, a branch or a commit).

The benchmark (``bench.timing``) runs first, alone, since only speed and memory need a quiet
machine: ``--bench-rounds`` rounds, each running the release tagged ``v<VERSION>`` (a copy of the
tag with its own locked environment and its own ``bench.timing``) and then the candidate, so the
two are measured alternately in one run. Every run's output is kept
(``bench-previous-1.log``, ``bench-candidate-1.log``, ...) and the summary gives each figure's
median on both sides. ``--bench-only`` stops there. Then every other check starts together, each a
background job with a time cap (``--timeout``; ``--linux-timeout`` for the Linux runs):

- ``lint``: ``ruff check``, ``ruff format --check`` and ``mypy``;
- ``pytest``: the full tier across ``--workers`` processes, each module on one worker;
- ``docs``: ``sphinx-build -n -W``, and ``tools/doc_check.py`` (the docs and the changelog name
  every public exception, warning and code and every known deviation, and the tests' markers name
  only deviations ``QUIRKS.md`` lists);
- ``build``: CI's build job, in an environment whose ``PATH`` holds only ``uv``'s directory and
  the system's (it fails if ``ruff`` is found there): the wheel and sdist built from a clean
  clone of ``HEAD``, ``twine check --strict``, the wheel imported, and the sdist's tests run;
- ``linux-<version>``: the full tier in a Linux container per Python version, side by side,
  across ``--linux-workers`` processes each, from a copy under ``--work`` (which must be a
  directory the container runtime can mount) of the files ``git ls-files -co --exclude-standard``
  lists: tracked ones and untracked ones git does not ignore. With ``--linux-lock DIR`` (none by
  default) the versions run under a lock: the directory is made before the first of them starts
  and removed after the last ends, and a run that finds it waits, so that runs given the same
  directory share the container runtime one at a time; the wait does not count against the cap;
- ``golden``: ``bench.golden`` split across ``--golden-workers`` processes, joined and compared
  suite by suite with ``--golden-baseline``, the saved output of the last release;
- ``consumer-<name>``: each consumer's suite at its revision on its locked dependencies and
  again with the candidate wheel, as two jobs, across ``--consumer-workers`` processes each
  (pytest-xdist is added to the clone's environment, a test runner's plugin only); the summary
  lists the tests that fail only with the candidate;
- ``scans``: each ``--scan COMMAND`` (repeatable; ``--previous`` is needed), run in turn by the
  shell from the root of this checkout, with ``RELEASE_PREVIOUS`` (the tag ``v<VERSION>``) and
  ``RELEASE_HEAD`` (the commit checked) in its environment: a check of the caller's own over the
  release's range, such as a scan for content that must not be published. A command passes when
  it exits 0; its output is kept in the job's log and its first lines in the summary.

Each job's log, the summary and the joined golden output go under ``--work``, in a directory
named for the start time; a job's peak is its largest step's resident memory, the processes of a
parallel step summed (a container's memory is the runtime's, not counted). The exit status is 0
when every job passed, golden matched its baseline, no consumer test fails only with the
candidate and every scan command exited 0. Stopped by a signal, the tool kills its jobs,
stops its containers and removes the Linux lock if it holds it.
"""

from __future__ import annotations

import argparse
import contextlib
import glob
import io
import os
import re
import shutil
import signal
import statistics
import subprocess
import sys
import tarfile
import threading
import time
from collections.abc import Sequence
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path
from types import FrameType

ROOT = Path(__file__).resolve().parents[1]
SYSTEM_PATH = ("/usr/bin", "/bin", "/usr/sbin", "/sbin")
GOLDEN_DIFFER = 3  # bench.golden's exit status when the output differs from the baseline
EXTRA_LINES = 30  # the most lines of a job's findings the summary carries


@dataclass
class Step:
    """One command of a job, or several run at once (``parallel``)."""

    argv: Sequence[str] = ()
    cwd: Path = ROOT
    env: dict[str, str] | None = None
    parallel: Sequence[Sequence[str]] = ()
    ok_status: tuple[int, ...] = (0,)
    on_timeout: Sequence[str] = ()  # run when the job's time cap (or a signal) kills this step


@dataclass
class Job:
    """A job's steps, its time cap and the lock it runs under, if any."""

    steps: list[Step]
    cap: float
    lock: SharedLock | None = None


@dataclass
class Result:
    """What a job did."""

    name: str
    status: str = "not run"
    seconds: float = 0.0
    peak_mib: float = 0.0
    last_line: str = ""
    log: Path | None = None
    extra: list[str] = field(default_factory=list)


class SharedLock:
    """A directory made as a lock, held from the first holder's start to the last one's end.

    Runs given the same directory (``--linux-lock``) take turns; an ``owner`` file inside names
    the holder, which a run that finds the directory waits on.
    """

    def __init__(self, path: Path, owner: str) -> None:
        self.path, self.owner = path, owner
        self._mutex = threading.Lock()
        self._holders = 0
        self.held = False

    def acquire(self, log: Path) -> None:
        """Take the lock (waiting for another project's run to end) or join this run's hold."""
        with self._mutex:
            if self._holders == 0:
                with log.open("a", encoding="utf-8") as out:
                    while True:
                        try:
                            self.path.mkdir()
                            break
                        except FileExistsError:
                            owner = self.path / "owner"
                            with contextlib.suppress(OSError):
                                held_by = owner.read_text(encoding="utf-8").strip()
                                out.write(f"waiting for {self.path}, held by: {held_by}\n")
                                out.flush()
                            time.sleep(30)
                (self.path / "owner").write_text(self.owner + "\n", encoding="utf-8")
                self.held = True
            self._holders += 1

    def release(self) -> None:
        """Leave the hold; the last holder removes the directory."""
        with self._mutex:
            self._holders -= 1
            if self._holders == 0:
                self.remove()

    def remove(self) -> None:
        """Remove the directory if this run made it."""
        if self.held:
            shutil.rmtree(self.path, ignore_errors=True)
            self.held = False


# What is running now, for the signal handler: process group ids and their steps.
_RUNNING: dict[int, Step] = {}
_RUNNING_LOCK = threading.Lock()
_LOCKS: list[SharedLock] = []


def _stop(signum: int, _frame: FrameType | None) -> None:
    """Kill every running job, stop its containers, remove held locks, and exit."""
    with _RUNNING_LOCK:
        running = list(_RUNNING.items())
    for pgid, step in running:
        with contextlib.suppress(ProcessLookupError):
            os.killpg(pgid, signal.SIGKILL)
        if step.on_timeout:
            subprocess.run(step.on_timeout, capture_output=True, check=False)
    for lock in _LOCKS:
        lock.remove()
    print(f"stopped by signal {signum}", flush=True)
    os._exit(128 + signum)


def _run(argv: Sequence[str], step: Step, log: Path, deadline: float) -> tuple[int, float]:
    """Run one command to ``log``; its exit status (-9 on the time cap) and peak MiB."""
    with log.open("a", encoding="utf-8") as out:
        out.write(f"$ {' '.join(argv)}\n")
        out.flush()
        proc = subprocess.Popen(
            argv,
            cwd=step.cwd,
            env=step.env,
            stdout=out,
            stderr=subprocess.STDOUT,
            start_new_session=True,
        )
    with _RUNNING_LOCK:
        _RUNNING[proc.pid] = step
    timed_out = threading.Event()

    def kill() -> None:
        timed_out.set()
        with contextlib.suppress(ProcessLookupError):
            os.killpg(proc.pid, signal.SIGKILL)
        if step.on_timeout:
            subprocess.run(step.on_timeout, capture_output=True, check=False)

    timer = threading.Timer(max(deadline - time.monotonic(), 0), kill)
    timer.start()
    _, status, usage = os.wait4(proc.pid, 0)
    timer.cancel()
    with _RUNNING_LOCK:
        _RUNNING.pop(proc.pid, None)
    proc.returncode = os.waitstatus_to_exitcode(status)
    divisor = 1 if sys.platform == "darwin" else 1 / 1024  # bytes on macOS, KiB elsewhere
    peak = usage.ru_maxrss / divisor / 2**20
    return (-9 if timed_out.is_set() else proc.returncode), peak


def run_job(name: str, job: Job, work: Path) -> Result:
    """Run a job's steps in order, stopping at the first failure."""
    log = work / f"{name}.log"
    log.write_text("", encoding="utf-8")
    result = Result(name, log=log)
    if job.lock is not None:
        job.lock.acquire(log)
    try:
        start = time.monotonic()
        deadline = start + job.cap
        result.status = "passed"
        for step in job.steps:
            commands = step.parallel or [step.argv]
            with ThreadPoolExecutor(len(commands)) as pool:
                outcomes = list(
                    pool.map(lambda argv, step=step: _run(argv, step, log, deadline), commands)
                )
            # commands run at once peak together
            result.peak_mib = max(result.peak_mib, sum(peak for _, peak in outcomes))
            statuses = [status for status, _ in outcomes]
            if -9 in statuses:
                result.status = "timed out"
                break
            if any(s not in step.ok_status for s in statuses):
                result.status = f"failed ({statuses})"
                break
            if any(s != 0 for s in statuses):
                result.status = "differs"
        result.seconds = time.monotonic() - start
    finally:
        if job.lock is not None:
            job.lock.release()
    lines = [ln for ln in log.read_text(encoding="utf-8").splitlines() if ln.strip()]
    result.last_line = lines[-1] if lines else ""
    return result


def _uv(*args: str) -> list[str]:
    return ["uv", "run", "--frozen", "--no-sync", *args]


def _clean_env() -> dict[str, str]:
    """An environment with no project tools: ``uv``'s directory and the system's on ``PATH``."""
    uv = shutil.which("uv")
    if uv is None:
        raise SystemExit("uv is not on PATH")
    path = os.pathsep.join([str(Path(uv).parent), *SYSTEM_PATH])
    if shutil.which("ruff", path=path):
        raise SystemExit(f"ruff is on the clean PATH ({path}); the build job needs it absent")
    return {"HOME": os.environ["HOME"], "PATH": path, "LANG": "C.UTF-8"}


def _consumer_env() -> dict[str, str]:
    """This environment without the project's virtual environment."""
    return {
        k: v for k, v in os.environ.items() if k not in ("VIRTUAL_ENV", "UV_PROJECT_ENVIRONMENT")
    }


def _failures(log: Path) -> set[str]:
    text = log.read_text(encoding="utf-8") if log.exists() else ""
    return set(re.findall(r"^(?:FAILED|ERROR) (\S+)", text, flags=re.MULTILINE))


def _output(log: Path | None, step: int = -1) -> list[str]:
    """The non-empty lines a job's ``step``-th command wrote (the last by default)."""
    if log is None or not log.exists():
        return []
    chunks = re.split(r"^\$ .*$", log.read_text(encoding="utf-8"), flags=re.MULTILINE)[1:]
    if not chunks:
        return []
    return [line for line in chunks[step].splitlines() if line.strip()]


NUMBER = re.compile(r"-?\d[\d,]*(?:\.\d+)?")


def _figures(log: Path) -> dict[str, list[float]]:
    """A benchmark run's figures by line: each line's numbers, keyed by its text without them.

    ``bench.timing`` prints a heading (``parse ..., µs``) above lines that start with numbers (the
    times, then the format): such a line keys on its heading and the text after the numbers, so a
    number inside a format string stays part of the key. Any other line with numbers (the memory
    line) keys on the line with each number replaced by ``#``.
    """
    figures: dict[str, list[float]] = {}
    heading = ""
    for line in _output(log):
        tokens = line.split()
        lead: list[float] = []
        for token in tokens[:-1]:  # the last token is the format, even when it reads as a number
            if not NUMBER.fullmatch(token):
                break
            lead.append(float(token.replace(",", "")))
        if lead:
            figures[f"{heading}: {' '.join(tokens[len(lead) :])}"] = lead
        elif "µs" in line:
            heading = line.split(",")[0]
        elif found := NUMBER.findall(line):
            figures[NUMBER.sub("#", line).strip()] = [float(n.replace(",", "")) for n in found]
    return figures


def bench_table(previous: list[Path], candidate: list[Path]) -> list[str]:
    """Each benchmark figure's median over the rounds, previous release and candidate."""
    sides = [[_figures(log) for log in logs] for logs in (previous, candidate)]

    def medians(runs: list[dict[str, list[float]]], key: str) -> list[float] | None:
        rows = [run[key] for run in runs if key in run]
        if not rows or len({len(r) for r in rows}) != 1:
            return None
        return [statistics.median(column) for column in zip(*rows, strict=True)]

    keys = list(dict.fromkeys(k for run in sides[1] for k in run))
    lines = ["benchmark medians: previous release -> candidate (change in their sum)"]
    for key in keys:
        old, new = medians(sides[0], key), medians(sides[1], key)
        if new is None:
            continue
        shown_new = " ".join(f"{v:g}" for v in new)
        if old is None or len(old) != len(new):
            lines.append(f"  (new) -> {shown_new}  {key}")
            continue
        change = (sum(new) / sum(old) - 1) * 100 if sum(old) else 0.0
        shown_old = " ".join(f"{v:g}" for v in old)
        lines.append(f"  {shown_old} -> {shown_new} ({change:+.1f}%)  {key}")
    return lines


def _tree(rev: str, target: Path) -> None:
    """Write the files of ``rev`` into ``target``."""
    archive = subprocess.run(["git", "archive", rev], cwd=ROOT, capture_output=True, check=True)
    with tarfile.open(fileobj=io.BytesIO(archive.stdout)) as tar:
        tar.extractall(target, filter="data")


def main() -> int:
    """Parse the arguments, run the jobs, print and write the summary."""
    p = argparse.ArgumentParser(description=(__doc__ or "").split("\n\n")[0])
    p.add_argument("--work", type=Path, default=ROOT / "capture/build/release_checks")
    p.add_argument(
        "--previous",
        metavar="VERSION",
        help="the last release (tag v<VERSION>): the benchmark's comparison and the scans' range",
    )
    p.add_argument("--bench-rounds", type=int, default=3)
    p.add_argument("--golden-baseline", type=Path, help="the last release's bench.golden output")
    p.add_argument("--save-golden", type=Path, help="copy the joined golden output here")
    p.add_argument("--golden-workers", type=int, default=4)
    p.add_argument("--workers", type=int, default=4, help="pytest processes for the full tier")
    p.add_argument(
        "--consumer",
        action="append",
        default=[],
        metavar="NAME=REPO@REV",
        help="a consumer's label, local repository path and revision; repeatable",
    )
    p.add_argument(
        "--consumer-workers",
        type=int,
        default=2,
        help="pytest processes per consumer suite (pytest-xdist added to its clone); 0 for one",
    )
    p.add_argument("--linux", default="3.11,3.14", help="Python versions; empty for none")
    p.add_argument("--linux-workers", type=int, default=2, help="pytest processes per container")
    p.add_argument(
        "--linux-lock",
        default="",
        help="a lock directory the Linux runs take, so runs given the same one take turns; "
        "none by default",
    )
    p.add_argument("--image", default="ghcr.io/astral-sh/uv:python{version}-bookworm-slim")
    p.add_argument("--docker", default="docker", help="the container runtime's command")
    p.add_argument("--docker-platform", default="linux/amd64")
    p.add_argument("--timeout", type=float, default=1800, help="each job's cap, in seconds")
    p.add_argument("--linux-timeout", type=float, default=1200, help="each Linux run's cap")
    p.add_argument(
        "--scan",
        action="append",
        default=[],
        metavar="COMMAND",
        help="a command run by the shell from this checkout, with RELEASE_PREVIOUS and "
        "RELEASE_HEAD set; it passes when it exits 0 (repeatable)",
    )
    alone = p.add_mutually_exclusive_group()
    alone.add_argument("--skip-bench", action="store_true")
    alone.add_argument("--bench-only", action="store_true", help="the benchmark alone, then stop")
    args = p.parse_args()
    if args.scan and not args.previous:
        p.error("--scan needs --previous, which sets the range")

    signal.signal(signal.SIGTERM, _stop)
    signal.signal(signal.SIGINT, _stop)
    stamp = time.strftime("%Y%m%d-%H%M%S")
    work = (args.work / stamp).resolve()
    work.mkdir(parents=True)
    head = subprocess.run(
        ["git", "rev-parse", "--short", "HEAD"],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=True,
    ).stdout.strip()
    print(f"release checks at {head}, work {work}", flush=True)
    started = time.monotonic()
    results: list[Result] = []

    # 0. The docs group installed now, so no job syncs the environment while others use it.
    sync = run_job(
        "sync",
        Job([Step(["uv", "sync", "-q", "--frozen", "--inexact", "--group", "docs"])], args.timeout),
        work,
    )
    results.append(sync)
    if sync.status != "passed":
        print(f"uv sync {sync.status}; see {sync.log}")
        return 1

    # 1. The benchmark, alone: the previous release and the candidate alternating.
    bench_logs: dict[str, list[Path]] = {"previous": [], "candidate": []}
    if not args.skip_bench and args.bench_rounds > 0:
        sides: list[tuple[str, Step]] = []
        if args.previous:
            old = work / "bench-previous"
            _tree(f"v{args.previous}", old)
            env = _consumer_env()
            setup = run_job(
                "bench-previous-sync",
                Job([Step(["uv", "sync", "-q", "--frozen"], cwd=old, env=env)], args.timeout),
                work,
            )
            results.append(setup)
            if setup.status != "passed":
                print(f"the previous release's environment {setup.status}; see {setup.log}")
                return 1
            sides.append(("previous", Step(_uv("python", "-m", "bench.timing"), cwd=old, env=env)))
        sides.append(("candidate", Step(_uv("python", "-m", "bench.timing"))))
        for round_ in range(1, args.bench_rounds + 1):
            for side, step in sides:
                name = f"bench-{side}-{round_}"
                bench = run_job(name, Job([step], args.timeout), work)
                results.append(bench)
                bench_logs[side].append(work / f"{name}.log")
                print(f"{name} {bench.status} in {bench.seconds:.0f} s", flush=True)

    if args.bench_only:
        lines = [f"{r.name:24} {r.status:8} {r.seconds:6.0f} s" for r in results]
        lines += ["", *bench_table(bench_logs["previous"], bench_logs["candidate"])]
        (work / "summary.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
        print("\n".join(lines), flush=True)
        return 0 if all(r.status == "passed" for r in results) else 1

    # 2. The candidate: built once in the clean environment, from a clean clone of HEAD.
    clean = _clean_env()
    src, dist = work / "build" / "src", work / "dist"
    prep = run_job(
        "dist",
        Job(
            [
                Step(["git", "clone", "-q", str(ROOT), str(src)], env=clean),
                Step(["uv", "build", "-q", "-o", str(dist)], cwd=src, env=clean),
            ],
            args.timeout,
        ),
        work,
    )
    results.append(prep)
    if prep.status != "passed":
        print(f"building the candidate {prep.status}; see {prep.log}")
        return 1
    wheel = glob.glob(str(dist / "*.whl"))[0]
    sdist = glob.glob(str(dist / "*.tar.gz"))[0]

    # 3. Everything else at once.
    def job(*steps: Step, cap: float = args.timeout, lock: SharedLock | None = None) -> Job:
        return Job(list(steps), cap, lock)

    jobs: dict[str, Job] = {
        "lint": job(
            Step(_uv("ruff", "check", ".")),
            Step(_uv("ruff", "format", "--check", ".")),
            Step(_uv("mypy")),
        ),
        "pytest": job(
            Step(
                _uv(
                    "pytest",
                    "-q",
                    "-p",
                    "no:cacheprovider",
                    "-n",
                    str(args.workers),
                    "--dist",
                    "loadscope",
                )
            )
        ),
        "docs": job(
            Step(_uv("sphinx-build", "-q", "-n", "-W", "docs", str(work / "docs_html"))),
            Step(_uv("python", "tools/doc_check.py")),
        ),
    }
    wheel_env, sdist_env, unpacked = (
        work / "build/wheel-env",
        work / "build/sdist-env",
        work / "build/sdist",
    )
    unpacked.mkdir(parents=True)
    jobs["build"] = job(
        Step(["uvx", "-q", "twine", "check", "--strict", wheel, sdist], env=clean),
        Step(["uv", "venv", "-q", str(wheel_env)], env=clean),
        Step(["uv", "pip", "install", "-q", "-p", str(wheel_env), wheel], env=clean),
        Step(
            [
                str(wheel_env / "bin/python"),
                "-I",
                "-c",
                "import xlformat; print(xlformat.__version__)",
            ],
            env=clean,
        ),
        Step(["uv", "venv", "-q", str(sdist_env)], env=clean),
        Step(["uv", "pip", "install", "-q", "-p", str(sdist_env), sdist, "pytest"], env=clean),
        Step(["tar", "xzf", sdist, "-C", str(unpacked)], env=clean),
        Step(
            [str(sdist_env / "bin/python"), "-m", "pytest", "-q", "-p", "no:cacheprovider"],
            cwd=unpacked / Path(sdist).name.removesuffix(".tar.gz"),
            env=clean,
        ),
    )
    linux_lock = None
    if args.linux_lock:
        linux_lock = SharedLock(
            Path(args.linux_lock).expanduser(),
            f"{os.getpid()} xlformat release checks at {head}, {time.ctime()}",
        )
        _LOCKS.append(linux_lock)
    for version in [v for v in args.linux.split(",") if v]:
        copy = work / f"linux-{version}"
        listed = (
            subprocess.run(
                ["git", "ls-files", "-co", "--exclude-standard", "-z"],
                cwd=ROOT,
                capture_output=True,
                check=True,
            )
            .stdout.decode()
            .split("\0")
        )
        for name in filter(None, listed):
            target = copy / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(ROOT / name, target)
        container = f"xlformat-checks-{stamp}-{version.replace('.', '')}"
        script = (
            "set -e; uv sync -q --frozen; "
            'uv run --frozen python -c "import platform, sys; '
            'print(sys.version, platform.machine())"; '
            "uv run --frozen pytest -q -p no:cacheprovider "
            f"-n {args.linux_workers} --dist loadscope"
        )
        jobs[f"linux-{version}"] = job(
            Step(
                [
                    args.docker,
                    "run",
                    "--rm",
                    "--name",
                    container,
                    "--platform",
                    args.docker_platform,
                    "-e",
                    f"UV_PYTHON={version}",
                    "-e",
                    "UV_LINK_MODE=copy",
                    "-v",
                    f"{copy}:/w",
                    "-w",
                    "/w",
                    args.image.format(version=version),
                    "sh",
                    "-c",
                    script,
                ],
                on_timeout=[args.docker, "kill", container],
            ),
            cap=args.linux_timeout,
            lock=linux_lock,
        )
    n = args.golden_workers
    parts = [work / f"golden.part{i}.txt" for i in range(1, n + 1)]
    joined = work / "golden.txt.gz"
    combine = _uv("python", "-m", "bench.golden", str(joined), "--combine", *map(str, parts))
    if args.golden_baseline:
        combine += ["--baseline", str(args.golden_baseline.resolve())]
    jobs["golden"] = job(
        Step(
            parallel=[
                _uv("python", "-m", "bench.golden", str(part), "--shard", f"{i}/{n}")
                for i, part in enumerate(parts, start=1)
            ]
        ),
        Step(combine, ok_status=(0, GOLDEN_DIFFER)),
    )
    consumers: list[tuple[str, Path, Path]] = []
    for spec in args.consumer:
        name, _, rest = spec.partition("=")
        repo, _, rev = rest.rpartition("@")
        env = _consumer_env()
        logs = []
        for kind in ("baseline", "candidate"):
            clone = work / "consumers" / f"{name}-{kind}"
            steps = [
                Step(["git", "clone", "-q", str(Path(repo).resolve()), str(clone)], env=env),
                Step(["git", "checkout", "-q", rev], cwd=clone, env=env),
                Step(["uv", "sync", "-q", "--frozen"], cwd=clone, env=env),
            ]
            if kind == "candidate":
                python = str(clone / ".venv/bin/python")
                steps.append(
                    Step(
                        [
                            "uv",
                            "pip",
                            "install",
                            "-q",
                            "--no-deps",
                            "--reinstall",
                            "-p",
                            python,
                            wheel,
                        ],
                        cwd=clone,
                        env=env,
                    )
                )
            steps.append(
                Step(
                    [
                        "uv",
                        "run",
                        "--frozen",
                        "--no-sync",
                        "python",
                        "-c",
                        "import sys, xlformat; "
                        "print('xlformat', xlformat.__version__, sys.version.split()[0])",
                    ],
                    cwd=clone,
                    env=env,
                )
            )
            spread: list[str] = []
            if args.consumer_workers:
                python = str(clone / ".venv/bin/python")
                steps.append(
                    Step(
                        ["uv", "pip", "install", "-q", "-p", python, "pytest-xdist>=3.6"],
                        cwd=clone,
                        env=env,
                    )
                )
                spread = ["-n", str(args.consumer_workers), "--dist", "loadscope"]
            steps.append(
                Step(
                    [
                        "uv",
                        "run",
                        "--frozen",
                        "--no-sync",
                        "pytest",
                        "-q",
                        "-p",
                        "no:cacheprovider",
                        "-rfE",
                        *spread,
                    ],
                    cwd=clone,
                    env=env,
                    ok_status=(0, 1),  # failures are compared below
                )
            )
            jobs[f"consumer-{name}-{kind}"] = job(*steps)
            logs.append(work / f"consumer-{name}-{kind}.log")
        consumers.append((name, logs[0], logs[1]))
    scan_env = {**os.environ, "RELEASE_PREVIOUS": f"v{args.previous}", "RELEASE_HEAD": head}
    scans = [Step(["sh", "-c", command], env=scan_env) for command in args.scan]
    if scans:
        jobs["scans"] = job(*scans)

    print(f"starting {len(jobs)} jobs at once: {', '.join(jobs)}", flush=True)
    with ThreadPoolExecutor(len(jobs)) as pool:
        futures = {name: pool.submit(run_job, name, j, work) for name, j in jobs.items()}
        for name, future in futures.items():
            result = future.result()
            results.append(result)
            print(f"{name} {result.status} in {result.seconds:.0f} s", flush=True)

    attention = False
    for name, base_log, cand_log in consumers:
        new = sorted(_failures(cand_log) - _failures(base_log))
        fixed = sorted(_failures(base_log) - _failures(cand_log))
        for result in results:
            if result.name == f"consumer-{name}-candidate":
                result.extra = [f"fail only with the candidate: {len(new)}", *new[:20]]
                if fixed:
                    result.extra.append(f"fail only on the locked dependencies: {len(fixed)}")
        attention |= bool(new)
    for result in results:
        if result.name == "golden" and args.golden_baseline:
            lines = _output(result.log)
            result.extra = [line for line in lines if "sha256" not in line][:EXTRA_LINES]
        elif result.name == "scans":
            for index in range(len(scans)):
                result.extra += _output(result.log, index)[:EXTRA_LINES]
    total = time.monotonic() - started
    summary = [f"release checks at {head}: {total / 60:.1f} min wall clock", ""]
    summary.append(f"{'job':<28} {'status':<22} {'seconds':>8} {'peak MiB':>9}  last line")
    for r in results:
        summary.append(
            f"{r.name:<28} {r.status:<22} {r.seconds:>8.0f} {r.peak_mib:>9.0f}  {r.last_line[:90]}"
        )
        summary.extend(f"{'':<28} {line}" for line in r.extra)
    if bench_logs["candidate"]:
        summary += ["", *bench_table(bench_logs["previous"], bench_logs["candidate"])]
    if args.save_golden and joined.exists():
        args.save_golden.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(joined, args.save_golden)
        summary.append(f"golden output saved as {args.save_golden}")
    text = "\n".join(summary) + "\n"
    (work / "summary.txt").write_text(text, encoding="utf-8")
    print(text)
    passed = all(r.status == "passed" for r in results)
    return 0 if passed and not attention else 1


if __name__ == "__main__":
    sys.exit(main())
