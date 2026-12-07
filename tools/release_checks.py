"""Run a release's checks: the benchmark alone, then every other check at once.

Usage::

    uv run python -m tools.release_checks [--golden-baseline FILE] [--save-golden FILE]
        [--consumer NAME=REPO@REV ...] [--linux 3.11,3.14] [--work DIR]

A consumer is a package that depends on xlformat (sheetmosaic, xlrecalc, xlcraft): ``NAME``
labels its jobs, ``REPO`` is the path of its local git repository (such as ``../sheetmosaic``)
and ``REV`` a revision there (a tag such as ``v0.8.0``, a branch or a commit).

The benchmark (``bench.timing``) runs first, alone, since only speed and memory need a quiet
machine. Then every other check starts together, each a background job with a time cap:

- ``lint``: ``ruff check``, ``ruff format --check`` and ``mypy``;
- ``pytest``: the full tier;
- ``docs``: ``sphinx-build -n -W``;
- ``build``: CI's build job, in an environment whose ``PATH`` holds only ``uv``'s directory and
  the system's (it fails if ``ruff`` is found there): the wheel and sdist built from a clean
  clone of ``HEAD``, ``twine check --strict``, the wheel imported, and the sdist's tests run;
- ``linux-<version>``: the full tier in a Linux container per Python version, side by side,
  from a copy under ``--work`` (which must be a directory the container runtime can mount) of
  the files ``git ls-files -co --exclude-standard`` lists: tracked ones and untracked ones git
  does not ignore;
- ``golden``: ``bench.golden`` split across ``--golden-workers`` processes, joined and compared
  with ``--golden-baseline``, the saved output of the last release;
- ``consumer-<name>``: each consumer's suite at its revision on its locked dependencies and
  again with the candidate wheel, as two jobs; the summary lists the tests that fail only with
  the candidate.

Each job's log, the summary and the joined golden output go under ``--work``, in a directory
named for the start time; a job's peak is its largest step's resident memory, the processes of a
parallel step summed (a container's memory is the runtime's, not counted). The exit status is 0
when every job passed, golden matched its baseline and no consumer test fails only with the
candidate.
"""

from __future__ import annotations

import argparse
import contextlib
import glob
import os
import re
import shutil
import signal
import subprocess
import sys
import threading
import time
from collections.abc import Sequence
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SYSTEM_PATH = ("/usr/bin", "/bin", "/usr/sbin", "/sbin")
GOLDEN_DIFFER = 3  # bench.golden's exit status when the output differs from the baseline


@dataclass
class Step:
    """One command of a job, or several run at once (``parallel``)."""

    argv: Sequence[str] = ()
    cwd: Path = ROOT
    env: dict[str, str] | None = None
    parallel: Sequence[Sequence[str]] = ()
    ok_status: tuple[int, ...] = (0,)
    on_timeout: Sequence[str] = ()  # run when the job's time cap kills this step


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
    proc.returncode = os.waitstatus_to_exitcode(status)
    divisor = 1 if sys.platform == "darwin" else 1 / 1024  # bytes on macOS, KiB elsewhere
    peak = usage.ru_maxrss / divisor / 2**20
    return (-9 if timed_out.is_set() else proc.returncode), peak


def run_job(name: str, steps: Sequence[Step], work: Path, cap: float) -> Result:
    """Run a job's steps in order, stopping at the first failure."""
    log = work / f"{name}.log"
    log.write_text("", encoding="utf-8")
    result = Result(name, log=log)
    start = time.monotonic()
    deadline = start + cap
    result.status = "passed"
    for step in steps:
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


def main() -> int:
    """Parse the arguments, run the jobs, print and write the summary."""
    p = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    p.add_argument("--work", type=Path, default=ROOT / "capture/build/release_checks")
    p.add_argument("--golden-baseline", type=Path, help="the last release's bench.golden output")
    p.add_argument("--save-golden", type=Path, help="copy the joined golden output here")
    p.add_argument("--golden-workers", type=int, default=4)
    p.add_argument(
        "--consumer",
        action="append",
        default=[],
        metavar="NAME=REPO@REV",
        help="a consumer's label, local repository path and revision; repeatable",
    )
    p.add_argument("--linux", default="3.11,3.14", help="Python versions; empty for none")
    p.add_argument("--image", default="ghcr.io/astral-sh/uv:python{version}-bookworm-slim")
    p.add_argument("--docker", default="docker", help="the container runtime's command")
    p.add_argument("--docker-platform", default="linux/amd64")
    p.add_argument("--timeout", type=float, default=1800, help="each job's cap, in seconds")
    p.add_argument("--skip-bench", action="store_true")
    args = p.parse_args()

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
        [Step(["uv", "sync", "-q", "--frozen", "--inexact", "--group", "docs"])],
        work,
        args.timeout,
    )
    results.append(sync)
    if sync.status != "passed":
        print(f"uv sync {sync.status}; see {sync.log}")
        return 1

    # 1. The benchmark, alone.
    if not args.skip_bench:
        bench = run_job("bench", [Step(_uv("python", "-m", "bench.timing"))], work, args.timeout)
        results.append(bench)
        print(f"bench {bench.status} in {bench.seconds:.0f} s", flush=True)

    # 2. The candidate: built once in the clean environment, from a clean clone of HEAD.
    clean = _clean_env()
    src, dist = work / "build" / "src", work / "dist"
    prep = run_job(
        "dist",
        [
            Step(["git", "clone", "-q", str(ROOT), str(src)], env=clean),
            Step(["uv", "build", "-q", "-o", str(dist)], cwd=src, env=clean),
        ],
        work,
        args.timeout,
    )
    results.append(prep)
    if prep.status != "passed":
        print(f"building the candidate {prep.status}; see {prep.log}")
        return 1
    wheel = glob.glob(str(dist / "*.whl"))[0]
    sdist = glob.glob(str(dist / "*.tar.gz"))[0]

    # 3. Everything else at once.
    jobs: dict[str, list[Step]] = {
        "lint": [
            Step(_uv("ruff", "check", ".")),
            Step(_uv("ruff", "format", "--check", ".")),
            Step(_uv("mypy")),
        ],
        "pytest": [Step(_uv("pytest", "-q", "-p", "no:cacheprovider"))],
        "docs": [Step(_uv("sphinx-build", "-q", "-n", "-W", "docs", str(work / "docs_html")))],
    }
    wheel_env, sdist_env, unpacked = (
        work / "build/wheel-env",
        work / "build/sdist-env",
        work / "build/sdist",
    )
    unpacked.mkdir(parents=True)
    jobs["build"] = [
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
    ]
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
            "uv run --frozen pytest -q -p no:cacheprovider"
        )
        jobs[f"linux-{version}"] = [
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
            )
        ]
    n = args.golden_workers
    parts = [work / f"golden.part{i}.txt" for i in range(1, n + 1)]
    joined = work / "golden.txt.gz"
    combine = _uv("python", "-m", "bench.golden", str(joined), "--combine", *map(str, parts))
    if args.golden_baseline:
        combine += ["--baseline", str(args.golden_baseline.resolve())]
    jobs["golden"] = [
        Step(
            parallel=[
                _uv("python", "-m", "bench.golden", str(part), "--shard", f"{i}/{n}")
                for i, part in enumerate(parts, start=1)
            ]
        ),
        Step(combine, ok_status=(0, GOLDEN_DIFFER)),
    ]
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
                    ],
                    cwd=clone,
                    env=env,
                    ok_status=(0, 1),  # failures are compared below
                )
            )
            jobs[f"consumer-{name}-{kind}"] = steps
            logs.append(work / f"consumer-{name}-{kind}.log")
        consumers.append((name, logs[0], logs[1]))

    print(f"starting {len(jobs)} jobs at once: {', '.join(jobs)}", flush=True)
    with ThreadPoolExecutor(len(jobs)) as pool:
        futures = {
            name: pool.submit(run_job, name, steps, work, args.timeout)
            for name, steps in jobs.items()
        }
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
    total = time.monotonic() - started
    summary = [f"release checks at {head}: {total / 60:.1f} min wall clock", ""]
    summary.append(f"{'job':<28} {'status':<22} {'seconds':>8} {'peak MiB':>9}  last line")
    for r in results:
        summary.append(
            f"{r.name:<28} {r.status:<22} {r.seconds:>8.0f} {r.peak_mib:>9.0f}  {r.last_line[:90]}"
        )
        summary.extend(f"{'':<28} {line}" for line in r.extra)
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
