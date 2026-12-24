"""Command-line entry point for Ramzineh Ban."""
import argparse
from pathlib import Path
import threading
import signal
import checker


def main():
    parser = argparse.ArgumentParser(description="Check Excel column G URLs and write statuses to column H.")
    parser.add_argument("input", type=Path, help="Input .xlsx file")
    parser.add_argument("-o", "--output", type=Path, help="Destination .xlsx file")
    parser.add_argument("--browser", action="store_true", help="Enable browser-assisted checks")
    parser.add_argument("--recheck", action="store_true", help="Recheck previously confirmed/rejected links")
    parser.add_argument("--overwrite", action="store_true", help="Permit replacing a previous output")
    args = parser.parse_args()
    output = args.output or args.input.with_name(args.input.stem + "-checked.xlsx")
    if args.input.suffix.lower() != ".xlsx" or output.suffix.lower() != ".xlsx":
        parser.error("Input and output must be .xlsx files.")
    if output.resolve() == args.input.resolve():
        parser.error("Output must be different from input.")
    if output.exists() and not args.overwrite:
        parser.error("Output already exists; choose another path or use --overwrite.")
    stop = threading.Event()
    signal.signal(signal.SIGINT, lambda *_: stop.set())

    def report(event):
        if event[0] == "row":
            _, keys, status, reason = event
            for key in keys:
                print(f"Row {key[1]}: {status} — {reason}", flush=True)
        elif event[0] == "phase":
            print(f"Pass {event[1] + 1}: {event[2]} rows", flush=True)

    try:
        workbook = checker.Workbook(args.input)
        checker.run(workbook, output, {}, args.browser, args.recheck, stop, report)
    except Exception as exc:
        parser.exit(1, f"Error: {exc}\n")
    print(f"Saved: {output}")
    return 130 if stop.is_set() else 0


if __name__ == "__main__":
    raise SystemExit(main())
