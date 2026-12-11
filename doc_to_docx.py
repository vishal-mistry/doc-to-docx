"""
doc_to_docx.py - Copy a folder tree, converting every .doc file to .docx.

  * .doc  -> converted to .docx with Microsoft Word (best fidelity)
  * everything else (.docx, .xls, .xlsx, .pdf, .odt ...) -> copied unchanged
  * the original folder is never modified
  * output goes to a sibling folder "<name> DOCX Transformed" (or --out)
  * conversion_log.csv in the output folder lists every file: converted / copied / FAILED
  * re-running skips files already done, so a stopped run can be resumed

Needs: Windows, Microsoft Word, Python 3.8+, and pywin32  ->  pip install pywin32

Usage:
  python doc_to_docx.py                         (asks for the folder path)
  python doc_to_docx.py "D:\\path\\SMS MANUAL-1"
  python doc_to_docx.py "D:\\path\\SMS MANUAL-1" --out "D:\\path\\Converted" --workers 4
"""
import argparse
import csv
import multiprocessing as mp
import os
import shutil
import sys
import time

WD_FORMAT_DOCX = 16          # wdFormatDocumentDefault
MSO_DISABLE_MACROS = 3       # msoAutomationSecurityForceDisable

_word = None                 # one hidden Word instance per worker process


# ---------------------------------------------------------------- Word side (runs in worker processes)
def _start_word():
    global _word
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    w = win32com.client.DispatchEx("Word.Application")   # private instance, never the user's open Word
    w.Visible = False
    w.DisplayAlerts = 0
    try:
        w.AutomationSecurity = MSO_DISABLE_MACROS
    except Exception:
        pass
    _word = w


def _quit_word():
    global _word
    if _word is not None:
        try:
            _word.Quit(SaveChanges=0)
        except Exception:
            pass
        _word = None


def _convert(src, dst):
    doc = _word.Documents.Open(
        FileName=src,
        ConfirmConversions=False,
        ReadOnly=True,
        AddToRecentFiles=False,
        PasswordDocument="__no_password__",   # protected files fail instead of showing a prompt
        Visible=False,
        NoEncodingDialog=True,
    )
    try:
        doc.SaveAs2(FileName=dst, FileFormat=WD_FORMAT_DOCX)
    finally:
        doc.Close(SaveChanges=0)


def _remove(path):
    try:
        if os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def convert_one(src, dst):
    t0 = time.time()
    errors = []
    for attempt in (1, 2):
        tmp = f"{dst}.part{attempt}.docx"     # only a finished file gets the real name
        _remove(tmp)
        try:
            _convert(src, tmp)
            os.replace(tmp, dst)
            return ("converted", src, dst, "", round(time.time() - t0, 2))
        except Exception as e:
            errors.append(f"try {attempt}: " + str(e).replace("\n", " "))
            _remove(tmp)
            if attempt == 1:                    # Word may be stuck: restart it and retry once
                _quit_word()
                try:
                    _start_word()
                except Exception as e2:
                    errors.append(f"Word restart failed: {e2}")
                    break
    return ("FAILED", src, dst, " | ".join(errors), round(time.time() - t0, 2))


def worker(job_q, result_q):
    try:
        _start_word()
    except Exception as e:
        result_q.put(("WORKER_DEAD", str(e)))
        return
    try:
        while True:
            job = job_q.get()
            if job is None:
                break
            result_q.put(convert_one(*job))
    except KeyboardInterrupt:
        pass
    finally:
        _quit_word()                            # always close this worker's Word


# ---------------------------------------------------------------- main
def up_to_date(src, dst):
    return os.path.exists(dst) and os.path.getsize(dst) > 0 and os.path.getmtime(dst) >= os.path.getmtime(src)


def run_conversions(jobs, n_workers, src_root, rows):
    job_q, result_q = mp.Queue(), mp.Queue()
    for j in jobs:
        job_q.put(j)
    for _ in range(n_workers):
        job_q.put(None)
    procs = [mp.Process(target=worker, args=(job_q, result_q), daemon=False) for _ in range(n_workers)]
    for p in procs:
        p.start()

    done, alive = 0, n_workers
    while done < len(jobs) and alive > 0:
        r = result_q.get()
        if r[0] == "WORKER_DEAD":
            alive -= 1
            print(f"A Word worker could not start: {r[1]}")
            continue
        done += 1
        rows.append(r)
        mark = "OK  " if r[0] == "converted" else "FAIL"
        print(f"[{done}/{len(jobs)}] {mark} {os.path.relpath(r[1], src_root)}"
              + (f"  -> {r[3]}" if r[3] else ""), flush=True)
    for p in procs:
        p.join()
    if done < len(jobs):
        print(f"{len(jobs) - done} files were not processed (Word could not start).")


def main():
    ap = argparse.ArgumentParser(description="Copy a folder tree and convert .doc files to .docx")
    ap.add_argument("source", nargs="?", help="folder to convert")
    ap.add_argument("--out", help='output folder (default: "<source> DOCX Transformed")')
    ap.add_argument("--workers", type=int, default=max(1, min(4, (os.cpu_count() or 2) - 1)),
                    help="parallel Word instances (default: up to 4)")
    ap.add_argument("--force", action="store_true", help="redo files that already exist in the output")
    a = ap.parse_args()
    try:                                   # odd characters in file names must never crash printing
        sys.stdout.reconfigure(errors="replace")
    except Exception:
        pass

    src_root = a.source or input("Folder path to convert: ").strip().strip('"')
    src_root = os.path.abspath(src_root)
    if not os.path.isdir(src_root):
        sys.exit(f"Folder not found: {src_root}")
    out_root = os.path.abspath(a.out or src_root.rstrip("\\/") + " DOCX Transformed")
    if out_root.lower().startswith(src_root.lower() + os.sep):
        sys.exit("The output folder must not be inside the source folder.")

    try:
        import win32com.client  # noqa: F401
    except ImportError:
        sys.exit("pywin32 is missing. Install it with:  pip install pywin32")

    print(f"Source : {src_root}\nOutput : {out_root}\n")
    rows, jobs = [], []
    n_copied = 0

    for dirpath, _dirs, files in os.walk(src_root):
        rel_dir = os.path.relpath(dirpath, src_root)
        out_dir = os.path.normpath(os.path.join(out_root, rel_dir))
        os.makedirs(out_dir, exist_ok=True)               # keeps empty folders too
        for name in files:
            src = os.path.join(dirpath, name)
            if name.startswith("~$"):                      # Word lock/temp files
                rows.append(("ignored (temp file)", src, "", "", 0))
                continue
            base, ext = os.path.splitext(name)
            if ext.lower() == ".doc":
                dst = os.path.join(out_dir, base + ".docx")
                if not a.force and up_to_date(src, dst):
                    rows.append(("skipped (already done)", src, dst, "", 0))
                else:
                    jobs.append((src, dst))
            else:
                dst = os.path.join(out_dir, name)
                try:
                    if a.force or not up_to_date(src, dst):
                        shutil.copy2(src, dst)
                        rows.append(("copied", src, dst, "", 0))
                        n_copied += 1
                    else:
                        rows.append(("skipped (already done)", src, dst, "", 0))
                except Exception as e:
                    rows.append(("FAILED", src, dst, f"copy error: {e}", 0))

    n_workers = max(1, min(a.workers, len(jobs)))
    print(f"Copied {n_copied} other files. Converting {len(jobs)} .doc files "
          f"with {n_workers} hidden Word instance(s)...\n")

    t0 = time.time()
    try:
        if jobs:
            run_conversions(jobs, n_workers, src_root, rows)
    except KeyboardInterrupt:
        print("\nStopped. Re-run the same command to continue where it left off.")
    finally:
        log_path = os.path.join(out_root, "conversion_log.csv")
        with open(log_path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(["status", "source", "output", "error", "seconds"])
            w.writerows(sorted(rows, key=lambda r: (r[0] != "FAILED", r[1].lower())))

    counts = {}
    for r in rows:
        counts[r[0]] = counts.get(r[0], 0) + 1
    print("\n---- Summary ----")
    for k, v in sorted(counts.items()):
        print(f"{k:<24}{v}")
    print(f"Time: {time.time() - t0:.0f}s\nLog : {log_path}")
    if counts.get("FAILED"):
        print("Some files failed - see the FAILED rows at the top of the log. Re-run to retry them.")


if __name__ == "__main__":
    mp.freeze_support()
    main()
