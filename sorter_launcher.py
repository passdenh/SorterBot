"""Power Automate launcher with optional unattended Trust Mode.

Normal app launch always opens the regular review GUI. A Power Automate launch
may open a small dialog unless Default Trust Mode was explicitly enabled in
Settings. No GUI window is instantiated in default unattended mode.
"""
from __future__ import annotations
import json
import sys
from datetime import datetime
from pathlib import Path

from sorter_core import APP_ROOT, preview, execute


def settings_path(argv):
    if '--config' in argv:
        index = argv.index('--config')
        if index + 1 >= len(argv):
            raise ValueError('Expected a settings file after --config')
        path = Path(argv[index + 1])
        return (path if path.is_absolute() else APP_ROOT / path).resolve()
    return APP_ROOT / 'settings.json'


def load_config(argv):
    path = settings_path(argv)
    with path.open(encoding='utf-8') as stream:
        data = json.load(stream)
    if not isinstance(data.get('default_trust_mode', False), bool):
        raise ValueError('default_trust_mode must be true or false')
    return data, path


def run_trust_mode(config):
    """Run ONLY matching READY files; write standard sorted/unsorted history reports."""
    from sorter_core import resolve_path
    plan = preview(config, trust_mode=True)
    report_path, history_path, counts = execute(plan)
    # Output is limited to summary counts and paths. No extracted document text.
    result = {
        'mode': 'TRUST', 'completed': datetime.now().astimezone().isoformat(timespec='seconds'),
        'total': len(plan.items), 'ready': sum(i.status == 'READY' for i in plan.items),
        'counts': counts, 'report': str(report_path), 'history': str(history_path),
        'date_filter': plan.filter_note, 'skipped_by_date': plan.skipped_by_date,
        'skipped_unsupported': plan.skipped_unsupported,
    }
    report_dir = resolve_path(APP_ROOT, config['reports_folder'])
    status_path = report_dir / 'LATEST_AUTOMATION_STATUS.json'
    # Atomic replacement avoids leaving truncated monitoring status files.
    temp = status_path.with_suffix('.json.tmp')
    temp.write_text(json.dumps(result, indent=2), encoding='utf-8')
    temp.replace(status_path)
    return result


def power_automate_choice():
    """Return True to Trust Sort, False for GUI, None for cancellation."""
    import tkinter as tk
    from tkinter import ttk
    root = tk.Tk()
    root.title('Running File Sort')
    root.resizable(False, False)
    root.geometry('410x210')
    choice = {'result': None}
    trusted = tk.BooleanVar(value=False)
    frame = ttk.Frame(root, padding=20)
    frame.pack(fill='both', expand=True)
    ttk.Label(frame, text='Running File Sort', font=('Segoe UI', 14, 'bold')).pack(anchor='w')
    ttk.Label(frame, text='Choose whether to open the review GUI or sort automatically.',
              wraplength=350).pack(anchor='w', pady=(8, 16))
    ttk.Checkbutton(frame, text='Run Trust Mode', variable=trusted).pack(anchor='w')
    buttons = ttk.Frame(frame)
    buttons.pack(side='bottom', fill='x', pady=(16, 0))
    def accept():
        choice['result'] = trusted.get()
        root.destroy()
    def cancel():
        choice['result'] = None
        root.destroy()
    ttk.Button(buttons, text='OK', command=accept).pack(side='right')
    ttk.Button(buttons, text='Cancel', command=cancel).pack(side='right', padx=(0, 9))
    root.protocol('WM_DELETE_WINDOW', cancel)
    root.mainloop()
    return choice['result']


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    config, path = load_config(argv)
    automation = '--from-power-automate' in argv
    if not automation:
        # Explicitly launching the app normally never triggers trust mode.
        from sorter_gui import SorterApp
        SorterApp().mainloop()
        return 0
    if config.get('default_trust_mode') is True:
        trust = True
    else:
        trust = power_automate_choice()
    if trust is None:
        return 2
    if trust is False:
        from sorter_gui import SorterApp
        SorterApp().mainloop()
        return 0
    try:
        result = run_trust_mode(config)
    except Exception as exc:
        # Write a safe error status when report location is accessible; do not
        # silently treat a failed scheduled sort as successful.
        try:
            from sorter_core import resolve_path
            folder = resolve_path(APP_ROOT, config['reports_folder'])
            folder.mkdir(parents=True, exist_ok=True)
            (folder / 'LATEST_AUTOMATION_STATUS.json').write_text(
                json.dumps({'mode': 'TRUST', 'success': False,
                            'error_type': type(exc).__name__, 'message': str(exc),
                            'time': datetime.now().astimezone().isoformat()}, indent=2), encoding='utf-8')
        except Exception:
            pass
        print(f'Trust Mode failed: {type(exc).__name__}: {exc}', file=sys.stderr)
        return 1
    print(json.dumps(result, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
