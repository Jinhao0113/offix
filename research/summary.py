"""Summarize C2R errors without copying machine or session identifiers."""
from pathlib import Path
import json
import re
import sys

run = Path(sys.argv[1])
log = (run / 'test.log').read_text(errors='replace').splitlines()
print(log[0])
print(run.name)
for line in log:
    if line.startswith(('odt_shell_exit=', 'wine: Unhandled', 'wine: Unimplemented function sppc.')) or 'ProductReleaseIds ' in line:
        print(line.strip())
for f in sorted((run / 'prefix/drive_c').rglob('*.log')):
    raw = f.read_bytes()
    data = raw.decode('utf-16' if b'\0' in raw[:100] else 'utf8', errors='replace')
    for line in data.splitlines():
        fields = line.split('\t')
        if len(fields) < 8:
            continue
        message = fields[7]
        if 'Main: returned:' in message:
            print(message)
        if 'Unexpected' not in fields or not re.match(
            r'(C2R::Orchestration::TryRefreshMergedManifest|C2R::Worker::TaskExecutionThreadProc|'
            r'StandaloneStartupBehavior::QueueOrResumeScenario|ProcessPool::Initialize|wWinMain) ', message
        ):
            continue
        name, _, details = message.partition(' ')
        try:
            details = json.loads(details)
        except ValueError:
            continue
        if 'ErrorCode' in details:
            print(name, details['ErrorCode'], details.get('ErrorMessage',''))
for app in ['WINWORD','EXCEL','POWERPNT']:
    exe = run / f'prefix/drive_c/Program Files/Microsoft Office/root/Office16/{app}.EXE'
    print(app, 'present' if exe.is_file() else 'absent')
    app_log = run / f'{app}.log'
    if app_log.is_file():
        for line in app_log.read_text(errors='replace').splitlines():
            if 'Unhandled' in line or 'err:module:' in line:
                print(line[:230])
