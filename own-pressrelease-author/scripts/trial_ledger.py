"""Serial trial budget ledger; counts a session once and every reporter launch."""
import fcntl
import json
import os
from pathlib import Path

LIMIT = 12

def update(path, action, name, usage=None):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    return _update_locked(path, action, name, usage)

def _update_locked(path, action, name, usage):
    with path.open('a+', encoding='utf-8') as f:
        fcntl.flock(f, fcntl.LOCK_EX)
        f.seek(0)
        raw = f.read()
        state = json.loads(raw) if raw else {'runs': 0, 'tokens': 0, 'sessions': [], 'events': []}
        if action == 'launch':
            if name in state['sessions']: raise ValueError('同じ起動名が既に記録されています')
            if state['runs'] >= LIMIT: raise RuntimeError('AI 起動の上限 12 回を超えます')
            state['runs'] += 1
            state['sessions'].append(name)
        elif action == 'usage':
            if name not in state['sessions']: raise ValueError('未記録の起動です')
            state['tokens'] += int(usage or 0)
        elif action != 'resume':
            raise ValueError('未知の操作')
        state['events'].append({'action': action, 'name': name, 'runs': state['runs'], 'tokens': state['tokens']})
        f.seek(0); f.truncate(); json.dump(state, f, ensure_ascii=False, indent=2); f.flush(); os.fsync(f.fileno())
        print(f"試行予算: {state['runs']}/{LIMIT} 起動、累計 {state['tokens']} tokens（{action}: {name}）", flush=True)
        return state
