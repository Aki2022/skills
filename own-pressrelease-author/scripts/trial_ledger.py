"""Serial trial budget ledger; counts a session once and every reporter launch."""
import fcntl
import json
import os
import re
from pathlib import Path

LIMIT = 64
TOKEN_LIMIT = 11_000_000
TOKEN_RESERVE = 1_300_000

def read_usage_log(path):
    try:
        rows = Path(path).read_text(encoding='utf-8').splitlines()
        by_id = {}
        for line in rows:
            entry = json.loads(line)
            message = entry.get('message', {})
            if entry.get('type') != 'assistant' or not isinstance(message, dict): continue
            usage, message_id = message.get('usage'), message.get('id')
            if isinstance(usage, dict) and message_id:
                by_id[message_id] = sum(int(usage.get(k, 0) or 0) for k in ('input_tokens', 'output_tokens', 'cache_creation_input_tokens', 'cache_read_input_tokens'))
        if not by_id: raise ValueError('使用量のある応答がありません')
        return sum(by_id.values())
    except (OSError, UnicodeError, json.JSONDecodeError, TypeError) as exc:
        raise ValueError('session ログを確認できません') from exc


def session_log(cwd, session_id):
    if not re.fullmatch(r'[0-9a-fA-F-]{36}', session_id): raise ValueError('不正な session id')
    project = re.sub(r'[^A-Za-z0-9-]', '-', str(Path(cwd).resolve()))
    config_dir = Path(os.environ.get('CLAUDE_CONFIG_DIR', str(Path.home() / '.claude')))
    return config_dir / 'projects' / project / (session_id + '.jsonl')

def update(path, action, name, usage=None, meta=None):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    return _update_locked(path, action, name, usage, meta or {})

def _update_locked(path, action, name, usage, meta):
    with path.open('a+', encoding='utf-8') as f:
        fcntl.flock(f, fcntl.LOCK_EX)
        f.seek(0)
        raw = f.read()
        state = json.loads(raw) if raw else {'runs': 0, 'tokens': 0, 'sessions': [], 'events': []}
        state.setdefault('unknown_usage', [])
        state.setdefault('pending', {})
        state.setdefault('session_tokens', {})
        state.setdefault('session_ids', {})
        if action in ('launch', 'resume'):
            if state['unknown_usage']:
                raise RuntimeError('未確定の使用量があるため上限を保証できません')
            if state['tokens'] + sum(state['pending'].values()) + TOKEN_RESERVE > TOKEN_LIMIT:
                raise RuntimeError('次の起動がトークン上限を超えるおそれがあります')
        if action == 'launch':
            if name in state['sessions']: raise ValueError('同じ起動名が既に記録されています')
            if state['runs'] >= LIMIT: raise RuntimeError(f'AI 起動の上限 {LIMIT} 回を超えます')
            state['runs'] += 1
            state['sessions'].append(name)
            state['pending'][name] = TOKEN_RESERVE
        elif action == 'usage':
            if name not in state['sessions']: raise ValueError('未記録の起動です')
            state['tokens'] += int(usage or 0)
            state['pending'].pop(name, None)
        elif action == 'session_id':
            if name not in state['sessions']: raise ValueError('未記録の起動です')
            session_id = str(usage)
            if not re.fullmatch(r'[0-9a-fA-F-]{36}', session_id): raise ValueError('不正な session id')
            state['session_ids'][name] = session_id
        elif action == 'session_usage':
            if name not in state['sessions']: raise ValueError('未記録の起動です')
            session_id, total = usage['session_id'], int(usage['tokens'])
            previous = state['session_tokens'].get(session_id, 0)
            if total < previous: raise ValueError('使用量が減少しました')
            state['tokens'] += total - previous
            state['session_tokens'][session_id] = total
            state['session_ids'][name] = session_id
            state['pending'].pop(name, None)
        elif action == 'resolve_unknown':
            if name not in state['unknown_usage']: raise ValueError('未確定の起動ではありません')
            reserve, note = int(usage['reserve']), str(usage['note']).strip()
            if reserve < 0 or not note: raise ValueError('予備または根拠が不正です')
            state['tokens'] += reserve
            state['unknown_usage'].remove(name)
            state['pending'].pop(name, None)
        elif action == 'unknown':
            if name not in state['sessions']: raise ValueError('未記録の起動です')
            if name not in state['unknown_usage']: state['unknown_usage'].append(name)
        elif action == 'resume':
            if name not in state['sessions']: raise ValueError('未記録の起動です')
            state['pending'][name] = TOKEN_RESERVE
        else:
            raise ValueError('未知の操作')
        event = {'action': action, 'name': name, 'runs': state['runs'], 'tokens': state['tokens'], 'reserved': sum(state['pending'].values())}
        if action == 'launch' and usage is not None:
            event['release_sha256'] = usage
        # 起動ごとのモデルと effort（オーナーが流す前に答えたもの）を残す。
        event.update({key: str(value) for key, value in meta.items()})
        if action == 'resolve_unknown': event['note'] = note
        if action in ('session_id', 'session_usage'): event['session_id'] = session_id
        state['events'].append(event)
        f.seek(0); f.truncate(); json.dump(state, f, ensure_ascii=False, indent=2); f.flush(); os.fsync(f.fileno())
        print(f"試行予算: {state['runs']}/{LIMIT} 起動、累計 {state['tokens']} tokens、予約 {sum(state['pending'].values())} tokens、不明 {len(state['unknown_usage'])} 件（{action}: {name}）", flush=True)
        return state
