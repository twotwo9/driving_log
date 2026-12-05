# -*- coding: utf-8 -*-
"""env_store.py - 환경설정 저장본(이름을 붙여 보관) 저장 / 불러오기 / 삭제

[역할] - 설정 파일(경로·실행 설정값·화면 설정·통합 출력 설정 등이 들어 있는 JSON)을 이름을 붙여 '저장본' 폴더에 보관하고, 나중에 되돌린다.
       - 저장본은 최대 3개까지만 보관한다. 새로 저장해서 3개를 넘으면 가장 오래된 것부터 지운다. (같은 이름으로 덮어쓰면 개수는 그대로)
         개수는 settings.ENV_STORE_MAX_KEEP 이 있으면 그 값을 쓴다.
       - 불러오기는 지금 설정을 따로 보관하지 않는다. (자동백업 없음) 되돌리고 싶으면 불러오기 전에 먼저 저장해 둔다.
       - 목록에서 고르는 방법(load_snapshot) 말고, 파일을 직접 골라 불러오는 방법(load_file)도 있다.
         저장본 폴더 밖의 파일(다른 PC에서 가져온 저장본, 설정 파일 사본)도 불러올 수 있다.
       - 목록은 가장 최근에 저장한 것이 맨 위.
[저장본이 들어 있는 곳] 경로 설정 파일(settings.PATH_CONFIG_FILE)이 있는 폴더 아래 '환경설정_저장본' 폴더 (이름은 settings.ENV_STORE_DIR_NAME 이 있으면 그것을 쓴다)
                      로그 폴더를 바꿔도 이 위치는 그대로라서, 불러오기로 경로가 바뀌어도 저장본 목록이 사라지지 않는다.
[포함하지 않는 것] 고정값·실행 날짜 같은 이력 파일, 처리 로그, 아직 저장하지 않은 값('이번 실행에만 적용'한 값, 창에 입력만 한 값)
[주의] 불러오기는 설정 파일만 바꾼다. 이미 실행 중인 프로그램의 값은 그대로이므로 프로그램을 다시 시작해야 적용된다.
[이 파일을 고치는 경우] 저장본의 형식·위치·보관 개수·불러오기 순서를 바꿀 때. 화면은 ui_env_tab.py.
[이 파일이 부르는 파일] settings.py, storage.py (storage.py 는 읽기만 하고 고치지 않음)
"""
import json
import os
import re
from datetime import datetime

import settings
import storage

FORMAT = 'ddl-env-1'
DEFAULT_MAX_KEEP = 3
RAW_KEYS = ('_ui', '_settings', '_report')       # 설정 파일 사본을 직접 고를 때, 이 중 하나(또는 경로 항목)가 있어야 설정 파일로 본다
_BAD_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_MAX_NAME = 60


class EnvStoreError(Exception):
    """사용자에게 그대로 보여 줄 수 있는 문구를 담은 오류"""


class EnvExists(EnvStoreError):
    """같은 이름의 저장본이 이미 있다"""


def max_keep():
    """보관할 저장본 개수 (기본 3개, 최소 1개)"""
    try:
        return max(1, int(getattr(settings, 'ENV_STORE_MAX_KEEP', DEFAULT_MAX_KEEP)))
    except (TypeError, ValueError):
        return DEFAULT_MAX_KEEP


def store_dir():
    name = getattr(settings, 'ENV_STORE_DIR_NAME', '환경설정_저장본')
    return os.path.join(os.path.dirname(settings.PATH_CONFIG_FILE), name)     # 로그 폴더를 바꿔도 저장본이 사라지지 않도록, 경로 설정 파일(고정 위치)이 있는 폴더 기준


def default_name():
    return datetime.now().strftime('환경설정_%Y%m%d_%H%M')


def clean_name(text):
    """파일 이름으로 쓸 수 없는 글자를 빼고 앞뒤 공백/점을 정리한다. 비면 오류."""
    t = _BAD_CHARS.sub('', str(text or ''))
    t = re.sub(r'\s+', ' ', t).strip().strip('.').strip()[:_MAX_NAME].strip()
    if not t:
        raise EnvStoreError("저장 이름을 입력하세요. (\\ / : * ? \" < > | 는 쓸 수 없습니다)")
    return t


def _path(name):
    return os.path.join(store_dir(), name + '.json')


def _read_json(path):
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except (OSError, ValueError) as e:
        raise EnvStoreError(f"파일을 읽지 못했습니다: {e}")


def _read_snapshot(path):
    """이 프로그램이 저장한 저장본을 읽어 사전으로 돌려준다. 형식이 맞지 않으면 EnvStoreError."""
    data = _read_json(path)
    if not (isinstance(data, dict) and data.get('format') == FORMAT and isinstance(data.get('config'), dict)):
        raise EnvStoreError("환경설정 저장본 형식이 아닙니다.")
    return data


def _config_of_file(path):
    """직접 고른 파일에서 설정(dict)을 꺼낸다.
    1) 이 메뉴가 저장한 저장본  2) 설정 파일 사본(최상위에 _ui/_settings/_report 또는 경로 항목이 있는 JSON). 그 밖의 파일은 거부한다."""
    data = _read_json(path)
    if isinstance(data, dict) and data.get('format') == FORMAT:
        if not isinstance(data.get('config'), dict):
            raise EnvStoreError("환경설정 저장본이 손상되었습니다. (config 항목 없음)")
        return data['config']
    code = getattr(settings, '_CODE_PATHS', {})
    if isinstance(data, dict) and any(k in data for k in tuple(RAW_KEYS) + tuple(code)):
        return data
    raise EnvStoreError("환경설정 파일이 아닙니다. 이 메뉴에서 저장한 저장본이나 설정 파일(경로설정 .json)을 고르세요.")


def _saved_time(data, path):
    """저장 시각 문자열. 파일 안에 없거나 이상하면 파일 수정 시각을 쓴다. (정렬용)"""
    t = str(data.get('saved', '')).strip()
    if re.fullmatch(r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}', t):
        return t
    try:
        return datetime.fromtimestamp(os.path.getmtime(path)).strftime('%Y-%m-%d %H:%M:%S')
    except OSError:
        return ''


def list_snapshots():
    """[{'name', 'saved', 'count'}, ...] 가장 최근에 저장한 것이 맨 위. 읽을 수 없는 파일은 건너뛴다."""
    d = store_dir()
    out = []
    if not os.path.isdir(d):
        return out
    for fn in os.listdir(d):
        if not fn.lower().endswith('.json'):
            continue
        path = os.path.join(d, fn)
        try:
            data = _read_snapshot(path)
        except EnvStoreError:
            continue
        try:
            mt = os.path.getmtime(path)
        except OSError:
            mt = 0.0
        out.append({'name': fn[:-5], 'saved': _saved_time(data, path), 'count': len(data['config']), 'mtime': mt})
    out.sort(key=lambda s: (s['saved'], s['mtime'], s['name']), reverse=True)           # 저장 시각이 같으면 파일을 나중에 쓴(덮어쓴) 것이 위
    return out


def current_config():
    """지금 저장돼 있는 설정 전체. 로그 폴더를 코드 기본값에서 바꿔 쓰는 중이면 경로 항목은 별도 파일(안정 위치)에 있으므로 합쳐서 돌려준다."""
    cfg = dict(storage._read_config())
    stable = storage._read_config_from(settings.PATH_CONFIG_FILE)
    for k in getattr(settings, '_CODE_PATHS', {}):
        if k not in cfg and k in stable:
            cfg[k] = stable[k]
    return cfg


def would_delete(name):
    """name 으로 저장하면 보관 개수를 넘어서 지워질 저장본 이름들 (가장 오래된 것부터). 같은 이름을 덮어쓰면 없음."""
    name = clean_name(name)
    existing = list_snapshots()
    if any(s['name'] == name for s in existing):
        return []
    excess = len(existing) + 1 - max_keep()
    if excess <= 0:
        return []
    return [s['name'] for s in reversed(existing)][:excess]


def save_snapshot(name, overwrite=False):
    """지금 저장돼 있는 설정 파일의 내용 전부를 name 으로 보관한다. 결과 문구를 돌려준다.
    같은 이름이 있고 overwrite 가 False 이면 EnvExists. 저장 뒤 보관 개수(기본 3개)를 넘으면 가장 오래된 저장본을 지운다.
    (지우기 전에 사용자에게 물어야 하는 화면은 would_delete 로 미리 확인한다.) 파일을 못 쓰면 EnvStoreError."""
    name = clean_name(name)
    path = _path(name)
    if os.path.exists(path) and not overwrite:
        raise EnvExists(f"'{name}' 저장본이 이미 있습니다.")
    drop = would_delete(name)
    cfg = current_config()
    data = {'format': FORMAT, 'name': name, 'saved': datetime.now().strftime('%Y-%m-%d %H:%M:%S'), 'config': cfg}
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        storage.save_log_atomic(path, data)
    except OSError as e:
        raise EnvStoreError(f"저장하지 못했습니다: {e}")
    msg = f"'{name}' 으로 저장했습니다. (설정 항목 {len(cfg)}개)" if cfg else f"'{name}' 으로 저장했습니다. (저장된 설정이 없어 기본 상태를 보관했습니다)"
    if drop:
        try:
            delete_snapshots(drop)
            msg += f"  최대 {max_keep()}개만 보관하므로 가장 오래된 {len(drop)}개를 지웠습니다: {', '.join(drop)}"
        except EnvStoreError as e:
            msg += f"  (오래된 저장본을 지우지 못했습니다: {e})"
    return msg


def _norm(p):
    return os.path.normcase(os.path.abspath(p))


def _apply_config(cfg):
    """설정 파일을 cfg 로 바꾼다. 경로(log_file)가 달라지면 다음 실행이 읽을 새 로그 폴더의 설정 파일에도 같은 내용을 둔다."""
    storage._write_config(cfg)
    code = getattr(settings, '_CODE_PATHS', {})
    new_log = cfg.get('log_file') if isinstance(cfg.get('log_file'), str) and cfg.get('log_file').strip() else code.get('log_file')
    if not new_log:
        return
    new_path, cur_path = storage._side_file_path('settings', new_log), storage._side_file_path('settings')
    if _norm(new_path) == _norm(cur_path):
        return
    active = {k: v for k, v in cfg.items() if k not in code}
    if active:
        os.makedirs(os.path.dirname(new_path) or '.', exist_ok=True)
        storage.save_log_atomic(new_path, active)
    elif os.path.exists(new_path):
        os.remove(new_path)


def _load_config(cfg, label):
    """cfg 로 설정 파일을 바꾼다. 지금 설정은 따로 보관하지 않는다. 반환: 결과 문구"""
    try:
        _apply_config(cfg)
    except OSError as e:
        raise EnvStoreError(f"설정 파일을 바꾸지 못했습니다: {e}")
    return f"'{label}' 환경설정을 불러왔습니다. (설정 항목 {len(cfg)}개)"


def load_snapshot(name):
    """저장본 폴더의 name 저장본으로 설정 파일을 바꾼다. 반환: 결과 문구.
    실패하면 EnvStoreError (이때 설정 파일은 바뀌지 않는다)"""
    name = clean_name(name)
    path = _path(name)
    if not os.path.exists(path):
        raise EnvStoreError(f"'{name}' 저장본이 없습니다.")
    return _load_config(_read_snapshot(path)['config'], name)


def load_file(path):
    """직접 고른 파일(저장본 또는 설정 파일 사본)로 설정 파일을 바꾼다. 저장본 폴더 밖의 파일도 된다. 반환: 결과 문구.
    실패하면 EnvStoreError (이때 설정 파일은 바뀌지 않는다)"""
    if not path or not os.path.isfile(path):
        raise EnvStoreError("파일을 찾을 수 없습니다.")
    return _load_config(_config_of_file(path), os.path.basename(path))


def delete_snapshots(names):
    """저장본 파일을 지운다. 지운 개수를 돌려준다. (되돌릴 수 없음)"""
    n = 0
    for name in names:
        p = _path(clean_name(name))
        if os.path.exists(p):
            try:
                os.remove(p)
            except OSError as e:
                raise EnvStoreError(f"지우지 못했습니다: {e}")
            n += 1
    return n
