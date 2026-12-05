# -*- coding: utf-8 -*-
"""env_store.py - 환경설정 저장본(이름을 붙여 보관) 저장 / 불러오기 / 삭제

[역할] - 설정 파일(경로·실행 설정값·화면 설정·통합 출력 설정 등이 들어 있는 JSON)을 이름을 붙여 '저장본' 폴더에 보관하고, 나중에 되돌린다.
       - 저장본은 최대 5개까지만 보관한다. 새로 저장해서 5개를 넘으면 가장 오래된 것부터 지운다. (같은 이름으로 덮어쓰면 개수는 그대로)
         개수는 settings.ENV_STORE_MAX_KEEP 이 있으면 그 값을 쓴다.
       - 불러오기는 지금 설정을 따로 보관하지 않는다. (자동백업 없음) 되돌리고 싶으면 불러오기 전에 먼저 저장해 둔다.
       - 목록에서 고르는 방법(load_snapshot) 말고, 파일을 직접 골라 불러오는 방법(load_file)도 있다.
         저장본 폴더 밖의 파일(다른 PC에서 가져온 저장본, 설정 파일 사본)도 불러올 수 있다.
       - 목록은 가장 최근에 저장한 것이 맨 위.
[저장본이 들어 있는 곳] 경로 설정 파일(settings.PATH_CONFIG_FILE)이 있는 폴더 아래 '환경설정_저장본' 폴더 (이름은 settings.ENV_STORE_DIR_NAME 이 있으면 그것을 쓴다)
                      로그 폴더를 바꿔도 이 위치는 그대로라서, 불러오기로 경로가 바뀌어도 저장본 목록이 사라지지 않는다.
[저장하는 값] 설정 파일에 저장돼 있는 내용 + 지금 프로그램에 적용돼 있는 값:
              - 화면 설정 4개 메뉴(메인 화면·현황 화면(색상·글자 포함)·구간 조회 화면·단추 색상(통합 출력 단추 포함))의 적용값 (설정 파일에 저장하지 않은 '이번 실행에만 적용'한 값도 포함)
              - [경로 입력]의 경로 4개(운행거리 파일·거리표 파일·로그 파일·일지 폴더)의 적용값
[포함하지 않는 것] 고정값·실행 날짜 같은 이력 파일, 처리 로그, 창에 입력만 하고 [확인]을 누르지 않은 값
[불러오기] 설정 파일을 바꾸고, 경로 4개는 바로 프로그램에 적용한다. (이 PC에 없는 경로는 건너뛰고 현재 경로를 유지한다) 나머지 설정은 프로그램을 다시 시작해야 적용된다.
[이 파일을 고치는 경우] 저장본의 형식·위치·보관 개수·불러오기 순서를 바꿀 때. 화면은 ui_env_tab.py.
[이 파일이 부르는 파일] settings.py, storage.py (storage.py 는 읽기만 하고 고치지 않음)
"""
import json
import os
import re
from datetime import datetime

import settings
import specs
import storage

FORMAT = 'ddl-env-1'
DEFAULT_MAX_KEEP = 5
PATH_LABELS = {'mileage_file': '운행거리 파일', 'distance_table': '거리표 파일', 'log_file': '로그 파일', 'TARGET_BASE_DIR': '일지 폴더'}     # [경로 입력]의 경로 4개
PATHS_CHANGED = {'v': False}                  # 불러오기로 경로가 바뀌었는지 (메인 화면이 한 번 읽어 가고 지운다: take_paths_changed)
RAW_KEYS = ('_ui', '_settings', '_report')       # 설정 파일 사본을 직접 고를 때, 이 중 하나(또는 경로 항목)가 있어야 설정 파일로 본다
_BAD_CHARS = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_MAX_NAME = 60


class EnvStoreError(Exception):
    """사용자에게 그대로 보여 줄 수 있는 문구를 담은 오류"""


class EnvExists(EnvStoreError):
    """같은 이름의 저장본이 이미 있다"""


def max_keep():
    """보관할 저장본 개수 (기본 5개, 최소 1개)"""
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
        out.append({'name': fn[:-5], 'saved': _saved_time(data, path), 'count': len(data['config'])})
    out.sort(key=lambda s: (s['saved'], s['name']), reverse=True)
    return out


def persisted_config():
    """설정 파일에 저장돼 있는 설정 전체. 로그 폴더를 코드 기본값에서 바꿔 쓰는 중이면 경로 항목은 별도 파일(안정 위치)에 있으므로 합쳐서 돌려준다."""
    cfg = dict(storage._read_config())
    stable = storage._read_config_from(settings.PATH_CONFIG_FILE)
    for k in getattr(settings, '_CODE_PATHS', {}):
        if k not in cfg and k in stable:
            cfg[k] = stable[k]
    return cfg


def applied_ui():
    """지금 프로그램에 적용돼 있는 화면 설정 전체(UI_SPECS) 중 코드 기본값과 다른 값 -> {키: 저장 형식}. 기본값을 알 수 없으면 None.
    [확인]에서 '다음에도 계속 사용'을 끄고 적용한 값도 들어간다."""
    defaults = specs._UI_DEFAULTS
    if not defaults:
        return None
    out = {}
    for key, _label, kind, _tab in specs.UI_SPECS:
        try:
            val = specs._ui_get(key)
        except (KeyError, IndexError, AttributeError):
            continue
        if key in defaults and val != defaults[key]:
            out[key] = specs._ui_to_store(kind, val)
    return out


def applied_paths():
    """지금 프로그램에 적용돼 있는 경로 4개 {키: 경로}. ([경로 입력]에서 '이번 실행만'으로 적용한 경로도 들어간다)"""
    out = {}
    for k in PATH_LABELS:
        try:
            v = storage._get_path(k)
        except (KeyError, AttributeError):
            continue
        if isinstance(v, str) and v.strip():
            out[k] = v
    return out


def current_config():
    """저장본에 넣을 설정 전체 = 설정 파일의 내용 위에, 지금 적용돼 있는 화면 설정과 경로 4개를 얹은 것."""
    cfg = persisted_config()
    ui = applied_ui()
    if ui is not None:
        spec_keys = {k for k, _l, _kind, _t in specs.UI_SPECS}
        saved = {k: v for k, v in (cfg.get('_ui') or {}).items() if k not in spec_keys}      # 이 프로그램이 모르는 예전 항목은 그대로 둔다
        saved.update(ui)
        if saved:
            cfg['_ui'] = saved
        else:
            cfg.pop('_ui', None)
    cfg.update(applied_paths())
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
    같은 이름이 있고 overwrite 가 False 이면 EnvExists. 저장 뒤 보관 개수(기본 5개)를 넘으면 가장 오래된 저장본을 지운다.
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
    nui = len(cfg.get('_ui') or {})
    msg = (f"'{name}' 으로 저장했습니다. (설정 항목 {len(cfg)}개 / 화면 설정 {nui}개 / 경로 {sum(1 for k in PATH_LABELS if k in cfg)}개 포함)" if cfg
           else f"'{name}' 으로 저장했습니다. (저장된 설정이 없어 기본 상태를 보관했습니다)")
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


def _path_problem(key, p):
    """이 PC에서 쓸 수 없는 경로면 이유 문구, 쓸 수 있으면 None."""
    p = os.path.normpath(p)
    if key == 'TARGET_BASE_DIR':
        return None if os.path.isdir(p) else '폴더가 없습니다'
    if key == 'log_file':
        return None if (os.path.isfile(p) or os.path.isdir(os.path.dirname(p))) else '로그 폴더가 없습니다'
    return None if os.path.isfile(p) else '파일이 없습니다'


def take_paths_changed():
    """불러오기로 경로가 바뀌었는지 한 번만 알려 준다. (메인 화면이 차량 목록 등을 다시 읽기 위해 부른다)"""
    v = PATHS_CHANGED['v']
    PATHS_CHANGED['v'] = False
    return v


def _load_config(cfg, label):
    """cfg 로 설정 파일을 바꾸고, 경로 4개는 바로 프로그램에 적용한다. 지금 설정은 따로 보관하지 않는다. 반환: 결과 문구.
    이 PC에 없는 경로(파일·폴더)는 설정 파일에도 쓰지 않고 건너뛴다. 현재 경로를 그대로 쓴다."""
    cfg = dict(cfg)
    good, skipped = {}, []
    for k, name in PATH_LABELS.items():
        v = cfg.get(k)
        if not (isinstance(v, str) and v.strip()):
            continue
        why = _path_problem(k, v)
        if why:
            skipped.append(f"{name}: {v} ({why})")
            cfg.pop(k, None)
        else:
            good[k] = v
    try:
        _apply_config(cfg)
    except OSError as e:
        raise EnvStoreError(f"설정 파일을 바꾸지 못했습니다: {e}")
    changed = {k: v for k, v in good.items() if _norm(v) != _norm(storage._get_path(k))}
    if changed:
        try:
            storage._set_paths(changed)                        # [경로 입력]과 같은 방식으로 바로 적용 (로그 경로가 바뀌면 이력 파일도 따라간다)
            PATHS_CHANGED['v'] = True
        except OSError as e:
            raise EnvStoreError(f"경로를 적용하지 못했습니다: {e}")
    msg = f"'{label}' 환경설정을 불러왔습니다. (설정 항목 {len(cfg)}개)"
    if changed:
        msg += f"\n경로 {len(changed)}개를 바로 적용했습니다: " + ', '.join(PATH_LABELS[k] for k in changed)
    elif good:
        msg += "\n경로 4개는 지금 경로와 같아 바꾸지 않았습니다."
    if skipped:
        msg += "\n※ 이 PC에 없어 건너뛴 경로(현재 경로 유지):\n  " + "\n  ".join(skipped)
    return msg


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
