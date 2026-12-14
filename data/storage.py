# -*- coding: utf-8 -*-
"""storage.py - 저장하고 불러오기 (JSON 파일)

[역할] - 로그 JSON(처리 기록)을 안전하게 저장 (임시 파일에 쓰고 교체)
       - 경로설정 JSON : 경로, 실행 설정값('_settings'), 화면 설정('_ui'), 통합 출력 설정('_report') 저장/불러오기
       - 고정값 내역 JSON : 운행거리 고정값 이력 불러오기/합치기/지우기
       - init_saved_state() : 프로그램 시작 때 저장된 경로를 적용
[이 파일을 고치는 경우] 저장 방식이나 저장 항목, 메시지 문구를 바꿀 때.
[불러다 쓰는 파일] engine.py, 화면 파일들(ui_*.py), main.py
[이 파일이 부르는 파일] settings.py, specs.py
"""
import os
import json
import tempfile
from datetime import datetime
import settings
from specs import BTN_RENAMED, SETTING_SPECS, UI_SPECS, _SETTING_DEFAULTS, _UI_DEFAULTS, _report_clean, _setting_to_text, _text_to_setting, _ui_from_store, _ui_get, _ui_set, _ui_to_store


# ===============================================================================
# 14. 로그 저장 (원자적 저장: 임시파일에 쓰고 교체 -> 중간에 끊겨도 로그가 깨지지 않음)
# ===============================================================================
def save_log_atomic(path, data):
    d = os.path.dirname(path) or '.'
    fd, tmp = tempfile.mkstemp(dir=d, suffix='.tmp')
    try:
        with os.fdopen(fd, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)
        os.replace(tmp, path)
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def _side_file_path(name, log_file=None):
    """JSON 보조 파일을 지정/현재 처리 로그(.json)와 같은 폴더에 둔다."""
    log_path = log_file if log_file is not None else settings.FILES['log_file']
    names = {'settings': settings.PATH_CONFIG_NAME,
             'pinned': settings.PINNED_HISTORY_NAME,
             'run_date': RUN_DATE_HISTORY_NAME,
             'period_query': PERIOD_QUERY_HISTORY_NAME,
             'range_query': RANGE_QUERY_HISTORY_NAME,
             'last_run': LAST_RUN_NAME}
    return os.path.join(os.path.dirname(log_path), names[name])


def _read_config_from(path):
    if not os.path.exists(path):
        return {}
    try:
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (json.JSONDecodeError, OSError):
        return {}


def _move_sidecar(old_path, new_path, label):
    """보조 JSON을 새 로그 폴더로 옮긴다. 같은 이름이 이미 있으면 어느 쪽도 덮어쓰지 않는다."""
    old_abs, new_abs = os.path.normcase(os.path.abspath(old_path)), os.path.normcase(os.path.abspath(new_path))
    if old_abs == new_abs or not os.path.exists(old_path):
        return
    if os.path.exists(new_path):
        print(f"[안내] 새 로그 폴더에 {label}이 이미 있어 기존 파일은 그대로 둡니다: {new_path}")
        return
    try:
        os.makedirs(os.path.dirname(new_path) or '.', exist_ok=True)
        import shutil
        shutil.move(old_path, new_path)
        print(f"[안내] {label}을(를) 새 로그 폴더로 옮겼습니다: {new_path}")
    except OSError as e:
        print(f"[경고] {label}을(를) 새 로그 폴더로 옮기지 못했습니다({e}).")


def _migrate_sidecars(old_log, new_log):
    """로그 경로 변경 시 경로 설정·고정값·실행날짜 JSON 세 파일을 새 로그 폴더에 맞춘다.
    설정 파일은 다음 실행에서 경로를 찾을 수 있도록 기존 안정 위치에 남기고 새 위치에도 복사한다."""
    old_cfg, new_cfg = _side_file_path('settings', old_log), _side_file_path('settings', new_log)
    if os.path.isfile(old_cfg) and os.path.normcase(os.path.abspath(old_cfg)) != os.path.normcase(os.path.abspath(new_cfg)) and not os.path.exists(new_cfg):
        try:
            os.makedirs(os.path.dirname(new_cfg) or '.', exist_ok=True)
            import shutil
            shutil.copy2(old_cfg, new_cfg)
        except OSError as e:
            print(f"[경고] 경로 설정을 새 로그 폴더로 복사하지 못했습니다({e}).")
    _move_sidecar(_side_file_path('pinned', old_log), _side_file_path('pinned', new_log), '고정값 이력')
    _move_sidecar(_side_file_path('run_date', old_log), _side_file_path('run_date', new_log), '실행 날짜 이력')
    _move_sidecar(_side_file_path('period_query', old_log), _side_file_path('period_query', new_log), '구간 조회 이력')
    _move_sidecar(_side_file_path('range_query', old_log), _side_file_path('range_query', new_log), '기간 조회 이력')
    _move_sidecar(_side_file_path('last_run', old_log), _side_file_path('last_run', new_log), '마지막 처리 기록')


def _read_config():
    """현재 로그 폴더의 설정 파일을 먼저 읽고, 없으면 코드 기본 로그 폴더의 라우팅 설정을 읽는다.
    현재 로그 폴더의 파일을 읽었더라도 경로 항목(log_file 등)은 안정 위치의 파일에서 가져와 합쳐 돌려준다.
    (경로 항목은 안정 위치에만 저장되므로, 합치지 않으면 다른 설정을 저장할 때 경로 항목이 없는 것으로 보고 안정 위치의 파일을 지워 버린다)"""
    current = _side_file_path('settings')
    paths = [current, settings.PATH_CONFIG_FILE]
    seen = set()
    base = None
    for path in paths:
        norm = os.path.normcase(os.path.abspath(path))
        if norm in seen:
            continue
        seen.add(norm)
        data = _read_config_from(path)
        if data:
            base = data
            break
        if os.path.isfile(path):
            base = data
            break
    if base is None:
        base = {}
    stable = settings.PATH_CONFIG_FILE
    if os.path.normcase(os.path.abspath(current)) != os.path.normcase(os.path.abspath(stable)):
        routed = _read_config_from(stable)
        for k in getattr(settings, '_CODE_PATHS', {}):
            if k in routed and k not in base:
                base[k] = routed[k]
    return base


def _write_config(cfg):
    """화면/실행 설정은 현재 로그 폴더에 저장한다. 경로 라우팅은 코드의 안정 경로에도 남긴다."""
    current, stable = _side_file_path('settings'), settings.PATH_CONFIG_FILE
    path_cfg = {k: v for k, v in cfg.items() if k in settings._CODE_PATHS}
    active_cfg = dict(cfg)
    for k in settings._CODE_PATHS:
        active_cfg.pop(k, None)

    def write_remove(path, data):
        if data:
            os.makedirs(os.path.dirname(path) or '.', exist_ok=True)
            save_log_atomic(path, data)
        elif os.path.exists(path):
            os.remove(path)

    if os.path.normcase(os.path.abspath(current)) == os.path.normcase(os.path.abspath(stable)):
        write_remove(current, cfg)
    else:
        write_remove(current, active_cfg)
        write_remove(stable, path_cfg)


def _migrate_legacy_config():
    """예전 위치(프로그램 파일 옆)에 저장된 설정이 있고 새 위치에 없으면 새 위치로 옮긴다."""
    if (os.path.normcase(settings.PATH_CONFIG_FILE) != os.path.normcase(settings._LEGACY_CONFIG_FILE)
            and not os.path.exists(settings.PATH_CONFIG_FILE) and os.path.exists(settings._LEGACY_CONFIG_FILE)):
        try:
            import shutil
            shutil.move(settings._LEGACY_CONFIG_FILE, settings.PATH_CONFIG_FILE)
            print(f"[안내] 저장된 설정 파일을 로그 파일 폴더로 옮겼습니다: {settings.PATH_CONFIG_FILE}")
        except OSError as e:
            print(f"[경고] 예전 설정 파일을 옮기지 못했습니다({e}). 예전 위치의 파일은 그대로 둡니다.")


def _apply_saved_paths():
    """저장된 경로 설정이 있으면 FILES / TARGET_BASE_DIR 에 덮어쓴다."""
    if not os.path.exists(settings.PATH_CONFIG_FILE):
        return
    try:
        with open(settings.PATH_CONFIG_FILE, 'r', encoding='utf-8') as f:
            saved = json.load(f)
    except (json.JSONDecodeError, OSError) as e:
        print(f"[경고] 저장된 경로 설정을 읽지 못해 코드의 경로를 사용합니다: {e}")
        return
    old_log = settings.FILES['log_file']
    used = []
    for k, v in saved.items():
        if not (isinstance(v, str) and v.strip()):
            continue
        if k in settings.FILES:
            settings.FILES[k] = v
            used.append(k)
        elif k == 'TARGET_BASE_DIR':
            settings.TARGET_BASE_DIR = v
            used.append(k)
    if settings.FILES['log_file'] != old_log:
        _migrate_sidecars(old_log, settings.FILES['log_file'])
    if used:
        print(f"[안내] 저장된 경로 설정을 적용했습니다 ({settings.PATH_CONFIG_FILE}): {used}")


def _get_path(key):
    return settings.FILES[key] if key in settings.FILES else vars(settings)[key]


def _set_paths(new):
    old_log = settings.FILES['log_file']
    for k, v in new.items():
        if k in settings.FILES:
            settings.FILES[k] = v
        else:
            vars(settings)[k] = v
    if settings.FILES['log_file'] != old_log:
        _migrate_sidecars(old_log, settings.FILES['log_file'])


def _clean_path(text):
    """붙여넣기 하면서 따라온 따옴표/공백 제거."""
    t = str(text).strip().strip('"').strip("'").strip()
    return os.path.normpath(t) if t else ''


def _save_paths(new):
    """new 가 코드 경로와 같으면 저장된 경로를 지우고(=코드 경로로 복귀), 다르면 저장. 결과 문구 반환.
    (같은 JSON 안의 '_settings'(설정값)는 건드리지 않는다)"""
    try:
        cfg = _read_config()
        same = all(os.path.normcase(os.path.normpath(new[k])) == os.path.normcase(os.path.normpath(settings._CODE_PATHS[k]))
                   for k in settings._CODE_PATHS)
        had = any(k in cfg for k in settings._CODE_PATHS)
        for k in settings._CODE_PATHS:
            cfg.pop(k, None)
        if same:
            _write_config(cfg)
            return ("코드에 적힌 경로와 같아 저장된 경로 설정을 삭제했습니다." if had
                    else "코드에 적힌 경로와 같아 따로 저장하지 않았습니다.")
        cfg.update({k: new[k] for k in settings._CODE_PATHS})
        _write_config(cfg)
        return f"다음 실행부터 이 경로를 계속 사용합니다.\n(저장 위치: {settings.PATH_CONFIG_FILE})"
    except OSError as e:
        return f"[경고] 경로 설정을 저장하지 못했습니다(이번 실행에만 적용): {e}"


def _init_saved_settings():
    """코드에 적힌 원래 설정값을 기억해 두고, 저장된 설정값('_settings')이 있으면 그 위에 덮어쓴다."""
    g = vars(settings)
    if not _SETTING_DEFAULTS:
        _SETTING_DEFAULTS.update({name: g[name] for name, _l, _k in SETTING_SPECS})
    saved = _read_config().get('_settings')
    if not isinstance(saved, dict):
        return
    applied = {}
    for name, _label, kind in SETTING_SPECS:
        if name not in saved:
            continue
        try:
            g[name] = _text_to_setting(saved[name], kind, [])
            applied[name] = g[name]
        except (ValueError, TypeError) as e:
            print(f"[경고] 저장된 설정 '{name}' 값을 무시합니다({saved[name]!r}): {e}")
    if applied:
        print(f"[안내] 저장된 설정값을 적용했습니다 ({settings.PATH_CONFIG_FILE}): {applied}")


def _save_settings(new):
    """창에서 확정한 설정값 중 코드 기본값과 다른 것만 JSON 의 '_settings' 에 저장한다.
    모두 코드 기본값과 같으면 저장된 설정을 삭제한다. 결과 문구 반환."""
    try:
        cfg = _read_config()
        diffs = {name: _setting_to_text(new[name], kind) for name, _l, kind in SETTING_SPECS
                 if new[name] != _SETTING_DEFAULTS[name]}
        had = '_settings' in cfg
        if diffs:
            cfg['_settings'] = diffs
        else:
            cfg.pop('_settings', None)
        _write_config(cfg)
        if diffs:
            return f"설정값 {len(diffs)}개를 저장했습니다. 다음 실행에도 유지됩니다. ({settings.PATH_CONFIG_FILE})"
        return "코드 기본값과 같아 저장된 설정값을 삭제했습니다." if had else "코드 기본값과 같아 따로 저장하지 않았습니다."
    except OSError as e:
        return f"[경고] 설정값을 저장하지 못했습니다(이번 실행에만 적용): {e}"


def _init_saved_ui():
    """코드에 적힌 원래 화면 설정을 기억해 두고, 저장된 화면 설정('_ui')이 있으면 그 위에 덮어쓴다."""
    if not _UI_DEFAULTS:
        _UI_DEFAULTS.update({k: _ui_get(k) for k, _l, _kind, _t in UI_SPECS})
    saved = _read_config().get('_ui')
    if not isinstance(saved, dict):
        return
    for _k in list(saved):                                     # 단추 이름을 바꾼 것(주유기록 -> 주유 기록 등): 예전 이름으로 저장한 색을 새 이름으로 옮겨 읽는다
        for _old, _new in BTN_RENAMED.items():
            for _pre in ('BTN_BG:', 'BTN_FG:'):
                if _k == _pre + _old and _pre + _new not in saved:
                    saved[_pre + _new] = saved.pop(_k)
    applied = {}
    for key, _label, kind, _tab in UI_SPECS:
        if key in saved:
            try:
                val = _ui_from_store(kind, saved[key])
                _ui_set(key, val)
                applied[key] = val
            except (ValueError, TypeError, KeyError) as e:
                print(f"[경고] 저장된 화면 설정 '{key}' 값을 무시합니다({saved[key]!r}): {e}")
    if applied:
        print(f"[안내] 저장된 화면 설정 {len(applied)}개를 적용했습니다 ({settings.PATH_CONFIG_FILE})")


def _save_ui(new):
    """코드 기본값과 다른 화면 설정만 '_ui' 에 저장한다. 모두 같으면 저장분을 삭제한다. 결과 문구 반환."""
    try:
        cfg = _read_config()
        kinds = {k: kind for k, _l, kind, _t in UI_SPECS}
        diffs = {k: _ui_to_store(kinds[k], v) for k, v in new.items() if v != _UI_DEFAULTS.get(k)}
        had = '_ui' in cfg
        if diffs:
            cfg['_ui'] = diffs
        else:
            cfg.pop('_ui', None)
        _write_config(cfg)
        if diffs:
            return f"화면 설정 {len(diffs)}개를 저장했습니다. 다음 실행에도 유지됩니다. ({settings.PATH_CONFIG_FILE})"
        return "코드 기본값과 같아 저장된 화면 설정을 삭제했습니다." if had else "코드 기본값과 같아 따로 저장하지 않았습니다."
    except OSError as e:
        return f"[경고] 화면 설정을 저장하지 못했습니다(이번 실행에만 적용): {e}"


REPORT_LEGACY_NAME = '차량운행일지_설정.json'      # 통합 출력을 따로 쓰던 때의 설정 파일 이름 (프로그램 폴더). 앱 설정 파일에 '_report' 가 아직 없을 때만 한 번 참고한다


def _load_report():
    """앱 설정 파일의 '_report' 구역(통합 출력 창에서 마지막으로 저장한 설정)을 검사해서 돌려준다. 없거나 모양이 틀린 항목은 빠진다.
    '_report' 가 아직 없고 예전 단독 프로그램의 설정 파일(차량운행일지_설정.json)이 프로그램 폴더에 있으면 그 값을 시작값으로 쓴다. (파일은 지우지 않음)"""
    raw = _read_config().get('_report')
    if raw is None:
        old = os.path.join(settings._app_dir(), REPORT_LEGACY_NAME)
        raw = _read_config_from(old) if os.path.isfile(old) else None
        if not raw:
            return {}
    clean, bad = _report_clean(raw)
    for key, why in bad:
        print(f"[경고] 통합 출력 저장값 '{key}' 은(는) 무시합니다: {why}")
    return clean


def _save_report(snap):
    """통합 출력 창의 설정을 앱 설정 파일의 '_report' 구역에 저장한다. (다른 구역은 그대로 둔다) 결과 문구 반환."""
    try:
        cfg = _read_config()
        clean, _bad = _report_clean(snap)
        cfg['_report'] = clean
        _write_config(cfg)
        return f"통합 출력 설정을 저장했습니다. ({settings.PATH_CONFIG_FILE})"
    except OSError as e:
        return f"[경고] 통합 출력 설정을 저장하지 못했습니다(이번 실행에만 적용): {e}"


def load_pinned_history():
    if os.path.exists(_side_file_path('pinned')):
        try:
            with open(_side_file_path('pinned'), 'r', encoding='utf-8') as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            pass
    return {}


def merge_pinned(dst, src):
    for car, dd in src.items():
        dst.setdefault(car, {}).update(dd)
    return dst


def _history_entries(hist):
    """고정값 내역 {차량: {날짜: km}} -> [(차량, 날짜, km), ...]  (차량 순, 같은 차량은 최근 날짜가 위로)"""
    out = []
    for car in sorted(hist):
        dd = hist.get(car) or {}
        for d in sorted(dd, reverse=True):
            out.append((str(car), str(d), dd[d]))
    return out


def _delete_history_entries(entries):
    """고정값 내역 파일에서 (차량, 날짜, km) 항목들을 지운다. 지운 개수를 반환. 파일을 못 쓰면 OSError."""
    hist = load_pinned_history()
    n = 0
    for car, d, _km in entries:
        if d in (hist.get(car) or {}):
            del hist[car][d]
            n += 1
        if car in hist and not hist[car]:
            del hist[car]
    save_log_atomic(_side_file_path('pinned'), hist)
    return n


RUN_DATE_HISTORY_NAME = '차량운행일지_실행날짜.json'      # "실행구간 날짜 설정"에 넣어 실행한 날짜의 이력 (고정값 이력과 같은 폴더)
PERIOD_QUERY_HISTORY_NAME = '차량운행일지_구간조회.json'
RANGE_QUERY_HISTORY_NAME = '차량운행일지_기간조회.json'
LAST_RUN_NAME = '차량운행일지_마지막처리.json'


def _run_date_history_file():
    """실행 날짜 이력 파일 경로 (로그 파일과 같은 폴더). 경로를 바꿔도 항상 현재 log_file 기준."""
    return _side_file_path('run_date')


def load_run_date_history():
    """{차량: {날짜: 마지막으로 실행한 시각}}  (파일이 없거나 깨졌으면 빈 dict)"""
    p = _run_date_history_file()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8') as f:
                hist = json.load(f)
            if isinstance(hist, dict):
                return {str(c): dict(dd) for c, dd in hist.items() if isinstance(dd, dict)}
        except (json.JSONDecodeError, OSError, ValueError, TypeError):
            pass
    return {}


def remember_run_date(car, date, when=None):
    """차량(car)에서 실행구간 날짜(date)로 실행한 사실을 이력에 남긴다. 같은 날짜를 다시 실행하면 실행 시각만 새로 고친다.
    파일을 못 쓰면 OSError. 갱신된 이력을 반환."""
    hist = load_run_date_history()
    hist.setdefault(str(car), {})[str(date)] = when or datetime.now().strftime('%Y-%m-%d %H:%M')
    save_log_atomic(_run_date_history_file(), hist)
    return hist


def _run_date_entries(hist):
    """실행 날짜 이력 -> [(차량, 날짜, 마지막 실행 시각), ...]  (가장 최근에 실행한 것이 위로)"""
    out = [(str(c), str(d), str(w)) for c, dd in hist.items() for d, w in dd.items()]
    out.sort(key=lambda e: (e[2], e[1], e[0]), reverse=True)
    return out


def _delete_run_date_entries(entries):
    """실행 날짜 이력에서 (차량, 날짜, 시각) 항목들을 지운다. 지운 개수를 반환. 파일을 못 쓰면 OSError."""
    hist = load_run_date_history()
    n = 0
    for car, d, _w in entries:
        if d in (hist.get(car) or {}):
            del hist[car][d]
            n += 1
        if car in hist and not hist[car]:
            del hist[car]
    save_log_atomic(_run_date_history_file(), hist)
    return n


def _period_query_file(): return _side_file_path('period_query')
def load_period_query_history():
    p = _period_query_file()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8') as f: hist = json.load(f)
            if isinstance(hist, dict):
                return {str(c): {str(d): dict(v) for d, v in dd.items() if isinstance(v, dict)} for c, dd in hist.items() if isinstance(dd, dict)}
        except (json.JSONDecodeError, OSError, ValueError, TypeError): pass
    return {}
def remember_period_query(car, date, start, end, when=None):
    hist = load_period_query_history()
    hist.setdefault(str(car), {})[str(date)] = {'start': str(start), 'end': str(end), 'when': when or datetime.now().strftime('%Y-%m-%d %H:%M')}
    save_log_atomic(_period_query_file(), hist); return hist
def _period_query_entries(hist):
    out = [(str(c), str(d), str(v.get('start', '')), str(v.get('end', '')), str(v.get('when', ''))) for c, dd in hist.items() for d, v in dd.items()]
    out.sort(key=lambda e: (e[4], e[1], e[0]), reverse=True); return out
def _delete_period_query_entries(entries):
    hist = load_period_query_history(); n = 0
    for e in entries:
        car, d = e[0], e[1]
        if d in (hist.get(car) or {}): del hist[car][d]; n += 1
        if car in hist and not hist[car]: del hist[car]
    save_log_atomic(_period_query_file(), hist); return n
def _range_query_file(): return _side_file_path('range_query')
def load_range_query_history():
    """{차량: {'시작~마지막': {'start','end','when'}}}  (파일이 없거나 깨졌으면 빈 dict)"""
    p = _range_query_file()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8') as f: hist = json.load(f)
            if isinstance(hist, dict):
                return {str(c): {str(k): dict(v) for k, v in dd.items() if isinstance(v, dict) and v.get('start') and v.get('end')} for c, dd in hist.items() if isinstance(dd, dict)}
        except (json.JSONDecodeError, OSError, ValueError, TypeError): pass
    return {}
def remember_range_query(car, start, end, when=None):
    """차량(car)의 기간(start ~ end) 조회를 남긴다. 같은 차량·기간을 다시 조회하면 시각만 새로 고친다. 파일을 못 쓰면 OSError."""
    hist = load_range_query_history()
    hist.setdefault(str(car), {})[f"{start}~{end}"] = {'start': str(start), 'end': str(end), 'when': when or datetime.now().strftime('%Y-%m-%d %H:%M')}
    save_log_atomic(_range_query_file(), hist); return hist
def _range_query_entries(hist):
    """기간 조회 이력 -> [(차량, 시작, 마지막, 조회 시각), ...]  (가장 최근에 조회한 것이 위로)"""
    out = [(str(c), str(v['start']), str(v['end']), str(v.get('when', ''))) for c, dd in hist.items() for v in dd.values()]
    out.sort(key=lambda e: (e[3], e[1], e[0]), reverse=True); return out
def _delete_range_query_entries(entries):
    hist = load_range_query_history(); n = 0
    for e in entries:
        car, k = e[0], f"{e[1]}~{e[2]}"
        if k in (hist.get(car) or {}): del hist[car][k]; n += 1
        if car in hist and not hist[car]: del hist[car]
    save_log_atomic(_range_query_file(), hist); return n
def _last_run_file(): return _side_file_path('last_run')
def save_last_run(items, when=None, pins=None):
    """마지막 실행에서 처리한 (차량, 시작일, 끝일) 목록과, 그 실행에서 적용한 고정값 pins({차량: {날짜: km}})를 함께 저장한다. 고정값 없이 실행했으면 pins 는 비어 있다."""
    data = {'when': when or datetime.now().strftime('%Y-%m-%d %H:%M'), 'items': [{'car': str(c), 'start': str(s), 'end': str(e)} for c, s, e in sorted(set(items))],
            'pins': {str(c): {str(d): int(v) for d, v in dd.items()} for c, dd in (pins or {}).items() if dd}}
    save_log_atomic(_last_run_file(), data); return data
def load_last_run():
    p = _last_run_file()
    if not os.path.exists(p): return None
    try:
        with open(p, 'r', encoding='utf-8') as f: data = json.load(f)
        items = sorted({(str(i['car']), str(i['start']), str(i['end'])) for i in data.get('items', []) if isinstance(i, dict) and i.get('car') and i.get('start') and i.get('end')})
        pins = {}
        for c, dd in (data.get('pins') or {}).items():
            if isinstance(dd, dict):
                for d, v in dd.items():
                    try:
                        pins.setdefault(str(c), {})[str(d)] = int(v)
                    except (TypeError, ValueError):
                        pass
        return {'when': str(data.get('when', '')), 'items': items, 'pins': pins} if items else None
    except (json.JSONDecodeError, OSError, ValueError, TypeError, AttributeError): return None


def init_saved_state():
    """프로그램을 시작할 때 맨 처음 한 번 부른다.  (main.py 가 화면을 만들기 전에 실행)
    1) 예전 위치에 저장된 설정 파일이 있으면 새 위치로 옮기고
    2) 저장해 둔 경로가 있으면 settings.FILES / settings.TARGET_BASE_DIR 에 적용한다.
    ※ 원래 한 파일이던 시절에는 파일을 불러오는 순간 자동으로 실행되던 두 줄이다. 파일을 나눈 뒤에는 자동 실행되지 않으므로 직접 불러야 한다."""
    _migrate_legacy_config()
    _apply_saved_paths()
