# 차량운행일지 분리 계획 - 최종 (6단계 모두 완료)

기준 코드: 분리 시작 시점의 최신 파일(4,074줄). 실행: `python main.py` / 최종: exe

## 1. 파일 구성과 호출 방향 (아래 층이 위 층을 부르지 않는다)
```
1층 settings.py            공용 설정 (모든 파일이 봄)
2층 specs.py  winutil.py  excel_io.py  pin_period.py
3층 storage.py  widgets.py
4층 engine.py  ui_log.py  ui_paths.py  ui_pin.py  ui_screen.py
5층 ui_main.py
6층 main.py                  시작점
```
순환(서로 부르기) 0건. 위 층만 아래 층을 `import` 한다. 합계 약 4,150줄(원본 4,074줄 + 파일마다 붙인 설명문).

## 2. 파일별 담당

| 파일 | 하는 일 | 줄 수 | 상태 |
|---|---|---|---|
| `settings.py` | 공용 설정·고정 데이터 | 약 298 | **완료** |
| `specs.py` | 설정 항목 표와 값 변환, 날짜 해석 (화면·엑셀 없이 쓰는 순수 코드) | 약 281 | **완료** |
| `pin_period.py` | 구간 조회 계산(구간 찾기, 일지 날짜·운행거리·목적지 읽기, 고정값 합계 검사, 처리 로그 구간 키 해석. 화면·엑셀 없음) | 약 160 | **완료** |
| `winutil.py` | 화면 공통 도우미: 창 위치·중앙 배치, 투명→나타나기, 글자 비율, 제목줄 색, 배너 | 약 543 | **완료** |
| `excel_io.py` | 엑셀(COM) 읽기/쓰기, 엑셀 실행 감지 | 약 297 | **완료** |
| `storage.py` | JSON 저장/불러오기: 경로·설정·화면 설정·고정값 내역·로그, 시작 때 저장된 경로 적용 | 약 249 | **완료** |
| `widgets.py` | 재사용 화면 부품: v 체크, 차량 선택, 파란 메뉴 버튼, 진행 막대 | 약 182 | **완료** |
| `engine.py` | 백엔드: 거리·연료 계산, 구간 처리, 운행거리 파일 읽기, 전체 실행(run), 시작 전 데이터 읽기(load_all) | 약 1048 | **완료** |
| `ui_log.py` | 처리 현황 창과 로그 수집 | 약 231 | **완료** |
| `ui_paths.py` | 경로 입력 창 | 약 129 | **완료** |
| `ui_pin.py` | 운행거리 고정값 입력 창(구간 조회로 입력·마지막 처리 조회·조회 이력 관리·이전 입력 불러오기/지우기 포함) | 약 816 | **완료** |
| `ui_screen.py` | 화면 설정 창 | 약 115 | **완료** |
| `ui_main.py` | 첫 화면(실행 설정 창) | 약 296 | **완료** |
| `main.py` | 시작점과 전체 흐름 | 약 185 | **완료** |

## 3. 파일별 함수·클래스 배치표

### settings.py — 공용 설정·고정 데이터
- 함수/클래스: `_pinned_history_file`, `_config_dir`, `dong_with_number_pattern`

### specs.py — 설정 항목 표와 값 변환, 날짜 해석 (화면·엑셀 없이 쓰는 순수 코드)
- 함수/클래스: `_valid_date`, `_setting_to_text`, `_text_to_setting`, `parse_pin_date`, `_ui_get`, `_ui_set`, `_color_to_text`, `_text_to_color`, `_ui_values`, `_ui_to_text`, `_ui_from_text`, `_ui_to_store`, `_ui_from_store`
- 상태 변수: `SETTING_SPECS`, `UI_SPECS`, `UI_INLINE`, `_COLOR_PRESETS`, `_YES_NO`, `_PX_W`, `_PX_H`, `_SETTING_DEFAULTS`, `_UI_DEFAULTS`

### pin_period.py — 구간 조회 계산
- 함수/클래스: `find_period`, `period_distance`, `period_log_dates`, `read_day_info`, `read_day_km`, `check_pins`, `split_period_key`, `last_periods_from_log`

### winutil.py — 화면 공통 도우미: 창 위치·중앙 배치, 투명→나타나기, 글자 비율, 제목줄 색, 배너
- 함수/클래스: `_primary_screen_size`, `_enable_dpi_awareness`, `_make_anchor_root`, `_xy_int`, `_geometry_pos`, `_hide_until_ready`, `_schedule_fade_in`, `_style_titlebar`, `_ensure_minimizable`, `_blur_on_background_click`, `_sfont`, `_FrozenRedraw`, `_fade_out`, `_walk_widgets`, `_fit_window_content`, `_place_on_primary`, `_title_text`, `_render_emoji_pil`, `_emoji_photo`, `_make_title_banner`, `_close_settings_ui`, `_disable_widgets`, `_restore_widgets`, `_outer_box`, `_monitor_work_area`, `_center_on_parent`
- 상태 변수: `_LAST_WIN_POS`, `_INPUT_CLASSES`, `_SETTINGS_UI`

### excel_io.py — 엑셀(COM) 읽기/쓰기, 엑셀 실행 감지
- 함수/클래스: `ExcelSession`, `_run_quiet`, `_excel_pids`, `_excel_window_pids`, `_pid_from_excel_hwnd`, `_kill_pid`, `_ensure_process_gone`, `_open_excel_names`, `_prepare_excel`
- 상태 변수: `_OWNED_EXCEL_PIDS`

### storage.py — JSON 저장/불러오기: 경로·설정·화면 설정·고정값 내역·로그, 시작 때 저장된 경로 적용
- 함수/클래스: `_migrate_legacy_config`, `_apply_saved_paths`, `_read_config`, `_write_config`, `save_log_atomic`, `_get_path`, `_set_paths`, `_save_paths`, `_clean_path`, `_init_saved_settings`, `_save_settings`, `load_pinned_history`, `merge_pinned`, `_history_entries`, `_delete_history_entries`, `_init_saved_ui`, `_save_ui`, `init_saved_state`

### widgets.py — 재사용 화면 부품: v 체크, 차량 선택, 파란 메뉴 버튼, 진행 막대
- 함수/클래스: `_CheckValue`, `_CarPicker`, `_DarkProgress`, `_InlineCheck`, `_make_color_tabs`

### engine.py — 백엔드: 거리·연료 계산, 구간 처리, 운행거리 파일 읽기, 전체 실행(run), 시작 전 데이터 읽기(load_all)
- 함수/클래스: `load_standard_distances_from_excel`, `_kw_matches`, `matches_destination`, `match_single_destination_with_key`, `_is_dong_group_key`, `is_bitjikimi_work`, `get_bitjikimi_crew_count`, `get_random_distance`, `_strip_car_no`, `extract_date_from_filename`, `get_year_from_path`, `collect_log_files`, `largest_remainder`, `parse_destination_cell`, `analyze_day`, `allocate_pool`, `split_flex_total`, `distribute_distance`, `_distribute_core`, `distribute_fuel`, `build_daily_values`, `validate_fuel`, `find_car_folder`, `period_rng`, `update_existing_logs`, `parse_mileage_data`, `run`, `load_all`
- 상태 변수: `STANDARD_DISTANCES`, `_RUN_REPORT`

### ui_log.py — 처리 현황 창과 로그 수집
- 함수/클래스: `_LogHub`, `_Tee`, `_LogWindow`, `_open_log_window`

### ui_paths.py — 경로 입력 창
- 함수/클래스: `_path_status`, `ask_paths`
- 상태 변수: `_XLSX_TYPES`, `PATH_SPECS`, `_PATH_DEFAULTS`, `_PATH_SAVE_MSG`

### ui_pin.py — 운행거리 고정값 입력 창(이전 입력 불러오기/지우기 포함)
- 함수/클래스: `_dest_wraplength`, `_pick_pinned_history`, `_manage_query_history`, `_ask_period_pins`, `ask_pinned_values`, `_ask_pinned_console`
- 상태 변수: `PIN_BACK`, `PIN_CANCEL`, `_PIN_DRAFT`

### ui_screen.py — 화면 설정 창
- 함수/클래스: `ask_screen_options`

### ui_main.py — 첫 화면(실행 설정 창)
- 함수/클래스: `ask_runtime_settings`

### main.py — 시작점과 전체 흐름
- 함수/클래스: `_print_run_summary`, `_main_impl`, `main`
- 상태 변수: `_STATUS_TEXT`

## 4. 원본과 달라진 부분 (이것뿐이다)
- 설정값을 읽는 곳은 모두 `settings.값` 으로 바뀌었다. 예: `DRY_RUN` → `settings.DRY_RUN`
- `globals()` → `vars(settings)`, `global TARGET_BASE_DIR` 선언은 없애고 `settings.TARGET_BASE_DIR = ...` 로 직접 바꾼다.
- 파일을 불러오는 순간 자동 실행되던 두 줄(예전 설정 이동, 저장된 경로 적용)은 `storage.init_saved_state()` 하나로 묶어 `main.main()` 맨 처음에서 부른다.
- `load_all`은 `engine.py`, 날짜 해석 함수는 `specs.py`에 둔다. (파일끼리 서로 부르는 것을 막기 위해)
- 설정 JSON 위치 계산은 exe 로 실행하면 exe 파일이 있는 폴더를 쓰도록 `settings._app_dir()` 로 바꿨다.
- 그 밖의 함수 내용은 한 줄도 바꾸지 않고 그대로 옮겼다.

## 5. 시험 현황 (모두 "분리 전 원본과 같은가"를 비교)
| 시험 | 내용 | 규모 |
|---|---|---|
| test_step1 | settings 값 | 85개 값 |
| test_step2 | specs / storage / excel_io | 242건 |
| test_step3 | engine (계산·실행·파일 읽기) | 201건 |
| test_step4 | winutil / widgets (가짜 창·가짜 윈도우 API) | 126건 |
| test_step5 | 화면 5개 (가짜 창 조작) | 59가지 조작, 13,000여 줄 비교 |
| test_step6 | main 전체 연결 (시작→처리→종료) | 28가지 사용 흐름, 24,000여 줄 + 출력 11만 글자 비교 |

`python run_all_tests.py 원본파일.py` 로 한 번에 돌릴 수 있다.

## 6. 남은 확인 (사용자 PC)
- 실제 창의 겉모양(색, 음영, 깜박임)과 실제 엑셀 동작은 가짜 창·가짜 엑셀로 확인할 수 없어, `python main.py` 로 한 번 실행해 보아야 한다.
- exe 는 이 환경(Windows 아님)에서 만들어 볼 수 없었다. `build_exe.bat` 로 만든 뒤 한 번 실행해 확인한다.
- 원본에서 `SUCTION_EXTRA_KM`이 두 번 정의되어 있다(292줄, 303줄). 뒤의 값이 적용되며 동작 유지를 위해 그대로 옮겼다.
