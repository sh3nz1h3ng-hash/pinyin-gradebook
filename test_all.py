import io
import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
from contextlib import chdir
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import patch

import openpyxl

import register


def run_checks():
    errors = []
    passed = 0

    def check(desc, condition):
        nonlocal passed
        if condition:
            passed += 1
            print(f"  [OK] {desc}")
        else:
            print(f"  [FAIL] {desc}")
            errors.append(desc)

    def cleanup_test_file(file_path):
        for path in (file_path, file_path + '.register.json'):
            if os.path.exists(path):
                os.unlink(path)

    def cli_command(file_path, unbuffered=False):
        return [sys.executable, *(['-u'] if unbuffered else []), '-B', register.__file__, file_path]

    demo = Path(register._demo())
    original = demo.read_bytes()
    check('demo contains the sample roster', openpyxl.load_workbook(demo).active['A4'].value == '蓝宝石')
    try:
        register._demo()
    except FileExistsError:
        check('demo never overwrites a workbook', demo.read_bytes() == original)
    else:
        raise AssertionError('demo was overwritten')
    demo.unlink()
    progress = Path('demo.xlsx.register.json')
    progress.write_text('{}', encoding='utf8')
    try:
        register._demo()
    except FileExistsError:
        check('demo preserves existing progress', not demo.exists() and progress.read_bytes() == b'{}')
    else:
        raise AssertionError('ignored existing progress')
    progress.unlink()
    workbook = openpyxl.Workbook()
    workbook.create_sheet('_meta')['A1'] = '保留数据'
    workbook.save('custom.xlsx')
    workbook.close()
    for name in ('custom.xlsx', 'other.xlsm'):
        try:
            register.load_workbook_safe(name)
        except ValueError:
            check('reserved sheet and unsupported type are rejected: ' + name, True)
        else:
            raise AssertionError(name)

    print("=" * 60)
    print("COMPREHENSIVE TEST SUITE")
    print("=" * 60)

    # 1. New table (only student names, no existing headers)
    print("\n--- 1. New table ---")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '示例表'
    ws.cell(1, 1).value = '姓名'
    border = register.Border(
        left=register.Side(style='thin'), right=register.Side(style='thin'),
        top=register.Side(style='thin'), bottom=register.Side(style='thin'))
    ws.cell(1, 1).alignment = register.Alignment('center', 'center')
    ws.cell(1, 1).border = border

    test_students = ['布丁熊', '棉花糖', '蓝宝石', '太阳花', '黄豆芽']
    for i, name in enumerate(test_students):
        row = i + 2
        ws.cell(row, 1).value = name
        ws.cell(row, 1).border = border
        ws.cell(row, 1).alignment = register.Alignment('center', 'center')

    style = register.get_column_style(ws)
    check("font is bold", style['font'].bold is True)
    check("font size is 11", style['font'].size == 11)
    check("fill is solid", style['fill'].fill_type == 'solid')
    check("fill fgColor theme=0", style['fill'].fgColor.theme == 0)
    check("fill fgColor tint=-0.25", style['fill'].fgColor.tint == -0.25)
    check("fill bgColor indexed=64", style['fill'].bgColor.indexed == 64)

    col = register.create_homework_column(ws, '练习纸')
    check("column at pos 2", col == 2)
    check("header value", ws.cell(1, 2).value == '练习纸')
    check("header has fill", ws.cell(1, 2).fill.fill_type == 'solid')
    check("data cell alignment center", ws.cell(2, 2).alignment.horizontal == 'center')
    check("data cell has border", ws.cell(2, 2).border.left.style == 'thin')

    names, initials = register.load_students(ws)
    check("5 students loaded", len(names) == 5)
    check("first is 布丁熊", names[0] == '布丁熊')

    # 2. Score parsing
    print("\n--- 2. Score parsing ---")

    def parse_score(cmd):
        return register.parse_entry(cmd)[:2]

    check("lbs -> 1", parse_score('lbs') == ('lbs', 1))
    check("lbs80 -> 80", parse_score('lbs80') == ('lbs', 80))
    for invalid in ('lbs80.5', 'lbs151', 'lbs999', 'lbs-1'):
        try:
            parse_score(invalid)
        except ValueError:
            rejected = True
        else:
            rejected = False
        check('invalid integer score is rejected: ' + invalid, rejected)
    check("shr100 -> 100", parse_score('shr100') == ('shr', 100))
    check("bdx128 -> 128", parse_score('bdx128') == ('bdx', 128))
    check("exit untouched", parse_score('exit') == ('exit', 1))
    check("status untouched", parse_score('status') == ('status', 1))

    # 3. Student matching
    print("\n--- 3. Student matching ---")

    check("bdx matches 布丁熊", 0 in register._match_students(initials, 'bdx'))
    check("tyh matches 太阳花", 3 in register._match_students(initials, 'tyh'))
    check("lbs matches 蓝宝石", 2 in register._match_students(initials, 'lbs'))
    check("xxx matches nobody", len(register._match_students(initials, 'xxx')) == 0)

    # 4. Score writing and exit summary
    print("\n--- 4. Score writing and exit summary ---")

    scores_map = {0: 95, 1: 130, 2: 128, 3: 85}  # 黄豆芽(4) left empty
    for idx, score in scores_map.items():
        ws.cell(idx + 2, 2).value = score

    check("布丁熊=95", ws.cell(2, 2).value == 95)
    check("棉花糖=130", ws.cell(3, 2).value == 130)
    check("黄豆芽=None", ws.cell(6, 2).value is None)

    entries = []
    missing = 0
    for i in range(len(names)):
        val = ws.cell(i + 2, 2).value
        if val:
            try:
                entries.append((names[i], float(val)))
            except (ValueError, TypeError):
                entries.append((names[i], 1))
        else:
            missing += 1

    scores = [s for _, s in entries]
    check("4 scores", len(scores) == 4)
    check("1 missing", missing == 1)
    check("is_exam True", any(s != 1 for s in scores))

    avg = sum(scores) / len(scores)
    max_score = max(scores)
    excellent = sum(1 for s in scores if s >= 128)
    top_names = [n for n, s in entries if s == max_score]

    check(f"avg={avg:.1f}", abs(avg - 109.5) < 0.01)
    check("max=130 棉花糖", max_score == 130 and '棉花糖' in top_names)
    check("excellent(>=128)=2", excellent == 2)

    # 5. Undo mechanism
    print("\n--- 5. Undo ---")

    history = []
    old_val = ws.cell(3, 2).value
    history.append((3, 2, old_val))
    ws.cell(3, 2).value = None
    check("undo clears cell", ws.cell(3, 2).value is None)
    r, c, ov = history[0]
    ws.cell(r, c).value = ov
    check("redo restores 130", ws.cell(3, 2).value == 130)

    # 6. Safe save
    print("\n--- 6. Safe save ---")

    tmp = os.path.abspath('_test_output.xlsx')
    register.safe_save(wb, tmp)
    check("file exists", os.path.exists(tmp))

    wb2 = openpyxl.load_workbook(tmp)
    ws2 = wb2['示例表']
    check("save: header ok", ws2.cell(1, 2).value == '练习纸')
    check("save: score preserved", ws2.cell(2, 2).value == 95)
    check("save: empty preserved", ws2.cell(6, 2).value is None)
    check("save: fill preserved", ws2.cell(1, 2).fill.fill_type == 'solid')
    wb2.close()
    cleanup_test_file(tmp)

    # 7. Edge cases
    print("\n--- 7. Edge cases ---")

    ws_e = wb.create_sheet('Empty')
    ws_e.cell(1, 1).value = '姓名'
    n, i = register.load_students(ws_e)
    check("empty sheet: 0 students", len(n) == 0)

    ws_g = wb.create_sheet('Gaps')
    ws_g.cell(1, 1).value = '姓名'
    ws_g.cell(2, 1).value = '学生A'
    ws_g.cell(3, 1).value = None
    ws_g.cell(4, 1).value = '学生B'
    ws_g.cell(5, 1).value = '   '
    n, i = register.load_students(ws_g)
    check("gaps: 2 students", len(n) == 2)

    n, i, rows = register.load_students_with_rows(ws_g)
    check("gaps: real rows tracked", rows == [2, 4])
    col_g = register.create_homework_column(ws_g, '作业')
    li_idx = register._match_students(i, 'xsb')[0]
    ws_g.cell(rows[li_idx], col_g).value = 1
    check("gaps: write real row", ws_g.cell(4, col_g).value == 1)
    check("gaps: blank row untouched", ws_g.cell(3, col_g).value is None)

    check("0 score is a record", register._has_record_value(0))

    wb_meta = openpyxl.Workbook()
    ws_meta = wb_meta.active
    ws_meta.title = '示例表'
    ws_meta.cell(1, 1).value = '姓名'
    ws_meta.cell(2, 1).value = '张三'
    register._set_sheet_kind(wb_meta, '示例表', register.SHEET_KIND_HOMEWORK, '2020/2/1', 2)
    loaded_sheets = []
    for s in wb_meta.sheetnames:
        ws = wb_meta[s]
        if s == register.META_SHEET or ws.sheet_state != 'visible':
            continue
        names_m, initials_m, rows_m = register.load_students_with_rows(ws)
        if names_m:
            loaded_sheets.append(s)
    check("meta sheet skipped", loaded_sheets == ['示例表'])
    check("sheet kind saved", register._get_sheet_kind(wb_meta, '示例表') == register.SHEET_KIND_HOMEWORK)
    register._write_meta(wb_meta, '示例表', 2, '2020/2/1', '2:1')
    register._clear_meta(wb_meta, '示例表', 2)
    meta_ws = wb_meta[register.META_SHEET]
    done_rows = [
        row for row in range(2, meta_ws.max_row + 1)
        if meta_ws.cell(row, 1).value == '示例表'
        and meta_ws.cell(row, 2).value == 2
        and meta_ws.cell(row, register.META_PENDING_STATUS_COL).value == 'done'
    ]
    check("pending meta retained as done", len(done_rows) == 1)
    tmp_meta = os.path.abspath('_test_meta.xlsx')
    register.safe_save(wb_meta, tmp_meta)
    wb_meta_reopen = openpyxl.load_workbook(tmp_meta)
    check("pending meta cleared before save", register._read_meta(wb_meta_reopen) == [])
    check("kind meta persisted", register._get_sheet_kind(wb_meta_reopen, '示例表') == register.SHEET_KIND_HOMEWORK)
    wb_meta_reopen.close()
    cleanup_test_file(tmp_meta)

    wb_latest = openpyxl.Workbook()
    ws_old = wb_latest.active
    ws_old.title = 'Old'
    ws_old.cell(1, 1).value = '姓名'
    ws_old.cell(2, 1).value = '张三'
    ws_new = wb_latest.create_sheet('New')
    ws_new.cell(1, 1).value = '姓名'
    ws_new.cell(2, 1).value = '张三'
    register._set_sheet_kind(wb_latest, 'Old', register.SHEET_KIND_HOMEWORK, '旧', 2)
    register._set_sheet_kind(wb_latest, 'New', register.SHEET_KIND_HOMEWORK, '新', 2)
    meta = wb_latest[register.META_SHEET]
    for row in range(2, meta.max_row + 1):
        if meta.cell(row, register.META_KIND_SHEET_COL).value == 'Old':
            meta.cell(row, register.META_KIND_TIME_COL).value = '2020-02-01 08:00'
        elif meta.cell(row, register.META_KIND_SHEET_COL).value == 'New':
            meta.cell(row, register.META_KIND_TIME_COL).value = '2020-02-02 08:00'
    sheets_info = []
    for s in wb_latest.sheetnames:
        if s == register.META_SHEET:
            continue
        names_l, initials_l, rows_l = register.load_students_with_rows(wb_latest[s])
        sheets_info.append((s, wb_latest[s], names_l, initials_l, rows_l))
    chosen = register._select_first_sheet(
        wb_latest, sheets_info, 'zs', 'zs', register.SHEET_KIND_HOMEWORK
    )
    check("latest meta sheet chosen", sheets_info[chosen][0] == 'New')

    wb_names = openpyxl.Workbook()
    ws_names = wb_names.active
    ws_names.title = 'OldHW'
    ws_names.cell(1, 1).value = '姓名'
    ws_names.cell(2, 1).value = '张三'
    for col, value in enumerate(['听写', '默写', '听写', '背诵'], start=2):
        ws_names.cell(1, col).value = value
        ws_names.cell(2, col).value = 1
    ws_names_new = wb_names.create_sheet('NewHW')
    ws_names_new.cell(1, 1).value = '姓名'
    ws_names_new.cell(2, 1).value = '张三'
    for col, value in enumerate(['默写', '听写', '预习'], start=2):
        ws_names_new.cell(1, col).value = value
        ws_names_new.cell(2, col).value = 1
    register._set_sheet_kind(wb_names, 'OldHW', register.SHEET_KIND_HOMEWORK, '背诵', 5)
    register._set_sheet_kind(wb_names, 'NewHW', register.SHEET_KIND_HOMEWORK, '预习', 4)
    meta = wb_names[register.META_SHEET]
    for row in range(2, meta.max_row + 1):
        if meta.cell(row, register.META_KIND_SHEET_COL).value == 'OldHW':
            meta.cell(row, register.META_KIND_TIME_COL).value = '2020-02-01 08:00'
        elif meta.cell(row, register.META_KIND_SHEET_COL).value == 'NewHW':
            meta.cell(row, register.META_KIND_TIME_COL).value = '2020-02-02 08:00'
    sheets_info = []
    for s in wb_names.sheetnames:
        if s == register.META_SHEET:
            continue
        names_n, initials_n, rows_n = register.load_students_with_rows(wb_names[s])
        sheets_info.append((s, wb_names[s], names_n, initials_n, rows_n))
    check("homework suggestions use meta latest third", register.get_homework_name_suggestions(wb_names, sheets_info) == ['听写', '默写', '预习'])

    wb_names_no_meta = openpyxl.Workbook()
    ws_no_meta = wb_names_no_meta.active
    ws_no_meta.title = 'HW'
    ws_no_meta.cell(1, 1).value = '姓名'
    ws_no_meta.cell(2, 1).value = '张三'
    for col, value in enumerate(['听写', '默写', '听写', '背诵', '默写', '预习', '背诵'], start=2):
        ws_no_meta.cell(1, col).value = value
        ws_no_meta.cell(2, col).value = 1
    sheets_info = []
    names_nm, initials_nm, rows_nm = register.load_students_with_rows(ws_no_meta)
    sheets_info.append(('HW', ws_no_meta, names_nm, initials_nm, rows_nm))
    check("homework suggestions no meta use frequency third", register.get_homework_name_suggestions(wb_names_no_meta, sheets_info) == ['听写', '默写', '背诵'])

    wb_empty_header = openpyxl.Workbook()
    ws_empty_header = wb_empty_header.active
    ws_empty_header.title = 'HW'
    ws_empty_header.cell(1, 1).value = '姓名'
    ws_empty_header.cell(2, 1).value = '张三'
    ws_empty_header.cell(1, 2).value = '空置列'
    for col, value in enumerate(['听写', '默写', '听写'], start=3):
        ws_empty_header.cell(1, col).value = value
        ws_empty_header.cell(2, col).value = 1
    names_eh, initials_eh, rows_eh = register.load_students_with_rows(ws_empty_header)
    sheets_info = [('HW', ws_empty_header, names_eh, initials_eh, rows_eh)]
    check("homework suggestions ignore empty headers", '空置列' not in register.get_homework_name_suggestions(wb_empty_header, sheets_info))

    wb_no_exam = openpyxl.Workbook()
    ws_hw = wb_no_exam.active
    ws_hw.title = 'HW'
    ws_hw.cell(1, 1).value = '姓名'
    ws_hw.cell(2, 1).value = '张三'
    ws_hw.cell(1, 2).value = '旧作业'
    ws_hw.cell(2, 2).value = 1
    register._set_sheet_kind(wb_no_exam, 'HW', register.SHEET_KIND_HOMEWORK, '旧作业', 2)
    sheets_info = []
    for s in wb_no_exam.sheetnames:
        if s == register.META_SHEET:
            continue
        names_x, initials_x, rows_x = register.load_students_with_rows(wb_no_exam[s])
        sheets_info.append((s, wb_no_exam[s], names_x, initials_x, rows_x))
    chosen = register._select_first_sheet(
        wb_no_exam, sheets_info, 'zs', 'zs80', register.SHEET_KIND_EXAM
    )
    check("no exam sheet does not fallback to homework", chosen is None)

    check("parse homework entry", register.parse_entry('zs') == ('zs', 1, register.SHEET_KIND_HOMEWORK))
    check("parse exam entry", register.parse_entry('zs80') == ('zs', 80, register.SHEET_KIND_EXAM))
    check("parse one-point score as exam", register.parse_entry('zs1') == ('zs', 1, register.SHEET_KIND_EXAM))

    tmp_resume = os.path.abspath('_test_resume_kind.xlsx')
    wb_resume = openpyxl.Workbook()
    ws_resume = wb_resume.active
    ws_resume.title = '示例表'
    ws_resume.cell(1, 1).value = '姓名'
    ws_resume.cell(2, 1).value = '张三'
    ws_resume.cell(1, 2).value = '作业'
    ws_resume.cell(2, 2).value = 1
    register._set_sheet_kind(wb_resume, '示例表', register.SHEET_KIND_HOMEWORK, '作业', 2)
    register._write_meta(wb_resume, '示例表', 2, '作业', register._calc_digest(ws_resume, 2))
    register.safe_save(wb_resume, tmp_resume)
    p = __import__('subprocess').run(
        cli_command(tmp_resume),
        input='xxx80\nsave\n\n',
        text=True,
        encoding='utf-8',
        capture_output=True,
        timeout=20,
    )
    check("resume subprocess exits successfully", p.returncode == 0)
    wb_resume_reopen = openpyxl.load_workbook(tmp_resume)
    check("bad score input does not change kind", register._get_sheet_kind(wb_resume_reopen, '示例表') == register.SHEET_KIND_HOMEWORK)
    wb_resume_reopen.close()
    cleanup_test_file(tmp_resume)

    tmp_mismatch = os.path.abspath('_test_mismatch_confirm.xlsx')
    wb_mismatch = openpyxl.Workbook()
    ws_mismatch = wb_mismatch.active
    ws_mismatch.title = '示例表'
    ws_mismatch.cell(1, 1).value = '姓名'
    ws_mismatch.cell(2, 1).value = '张三'
    ws_mismatch.cell(3, 1).value = '李四'
    register.safe_save(wb_mismatch, tmp_mismatch)
    p = __import__('subprocess').run(
        cli_command(tmp_mismatch),
        input='作业\nzs\nls80\ny\nsave\n\n',
        text=True,
        encoding='utf-8',
        capture_output=True,
        timeout=20,
    )
    check("mismatch subprocess exits successfully", p.returncode == 0)
    wb_mismatch_reopen = openpyxl.load_workbook(tmp_mismatch)
    ws_mismatch_reopen = wb_mismatch_reopen['示例表']
    check("mismatch confirmed writes typed number", ws_mismatch_reopen.cell(3, 2).value == 80)
    check("mismatch keeps original column kind", register._get_sheet_kind(wb_mismatch_reopen, '示例表') == register.SHEET_KIND_HOMEWORK)
    check("mismatch homework summary stays homework", '平均分' not in p.stdout)
    wb_mismatch_reopen.close()
    cleanup_test_file(tmp_mismatch)

    tmp_quick_name = os.path.abspath('_test_quick_name.xlsx')
    wb_quick = openpyxl.Workbook()
    ws_quick = wb_quick.active
    ws_quick.title = '示例表'
    ws_quick.cell(1, 1).value = '姓名'
    ws_quick.cell(2, 1).value = '张三'
    for col, value in enumerate(['听写', '默写', '听写'], start=2):
        ws_quick.cell(1, col).value = value
        ws_quick.cell(2, col).value = 1
    register._set_sheet_kind(wb_quick, '示例表', register.SHEET_KIND_HOMEWORK, '听写', 4)
    register.safe_save(wb_quick, tmp_quick_name)
    p = __import__('subprocess').run(
        cli_command(tmp_quick_name),
        input='1\nzs\nsave\n\n',
        text=True,
        encoding='utf-8',
        capture_output=True,
        timeout=20,
    )
    check("quick name subprocess exits successfully", p.returncode == 0)
    wb_quick_reopen = openpyxl.load_workbook(tmp_quick_name)
    ws_quick_reopen = wb_quick_reopen['示例表']
    check("quick name option creates selected header", ws_quick_reopen.cell(1, 5).value == '听写')
    wb_quick_reopen.close()
    cleanup_test_file(tmp_quick_name)

    # 8. Highest score tie
    print("\n--- 8. Highest score tie ---")

    tie = [('A', 130), ('B', 85), ('C', 130), ('D', 100)]
    tie_scores = [s for _, s in tie]
    tie_max = max(tie_scores)
    tie_top = [n for n, s in tie if s == tie_max]
    check("tie: max=130, 2 ppl", tie_max == 130 and len(tie_top) == 2)
    check("tie: A and C", set(tie_top) == {'A', 'C'})

    wb.close()

    def run_cli(desc, file_path, commands):
        result = subprocess.run(
            cli_command(file_path),
            input=commands, text=True, encoding='utf-8',
            capture_output=True, timeout=20,
        )
        check(f"{desc}: subprocess exits successfully", result.returncode == 0)
        if result.returncode:
            print(result.stdout)
            print(result.stderr)
        return result


    print("\n--- 9. Resume tasks from previous days ---")

    for days_ago in (1, 7):
        tmp_case = os.path.abspath(f'_test_resume_{days_ago}_days.xlsx')
        wb_case = openpyxl.Workbook()
        try:
            ws_case = wb_case.active
            ws_case.title = '示例表'
            for row, name in enumerate(['姓名', '张三', '李四'], 1):
                ws_case.cell(row, 1).value = name
            register.safe_save(wb_case, tmp_case)
            wb_case.close()
            run_cli(f"stop before {days_ago}-day resume", tmp_case, '跨日作业\nzs\nstop\n\n')
            wb_case = openpyxl.load_workbook(tmp_case)
            pending = register._read_meta(wb_case)
            check(f"{days_ago}-day resume: stop creates pending task", len(pending) == 1)
            meta = wb_case[register.META_SHEET]
            for row in range(2, meta.max_row + 1):
                if meta.cell(row, register.META_PENDING_STATUS_COL).value == 'pending':
                    meta.cell(row, 4).value = (datetime.now() - timedelta(days=days_ago)).strftime('%Y-%m-%d %H:%M')
            register.safe_save(wb_case, tmp_case)
            wb_case.close()
            p = run_cli(f"{days_ago}-day resume", tmp_case, 'ls\nsave\n\n')
            wb_case = openpyxl.load_workbook(tmp_case)
            ws_case = wb_case['示例表']
            check(f"{days_ago}-day resume: original task resumed automatically", '回车继续' not in p.stdout and '登记名称' not in p.stdout)
            check(f"{days_ago}-day resume: no extra column", ws_case.max_column == 2)
            check(f"{days_ago}-day resume: both records retained", ws_case.cell(2, 2).value == 1 and ws_case.cell(3, 2).value == 1)
            check(f"{days_ago}-day resume: save completes task", register._read_meta(wb_case) == [])
        finally:
            wb_case.close()
            cleanup_test_file(tmp_case)

    print("\n--- 10. Resume one-point exam ---")

    for mode, commands in [('score', 'ls95\nsave\n\n'), ('reject_homework', 'ls\nn\nsave\n\n')]:
        tmp_case = os.path.abspath(f'_test_one_point_{mode}.xlsx')
        wb_case = openpyxl.Workbook()
        try:
            ws_case = wb_case.active
            ws_case.title = '示例表'
            for row, name in enumerate(['姓名', '张三', '李四'], 1):
                ws_case.cell(row, 1).value = name
            register.safe_save(wb_case, tmp_case)
            wb_case.close()
            run_cli(f"one-point {mode}: stop", tmp_case, '成绩\nzs1\nstop\n\n')
            wb_case = openpyxl.load_workbook(tmp_case)
            check(f"one-point {mode}: stopped as exam", register._get_sheet_kind(wb_case, '示例表') == register.SHEET_KIND_EXAM)
            wb_case.close()
            p = run_cli(f"one-point {mode}: resume", tmp_case, commands)
            wb_case = openpyxl.load_workbook(tmp_case)
            ws_case = wb_case['示例表']
            check(f"one-point {mode}: original score retained", ws_case.max_column == 2 and ws_case.cell(2, 2).value == 1)
            if mode == 'score':
                check("one-point resume: score accepted without mismatch", ws_case.cell(3, 2).value == 95 and '当前列是作业列' not in p.stdout)
            else:
                check("one-point resume: homework requires confirmation", '当前列是成绩列' in p.stdout and '是否在李四行填入 1' in p.stdout)
                check("one-point resume: rejected homework is not written", ws_case.cell(3, 2).value is None)
            check(f"one-point {mode}: exam kind retained", register._get_sheet_kind(wb_case, '示例表') == register.SHEET_KIND_EXAM)
            check(f"one-point {mode}: exam summary shown", '平均分:' in p.stdout)
        finally:
            wb_case.close()
            cleanup_test_file(tmp_case)

    print("\n--- 11. Highest score display ---")

    for top, lower, expected in [(150, 149, '150'), (95, 94, '95'), (15, 0, '15')]:
        tmp_case = os.path.abspath('_test_highest_score.xlsx')
        wb_case = openpyxl.Workbook()
        try:
            ws_case = wb_case.active
            ws_case.title = '示例表'
            for row, name in enumerate(['姓名', '张三', '李四'], 1):
                ws_case.cell(row, 1).value = name
            register.safe_save(wb_case, tmp_case)
            wb_case.close()
            p = run_cli(f"highest score {expected}", tmp_case, f'成绩\nzs{top}\nls{lower}\nsave\n\n')
            check(f"highest score displayed exactly as {expected}", f'最高分: {expected}（张三）' in p.stdout)
            wb_case = openpyxl.load_workbook(tmp_case)
            ws_case = wb_case['示例表']
            check(f"highest score {expected}: values saved unchanged", ws_case.cell(2, 2).value == top and ws_case.cell(3, 2).value == lower)
        finally:
            wb_case.close()
            cleanup_test_file(tmp_case)

    def make_cli_workbook(folder, name, students=('张三', '李四')):
        file_path = os.path.abspath(os.path.join(folder, name + '.xlsx'))
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = '示例表'
        for row, student in enumerate(('姓名', *students), 1):
            sheet.cell(row, 1).value = student
        try:
            register.safe_save(workbook, file_path)
        finally:
            workbook.close()
        return file_path


    print("\n--- 12. Faster entry and progress ---")

    with tempfile.TemporaryDirectory(prefix='_test_cli_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'normalized', ('张三', '李四', '王五', '太阳花'))
        p = run_cli('normalized names entered one at a time', tmp_case, '成绩\nＺＳ ９５\n李四 ９４\nww93\n太阳花90\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('full-width initials and score accepted', ws_case.cell(2, 2).value == 95)
            check('full name and full-width integer score accepted', ws_case.cell(3, 2).value == 94)
            check('following single-person input is accepted', ws_case.cell(4, 2).value == 93)
            check('full name written with a score', ws_case.cell(5, 2).value == 90)
            check('each entry shows registered count only', all(re.search(rf'已登记\s*{count}\s*人', p.stdout) for count in range(1, 5)) and not any(word in p.stdout for word in ('未登记', '全员', '已齐', '剩')))
            check('registration progress has no vertical separator', all('|' not in line for line in p.stdout.splitlines() if '已登记' in line))
            check('startup shows a simple greeting and omits full help', p.stdout.startswith('拼音登记助手\n') and '用法（输入后按回车）' not in p.stdout)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'repeated_score', ('太阳花', '张三'))
        p = run_cli('repeated initials do not change an existing score', tmp_case, '成绩\ntyh90\nzs95\ntyh90\ntyh91\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('duplicate input preserves the original scores', ws_case.cell(2, 2).value == 90 and ws_case.cell(3, 2).value == 95)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'edit_undo')
        p = run_cli('duplicate input and undo', tmp_case, '成绩\nzs95\nls94\nzs96\nzs96\nundo\nstatus\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('different duplicate scores cannot overwrite an existing record', ws_case.cell(2, 2).value == 95)
            check('duplicate input needs no confirmation and never changes a score', '(y/n)' not in p.stdout and '→' not in p.stdout)
            check('duplicate input does not consume undo', ws_case.cell(3, 2).value is None)
            check('status shows registered students only', '已登记' in p.stdout and '未登记' not in p.stdout and '未交' not in p.stdout)
            check('save finishes task', register._read_meta(wb_case) == [])
            check('save removes progress sidecar', not os.path.exists(tmp_case + '.register.json'))
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'ambiguous_name', ('蓝宝石', '蓝宝山', '张三', '李四'))
        p = run_cli('select an ambiguous name and skip an unknown name', tmp_case, '成绩\nlbs90\n2\nzs95\nxxx88\n\nls94\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('ambiguous initials follow the selected student', ws_case.cell(2, 2).value is None and ws_case.cell(3, 2).value == 90 and '请选择同学' in p.stdout)
            check('valid entry after name selection is preserved', ws_case.cell(4, 2).value == 95)
            check('skipping an unknown name does not swallow the next input', ws_case.cell(5, 2).value == 94)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'tab_paste', ('蓝宝石', '蓝宝山', '张三', '李四'))
        p = run_cli('a single name and score may use tab as separator', tmp_case, '成绩\nlbs\t90\n1\n张三\t95\n李四\t94\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('single tab-separated ambiguous initials still allow selection', ws_case.cell(2, 2).value == 90 and ws_case.cell(3, 2).value is None)
            check('each tab-separated name and score is written to its own row', ws_case.cell(4, 2).value == 95 and ws_case.cell(5, 2).value == 94)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'single_kind', ('张三', '李四', '王五'))
        p = run_cli('decline a single entry with mismatched type', tmp_case, '作业\nzs\nls95\nn\nww\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('declined mismatched input is not silently written', ws_case.cell(3, 2).value is None)
            check('normal registration continues after declining a mismatch', ws_case.cell(2, 2).value == 1 and ws_case.cell(4, 2).value == 1)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'help')
        p = run_cli('explicit help', tmp_case, '作业\nhelp\nzs\nsave\n')
        check('help explains live selection and task commands', all(word in p.stdout for word in ('登记作业', '登记成绩', '↑↓选人', '16～150', 'undo', 'new', 'save')) and '多人连输' not in p.stdout)

        print("\n--- 13. Automatic resume and external edits ---")
        for mode, exit_command in [('quit', 'quit\n'), ('eof', '')]:
            tmp_case = make_cli_workbook(cli_dir, 'pause_' + mode)
            run_cli(mode + ' suspends task', tmp_case, '作业\nzs\n' + exit_command)
            wb_case = openpyxl.load_workbook(tmp_case)
            try:
                check(mode + ' preserves a pending task', len(register._read_meta(wb_case)) == 1)
                check(mode + ' writes current record', wb_case['示例表'].cell(2, 2).value == 1)
            finally:
                wb_case.close()
            p = run_cli(mode + ' resumes automatically', tmp_case, 'ls\nsave\n')
            wb_case = openpyxl.load_workbook(tmp_case)
            try:
                ws_case = wb_case['示例表']
                check(mode + ' resumes original column', ws_case.max_column == 2 and ws_case.cell(2, 2).value == 1 and ws_case.cell(3, 2).value == 1)
                check(mode + ' requires no resume confirmation', '回车继续' not in p.stdout and '是否继续' not in p.stdout)
                check(mode + ' restores the original registration display at startup',
                      '\n正在接续：示例表 / 作业\n' in p.stdout
                      and '\n张三  已登记 1 人\n' in p.stdout.split('> ', 1)[0]
                      and p.stdout.index('正在接续：') < p.stdout.index('save 完成'))
            finally:
                wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'external_change')
        run_cli('external change setup', tmp_case, '成绩\nzs95\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            wb_case['示例表'].cell(2, 2).value = 88
            wb_case['示例表'].cell(3, 2).value = 77
            wb_case.save(tmp_case)
        finally:
            wb_case.close()
        p = run_cli('external change resumes latest file', tmp_case, 'ls94\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('external edit remains intact', ws_case.cell(2, 2).value == 88)
            check('resumed duplicate preserves an externally recorded score', ws_case.max_column == 2 and ws_case.cell(3, 2).value == 77)
            check('external edit does not ask for confirmation', '是否继续' not in p.stdout and '(y/n)' not in p.stdout)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'new_task')
        p = run_cli('new task preserves previous task', tmp_case, '第一次\nzs\nnew\n第二次\nls\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('new asks task name before recording', ws_case.cell(1, 2).value == '第一次' and ws_case.cell(1, 3).value == '第二次')
            check('new preserves both task columns', ws_case.cell(2, 2).value == 1 and ws_case.cell(3, 3).value == 1)
            pending = register._read_meta(wb_case)
            check('new leaves previous task pending', len(pending) == 1 and pending[0][2] == '第一次')
        finally:
            wb_case.close()
        p = run_cli('previous task resumes after new task completes', tmp_case, 'ls\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('previous task resumes without changing newer task', ws_case.max_column == 3 and ws_case.cell(3, 2).value == 1 and ws_case.cell(3, 3).value == 1)
        finally:
            wb_case.close()

        print("\n--- 14. Recovery after process termination ---")
        tmp_case = make_cli_workbook(cli_dir, 'interrupted')
        child = subprocess.Popen(
            cli_command(tmp_case, unbuffered=True),
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding='utf-8', bufsize=1,
        )
        child_lines = []
        reader = threading.Thread(target=lambda: child_lines.extend(child.stdout), daemon=True)
        reader.start()
        checkpoint_ready = False
        try:
            child.stdin.write('成绩\nzs95\n')
            child.stdin.flush()
            deadline = time.monotonic() + 10
            while time.monotonic() < deadline and child.poll() is None:
                if any(re.search(r'已登记\s*1\s*人', line) for line in child_lines):
                    try:
                        with open(tmp_case + '.register.json', encoding='utf-8') as progress_file:
                            checkpoint_ready = bool(json.load(progress_file))
                    except (OSError, ValueError):
                        pass
                    if checkpoint_ready:
                        break
                time.sleep(0.05)
            check('successful entry is checkpointed before normal exit', checkpoint_ready)
            if not checkpoint_ready:
                print(''.join(child_lines))
        finally:
            if child.poll() is None:
                child.kill()
            child.wait(timeout=5)
            reader.join(timeout=5)
            child.stdin.close()
            child.stdout.close()
        p = run_cli('resume after forced termination', tmp_case, 'ls94\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('forced termination preserves checkpointed score', ws_case.cell(2, 2).value == 95)
            check('forced termination resumes original task', ws_case.max_column == 2 and ws_case.cell(3, 2).value == 94)
            check('recovered task completes normally', register._read_meta(wb_case) == [] and not os.path.exists(tmp_case + '.register.json'))
            check('checkpoint recovery restores the recorded score before input',
                  '\n正在接续：示例表 / 成绩\n' in p.stdout
                  and '\n张三 95分  已登记 1 人\n' in p.stdout.split('> ', 1)[0])
        finally:
            wb_case.close()

        print("\n--- 15. Duplicate names, moved columns and pasted names ---")
        tmp_case = make_cli_workbook(cli_dir, 'duplicate_names', ('张三', '张三', '李四'))
        run_cli('identical names selected by number', tmp_case, '作业\n张三\n2\nls\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('selected duplicate and following student are saved correctly', ws_case.max_column == 2 and [ws_case.cell(row, 2).value for row in (2, 3, 4)] == [None, 1, 1])
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'moved_pending_column')
        run_cli('moved column setup', tmp_case, '作业\nzs\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            ws_case.insert_cols(2)
            ws_case.cell(1, 2).value = '外部新增列'
            ws_case.cell(2, 2).value = '保留备注'
            wb_case.save(tmp_case)
        finally:
            wb_case.close()
        run_cli('resume moved column', tmp_case, 'ls\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('moved column receives records and preserves external column', ws_case.max_column == 3 and ws_case.cell(2, 2).value == '保留备注' and ws_case.cell(2, 3).value == 1 and ws_case.cell(3, 3).value == 1)
            check('saving moved column clears original pending task', register._read_meta(wb_case) == [])
        finally:
            wb_case.close()
        p = run_cli('completed moved column starts a fresh task', tmp_case, '新任务\nzs\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('reopening asks for a task name and creates a new column', '登记名称' in p.stdout and ws_case.cell(1, 3).value == '作业' and ws_case.cell(1, 4).value == '新任务' and ws_case.cell(2, 4).value == 1)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'pasted_names', ('张三', '张三', '李四', '王五'))
        run_cli('plain-name paste after ambiguity', tmp_case, '作业\n张三\n李四\n王五\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('ambiguous pasted name is not guessed', ws_case.cell(2, 2).value is None and ws_case.cell(3, 2).value is None)
            check('plain-name paste preserves every following valid name', ws_case.max_column == 2 and ws_case.cell(4, 2).value == 1 and ws_case.cell(5, 2).value == 1)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'duplicate_task_header')
        run_cli('duplicate task header setup', tmp_case, '作业\nzs\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            ws_case.insert_cols(2)
            ws_case.cell(1, 2).value = '作业'
            ws_case.cell(2, 2).value = 9
            wb_case.save(tmp_case)
        finally:
            wb_case.close()
        run_cli('select original column among identical headers before resuming', tmp_case, '2\nls\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('selecting the original task under identical headers preserves the other column', ws_case.max_column == 3 and [ws_case.cell(row, col).value for row, col in ((2, 2), (3, 2), (2, 3), (3, 3))] == [9, None, 1, 1])
            check('identical-header resume clears original pending task', register._read_meta(wb_case) == [])
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'pasted_y_name', ('张三', '李四', '月球'))
        run_cli('type mismatch preserves y-prefixed pasted name', tmp_case, '作业\nzs\nls95\nyq\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('y-prefixed name is recorded rather than treated as confirmation', ws_case.cell(3, 2).value is None and ws_case.cell(4, 2).value == 1)
        finally:
            wb_case.close()

    # 13. Clear a mistaken task
    print("\n--- 13. Clear a mistaken task ---")

    with tempfile.TemporaryDirectory(prefix='_test_clear_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'clear_new')
        p = run_cli('clear new task and start again', tmp_case,
                    '误登记\nzs\nclear\ny\ny\n成绩\nundo\nls95\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('clear removes mistaken task before new entry',
                  ws_case.max_column == 2 and ws_case.cell(1, 2).value == '成绩'
                  and ws_case.cell(2, 2).value is None and ws_case.cell(3, 2).value == 95)
            check('clear resets undo history', '无可撤销记录' in p.stdout)
            check('clear permits choosing another registration type',
                  register._get_sheet_kind(wb_case, '示例表') == register.SHEET_KIND_EXAM)
            check('clear and subsequent save leave no pending task',
                  register._read_meta(wb_case) == [] and not os.path.exists(tmp_case + '.register.json'))
            check('clear asks whether to restart before requesting a new name',
                  p.stdout.index('已清空') < p.stdout.index('开始新统计？(y/n): ')
                  < p.stdout.rindex('登记名称'))
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_exit')
        before_clear = Path(tmp_case).read_bytes()
        p = run_cli('clear and exit immediately', tmp_case, '误登记\nzs\nclear\ny\nn\n')
        check('declining restart exits without another name or closing prompt',
              '开始新统计？(y/n): n' in p.stdout and p.stdout.count('登记名称') == 1
              and '按回车关闭' not in p.stdout and '请输入名称' not in p.stdout)
        check('clear then exit leaves no mistaken task or recoverable progress',
              Path(tmp_case).read_bytes() == before_clear and not os.path.exists(tmp_case + '.register.json'))

        tmp_case = make_cli_workbook(cli_dir, 'clear_corrections', ('张三', '李四', '王五'))
        p = run_cli('clear drops corrections from the old task', tmp_case,
                    '误登记\nzs95\nxxxx88\nclear\ny\ny\n新统计\nww88\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('starting again does not replay unfinished corrections',
                  p.stdout.count('“xxxx88”请重输姓名') == 1 and wb_case['示例表'].cell(1, 2).value == '新统计'
                  and [wb_case['示例表'].cell(row, 2).value for row in (2, 3, 4)] == [None, None, 88])
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_declined')
        run_cli('decline clearing the current task', tmp_case, '作业\nzs\nclear\nn\nls\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('declining clear retains records and current task',
                  ws_case.cell(1, 2).value == '作业'
                  and [ws_case.cell(row, 2).value for row in (2, 3)] == [1, 1])
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_empty')
        p = run_cli('clear before any entry', tmp_case, '作业\nclear\nzs\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('empty clear needs no confirmation and preserves next entry',
                  '尚未登记' in p.stdout and wb_case['示例表'].cell(2, 2).value == 1)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_resumed')
        run_cli('pause task before clearing', tmp_case, '误登记\nzs\nstop\n')
        p = run_cli('clear resumed task', tmp_case, '清空\ny\nn\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('clear resumed task removes its header and all records',
                  all(wb_case['示例表'].cell(row, 2).value is None for row in range(1, 4)))
            check('clear resumed task removes pending state and obsolete type',
                  register._read_meta(wb_case) == []
                  and register._get_sheet_kind(wb_case, '示例表') is None
                  and not os.path.exists(tmp_case + '.register.json'))
            check('clearing a resumed task can exit without opening a new task',
                  '开始新统计？(y/n): n' in p.stdout and '登记名称' not in p.stdout)
        finally:
            wb_case.close()
        p = run_cli('restart after clearing a paused task', tmp_case, '成绩\nls95\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('cleared task does not revive at next launch',
                  '登记名称' in p.stdout and wb_case['示例表'].cell(2, 2).value is None
                  and wb_case['示例表'].cell(3, 2).value == 95)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_unsaved_external')
        wb_case = openpyxl.load_workbook(tmp_case)
        store = register.ProgressStore(tmp_case)
        col = register.create_homework_column(wb_case['示例表'], '误登记')
        store.begin(wb_case, '示例表', col, '误登记', register.SHEET_KIND_HOMEWORK, created=True)
        wb_case['示例表'].cell(2, col).value = 1
        store.checkpoint(wb_case)
        wb_case.close()
        wb_case = openpyxl.load_workbook(tmp_case)
        wb_case['示例表'].cell(2, 1).value = '赵六'
        wb_case.save(tmp_case)
        wb_case.close()
        before_clear = Path(tmp_case).read_bytes()
        with patch.object(register, 'safe_save', side_effect=AssertionError('unsaved clear must not write Excel')):
            wb_case, _, _ = store.commit(True, cancel=True)
        try:
            check('clear unsaved task never rewrites Excel', Path(tmp_case).read_bytes() == before_clear)
            check('clear unsaved task refreshes externally renamed students',
                  wb_case['示例表'].cell(2, 1).value == '赵六' and wb_case['示例表'].max_column == 1)
            check('clear unsaved task removes recoverable progress',
                  not store.has_pending and not os.path.exists(store.sidecar))
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_preserves_others')
        wb_case = openpyxl.load_workbook(tmp_case)
        ws_case = wb_case['示例表']
        for col, task in ((2, '误登记'), (3, '保留任务')):
            ws_case.cell(1, col).value = task
            ws_case.cell(2, col).value = 1
            ws_case.cell(3, col).value = 1
            register._write_meta(wb_case, '示例表', col, task, register._calc_digest(ws_case, col))
        ws_case.cell(1, 4).value = '合计'
        ws_case.cell(2, 4).value = '=SUM(B2:C2)'
        ws_case.cell(2, 4).number_format = '0.00'
        ws_case.column_dimensions['C'].width = 25
        register._set_sheet_kind(wb_case, '示例表', register.SHEET_KIND_HOMEWORK, '保留任务', 3)
        ws_other = wb_case.create_sheet('成绩表')
        ws_other.append(['姓名', '成绩'])
        ws_other.append(['张三', 95])
        register._set_sheet_kind(wb_case, '成绩表', register.SHEET_KIND_EXAM, '成绩', 2)
        wb_case.save(tmp_case)
        store = register.ProgressStore(tmp_case)
        store.begin(wb_case, '示例表', 2, '误登记', register.SHEET_KIND_HOMEWORK)
        ws_case.cell(2, 2).value = 2
        store.checkpoint(wb_case)
        wb_case.close()
        wb_case = openpyxl.load_workbook(tmp_case)
        wb_case['示例表'].cell(2, 1).value = '赵六'
        wb_case['示例表'].cell(3, 3).value = 8
        wb_case.save(tmp_case)
        wb_case.close()
        wb_case, _, _ = store.commit(True, cancel=True)
        wb_case.close()
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            ws_case = wb_case['示例表']
            check('clear resumed task works after an external student rename',
                  ws_case.cell(2, 1).value == '赵六'
                  and all(ws_case.cell(row, 2).value is None for row in range(1, 4)))
            check('clear preserves other columns and their external updates',
                  ws_case.max_column == 4 and ws_case.cell(1, 3).value == '保留任务'
                  and ws_case.cell(3, 3).value == 8)
            check('clear preserves formula positions and formatting',
                  ws_case.cell(2, 4).value == '=SUM(B2:C2)'
                  and ws_case.cell(2, 4).number_format == '0.00'
                  and ws_case.column_dimensions['C'].width == 25)
            check('clear preserves other pending tasks',
                  [(item[0], item[1], item[2]) for item in register._read_meta(wb_case)]
                  == [('示例表', 3, '保留任务')])
            check('clear preserves applicable sheet types and other sheets',
                  register._get_sheet_kind(wb_case, '示例表') == register.SHEET_KIND_HOMEWORK
                  and register._get_sheet_kind(wb_case, '成绩表') == register.SHEET_KIND_EXAM
                  and wb_case['成绩表'].cell(2, 2).value == 95)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'clear_save_failure')
        run_cli('pause task before failed clear', tmp_case, '误登记\nzs\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        store = register.ProgressStore(tmp_case)
        store.begin(wb_case, '示例表', 2, '误登记', register.SHEET_KIND_HOMEWORK)
        wb_case['示例表'].cell(3, 2).value = 1
        store.checkpoint(wb_case)
        wb_case.close()
        workbook_before = Path(tmp_case).read_bytes()
        progress_before = Path(store.sidecar).read_bytes()
        clear_failed = False
        with patch.object(register, 'safe_save', side_effect=PermissionError('Excel is locked')):
            try:
                store.commit(True, cancel=True)
            except PermissionError:
                clear_failed = True
        check('failed clear preserves original Excel and progress',
              clear_failed and Path(tmp_case).read_bytes() == workbook_before
              and Path(store.sidecar).read_bytes() == progress_before and store.has_pending)
        restored_store = register.ProgressStore(tmp_case)
        wb_case, restored_info, _ = restored_store.restore()
        try:
            check('failed clear leaves all records recoverable',
                  restored_info is not None
                  and [wb_case['示例表'].cell(row, 2).value for row in (2, 3)] == [1, 1])
        finally:
            wb_case.close()

        real_unlink = os.unlink
        def fail_progress_unlink(path, *args, **kwargs):
            if os.path.abspath(path) == restored_store.sidecar:
                raise PermissionError('progress file is locked')
            return real_unlink(path, *args, **kwargs)

        with patch.object(register.os, 'unlink', side_effect=fail_progress_unlink):
            wb_case, _, _ = restored_store.commit(True, cancel=True)
        try:
            check('successful clear survives progress cleanup failure',
                  not restored_store.has_pending and os.path.exists(restored_store.sidecar)
                  and all(wb_case['示例表'].cell(row, 2).value is None for row in range(1, 4))
                  and register._read_meta(wb_case) == [])
        finally:
            wb_case.close()
        wb_case, restored_info, _ = register.ProgressStore(tmp_case).restore()
        try:
            check('clear receipt prevents replay from leftover progress',
                  restored_info is None and not os.path.exists(restored_store.sidecar)
                  and all(wb_case['示例表'].cell(row, 2).value is None for row in range(1, 4))
                  and register._read_meta(wb_case) == [])
        finally:
            wb_case.close()

    print("\n--- Single-person registration ---")

    with tempfile.TemporaryDirectory(prefix='_test_single_', dir='.') as cli_dir:
        for active in (False, True):
            tmp_case = make_cli_workbook(cli_dir, 'reject_multiple_' + str(active), ('张三', '李四', '王五'))
            commands = '成绩\n' + ('ww77\n' if active else '')
            commands += 'zs95ls88\nzs ls\n张三95，李四88\nzsls\n\nsave\n'
            p = run_cli('multi-person input is rejected without partial writes ' + str(active), tmp_case, commands)
            wb_case = openpyxl.load_workbook(tmp_case)
            try:
                check('rejected multi-person input leaves every original record intact ' + str(active),
                      [wb_case['示例表'].cell(row, 2).value for row in (2, 3, 4)]
                      == [None, None, 77 if active else None])
                check('invalid multi-person formats give one short prompt per line ' + str(active),
                      p.stdout.count('格式有误，请一次输入一人。') == 3)
                check('rejected input does not leave unfinished work after saving ' + str(active),
                      register._read_meta(wb_case) == [] and not os.path.exists(tmp_case + '.register.json'))
            finally:
                wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'single_polyphones', ('长春', '春茶', '长城'))
        p = run_cli('ambiguous initials are chosen separately for each student', tmp_case,
                    '成绩\ncc90\n2\ncc80\n1\ncc70\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('each single-person score is saved to the selected remaining student',
                  [wb_case['示例表'].cell(row, 2).value for row in (2, 3, 4)] == [80, 90, 70]
                  and p.stdout.count('请选择同学') == 2)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'correction_interrupted', ('张三', '李四', '王五'))
        p = run_cli('close while correcting one unknown name', tmp_case, '成绩\nzs95\nww88\nxxxx90\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('closing at a name correction prompt preserves earlier entries',
                  [wb_case['示例表'].cell(row, 2).value for row in range(2, 5)] == [95, None, 88]
                  and len(register._read_meta(wb_case)) == 1)
        finally:
            wb_case.close()
        run_cli('resume after an interrupted name correction', tmp_case, 'ls94\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('interrupted name correction resumes the original task normally',
                  [wb_case['示例表'].cell(row, 2).value for row in range(2, 5)] == [95, 94, 88]
                  and register._read_meta(wb_case) == [])
        finally:
            wb_case.close()

    print("\n--- Live name and score input ---")

    live_names = ['太阳花', '蒲公英', '泡泡糖', '葡萄糖', '张三', '四季海棠', '海盐冰淇淋', '长春', '春茶']
    live_initials = [register.get_initials_set(name) for name in live_names]

    def live_keys(keys, kind=register.SHEET_KIND_EXAM, names=live_names):
        entry = register._LiveEntry(names, [register.get_initials_set(name) for name in names], kind)
        return entry, [entry.feed(key) for key in keys]


    entry, results = live_keys('ty', register.SHEET_KIND_HOMEWORK)
    check('unique but incomplete initials wait for more input', results == [None, None] and entry.matches == [0])
    check('Enter confirms a unique prefix for homework', entry.feed('\r') == '太阳花')
    entry, results = live_keys('tyh', register.SHEET_KIND_HOMEWORK)
    check('full unique initials automatically register homework', results == [None, None, '太阳花'])
    entry, results = live_keys('ty\r')
    check('exam Enter selects a name without registering a missing score',
          all(result is None for result in results) and entry.text == '太阳花' and entry.hint == '输入分数')
    check('selected name accepts score immediately', entry.feed('9') is None and entry.feed('5') == '太阳花95')
    entry, results = live_keys('tyh95')
    check('95 commits exactly when the 5 is entered', results == [None, None, None, None, '太阳花95'])
    entry, results = live_keys('tyh150')
    check('150 is not prematurely registered as 1 or 15', results[-3:] == [None, None, '太阳花150'])
    for kind in (register.SHEET_KIND_EXAM, None):
        entry, results = live_keys('ty110', kind)
        check(f'unique incomplete grade initials auto-register at 110: {kind}',
              all(result is None for result in results[:-1]) and results[-1] == '太阳花110')
        entry, results = live_keys('tyh', kind)
        check(f'a grade name is not registered before typing a score: {kind}',
              all(result is None for result in results))
    entry, results = live_keys('tyh', None)
    check('first homework name still waits for Enter', entry.feed('\r') == '太阳花')
    valid_scores = True
    for score in range(151):
        for kind in (register.SHEET_KIND_EXAM, None):
            entry, results = live_keys('ty' + str(score), kind)
            expected = '太阳花' + str(score)
            valid_scores &= (all(value is None for value in results[:-1])
                             and results[-1] == (expected if score >= 16 else None)
                             and (score >= 16 or entry.feed('\r') == expected))
    check('all integer scores 0 through 150 follow the agreed confirmation boundaries', valid_scores)
    entry, results = live_keys(['p', 'down', '9', '5'])
    check('choosing with arrows before the score still requires Enter for multiple candidates',
          all(value is None for value in results) and entry.text == 'p95'
          and entry.matches == [1, 2, 3] and entry.feed('\r') == '泡泡糖95')
    entry, results = live_keys(['p', 'down', '\r', '9', '5'])
    check('Enter can select a name before typing its score', results == [None, None, None, None, '泡泡糖95'])
    entry, results = live_keys(['p', 'up', '\r'], register.SHEET_KIND_HOMEWORK)
    check('up arrow wraps to the last candidate and Enter confirms it', results[-1] == '葡萄糖')
    entry, results = live_keys('p95')
    check('multiple grade candidates keep the first highlighted until Enter confirms it',
          all(value is None for value in results) and entry.position == 0
          and entry.matches == [1, 2, 3] and entry.feed('\r') == '蒲公英95')
    entry, results = live_keys('p150')
    check('candidates remain selectable after a complete 150 point score',
          all(value is None for value in results) and entry.feed('down') is None
          and entry.feed('\r') == '泡泡糖150')
    entry, results = live_keys(['p', 'down', '9', '\b', 'up', '8', '8'])
    check('erasing and replacing an ambiguous score preserves the candidate list',
          all(value is None for value in results) and entry.text == 'p88'
          and entry.matches == [1, 2, 3] and entry.feed('\r') == '蒲公英88')
    entry, results = live_keys('p95\b\bgy95')
    check('correcting an ambiguous prefix to a unique name restores automatic grade entry',
          results[-1] == '蒲公英95' and all(value is None for value in results[:-1]))
    entry, results = live_keys('tx\byh', register.SHEET_KIND_HOMEWORK)
    check('backspace repairs a mistyped name', results[-1] == '太阳花')
    entry, results = live_keys('p95\x1btyh95')
    check('Escape clears an unfinished ambiguous grade before a unique automatic entry',
          results[-1] == '太阳花95' and all(value is None for value in results[:-1]))
    entry, results = live_keys('xyz\r')
    check('unknown names remain editable without registering anyone', all(value is None for value in results) and entry.hint)
    entry, results = live_keys('tyh9.5\r')
    check('decimal input cannot silently become an integer score', all(value is None for value in results) and entry.hint)
    entry, results = live_keys('cc', register.SHEET_KIND_HOMEWORK)
    check('polyphonic matches remain candidates until selection', all(value is None for value in results) and len(entry.matches) == 2)
    check('polyphonic candidate selection uses arrows rather than digits', entry.feed('down') is None and entry.feed('\r') == '春茶')
    ambiguous_scores = True
    for score in (0, 15, 16, 95, 150):
        entry, results = live_keys('cc' + str(score))
        ambiguous_scores &= (all(value is None for value in results) and len(entry.matches) == 2
                             and entry.feed('down') is None and entry.feed('\r') == '春茶' + str(score))
    check('polyphonic grade candidates require Enter for both low and automatic-range scores', ambiguous_scores)
    entry, results = live_keys('zzy95', names=['竹子叶', '竹子云'])
    check('identical complete initials remain ambiguous until Enter after score input',
          all(value is None for value in results) and entry.matches == [0, 1]
          and entry.feed('down') is None and entry.feed('\r') == '竹子云95')
    variable_names = True
    for name, initials_text in [('张三', 'zs'), ('四季海棠', 'sjht'), ('海盐冰淇淋', 'hybql')]:
        entry, results = live_keys(initials_text, register.SHEET_KIND_HOMEWORK)
        variable_names &= results[-1] == name and all(value is None for value in results[:-1])
    check('two, four and longer names match without a fixed length', variable_names)
    entry, results = live_keys('太阳花', register.SHEET_KIND_HOMEWORK)
    check('Chinese name input is also matched live', results[-1] == '太阳花')
    entry, results = live_keys('ＴＹＨ９５')
    check('full width letters and digits work in live input', results[-1] == '太阳花95')
    commands_work = True
    for command in ('save', 'undo', 'clear', 'help', 'new', 'status'):
        entry, results = live_keys(command + '\r', register.SHEET_KIND_HOMEWORK, ['太阳花', '松艾'])
        commands_work &= results[-1] == command and all(value is None for value in results[:-1])
    check('commands are not swallowed by a matching name prefix', commands_work)

    live_wb = openpyxl.Workbook()
    live_ws = live_wb.active
    live_ws.append(['姓名', '本次'])
    for name in live_names:
        live_ws.append([name])
    live_sheet = [('示例表', live_ws, live_names, live_initials, list(range(2, 2 + len(live_names))))]
    live_active = dict(sheet='示例表', kind=register.SHEET_KIND_EXAM, col=2)
    keys = iter('tyh95p')
    with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=True), \
            patch.object(register, '_getch', side_effect=lambda: next(keys)), patch.object(register.sys, 'stdout', io.StringIO()):
        result = register._read_registration(live_sheet, live_active)
    check('automatic registration leaves the next typed character for a new input line', result == '太阳花95' and next(keys) == 'p')
    with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=False), \
            patch('builtins.input', return_value='tyh95') as first_input, \
            patch.object(register, '_getch') as read_key:
        result = register._read_registration(live_sheet, None)
    check('redirected input retains line-based entry', result == 'tyh95' and first_input.call_count == 1 and read_key.call_count == 0)
    for text, expected in [('ty110', '太阳花110'), ('tyh110', '太阳花110'), ('ty15\r', '太阳花15'),
                           ('tyh\r', '太阳花'), ('p95\xe0P\r', '泡泡糖95')]:
        keys = iter(text + '!')
        with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=True), \
                patch.object(register, '_getch', side_effect=lambda: next(keys)), \
                patch.object(register, '_draw_live_entry'), patch('builtins.input') as line_input:
            result = register._read_registration(live_sheet, None)
        check('first live entry consumes exactly the required keys: ' + repr(text),
              result == expected and next(keys) == '!' and line_input.call_count == 0)
    entry, results = live_keys('wrz95', None, ['乌云仔'])
    check('first fuzzy grade still waits for Enter',
          all(result is None for result in results) and entry.fuzzy and entry.feed('\r') == '乌云仔95')
    entry, results = live_keys('zzy110', None, ['竹子叶', '竹子云'])
    check('first shared initials require selection even after the complete score',
          all(result is None for result in results) and entry.feed('down') is None
          and entry.feed('\r') == '竹子云110')
    first_wb = openpyxl.Workbook()
    first_wb.remove(first_wb.active)
    for title, names, score in [('作业', ['太阳鱼'], 1), ('旧成绩', ['太阳花', '竹子叶'], 80),
                                ('新成绩', ['太阳花', '竹子云'], 90)]:
        sheet = first_wb.create_sheet(title)
        sheet.append(['姓名', '上次'])
        for name in names:
            sheet.append([name, score])
        register._set_sheet_kind(first_wb, title, register.SHEET_KIND_HOMEWORK if score == 1 else register.SHEET_KIND_EXAM,
                                 '上次', 2)
    meta = first_wb[register.META_SHEET]
    for row in range(2, meta.max_row + 1):
        meta.cell(row, register.META_KIND_TIME_COL).value = (
            '2020-01-02 10:00:00' if meta.cell(row, register.META_KIND_SHEET_COL).value == '新成绩' else '2020-01-01 10:00:00')
    first_sheets = register._scan_sheets(first_wb)
    entry = register._FirstEntry(first_sheets)
    results = [entry.feed(key) for key in 'ty110']
    check('first grade excludes homework candidates and deduplicates names across grade sheets',
          results[-1] == '太阳花110' and all(result is None for result in results[:-1]))
    entry = register._FirstEntry(first_sheets)
    results = [entry.feed(key) for key in 'zzy110']
    check('first grade preserves the most recently used matching sheet before resolving names',
          results[-1] == '竹子云110' and all(result is None for result in results[:-1]))
    entry = register._FirstEntry(first_sheets)
    results = [entry.feed(key) for key in 'ty\r']
    check('first homework retains its own sheet candidates and waits for Enter',
          results == [None, None, '太阳鱼'])
    first_wb.close()
    keys = iter(['p', '9', '5', '\xe0', 'P', '\r'])
    with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=True), \
            patch.object(register, '_getch', side_effect=lambda: next(keys)), patch.object(register.sys, 'stdout', io.StringIO()) as screen:
        result = register._read_registration(live_sheet, live_active)
        rendered = screen.getvalue()
    check('Windows arrow keys select the displayed candidate after the score and Enter confirms it',
          result == '泡泡糖95' and '\033[7m泡泡糖\033[0m' in rendered)
    live_wb.close()

    with tempfile.TemporaryDirectory(prefix='_test_live_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'live_flow', live_names)
        original_reader = register._read_registration
        keys = iter('zs100tyh95p' + '\xe0P' + '88\rundo\rundo\rtyh15\rsave\r')
        output = io.StringIO()
        def use_live_reader(sheets, active, refresh=None):
            with patch.object(register, '_USE_VT', True):
                return original_reader(sheets, active, refresh)
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=True), \
                patch.object(register.sys, 'stdout', output), \
                patch('builtins.input', side_effect=['成绩', '']), \
                patch.object(register, '_getch', side_effect=lambda: next(keys)), \
                patch.object(register, '_read_registration', side_effect=use_live_reader):
            register.main()
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('live input, next person, undo, re-registration and save work together',
                  [wb_case['示例表'].cell(row, 2).value for row in range(2, 7)] == [15, None, None, None, 100])
            check('live input clears pending state after save',
                  register._read_meta(wb_case) == [] and not os.path.exists(tmp_case + '.register.json'))
        finally:
            wb_case.close()

    print("\n--- Homework candidate ordering ---")

    rank_wb = openpyxl.Workbook()
    rank_ws = rank_wb.active
    rank_ws.title = '示例表'
    rank_ws.append(['姓名', '作业一', '作业二', '作业三', '测验', '合计', '本次'])
    rank_ws.append(['蒲公英', 1, None, None, 150, '=SUM(B2:D2)', None])
    rank_ws.append(['泡泡糖', 1, 1, 1, None, None, None])
    rank_ws.append([None])
    rank_ws.append(['葡萄糖', 1, None, None, 95, None, 1])
    rank_ws.append(['张三', None, None, None, 88, None, 1])
    rank_names, rank_initials, rank_rows = register.load_students_with_rows(rank_ws)
    rank_order = register._homework_order(rank_ws, rank_rows, 7)
    check('homework history orders frequent submitters first and keeps ties in sheet order',
          rank_order == [1, 0, 2, 3])
    rank_entry = register._LiveEntry(rank_names, rank_initials, register.SHEET_KIND_HOMEWORK, rank_order)
    rank_entry.feed('p')
    check('multiple homework candidates highlight the most frequent submitter',
          rank_entry.matches == [1, 0, 2] and rank_entry.feed('\r') == '泡泡糖')
    rank_entry.feed('down')
    check('arrow selection still maps to the original student row after sorting',
          rank_entry.feed('\r') == '蒲公英')
    rank_exam = register._LiveEntry(rank_names, rank_initials, register.SHEET_KIND_EXAM, rank_order)
    rank_exam.feed('p')
    check('grade entry keeps its original candidate order', rank_exam.matches == [0, 1, 2])

    rank_sheets = [('示例表', rank_ws, rank_names, rank_initials, rank_rows)]
    rank_active = dict(sheet='示例表', kind=register.SHEET_KIND_HOMEWORK, col=7)
    rank_keys = iter('p\rp\r')
    with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=True), \
            patch.object(register.sys, 'stdout', io.StringIO()), \
            patch.object(register, '_getch', side_effect=lambda: next(rank_keys)), \
            patch.object(register, '_homework_order', wraps=register._homework_order) as count_history:
        rank_first = register._read_registration(rank_sheets, rank_active)
        original_cell = rank_ws.cell
        def read_current_column(row, column):
            if column != rank_active['col']:
                raise AssertionError('cached matching must not scan history columns')
            return original_cell(row, column)
        with patch.object(rank_ws, 'cell', side_effect=read_current_column) as current_cells:
            rank_second = register._read_registration(rank_sheets, rank_active)
    check('history is counted once and each new input only reads the current column once',
          count_history.call_count == 1 and current_cells.call_count == len(rank_rows)
          and rank_first == rank_second == '泡泡糖')

    rank_ws.cell(2, 3).value = rank_ws.cell(2, 4).value = 1
    rank_keys = iter('p\r')
    with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=True), \
            patch.object(register.sys, 'stdout', io.StringIO()), \
            patch.object(register, '_getch', side_effect=lambda: next(rank_keys)):
        refreshed_name = register._read_registration(rank_sheets, dict(sheet='示例表', kind=register.SHEET_KIND_HOMEWORK, col=7))
    check('a refreshed task recalculates ordering from external history changes', refreshed_name == '蒲公英')
    empty_history = rank_wb.create_sheet('新名单')
    empty_history.append(['姓名', '本次'])
    empty_history.append(['蒲公英', None])
    empty_history.append(['泡泡糖', 1])
    check('a roster without history keeps its original order', register._homework_order(empty_history, [2, 3], 2) == [0, 1])
    rank_wb.close()

    print("\n--- Registered candidates are excluded ---")

    priority_names = ['竹子叶', '竹子云', '竹子月']
    priority_initials = [register.get_initials_set(name) for name in priority_names]
    priority_entry = register._LiveEntry(priority_names, priority_initials, register.SHEET_KIND_EXAM,
                                         registered={0})
    priority_results = [priority_entry.feed(key) for key in 'zzy']
    check('registered students are excluded from normal grade candidates',
          priority_entry.matches == [1, 2] and priority_entry.position == 0
          and all(value is None for value in priority_results))
    priority_results = [priority_entry.feed(key) for key in ['up', '9', '5']]
    check('arrow selection wraps only through students who are still unregistered',
          priority_results == [None, None, None] and priority_entry.matches == [1, 2]
          and priority_entry.feed('\r') == '竹子月95')
    priority_entry = register._LiveEntry(priority_names, priority_initials, register.SHEET_KIND_EXAM,
                                         registered={0, 2})
    priority_results = [priority_entry.feed(key) for key in 'zzy95']
    check('the one remaining unregistered grade candidate still registers automatically',
          priority_results[-1] == '竹子云95' and all(value is None for value in priority_results[:-1]))
    priority_entry = register._LiveEntry(priority_names, priority_initials, register.SHEET_KIND_HOMEWORK,
                                         [2, 0, 1], registered={2})
    priority_results = [priority_entry.feed(key) for key in 'zzy']
    check('homework excludes registered names without losing historical order',
          priority_entry.matches == [0, 1] and all(value is None for value in priority_results)
          and priority_entry.feed('\r') == '竹子叶')
    priority_entry = register._LiveEntry(priority_names, priority_initials, register.SHEET_KIND_EXAM,
                                         registered={0, 1, 2})
    priority_results = [priority_entry.feed(key) for key in 'zzy95']
    check('when everyone is registered Enter forwards the duplicate for a harmless skip',
          all(value is None for value in priority_results) and not priority_entry.matches
          and priority_entry.feed('\r') == 'zzy95')
    priority_entry = register._LiveEntry(['乌云仔', '乌绒仔'], [{'wyz'}, {'wrz'}],
                                         register.SHEET_KIND_EXAM, registered={0})
    priority_results = [priority_entry.feed(key) for key in 'wyz95']
    check('a registered normal match does not fall back to a different fuzzy name',
          all(value is None for value in priority_results) and not priority_entry.matches
          and not priority_entry.fuzzy)
    priority_entry = register._LiveEntry(['乌云仔', '乌云紫'], [{'wyz'}, {'wyz'}],
                                         register.SHEET_KIND_EXAM, registered={0})
    priority_results = [priority_entry.feed(key) for key in 'wrz95']
    check('fuzzy matching excludes registered students and still requires Enter',
          all(value is None for value in priority_results) and priority_entry.matches == [1]
          and priority_entry.fuzzy and priority_entry.feed('\r') == '乌云紫95')
    priority_entry = register._LiveEntry(priority_names[:2], priority_initials[:2],
                                         register.SHEET_KIND_HOMEWORK, registered={0})
    priority_results = [priority_entry.feed(key) for key in 'zzy']
    check('homework automatically accepts the one remaining complete match',
          priority_results == [None, None, '竹子云'])

    with tempfile.TemporaryDirectory(prefix='_test_priority_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'priority_flow', priority_names[:2])
        original_reader = register._read_registration
        keys = iter('竹子叶0\rzzy95undo\rzzy96save\r')
        output = io.StringIO()
        def use_live_reader(sheets, active, refresh=None):
            with patch.object(register, '_USE_VT', True):
                return original_reader(sheets, active, refresh)
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=True), \
                patch.object(register.sys, 'stdout', output), \
                patch('builtins.input', side_effect=['成绩', '']), \
                patch.object(register, '_getch', side_effect=lambda: next(keys)), \
                patch.object(register, '_read_registration', side_effect=use_live_reader):
            register.main()
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('zero is registered and excluded instead of receiving the following grade',
                  wb_case['示例表'].cell(2, 2).value == 0 and '→' not in output.getvalue())
            check('undo restores the student to the following input candidates',
                  wb_case['示例表'].cell(3, 2).value == 96 and '竹子云 95分' in output.getvalue()
                  and '竹子云 96分' in output.getvalue())
        finally:
            wb_case.close()

    print("\n--- Missing registration sheet prompts ---")

    with tempfile.TemporaryDirectory(prefix='_test_sheet_hint_', dir='.') as cli_dir:
        def make_typed_case(name, score):
            path = make_cli_workbook(cli_dir, name, ('太阳花', '张三'))
            workbook = openpyxl.load_workbook(path)
            workbook['示例表'].cell(1, 2).value = '旧登记'
            workbook['示例表'].cell(2, 2).value = score
            workbook.save(path)
            workbook.close()
            return path

        tmp_case = make_typed_case('missing_exam', 1)
        p = run_cli('missing exam sheet returns to ordinary input', tmp_case,
                    '新登记\ntyh110\ntyh1\nhelp\ntyh\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('known name without a grade sheet gets a sheet-specific message',
                  p.stdout.count('未找到匹配的成绩表') == 2 and '仅含姓名的空表' in p.stdout
                  and '请重输姓名' not in p.stdout)
            check('a later name-only input is not forced to retain the rejected score',
                  wb_case['示例表'].max_column == 3 and wb_case['示例表'].cell(2, 3).value == 1
                  and register._get_sheet_kind(wb_case, '示例表') == register.SHEET_KIND_HOMEWORK
                  and '用法' in p.stdout)
        finally:
            wb_case.close()

        tmp_case = make_typed_case('missing_exam_exit', 1)
        unchanged = Path(tmp_case).read_bytes()
        p = run_cli('exit after missing sheet without a correction loop', tmp_case, '新登记\ntyh110\nsave\n')
        check('missing grade sheet does not create a column or pending progress',
              Path(tmp_case).read_bytes() == unchanged and not os.path.exists(tmp_case + '.register.json')
              and '请重输姓名' not in p.stdout)

        tmp_case = make_typed_case('missing_homework', 95)
        p = run_cli('missing homework sheet is also identified correctly', tmp_case,
                    '新登记\ntyh\ntyh110\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('homework without a homework sheet gets the correct message and can recover',
                  '未找到匹配的作业表' in p.stdout and '请重输姓名' not in p.stdout
                  and wb_case['示例表'].cell(2, 3).value == 110)
        finally:
            wb_case.close()

        tmp_case = make_typed_case('unknown_name', 95)
        p = run_cli('unknown name still permits name correction', tmp_case, '新登记\nxxx90\ntyh\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('genuine name correction retains its supplied score',
                  p.stdout.count('请重输姓名') == 1 and '未找到匹配的成绩表' not in p.stdout
                  and wb_case['示例表'].cell(2, 3).value == 90)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'skip_sheet_choice', ('太阳花',))
        wb_case = openpyxl.load_workbook(tmp_case)
        duplicate = wb_case.copy_worksheet(wb_case['示例表'])
        duplicate.title = '另一名单'
        wb_case.save(tmp_case)
        wb_case.close()
        unchanged = Path(tmp_case).read_bytes()
        p = run_cli('skipping sheet selection is not a missing name', tmp_case, '新登记\ntyh95\n\nsave\n')
        check('canceling a sheet choice skips the entry without a misleading error',
              '已跳过' in p.stdout and '请重输姓名' not in p.stdout
              and '未找到匹配的成绩表' not in p.stdout and Path(tmp_case).read_bytes() == unchanged)

    print("\n--- Fuzzy name confirmation ---")

    fuzzy_names = ['乌云仔', '乌云紫', '张三']
    fuzzy_initials = [register.get_initials_set(name) for name in fuzzy_names]

    entry, results = live_keys('wrz', register.SHEET_KIND_HOMEWORK, fuzzy_names)
    check('a mistyped initial suggests names without registering anyone',
          all(value is None for value in results) and entry.fuzzy and entry.matches == [0, 1])
    check('Enter confirms the highlighted fuzzy homework candidate', entry.feed('\r') == '乌云仔')
    entry, results = live_keys(['w', 'r', 'z', 'down', '\r'], register.SHEET_KIND_HOMEWORK, fuzzy_names)
    check('arrows and Enter select another fuzzy homework candidate', results[-1] == '乌云紫')

    for typo in ('wrz', 'wz', 'wyyz', 'wzy'):
        entry, results = live_keys(typo, register.SHEET_KIND_HOMEWORK, ['乌云仔'])
        check(f'one edit {typo} stays manual even with a single candidate',
              all(value is None for value in results) and entry.fuzzy and entry.matches == [0]
              and entry.feed('\r') == '乌云仔')
    entry, _ = live_keys('x', register.SHEET_KIND_HOMEWORK, ['乌云仔'])
    check('one unrelated letter does not trigger fuzzy matching', not entry.matches and not entry.fuzzy)
    entry, _ = live_keys('xxz', register.SHEET_KIND_HOMEWORK, ['乌云仔'])
    check('two spelling errors do not suggest an unrelated student', not entry.matches and not entry.fuzzy)
    entry, results = live_keys('wrz', register.SHEET_KIND_HOMEWORK, ['乌云仔', '乌绒仔草'])
    check('a normal prefix suppresses every fuzzy candidate',
          not entry.fuzzy and entry.matches == [1] and all(value is None for value in results)
          and entry.feed('\r') == '乌绒仔草')
    check('sheet and write matching remain exact rather than silently accepting a typo',
          register._match_students(fuzzy_initials, 'wrz', fuzzy_names) == [])

    entry, results = live_keys('wrz95', names=fuzzy_names)
    check('a fuzzy grade does not automatically commit when the score reaches 95',
          all(value is None for value in results) and entry.fuzzy and entry.text == 'wrz95'
          and entry.matches == [0, 1])
    check('fuzzy candidates remain selectable after typing the score',
          entry.feed('down') is None and entry.feed('\r') == '乌云紫95')
    entry, results = live_keys('wrz150', names=['乌云仔'])
    check('even a unique fuzzy candidate with 150 points requires Enter',
          all(value is None for value in results) and entry.feed('\r') == '乌云仔150')
    entry, results = live_keys('wrz\r', names=['乌云仔'])
    check('Enter confirms a fuzzy name without inventing a grade',
          all(value is None for value in results) and entry.text == '乌云仔' and not entry.fuzzy
          and entry.feed('9') is None and entry.feed('5') == '乌云仔95')
    entry, results = live_keys('wrz9\b', names=fuzzy_names)
    check('erasing a fuzzy score restores the original typo and full candidate list',
          all(value is None for value in results) and entry.text == 'wrz' and entry.fuzzy
          and entry.matches == [0, 1])
    entry, results = live_keys('wrz\b\byz', register.SHEET_KIND_HOMEWORK, ['乌云仔'])
    check('correcting the spelling restores ordinary automatic registration',
          results[-1] == '乌云仔' and not entry.fuzzy)
    entry, results = live_keys('wrz95\x1bzs95', names=fuzzy_names)
    check('Escape clears fuzzy state before the next normal grade',
          results[-1] == '张三95' and not entry.fuzzy)
    entry = register._LiveEntry(fuzzy_names, fuzzy_initials, register.SHEET_KIND_HOMEWORK, [1, 0, 2])
    results = [entry.feed(key) for key in 'wrz']
    check('fuzzy homework candidates retain historical submission ordering',
          entry.matches == [1, 0] and all(value is None for value in results)
          and entry.feed('\r') == '乌云紫')
    entry = register._LiveEntry(['太阳花'], [{'svae'}], register.SHEET_KIND_HOMEWORK)
    results = [entry.feed(key) for key in 'save\r']
    check('a command wins even when its spelling resembles a student alias',
          results[-1] == 'save' and all(value is None for value in results[:-1]))

    fuzzy_wb = openpyxl.Workbook()
    fuzzy_ws = fuzzy_wb.active
    fuzzy_ws.title = '示例表'
    fuzzy_ws.append(['姓名'])
    for name in fuzzy_names:
        fuzzy_ws.append([name])
    fuzzy_sheets = [('示例表', fuzzy_ws, fuzzy_names, fuzzy_initials, [2, 3, 4])]
    with patch.object(register.sys.stdin, 'isatty', return_value=False), \
            patch.object(register.sys, 'stdout', io.StringIO()), patch('builtins.input', return_value='2') as choose:
        corrected = register._correct_entry('wrz95', 95, fuzzy_sheets)
    check('line-based fuzzy correction preserves the score and selected name',
          corrected == '乌云紫95' and choose.call_count == 1)
    with patch.object(register.sys.stdin, 'isatty', return_value=False), \
            patch.object(register.sys, 'stdout', io.StringIO()), patch('builtins.input', return_value=''):
        corrected = register._correct_entry('wrz95', 95, fuzzy_sheets)
    check('an empty correction line skips a fuzzy suggestion without choosing it', corrected == '')
    with patch.object(register.sys.stdin, 'isatty', return_value=False), \
            patch.object(register.sys, 'stdout', io.StringIO()), patch('builtins.input', return_value='zs'):
        corrected = register._correct_entry('wrz95', 95, fuzzy_sheets)
    check('retyping a different name still works during fuzzy correction', corrected == 'zs95')
    keys = iter(['\xe0', 'P', '\r'])
    with patch.object(register, '_USE_VT', True), patch.object(register.sys.stdin, 'isatty', return_value=True), \
            patch.object(register.sys, 'stdout', io.StringIO()) as screen, \
            patch.object(register, '_getch', side_effect=lambda: next(keys)), patch('builtins.input') as line_input:
        corrected = register._correct_entry('wrz95', 95, fuzzy_sheets)
    check('first-entry fuzzy correction shows choices and requires keyboard confirmation',
          corrected == '乌云紫95' and line_input.call_count == 0 and '乌云仔' in screen.getvalue())
    fuzzy_ws.cell(2, 2).value = 0
    with patch.object(register.sys.stdin, 'isatty', return_value=False), \
            patch.object(register.sys, 'stdout', io.StringIO()) as screen, \
            patch('builtins.input', return_value='1'):
        corrected = register._correct_entry('wrz95', 95, fuzzy_sheets,
                                            dict(sheet='示例表', kind=register.SHEET_KIND_EXAM, col=2))
    check('line-based fuzzy correction also excludes a student already registered with zero',
          corrected == '乌云紫95' and '乌云仔' not in screen.getvalue())
    fuzzy_wb.close()

    with tempfile.TemporaryDirectory(prefix='_test_fuzzy_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'first_fuzzy_grade', ('乌云仔', '张三'))
        run_cli('first fuzzy grade is confirmed before locating the sheet', tmp_case,
                '成绩\nwrz95\n1\nzs88\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('first fuzzy grade and following normal grade save to the right rows',
                  [wb_case['示例表'].cell(row, 2).value for row in (2, 3)] == [95, 88]
                  and not os.path.exists(tmp_case + '.register.json'))
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'next_fuzzy_grade', ('乌云仔', '张三'))
        run_cli('one fuzzy entry is confirmed after an earlier valid grade', tmp_case,
                '成绩\nzs88\nwrz95\n1\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('earlier valid grade and later confirmed fuzzy grade are both retained',
                  [wb_case['示例表'].cell(row, 2).value for row in (2, 3)] == [95, 88])
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'fuzzy_missing_exam', ('乌云仔', '张三'))
        wb_case = openpyxl.load_workbook(tmp_case)
        wb_case['示例表'].cell(1, 2).value = '旧作业'
        wb_case['示例表'].cell(2, 2).value = 1
        wb_case.save(tmp_case)
        wb_case.close()
        unchanged = Path(tmp_case).read_bytes()
        p = run_cli('a confirmed fuzzy name still reports a missing grade sheet', tmp_case,
                    '成绩\nwrz95\n1\nsave\n')
        check('fuzzy correction does not bypass sheet type checks or create a correction loop',
              '未找到匹配的成绩表' in p.stdout and Path(tmp_case).read_bytes() == unchanged
              and not os.path.exists(tmp_case + '.register.json'))

    print("\n--- Clear confirmation and remaining candidates ---")

    with tempfile.TemporaryDirectory(prefix='_test_confirmation_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'clear_typo')
        unchanged = Path(tmp_case).read_bytes()
        p = run_cli('a mistyped clear response stays in the confirmation step', tmp_case,
                    '作业\nzs\nclear\nt\ny\nn\n')
        check('clear accepts the later y without treating either response as a name',
              '已清空' in p.stdout and '请重输姓名' not in p.stdout
              and '已跳过' not in p.stdout and Path(tmp_case).read_bytes() == unchanged
              and not os.path.exists(tmp_case + '.register.json'))

        tmp_case = make_cli_workbook(cli_dir, 'clear_typo_decline')
        p = run_cli('an invalid response containing y does not clear records', tmp_case,
                    '作业\nzs\nclear\nmaybe\nn\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('declining after an invalid response keeps the original registration',
                  wb_case['示例表'].cell(2, 2).value == 1 and '已清空' not in p.stdout
                  and '请重输姓名' not in p.stdout)
        finally:
            wb_case.close()

    print("\n--- Names with trailing marks and consistent input ---")

    marked_names = ['张三', '张三*', '张三（1）', '张三①']
    marked_initials = [register.get_initials_set(name) for name in marked_names]
    check('trailing marks and parenthesized notes do not change initials',
          all(initials == {'zs'} for initials in marked_initials))
    check('the bare Chinese name retains every differently marked student',
          register._match_students(marked_initials, '张三', marked_names) == [0, 1, 2, 3])
    check('an explicitly marked Chinese name identifies its own student',
          register._match_students(marked_initials, '张三（1）', marked_names) == [2])
    check('annotations preserve a genuine middle dot in the name',
          register.get_initials_set('海盐·冰淇淋（转入）') == register.get_initials_set('海盐·冰淇淋'))
    for selected_index in range(len(marked_names)):
        entry, results = live_keys('zs95', names=marked_names)
        for _ in range(selected_index):
            entry.feed('down')
        result = entry.feed('\r')
        target, score, kind = register.parse_entry(result.strip())
        check('marked grade remains ambiguous until Enter and preserves selection ' + str(selected_index),
              all(value is None for value in results) and score == 95
              and register._match_students(marked_initials, target, marked_names) == [selected_index])
        entry, results = live_keys('张三', register.SHEET_KIND_HOMEWORK, marked_names)
        for _ in range(selected_index):
            entry.feed('down')
        target, _, _ = register.parse_entry(entry.feed('\r').strip())
        check('marked homework preserves the displayed student selection ' + str(selected_index),
              all(value is None for value in results)
              and register._match_students(marked_initials, target, marked_names) == [selected_index])
    for marked_name in marked_names[1:]:
        entry, results = live_keys('zs95', names=[marked_name])
        target, score, _ = register.parse_entry(results[-1])
        check('unique marked student can register an integer grade: ' + marked_name,
              results[-1] == marked_name + '95' and score == 95
              and register._match_students([{'zs'}], target, [marked_name]) == [0])
        entry, results = live_keys(marked_name, register.SHEET_KIND_HOMEWORK, [marked_name])
        check('typing a full marked homework name does not leave its suffix behind: ' + marked_name,
              all(value is None for value in results[:-1]) and results[-1] == marked_name)
        entry, results = live_keys('张三', register.SHEET_KIND_HOMEWORK, [marked_name])
        check('a bare name can still confirm the unique marked student with Enter: ' + marked_name,
              all(value is None for value in results) and entry.feed('\r') == marked_name)
    entry, results = live_keys(['z', 's', 'down', '\r', '9', '5'], names=marked_names)
    target, _, _ = register.parse_entry(results[-1])
    check('selecting a marked name before its grade does not reopen ambiguity',
          results[-1] == '张三*95' and register._match_students(marked_initials, target, marked_names) == [1])

    with tempfile.TemporaryDirectory(prefix='_test_input_consistency_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'first_arrows', ('竹子叶', '竹子云'))
        output = io.StringIO()
        inputs = iter(['zzy95', 'save'])
        def first_reader(sheets, active, refresh=None):
            register._USE_VT = True
            return next(inputs)
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=True), \
                patch.object(register.sys, 'stdout', output), \
                patch('builtins.input', side_effect=['成绩', '']), \
                patch.object(register, '_getch', side_effect=['\xe0', 'P', '\r']), \
                patch.object(register, '_read_registration', side_effect=first_reader):
            register.main()
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('the first ambiguous grade uses arrow keys and Enter without losing the score',
                  wb_case['示例表'].cell(2, 2).value is None and wb_case['示例表'].cell(3, 2).value == 95
                  and '格式有误' not in output.getvalue() and '已跳过' not in output.getvalue())
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'integer_only')
        run_cli('first entries reject decimal and out-of-range grades', tmp_case,
                '成绩\nzs151\nzs9.5\nzs95\nls94.5\nls150\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('invalid first and later grades create no record before valid integers',
                  wb_case['示例表'].cell(2, 2).value == 95 and wb_case['示例表'].cell(3, 2).value == 150)
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'marked_rows', marked_names)
        run_cli('marked students keep separate registration rows', tmp_case,
                '成绩\nzs95\n2\n张三88\n1\nzs89\n2\nzs90\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('initials and bare names never silently merge marked students',
                  [wb_case['示例表'].cell(row, 2).value for row in range(2, 6)] == [88, 95, 90, 89])
        finally:
            wb_case.close()

    print("\n--- Paused task identity and concise status ---")
    paused_wb = openpyxl.Workbook()
    paused_ws = paused_wb.active
    paused_ws.title = '示例表'
    paused_ws.append(['姓名', '练习', '练习'])
    paused_ws.append(['张三', 1, 1])
    paused_ws.append(['李四', None, None])
    register._write_meta(paused_wb, '示例表', 3, '练习', register._calc_digest(paused_ws, 3))
    with patch.object(register, 'choose_option', side_effect=AssertionError('unnecessary choice')):
        resumed = register._pending_task(paused_wb, register._scan_sheets(paused_wb))
        check('identical task headers and contents resume the saved column without asking', resumed['col'] == 3)
        paused_ws['C3'] = 1
        resumed = register._pending_task(paused_wb, register._scan_sheets(paused_wb))
        check('external registration does not redirect a paused task into the historical column', resumed['col'] == 3)
        paused_ws['D1'] = '下一次'
        paused_ws['D2'] = 1
        resumed = register._pending_task(paused_wb, register._scan_sheets(paused_wb))
        check('a later differently named task does not invalidate the known pending column', resumed['col'] == 3)
    paused_wb.close()

    output = io.StringIO()
    with patch.object(register.sys, 'stdout', output):
        register.show_status(['张三', '李四'], {0, 1}, '成绩', {0: 0, 1: 95})
    check('grade status displays each recorded score including zero',
          '张三 0分' in output.getvalue() and '李四 95分' in output.getvalue())
    output = io.StringIO()
    with patch.object(register.sys, 'stdout', output):
        register.show_status(['张三', '李四'], {0}, '作业')
    check('homework status shows only registered names without extra initials or scores',
          '张三' in output.getvalue() and '李四' not in output.getvalue()
          and '(zs)' not in output.getvalue() and '分' not in output.getvalue())

    historical_wb = openpyxl.Workbook()
    historical_ws = historical_wb.active
    historical_ws.append(['姓名', '已有成绩'])
    historical_ws.append(['张三', 95.5])
    historical_ws.append(['李四', 94.5])
    output = io.StringIO()
    with patch.object(register.sys, 'stdout', output):
        register._print_final_stats(historical_ws, ['张三', '李四'], [2, 3], 2,
                                    'existing.xlsx', '已有成绩', historical_ws.title, register.SHEET_KIND_EXAM)
    check('historical decimal scores retain accurate final statistics',
          '最高分: 95.5（张三）' in output.getvalue() and '平均分: 95.0' in output.getvalue())
    historical_wb.close()

    print("\n--- Live input after external workbook updates ---")

    def refresh_sheets(names, recorded=()):
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = '成绩'
        sheet.append(['姓名', '上次', '本次'])
        for name in names:
            sheet.append([name, 90, 80 if name in recorded else None])
        return register._scan_sheets(workbook)

    def refreshed_input(names, keys, changed_at=0, updated=None, fail_at=0):
        original = refresh_sheets(names)
        active = {'sheet': '成绩', 'col': 3, 'kind': register.SHEET_KIND_EXAM}
        count = 0

        def refresh():
            nonlocal count
            count += 1
            if count == fail_at:
                raise OSError('temporary read failure')
            return (updated, active) if count == changed_at else None

        with patch.object(register.sys.stdin, 'isatty', return_value=True), \
                patch.object(register, '_USE_VT', True), \
                patch.object(register, '_getch', side_effect=list(keys) + [EOFError]), \
                patch.object(register, '_draw_live_entry'):
            try:
                result = register._read_registration(original, active, refresh)
            except EOFError:
                result = None
        return result, count


    result, count = refreshed_input(['张三'], 'zs95')
    check('unchanged workbook needs only one lightweight refresh check per key', result == '张三95' and count == 4)
    result, _ = refreshed_input(['张三'], 'zs95\r', fail_at=4)
    check('a temporary refresh failure cannot drop a score digit', result == '张三95')
    result, _ = refreshed_input(['竹子叶'], 'zzy95', changed_at=5,
                                updated=refresh_sheets(['竹子叶', '竹子云']))
    check('a new candidate during score input prevents automatic registration', result is None)
    original = refresh_sheets(['竹子叶'])
    updated = refresh_sheets(['竹子叶', '竹子云'])
    count = 0
    def refresh_first():
        nonlocal count
        count += 1
        return (updated, None) if count == 5 else None
    with patch.object(register.sys.stdin, 'isatty', return_value=True), patch.object(register, '_USE_VT', True), \
            patch.object(register, '_getch', side_effect=list('zzy95') + ['\xe0', 'P', '\r']), \
            patch.object(register, '_draw_live_entry'):
        result = register._read_registration(original, None, refresh_first)
    check('first grade refreshes external roster changes and confirms the selected candidate', result == '竹子云95')
    result, _ = refreshed_input(['竹子叶'], list('zzy95') + ['\xe0', 'P', '\r'], changed_at=5,
                                updated=refresh_sheets(['竹子叶', '竹子云']))
    check('refreshed candidates retain the original initials and score for selection', result == '竹子云95')
    result, _ = refreshed_input(['竹子叶', '竹子云'], list('zzy95') + ['\xe0', 'P', '\r'], changed_at=7,
                                updated=refresh_sheets(['竹子鱼', '竹子叶', '竹子云']))
    check('an arrow-selected student remains selected after an unrelated roster update', result == '竹子云95')
    for text, moment in [('zzy95\r', 6), ('zzy95', 4)]:
        result, _ = refreshed_input(['竹子叶', '竹子云'], text, changed_at=moment,
                                    updated=refresh_sheets(['竹子叶', '竹子云'], ['竹子叶']))
        check('a removed highlighted student cannot silently select a replacement ' + str(moment), result is None)
        result, _ = refreshed_input(['竹子叶', '竹子云'], text + '\r', changed_at=moment,
                                    updated=refresh_sheets(['竹子叶', '竹子云'], ['竹子叶']))
        check('the replacement can be confirmed after its updated candidate is shown ' + str(moment), result == '竹子云95')

    print("\n--- Save waits for Excel without losing registration ---")

    with tempfile.TemporaryDirectory(prefix='_test_save_wait_', dir='.') as cli_dir:
        tmp_case = make_cli_workbook(cli_dir, 'unlock_then_save')
        wb_case = openpyxl.load_workbook(tmp_case)
        wb_case['示例表'].cell(1, 2).value = '历史成绩'
        wb_case['示例表'].cell(2, 2).value = 90
        wb_case.save(tmp_case)
        wb_case.close()
        original_save = register.safe_save
        wait_state = {'attempts': 0, 'locked': False, 'waits': 0}
        def save_after_unlock(*args, **kwargs):
            wait_state['attempts'] += 1
            if wait_state['attempts'] <= 2:
                wait_state['locked'] = True
                raise PermissionError('Excel is using the workbook')
            return original_save(*args, **kwargs)
        def release_workbook(_):
            wait_state['waits'] += 1
            if wait_state['waits'] == 1:
                external = openpyxl.load_workbook(tmp_case)
                external['示例表'].cell(3, 2).value = 77
                external.save(tmp_case)
                external.close()
            wait_state['locked'] = False
        output = io.StringIO()
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=False), \
                patch.object(register.sys, 'stdout', output), \
                patch('builtins.input', return_value='本次成绩'), \
                patch.object(register, '_read_registration', side_effect=['zs95', 'save']), \
                patch.object(register, 'safe_save', side_effect=save_after_unlock), \
                patch.object(register, '_file_is_locked', side_effect=lambda _: wait_state['locked']), \
                patch.object(register.time, 'sleep', side_effect=release_workbook):
            register.main()
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('save automatically retries after each lock release without requesting another command',
                  wait_state['attempts'] == 3 and wait_state['waits'] == 2
                  and wb_case['示例表'].cell(2, 3).value == 95)
            check('save waiting shows one concise message even if the workbook is briefly locked again',
                  output.getvalue().count('请关闭 Excel 中的表格') == 1)
            check('automatic save merges changes made externally while waiting and completes the task',
                  wb_case['示例表'].cell(3, 2).value == 77 and register._read_meta(wb_case) == []
                  and not os.path.exists(tmp_case + '.register.json'))
        finally:
            wb_case.close()

        for failure in (PermissionError('read-only destination'), OSError('disk failure'),
                        RuntimeError('unrelated save failure')):
            tmp_case = make_cli_workbook(cli_dir, 'non_lock_' + type(failure).__name__)
            original_bytes = Path(tmp_case).read_bytes()
            output = io.StringIO()
            with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                    patch.object(register.sys.stdin, 'isatty', return_value=False), \
                    patch.object(register.sys, 'stdout', output), \
                    patch('builtins.input', return_value='成绩'), \
                    patch.object(register, '_read_registration', side_effect=['zs95', 'save', 'status', EOFError]), \
                    patch.object(register, 'safe_save', side_effect=failure), \
                    patch.object(register, '_file_is_locked', return_value=False), \
                    patch.object(register.time, 'sleep', side_effect=AssertionError('must not wait for a non-lock error')):
                register.main()
            progress = json.loads(Path(tmp_case + '.register.json').read_text(encoding='utf-8'))
            check('non-lock failure returns to input and keeps recoverable progress: ' + type(failure).__name__,
                  '未写入 Excel，进度已保留' in output.getvalue() and '张三 95分' in output.getvalue()
                  and '请关闭 Excel 中的表格' not in output.getvalue()
                  and any(item['name'] == '张三' and item['new'] == 95 for item in progress['changes'])
                  and Path(tmp_case).read_bytes() == original_bytes)

        for command in ('stop', 'new'):
            tmp_case = make_cli_workbook(cli_dir, 'no_wait_' + command)
            output = io.StringIO()
            with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                    patch.object(register.sys.stdin, 'isatty', return_value=False), \
                    patch.object(register.sys, 'stdout', output), \
                    patch('builtins.input', return_value='成绩') as task_input, \
                    patch.object(register, '_read_registration', side_effect=['zs95', command, EOFError]), \
                    patch.object(register, 'safe_save', side_effect=PermissionError('Excel is using the workbook')), \
                    patch.object(register, '_file_is_locked', side_effect=AssertionError('only save should check the lock')), \
                    patch.object(register.time, 'sleep', side_effect=AssertionError('temporary exit must not wait')):
                register.main()
            progress = json.loads(Path(tmp_case + '.register.json').read_text(encoding='utf-8'))
            check(command + ' does not enter the automatic save wait or discard the current task',
                  '请关闭 Excel 中的表格' not in output.getvalue() and task_input.call_count == 1
                  and progress['task'] == '成绩'
                  and any(item['name'] == '张三' and item['new'] == 95 for item in progress['changes']))

        tmp_case = make_cli_workbook(cli_dir, 'interrupt_wait')
        original_bytes = Path(tmp_case).read_bytes()
        output = io.StringIO()
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=False), \
                patch.object(register.sys, 'stdout', output), \
                patch('builtins.input', return_value='成绩'), \
                patch.object(register, '_read_registration', side_effect=['zs95', 'save']), \
                patch.object(register, 'safe_save', side_effect=PermissionError('Excel is using the workbook')), \
                patch.object(register, '_file_is_locked', return_value=True), \
                patch.object(register.time, 'sleep', side_effect=KeyboardInterrupt) as sleep_wait:
            register.main()
        progress = json.loads(Path(tmp_case + '.register.json').read_text(encoding='utf-8'))
        check('interrupting an automatic save wait exits promptly with the registration still recoverable',
              sleep_wait.call_count == 1 and output.getvalue().count('请关闭 Excel 中的表格') == 1
              and any(item['name'] == '张三' and item['new'] == 95 for item in progress['changes'])
              and Path(tmp_case).read_bytes() == original_bytes)

    print("\n--- Resumed registration display ---")

    with tempfile.TemporaryDirectory(prefix='_test_resume_display_', dir='.') as cli_dir:
        students = ('张三', '李四', '娃娃*', '赵六')
        for kind, suffix in (('作业', ''), ('成绩', '95')):
            tmp_case = make_cli_workbook(cli_dir, 'ordered_' + kind, students)
            run_cli(kind + ' pauses entries made out of roster order with an undo', tmp_case,
                    f'{kind}\nls{suffix}\nzs{suffix}\nundo\nww{suffix}\nzs{suffix}\nstop\n')
            p = run_cli(kind + ' reopens the prior display and adds another entry', tmp_case,
                        f'zl{suffix}\nstop\n')
            prefix = p.stdout.split('> ', 1)[0]
            expected = ''.join(f'{name}{" 95分" if suffix else ""}  已登记 {count} 人\n'
                               for count, name in enumerate(('李四', '娃娃*', '张三'), 1))
            check(kind + ' restores successful entries in their actual order after undo', expected in prefix)
            check(kind + ' does not show an unregistered list or replay input commands',
                  '赵六' not in prefix and '未登记' not in prefix and 'undo\n' not in prefix)
            p = run_cli(kind + ' resumes a second time and saves', tmp_case, 'save\n')
            prefix = p.stdout.split('> ', 1)[0]
            check(kind + ' preserves the full order across multiple sessions',
                  expected + f'赵六{" 95分" if suffix else ""}  已登记 4 人\n' in prefix)
            wb_case = openpyxl.load_workbook(tmp_case)
            try:
                check(kind + ' replay leaves final Excel values intact and finishes normally',
                      [wb_case['示例表'].cell(row, 2).value for row in range(2, 6)] == [95 if suffix else 1] * 4
                      and register._read_meta(wb_case) == [] and not os.path.exists(tmp_case + '.register.json'))
            finally:
                wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'checkpoint_order', students)
        wb_case = openpyxl.load_workbook(tmp_case)
        col = register.create_homework_column(wb_case['示例表'], '测验')
        store = register.ProgressStore(tmp_case)
        store.begin(wb_case, '示例表', col, '测验', register.SHEET_KIND_EXAM, created=True)
        for row, score in ((4, 0), (2, 95), (3, 1)):
            wb_case['示例表'].cell(row, col).value = score
            store.checkpoint(wb_case)
        wb_case.close()
        p = run_cli('resume unsaved checkpoints and finish', tmp_case, 'save\n')
        prefix = p.stdout.split('> ', 1)[0]
        check('abrupt-exit checkpoints restore input order including zero and one-point scores',
              '娃娃* 0分  已登记 1 人\n张三 95分  已登记 2 人\n李四 1分  已登记 3 人\n' in prefix)

        tmp_case = make_cli_workbook(cli_dir, 'external_resume_order', students)
        run_cli('pause before external edits', tmp_case, '测验\nww0\nls95\nzs90\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        ws_case = wb_case['示例表']
        ws_case.cell(3, 2).value = None
        ws_case.cell(2, 2).value = 88
        ws_case.cell(5, 2).value = 70
        ws_case.move_range('A4:B4', rows=2)
        wb_case.save(tmp_case)
        wb_case.close()
        p = run_cli('resume display merges the current workbook', tmp_case, 'save\n')
        prefix = p.stdout.split('> ', 1)[0]
        check('resume uses latest values, removes cleared entries and keeps order after row moves',
              '娃娃* 0分  已登记 1 人\n张三 88分  已登记 2 人\n赵六 70分  已登记 3 人\n' in prefix
              and '李四' not in prefix and '90分' not in prefix)

        for legacy in ('workbook', 'sidecar'):
            tmp_case = make_cli_workbook(cli_dir, 'legacy_' + legacy, students)
            wb_case = openpyxl.load_workbook(tmp_case)
            ws_case = wb_case['示例表']
            col = register.create_homework_column(ws_case, '旧进度')
            if legacy == 'sidecar':
                store = register.ProgressStore(tmp_case)
                store.begin(wb_case, '示例表', col, '旧进度', register.SHEET_KIND_EXAM, created=True)
            ws_case.cell(2, col).value = 90
            ws_case.cell(4, col).value = 0
            if legacy == 'sidecar':
                store.checkpoint(wb_case)
                data = json.loads(Path(store.sidecar).read_text(encoding='utf-8'))
                data.pop('order')
                Path(store.sidecar).write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
            else:
                register._set_sheet_kind(wb_case, '示例表', register.SHEET_KIND_EXAM, '旧进度', col)
                register._write_meta(wb_case, '示例表', col, '旧进度', register._calc_digest(ws_case, col))
                meta = wb_case[register.META_SHEET]
                order_col = next(c for c in range(1, meta.max_column + 1) if meta.cell(1, c).value == 'register_order')
                meta.delete_cols(order_col)
                wb_case.save(tmp_case)
            wb_case.close()
            p = run_cli('old ' + legacy + ' progress resumes without order metadata', tmp_case, 'save\n')
            prefix = p.stdout.split('> ', 1)[0]
            check('old ' + legacy + ' progress falls back to roster order without extra questions',
                  '张三 90分  已登记 1 人\n娃娃* 0分  已登记 2 人\n' in prefix and '(y/n)' not in prefix)

    print("\n--- Persistent undo history ---")

    with tempfile.TemporaryDirectory(prefix='_test_undo_history_', dir='.') as cli_dir:
        for kind, entries in (('作业', 'ls\nzs\nww'), ('成绩', 'ls0\nzs95\nww1')):
            tmp_case = make_cli_workbook(cli_dir, 'resume_undo_' + kind, ('张三', '李四', '王五'))
            run_cli(kind + ' pauses with an ordered undo history', tmp_case, f'{kind}\n{entries}\nstop\n')
            p = run_cli(kind + ' resumes and undoes the last entry', tmp_case, 'undo\nstop\n')
            check(kind + ' restores the last operation rather than roster order',
                  '已撤销 王五' in p.stdout and '无可撤销记录' not in p.stdout)
            p = run_cli(kind + ' resumes again and undoes the preceding entry', tmp_case, 'undo\nsave\n')
            wb_case = openpyxl.load_workbook(tmp_case)
            try:
                check(kind + ' keeps earlier records and does not resurrect undone entries',
                      '已撤销 张三' in p.stdout
                      and [wb_case['示例表'].cell(row, 2).value for row in (2, 3, 4)] == [None, 0 if kind == '成绩' else 1, None])
            finally:
                wb_case.close()
            p = run_cli(kind + ' starts a fresh task without completed-task undo history', tmp_case,
                        f'新登记\nundo\n{"zs90" if kind == "成绩" else "zs"}\nsave\n')
            check(kind + ' completed history cannot leak into a new task', '无可撤销记录' in p.stdout)

        tmp_case = make_cli_workbook(cli_dir, 'crash_undo')
        original_bytes = Path(tmp_case).read_bytes()
        output = io.StringIO()
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=False), \
                patch.object(register.sys, 'stdout', output), \
                patch('builtins.input', return_value='成绩'), \
                patch.object(register, '_read_registration', side_effect=['ls0', 'zs95', SystemExit]):
            try:
                register.main()
            except SystemExit:
                pass
        progress = json.loads(Path(tmp_case + '.register.json').read_text(encoding='utf-8'))
        check('each acknowledged entry persists its undo history before any final save',
              Path(tmp_case).read_bytes() == original_bytes
              and progress['history'][-2:] == [[3, None, '李四', 0], [2, None, '张三', 95]])
        p = run_cli('undo after abrupt termination', tmp_case, 'undo\nstop\n')
        check('checkpoint recovery restores undo', '已撤销 张三' in p.stdout)
        p = run_cli('undo zero after another restart', tmp_case, 'undo\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('zero-point entries remain undoable across restarts',
                  '已撤销 李四' in p.stdout and all(wb_case['示例表'].cell(row, 2).value is None for row in (2, 3)))
        finally:
            wb_case.close()

        for mode in ('unrelated', 'row_move', 'external_entry'):
            tmp_case = make_cli_workbook(cli_dir, 'live_undo_' + mode, ('张三', '李四', '王五'))
            wb_case = openpyxl.load_workbook(tmp_case)
            wb_case['示例表'].cell(1, 2).value = '历史成绩'
            wb_case['示例表'].cell(2, 2).value = 80
            wb_case.save(tmp_case)
            wb_case.close()
            commands = iter(['ls90', 'zs95', 'undo', 'save'])
            def read_after_external_edit(*args):
                command = next(commands)
                if command == 'undo':
                    external = openpyxl.load_workbook(tmp_case)
                    sheet = external['示例表']
                    sheet.cell(3, 2).value = 89
                    if mode == 'row_move':
                        sheet.cell(2, 1).value, sheet.cell(3, 1).value = '李四', '张三'
                    if mode == 'external_entry':
                        sheet.cell(1, 4).value = '外部记录'
                        sheet.cell(4, 4).value = 77
                    external.save(tmp_case)
                    external.close()
                return command
            output = io.StringIO()
            with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                    patch.object(register.sys.stdin, 'isatty', return_value=False), \
                    patch.object(register.sys, 'stdout', output), \
                    patch('builtins.input', return_value='成绩'), \
                    patch.object(register, '_read_registration', side_effect=read_after_external_edit):
                register.main()
            wb_case = openpyxl.load_workbook(tmp_case)
            try:
                sheet = wb_case['示例表']
                col = next(c for c in range(2, sheet.max_column + 1) if sheet.cell(1, c).value == '成绩')
                values = {sheet.cell(r, 1).value: sheet.cell(r, col).value for r in range(2, 5)}
                check('external save retains undo and targets the same student: ' + mode,
                      '已撤销 张三' in output.getvalue() and '无可撤销记录' not in output.getvalue()
                      and values == {'张三': None, '李四': 90, '王五': None}
                      and sheet.cell(3, 2).value == 89)
                if mode == 'external_entry':
                    check('undo leaves unrelated external records intact', sheet.cell(4, 4).value == 77)
            finally:
                wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'conflicting_undo')
        run_cli('prepare completed entries for conflicting undo', tmp_case, '成绩\nls90\nzs95\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        wb_case['示例表'].cell(2, 2).value = 88
        wb_case.save(tmp_case)
        wb_case.close()
        p = run_cli('do not undo an externally changed score', tmp_case, 'undo\nstop\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('one undo never overwrites an external edit or silently undoes an earlier student',
                  '张三已在表格中变更，未撤销' in p.stdout
                  and [wb_case['示例表'].cell(row, 2).value for row in (2, 3)] == [88, 90])
        finally:
            wb_case.close()
        p = run_cli('continue with earlier undo history after a conflict', tmp_case, 'undo\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('earlier valid history remains available after a conflicting entry is skipped',
                  '已撤销 李四' in p.stdout and [wb_case['示例表'].cell(row, 2).value for row in (2, 3)] == [88, None])
        finally:
            wb_case.close()

        tmp_case = make_cli_workbook(cli_dir, 'failed_undo_checkpoint')
        run_cli('prepare undo checkpoint failure', tmp_case, '成绩\nls90\nzs95\nstop\n')
        original_write = register.ProgressStore._write
        failure = {'armed': False}
        commands = iter(['undo', 'stop'])
        def arm_undo_failure(*args):
            command = next(commands)
            failure['armed'] = command == 'undo'
            return command
        def fail_undo_write(store, data=None):
            if failure['armed']:
                failure['armed'] = False
                raise OSError('test checkpoint failure')
            return original_write(store, data)
        with patch.object(register.sys, 'argv', ['register.py', tmp_case]), \
                patch.object(register.sys.stdin, 'isatty', return_value=False), \
                patch.object(register.sys, 'stdout', io.StringIO()), \
                patch.object(register, '_read_registration', side_effect=arm_undo_failure), \
                patch.object(register.ProgressStore, '_write', fail_undo_write):
            register.main()
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('failed undo checkpoint rolls back the cell value', wb_case['示例表'].cell(2, 2).value == 95)
        finally:
            wb_case.close()
        p = run_cli('retry undo after checkpoint failure and restart', tmp_case, 'undo\nsave\n')
        wb_case = openpyxl.load_workbook(tmp_case)
        try:
            check('failed undo checkpoint does not consume persisted history',
                  '已撤销 张三' in p.stdout and [wb_case['示例表'].cell(row, 2).value for row in (2, 3)] == [None, 90])
        finally:
            wb_case.close()

    print(f"{passed} checks passed, {len(errors)} failed")
    if errors:
        raise AssertionError("\n".join(errors))


def test_gradebook():
    with tempfile.TemporaryDirectory() as folder, chdir(folder):
        run_checks()


if __name__ == '__main__':
    test_gradebook()
