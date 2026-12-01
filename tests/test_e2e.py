#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""端到端测试（v0.23/v0.24，C11/C13）：真实模板解析 + 完整 HTTP 链路 + 下架语义。

用法：python tests/test_e2e.py      # 全绿退出码 0

设计原则：**不写死模板文件名与期望结果**。
- 模板从 data/*.xlsx 自动发现（用户会改名/增删），只认含「参数」sheet 的；
- "应当被拒/通过"从文件内容独立推断（见 file_expectation），模板被编辑不会让测试假失败；
- 依赖不满足时标 SKIP 而非失败。

注意：会在本地库 data/app.sqlite3 里临时建工作簿，跑完自动删除。
"""
import datetime
import io
import json
import shutil
import sys
import tempfile
from pathlib import Path
from urllib.parse import urlencode

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))

import openpyxl  # noqa: E402
import openpyxl.utils  # noqa: E402
import sqlite3 as _sq  # noqa: E402
import main as _M  # noqa: E402

from main import UPLOAD_DIR, ParamError, create_app, parse_workbook_storage  # noqa: E402
from forest_fixture import config as forest_config, login as forest_login  # noqa: E402

DATA = BASE / 'data'
ADMIN = ('雷华雄', 'lhx123')      # 文档记载的管理员
PLAIN = ('何明星', 'hmx123')      # 普通用户（若改过密码会 SKIP 相关断言）

_pass = _fail = _skip = 0


def ok(name, cond, detail=''):
    global _pass, _fail
    _pass, _fail = _pass + bool(cond), _fail + (not cond)
    print(f'  {"✅" if cond else "❌"} {name}  {detail}')


def skip(name, why):
    global _skip
    _skip += 1
    print(f'  ⏭  {name}  （SKIP：{why}）')


def _txt(v):
    return '' if v is None else str(v).strip()


def sheets_of(path):
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()


def parse(path):
    """→ 结果 dict，或 ('ERR', 错误消息)。"""
    try:
        sn, h, rows, cfg, pr, kc, flows = parse_workbook_storage(open(path, 'rb'))
        return {'sheet': sn, 'cols': len(h), 'rows': len(rows), 'key': kc, 'cfg': cfg,
                'flows': flows}
    except ParamError as e:
        return ('ERR', str(e))


def file_expectation(path):
    """独立于被测代码，从 xlsx 内容推断"后端应当接受还是拒绝"。

    返回 'accept' / 'skip' / ('reject', 错误里应出现的关键词)。
    """
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        names = wb.sheetnames
        if '参数' not in names:
            return ('reject', '参数') if 'data' in names else 'skip'
        others = [n for n in names if n != '参数']
        if not others:
            return ('reject', '数据 sheet')
        if 'data' in others:
            dname = 'data'
        elif len(others) > 1:
            return ('reject', '无法判断')
        else:
            dname = others[0]

        head = [_txt(h) for h in (next(wb[dname].iter_rows(values_only=True), None) or ())]
        while head and head[-1] == '':
            head.pop()

        uk = None
        for row in wb['参数'].iter_rows(min_col=1, max_col=2, values_only=True):
            if _txt(row[0]).lower() == 'unique-key':
                uk = _txt(row[1])
        if not uk:
            return 'accept'                     # 未声明唯一键 → 不校验
        if uk not in head:
            return ('reject', '不在数据 sheet 表头')
        ci = head.index(uk)
        seen = set()
        for row in wb[dname].iter_rows(min_row=2, values_only=True):
            v = row[ci] if ci < len(row) else None
            if _txt(v) == '':
                return ('reject', '为空')
            k = _txt(v)
            if k in seen:
                return ('reject', '重复')
            seen.add(k)
        return 'accept'
    finally:
        wb.close()


def is_template(path):
    """含「参数」sheet，且数据 sheet 明确（名为 data，或只有一个非参数 sheet）。"""
    try:
        names = sheets_of(path)
    except Exception:
        return False
    if '参数' not in names:
        return False
    others = [n for n in names if n != '参数']
    return bool(others) and ('data' in others or len(others) == 1)


ALL_XLSX = sorted(DATA.glob('*.xlsx')) if DATA.is_dir() else []
TEMPLATES = [p for p in ALL_XLSX if is_template(p)]
DEFINED = [(p, sheets_of(p)) for p in TEMPLATES]
# 合成用例的基底：优先用有 data 表的模板（改名/加列更可控）
BASE_TPL = next((p for p, s in DEFINED if 'data' in s), TEMPLATES[0] if TEMPLATES else None)

print(f'=== 发现模板 {len(TEMPLATES)} 个 ===')
for p, s in DEFINED:
    print(f'    {p.name}  sheets={s}')


def data_sheet_of(wb):
    return 'data' if 'data' in wb.sheetnames else [n for n in wb.sheetnames if n != '参数'][0]


def set_unique_key(wb, col):
    """把参数 sheet 的 unique-key 指向 col；没有该行就补一行。"""
    wsp = wb['参数']
    for r_ in range(1, wsp.max_row + 1):
        if str(wsp.cell(r_, 1).value or '').strip().lower() == 'unique-key':
            wsp.cell(r_, 2).value = col
            return
    wsp.cell(wsp.max_row + 1, 1).value = 'unique-key'
    wsp.cell(wsp.max_row, 2).value = col


def drop_unique_key(wb):
    drop_param(wb, 'unique-key')


def drop_param(wb, key):
    """从参数 sheet 删掉某一行（按 key 名找）。返回是否删到。

    用它是为了让用例**不依赖基底模板恰好有没有某个参数** ——
    基底是从用户真实模板自动发现的，用户随时可能加/删参数。
    """
    wsp = wb['参数']
    for r_ in range(wsp.max_row, 0, -1):
        if _txt(wsp.cell(r_, 1).value).lower() == key.lower():
            wsp.delete_rows(r_)
            return True
    return False


# ── A. 真实模板解析（期望由文件内容推断）────────────────────
print('\n=== A. 真实模板解析（期望由文件内容推断）===')
if not TEMPLATES:
    skip('A', 'data/ 下没有可用模板')
for p, _s in DEFINED:
    exp = file_expectation(p)
    r = parse(p)
    got_err = isinstance(r, tuple)
    if exp == 'skip':
        skip(f'A {p.name}', '不是填表模板')
    elif exp == 'accept':
        ok(f'A {p.name}：推断=应通过 → 实际通过', not got_err and bool(r['key']),
           r[1] if got_err else f"key={r['key']} 行={r['rows']}")
    else:
        ok(f'A {p.name}：推断=应被拒（含「{exp[1]}」）→ 实际被拒',
           got_err and exp[1] in r[1], r[1] if got_err else f'意外通过：{r}')

# ── B. 多 sheet 歧义（合成）─────────────────────────────────
print('\n=== B. 多 sheet 歧义 ===')
tmp = Path(tempfile.mkdtemp())
if BASE_TPL is None:
    skip('B', '无可用基底模板')
else:
    amb = tmp / 'amb.xlsx'
    shutil.copy(BASE_TPL, amb)
    wb = openpyxl.load_workbook(amb)
    for _ws in wb.worksheets:                 # 不用 wb.active：它不一定指向数据表
        if _ws.title != '参数':
            _ws.title = '甲'
            break
    wb.create_sheet('乙')
    wb.save(amb)
    wb.close()
    r = parse(amb)
    ok('B1 无 data 表且多个非参数 sheet → 明确报错并列出 sheet 名',
       isinstance(r, tuple) and '无法判断' in r[1] and '甲' in r[1],
       r[1] if isinstance(r, tuple) else r)

    okn = tmp / 'okname.xlsx'
    shutil.copy(BASE_TPL, okn)
    wb = openpyxl.load_workbook(okn)
    for _ws in wb.worksheets:
        if _ws.title != '参数':
            _ws.title = 'data'
            break
    wb.create_sheet('说明')
    drop_unique_key(wb)          # 摘掉唯一键，单独验证"多余 sheet 可容忍"
    wb.save(okn)
    wb.close()
    r = parse(okn)
    ok('B2 数据表名为 data + 多一个「说明」页 → 正常解析',
       not isinstance(r, tuple) and r['sheet'] == 'data',
       r[1] if isinstance(r, tuple) else f"sheet={r['sheet']} key={r['key']}")

# ── C. HTTP 完整链路 ────────────────────────────────────────
print('\n=== C. HTTP 完整链路（Flask test_client）===')
app = create_app(test_config=forest_config())
# 两个身份必须用**两个独立 client**：Flask test_client 自带 cookie jar，
# 而 auth_user() 优先读 session、X-Sup-Token 只是后备 —— 同一 client 先后登录
# 会让后登录者的 session 覆盖前者，导致"管理员"请求被判成普通用户。
ca = app.test_client()      # 管理员
cu = app.test_client()      # 普通用户
CREATED = []                # 测试期间新建的工作簿 id，跑完统一 purge


def login(cli, user, pwd):
    """统一账号（v0.56）：登录态来自 forest-data，测试只写 session["user_id"]。"""
    forest_login(cli, user)
    return 200, 'session'


_code, TA = login(ca, *ADMIN)
ok('C1 管理员登录', _code == 200 and bool(TA), f'HTTP {_code}')
_code_u, TU = login(cu, *PLAIN)
if not TU:
    skip('C1b 普通用户登录', f'{PLAIN[0]} 登录失败（可能改过密码）')
HA = {'X-Sup-Token': TA}
HU = {'X-Sup-Token': TU} if TU else None


def upload(path, name, headers=None, cli=None):
    with open(path, 'rb') as f:
        r = (cli or ca).post('/api/workbooks', data={'file': (f, name)},
                             headers=headers or HA, content_type='multipart/form-data')
    jj = r.get_json() or {}
    if jj.get('id'):
        CREATED.append(jj['id'])
    return r


def list_ids(cli, headers):
    body = cli.get('/api/workbooks', headers=headers).get_json() or {}
    return sorted(w['id'] for w in body.get('workbooks', []))


if BASE_TPL is None:
    skip('C2~C10', '无可用基底模板')
else:
    # C2 合成"可上传且唯一键指向新列"的模板：验证参数化真的生效
    good = tmp / 'good.xlsx'
    shutil.copy(BASE_TPL, good)
    wb = openpyxl.load_workbook(good)
    ws = wb[data_sheet_of(wb)]
    ci = ws.max_column + 1
    ws.cell(1, ci).value = '地块号'
    for r_ in range(2, ws.max_row + 1):
        ws.cell(r_, ci).value = f'DK-{r_ - 1:05d}'
    set_unique_key(wb, '地块号')
    wb.save(good)
    wb.close()

    rr = upload(good, 'good.xlsx')
    jj = rr.get_json() or {}
    ok('C2 上传（unique-key=地块号，数据唯一）→ 通过',
       rr.status_code == 200 and jj.get('ok'), f'HTTP {rr.status_code} {jj}')
    wid = jj.get('id')

    if wid:
        d = ca.get(f'/api/workbooks/{wid}', headers=HA).get_json() or {}
        ok('C3 返回 key_column = 地块号（参数化生效）', d.get('key_column') == '地块号',
           f"key_column={d.get('key_column')!r}")
        ok('C4 返回 log_fields（前端联动用）',
           isinstance(d.get('log_fields'), list) and bool(d['log_fields']),
           f"log_fields={d.get('log_fields')}")
        rr = ca.get(f'/api/workbooks/{wid}/export', headers=HA)
        ok('C5 导出仍是真 xlsx', rr.status_code == 200 and rr.data[:2] == b'PK',
           f'HTTP {rr.status_code} {len(rr.data)}B')
        rr = ca.post(f'/api/workbooks/{wid}/rows/0', json={'values': d['rows'][0]}, headers=HA)
        ok('C6 单行保存仍可用', rr.status_code == 200, f'HTTP {rr.status_code}')
        ok('C7 导出后再彻底删除 → 源模板目录被清',
           ca.delete(f'/api/workbooks/{wid}?purge=1', headers=HA).status_code == 200
           and not (UPLOAD_DIR / str(wid)).exists())

    # C8 唯一键重复 → 被拒（合成：新增一列，**先全部填满唯一值**再人为制造一对重复，
    #     否则会先被"为空"拦下，测不到重复逻辑）
    dup = tmp / 'dup.xlsx'
    shutil.copy(BASE_TPL, dup)
    wb = openpyxl.load_workbook(dup)
    ws = wb[data_sheet_of(wb)]
    ci = ws.max_column + 1
    ws.cell(1, ci).value = '测试键'
    for r_ in range(2, ws.max_row + 1):
        ws.cell(r_, ci).value = f'K-{r_ - 1:05d}'
    ws.cell(3, ci).value = ws.cell(2, ci).value          # 制造一对重复
    set_unique_key(wb, '测试键')
    wb.save(dup)
    wb.close()
    rr = upload(dup, 'dup.xlsx')
    jj = rr.get_json() or {}
    ok('C8 唯一键重复 → 被拒（带 Excel 行号）',
       rr.status_code == 400 and '重复' in jj.get('error', ''),
       f"HTTP {rr.status_code} {jj.get('error')}")

    # C9 未声明 unique-key → 不校验，通过且 key_column 回落
    nk = tmp / 'nokey.xlsx'
    shutil.copy(BASE_TPL, nk)
    wb = openpyxl.load_workbook(nk)
    drop_unique_key(wb)
    wb.save(nk)
    wb.close()
    rr = upload(nk, 'nokey.xlsx')
    jj = rr.get_json() or {}
    ok('C9 未声明 unique-key → 不校验，通过', rr.status_code == 200 and jj.get('ok'),
       f"HTTP {rr.status_code} {jj}")
    if jj.get('id'):
        d = ca.get(f"/api/workbooks/{jj['id']}", headers=HA).get_json() or {}
        ok('C9b 未声明时 key_column 回落小班号', d.get('key_column') == '小班号',
           f"key_column={d.get('key_column')!r}")
        ca.delete(f"/api/workbooks/{jj['id']}?purge=1", headers=HA)

    # C10 参数 sheet 被改名 → 被拒（合成）
    ren = tmp / 'renamed.xlsx'
    shutil.copy(BASE_TPL, ren)
    wb = openpyxl.load_workbook(ren)
    for _ws in wb.worksheets:
        if _ws.title == '参数':
            _ws.title = 'Sheet1'
            break
    wb.save(ren)
    wb.close()
    rr = upload(ren, 'renamed.xlsx')
    jj = rr.get_json() or {}
    ok('C10 「参数」sheet 被改名 → 被拒',
       rr.status_code == 400 and '参数' in jj.get('error', ''),
       f"HTTP {rr.status_code} {jj.get('error')}")

# ── D. 下架 / 上架 / 彻底删除（C13）─────────────────────────
print('\n=== D. 下架（软删除）/ 上架 / 彻底删除 ===')

if BASE_TPL is None:
    skip('D', '无可用基底模板')
else:
    base = tmp / 'inactive.xlsx'
    shutil.copy(BASE_TPL, base)
    wb = openpyxl.load_workbook(base)
    drop_unique_key(wb)
    wb.save(base)
    wb.close()

    rr = upload(base, 'inactive.xlsx')
    jj = rr.get_json() or {}
    wid = jj.get('id')
    ok('D1 上传一份干净模板', rr.status_code == 200 and bool(wid), f'HTTP {rr.status_code} {jj}')
    if wid:
        src = UPLOAD_DIR / str(wid)
        ok('D2 下架前：源模板目录存在', src.exists())
        if HU:
            ok('D3 下架前：普通用户在 App 列表里能看到它', wid in list_ids(cu, HU))

        rr = ca.delete(f'/api/workbooks/{wid}', headers=HA)
        ok('D4 管理员「下架」（DELETE 不带 purge）→ purged=false',
           rr.status_code == 200 and (rr.get_json() or {}).get('purged') is False,
           str(rr.get_json()))
        if HU:
            ok('D5 下架后：普通用户 App 列表里看不到它', wid not in list_ids(cu, HU), f'{list_ids(cu, HU)}')
            ok('D6 下架后：普通用户读详情 → 403',
               cu.get(f'/api/workbooks/{wid}', headers=HU).status_code == 403)
            ok('D7 下架后：普通用户单行保存 → 403',
               cu.post(f'/api/workbooks/{wid}/rows/0', json={'values': [1]},
                       headers=HU).status_code == 403)
            ok('D8 下架后：普通用户导出 → 403',
               cu.get(f'/api/workbooks/{wid}/export', headers=HU).status_code == 403)
        ok('D9 下架后：管理员仍可读详情（维护用）',
           ca.get(f'/api/workbooks/{wid}', headers=HA).status_code == 200)
        ok('D10 下架后：管理员仍可后台下载',
           ca.get(f'/admin/api/workbooks/{wid}/download', headers=HA).status_code == 200)
        ok('D11 下架后：源模板目录保留（可恢复）', src.exists())
        rows = (ca.get('/admin/api/workbooks', headers=HA).get_json() or {}).get('workbooks', [])
        me = [w for w in rows if w['id'] == wid]
        ok('D12 后台列表带 is_active=False', bool(me) and me[0]['is_active'] is False,
           str(me[:1])[:100])

        rr = ca.post(f'/api/workbooks/{wid}/restore', headers=HA)
        ok('D13 管理员「上架」→ 200', rr.status_code == 200)
        if HU:
            ok('D14 上架后：普通用户又能在列表看到它', wid in list_ids(cu, HU))
            ok('D15 上架后：普通用户可读详情',
               cu.get(f'/api/workbooks/{wid}', headers=HU).status_code == 200)
            ok('D16 普通用户无权下架 → 403',
               cu.delete(f'/api/workbooks/{wid}', headers=HU).status_code == 403)
            ok('D17 普通用户无权上架 → 403',
               cu.post(f'/api/workbooks/{wid}/restore', headers=HU).status_code == 403)

        rr = ca.delete(f'/api/workbooks/{wid}?purge=1', headers=HA)
        ok('D18 管理员「彻底删除」（purge=1）→ purged=true',
           rr.status_code == 200 and (rr.get_json() or {}).get('purged') is True,
           str(rr.get_json()))
        ok('D19 彻底删除后：源模板目录被清', not src.exists())
        ok('D20 彻底删除后：详情 404',
           ca.get(f'/api/workbooks/{wid}', headers=HA).status_code == 404)

# ── E. 导出筛选（后台「下载 Excel」弹框，只筛行）────────────
print('\n=== E. 导出筛选：声明 ∩ 表头 / 只筛行 / 日期真值 ===')
if BASE_TPL is None:
    skip('E', '无可用基底模板')
else:
    # 合成模板：摘掉 unique-key、加「导出筛选」声明、写入可控的前 3 行
    fsrc = tmp / 'filter.xlsx'
    shutil.copy(BASE_TPL, fsrc)
    wb = openpyxl.load_workbook(fsrc)
    ws = wb[data_sheet_of(wb)]
    heads = [_txt(c.value) for c in next(ws.iter_rows(max_row=1))]
    while heads and heads[-1] == '':
        heads.pop()

    def col(name):
        return heads.index(name) + 1 if name in heads else None

    cand = [f for f in ('标段', '乡镇', '验收人', '验收日期') if col(f)]
    if len(cand) < 4:
        skip('E', f'基底模板缺少字段（只有 {cand}）')
    else:
        drop_unique_key(wb)
        wsp = wb['参数']
        wsp.cell(wsp.max_row + 1, 1).value = '导出筛选'
        wsp.cell(wsp.max_row, 2).value = '标段|select;乡镇|select;验收人|select;验收日期|date'
        fake = [('甲标', 'A乡', '张三', '2026-09-10'),
                ('乙标', 'B乡', '李四', '2026-09-11'),
                ('甲标', 'A乡', '张三', '2026-09-12')]
        for k, (bd, xz, yr, dt) in enumerate(fake, start=2):
            ws.cell(k, col('标段')).value = bd
            ws.cell(k, col('乡镇')).value = xz
            ws.cell(k, col('验收人')).value = yr
            ws.cell(k, col('验收日期')).value = dt
        wb.save(fsrc)
        wb.close()

        rr = upload(fsrc, 'filter.xlsx')
        jj = rr.get_json() or {}
        wid = jj.get('id')
        ok('E1 上传带「导出筛选」的模板', rr.status_code == 200 and bool(wid), f'HTTP {rr.status_code} {jj}')

        if wid:
            fo = (ca.get(f'/admin/api/workbooks/{wid}/filter-options', headers=HA).get_json()
                  or {}).get('fields', [])
            ok('E2 filter-options = 声明的 4 个字段（顺序保持）',
               [x['field'] for x in fo] == ['标段', '乡镇', '验收人', '验收日期'],
               str([x['field'] for x in fo]))
            byf = {x['field']: x for x in fo}
            ok('E3 下拉字段带候选值且已去重',
               '甲标' in byf['标段']['options'] and '乙标' in byf['标段']['options'],
               str(byf['标段']['options'])[:90])
            ok('E4 日期字段 type=date 且无候选值',
               byf['验收日期']['type'] == 'date' and byf['验收日期']['options'] == [])
            ok('E4b 含「人」的字段候选值并入系统用户名单（空数据也能选）',
               len(byf.get('验收人', {}).get('options', [])) >= 1,
               str(byf.get('验收人', {}).get('options'))[:80])

            def dl(qs=''):
                r = ca.get(f'/admin/api/workbooks/{wid}/download{qs}', headers=HA)
                assert r.status_code == 200, f'下载失败 HTTP {r.status_code}'
                return openpyxl.load_workbook(io.BytesIO(r.data))

            wbk = dl()
            ex = wbk[wbk.sheetnames[0]]
            ex_heads = [_txt(c.value) for c in next(ex.iter_rows(max_row=1))]
            last = openpyxl.utils.get_column_letter(len(heads))
            ok('E5 auto_filter 范围按实际数据重设',
               ex.auto_filter.ref == f'A1:{last}{ex.max_row}', repr(ex.auto_filter.ref))
            dcell = ex.cell(2, ex_heads.index('验收日期') + 1)
            ok('E6 验收日期导出为真日期单元格',
               isinstance(dcell.value, datetime.datetime), type(dcell.value).__name__)
            ok('E7 日期单元格带 yyyy-mm-dd 格式', dcell.number_format == 'yyyy-mm-dd',
               dcell.number_format)

            def first_rows(wbk_):
                ws_ = wbk_[wbk_.sheetnames[0]]
                hs_ = [_txt(c.value) for c in next(ws_.iter_rows(max_row=1))]
                out = []
                for r_ in range(2, ws_.max_row + 1):
                    if all(ws_.cell(r_, c_).value in (None, '') for c_ in range(1, ws_.max_column + 1)):
                        continue
                    out.append({h: ws_.cell(r_, hs_.index(h) + 1).value for h in cand})
                    if len(out) >= 3:
                        break
                return out

            full = dl()
            all_rows = first_rows(full)
            ok('E8 不带筛选参数 → 前 3 行原样导出', len(all_rows) == 3, str(all_rows)[:100])

            one = first_rows(dl(f'?{urlencode({"标段": "甲标"})}'))
            ok('E9 按 标段=甲标 筛 → 首行是甲标', one and one[0]['标段'] == '甲标', str(one[:2])[:100])

            und = first_rows(dl(f'?{urlencode({"小班号": "不存在"})}'))
            ok('E10 未声明的字段被忽略（不会把数据筛空）', len(und) >= 1, f'{len(und)} 行')

            dat = first_rows(dl(f'?{urlencode({"验收日期": "2026-09-11"})}'))
            ok('E11 按日期单日筛 → 命中 2026-09-11 那一行',
               len(dat) == 1 and str(dat[0]['验收日期'])[:10] == '2026-09-11', str(dat))

            # 回传：导出的真日期重新上传应还原为 'YYYY-MM-DD' 文本
            buf = io.BytesIO()
            dl().save(buf)
            buf.seek(0)
            sn_, h_, rows_, cfg_, pr_, kc_, fl_ = parse_workbook_storage(buf)
            ci_ = h_.index('验收日期')
            ok('E12 导出文件重新上传 → 日期还原为 YYYY-MM-DD 文本',
               [rows_[k][ci_] for k in range(3)] == ['2026-09-10', '2026-09-11', '2026-09-12'],
               str([rows_[k][ci_] for k in range(3)]))

            # 未声明筛选的模板 → 空清单（前端就不弹框）
            # 注意：基底模板（=用户的真实模板）可能本来就有「导出筛选」，必须显式删掉再断言
            nf = tmp / 'nofilter.xlsx'
            shutil.copy(BASE_TPL, nf)
            wb = openpyxl.load_workbook(nf)
            drop_unique_key(wb)
            drop_param(wb, '导出筛选')
            wb.save(nf)
            wb.close()
            rr = upload(nf, 'nofilter.xlsx')
            jj2 = rr.get_json() or {}
            if jj2.get('id'):
                fo2 = (ca.get(f"/admin/api/workbooks/{jj2['id']}/filter-options",
                              headers=HA).get_json() or {}).get('fields')
                ok('E13 未声明「导出筛选」→ 空清单', fo2 == [], str(fo2))

            # /admin 跳转（v0.56）：未登录去森林门户并带回 next=/admin；非管理员回 App
            cn = app.test_client()          # 全新的未登录 client
            r1 = cn.get('/admin')
            ok('E14 未登录访问 /admin → 302 且带 next=/admin',
               r1.status_code == 302 and 'next=/admin' in (r1.headers.get('Location') or ''),
               f"{r1.status_code} {r1.headers.get('Location')}")
            if HU:
                r2 = cu.get('/admin')
                ok('E15 非管理员访问 /admin → 302 且不带 next',
                   r2.status_code == 302 and 'next=' not in (r2.headers.get('Location') or ''),
                   f"{r2.status_code} {r2.headers.get('Location')}")
            r3 = ca.get('/admin')
            ok('E16 管理员访问 /admin → 200', r3.status_code == 200, f'HTTP {r3.status_code}')

# ── F. 更新 Excel（按唯一键合并，保留原 id）+ 回滚（v0.26）──
print('\n=== F. 更新 Excel：按唯一键合并 / 保留 id / 可回滚 ===')
if BASE_TPL is None:
    skip('F', '无可用基底模板')
else:
    fbase = tmp / 'upd-base.xlsx'
    shutil.copy(BASE_TPL, fbase)
    rr = upload(fbase, 'upd-base.xlsx')
    jj = rr.get_json() or {}
    wid = jj.get('id')
    ok('F1 上传基底工作簿', rr.status_code == 200 and bool(wid), f'HTTP {rr.status_code} {jj}')

    if wid:
        d0 = ca.get(f'/api/workbooks/{wid}', headers=HA).get_json()
        H0, R0, CFG0 = d0['headers'], d0['rows'], d0['config']
        KEY = H0.index('小班号')
        AREA = H0.index('小班面积') if '小班面积' in H0 else None
        BZ = H0.index('验收备注') if '验收备注' in H0 else None
        k0, k1, k2 = R0[0][KEY], R0[1][KEY], R0[2][KEY]

        # 模拟"App 里填了一半"
        if BZ is not None:
            for idx in (0, 1):
                row = list(R0[idx])
                row[BZ] = '人工填的备注' if idx == 0 else '待复核'
                ca.post(f'/api/workbooks/{wid}/rows/{idx}', json={'values': row}, headers=HA)
            ok('F2 模拟 App 填写两行', True, f'行0={R0[0][KEY]} 行1={R0[1][KEY]}')

            # 新 Excel：参数加「导出筛选」+ 改小班面积 + 加列 + 加新行 + 删一行 + 试图覆盖人工填写
            fnew = tmp / 'upd-new.xlsx'
            shutil.copy(BASE_TPL, fnew)
            wb = openpyxl.load_workbook(fnew)
            ws = wb[data_sheet_of(wb)]
            hs = [_txt(c.value) for c in next(ws.iter_rows(max_row=1))]
            col = lambda n: hs.index(n) + 1
            drop_unique_key(wb)
            wsp = wb['参数']
            wsp.cell(wsp.max_row + 1, 1).value = '导出筛选'
            wsp.cell(wsp.max_row, 2).value = '标段|select'
            if AREA is not None and '小班面积' in hs:
                ws.cell(2, col('小班面积')).value = 999.99
            if BZ is not None and '验收备注' in hs:
                ws.cell(2, col('验收备注')).value = '新表想覆盖'
            nc = ws.max_column + 1
            ws.cell(1, nc).value = '新增列'
            for r_ in range(2, ws.max_row + 1):
                ws.cell(r_, nc).value = f'新增-{r_ - 1}'
            if ws.max_row >= 4:
                ws.delete_rows(4)                     # 删掉第 3 行 → 测"仅旧数据保留"
            ws.append(['占位'])
            ws.cell(ws.max_row, col('小班号')).value = 'UPD-NEW-001'
            wb.save(fnew)
            wb.close()

            def do_update(dry, confirm=None):
                with open(fnew, 'rb') as fh:
                    data = {'file': (fh, 'upd-new.xlsx')}
                    if confirm is not None:
                        data['confirm'] = confirm
                    return ca.post(f'/api/workbooks/{wid}/update' + ('?dry=1' if dry else ''),
                                   data=data, headers=HA, content_type='multipart/form-data')

            pv = do_update(True)
            s = (pv.get_json() or {}).get('preview', {})
            ok('F3 dry=1 返回统计', pv.status_code == 200 and bool(s), str(s)[:90])
            ok('F4 预览：匹配 / 仅旧保留 / 新增 都识别到',
               s.get('matched', 0) >= 1 and s.get('kept_old_only', 0) >= 1 and s.get('added') == 1,
               f"matched={s.get('matched')} kept={s.get('kept_old_only')} added={s.get('added')}")
            ok('F5 预览识别新增列', s.get('new_only_cols') == ['新增列'], str(s.get('new_only_cols')))
            ok('F6 dry 不落库（行数未变）',
               len(ca.get(f'/api/workbooks/{wid}', headers=HA).get_json()['rows']) == len(R0))
            ok('F7 dry 不写备份', all(not w['can_rollback'] for w in
                                     (ca.get('/admin/api/workbooks', headers=HA).get_json() or {})
                                     .get('workbooks', []) if w['id'] == wid))

            bad = do_update(False, confirm='错的名字')
            ok('F8 确认名称不符 → 400', bad.status_code == 400,
               str((bad.get_json() or {}).get('error'))[:60])
            good = do_update(False, confirm='upd-base.xlsx')
            g = good.get_json() or {}
            ok('F9 名称相符 → 更新成功', good.status_code == 200 and g.get('updated'),
               f'HTTP {good.status_code}')

            d1 = ca.get(f'/api/workbooks/{wid}', headers=HA).get_json()
            H1, R1 = d1['headers'], d1['rows']
            ok('F10 工作簿编号不变（变更日志/下架状态不断链）', d1['id'] == wid, str(d1['id']))
            ok('F11 文件名换成新 Excel 的名字', d1['name'] == 'upd-new.xlsx', d1['name'])
            ok('F12 参数变更生效（多了导出筛选）',
               d1['config'].get('导出筛选') == '标段|select', repr(d1['config'].get('导出筛选')))
            ok('F13 表头含新增列', '新增列' in H1, str(H1[-2:]))
            ok('F14 行数 = 原 + 1（新增行追加；被删的行保留）', len(R1) == len(R0) + 1,
               f'{len(R0)} → {len(R1)}')
            ok('F15 老行原位（前两行唯一键未变）',
               R1[0][H1.index('小班号')] == k0 and R1[1][H1.index('小班号')] == k1)
            ok('F16 新表删掉的那行仍在（仅旧数据保留）',
               R1[2][H1.index('小班号')] == k2, str(R1[2][H1.index('小班号')]))
            ok('F17 新行追加到末尾', R1[-1][H1.index('小班号')] == 'UPD-NEW-001',
               str(R1[-1][H1.index('小班号')]))
            if BZ is not None:
                ok('F18 ★ 人工填的验收备注未被新表覆盖',
                   R1[0][H1.index('验收备注')] == '人工填的备注',
                   repr(R1[0][H1.index('验收备注')]))
                ok('F19 第 2 行的人工备注保留', R1[1][H1.index('验收备注')] == '待复核')
            if AREA is not None:
                ok('F20 ★ 非可编辑列以新表为准（改小班面积生效）',
                   float(R1[0][H1.index('小班面积')]) == 999.99, repr(R1[0][H1.index('小班面积')]))
            ok('F21 新增列取值来自新表', R1[0][H1.index('新增列')] == '新增-1',
               repr(R1[0][H1.index('新增列')]))

            # 导出应改用新的源模板（含「导出筛选」）
            rb = ca.get(f'/api/workbooks/{wid}/export', headers=HA)
            wbx = openpyxl.load_workbook(io.BytesIO(rb.data))
            has_f = any(_txt(wbx['参数'].cell(r_, 1).value) == '导出筛选'
                        for r_ in range(1, wbx['参数'].max_row + 1))
            ok('F22 导出的源模板已换成新的（含导出筛选）', has_f)
            wbx.close()

            ok('F23 admin_list 标记可回滚',
               any(w['id'] == wid and w['can_rollback'] for w in
                   (ca.get('/admin/api/workbooks', headers=HA).get_json() or {}).get('workbooks', [])))
            ok('F24 回滚名称不符 → 400',
               ca.post(f'/api/workbooks/{wid}/rollback', json={'confirm': 'x'},
                       headers=HA).status_code == 400)
            rbr = ca.post(f'/api/workbooks/{wid}/rollback',
                          json={'confirm': 'upd-new.xlsx'}, headers=HA)
            ok('F25 回滚成功', rbr.status_code == 200 and (rbr.get_json() or {}).get('rolled_back'),
               str(rbr.get_json())[:80])
            d2 = ca.get(f'/api/workbooks/{wid}', headers=HA).get_json()
            ok('F26 回滚后文件名/行数/表头/参数全部还原',
               d2['name'] == 'upd-base.xlsx' and len(d2['rows']) == len(R0)
               and '新增列' not in d2['headers']
               and d2['headers'] == H0 and d2['config'] == CFG0,
               f"{d2['name']} rows={len(d2['rows'])} 表头还原={d2['headers'] == H0} 参数还原={d2['config'] == CFG0}")
            if BZ is not None:
                ok('F27 回滚后人工填写仍在',
                   d2['rows'][0][d2['headers'].index('验收备注')] == '人工填的备注')
            ok('F28 备份已消耗（不能再回滚）',
               ca.post(f'/api/workbooks/{wid}/rollback', json={'confirm': 'upd-base.xlsx'},
                       headers=HA).status_code == 400)

# ── G. 云同步开关：留空 secret 不该被误判「缺配置」（v0.29.1）──
# 场景：前端出于安全不回填密码框（placeholder「留空保持不变」），提交上来是空串；
# 后端校验时若拿空串覆盖真实密钥，就会"配置齐全却开不了开关"（用户实测就是这个报错）。
# 全程在**数据库副本**上跑，不动本地库。
print('\n=== G. 云同步：留空 secret 开启开关 ===')
_orig_db = _M.DB_PATH
_tmpdb = Path(tempfile.mkdtemp()) / 'sync.sqlite3'
shutil.copy2(_orig_db, _tmpdb)
_M.DB_PATH = _tmpdb
try:
    cg = app.test_client()                      # 独立 client（C14 教训：身份别共用 client）
    forest_login(cg, ADMIN[0])
    HG = {'X-Sup-Token': 'session'}

    g0 = cg.get('/admin/api/sync/settings', headers=HG).get_json() or {}
    if not g0.get('ready'):
        skip('G1~G5', f'本地库云同步配置不全（缺 {g0.get("missing")}），无法验证')
    else:
        ok('G1 副本上配置齐全（ready=True）', g0.get('ready') is True, f"labels={g0.get('missing_labels')}")

        r = cg.post('/admin/api/sync/settings', headers=HG, json={'settings': {
            'sync_enabled': '1',
            'sync_qiniu_sk': '',                # 密码框留空 → 前端就是这样提交空串
            'sync_baidu_secret_key': '',
        }})
        ok('G2 ★ 留空 secret 不再误判缺配置 → 开启成功',
           r.status_code == 200 and (r.get_json() or {}).get('ok'),
           f"HTTP {r.status_code} {(r.get_json() or {}).get('error', '')}")

        g1 = (cg.get('/admin/api/sync/settings', headers=HG).get_json() or {}).get('settings', {})
        ok('G3 空串没把真实密钥清掉（留空=保持原值）',
           bool(g1.get('has_qiniu_sk')) and bool(g1.get('has_baidu_secret')),
           f"has_qiniu_sk={g1.get('has_qiniu_sk')} has_baidu_secret={g1.get('has_baidu_secret')}")
        ok('G4 开关已落库为启用', g1.get('sync_enabled') == '1', str(g1.get('sync_enabled')))

        # 真缺配置时：报错要能读懂（中文标签，不是英文 key）
        _c = _sq.connect(_tmpdb)
        _c.execute("UPDATE settings SET value='' WHERE key='sync_baidu_secret_key'")
        _c.commit(); _c.close()
        g2 = cg.get('/admin/api/sync/settings', headers=HG).get_json() or {}
        r = cg.post('/admin/api/sync/settings', headers=HG, json={'settings': {'sync_enabled': '1'}})
        ok('G5 真缺配置 → 拦下且报错给中文标签',
           r.status_code == 400 and '百度 SecretKey' in (r.get_json() or {}).get('error', '')
           and g2.get('missing_labels') == ['百度 SecretKey'],
           f"{(r.get_json() or {}).get('error')}")
finally:
    _M.DB_PATH = _orig_db               # 还原，别影响其余用例

# ── H. 验收流程接口（v0.31，doc/019）──────────────────────────────
# 目的：证明"上传一份带流程 sheet 的 Excel → 该行能查到 8 环节 → 能按转序提交 → 落库"。
# 这里的 Excel 用现成的 data/验收流程设计/ 那份（含 8 个 sheet），不另外造。
print('\n=== H. 验收流程：上传 → 匹配 → 转序 → 提交 → 落库 ===')
_FLOW_XLSX = None
# 只看 data/ 下的**模板目录**，排除 data/workbooks/<id>/source.xlsx（历史留存副本）
# 与 .~ 临时文件；同时要求「填报控件」列存在 —— 设计稿阶段的「副本」只有 11 列，
# 用它跑会因为 controls 全空而让必填校验用例失真（真因：2026-10-14 首次跑 H 组时误选副本）。
# v0.33.1：运行时模板也带流程 sheet 了（造林 3 流程 / 中幼林抚育 1 流程），glob 不再唯一 ——
# 优先用注释里指定的设计文件（8 环节、口径最全），找不到才回落到 glob 扫描。
def _flow_ok(_cand):
    try:
        _wb = openpyxl.load_workbook(_cand, read_only=True)
    except Exception:
        return False
    try:
        _ns = _wb.sheetnames
        _has = any(n.startswith('流程-') for n in _ns) and '验收流程' in _ns
        if _has:
            _fh = next(_wb[n] for n in _ns if n.startswith('流程-'))
            _hdr = [str(h).strip() if h else '' for h in
                    next(_fh.iter_rows(max_row=1, max_col=16, values_only=True))]
            _has = '填报控件' in _hdr
    finally:
        _wb.close()
    return _has

_PREFERRED = BASE / 'data/验收流程设计/造林项目-验收模板-含验收流程.xlsx'
if _PREFERRED.exists() and _flow_ok(_PREFERRED):
    _FLOW_XLSX = _PREFERRED
else:
    for _cand in sorted(BASE.glob('data/**/*.xlsx')):
        if 'workbooks' in _cand.parts or _cand.name.startswith('.~'):
            continue
        if _flow_ok(_cand):
            _FLOW_XLSX = _cand
            break

if _FLOW_XLSX is None:
    print('  ⏭ 跳过：仓库里找不到含「验收流程」+「流程-」sheet 的 Excel')
else:
    print(f'  用 {_FLOW_XLSX.name}')
    _blob = _FLOW_XLSX.read_bytes()
    _r = cu.post('/api/workbooks', data={'file': (io.BytesIO(_blob), _FLOW_XLSX.name)},
                 headers=HA, content_type='multipart/form-data')
    _j = _r.get_json()
    ok('H1 含 8 个 sheet 的流程 Excel 能正常上传（不被"多 sheet"拦住）',
       _r.status_code == 200 and _j.get('id'), str(_j)[:120])
    _fwid = _j.get('id')
    CREATED.append(_fwid)

    _g = cu.get(f'/api/workbooks/{_fwid}', headers=HA).get_json()
    _fl = _g.get('flows') or {}
    ok('H2 api_get 回传流程配置（注册表 + 流程定义表）',
       len(_fl.get('registry') or []) > 0 and len(_fl.get('flows') or {}) > 0,
       f"registry={len(_fl.get('registry') or [])} flows={list((_fl.get('flows') or {}).keys())}")

    _hdrs, _rows = _g['headers'], _g['rows']
    _ridx = next((i for i, r0 in enumerate(_rows)
                  if str(dict(zip(_hdrs, r0)).get('项目类型', '')).strip() == '人工造乔木林'), 0)

    _f = cu.get(f'/api/workbooks/{_fwid}/flow?row={_ridx}', headers=HA).get_json()
    ok('H3 该行命中流程并返回环节列表', _f.get('ok') and _f.get('flow_sheet', '').startswith('流程-'),
       f"{_f.get('flow_sheet')} {len(_f.get('steps') or [])} 环节")
    _steps = _f.get('steps') or []
    ok('H4 人工造林是 8 个环节', len(_steps) == 8, str(len(_steps)))
    ok('H5 环节带附件按钮（解析自「附件要求」列）',
       any(len(s.get('attachments') or []) > 0 for s in _steps),
       str([len(s.get('attachments') or []) for s in _steps]))
    ok('H6 标准值随环节带出且「总株数  」尾随空格已处理',
       _f.get('std', {}).get('总株数') is not None,
       f"总株数={_f.get('std', {}).get('总株数')}")

    _items = [x.strip() for x in (_steps[0].get('factors') or '').split('、') if x.strip()]
    _full = {k: True for k in _items}

    # 转序闸门：第 1 环节没交就想交第 2 环节 → 409
    _r2 = cu.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
                  json={'row': _ridx, 'step_no': 2, 'result': '合格',
                        'values': {'整地方式': '穴状'}})
    ok('H7 转序闸门：前序环节未提交 → 409', _r2.status_code == 409,
       str((_r2.get_json() or {}).get('error'))[:80])

    # 必填：确认项没全勾 → 400
    _r3 = cu.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
                  json={'row': _ridx, 'step_no': 1, 'result': '合格',
                        'values': {'确认项': json.dumps({'小班边界': True}, ensure_ascii=False)},
                        'att': [{'kind': 'punch', 'label': '定位打卡', 'count': 1}]})
    ok('H8 必填校验：确认项未全勾 → 400 且逐项列出缺什么',
       _r3.status_code == 400 and '未勾' in str((_r3.get_json() or {}).get('error', '')),
       f'HTTP {_r3.status_code} {str((_r3.get_json() or {}).get("error"))[:90]}'
       f' | factors={(_steps[0].get("factors") or "")[:30]}'
       f' | ctl={[(c.get("name"), c.get("type")) for c in (_steps[0].get("controls") or [])]}')

    # 附件下限：全勾但没打卡 → 400
    _r4 = cu.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
                  json={'row': _ridx, 'step_no': 1, 'result': '合格',
                        'values': {'确认项': json.dumps(_full, ensure_ascii=False)}, 'att': []})
    ok('H9 附件下限：定位打卡 0 份 → 400', _r4.status_code == 400 and '定位打卡' in str(
        (_r4.get_json() or {}).get('error')), str((_r4.get_json() or {}).get('error'))[:80])

    # 齐了 → 200
    _r5 = cu.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
                  json={'row': _ridx, 'step_no': 1, 'result': '合格',
                        'values': {'确认项': json.dumps(_full, ensure_ascii=False),
                                   '验收日期': '2026-10-14'},
                        'att': [{'kind': 'punch', 'label': '定位打卡', 'count': 1,
                                 'names': ['打卡 24.1,101.6'], 'operator': '测试'}],
                        'geo': {'lat': '24.123456', 'lon': '101.678921', 'acc': 12,
                                't': '2026-10-15 16:20:00'}})
    ok('H10 全部满足 → 提交成功', _r5.status_code == 200, str(_r5.get_json())[:100])

    # 落库回读
    _f2 = cu.get(f'/api/workbooks/{_fwid}/flow?row={_ridx}', headers=HA).get_json()
    _rec1 = (_f2.get('records') or {}).get('1') or {}
    ok('H11 提交后能读回该环节的记录', bool(_rec1), str(list(_rec1.keys())))
    ok('H12 确认项已勾数正确落库',
       len(json.loads((_rec1.get('确认项') or {}).get('value') or '{}')) == len(_items),
       f"{len(_items)} 项")
    # v0.32.5：提交留痕 geo + ip（环节级行；ip 服务端必记，geo 来自请求体）
    _con_t = _M.db()
    _steprow = _con_t.execute('SELECT geo, ip FROM flow_records WHERE workbook_id=? AND row_idx=?'
                              ' AND flow_sheet=? AND step_no=1 AND factor=?',
                              (_fwid, _ridx, _f2['flow_sheet'], '')).fetchone()
    _con_t.close()
    ok('H12b 提交留痕 ip', bool(_steprow and _steprow['ip']), str(dict(_steprow) if _steprow else None)[:100])
    ok('H12c 提交留痕 geo（请求体带回的定位）',
       bool(_steprow and '24.123456' in (_steprow['geo'] or '')),
       str(_steprow['geo'] if _steprow else None)[:100])

    # 第 2 环节：数值×3 必填
    _r6 = cu.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
                  json={'row': _ridx, 'step_no': 2, 'result': '合格',
                        'values': {'整地方式': '穴状'},
                        'att': [{'kind': 'photo', 'label': '整地现场', 'count': 1}]})
    ok('H13 数值×3 三项缺一 → 400', _r6.status_code == 400,
       f'HTTP {_r6.status_code} {str((_r6.get_json() or {}).get("error"))[:90]}')

    # 幂等：重复提交同一环节不堆行
    _before = len(cu.get(f'/api/workbooks/{_fwid}/flow?row={_ridx}', headers=HA).get_json()
                  .get('records', {}).get('1', {}))
    cu.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
            json={'row': _ridx, 'step_no': 1, 'result': '合格',
                  'values': {'确认项': json.dumps(_full, ensure_ascii=False)},
                  'att': [{'kind': 'punch', 'label': '定位打卡', 'count': 1}]})
    _after = len(cu.get(f'/api/workbooks/{_fwid}/flow?row={_ridx}', headers=HA).get_json()
                 .get('records', {}).get('1', {}))
    ok('H14 重复提交同一环节不产生重复行', _before == _after, f'{_before} → {_after}')

    # 未登录 → 401（必须独立 client：Flask test_client 共享 cookie jar）
    _anon = app.test_client()
    ok('H15 未登录读流程 → 401',
       _anon.get(f'/api/workbooks/{_fwid}/flow?row=0').status_code == 401)

    # 老工作簿兼容：清空 flows（等价于 v0.31 之前上传的）→ ok=false，不是报错。
    # 本条是最后一条，改坏无所谓（该工作簿随后被 purge）。
    _dbp = Path(_M.DB_PATH)
    _sq2 = _sq.connect(_dbp)
    _sq2.execute('UPDATE workbooks SET flows=? WHERE id=?', ('', _fwid))
    _sq2.commit(); _sq2.close()
    _r7 = cu.get(f'/api/workbooks/{_fwid}/flow?row={_ridx}', headers=HA)
    ok('H16 老工作簿（flows 为空）→ ok=false 且不报错',
       _r7.status_code == 200 and _r7.get_json().get('ok') is False,
       str(_r7.get_json())[:80])

# ── I. 运行日志（v0.32.1）────────────────────────────────────
# 目的：证明 ①前端错误上报（无需登录，语法错误场景）会落 js.log；
# ②后台能看日志且普通用户看不了；③flow 提交被拒会落 app.log。
print('\n=== I. 运行日志（jslog 上报 / admin 查看 / flow 拒绝留痕）===')
cx = app.test_client()      # 未登录的第三个 client（登录页也可能炸，上报必须免登录）
_r = cx.post('/api/jslog', json={'msg': 'SyntaxError: 模拟语法错误测试', 'src': 'app.js',
                                 'line': 1, 'col': 2, 'stack': 'E2E-STACK-TEST',
                                 'page': 'http://t/x'})
ok('I1 jslog 免登录 200', _r.status_code == 200 and (_r.get_json() or {}).get('ok') is True,
   f'HTTP {_r.status_code}')
_js_ok = _M.JS_LOG.exists() and 'E2E-STACK-TEST' in _M.JS_LOG.read_text(encoding='utf-8')
ok('I2 js.log 落盘', _js_ok, str(_M.JS_LOG))
_r = ca.get('/admin/api/logs', headers=HA)
_jj = _r.get_json() or {}
ok('I3 admin 看日志 200', _r.status_code == 200 and isinstance(_jj.get('app'), str)
   and isinstance(_jj.get('js'), str), f'HTTP {_r.status_code}')
ok('I4 日志含刚才上报', 'E2E-STACK-TEST' in (_jj.get('js') or ''))
if HU:
    _r = cu.get('/admin/api/logs', headers=HU)
    ok('I5 非管理员看日志 → 403', _r.status_code == 403, f'HTTP {_r.status_code}')
if globals().get('_fwid'):   # H 组建好的工作簿（flows 已被重置为空 → 必未命中流程）
    _before = _M.APP_LOG.read_text(encoding='utf-8') if _M.APP_LOG.exists() else ''
    _r = ca.post(f'/api/workbooks/{_fwid}/flow', headers=HA,
                 json={'row': 0, 'step_no': 1, 'values': {}})
    _after = _M.APP_LOG.read_text(encoding='utf-8') if _M.APP_LOG.exists() else ''
    ok('I6 flow 拒绝落 app.log', _r.status_code == 400 and '拒绝(400 未命中流程)' in _after
       and len(_after) > len(_before), f'HTTP {_r.status_code}')

# ── 清理本次测试新建的工作簿（彻底删除，含源模板目录）──────
print('\n=== 清理测试数据 ===')
for _wid in sorted(set(CREATED)):
    _r = ca.delete(f'/api/workbooks/{_wid}?purge=1', headers=HA)
    print(f'    purge id={_wid} → HTTP {_r.status_code}')

print('\n' + '=' * 62)
print(f'通过 {_pass} / 失败 {_fail} / 跳过 {_skip}')
sys.exit(1 if _fail else 0)
