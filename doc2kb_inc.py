#!/usr/bin/env python3
"""doc2kb_inc.py - incremental command-line mode of doc2kb (what doc2kb.sh runs with arguments)

Python 3 standard library only, the same on Linux and Windows. Scans SOURCE for documents changed
since the last run (or within the last N days) and merges them into one dated md in OUTPUT. With
nothing new it exits quietly and writes no empty file. Fit for cron and the Windows Task Scheduler.

Usage:
    python3 doc2kb_inc.py -s SOURCE -o OUTPUT -d 7      first run, sets the watermark
    python3 doc2kb_inc.py -s SOURCE -o OUTPUT           later runs carry on from there
    python3 doc2kb_inc.py -h                            all options

Exit codes: 0 done (also when nothing was new)  1 option or environment error
            2 processing failed  3 first run without a time range (no watermark yet)
"""

import datetime
import glob
import logging
import os
import re
import signal
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
CORE = os.path.join(HERE, 'doc2kb_core.py')
WEB = os.path.join(HERE, 'doc2kb_web.py')
IS_WIN = os.name == 'nt'
LOG_FORMAT = '%(asctime)s [%(levelname)s] %(name)s.%(funcName)s:%(lineno)d - %(message)s'
MAX_TRIES = 3
# how doc2kb_core.py starts its lines about the source files (labels src_at, src_failed, src_missing_n)
SOURCE_LINES = {'en': ('source files: ', 'source files not packed: ', 'source files that could not be read: '),
                'zh': ('原文件归集: ', '原文件归集失败: ', '读不到、没有归集的原文件: ')}
log = logging.getLogger('doc2kb_inc')

UI_LANG = 'en'


def detect_lang():
    """DOC2KB_LANG, else a locale starting with zh, else (Windows) a Chinese interface language, else English."""
    lang = os.environ.get('DOC2KB_LANG', '').lower()
    if lang in ('en', 'zh'):
        return lang
    loc = os.environ.get('LC_ALL') or os.environ.get('LC_MESSAGES') or os.environ.get('LANG') or ''
    if loc:
        return 'zh' if loc.startswith('zh') else 'en'
    if IS_WIN:
        try:
            import ctypes
            return 'zh' if ctypes.windll.kernel32.GetUserDefaultUILanguage() & 0x3ff == 0x04 else 'en'
        except (ImportError, AttributeError, OSError):
            pass
    return 'en'


def t(en, zh):
    return zh if UI_LANG == 'zh' else en


SCHEDULE_EN = (
    'crontab example (every day at 18:30):\n'
    '  30 18 * * * /home/user/tools/doc2kb/doc2kb.sh -s /home/user/Documents -o /home/user/tools/output/wd'
    ' >> /home/user/tools/output/wd/cron.out 2>&1\n'
    '  edit: crontab -e      list: crontab -l\n'
    '  cron has a minimal environment: use absolute paths.\n'
    '\n'
    'Windows Task Scheduler example (every day at 18:30, run once in a command prompt; full paths):\n'
    r'  schtasks /Create /SC DAILY /ST 18:30 /TN doc2kb-documents /TR "\"<pythonw.exe>\" \"<doc2kb folder>\doc2kb_inc.py\"'
    r' -s \"<source folder>\" -o \"<output folder>\""' '\n'
    '  list: schtasks /Query /TN doc2kb-documents      remove: schtasks /Delete /TN doc2kb-documents /F\n'
    '  py -c "import sys; print(sys.executable)" shows the folder of pythonw.exe;\n'
    '  the result of each run is in _watch.log in the output folder.\n')
SCHEDULE_ZH = (
    'crontab 示例（每天 18:30 跑一次）:\n'
    '  30 18 * * * /home/user/tools/doc2kb/doc2kb.sh -s /home/user/文档 -o /home/user/tools/output/wd'
    ' >> /home/user/tools/output/wd/cron.out 2>&1\n'
    '  编辑: crontab -e      查看: crontab -l\n'
    '  crontab 环境变量极简，路径一律写绝对路径；需要中文时在命令前加 DOC2KB_LANG=zh。\n'
    '\n'
    'Windows 任务计划程序示例（每天 18:30 跑一次，在命令提示符里运行一次即可，路径写完整路径）:\n'
    r'  schtasks /Create /SC DAILY /ST 18:30 /TN doc2kb-文档 /TR "\"<pythonw.exe>\" \"<doc2kb 目录>\doc2kb_inc.py\"'
    r' -s \"<源目录>\" -o \"<输出目录>\""' '\n'
    '  查看: schtasks /Query /TN doc2kb-文档      删除: schtasks /Delete /TN doc2kb-文档 /F\n'
    '  py -c "import sys; print(sys.executable)" 可查到 pythonw.exe 所在文件夹；\n'
    '  每次运行的结果记在输出目录的 _watch.log。\n')

HELP_ZH = '''doc2kb_inc.py（doc2kb.sh 带参数时运行它）— 文档转知识库，命令行增量模式

用法:
  ./doc2kb.sh                                     不带参数：在浏览器中打开网页界面
  ./doc2kb.sh -s 源目录 -o 输出目录 [选项]          命令行增量模式，可放进 crontab
  python doc2kb_inc.py -s 源目录 -o 输出目录 [选项]  同上，Windows 上用这一种，可放进任务计划程序

扫描源目录，把「上次运行之后」或「最近 N 天内」变动过的文档
提取合并成一个带日期的 md 文件。无新增时静默退出，不产生空文件。

增量判定:
  取文件系统修改时间与文件系统状态变更时间（Windows 上为创建时间）中较晚的一个，
  因此「新拷入的文件」和「已有文件被改动」都能捕获；判定时不打开文件。
  md 头部展示的「文档最后修改」仍是文档内部属性时间，代表内容本身的新旧。

时间范围（二选一）:
  默认              水位模式：处理上次成功运行之后变动的文档
  -d N              窗口模式：处理最近 N 天内变动的文档（忽略已有水位）
  -t DATE           指定起点，YYYY-MM-DD 或 "YYYY-MM-DD HH:MM"（忽略已有水位）
  任何一次成功运行都会把水位推进到本次运行时刻，首次用 -d N 跑一遍后裸跑即可接续。

其他选项:
  -i                导出图片（默认不导，只要文字，速度快）
  -I                不导出图片（默认行为）
  -E                不解析附件（文档内嵌对象、邮件附件、PDF 内附件），只登记清单
  -a N              附件解析后超过 N 字时单独成文件，放在 输出目录/附件/，默认 20000
  -S                不归集原文件。默认把内容没有全部转成 md 的文档（有图片、形状画的图、
                    扫描件、附件没转成功、转换失败、工具读不了的格式）原样打包成输出目录下的
                    「名称_原文件_时间.zip」，附清单写明对应的 md 和收集原因；超过 1 GB 分成几个 zip
  -x 后缀           输出文件名后缀，默认「增量」
  -b N              每批文档数，默认 1000（0 表示不分批）；超过时写成分卷 名称-01.md、
                    名称-02.md……，另附 名称-索引.md；中途中断后当天再次运行，从第一个未完成的批接着做
  -n                只报告会处理哪些文件，不实际生成
  -h                显示帮助

  每个短选项都有长选项（--days / --since / --images / --no-images / --no-inline /
  --attach-max-chars / --name-suffix / --batch-size / --dry-run），但中文输入法容易把 -- 转成破折号，手工敲命令建议用短选项；
  脚本也会把破折号（— –）还原成 --。

退出码: 0 正常（含无新增）  1 参数或环境错误  2 处理失败  3 首次运行未指定时间范围

%s
日常用法（增量）:
  第一次（建立水位，先拉最近 30 天）   ./doc2kb.sh -s 源目录 -o 输出目录 -d 30
  以后每次（裸跑）                     ./doc2kb.sh -s 源目录 -o 输出目录
  日常一律裸跑，不要再带 -d。带 -d 会重新按天数计算，同一批文档会被重新扫描
  （正文已入库的只列路径对照，不重复收录）。

目录移动 / 改名后:
  正文没变的文档不会重复收录，只在增量文件索引区列出路径对照，
  依据是输出目录里的正文指纹库 .doc2kb_watch_fp。
  早先生成的大增量文件可用 doc2kb_dedup.py 清理并建立指纹库:
    python3 doc2kb_dedup.py 输出目录/xxx_增量.md -n   # 先试运行

全量:
  不带参数运行 ./doc2kb.sh（Windows 上双击「文档转知识库.pyw」），在网页界面选「目录批量」。增量与全量的输出目录建议分开。

输出文件名:
  <源目录名>_YYYYMMDD_增量.md；同一天多次运行自动带上时分，如 文档_20260804-1105_增量.md
''' % SCHEDULE_ZH

HELP_EN = '''doc2kb_inc.py (what doc2kb.sh runs with arguments) - turn Office, PDF and mail files into a Markdown
knowledge base, incremental command-line mode

Usage:
  ./doc2kb.sh                                     without arguments: the browser interface
  ./doc2kb.sh -s SOURCE -o OUTPUT [options]       incremental mode, no desktop needed, fit for crontab
  python doc2kb_inc.py -s SOURCE -o OUTPUT [opts] the same; the way to run it on Windows, fit for the Task Scheduler

Scans SOURCE for documents changed since the last run (or within the last N days) and merges them
into one dated md. With nothing new it exits quietly and writes no empty file.

What counts as changed: the later of the file system modification time and the file system change
time (the creation time on Windows). Files newly copied into the folder and edited files are both
found, even when a copied file was last edited long ago; no file is opened to decide. The "Document
last modified" shown in the md header is still the document's own time.

Time range (one of):
  default           watermark: documents changed after the last successful run
  -d N              window: documents changed in the last N days (ignores the watermark)
  -t DATE           from DATE, YYYY-MM-DD or "YYYY-MM-DD HH:MM" (ignores the watermark)
Every successful run moves the watermark to its own start time, so after one run with -d N, plain
runs (no time option) carry on by themselves.

Other options:
  -i                export pictures (default: text only, faster)
  -I                do not export pictures (the default; to say it explicitly)
  -E                do not convert attachments (embedded objects, mail and PDF attachments);
                    they are only listed
  -a N              an attachment whose text is longer than N characters goes to its own
                    file in OUTPUT/attachments/, default 20000
  -S                do not pack source files. By default the documents whose content is not all in
                    the md (pictures, drawings, scans, attachments not read, failures, formats
                    the tool cannot read) go into OUTPUT/NAME_sources_TIME.zip as they are, with
                    a list of the md each belongs to and why; more than 1 GB makes several zips
  -x SUFFIX         output name suffix, default "incremental" ("增量" in Chinese)
  -b N              files per batch, default 1000 (0 = one batch); more files than that are
                    written as volumes NAME-01.md, NAME-02.md, ... with NAME-index.md, and an
                    interrupted run started again the same day continues with its first
                    unfinished batch
  -n                only report which files would be processed (dry run)
  -h                show this help

Every short option has a long form (--days / --since / --images / --no-images / --no-inline /
--attach-max-chars / --no-sources / --name-suffix / --batch-size / --dry-run). Input methods and web pages often
turn -- into a dash (— or –); the script turns those back into --, but short options avoid the problem.

Upgrade (passed to doc2kb_web.py; not on Windows, where a new release is unpacked over the folder):
  --upgrade ZIP|DIR [--yes]   replace this folder with a new release in place, keeping the
                              previous version; shows the check and asks unless --yes
  --rollback [--yes]          swap back to the previous version

Language: messages and output labels are Chinese when DOC2KB_LANG=zh or the locale starts with zh
(on Windows without a locale variable: a Chinese display language), English otherwise.

Exit codes: 0 done (also when nothing was new)  1 option or environment error
            2 processing failed  3 first run without a time range (no watermark yet)

%s
Everyday use (incremental):
  first run (sets the watermark, last 30 days)   ./doc2kb.sh -s SOURCE -o OUTPUT -d 30
  every later run (no time option)               ./doc2kb.sh -s SOURCE -o OUTPUT
  Do not keep adding -d: it counts days again and scans the same documents again
  (text already filed is only listed with its paths, not filed twice).

After moving or renaming folders:
  Documents whose text did not change are not filed again; the incremental file's index
  lists old and new paths, based on the text fingerprint file .doc2kb_watch_fp in OUTPUT.
  Large incremental files made before that can be cleaned up with doc2kb_dedup.py,
  which also builds the fingerprint file:
    python3 doc2kb_dedup.py OUTPUT/xxx_incremental.md -n   # dry run first

Full runs:
  Run ./doc2kb.sh without arguments (on Windows double-click 文档转知识库.pyw) and choose "Folder batch"
  in the browser. Keep incremental and full output in separate folders.

Output names:
  <source folder>_YYYYMMDD_incremental.md; a second run on the same day adds the time,
  as in Documents_20260804-1105_incremental.md
''' % SCHEDULE_EN


class Stop(Exception):
    """Ends the run with an exit code; the message, if any, goes to stderr."""

    def __init__(self, code, msg=''):
        Exception.__init__(self, msg)
        self.code = code
        self.msg = msg


def err(msg):
    print(msg, file=sys.stderr, flush=True)


def undash(args):
    """Turn a leading em or en dash (an input method's --) back into --."""
    out = []
    for a in args:
        m = re.match(r'^[—–]+(.*)$', a)
        out.append('--' + m.group(1) if m else a)
    return out


LONG = {'--source': '-s', '--output': '-o', '--days': '-d', '--since': '-t', '--no-images': '-I',
        '--images': '-i', '--no-inline': '-E', '--attach-max-chars': '-a', '--name-suffix': '-x',
        '--batch-size': '-b', '--no-sources': '-S', '--dry-run': '-n', '--help': '-h'}
WITH_VALUE = ('-s', '-o', '-d', '-t', '-a', '-x', '-b')


def parse(args):
    o = {'src': '', 'out': '', 'days': '', 'since': '', 'noimg': True, 'noinline': False,
         'att_max': '20000', 'suffix': t('incremental', '增量'), 'batch': '1000', 'dry': False, 'nosrc': False}
    keys = {'-s': 'src', '-o': 'out', '-d': 'days', '-t': 'since', '-a': 'att_max', '-x': 'suffix', '-b': 'batch'}
    i = 0
    while i < len(args):
        a = LONG.get(args[i], args[i])
        if a in WITH_VALUE:
            o[keys[a]] = args[i + 1] if i + 1 < len(args) else ''
            i += 2
            continue
        if a == '-I':
            o['noimg'] = True
        elif a == '-i':
            o['noimg'] = False
        elif a == '-E':
            o['noinline'] = True
        elif a == '-S':
            o['nosrc'] = True
        elif a == '-n':
            o['dry'] = True
        elif a == '-h':
            print(HELP_ZH if UI_LANG == 'zh' else HELP_EN, end='')
            raise Stop(0)
        else:
            raise Stop(1, '%s: %s' % (t('unknown option', '未知参数'), args[i]))
        i += 1
    return o


def check(o):
    if not o['src']:
        raise Stop(1, t('missing -s SOURCE (-h for help)', '缺少 -s 源目录（用 -h 查看帮助）'))
    if not o['out']:
        raise Stop(1, t('missing -o OUTPUT (-h for help)', '缺少 -o 输出目录（用 -h 查看帮助）'))
    if not os.path.isdir(o['src']):
        raise Stop(1, '%s: %s' % (t('source folder not found', '源目录不存在'), o['src']))
    if not os.path.isfile(CORE):
        raise Stop(1, '%s: %s' % (t('core script not found', '找不到核心脚本'), CORE))
    if o['days'] and not re.fullmatch(r'[0-9]+', o['days']):
        raise Stop(1, '%s: %s' % (t('-d/--days must be a positive integer', '-d/--days 应为正整数'), o['days']))
    if not re.fullmatch(r'[0-9]{1,7}', o['batch']):
        raise Stop(1, '%s: %s' % (t('-b/--batch-size must be a whole number', '-b/--batch-size 应为非负整数'),
                                  o['batch']))
    if not re.fullmatch(r'[0-9]{1,8}', o['att_max']):
        raise Stop(1, '%s: %s' % (t('-a/--attach-max-chars must be a whole number', '-a/--attach-max-chars 应为非负整数'),
                                  o['att_max']))
    if o['days'] and o['since']:
        raise Stop(1, t('-d/--days and -t/--since cannot be used together', '-d/--days 与 -t/--since 不能同时使用'))
    try:
        os.makedirs(o['out'], exist_ok=True)
    except OSError:
        raise Stop(1, '%s: %s' % (t('cannot create the output folder', '无法创建输出目录'), o['out']))
    if not os.access(o['out'], os.W_OK):
        raise Stop(1, '%s: %s' % (t('output folder not writable', '输出目录不可写'), o['out']))


def source_tag(src):
    """The source folder's name for output names: blanks and brackets become _, then a trailing _."""
    tag = re.sub(r'\s+', '_', os.path.basename(src.rstrip('\\/')) or '')
    tag = re.sub(r'[(){}\[\]（）【】［］]', '_', tag)
    tag = re.sub(r'_+', '_', tag).strip('_')
    return tag + '_' if tag else ''


def read_lines(path):
    try:
        with open(path, encoding='utf-8', errors='surrogateescape') as f:
            return [x.rstrip('\n') for x in f]
    except OSError:
        return []


def write_lines(path, lines):
    tmp = path + '.%d' % os.getpid()
    with open(tmp, 'w', encoding='utf-8', errors='surrogateescape', newline='\n') as f:
        for x in lines:
            f.write(x + '\n')
    os.replace(tmp, path)


def run_core(args, progress=False):
    """The converter with the combined output; with progress, its [i/n] and BATCH lines pass on as they come."""
    env = dict(os.environ, PYTHONIOENCODING='utf-8', DOC2KB_LANG=UI_LANG)
    argv = [sys.executable, '-u', CORE] + args + ['--lang', UI_LANG]
    log.debug('core: %s', argv)
    p = subprocess.Popen(argv, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT, universal_newlines=True, encoding='utf-8',
                         errors='surrogateescape')
    lines = []
    try:
        with p.stdout:
            for line in p.stdout:
                line = line.rstrip('\n')
                lines.append(line)
                if progress and (re.match(r'^\[[0-9]', line) or line.startswith(('BATCH\t', 'SOURCES\t'))):
                    print(line, flush=True)
        rc = p.wait()
    except BaseException:
        p.kill()
        p.wait()
        raise
    return rc, lines


def stat_of(key, lines):
    for line in lines:
        f = line.split('\t')
        if len(f) >= 3 and f[0] == 'STAT' and f[1] == key:
            return f[2]
    return ''


def to_int(s):
    try:
        return int(s)
    except (TypeError, ValueError):
        return 0


def run(o):
    src, out = os.path.abspath(o['src']), os.path.abspath(o['out'])
    tag = source_tag(src)
    state, done_list = os.path.join(out, '.doc2kb_watch_state'), os.path.join(out, '.doc2kb_watch_done')
    fp_db, log_file = os.path.join(out, '.doc2kb_watch_fp'), os.path.join(out, '_watch.log')
    retry_list = os.path.join(out, '.doc2kb_watch_retry')
    start = datetime.datetime.now()
    now_ts = start.strftime('%Y-%m-%d %H:%M')
    lp, rp = t(' (', '（'), t(')', '）')

    def wlog(msg):
        try:
            with open(log_file, 'a', encoding='utf-8', errors='surrogateescape') as f:
                f.write('%s  %s\n' % (datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'), msg))
        except OSError as e:
            log.warning('cannot write %s: %s', log_file, e)

    def move_watermark():
        with open(state, 'w', encoding='utf-8', newline='\n') as f:
            f.write('last_run=%s\n' % now_ts)

    use_state = False
    since = o['since']
    if since:
        mode = t('from date', '指定起点')
    elif o['days']:
        since = (start - datetime.timedelta(days=int(o['days']))).strftime('%Y-%m-%d %H:%M')
        mode = t('last %s days' % o['days'], '最近 %s 天' % o['days'])
    else:
        use_state = True
        mode = t('watermark', '水位')
        for line in read_lines(state):
            if line.startswith('last_run='):
                since = line.split('=', 1)[1]
                break
        if not since:
            me = 'doc2kb_inc.py' if IS_WIN else 'doc2kb.sh'
            err('\n'.join([
                t('First run: there is no watermark yet.', '首次运行、尚无水位记录。'),
                t('Give a starting range with -d N or -t DATE;', '请先用 -d N 或 -t DATE 指定初始范围，'),
                t('otherwise every document in the folder would be taken at once.', '否则会把目录下全部历史文档一次性纳入。'),
                "%s:  %s -s '%s' -o '%s' -d 7" % (t('for example', '例如'), me, src, out),
                t('After that, runs without a time option carry on by themselves.', '跑过一次之后，以后不带时间参数即可自动接续。')]))
            wlog(t('first run without a watermark; stopped (give -d or -t)', '首次运行缺少水位，已退出（需先指定 -d 或 -t）'))
            raise Stop(3)

    rc, scan = run_core(['--batch', src, '--scan-only', '--time-basis', 'newest', '--since', since])
    if rc != 0:
        err(t('scan failed:', '扫描失败:'))
        err('\n'.join(scan))
        wlog('%s: %s' % (t('scan failed (from %s)' % since, '扫描失败（起点 %s）' % since), (scan or [''])[0]))
        raise Stop(2)
    n_filt = sum(1 for x in scan if x.startswith('FILTERED'))
    n_legacy = sum(1 for x in scan if x.startswith('LEGACY'))
    cand = []
    for x in scan:
        if x.startswith('OK'):
            f = x.split('\t')
            cand.append('%s\t%s' % (f[1] if len(f) > 1 else '', f[3] if len(f) > 3 else ''))
    # formats the converter cannot read, changed in the range: nothing to convert, only to be packed
    unread = []
    for x in scan if not o['nosrc'] else []:
        f = x.split('\t')
        if f[0] == 'LEGACY' and len(f) > 4 and f[4] != 'old':
            unread.append('%s\t%s' % (f[1], f[3]))

    done = read_lines(done_list)
    if use_state and any(done):
        seen = set(done)
        only = [c.split('\t')[0] for c in cand if c not in seen]
        pack = [c.split('\t')[0] for c in unread if c not in seen]
    else:
        only = [c.split('\t')[0] for c in cand]
        pack = [c.split('\t')[0] for c in unread]
    cand += unread
    # files an earlier run could not pack are packed now, even with nothing new
    left_over = not o['nosrc'] and os.path.exists(os.path.join(out, '.doc2kb_sources_pending'))

    def src_exists(rel):
        p = rel
        while p and p != '.':
            if os.path.isfile(os.path.join(src, p)):
                return True
            cut = max(p.rfind('/'), p.rfind(os.sep))
            if cut < 0:
                return False
            p = p[:cut]
        return False

    retries = [x for x in read_lines(retry_list) if x]
    if retries:
        only += [r.split('\t')[0] for r in retries if r.split('\t')[0] and src_exists(r.split('\t')[0])]
        only = sorted(set(only))
    only = [x for x in only if x]
    n_new = len(only)

    def record_done(failed):
        failed = [x for x in failed if x]
        if failed:
            bad = set(failed)
            write_lines(done_list, [c for c in cand if c.split('\t')[0] not in bad])
        else:
            write_lines(done_list, cand)
        counts = {}
        for r in read_lines(retry_list):
            f = r.split('\t')
            if f[0] and f[0] not in counts:
                counts[f[0]] = to_int(f[1] if len(f) > 1 else 0)
        keep = []
        for rel in failed:
            n = counts.get(rel, 0) + 1
            if n >= MAX_TRIES:
                wlog('%s: %s' % (t('giving up after %d failures (taken again once the file changes)' % n,
                                   '放弃重试（已失败 %d 次，文件改动后会重新纳入）' % n), rel))
            else:
                keep.append('%s\t%d' % (rel, n))
                wlog('%s: %s' % (t('failed, retried next run (failure %d)' % n,
                                   '处理失败，下次运行重试（第 %d 次失败）' % n), rel))
        write_lines(retry_list, keep)

    if o['dry']:
        print('%s: %s    %s: %s' % (t('mode', '模式'), mode, t('from', '起点'), since))
        print('%s: %d%s    %s: %d%s    %s: %d%s' % (
            t('to process', '新增待处理'), n_new, t('', ' 份'), t('older than the start', '早于起点'), n_filt,
            t('', ' 份'), t('legacy format', '旧格式'), n_legacy, t('', ' 份')))
        if n_new:
            print('---')
            print('\n'.join(only))
        return 0

    if n_new == 0 and not pack and not left_over:
        wlog('%s%s%s=%s %s=%s %s=%d %s=%d%s' % (
            t('nothing new', '无新增'), lp, t('mode', '模式'), mode, t('from', '起点'), since,
            t('older', '早于起点'), n_filt, t('legacy', '旧格式'), n_legacy, rp))
        move_watermark()
        record_done([])
        return 0

    def name_taken(name):
        if os.path.exists(os.path.join(out, name + '.md')):
            return True
        return bool(glob.glob(os.path.join(glob.escape(out), glob.escape(name) + '-01.md'))
                    or glob.glob(os.path.join(glob.escape(out), glob.escape(name) + '-0*1.md')))

    name = '%s%s_%s' % (tag, start.strftime('%Y%m%d'), o['suffix'])
    if name_taken(name):
        name = '%s%s_%s' % (tag, start.strftime('%Y%m%d-%H%M'), o['suffix'])

    only_file = os.path.join(out, '.doc2kb_watch_only.%d' % os.getpid())
    write_lines(only_file, only + pack)
    try:
        args = ['--batch', src, '-o', out, '--time-basis', 'newest', '--since', since, '--only', only_file,
                '--merge', '--merge-name', name, '--fp-db', fp_db, '--batch-size', o['batch'],
                '--attach-max-chars', o['att_max']]
        if o['noimg']:
            args.append('--no-images')
        if o['noinline']:
            args.append('--no-inline')
        if o['nosrc']:
            args.append('--no-sources')
        rc, run_out = run_core(args, progress=os.environ.get('DOC2KB_PROGRESS') == '1')
    finally:
        try:
            os.remove(only_file)
        except OSError:
            pass
    elapsed = int((datetime.datetime.now() - start).total_seconds())
    # the core's summary lines about the source files: where the zips are, or why there is none
    src_lines = [x.strip() for x in run_out if x.strip().startswith(SOURCE_LINES[UI_LANG])]
    for x in src_lines:
        wlog(x)

    if rc == 10:
        wlog('%s%s%s=%s %s=%s%s' % (t('nothing new (empty on second look)', '无新增（复查后为空）'), lp,
                                   t('mode', '模式'), mode, t('from', '起点'), since, rp))
        move_watermark()
        record_done([])
        for x in src_lines:
            print(x)
        return 0
    if rc != 0:
        err(t('processing failed:', '处理失败:'))
        err('\n'.join(run_out))
        wlog('%s%s%s=%s %s=%s %s=%d%s: %s' % (
            t('processing failed', '处理失败'), lp, t('mode', '模式'), mode, t('from', '起点'), since,
            t('to process', '待处理'), n_new, rp, (run_out or [''])[-1]))
        raise Stop(2)

    report_out = name + '_' + t('report.txt', '报告.txt')
    imglist_out = name + '_' + t('image-list.md', '图片清单.md')
    for frm, to in ((t('_batch-report.txt', '_批量处理报告.txt'), report_out),
                    (t('_image-list.md', '_图片清单.md'), imglist_out)):
        if os.path.isfile(os.path.join(out, frm)):
            os.replace(os.path.join(out, frm), os.path.join(out, to))

    vols = sorted(os.path.basename(p) for p in glob.glob(os.path.join(glob.escape(out), glob.escape(name) + '-[0-9]*.md')))
    single = os.path.exists(os.path.join(out, name + '.md'))
    if len(vols) == 1 and not single:
        wrote = vols[0]
    elif len(vols) > 1 and not single:
        wrote = '%s %s %s' % (vols[0], t('…', '……'), vols[-1])
    else:
        wrote = name + '.md'

    chars, written, dedup = stat_of('chars', run_out), stat_of('written', run_out), stat_of('dup', run_out)
    if written:
        n_new = to_int(written)
    imgs, failn, moved = stat_of('images', run_out), stat_of('failed', run_out), stat_of('moved', run_out) or '0'
    nothing = written == '0' and moved == '0'
    if nothing:
        for p in [os.path.join(out, name + '.md'), os.path.join(out, name + t('-index', '-索引') + '.md'),
                  os.path.join(out, imglist_out)] + [os.path.join(out, v) for v in vols]:
            try:
                os.remove(p)
            except OSError:
                pass
        wlog('%s%s%s%s%s%s%s=%s %s=%s %s=%ds%s' % (
            t('no new documents; only %s retried files failed again' % (failn or 0),
              '无新增文档，仅重试失败 %s 份' % (failn or 0)), lp, t('report', '报告'), t(': ', '：'), report_out,
            t(', ', '，'), t('mode', '模式'), mode, t('from', '起点'), since, t('time', '耗时'), elapsed, rp))
    else:
        wlog('%s %s%s%s=%s %s=%s %s=%d %s=%s %s=%s %s=%s %s=%s %s=%s %s=%ds%s' % (
            t('wrote', '生成'), wrote, lp, t('mode', '模式'), mode, t('from', '起点'), since,
            t('documents', '文档'), n_new, t('duplicates', '重复略去'), dedup or 0,
            t('moved', '位置变动略去'), moved, t('characters', '字符'), chars or 0, t('images', '图片'), imgs or 0,
            t('failed', '失败'), failn or 0, t('time', '耗时'), elapsed, rp))

    move_watermark()
    record_done([x.split('\t')[1] for x in run_out if x.startswith('FAILED\t') and len(x.split('\t')) > 1])

    target = os.path.join(out, wrote)
    if nothing:
        print(t('No new documents; the %s retried files failed again, see %s' % (failn or 0, os.path.join(out, report_out)),
                '无新增文档；重试的 %s 份仍失败，详见 %s' % (failn or 0, os.path.join(out, report_out))))
    elif to_int(moved) > 0:
        print(t('Wrote %s (%d documents, %s characters; %s more were only moved and are listed with their paths; '
                '%s duplicates left out)' % (target, n_new, chars or 0, moved, dedup or 0),
                '已生成: %s（%d 份文档，%s 字符；另有 %s 份正文已入库、仅位置变动，只列路径对照；重复略去 %s 份）'
                % (target, n_new, chars or 0, moved, dedup or 0)))
    elif to_int(dedup) > 0:
        print(t('Wrote %s (%d documents, %s characters; %s duplicates left out)' % (target, n_new, chars or 0, dedup),
                '已生成: %s（%d 份文档，%s 字符；另有 %s 份重复已略去）' % (target, n_new, chars or 0, dedup)))
    else:
        print(t('Wrote %s (%d documents, %s characters)' % (target, n_new, chars or 0),
                '已生成: %s（%d 份文档，%s 字符）' % (target, n_new, chars or 0)))
    for x in src_lines:
        print(x)
    return 0


def main(argv=None):
    global UI_LANG
    for name in ('stdout', 'stderr'):           # pythonw (the Task Scheduler) has no console
        stream = getattr(sys, name)
        if stream is None:
            setattr(sys, name, open(os.devnull, 'w'))
        else:
            try:
                stream.reconfigure(errors='replace')
            except (AttributeError, ValueError):
                pass
    args = undash(list(sys.argv[1:] if argv is None else argv))
    if hasattr(signal, 'SIGBREAK'):     # Windows: a cancel from the browser interface arrives as CTRL_BREAK
        signal.signal(signal.SIGBREAK, signal.default_int_handler)
    UI_LANG = detect_lang()
    os.environ['DOC2KB_LANG'] = UI_LANG
    level = 'WARNING'
    if '--log-level' in args:
        i = args.index('--log-level')
        level = (args[i + 1] if i + 1 < len(args) else '').upper()
        del args[i:i + 2]
    level = level if level in ('DEBUG', 'INFO', 'WARNING', 'ERROR') else os.environ.get('LOG_LEVEL', 'WARNING').upper()
    logging.basicConfig(level=level if level in ('DEBUG', 'INFO', 'WARNING', 'ERROR') else 'WARNING',
                        format=LOG_FORMAT, stream=sys.stderr)
    if os.environ.get('DOC2KB_LOG_FILE'):       # the browser interface's log: everything from DEBUG up
        root = logging.getLogger()
        for h in root.handlers:
            h.setLevel(root.level)
        try:
            fh = logging.FileHandler(os.environ['DOC2KB_LOG_FILE'], encoding='utf-8')
            fh.setFormatter(logging.Formatter(LOG_FORMAT))
            root.addHandler(fh)
            root.setLevel(logging.DEBUG)
        except OSError as e:
            log.warning('no log file: %s', e)
        log.debug('Python %s, arguments %s', sys.version.split()[0], args)
    try:
        if args and args[0] in ('--upgrade', '--rollback'):
            if not os.path.isfile(WEB):
                raise Stop(1, t('%s not found; unpack the whole doc2kb folder again.' % WEB,
                                '未找到 %s，请重新解压完整的 doc2kb 目录。' % WEB))
            return subprocess.call([sys.executable, WEB, '--lang', UI_LANG] + args)
        if not args:
            raise Stop(1, t('missing -s SOURCE (-h for help)', '缺少 -s 源目录（用 -h 查看帮助）'))
        o = parse(args)
        check(o)
        return run(o)
    except Stop as e:
        if e.msg:
            err(e.msg)
        return e.code
    except KeyboardInterrupt:
        err(t('cancelled', '已取消'))
        return 130


if __name__ == '__main__':
    sys.exit(main())
