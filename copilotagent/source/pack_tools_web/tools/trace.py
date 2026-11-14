"""trace_java.ps1 の移植: ビルド済み .class / .jar から、起点クラスが呼ぶ自前クラスを N 段たどって .java の一覧を作る (javap 使用)"""
import os
import re
import zipfile
from collections import namedtuple, defaultdict
from dataclasses import dataclass, field

from . import common as C
from . import jdk

SEP = os.sep
Edge = namedtuple('Edge', 'kind op owner name desc')


@dataclass
class Meth:
    name: str
    abstract: bool
    desc: str = ''
    edges: list = field(default_factory=list)


@dataclass
class Cls:
    fqn: str
    source: str
    is_interface: bool
    is_abstract: bool
    super: str
    ifaces: list
    methods: list = field(default_factory=list)
    map: dict = field(default_factory=dict)


# ---------- javap 出力の解析 ----------
RE_SOURCE = re.compile(r'^Compiled from "(.+)"')
RE_HEADER = re.compile(r'^(?P<mods>(?:[\w$]+\s+)*?)(?P<kind>class|interface)\s+(?P<rest>\S.*?)\s*\{\s*$')
RE_REST = re.compile(r'^(?P<fqn>\S+)(?:\s+extends\s+(?P<ext>.+?))?(?:\s+implements\s+(?P<impl>.+))?$')
RE_MEMBER = re.compile(r'^  (\S.*?);\s*$')
RE_DESC = re.compile(r'^\s+descriptor:\s*(\S+)')
RE_CODE = re.compile(r'^\s+\d+:\s+(\w+)\s+[#\d, ]*\s*//\s*(\w+)\s+(.+)$')
RE_OPERAND = re.compile(r'^(?:(?P<owner>.+)\.)?(?P<name>"[^"]+"|[^.:"]+):(?P<desc>\S+)$')
CLASS_OPS = {'checkcast', 'instanceof', 'anewarray', 'multianewarray', 'ldc', 'ldc_w'}
PRIM = {'B': 'byte', 'C': 'char', 'D': 'double', 'F': 'float', 'I': 'int', 'J': 'long', 'S': 'short', 'Z': 'boolean', 'V': 'void'}
SKIP_CLASS = {'package-info.class', 'module-info.class'}
EXCL_SRC = re.compile(r'(^|[\\/])(target|build|\.git|out|bin|node_modules)([\\/]|$)', re.I)


def class_names(operand):
    t = operand.strip().strip('"')
    return [m.replace('/', '.') for m in re.findall(r'L([^;]+);', t)] if '[' in t else [t.replace('/', '.')]


def split_names(s):
    return [x for x in (t.strip() for t in (s or '').split(',')) if x]


def read_javap(text):
    """javap の出力 → [Cls] (メソッドごとの辺つき)"""
    result, src_name, cls, cur = [], None, None, None
    for line in re.split(r'\r?\n', text):
        if not line:
            continue
        if not line.startswith(' '):
            sm = RE_SOURCE.match(line)
            if sm:
                src_name = sm.group(1)
                continue
            h = RE_HEADER.match(line)
            if h:
                rest = h.group('rest')
                while True:
                    prev, rest = rest, re.sub(r'<[^<>]*>', '', rest)
                    if rest == prev:
                        break
                r = RE_REST.match(rest)
                if not r:
                    continue
                is_if = h.group('kind') == 'interface'
                ext = split_names(r.group('ext'))
                cls = Cls(r.group('fqn'), src_name, is_if, is_if or bool(re.search(r'\babstract\b', h.group('mods'), re.I)),
                          '' if is_if or not ext else ext[0], ext if is_if else split_names(r.group('impl')))
                result.append(cls)
                src_name, cur = None, None
            continue
        if cls is None:
            continue
        mm = RE_MEMBER.match(line)
        if mm:
            decl = mm.group(1)
            p = decl.find('(')
            if re.match(r'^static\s*\{\s*\}$', decl, re.I):
                name, abstract = '<clinit>', False
            elif p < 0:
                cur = None
                continue
            else:
                pre = decl[:p].strip()
                name = pre.split()[-1].strip('"')
                name = '<init>' if name == cls.fqn else name
                abstract = bool(re.search(r'\babstract\b', pre, re.I))
            cur = Meth(name, abstract)
            cls.methods.append(cur)
            continue
        if cur is None:
            continue
        dm = RE_DESC.match(line)
        if dm:
            if cur.desc == '':
                cur.desc = dm.group(1)
                cls.map['%s:%s' % (cur.name, cur.desc)] = cur
            continue
        cm = RE_CODE.match(line)
        if not cm:
            continue
        op, kind, operand = cm.group(1), cm.group(2), cm.group(3).strip()
        if op.startswith('invoke') and kind.lower() in ('method', 'interfacemethod'):
            o = RE_OPERAND.match(operand)
            if not o:
                continue
            owner = o.group('owner') if o.group('owner') else cls.fqn.replace('.', '/')
            if '[' in owner:
                continue
            cur.edges.append(Edge('call', op, owner.strip('"').replace('/', '.'), o.group('name').strip('"'), o.group('desc')))
        elif kind.lower() == 'field' and re.match(r'^(get|put)(field|static)$', op, re.I):
            o = RE_OPERAND.match(operand)
            if not o:
                continue
            owner = o.group('owner') if o.group('owner') else cls.fqn.replace('.', '/')
            cur.edges.append(Edge('field', op, owner.strip('"').replace('/', '.'), o.group('name'), o.group('desc')))
        elif kind.lower() == 'class' and op.lower() in CLASS_OPS:
            cur.edges.extend(Edge('class', op, n, '', '') for n in class_names(operand))
    return result


# ---------- 表示用の整形 ----------
def simple(fqn):
    return fqn[fqn.rfind('.') + 1:]


def convert_type(t):
    b = t.lstrip('[')
    n = b[1:-1].split('/')[-1] if b.startswith('L') else PRIM.get(b, '')
    return n + '[]' * (len(t) - len(b))


def format_method(cls, name, desc):
    s = simple(cls)
    inner = re.sub(r'^\((.*)\).*$', r'\1', desc)
    types = ','.join(convert_type(m) for m in re.findall(r'\[*(?:[BCDFIJSZ]|L[^;]+;)', inner))
    return '%s(%s)' % (s, types) if name == '<init>' else '%s.<clinit>' % s if name == '<clinit>' else '%s.%s(%s)' % (s, name, types)


# ---------- 第 1 段: 全クラスのヘッダとメンバ ----------
class Loaded:
    def __init__(self):
        self.classes, self.class_file, self.roots, self.jars, self.cp = {}, {}, [], [], ''


def class_files_under(folder):
    return sorted((os.path.join(d, f) for d, _, fs in os.walk(folder) for f in fs
                   if f.lower().endswith('.class') and f.lower() not in SKIP_CLASS), key=C.sort_key)


def jar_class_names(jar):
    try:
        with zipfile.ZipFile(jar) as z:
            names = z.namelist()
    except (zipfile.BadZipFile, OSError) as e:
        raise C.ToolError('jar を開けません。\n%s\n%s' % (jar, e))
    ok = (n for n in names if n.endswith('.class') and not n.startswith(('META-INF/', 'BOOT-INF/', 'WEB-INF/'))
          and n.split('/')[-1] not in SKIP_CLASS)
    return [n[:-6].replace('/', '.') for n in ok]


def load_classes(build, javap, log):
    L = Loaded()
    L.jars = [b for b in build if os.path.isfile(b) and b.lower().endswith('.jar')]
    paths = [p for b in build if os.path.isdir(b) for p in class_files_under(b)] + \
            [b for b in build if os.path.isfile(b) and b.lower().endswith('.class')]
    by_leaf = defaultdict(list)
    for p in paths:
        by_leaf[os.path.basename(p).lower()].append(p)
    used = set()
    for chunk in C.chunks(paths, 100):
        in_chunk = set(chunk)
        for ci in read_javap(jdk.javap(javap, ['-p', '-s'] + chunk, log)):
            suffix = ci.fqn.replace('.', SEP) + '.class'
            file = next((p for p in by_leaf.get((simple(ci.fqn) + '.class').lower(), [])
                         if p in in_chunk and p not in used and (p.lower() == suffix.lower() or p.lower().endswith((SEP + suffix).lower()))), None)
            if file:
                used.add(file)
            if ci.fqn in L.classes:
                log('重複 FQN (先のものを使う): %s %s' % (ci.fqn, file or ''))
                continue
            L.classes[ci.fqn] = ci
            if file:
                L.class_file[ci.fqn] = file
                root = file[:len(file) - len(suffix)].rstrip('\\/')
                if root != '' and root not in L.roots:
                    L.roots.append(root)
    for p in (p for p in paths if p not in used):
        log('読めなかった .class: ' + p)
    if L.jars:
        names = list(dict.fromkeys(n for j in L.jars for n in jar_class_names(j) if n not in L.classes))
        for ci in read_javap(jdk.javap_batched(javap, ['-p', '-s', '-classpath', os.pathsep.join(L.jars)], names, log)):
            if ci.fqn in L.classes:
                log('重複 FQN (先のものを使う): ' + ci.fqn)
            else:
                L.classes[ci.fqn] = ci
    L.cp = os.pathsep.join(L.roots + L.jars)
    return L


def resolve_build(build):
    missing = [b for b in build if not os.path.exists(b)]
    if not build:
        raise C.ToolError('ビルド出力 (フォルダか jar) を指定してください')
    if missing:
        raise C.ToolError('ビルド出力が見つかりません。\n' + '\n'.join(missing))
    return [os.path.abspath(b) for b in build]


def stop(msg, lines):
    """原因の手がかりとして javap の stderr を最大 10 行付けて失敗にする"""
    errs = [l for l in lines if l.startswith('javap stderr:')][:10]
    raise C.ToolError(msg + ('\n' + '\n'.join(errs) if errs else ''))


def need_javap(javap):
    if not javap:
        raise C.ToolError('javap が見つかりません。\nJDK（JRE ではなく）のフォルダを config.bat の JDK_DIR か画面上部の JDK パスに指定してください。')


def list_classes(build, javap, log=lambda m: None):
    """第 1 段だけ実行して、入力のクラス名の一覧 (無名クラス C$1 は除く) を返す"""
    need_javap(javap)
    build = resolve_build(build)
    lines = []
    L = load_classes(build, javap, lambda m: (lines.append(m), log(m)))
    if not L.classes:
        stop('クラスが見つかりません。\nログ: javap の出力を確認してください。', lines)
    return sorted((k for k in L.classes if not re.search(r'\$\d', k)), key=C.sort_key)


# ---------- 起点・サブタイプ・入れ子 ----------
def select_custom(classes, prefix_text):
    pre = [x for x in re.split(r'[,\s]+', prefix_text or '') if x]
    return {k: v for k, v in classes.items() if not pre or any(k.startswith(p) for p in pre)}


def resolve_start(s, custom, class_file):
    s = (s or '').strip()
    if s == '':
        raise C.ToolError('起点クラスを入力または選択してください')
    if s.lower().endswith('.class') and os.path.isfile(s):
        full = os.path.normcase(os.path.abspath(s))
        hit = [k for k in custom if k in class_file and os.path.normcase(class_file[k]) == full]
        if not hit:
            raise C.ToolError('この .class は入力の中にありません: ' + s)
        return hit[0]
    n = s.replace('/', '.')
    if n in custom:
        return n
    hits = sorted((k for k in custom if simple(k) == n), key=C.sort_key)
    if len(hits) == 1:
        return hits[0]
    if hits:
        raise C.ToolError('同じ名前のクラスが複数あります。FQN で指定してください。\n' + '\n'.join(hits[:10]))
    raise C.ToolError('起点クラスが見つかりません (自前クラスの接頭辞の外かもしれません): ' + s)


def build_children(custom):
    ch = defaultdict(list)
    for c, ci in custom.items():
        for p in [ci.super] + ci.ifaces:
            if p and p in custom:
                ch[p].append(c)
    return ch


def build_nested(custom):
    nested = defaultdict(list)
    for n in (k for k in custom if '$' in k):
        for i in (i for i, ch in enumerate(n) if ch == '$'):
            if n[:i] in custom:
                nested[n[:i]].append(n)
    return nested


# ---------- .java への対応 ----------
class Sources:
    def __init__(self, src):
        self.src = src
        files = sorted((os.path.join(d, f) for d, _, fs in os.walk(src) for f in fs if f.lower().endswith('.java')), key=C.sort_key)
        self.by_name = defaultdict(list)
        for f in files:
            self.by_name[os.path.basename(f).lower()].append(f)
        self.excl = {f for f in files if EXCL_SRC.search(f[len(src):])}
        self.count = len(files)
        self.files = files
        self.cache = {}

    def rank(self, paths):
        return sorted(paths, key=lambda p: (p in self.excl, len(p)))

    def find(self, ci, log):
        fqn = ci.fqn
        pkg = fqn[:fqn.rfind('.')] if '.' in fqn else ''
        outer = next((x for x in simple(fqn).split('$') if x), '')
        fname = ci.source or outer + '.java'
        key = '%s|%s' % (pkg, fname)
        if key in self.cache:
            return self.cache[key]
        pkg_path = pkg.replace('.', SEP)
        suffix = SEP + pkg_path + SEP + fname if pkg_path else SEP + fname
        cands = self.by_name.get(fname.lower(), [])
        hit = next(iter(self.rank(p for p in cands if p.lower().endswith(suffix.lower()))), None)
        if not hit:
            hit = next(iter(self.rank(p for p in cands if self._pkg_is(p, pkg))), None)
        if not hit:
            hit = self._by_declaration(outer, pkg_path)
            if hit:
                log('推定: %s -> %s' % (fqn, hit))
        self.cache[key] = hit
        return hit

    @staticmethod
    def _pkg_of(path):
        m = re.search(r'(?m)^\s*package\s+([\w.]+)\s*;', C.read_text(path))
        return m.group(1) if m else None

    def _pkg_is(self, path, pkg):
        p = self._pkg_of(path)
        return (p == pkg) if p is not None else pkg == ''

    def _by_declaration(self, outer, pkg_path):
        """最後の手段: 同じパッケージのディレクトリの .java から、外側クラスの宣言を含むものを探す"""
        decl = re.compile(r'\b(class|interface|enum)\s+' + re.escape(outer) + r'\b')

        def declares(p):
            body = C.read_text(p)
            if not pkg_path and re.search(r'(?m)^\s*package\s+([\w.]+)\s*;', body):
                return False
            body = re.sub(r'//[^\r\n]*', ' ', re.sub(r'/\*.*?\*/', ' ', body, flags=re.S))
            return bool(decl.search(body))
        near = (p for p in self.files if not pkg_path or os.path.dirname(p).lower().endswith((SEP + pkg_path).lower()))
        return next(iter(self.rank(p for p in near if declares(p))), None)


# ---------- 実行 ----------
def run(build, src, start, depth=3, prefix='', out_dir='.', javap=None, log=lambda m: None):
    """build (フォルダ / .class / jar の一覧) から start をたどり、out_dir に trace.csv など 4 つを書く"""
    lines = []

    def L(m):
        lines.append(m)
        log(m)
    need_javap(javap)
    build = resolve_build(build)
    if not src or not os.path.isdir(src):
        raise C.ToolError('ソースのフォルダが見つかりません。\n%s' % src)
    src = os.path.abspath(src)
    depth = int(depth or 0)
    L_ver = jdk.javap(javap, ['-version'], L).strip()
    L('javap: ' + javap)
    L('javap version: ' + L_ver)
    L('入力: ' + ' ; '.join(build))
    L('ソース: ' + src)
    L('[1/3] クラスの一覧を読んでいます (javap -p -s) ...')
    loaded = load_classes(build, javap, L)
    classes = loaded.classes
    L('クラスパス: ' + loaded.cp)
    L('入力のクラス数: %d' % len(classes))
    if not classes:
        stop('クラスが見つかりません。\nログ: javap の出力を確認してください。', lines)
    L('    入力のクラス数: %d' % len(classes))

    custom = select_custom(classes, prefix)
    start_fqn = resolve_start(start, custom, loaded.class_file)
    L('起点: %s / 段数: %s / 自前クラス数: %d / 接頭辞: %s' % (start_fqn, '無制限' if depth <= 0 else depth, len(custom), prefix or '(自動)'))

    children, nested = build_children(custom), build_nested(custom)
    sub_cache = {}

    def subtypes(t):
        if t not in sub_cache:
            seen, stack = set(), [t]
            while stack:
                for y in (y for y in children.get(stack.pop(), []) if y not in seen):
                    seen.add(y)
                    stack.append(y)
            sub_cache[t] = sorted(seen, key=C.sort_key)
        return sub_cache[t]

    reached, rows, row_seen, nxt = {}, [], set(), []

    def add_row(cls, reason, frm, to):
        if (cls, reason, frm, to) not in row_seen:
            row_seen.add((cls, reason, frm, to))
            rows.append((reached[cls], cls, reason, frm, to, len(rows)))

    def reach(cls, level, reason, frm, to, with_nested=True):
        if cls in reached:
            add_row(cls, reason, frm, to)
            return
        reached[cls] = level
        nxt.append(cls)
        add_row(cls, reason, frm, to)
        if with_nested:
            for n in sorted(nested.get(cls, []), key=C.sort_key):
                reach(n, level, '内部クラス', simple(cls) + '.class', simple(n) + '.class', False)

    def details(names):
        flags = ['-c', '-p', '-s'] + (['-classpath', loaded.cp] if loaded.cp else [])
        h = {}
        for ci in read_javap(jdk.javap_batched(javap, flags, names, L)):
            h.setdefault(ci.fqn, ci)
        return h

    L('[2/3] 起点からたどっています ...')
    reach(start_fqn, 0, '起点', '', '')
    frontier, level = list(nxt), 0
    while frontier and (depth <= 0 or level < depth):
        L('    段 %d : %d クラスを読みます (javap -c)' % (level, len(frontier)))
        detail = details(frontier)
        for c in (c for c in frontier if c not in detail):
            L('javap で読めなかったクラス: ' + c)
        nxt.clear()
        nl = level + 1
        for c in (c for c in frontier if c in detail):
            ci, cs = detail[c], simple(c)
            for p in (p for p in [ci.super] + ci.ifaces if p and p in custom and p != c):
                reach(p, nl, '継承', cs + '.class', simple(p) + '.class')
            for m in ci.methods:
                frm = format_method(c, m.name, m.desc)
                for e in (e for e in m.edges if e.owner in custom):
                    t = e.owner
                    if e.kind == 'call':
                        if t != c:
                            reach(t, nl, '呼び出し', frm, format_method(t, e.name, e.desc))
                        if e.op in ('invokeinterface', 'invokevirtual') and (custom[t].is_interface or custom[t].is_abstract):
                            impls = [(s, custom[s].map.get('%s:%s' % (e.name, e.desc))) for s in subtypes(t) if s != c]
                            for s in (s for s, im in impls if im and not im.abstract):
                                reach(s, nl, '実装候補', frm, format_method(s, e.name, e.desc))
                    elif t != c:
                        to = '%s.%s' % (simple(t), e.name) if e.kind == 'field' else simple(t) + '.class'
                        reach(t, nl, '参照(フィールド・型)', frm, to)
        frontier, level = list(nxt), level + 1
    L('    到達クラス数: %d (最大の段 %d)' % (len(reached), max(reached.values())))

    L('[3/3] .java を探しています ...')
    sources = Sources(src)
    L('.java の数: %d' % sources.count)
    src_of = {k: sources.find(classes[k], L) for k in reached}
    found = list(dict.fromkeys(v for v in src_of.values() if v))
    no_source = [k for k in reached if not src_of[k]]

    os.makedirs(out_dir, exist_ok=True)
    out_dir = os.path.abspath(out_dir)
    outputs = [os.path.join(out_dir, 'trace_files.txt')]
    C.write_lines(outputs[0], found)
    if no_source:
        outputs.append(os.path.join(out_dir, 'trace_nosource.txt'))
        C.write_lines(outputs[-1], no_source)

    def csv_row(r):
        f = src_of[r[1]]
        rel = f[len(src):].lstrip('\\/') if f else 'ソースなし'
        return '%d,%s' % (r[0], ','.join(map(C.esc, (r[1], rel, r[2], r[3], r[4]))))
    csv_path = os.path.join(out_dir, 'trace.csv')
    C.write_lines(csv_path, ['段,クラス,javaファイル,理由,呼び出し元メソッド,呼び出し先メソッド']
                  + [csv_row(r) for r in sorted(rows, key=lambda r: (r[0], r[5]))], bom=True)
    outputs.append(csv_path)
    L('到達クラス数: %d / .java: %d / ソースなし: %d' % (len(reached), len(found), len(no_source)))
    L('終了: ' + C.now_text())
    log_path = os.path.join(out_dir, 'trace_log.txt')
    C.write_lines(log_path, lines)
    outputs.append(log_path)
    log('完了: .java %d 件 / ソースなし %d 件 -> %s' % (len(found), len(no_source), out_dir))
    return {'start': start_fqn, 'depth': depth, 'reached': len(reached), 'found': found, 'no_source': no_source,
            'outputs': outputs, 'list_file': outputs[0], 'src': src}
