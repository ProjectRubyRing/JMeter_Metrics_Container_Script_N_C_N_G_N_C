"""性能試験用メトリクス収集を、元の ECS_EFS_Dockerfile_Symboliclink_lite へ当てるパッチを作る。

  pin_method.patch           : pin 方式 (正本。本番と同じ CMD=eap) の docker/ に対する差分
                               = このリポジトリの docker/ と元の pin_method/docker/ の差分
  container_link_method.patch: コンテナ専用リンク方式 (元リポジトリの直下) の docker/ に対する差分
                               = 直下の docker/ に同じ変更を機械的に当てたもの

使い方 (このリポジトリの直下で):
  python patches/make_patches.py <ECS_EFS_Dockerfile_Symboliclink_lite のパス> [<作業ディレクトリ>]

当て方 (元リポジトリの直下で):
  git apply --check --directory=pin_method <このリポジトリ>/patches/pin_method.patch   # pin_method/ に当てる
  git apply         --directory=pin_method <このリポジトリ>/patches/pin_method.patch
  git apply --check <このリポジトリ>/patches/container_link_method.patch               # 直下の docker/ に当てる
  git apply         <このリポジトリ>/patches/container_link_method.patch
"""
import difflib
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
if len(sys.argv) < 2:
    raise SystemExit('使い方: python patches/make_patches.py <ECS_EFS_Dockerfile_Symboliclink_lite のパス> [<作業ディレクトリ>]')
SRC = sys.argv[1]
WORK = sys.argv[2] if len(sys.argv) > 2 else os.path.join(HERE, '_work')
FILES = ['docker/base/Dockerfile', 'docker/base/entrypoint.sh', 'docker/base/perf-metrics.sh',
         'docker/front/Dockerfile', 'docker/back/Dockerfile']
NEW_ONLY_FILES = {'docker/base/perf-metrics.sh'}
REQUIRED_BASE_FILES = [f for f in FILES if f not in NEW_ONLY_FILES]
NL = chr(10)


def read(p):
    if not os.path.exists(p):
        return None
    # 元リポジトリは core.autocrlf=true の Windows 作業ツリーだと CRLF になっている。
    # リポジトリの中身 (インデックス) は LF なので、LF にそろえて比較・パッチ化する
    with open(p, encoding='utf-8', newline='') as f:
        return f.read().replace(chr(13) + NL, NL)


def require_files(root, rels, label):
    missing = [rel for rel in rels if not os.path.isfile(os.path.join(root, rel))]
    if missing:
        raise SystemExit(
            '必須ファイルが見つかりません (%s: %s): %s' % (label, root, ', '.join(missing))
        )


def udiff(old_root, new_root, out):
    chunks = []
    for rel in FILES:
        a = read(os.path.join(old_root, rel))
        b = read(os.path.join(new_root, rel))
        if b is None:
            raise SystemExit('比較先ファイルが見つかりません: %s' % os.path.join(new_root, rel))
        if a is None and rel not in NEW_ONLY_FILES:
            raise SystemExit('比較元ファイルが見つかりません (新規ファイル扱い不可): %s' % os.path.join(old_root, rel))
        if a == b:
            continue
        al = [] if a is None else a.splitlines(keepends=True)
        bl = b.splitlines(keepends=True)
        fa = '/dev/null' if a is None else 'a/' + rel
        d = list(difflib.unified_diff(al, bl, fa, 'b/' + rel, n=3))
        if a is None:
            chunks.append('diff --git a/%s b/%s%snew file mode 100755%s' % (rel, rel, NL, NL))
        else:
            chunks.append('diff --git a/%s b/%s%s' % (rel, rel, NL))
        for line in d:
            chunks.append(line if line.endswith(NL) else line + NL + '\\ No newline at end of file' + NL)
    with open(out, 'w', encoding='utf-8', newline=NL) as f:
        f.write(''.join(chunks))


def rep(text, old, new, path):
    cnt = text.count(old)
    if cnt == 0:
        raise SystemExit('挿入位置が見つかりません (%s): %s' % (path, old[:60]))
    if cnt > 1:
        raise SystemExit('挿入位置が複数一致しました (%d 件, %s): %s' % (cnt, path, old[:60]))
    return text.replace(old, new)


def between(text, start, end, include_end=False):
    i = text.index(start)
    j = text.index(end, i)
    return text[i:j + (len(end) if include_end else 0)]


def write_lf(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, 'w', encoding='utf-8', newline=NL) as f:
        f.write(text)


def verify_patch_with_git(old_root, patch_path, label):
    git = shutil.which('git')
    if not git:
        return
    tmp = tempfile.mkdtemp(prefix='perf_patch_chk_')
    try:
        for rel in REQUIRED_BASE_FILES:
            t = read(os.path.join(old_root, rel))
            if t is None:
                raise SystemExit('検証用コピー元がありません (%s): %s' % (label, rel))
            write_lf(os.path.join(tmp, rel), t)
        r = subprocess.run(
            [git, 'apply', '--check', os.path.abspath(patch_path)],
            cwd=tmp,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            errors='replace',
        )
        if r.returncode != 0:
            detail = (r.stderr or r.stdout or '').strip()
            raise SystemExit('git apply --check に失敗しました (%s): %s' % (label, detail))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def commit_staged(pairs):
    """(staged_path, final_path) の組をバックアップ付きで一括置換する。途中失敗時はロールバック。"""
    pid = os.getpid()
    backups = []
    replaced = []
    try:
        for _, final in pairs:
            if os.path.exists(final):
                bak = '%s.bak.%d' % (final, pid)
                shutil.copy2(final, bak)
                backups.append((bak, final))
        for staged, final in pairs:
            os.replace(staged, final)
            replaced.append(final)
    except Exception:
        bak_map = {final: bak for bak, final in backups}
        for final in reversed(replaced):
            bak = bak_map.get(final)
            if bak and os.path.exists(bak):
                try:
                    os.replace(bak, final)
                except OSError:
                    pass
            elif os.path.exists(final):
                try:
                    os.remove(final)
                except OSError:
                    pass
        for bak, _ in backups:
            if os.path.exists(bak):
                try:
                    os.remove(bak)
                except OSError:
                    pass
        raise
    else:
        for bak, _ in backups:
            try:
                os.remove(bak)
            except OSError:
                pass


# ---- 0. 事前検証 (既存 .patch へ触れる前に両方のベースツリーを検査) ----
pin_src = os.path.join(SRC, 'pin_method')
if not os.path.isdir(SRC):
    raise SystemExit('元リポジトリが見つかりません: %s' % SRC)
require_files(ROOT, FILES, 'このリポジトリ')
require_files(pin_src, REQUIRED_BASE_FILES, 'pin_method')
require_files(SRC, REQUIRED_BASE_FILES, 'container_link')

pid = os.getpid()
pin_final = os.path.join(HERE, 'pin_method.patch')
link_final = os.path.join(HERE, 'container_link_method.patch')
pin_tmp = '%s.tmp.%d' % (pin_final, pid)
link_tmp = '%s.tmp.%d' % (link_final, pid)
dst = os.path.join(WORK, 'container_link')
dst_tmp = '%s.tmp.%d' % (dst, pid)

try:
    # ---- 1. pin 方式 (正本) ----
    udiff(pin_src, ROOT, pin_tmp)

    # ---- 2. コンテナ専用リンク方式 (直下): 同じ変更を当てる ----
    if os.path.exists(dst_tmp):
        shutil.rmtree(dst_tmp)
    os.makedirs(WORK, exist_ok=True)
    shutil.copytree(os.path.join(SRC, 'docker'), os.path.join(dst_tmp, 'docker'))
    for rel in REQUIRED_BASE_FILES:
        _p = os.path.join(dst_tmp, rel)
        _t = read(_p)
        if _t is not None:
            write_lf(_p, _t)
    mine = {rel: read(os.path.join(ROOT, rel)) for rel in FILES}

    # perf-metrics.sh はそのまま
    write_lf(os.path.join(dst_tmp, 'docker/base/perf-metrics.sh'), mine['docker/base/perf-metrics.sh'])

    # base/Dockerfile: エントリポイントの COPY の後ろに perf-metrics.sh の配置
    p = os.path.join(dst_tmp, 'docker/base/Dockerfile')
    t = read(p)
    m = mine['docker/base/Dockerfile']
    block = between(m, NL + '# 性能試験用メトリクス収集 (perf-metrics.sh)', "&& sed -i 's/\\r$//' /usr/local/bin/perf-metrics.sh" + NL, True)
    anchor = "    && sed -i 's/\\r$//' /usr/local/bin/efs-entrypoint.sh /usr/local/bin/efs-entrypoint-taskid.sh" + NL
    t = rep(t, anchor, anchor + block, p)
    t = rep(t, '#   - readonlyRootFilesystem=true 対応のエントリポイントスクリプト配置' + NL,
            '#   - readonlyRootFilesystem=true 対応のエントリポイントスクリプト配置' + NL
            + '#   - 性能試験用メトリクス収集 perf-metrics.sh の配置 (有効化は front / back のビルド引数)' + NL, p)
    write_lf(p, t)

    # front / back の Dockerfile: ビルド例の追記と、実行ユーザーへ戻す直前にビルド引数のブロック
    for side in ('front', 'back'):
        m = mine['docker/%s/Dockerfile' % side]
        example = between(m, '#' + NL + '#   # 性能試験用 (メトリクス収集を有効にする', '# ====')
        s0 = m.rindex('# --- ', 0, m.index('性能試験用メトリクス収集 (ビルド引数で有効化 / 無効化)'))
        block = m[s0:m.index('# 実行ユーザーへ戻す')]
        p = os.path.join(dst_tmp, 'docker/%s/Dockerfile' % side)
        t = read(p)
        t = rep(t, '# 実行ユーザーへ戻す', block + '# 実行ユーザーへ戻す', p)
        # ビルド例は最初の「# ====」の区切り (ヘッダーの終わり) の直前に足す
        head_end = t.index(NL + '# ====', t.index('docker build')) + 1
        t = t[:head_end] + example + t[head_end:]
        write_lf(p, t)

    # entrypoint.sh: 説明の追記と、preflight OK の直前にフック
    p = os.path.join(dst_tmp, 'docker/base/entrypoint.sh')
    t = read(p)
    m = mine['docker/base/entrypoint.sh']
    hook = m[m.index('# =============================================================================' + NL + '# 6-B. 性能試験用メトリクス収集'):m.index('say "preflight OK. starting: $(mask_args "$@")"')]
    t = rep(t, 'say "preflight OK (log-id-mode=', hook + 'say "preflight OK (log-id-mode=', p)
    intro = between(m, '#   6-B. (性能試験用イメージのみ)', '#      収集側で何が起きても JBoss の起動は止めない。' + NL, True)
    t = rep(t, '#   5. サービスが intra-web かつフロントコンテナの場合のみ、' + NL + '#      EFS 上に /mnt/data/pdf がなければ作成する。' + NL,
            '#   5. サービスが intra-web かつフロントコンテナの場合のみ、' + NL + '#      EFS 上に /mnt/data/pdf がなければ作成する。' + NL + intro, p)
    doc = m[m.index('#   PERF_METRICS_ENABLED : false (既定) | true' + NL):m.index('# =============================================================================' + NL + 'set -eu')]
    t = rep(t, '#                       へ固定したまま起動する (旧イメージの段階移行用)' + NL,
            '#                       へ固定したまま起動する (旧イメージの段階移行用)' + NL + doc, p)
    write_lf(p, t)

    udiff(SRC, dst_tmp, link_tmp)

    # ---- 3. 生成した両パッチの適用検証 ----
    verify_patch_with_git(pin_src, pin_tmp, 'pin_method.patch')
    verify_patch_with_git(SRC, link_tmp, 'container_link_method.patch')

    # ---- 4. 両方成功したときだけ本番 .patch と container_link ツリーを置換 ----
    commit_staged([(pin_tmp, pin_final), (link_tmp, link_final)])
    if os.path.exists(dst):
        shutil.rmtree(dst)
    os.replace(dst_tmp, dst)
    print('wrote', pin_final)
    print('wrote', link_final)
    print('container_link tree:', dst)
finally:
    for _p in (pin_tmp, link_tmp):
        if os.path.exists(_p):
            try:
                os.remove(_p)
            except OSError:
                pass
    if os.path.exists(dst_tmp):
        shutil.rmtree(dst_tmp, ignore_errors=True)
