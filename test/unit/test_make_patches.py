"""Exercise publication and recovery using a disposable copy of the patch generator."""
import os
from pathlib import Path
import runpy
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch


class PatchPublication(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        repo = Path(__file__).resolve().parents[2]
        self.script = root / "repo/patches/make_patches.py"
        self.script.parent.mkdir(parents=True)
        shutil.copy2(repo / "patches/make_patches.py", self.script)
        shutil.copytree(repo / "docker", root / "repo/docker")
        self.source = root / "source"
        docker = self.source / "docker"
        (docker / "base").mkdir(parents=True)
        (docker / "base/Dockerfile").write_text(
            "#   - readonlyRootFilesystem=true 対応のエントリポイントスクリプト配置\n"
            "    && sed -i 's/\\r$//' /usr/local/bin/efs-entrypoint.sh /usr/local/bin/efs-entrypoint-taskid.sh\n",
            encoding="utf-8")
        (docker / "base/entrypoint.sh").write_text(
            "#   5. サービスが intra-web かつフロントコンテナの場合のみ、\n"
            "#      EFS 上に /mnt/data/pdf がなければ作成する。\n"
            "#                       へ固定したまま起動する (旧イメージの段階移行用)\n"
            'say "preflight OK (log-id-mode=test)"\n', encoding="utf-8")
        for side in ("front", "back"):
            (docker / side).mkdir()
            (docker / side / "Dockerfile").write_text(
                "# docker build\n# ====\n# 実行ユーザーへ戻す\n", encoding="utf-8")
        shutil.copytree(docker, self.source / "pin_method/docker")
        self.pin = self.script.parent / "pin_method.patch"
        self.link = self.script.parent / "container_link_method.patch"
        self.pin.write_bytes(b"old-pin")
        self.link.write_bytes(b"old-link")
        self.tree = root / "work/container_link"
        self.tree.mkdir(parents=True)
        (self.tree / "previous").write_bytes(b"old-tree")

    def generate(self, fail_tree=True, fail_restore=False):
        replace = os.replace

        def publish(src, dst):
            if fail_tree and Path(dst) == self.tree and ".tmp." in Path(src).name:
                raise PermissionError("tree publication failed")
            if fail_restore and Path(dst) == self.pin and ".bak." in Path(src).name:
                raise PermissionError("restore failed")
            replace(src, dst)

        argv = [str(self.script), str(self.source), str(self.tree.parent)]
        with patch.object(sys, "argv", argv), patch.object(os, "replace", publish):
            runpy.run_path(str(self.script), run_name="__main__")

    def test_success_publishes_complete_set(self):
        self.generate(fail_tree=False)
        for path in (self.pin, self.link):
            self.assertIn(b"+++ b/docker/base/perf-metrics.sh", path.read_bytes())
        self.assertFalse((self.tree / "previous").exists())
        script = Path("docker/base/perf-metrics.sh")
        self.assertEqual((self.tree / script).read_bytes(), (self.script.parents[1] / script).read_bytes())

    def test_tree_publication_failure_restores_both_patches_and_tree(self):
        with self.assertRaisesRegex(PermissionError, "tree publication failed"):
            self.generate()
        self.assertEqual(self.pin.read_bytes(), b"old-pin")
        self.assertEqual(self.link.read_bytes(), b"old-link")
        self.assertEqual((self.tree / "previous").read_bytes(), b"old-tree")
        for folder in (self.tree.parent, self.script.parent):
            self.assertFalse(list(folder.glob("*.bak.*")))
            self.assertFalse(list(folder.glob("*.tmp.*")))

    def test_failed_restore_preserves_backup_and_reports_location(self):
        with self.assertRaises(RuntimeError) as error:
            self.generate(fail_restore=True)
        backup, = self.pin.parent.glob("pin_method.patch.bak.*")
        self.assertIn(str(backup), str(error.exception))
        self.assertEqual(backup.read_bytes(), b"old-pin")
        self.assertEqual(self.link.read_bytes(), b"old-link")
        self.assertEqual((self.tree / "previous").read_bytes(), b"old-tree")


if __name__ == "__main__":
    unittest.main()
