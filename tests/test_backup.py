# -*- coding: utf-8 -*-
"""Резервные копии: создание, проверка и восстановление при следующем запуске."""

import os
import tempfile
import unittest
import datetime

from core import backup
from core import db as core_db
from core import paths as core_paths


class BackupTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_backup_test_")
        self._old_root = os.environ.get("UCHET_ROOT")
        os.environ["UCHET_ROOT"] = self._tmp.name
        core_paths.set_project_root(self._tmp.name)
        core_paths.ensure_dirs()
        self.conn = core_db.init_db()
        core_db.set_state(self.conn, "backup_test_value", "до копии")
        self.conn.commit()

    def tearDown(self):
        try:
            self.conn.close()
        except Exception:
            pass
        core_db.close_shared()
        core_paths.set_project_root(None)
        if self._old_root is None:
            os.environ.pop("UCHET_ROOT", None)
        else:
            os.environ["UCHET_ROOT"] = self._old_root
        try:
            self._tmp.cleanup()
        except OSError:
            # Лог-файл ещё может держать обработчик logging; каталог во
            # временной папке, поэтому просто оставляем его до перезагрузки.
            pass

    def test_backup_copy_and_restore_on_next_start(self):
        path = backup.backup_database(kind="manual")
        self.assertTrue(os.path.isfile(path))
        self.assertTrue(backup.integrity_check(path)[0])

        core_db.set_state(self.conn, "backup_test_value", "после копии")
        self.conn.commit()
        backup.schedule_restore(path)
        self.assertTrue(os.path.isfile(backup.pending_restore_path()))
        self.conn.close()
        core_db.close_shared()

        restored = backup.apply_pending_restore()
        self.assertEqual(restored, core_db.db_path())
        self.assertFalse(os.path.exists(backup.pending_restore_path()))
        conn = core_db.init_db()
        try:
            self.assertEqual(
                core_db.get_state(conn, "backup_test_value"), "до копии"
            )
            self.assertTrue(core_db.get_state(conn, "backup_restored_at"))
        finally:
            conn.close()

    def test_copy_to_external_folder(self):
        target = os.path.join(self._tmp.name, "внешняя", "копия.db")
        os.makedirs(os.path.dirname(target))
        path = backup.backup_database(kind="manual", dest_path=target)
        self.assertEqual(path, target)
        self.assertTrue(os.path.isfile(target))
        self.assertTrue(backup.integrity_check(target)[0])

    def test_bad_file_is_not_scheduled(self):
        bad = os.path.join(self._tmp.name, "bad.db")
        with open(bad, "wb") as file:
            file.write(b"not a database")
        with self.assertRaises(backup.BackupError):
            backup.schedule_restore(bad)

    def test_config_and_external_folder(self):
        external = os.path.join(self._tmp.name, "внешний_диск", "копии")
        config = backup.save_config(
            self.conn,
            external,
            interval_minutes=30,
            daily_time="00:00",
            auto_enabled=True,
            daily_enabled=True,
        )
        self.assertTrue(config["configured"])
        self.assertEqual(config["root"], os.path.abspath(external))
        self.assertEqual(config["interval_minutes"], 30)
        self.assertEqual(config["daily_time"], "00:00")

        path = backup.backup_database(kind="manual")
        self.assertTrue(path.startswith(os.path.abspath(external)))
        self.assertTrue(os.path.isfile(path))
        self.assertTrue(backup.integrity_check(path)[0])
        self.assertIn(path, backup.list_backups("manual"))

        daily = backup.daily_backup(today="2026-12-29")
        self.assertTrue(daily)
        self.assertTrue(os.path.isfile(daily))
        self.assertIsNone(backup.daily_backup(today="2026-12-29"))

        status = backup.backup_status(conn=self.conn)
        self.assertEqual(status["root"], os.path.abspath(external))
        self.assertEqual(status["manual_count"], 1)
        self.assertEqual(status["daily_count"], 1)

    def test_due_daily_and_auto(self):
        external = os.path.join(self._tmp.name, "расписание")
        config = backup.save_config(
            self.conn,
            external,
            interval_minutes=30,
            daily_time="00:00",
            auto_enabled=True,
            daily_enabled=True,
        )
        now = datetime.datetime.now().replace(second=0, microsecond=0)
        due = backup.backup_due(config, os.path.abspath(external), now)
        self.assertTrue(due["daily"])
        self.assertTrue(due["auto"])
        backup.daily_backup(today=now.strftime("%Y-%m-%d"))
        backup.backup_database(kind="auto")
        due = backup.backup_due(
            config, os.path.abspath(external), now + datetime.timedelta(minutes=10)
        )
        self.assertFalse(due["daily"])
        self.assertFalse(due["auto"])
        due = backup.backup_due(
            config, os.path.abspath(external), now + datetime.timedelta(minutes=31)
        )
        self.assertTrue(due["auto"])

        disabled = dict(config, daily_enabled=False, auto_enabled=False)
        due = backup.backup_due(
            disabled, os.path.abspath(external), datetime.datetime(2026, 12, 30, 0, 0, 0)
        )
        self.assertFalse(due["daily"])
        self.assertFalse(due["auto"])

    def test_local_backups_migrated_on_first_setup(self):
        local = backup.backup_database(kind="manual")
        self.assertTrue(os.path.isfile(local))
        external = os.path.join(self._tmp.name, "новое_место")
        backup.save_config(self.conn, external, interval_minutes=30)
        copied = os.path.join(
            os.path.abspath(external), "manual", os.path.basename(local)
        )
        self.assertTrue(os.path.isfile(copied))

    def test_auto_overwrites_and_keeps_previous_until_verified(self):
        external = os.path.join(self._tmp.name, "перезапись")
        backup.save_config(self.conn, external, interval_minutes=30, migrate_local=False)
        first = backup.backup_database(kind="auto")
        self.assertEqual(os.path.basename(first), "uchet_auto.db")
        auto_dir = os.path.dirname(first)
        # Старые файлы этого вида убираются только после успешной замены.
        legacy = os.path.join(auto_dir, "uchet_20200101_000000.db")
        with open(legacy, "wb") as handle:
            handle.write(b"old")
        second = backup.backup_database(kind="auto")
        self.assertEqual(second, first)
        self.assertEqual(
            [n for n in os.listdir(auto_dir) if n.endswith(".db")],
            ["uchet_auto.db"],
        )
        with open(first, "rb") as handle:
            old_bytes = handle.read()
        original_check = backup.integrity_check
        backup.integrity_check = lambda _path: (False, "test failure")
        try:
            with self.assertRaises(backup.BackupError):
                backup.backup_database(kind="auto")
        finally:
            backup.integrity_check = original_check
        # Новая копия не прошла проверку — предыдущая цела и не удалена.
        with open(first, "rb") as handle:
            self.assertEqual(handle.read(), old_bytes)
        self.assertFalse(
            [n for n in os.listdir(auto_dir) if ".tmp-" in n]
        )

    def test_daily_overwrites_same_file_on_next_day(self):
        external = os.path.join(self._tmp.name, "дневная")
        backup.save_config(self.conn, external, daily_time="00:00", migrate_local=False)
        first = backup.daily_backup(today="2026-12-29")
        self.assertEqual(os.path.basename(first), "uchet_daily.db")
        # Сдвигаем дату файла на вчера: на следующий день он перезапишется.
        yesterday = datetime.datetime.now() - datetime.timedelta(days=1)
        os.utime(first, (yesterday.timestamp(), yesterday.timestamp()))
        second = backup.daily_backup(today=datetime.date.today().isoformat())
        self.assertEqual(second, first)
        self.assertEqual(
            [n for n in os.listdir(os.path.dirname(first)) if n.endswith(".db")],
            ["uchet_daily.db"],
        )


if __name__ == "__main__":
    unittest.main()
