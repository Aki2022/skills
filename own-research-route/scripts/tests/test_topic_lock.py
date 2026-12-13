"""topic_lock.py: one writer per topic. A second holder fails with a clear message; a stale lock (dead pid) is reported and
never silently stolen; the lock is released on success and on error."""

import json
import os

import pytest

import topic_lock


def test_second_holder_fails_while_the_first_holds_it(tmp_path):
    with topic_lock.TopicLock(tmp_path):
        with pytest.raises(topic_lock.LockError, match="書き込み中"):
            with topic_lock.TopicLock(tmp_path):
                pass


def test_lock_file_records_pid_and_start_time(tmp_path):
    with topic_lock.TopicLock(tmp_path):
        info = json.loads((tmp_path / topic_lock.LOCK_NAME).read_text(encoding="utf-8"))
    assert info["pid"] == os.getpid()
    assert info["started_at"].endswith("+00:00")


def test_released_after_success_and_after_error(tmp_path):
    with topic_lock.TopicLock(tmp_path):
        pass
    assert not (tmp_path / topic_lock.LOCK_NAME).exists()
    with pytest.raises(RuntimeError):
        with topic_lock.TopicLock(tmp_path):
            raise RuntimeError("boom")
    assert not (tmp_path / topic_lock.LOCK_NAME).exists()
    with topic_lock.TopicLock(tmp_path):  # can be taken again
        pass


def test_stale_lock_is_reported_not_stolen(tmp_path):
    dead_pid = 2**22 + 12345  # beyond the default pid range of the kernels we run on
    lock = tmp_path / topic_lock.LOCK_NAME
    lock.write_text(json.dumps({"pid": dead_pid, "started_at": "2026-12-12T00:00:00+00:00"}), encoding="utf-8")
    with pytest.raises(topic_lock.LockError, match="古い鍵"):
        with topic_lock.TopicLock(tmp_path):
            pass
    assert lock.exists()  # never silently removed


def test_unreadable_lock_content_is_not_stolen(tmp_path):
    lock = tmp_path / topic_lock.LOCK_NAME
    lock.write_text("garbage", encoding="utf-8")
    with pytest.raises(topic_lock.LockError):
        with topic_lock.TopicLock(tmp_path):
            pass
    assert lock.read_text(encoding="utf-8") == "garbage"


def test_release_does_not_remove_a_lock_it_does_not_own(tmp_path):
    lock = tmp_path / topic_lock.LOCK_NAME
    with topic_lock.TopicLock(tmp_path):
        lock.write_text(json.dumps({"pid": 1, "started_at": "x", "token": "other"}), encoding="utf-8")
    assert lock.exists()
