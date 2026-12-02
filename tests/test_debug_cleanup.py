"""Regression tests for clear_stale_debug_artifacts()."""

import shutil

import extractpdfs


def test_stale_artifacts_removed_and_live_ones_kept(sandbox):
    (sandbox / "Input" / "2021" / "111111.pdf").write_bytes(b"%PDF-1.4 stub")
    (sandbox / "Input" / "2021" / "a_b.pdf").write_bytes(b"%PDF-1.4 stub")
    debug = sandbox / "_debug"
    debug.mkdir()
    (debug / "111111.txt").write_text("dump for an input that still exists")
    (debug / "a_b.txt").write_text("dump whose name contains an underscore")
    (debug / "999999.txt").write_text("dump for an input that was deleted")
    (debug / "notes.md").write_text("not a debug artifact")
    (debug / "subdir").mkdir()
    (debug / "subdir" / "999999.txt").write_text("inside an unrelated subdirectory")

    extractpdfs.clear_stale_debug_artifacts()

    assert (debug / "111111.txt").is_file(), "live artifact must be kept"
    assert (debug / "a_b.txt").is_file(), "live artifact with underscore must be kept"
    assert not (debug / "999999.txt").exists(), "stale artifact must be removed"
    assert (debug / "notes.md").is_file(), "non-.txt files must be left alone"
    assert (debug / "subdir" / "999999.txt").is_file(), "subdirectories must be left alone"


def test_missing_debug_dir_is_a_noop(sandbox):
    assert not (sandbox / "_debug").exists()
    extractpdfs.clear_stale_debug_artifacts()  # must not raise


def test_everything_stale_when_input_tree_gone(sandbox):
    shutil.rmtree(sandbox / "Input")
    debug = sandbox / "_debug"
    debug.mkdir()
    (debug / "111111.txt").write_text("stale")

    extractpdfs.clear_stale_debug_artifacts()

    assert not (debug / "111111.txt").exists()


def test_artifact_name_matches_debug_dump_naming(sandbox):
    # The cleanup must use exactly the identifier rule debug_dump writes with,
    # otherwise live artifacts would be pruned.
    from pathlib import Path
    pdf = Path("Input/2021/weird_name.pdf")
    assert extractpdfs.debug_artifact_name(pdf) == "weird_name"

    # and debug_dump must honour it
    import inspect
    src = inspect.getsource(extractpdfs.debug_dump)
    assert "debug_artifact_name" in src
