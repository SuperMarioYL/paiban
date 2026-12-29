"""build 的写盘安全：拒绝覆盖输入文档，保存失败不截断已有 deck。"""

from __future__ import annotations

import hashlib
import re
import zipfile
from pathlib import Path

import pytest
from typer.testing import CliRunner

from paiban import cli, deck, ooxml

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "fixtures" / "sample-longdoc.md"

_ANSI = re.compile(r"\x1b\[[0-9;?]*[ -/]*[@-~]")


def plain(result) -> str:
    return _ANSI.sub("", result.output or "")


def stderr(result) -> str:
    return _ANSI.sub("", result.stderr or "")


@pytest.fixture(autouse=True)
def no_deepseek_key(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("DEEPSEEK_API_KEY", raising=False)
    monkeypatch.delenv("DEEPSEEK_BASE_URL", raising=False)


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


# --------------------------------------------------------------------------- #
# m8：-o 不能指向输入文档
# --------------------------------------------------------------------------- #


def test_build_rejects_output_path_equal_to_source(tmp_path: Path) -> None:
    source = tmp_path / "稿子.md"
    source.write_text("# 内训课程稿\n\n- 先写问题\n", encoding="utf-8")
    before = source.read_bytes()
    digest = sha256(source)
    runner = CliRunner(mix_stderr=False)

    for out_arg in (str(source), str(tmp_path / "." / source.name), str(source.resolve())):
        result = runner.invoke(cli.app, ["build", str(source), "-o", out_arg])
        assert result.exit_code == 2, plain(result)
        assert "错误：输出路径不能与输入文档相同" in stderr(result)
        assert "Traceback" not in stderr(result)
        assert source.read_bytes() == before
        assert sha256(source) == digest
        assert [entry.name for entry in tmp_path.iterdir()] == [source.name]


def test_build_to_other_path_leaves_source_untouched(tmp_path: Path) -> None:
    source = tmp_path / "稿子.md"
    source.write_text("# 内训课程稿\n\n- 先写问题\n", encoding="utf-8")
    before = source.read_bytes()
    target = tmp_path / "out.pptx"

    result = CliRunner().invoke(cli.app, ["build", str(source), "-o", str(target)])

    assert result.exit_code == 0, plain(result)
    assert source.read_bytes() == before
    assert target.is_file()
    assert zipfile.is_zipfile(target)
    assert len(ooxml.Pptx.open(target).presentation.slides) >= 2


# --------------------------------------------------------------------------- #
# m9：原子保存
# --------------------------------------------------------------------------- #


def fail_on_second_writestr(monkeypatch: pytest.MonkeyPatch) -> None:
    original = zipfile.ZipFile.writestr
    calls = {"count": 0}

    def writestr(self, zinfo_or_arcname, data, *args, **kwargs):
        calls["count"] += 1
        if calls["count"] == 2:
            raise OSError(28, "No space left on device")
        return original(self, zinfo_or_arcname, data, *args, **kwargs)

    monkeypatch.setattr(zipfile.ZipFile, "writestr", writestr)


def test_build_failed_save_keeps_existing_deck(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    target = tmp_path / "课件.pptx"
    deck.build_deck(SOURCE, template="courseware", out=target)
    before = target.read_bytes()
    digest = sha256(target)
    slides_before = len(ooxml.Pptx.open(target).presentation.slides)

    fail_on_second_writestr(monkeypatch)
    with pytest.raises(OSError):
        deck.build_deck(SOURCE, template="courseware", out=target)

    assert target.read_bytes() == before
    assert sha256(target) == digest
    assert len(ooxml.Pptx.open(target).presentation.slides) == slides_before
    assert [entry.name for entry in tmp_path.iterdir()] == [target.name]


def test_fix_failed_save_keeps_existing_deck(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    path = tmp_path / "deck.pptx"
    ooxml.emit(
        ooxml.DeckIR(
            title="未加工的 deck",
            slides=(ooxml.Slide(title="一页", bullets=(ooxml.Bullet("中文要点，。"),)),),
        )
    ).save(path)
    before = path.read_bytes()
    digest = sha256(path)
    slides_before = len(ooxml.Pptx.open(path).presentation.slides)

    fail_on_second_writestr(monkeypatch)
    with pytest.raises(OSError):
        cli.fix_command(path=path, out=None, template="courseware")

    assert path.read_bytes() == before
    assert sha256(path) == digest
    assert len(ooxml.Pptx.open(path).presentation.slides) == slides_before
    assert [entry.name for entry in tmp_path.iterdir()] == [path.name]


def test_build_success_replaces_target_without_temp_leftovers(tmp_path: Path) -> None:
    target = tmp_path / "课件.pptx"

    result = CliRunner().invoke(
        cli.app, ["build", str(SOURCE), "-o", str(target), "--template", "courseware"]
    )

    assert result.exit_code == 0, plain(result)
    reopened = ooxml.Pptx.open(target)
    assert len(reopened.presentation.slides) >= 2
    assert [entry.name for entry in tmp_path.iterdir()] == [target.name]
