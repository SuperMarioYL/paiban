"""无效 / 损坏的文档包统一走 CLI 错误边界：退出码 2、stderr「错误：」、无 traceback。"""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path

import pytest
from typer.testing import CliRunner

from paiban import cli, ooxml, typography

_ANSI = re.compile(r"\x1b\[[0-9;?]*[ -/]*[@-~]")


def plain(text: str | None) -> str:
    return _ANSI.sub("", text or "")


@pytest.fixture(autouse=True)
def no_deepseek_key(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("DEEPSEEK_API_KEY", raising=False)
    monkeypatch.delenv("DEEPSEEK_BASE_URL", raising=False)


def corrupt_package(tmp_path: Path, kind: str, suffix: str) -> Path:
    path = tmp_path / f"{kind}{suffix}"
    if kind == "broken":
        path.write_text("这不是一个 OOXML 文档包", encoding="utf-8")
    elif kind == "nocontent":
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(
                "word/document.xml" if suffix == ".docx" else "ppt/presentation.xml",
                "<x/>",
            )
    elif kind == "legacy":
        path.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 512)
    else:
        raise ValueError(kind)
    return path


def clean_deck(path: Path) -> Path:
    pptx = ooxml.emit(
        ooxml.DeckIR(
            title="封面",
            slides=(ooxml.Slide(title="一页", bullets=(ooxml.Bullet("中文要点，。"),)),),
        )
    )
    typography.CJKLayoutPass(
        body_style=typography.ParagraphStyle(font_size_pt=20.0)
    ).apply(pptx)
    pptx.save(path)
    return path


def invoke(args: list[str]):
    return CliRunner(mix_stderr=False).invoke(cli.app, args)


def assert_user_error(result) -> None:
    assert result.exit_code == 2, f"stdout={plain(result.stdout)!r} stderr={plain(result.stderr)!r}"
    error = plain(result.stderr)
    assert "错误：" in error
    assert "Traceback" not in error


@pytest.mark.parametrize("suffix", [".pptx", ".docx"])
@pytest.mark.parametrize("kind", ["broken", "nocontent", "legacy"])
def test_verify_rejects_corrupt_packages(tmp_path: Path, kind: str, suffix: str) -> None:
    path = corrupt_package(tmp_path, kind, suffix)

    assert_user_error(invoke(["verify", str(path)]))


@pytest.mark.parametrize("suffix", [".pptx", ".docx"])
@pytest.mark.parametrize("kind", ["broken", "nocontent", "legacy"])
def test_verify_json_keeps_stdout_clean_on_corrupt_packages(
    tmp_path: Path, kind: str, suffix: str
) -> None:
    path = corrupt_package(tmp_path, kind, suffix)

    result = invoke(["verify", str(path), "--json"])

    assert_user_error(result)
    stdout = plain(result.stdout).strip()
    assert stdout == "" or isinstance(json.loads(stdout), dict)


@pytest.mark.parametrize("suffix", [".pptx", ".docx"])
@pytest.mark.parametrize("kind", ["broken", "nocontent", "legacy"])
def test_build_rejects_corrupt_packages(tmp_path: Path, kind: str, suffix: str) -> None:
    path = corrupt_package(tmp_path, kind, suffix)

    assert_user_error(invoke(["build", str(path), "-o", str(tmp_path / "out.pptx")]))


def test_valid_markdown_build_still_succeeds(tmp_path: Path) -> None:
    source = tmp_path / "稿子.md"
    source.write_text("# 内训课程稿\n\n- 先写问题\n", encoding="utf-8")
    target = tmp_path / "课件.pptx"

    result = invoke(["build", str(source), "-o", str(target)])

    assert result.exit_code == 0, plain(result.stderr)
    assert "Traceback" not in plain(result.stderr)
    assert target.is_file()
    assert len(ooxml.Pptx.open(target).presentation.slides) >= 2


def test_valid_deck_verify_and_json_still_succeed(tmp_path: Path) -> None:
    path = clean_deck(tmp_path / "clean.pptx")
    runner = CliRunner(mix_stderr=False)

    text = runner.invoke(cli.app, ["verify", str(path)])
    assert text.exit_code == 0, plain(text.stderr)
    assert "Traceback" not in plain(text.stderr)

    as_json = runner.invoke(cli.app, ["verify", str(path), "--json"])
    assert as_json.exit_code == 0, plain(as_json.stderr)
    payload = json.loads(plain(as_json.stdout))
    assert payload["ok"] is True
    assert "Traceback" not in plain(as_json.stderr)


def test_invalid_template_name_exits_two_without_traceback(tmp_path: Path) -> None:
    source = tmp_path / "稿子.md"
    source.write_text("# 标题\n\n- 要点\n", encoding="utf-8")
    deck_path = clean_deck(tmp_path / "clean.pptx")

    build = invoke(
        ["build", str(source), "-o", str(tmp_path / "out.pptx"), "--template", "nope"]
    )
    verify = invoke(["verify", str(deck_path), "--template", "nope"])

    assert_user_error(build)
    assert_user_error(verify)
