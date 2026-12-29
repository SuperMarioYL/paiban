"""文档结构 → SlidePlan 的两条来源：分页与 .txt 列表解析。

分页（每页最多 6 条要点，超出出「（续）」页）必须对规则切分与模型分段同时成立；
.txt 的 ASCII 编号列表是列表标记，不是章节编号。
"""

from __future__ import annotations

import json
import socket
import threading
import time
from pathlib import Path

import pytest

from paiban import deck

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "fixtures" / "sample-longdoc.md"
GOLDEN = json.loads((ROOT / "fixtures" / "golden" / "expected-props.json").read_text("utf-8"))


class _Message:
    def __init__(self, content: str) -> None:
        self.content = content


class _Choice:
    def __init__(self, content: str) -> None:
        self.message = _Message(content)


class _Response:
    def __init__(self, content: str) -> None:
        self.choices = [_Choice(content)]


class _Completions:
    def __init__(self, content: str) -> None:
        self._content = content

    def create(self, **_kwargs) -> _Response:
        return _Response(self._content)


class FakeClient:
    """只实现 plan_slides 用到的那一小块 OpenAI 客户端接口。"""

    def __init__(self, content: str) -> None:
        self.chat = type("Chat", (), {"completions": _Completions(content)})()


def outline_with_heading() -> deck.DocOutline:
    return deck.DocOutline(
        title="封面标题",
        blocks=(deck.DocBlock(deck.BLOCK_HEADING, "第一讲 · 问题", 1),),
    )


# --------------------------------------------------------------------------- #
# 分页
# --------------------------------------------------------------------------- #


def test_model_plan_paginates_at_six_bullets() -> None:
    """10 条要点必须分成 6 + 4 两页，第二页标题带「（续）」。"""
    payload = json.dumps(
        {
            "slides": [
                {
                    "title": "十个要点",
                    "bullets": [f"要点{index}" for index in range(1, 11)],
                    "notes": "讲稿",
                }
            ]
        }
    )
    plan = deck.plan_slides(outline_with_heading(), client=FakeClient(payload))

    assert plan.source == deck.PLAN_SOURCE_DEEPSEEK
    assert [len(slide.bullets) for slide in plan.slides] == [6, 4]
    assert plan.slides[0].title == "十个要点"
    assert plan.slides[1].title == f"十个要点{deck.CONTINUATION_SUFFIX}"
    assert plan.slides[0].notes == "讲稿"
    assert plan.slides[1].notes == ""


def test_rules_plan_pagination_matches_golden() -> None:
    """规则路径的分页结果仍与 golden 记录的页标题一致（重构不许改输出）。"""
    plan = deck.plan_slides(deck.read_document(SOURCE))

    assert plan.source == deck.PLAN_SOURCE_RULES
    assert [slide.title for slide in plan.slides] == GOLDEN["slide_titles"]
    assert len(plan.slides) == GOLDEN["totals"]["content_slides"]


# --------------------------------------------------------------------------- #
# .txt 编号列表
# --------------------------------------------------------------------------- #


def test_numbered_list_in_txt_stays_bullets(tmp_path: Path) -> None:
    """.txt 里的 ASCII 编号行是列表项，不是章节标题。"""
    source = tmp_path / "讲稿.txt"
    source.write_text(
        "内训讲稿\n\n这一节讲清楚三件事。\n\n1. 先问清楚要回答什么问题\n2. 数据从哪来\n3. 把表格读成结构\n",
        encoding="utf-8",
    )
    outline = deck.read_document(source)

    bullets = [block for block in outline.blocks if block.kind == deck.BLOCK_BULLET]
    assert [block.text for block in bullets] == [
        "先问清楚要回答什么问题",
        "数据从哪来",
        "把表格读成结构",
    ]
    assert all(block.level == 0 for block in bullets)
    assert not [block for block in outline.blocks if block.kind == deck.BLOCK_HEADING]

    plan = deck.plan_slides(outline)
    assert [len(slide.bullets) for slide in plan.slides] == [3]


def test_chinese_numbered_lines_are_still_headings(tmp_path: Path) -> None:
    """中文编号（一、 / 1、）仍是章节标题。"""
    source = tmp_path / "讲稿.txt"
    source.write_text(
        "内训讲稿\n\n一、先问清楚\n正文一段。\n\n1、数据从哪来\n正文两段。\n",
        encoding="utf-8",
    )
    outline = deck.read_document(source)

    headings = [block for block in outline.blocks if block.kind == deck.BLOCK_HEADING]
    assert [(block.level, block.text) for block in headings] == [
        (2, "一、先问清楚"),
        (2, "1、数据从哪来"),
    ]


# --------------------------------------------------------------------------- #
# YAML frontmatter
# --------------------------------------------------------------------------- #


def test_rule_pair_document_keeps_heading_and_intro(tmp_path: Path) -> None:
    """以 --- 分隔线开头的稿子不是 frontmatter：H1、导语与后续章节都保留。"""
    source = tmp_path / "内训.md"
    source.write_text(
        "---\n"
        "# 内训课程稿\n\n"
        "第一部分讲如何把问题写清楚。\n\n"
        "---\n\n"
        "## 课时一 · 问题\n\n"
        "- 先写问题\n",
        encoding="utf-8",
    )

    outline = deck.read_document(source)

    assert outline.title == "内训课程稿"
    assert [(block.kind, block.level, block.text) for block in outline.blocks] == [
        (deck.BLOCK_HEADING, 1, "内训课程稿"),
        (deck.BLOCK_PARAGRAPH, 0, "第一部分讲如何把问题写清楚。"),
        (deck.BLOCK_HEADING, 2, "课时一 · 问题"),
        (deck.BLOCK_BULLET, 0, "先写问题"),
    ]
    plan = deck.plan_slides(outline)
    assert [slide.title for slide in plan.slides] == ["内训课程稿", "课时一 · 问题"]
    assert plan.slides[0].bullets[0].text == "第一部分讲如何把问题写清楚。"


def test_real_yaml_frontmatter_is_still_stripped(tmp_path: Path) -> None:
    source = tmp_path / "课程.md"
    source.write_text(
        "---\ntitle: 课程\n---\n# 课程标题\n\n正文。\n", encoding="utf-8"
    )

    outline = deck.read_document(source)

    assert outline.title == "课程标题"
    assert [block.text for block in outline.blocks] == ["课程标题", "正文。"]


# --------------------------------------------------------------------------- #
# UTF-8 BOM
# --------------------------------------------------------------------------- #


@pytest.mark.parametrize(
    ("filename", "text", "expected_title", "expected_slide"),
    [
        (
            "课程稿.md",
            "# 课程标题\n\n## 第一章\n\n- 要点一\n",
            "课程标题",
            "第一章",
        ),
        (
            "讲稿.txt",
            "内训讲稿\n\n第一章 开场\n\n- 第一点\n1. 第二点\n",
            "内训讲稿",
            "第一章 开场",
        ),
    ],
)
def test_bom_and_plain_text_parse_identically(
    tmp_path: Path,
    filename: str,
    text: str,
    expected_title: str,
    expected_slide: str,
) -> None:
    plain = tmp_path / f"plain-{filename}"
    bom = tmp_path / f"bom-{filename}"
    plain.write_text(text, encoding="utf-8")
    bom.write_text(text, encoding="utf-8-sig")

    plain_outline = deck.read_document(plain)
    bom_outline = deck.read_document(bom)

    assert bom_outline.title == plain_outline.title == expected_title
    assert "\ufeff" not in bom_outline.title
    assert bom_outline.blocks == plain_outline.blocks
    bom_plan = deck.plan_slides(bom_outline)
    plain_plan = deck.plan_slides(plain_outline)
    assert bom_plan.slides == plain_plan.slides
    assert bom_plan.slides[0].title == expected_slide


# --------------------------------------------------------------------------- #
# 模型返回形状校验
# --------------------------------------------------------------------------- #


def planning_outline() -> deck.DocOutline:
    return deck.DocOutline(
        title="封面标题",
        blocks=(
            deck.DocBlock(deck.BLOCK_HEADING, "第一讲 · 问题", 1),
            deck.DocBlock(deck.BLOCK_BULLET, "要点A", 0),
            deck.DocBlock(deck.BLOCK_PARAGRAPH, "说明文字", 0),
        ),
    )


def plan_texts(plan: deck.SlidePlan) -> str:
    parts: list[str] = []
    for slide in plan.slides:
        parts.append(slide.title)
        parts.extend(bullet.text for bullet in slide.bullets)
        parts.append(slide.notes)
    return "\n".join(parts)


def test_malformed_model_plan_falls_back_to_rules() -> None:
    """bullets 是字符串等偏离 schema 的返回：拒绝并降级，原文内容不丢。"""
    payload = json.dumps(
        {"slides": [{"title": "第一讲", "bullets": "要点A", "notes": "讲稿"}]}
    )
    plan = deck.plan_slides(planning_outline(), client=FakeClient(payload))

    assert plan.source == deck.PLAN_SOURCE_RULES
    assert plan.fallback_reason
    text = plan_texts(plan)
    for content in ("第一讲 · 问题", "要点A", "说明文字"):
        assert content in text


@pytest.mark.parametrize(
    "entry",
    [
        {"title": "一页", "bullets": [{"x": 1}]},
        {"title": "一页", "bullets": None},
        "不是对象",
        {"title": "", "bullets": [], "notes": ""},
    ],
)
def test_malformed_model_entries_are_rejected(entry: object) -> None:
    payload = json.dumps({"slides": [entry]})
    plan = deck.plan_slides(planning_outline(), client=FakeClient(payload))

    assert plan.source == deck.PLAN_SOURCE_RULES
    assert plan.fallback_reason
    assert "要点A" in plan_texts(plan)


def test_valid_model_plan_keeps_bullets() -> None:
    payload = json.dumps(
        {"slides": [{"title": "一页", "bullets": ["要点A", "要点B"], "notes": "讲稿"}]}
    )
    plan = deck.plan_slides(planning_outline(), client=FakeClient(payload))

    assert plan.source == deck.PLAN_SOURCE_DEEPSEEK
    assert plan.model == deck.DEFAULT_MODEL
    assert [bullet.text for bullet in plan.slides[0].bullets] == ["要点A", "要点B"]
    assert plan.slides[0].notes == "讲稿"


# --------------------------------------------------------------------------- #
# DeepSeek 超时预算
# --------------------------------------------------------------------------- #


def test_default_client_has_bounded_timeout(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(deck.API_KEY_ENV, "test-key")
    monkeypatch.delenv(deck.BASE_URL_ENV, raising=False)

    client = deck._default_client()

    assert client is not None
    timeout = float(client.timeout)
    assert timeout > 0
    assert (client.max_retries + 1) * timeout <= 60


def test_hanging_deepseek_falls_back_within_budget(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """本地 accept 后不回包的 socket 服务端：build 在预算内降级规则切分。"""
    server = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    server.bind(("127.0.0.1", 0))
    server.listen(1)
    server.settimeout(0.1)
    port = server.getsockname()[1]
    stop = threading.Event()
    held: list[socket.socket] = []

    def serve() -> None:
        while not stop.is_set():
            try:
                connection, _ = server.accept()
            except (socket.timeout, OSError):
                continue
            held.append(connection)

    thread = threading.Thread(target=serve, daemon=True)
    thread.start()
    monkeypatch.setenv(deck.API_KEY_ENV, "test-key")
    monkeypatch.setenv(deck.BASE_URL_ENV, f"http://127.0.0.1:{port}/v1")
    monkeypatch.setattr(deck, "DEEPSEEK_TIMEOUT_S", 0.5)
    try:
        started = time.monotonic()
        result = deck.build_deck(
            SOURCE, template="courseware", out=tmp_path / "quiz.pptx"
        )
        elapsed = time.monotonic() - started
    finally:
        stop.set()
        for connection in held:
            connection.close()
        server.close()
        thread.join(timeout=2)

    assert elapsed < 60
    assert result.plan.source == deck.PLAN_SOURCE_RULES
    assert result.plan.fallback_reason
    assert result.path.is_file()
