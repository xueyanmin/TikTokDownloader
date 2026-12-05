from asyncio import Semaphore, run, sleep
from concurrent.futures import Future
from datetime import date, datetime
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook
import pytest

from src.config import Parameter
from src.downloader.download import Downloader
from src.gui_edition.app import (
    PROJECT_ROOT,
    DownloaderGUI,
    TerminalSession,
    parse_work_filter_date,
)
from src.gui_edition.backend import (
    GUI_DOWNLOAD_WORKERS_DEFAULT,
    GUI_DOWNLOAD_WORKERS_MAX,
    GUI_DOWNLOAD_WORKERS_MIN,
    GUI_SETTINGS_PROFILE,
    DeleteProgress,
    DeleteResult,
    DownloadProgress,
    GuiBackend,
    ManifestRow,
    SOURCE_COLLECTION,
    SOURCE_PRIVATE,
    SOURCE_PUBLIC,
    WorkLoadProgress,
    collection_from_raw,
    delete_results_from_batch,
    describe_media,
    douyin_playwright_cookies,
    expected_file_name,
    export_manifest,
    filter_loaded_works,
    format_estimated_size,
    find_douyin_browser,
    normalize_download_workers,
    optional_count,
    statistic_from_raw,
    work_from_raw,
)
from src.interface.template import API


def raw_work(**overrides):
    data = {
        "aweme_id": "7345678901234567890",
        "desc": "这是一个超过十个字符的测试文案",
        "create_time": 1_700_000_000,
        "author": {
            "nickname": "测试作者",
            "uid": "10001",
            "sec_uid": "MS4wLjAB",
        },
        "video": {"play_addr": {"url_list": ["https://example/video"]}},
        "status": {},
    }
    data.update(overrides)
    return data


def test_work_summary_distinguishes_video_album_live_and_private():
    video = work_from_raw(raw_work())
    album = work_from_raw(raw_work(images=[{"url_list": ["image"]}]))
    live = work_from_raw(
        raw_work(images=[{"url_list": ["image"], "video": {"url": "live"}}])
    )
    private = work_from_raw(raw_work(status={"self_see": True}))

    assert video.media_type == "视频"
    assert album.media_type == "图集"
    assert live.media_type == "实况"
    assert private.private is True
    assert video.create_time == datetime.fromtimestamp(1_700_000_000).strftime(
        "%Y%m%d_%H%M%S"
    )


def test_work_load_conditions_support_type_and_inclusive_date_range():
    video = work_from_raw(
        raw_work(
            aweme_id="100",
            create_time=int(datetime(2025, 7, 31, 8, 8, 6).timestamp()),
        )
    )
    album_in_range = work_from_raw(
        raw_work(
            aweme_id="200",
            create_time=int(datetime(2025, 7, 30, 20, 51, 50).timestamp()),
            images=[{"url_list": ["image"]}],
        )
    )
    album_too_old = work_from_raw(
        raw_work(
            aweme_id="300",
            create_time=int(datetime(2025, 7, 29, 23, 59, 59).timestamp()),
            images=[{"url_list": ["image"]}],
        )
    )

    filtered = filter_loaded_works(
        [video, album_in_range, album_too_old],
        media_type="图集",
        start_date=date(2025, 7, 30),
        end_date=date(2025, 7, 31),
    )

    assert [item.id for item in filtered] == ["200"]
    assert parse_work_filter_date("2025/07/31").isoformat() == "2025-07-31"
    with pytest.raises(ValueError, match="开始日期不能晚于结束日期"):
        start = parse_work_filter_date("20250801")
        end = parse_work_filter_date("20250731")
        if start and end and start > end:
            raise ValueError("开始日期不能晚于结束日期")


def test_describe_media_treats_empty_images_as_video():
    assert describe_media({"images": []}) == "视频"


def test_work_summary_reads_statistics_and_preserves_real_zero():
    item = work_from_raw(
        raw_work(
            statistics={
                "play_count": "123456",
                "digg_count": 789,
                "comment_count": 0,
                "collect_count": 45.0,
                "share_count": 6,
            }
        )
    )

    assert item.play_count == 123456
    assert item.digg_count == 789
    assert item.comment_count == 0
    assert item.collect_count == 45
    assert item.share_count == 6
    assert optional_count(True) is None
    assert optional_count(-1) is None
    assert statistic_from_raw({"play_count": 12}, "play_count") == 12


def test_collection_uses_real_douyin_identifier_fields():
    collection = collection_from_raw(
        {
            "collects_id_str": "987654321",
            "collects_name": "稍后下载",
            "total_number": 12,
        }
    )

    assert collection.id == "987654321"
    assert collection.name == "稍后下载"
    assert collection.count == 12


def test_album_download_names_use_two_digit_sequence(tmp_path):
    downloader = Downloader.__new__(Downloader)
    downloader.log = SimpleNamespace(error=lambda *args: None, info=lambda *args: None)
    downloader.cache = tmp_path / "cache"
    downloader.cache.mkdir()
    output = tmp_path / "output"
    output.mkdir()

    async def not_downloaded(_work_id):
        return False

    downloader.is_downloaded = not_downloaded
    downloader.is_exists = lambda _path: False
    tasks = []
    name = "20260102_030405_测试文案"
    temp_root, actual_root = downloader.deal_folder_path(output, name, True)
    run(
        downloader.download_image(
            tasks=tasks,
            name=name,
            id_="7345678901234567890",
            item={"downloads": ["first", "second"]},
            skipped=set(),
            temp_root=temp_root,
            actual_root=actual_root,
        )
    )

    assert tasks[0][2] == output / name / f"{name}_01.jpeg"
    assert tasks[1][2] == output / name / f"{name}_02.jpeg"


def test_gui_album_folder_marker_does_not_wrap_video(tmp_path):
    downloader = Downloader.__new__(Downloader)
    downloader.desc_length = 10
    downloader.folder_mode = False
    downloader.generate_detail_name = lambda item: item["id"]
    folder_modes = []

    def deal_folder_path(_root, name, folder_mode):
        folder_modes.append((name, folder_mode))
        return tmp_path / "cache" / name, tmp_path / "output" / name

    async def ignore_media(**_kwargs):
        return None

    async def ignore_chart(*_args, **_kwargs):
        return None

    downloader.deal_folder_path = deal_folder_path
    downloader.download_image = ignore_media
    downloader.download_video = ignore_media
    downloader.download_music = lambda **_kwargs: None
    downloader.download_cover = lambda **_kwargs: None
    downloader.downloader_chart = ignore_chart
    downloader.general_progress_object = lambda: SimpleNamespace()
    downloader.statistics_count = lambda _count: None

    run(
        downloader.batch_processing(
            [
                {
                    "id": "album",
                    "desc": "图集",
                    "type": "图集",
                    "downloads": ["image"],
                    "gui_album_folder": True,
                },
                {
                    "id": "video",
                    "desc": "视频",
                    "type": "视频",
                    "downloads": "video",
                    "gui_album_folder": False,
                },
            ],
            tmp_path,
        )
    )

    assert folder_modes == [("album", True), ("video", False)]


def test_expected_file_name_uses_gui_base_and_sequence_range():
    assert (
        expected_file_name(
            {
                "id": "1",
                "gui_file_name": "20260102_030405_十字文案",
                "type": "图集",
                "downloads": ["a", "b", "c"],
            }
        )
        == "20260102_030405_十字文案_01..03.jpeg"
    )


def test_excel_manifest_has_headers_rows_and_filter(tmp_path):
    target = tmp_path / "下载清单.xlsx"
    export_manifest(
        [
            ManifestRow(
                source="私密作品",
                collection="",
                work_id="7345678901234567890",
                author="测试作者",
                create_time="20260102_030405",
                media_type="视频",
                description="测试文案",
                file_name="20260102_030405_测试文案.mp4",
                output_folder=str(tmp_path / "测试作者"),
                status="已完成",
                estimated_bytes=1_572_864,
                play_count=123_456,
                digg_count=7_890,
                comment_count=0,
                collect_count=456,
                share_count=78,
            )
        ],
        target,
    )

    workbook = load_workbook(target)
    sheet = workbook["下载清单"]
    assert sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:R2"
    assert sheet["A1"].value == "来源"
    assert sheet["A2"].value == "私密作品"
    assert sheet["H2"].value.endswith(".mp4")
    assert sheet["I2"].value == "1.50 MB"
    assert sheet["J2"].value == 1_572_864
    assert sheet["M1"].value == "状态"
    assert sheet["M2"].value == "已完成"
    assert [sheet.cell(1, column).value for column in range(14, 19)] == [
        "播放量",
        "点赞数",
        "评论数",
        "收藏数",
        "分享数",
    ]
    assert [sheet.cell(2, column).value for column in range(14, 19)] == [
        123_456,
        7_890,
        0,
        456,
        78,
    ]
    assert sheet["A4"].value == "合计"
    assert sheet["J4"].value == 1_572_864


def test_estimated_size_keeps_unknown_files_visible():
    assert format_estimated_size(None) == "未估算"
    assert format_estimated_size(0, 2) == "未知（2 个文件）"
    assert format_estimated_size(1024, 1) == "至少 1.00 KB（1 个未知）"


def test_manifest_can_be_built_before_estimate_or_download(tmp_path):
    class Cleaner:
        @staticmethod
        def filter_name(value, default=""):
            return (value or default).replace("/", "_")

    class FakeDownloader:
        @staticmethod
        def generate_detail_name(data):
            return f"{data['create_time']}_{data['desc']}"

    backend = GuiBackend()
    backend.application = SimpleNamespace(parameter=SimpleNamespace(root=tmp_path))
    backend.service = SimpleNamespace(
        parameter=SimpleNamespace(CLEANER=Cleaner()),
        downloader=FakeDownloader(),
    )
    backend.output_root = tmp_path
    album = work_from_raw(
        raw_work(
            images=[{"url_list": ["one"]}, {"url_list": ["two"]}],
            statistics={
                "play_count": 100,
                "digg_count": 20,
                "comment_count": 3,
            },
        )
    )
    live = work_from_raw(
        raw_work(
            aweme_id="7345678901234567891",
            images=[
                {"url_list": ["one"], "video": {"url": "live-one"}},
                {"url_list": ["two"], "video": {"url": "live-two"}},
            ],
        )
    )

    rows = backend.manifest_from_items(
        [album, live],
        source=SOURCE_PUBLIC,
    )

    assert [row.status for row in rows] == ["未下载", "未下载"]
    assert [row.estimated_bytes for row in rows] == [None, None]
    assert rows[0].file_name.endswith("_01..02.jpeg")
    assert rows[1].file_name.endswith("_01..02.*")
    assert Path(rows[0].output_folder).name == rows[0].file_name.removesuffix(
        "_01..02.jpeg"
    )
    assert Path(rows[1].output_folder).name == "个人作品"
    assert rows[0].play_count == 100
    assert rows[0].digg_count == 20
    assert rows[0].comment_count == 3
    assert not Path(rows[0].output_folder).exists()


def test_estimate_selected_keeps_statistics_from_loaded_items(tmp_path):
    class Cleaner:
        @staticmethod
        def filter_name(value, default=""):
            return value or default

    class FakeDownloader:
        dynamic_cover = False
        static_cover = False
        music = False
        headers = {}

        @staticmethod
        def generate_detail_name(data):
            return f"{data['create_time']}_{data['desc']}"

    class Response:
        status_code = 200
        headers = {"Content-Length": "2048"}

    class Client:
        @staticmethod
        async def head(_url, headers):
            return Response()

    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(root=tmp_path, client=Client())
    )
    backend.service = SimpleNamespace(
        parameter=SimpleNamespace(CLEANER=Cleaner()),
        downloader=FakeDownloader(),
    )
    backend.output_root = tmp_path
    item = work_from_raw(
        raw_work(
            statistics={
                "play_count": 1000,
                "digg_count": 200,
                "comment_count": 30,
                "collect_count": 40,
                "share_count": 5,
            }
        )
    )

    async def extract_selected(_items, **_kwargs):
        return (
            [
                {
                    "id": item.id,
                    "desc": item.description,
                    "create_time": item.create_time,
                    "nickname": item.author,
                    "type": "视频",
                    "downloads": "https://example.test/video",
                }
            ],
            {},
        )

    backend._extract_selected = extract_selected
    row = run(backend.estimate_selected([item], source=SOURCE_PUBLIC))[0]

    assert row.estimated_bytes == 2048
    assert (
        row.play_count,
        row.digg_count,
        row.comment_count,
        row.collect_count,
        row.share_count,
    ) == (1000, 200, 30, 40, 5)


def test_unestimated_manifest_is_explicit_in_excel(tmp_path):
    target = tmp_path / "未下载清单.xlsx"
    export_manifest(
        [
            ManifestRow(
                source="个人作品",
                collection="",
                work_id="1",
                author="测试作者",
                create_time="20260102_030405",
                media_type="视频",
                description="测试文案",
                file_name="20260102_030405_测试文案.mp4",
                output_folder=str(tmp_path / "测试作者" / "个人作品"),
                status="未下载",
            )
        ],
        target,
    )

    sheet = load_workbook(target)["下载清单"]
    assert sheet["I2"].value == "未估算"
    assert sheet["J2"].value is None
    assert sheet["M2"].value == "未下载"
    assert all(sheet.cell(2, column).value is None for column in range(14, 19))
    assert sheet["A4"].value is None


def test_list_manifest_keeps_detailed_download_result(tmp_path):
    class Cleaner:
        @staticmethod
        def filter_name(value, default=""):
            return value or default

    class FakeDownloader:
        @staticmethod
        def generate_detail_name(data):
            return f"{data['create_time']}_{data['desc']}"

    backend = GuiBackend()
    backend.application = SimpleNamespace(parameter=SimpleNamespace(root=tmp_path))
    backend.service = SimpleNamespace(
        parameter=SimpleNamespace(CLEANER=Cleaner()),
        downloader=FakeDownloader(),
    )
    backend.output_root = tmp_path
    item = work_from_raw(raw_work())
    backend.last_manifest = [
        ManifestRow(
            source="个人作品",
            collection="",
            work_id=item.id,
            author=item.author,
            create_time=item.create_time,
            media_type=item.media_type,
            description=item.description,
            file_name="test.mp4",
            output_folder=str(tmp_path),
            status="失败：媒体请求返回 403",
        )
    ]

    row = backend.manifest_from_items([item], source=SOURCE_PUBLIC)[0]

    assert row.status == "失败：媒体请求返回 403"


def test_size_probe_uses_head_content_length():
    class Response:
        status_code = 200
        headers = {"Content-Length": "2048"}

    class Client:
        @staticmethod
        async def head(_url, headers):
            return Response()

    assert (
        run(
            GuiBackend._probe_url_size(
                Client(),
                "https://example.test/video",
                {},
                Semaphore(1),
            )
        )
        == 2048
    )


def test_embedded_terminal_keeps_original_main_entry():
    command = TerminalSession.command()

    assert command[-2] == "-u"
    assert Path(command[-1]) == PROJECT_ROOT / "main.py"


def test_embedded_terminal_can_start_a_selected_original_function():
    command = TerminalSession.command(["5", "2"])

    assert Path(command[-3]) == PROJECT_ROOT / "main.py"
    assert command[-2:] == ["5", "2"]


def test_gui_profile_also_applies_required_names_to_embedded_terminal():
    assert GUI_SETTINGS_PROFILE == {
        "name_format": "create_time desc",
        "date_format": "%Y%m%d_%H%M%S",
        "split": "_",
        "desc_length": 10,
        "folder_mode": False,
    }


def test_gui_download_concurrency_is_safely_bounded():
    assert normalize_download_workers(None) == GUI_DOWNLOAD_WORKERS_DEFAULT
    assert normalize_download_workers(0) == GUI_DOWNLOAD_WORKERS_MIN
    assert normalize_download_workers(7) == 7
    assert normalize_download_workers(99) == GUI_DOWNLOAD_WORKERS_MAX


def test_parameter_accepts_ten_character_caption_limit():
    parameter = Parameter.__new__(Parameter)
    parameter.logger = SimpleNamespace(info=lambda *args: None, warning=lambda *args: None)

    assert parameter._Parameter__check_desc_length(10) == 10


def test_gui_list_requests_skip_batch_collection_delay(monkeypatch):
    calls = []

    async def fake_wait(**_kwargs):
        calls.append("waited")

    class Response:
        url = "https://example.test/list"
        status_code = 200
        headers = {}

        @staticmethod
        def raise_for_status():
            return None

        @staticmethod
        def json():
            return {"ok": True}

    monkeypatch.setattr("src.interface.template.wait", fake_wait)
    api = API.__new__(API)
    api.log = SimpleNamespace(info=lambda *args: None)
    api.request_interval = False

    assert run(api._API__return_response(Response())) == {"ok": True}
    assert calls == []


def test_owner_public_private_switch_reuses_fast_list_cache(monkeypatch):
    calls = []

    class FakeOwnerAccount:
        def __init__(self, _parameter, **kwargs):
            calls.append(kwargs)
            self.response = []
            self.finished = False

        async def run(self):
            self.response = [
                raw_work(),
                raw_work(
                    aweme_id="7345678901234567891",
                    status={"self_see": True},
                ),
            ]
            self.gui_page = 1
            await self._continue_paging()
            return self.response, None, None

        async def _continue_paging(self):
            return None

        @staticmethod
        def is_private_work(item):
            return bool((item.get("status") or {}).get("self_see"))

        @classmethod
        def filter_private_works(cls, data):
            return [item for item in data if cls.is_private_work(item)]

    monkeypatch.setattr(
        "src.gui_edition.backend.OwnerAccount",
        FakeOwnerAccount,
    )
    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(cookie_state=True)
    )
    backend.service = object()
    progress_states = []
    cached_progress_states = []

    public = run(
        backend.load_owner_works(
            SOURCE_PUBLIC,
            0,
            progress=progress_states.append,
        )
    )
    private = run(
        backend.load_owner_works(
            SOURCE_PRIVATE,
            0,
            progress=cached_progress_states.append,
        )
    )

    assert len(public) == 1
    assert len(private) == 1
    assert [state.items[0].id for state in progress_states] == [public[0].id]
    assert [state.fetched_count for state in progress_states] == [2]
    assert [state.page for state in progress_states] == [1]
    assert [state.total_count for state in progress_states] == [None]
    assert [state.excluded_count for state in progress_states] == [1]
    assert [state.items[0].id for state in cached_progress_states] == [private[0].id]
    assert [state.fetched_count for state in cached_progress_states] == [2]
    assert [state.excluded_count for state in cached_progress_states] == [1]
    assert calls == [
        {
            "pages": 99999,
            "count": 40,
            "request_interval": False,
        }
    ]


def test_owner_load_conditions_stop_paging_after_crossing_start_date(monkeypatch):
    page_calls = []

    def timestamp(value: str) -> int:
        return int(datetime.strptime(value, "%Y%m%d").timestamp())

    class FakeOwnerAccount:
        def __init__(self, _parameter, **_kwargs):
            self.response = []
            self.finished = False

        async def run(self):
            pages = [
                {
                    "aweme_list": [
                        raw_work(
                            aweme_id="100",
                            create_time=timestamp("20250731"),
                            images=[{"url_list": ["new"]}],
                        ),
                        raw_work(
                            aweme_id="200",
                            create_time=timestamp("20250729"),
                            images=[{"url_list": ["old"]}],
                        ),
                    ],
                    "max_cursor": "next",
                    "has_more": True,
                },
                {
                    "aweme_list": [
                        raw_work(
                            aweme_id="300",
                            create_time=timestamp("20250728"),
                            images=[{"url_list": ["older"]}],
                        )
                    ],
                    "max_cursor": "last",
                    "has_more": False,
                },
            ]
            for data in pages:
                page_calls.append(data["max_cursor"])
                self.check_response(data)
                await self._continue_paging()
                if self.finished:
                    break
            return self.response, None, None

        def check_response(self, data, *_args, **_kwargs):
            self.response.extend(data["aweme_list"])
            self.finished = not data["has_more"]

        async def _continue_paging(self):
            return None

        @staticmethod
        def is_private_work(item):
            return bool((item.get("status") or {}).get("self_see"))

        @classmethod
        def filter_private_works(cls, data):
            return [item for item in data if cls.is_private_work(item)]

    monkeypatch.setattr(
        "src.gui_edition.backend.OwnerAccount",
        FakeOwnerAccount,
    )
    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(cookie_state=True)
    )
    backend.service = object()
    progress_states = []

    works = run(
        backend.load_owner_works(
            SOURCE_PUBLIC,
            media_type="图集",
            start_date=date(2025, 7, 30),
            end_date=date(2025, 7, 31),
            progress=progress_states.append,
        )
    )

    assert page_calls == ["next"]
    assert [item.id for item in works] == ["100"]
    assert progress_states[-1].stopped_by_start_date is True
    assert progress_states[-1].filter_excluded_count == 1


def test_collection_zero_pages_is_independent_from_terminal_limit(monkeypatch):
    calls = []

    class FakeCollectsDetail:
        def __init__(self, _parameter, **kwargs):
            calls.append(kwargs)
            self.response = []
            self.finished = False

        async def run(self, callback):
            self.response = [raw_work()]
            self.gui_page = 1
            await callback()
            return self.response

    monkeypatch.setattr(
        "src.gui_edition.backend.CollectsDetail",
        FakeCollectsDetail,
    )
    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(cookie_state=True)
    )
    backend.service = SimpleNamespace(
        _prefer_direct_collects_media=lambda _items: None
    )
    progress_states = []

    works = run(
        backend.load_collection_works(
            "987654321",
            0,
            expected_total=12,
            progress=progress_states.append,
        )
    )

    assert len(works) == 1
    assert [len(state.items) for state in progress_states] == [1]
    assert [state.fetched_count for state in progress_states] == [1]
    assert [state.total_count for state in progress_states] == [12]
    assert [state.page for state in progress_states] == [1]
    assert calls == [
        {
            "collects_id": "987654321",
            "pages": 99999,
            "count": 20,
            "request_interval": False,
        }
    ]


def test_owner_download_refreshes_private_pages_and_handles_each_page_immediately(
    monkeypatch,
):
    events = []
    constructor_calls = []
    fresh_urls = []
    private_status = {"self_see": True}
    pages = [
        [
            raw_work(
                aweme_id="100",
                status=private_status,
                video={"play_addr": {"url_list": ["https://fresh/100"]}},
            ),
            raw_work(aweme_id="public-noise"),
        ],
        [
            raw_work(
                aweme_id="200",
                status=private_status,
                video={"play_addr": {"url_list": ["https://fresh/200"]}},
            )
        ],
    ]

    class FakeOwnerAccount:
        def __init__(self, _parameter, **kwargs):
            constructor_calls.append(kwargs)
            self.response = []
            self.finished = False

        async def run(self):
            for number, page in enumerate(pages, start=1):
                events.append(f"fetch:{number}")
                self.response.extend(page)
                await self._continue_paging()
                if self.finished:
                    break
            return self.response, None, None

        async def _continue_paging(self):
            return None

        @staticmethod
        def is_private_work(item):
            return bool((item.get("status") or {}).get("self_see"))

    monkeypatch.setattr(
        "src.gui_edition.backend.OwnerAccount",
        FakeOwnerAccount,
    )
    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(cookie_state=True)
    )
    backend.service = SimpleNamespace()
    selected = [
        work_from_raw(
            raw_work(
                aweme_id=work_id,
                status=private_status,
                video={"play_addr": {"url_list": [f"https://stale/{work_id}"]}},
            )
        )
        for work_id in ("100", "200", "missing")
    ]

    async def handle_page(fresh_items):
        events.append("handle:" + ",".join(item.id for item in fresh_items))
        fresh_urls.extend(
            item.raw["video"]["play_addr"]["url_list"][0]
            for item in fresh_items
        )

    missing = run(
        backend._stream_refreshed_selected(
            selected,
            source=SOURCE_PRIVATE,
            collection=None,
            page_handler=handle_page,
        )
    )

    assert events == ["fetch:1", "handle:100", "fetch:2", "handle:200"]
    assert fresh_urls == ["https://fresh/100", "https://fresh/200"]
    assert missing == {"missing"}
    assert constructor_calls == [
        {"pages": 99999, "count": 40, "request_interval": False}
    ]


def test_collection_download_refreshes_and_handles_each_page_immediately(
    monkeypatch,
):
    events = []
    constructor_calls = []
    pages = [
        [
            raw_work(
                aweme_id="100",
                video={"play_addr": {"url_list": ["https://fresh/100"]}},
            )
        ],
        [
            raw_work(
                aweme_id="200",
                video={"play_addr": {"url_list": ["https://fresh/200"]}},
            )
        ],
    ]

    class FakeCollectsDetail:
        def __init__(self, _parameter, **kwargs):
            constructor_calls.append(kwargs)
            self.response = []
            self.finished = False

        async def run(self, callback):
            for number, page in enumerate(pages, start=1):
                events.append(f"fetch:{number}")
                self.response.extend(page)
                await callback()
                if self.finished:
                    break
            return self.response

    def prefer_direct_media(raw_page):
        for raw in raw_page:
            work_id = raw["aweme_id"]
            raw["video"]["play_addr"]["url_list"] = [
                f"https://direct/{work_id}"
            ]

    monkeypatch.setattr(
        "src.gui_edition.backend.CollectsDetail",
        FakeCollectsDetail,
    )
    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(cookie_state=True)
    )
    backend.service = SimpleNamespace(
        _prefer_direct_collects_media=prefer_direct_media
    )
    selected = [
        work_from_raw(
            raw_work(
                aweme_id=work_id,
                video={"play_addr": {"url_list": [f"https://stale/{work_id}"]}},
            )
        )
        for work_id in ("100", "200")
    ]

    async def handle_page(fresh_items):
        item = fresh_items[0]
        url = item.raw["video"]["play_addr"]["url_list"][0]
        events.append(f"handle:{item.id}:{url}")

    missing = run(
        backend._stream_refreshed_selected(
            selected,
            source=SOURCE_COLLECTION,
            collection=SimpleNamespace(id="collection-1", name="测试收藏夹"),
            page_handler=handle_page,
        )
    )

    assert events == [
        "fetch:1",
        "handle:100:https://direct/100",
        "fetch:2",
        "handle:200:https://direct/200",
    ]
    assert missing == set()
    assert constructor_calls == [
        {
            "collects_id": "collection-1",
            "pages": 99999,
            "count": 20,
            "request_interval": False,
        }
    ]


def test_progressive_work_render_only_appends_new_rows():
    class FakeTree:
        def __init__(self):
            self.rows = []
            self.deleted = []
            self.values = {}

        def get_children(self):
            return tuple(self.rows)

        def delete(self, row):
            self.deleted.append(row)
            self.rows.remove(row)
            self.values.pop(row)

        def insert(self, _parent, _position, *, iid, values):
            self.rows.append(iid)
            self.values[iid] = values

    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.works = {}
    gui.tree = FakeTree()
    gui.selection_var = SimpleNamespace(set=lambda _value: None)
    first = work_from_raw(raw_work())
    second = work_from_raw(
        raw_work(
            aweme_id="7345678901234567891",
            status={"self_see": True},
        )
    )

    gui._render_works([first])
    gui._render_works([first, second])

    assert gui.tree.deleted == []
    assert gui.tree.rows == [f"{first.id}:0", f"{second.id}:1"]
    assert gui.tree.values[f"{first.id}:0"][1] == "公开"
    assert gui.tree.values[f"{second.id}:1"][1] == "仅自己可见"
    assert list(gui.works.values()) == [first, second]


def test_known_list_total_switches_to_determinate_progress():
    configured = []
    statuses = []
    selections = []

    class Progress:
        @staticmethod
        def stop():
            return None

        @staticmethod
        def configure(**kwargs):
            configured.append(kwargs)

    item = work_from_raw(raw_work())
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.busy = True
    gui.closing = False
    gui.progress = Progress()
    gui.status_var = SimpleNamespace(set=statuses.append)
    gui.selection_var = SimpleNamespace(set=selections.append)
    gui._render_works = lambda _items: None
    gui._source = lambda: SOURCE_COLLECTION

    gui._works_progress(
        WorkLoadProgress(
            items=[item],
            fetched_count=40,
            total_count=104,
            page=1,
            page_limit=0,
            more_available=True,
        ),
        "加载个人作品",
    )

    assert configured == [
        {"mode": "determinate", "maximum": 104, "value": 40}
    ]
    assert "账号数据 40 / 104" in statuses[-1]
    assert "仍有下一页" in selections[-1]


def test_unknown_list_total_says_it_is_still_loading():
    statuses = []
    selections = []
    item = work_from_raw(raw_work())
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.busy = True
    gui.closing = False
    gui.status_var = SimpleNamespace(set=statuses.append)
    gui.selection_var = SimpleNamespace(set=selections.append)
    gui._render_works = lambda _items: None
    gui._source = lambda: SOURCE_PUBLIC

    gui._works_progress(
        WorkLoadProgress(
            items=[item],
            fetched_count=104,
            total_count=None,
            page=3,
            page_limit=0,
            more_available=True,
            excluded_count=103,
        ),
        "加载个人作品",
    )

    assert "账号数据已读取 104 个" in statuses[-1]
    assert "当前个人作品（公开） 1 个" in statuses[-1]
    assert "已排除私密作品 103 个" in statuses[-1]
    assert "第 3 页" in statuses[-1]
    assert "仍有下一页" in selections[-1]


def test_gui_sends_type_and_dates_as_load_conditions():
    captured = []

    class Backend:
        @staticmethod
        async def load_owner_works(source, pages, **kwargs):
            captured.append((source, pages, kwargs))
            return []

    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.busy = False
    gui.backend = Backend()
    gui.root = SimpleNamespace(after=lambda *_args: None)
    gui.list_pages_var = SimpleNamespace(get=lambda: 0)
    gui.filter_type_var = SimpleNamespace(get=lambda: "图集")
    gui.filter_start_var = SimpleNamespace(get=lambda: "20250701")
    gui.filter_end_var = SimpleNamespace(get=lambda: "2025-07-31")
    gui._source = lambda: SOURCE_PRIVATE
    gui._set_busy = lambda *_args, **_kwargs: None
    gui._clear_tree = lambda: None
    gui._submit_cancellable = (
        lambda coroutine, _success, _operation: run(coroutine)
    )

    gui.load_works(force_refresh=True)

    source, pages, kwargs = captured[0]
    assert (source, pages) == (SOURCE_PRIVATE, 0)
    assert kwargs["media_type"] == "图集"
    assert kwargs["start_date"] == date(2025, 7, 1)
    assert kwargs["end_date"] == date(2025, 7, 31)
    assert kwargs["force_refresh"] is True


def test_gui_export_uses_selection_or_all_loaded_items(tmp_path, monkeypatch):
    exported_groups = []

    class FakeBackend:
        def manifest_from_items(self, items, **_kwargs):
            exported_groups.append([item.id for item in items])
            return [
                ManifestRow(
                    source="个人作品",
                    collection="",
                    work_id=item.id,
                    author=item.author,
                    create_time=item.create_time,
                    media_type=item.media_type,
                    description=item.description,
                    file_name=f"{item.create_time}_{item.description[:10]}.mp4",
                    output_folder=str(tmp_path),
                    status="未下载",
                )
                for item in items
            ]

        @staticmethod
        def export_last_manifest(path):
            path.touch()
            return path

    first = work_from_raw(raw_work())
    second = work_from_raw(raw_work(aweme_id="7345678901234567891"))
    selection = ["first"]
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.root = object()
    gui.backend = FakeBackend()
    gui.works = {"first": first, "second": second}
    gui.collections = {}
    gui.tree = SimpleNamespace(selection=lambda: tuple(selection))
    gui.output_var = SimpleNamespace(get=lambda: str(tmp_path))
    gui.status_var = SimpleNamespace(set=lambda _value: None)
    gui._source = lambda: SOURCE_PUBLIC
    monkeypatch.setattr(
        "src.gui_edition.app.filedialog.asksaveasfilename",
        lambda **_kwargs: str(tmp_path / f"清单_{len(exported_groups)}.xlsx"),
    )

    gui.export_manifest()
    selection.clear()
    gui.export_manifest()

    assert exported_groups == [[first.id], [first.id, second.id]]
    assert [row.work_id for row in gui.manifest] == [first.id, second.id]


def test_stop_current_task_cancels_active_future():
    states = []
    statuses = []
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.active_future = Future()
    gui.active_operation = "加载私密作品"
    gui.stop_button = SimpleNamespace(
        configure=lambda **kwargs: states.append(kwargs["state"])
    )
    gui.status_var = SimpleNamespace(set=statuses.append)

    gui.stop_current_task()

    assert gui.active_future.cancelled()
    assert states == ["disabled"]
    assert statuses == ["正在停止：加载私密作品…"]


def test_completed_task_clears_indeterminate_progress_value():
    configured = []

    class Widget:
        def configure(self, **kwargs):
            configured.append(kwargs)

    class Progress:
        stopped = False

        def stop(self):
            self.stopped = True

        @staticmethod
        def start(_speed):
            raise AssertionError("completed task must not restart progress")

        def configure(self, **kwargs):
            configured.append(kwargs)

    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.status_var = SimpleNamespace(set=lambda _value: None)
    gui.source_var = SimpleNamespace(
        get=lambda: DownloaderGUI.SOURCE_BY_LABEL.keys().__iter__().__next__()
    )
    gui.SOURCE_BY_LABEL = {"个人作品": SOURCE_PUBLIC}
    gui.source_var = SimpleNamespace(get=lambda: "个人作品")
    gui.source_box = Widget()
    gui.list_pages_spinbox = Widget()
    gui.filter_type_box = Widget()
    gui.filter_start_entry = Widget()
    gui.filter_end_entry = Widget()
    gui.clear_filter_button = Widget()
    gui.load_button = Widget()
    gui.download_button = Widget()
    gui.delete_button = Widget()
    gui.estimate_button = Widget()
    gui.collection_box = Widget()
    gui.refresh_collections_button = Widget()
    gui.stop_button = Widget()
    gui.progress = Progress()

    gui._set_busy(False, "已加载")

    assert gui.progress.stopped is True
    assert any(values.get("value") == 0 for values in configured)


def test_downloader_reports_each_work_result_without_serializing_files():
    events = []

    class Progress:
        def __enter__(self):
            return self

        def __exit__(self, *_args):
            return None

    downloader = Downloader.__new__(Downloader)

    async def request_file(url, *_args, **_kwargs):
        return url != "failed"

    downloader.request_file = request_file
    tasks = [
        ("ok", Path("a.tmp"), Path("a.mp4"), "a", "work-1", "mp4"),
        ("failed", Path("b.tmp"), Path("b.mp4"), "b", "work-1", "mp4"),
        ("ok", Path("c.tmp"), Path("c.mp4"), "c", "work-2", "mp4"),
    ]

    run(
        downloader.downloader_chart(
            tasks,
            SimpleNamespace(),
            Progress(),
            work_ids=["work-1", "work-2", "work-3"],
            skipped_ids={"work-3"},
            item_progress=lambda *event: events.append(event),
        )
    )

    terminal = {event[0]: event[1] for event in events if event[1] != "下载中"}
    assert terminal == {
        "work-1": "部分失败",
        "work-2": "已完成",
        "work-3": "已跳过",
    }


def test_gui_download_progress_updates_row_and_totals():
    configured = []
    statuses = []
    selections = []
    row_values = []

    class Progress:
        @staticmethod
        def stop():
            return None

        @staticmethod
        def configure(**kwargs):
            configured.append(kwargs)

    item = work_from_raw(raw_work())
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.closing = False
    gui.active_download_ids = {item.id}
    gui.works = {"row": item}
    gui.tree = SimpleNamespace(
        set=lambda key, column, value: row_values.append((key, column, value))
    )
    gui.progress = Progress()
    gui.status_var = SimpleNamespace(set=statuses.append)
    gui.selection_var = SimpleNamespace(set=selections.append)

    gui._download_progress(
        DownloadProgress(
            work_id=item.id,
            status="失败",
            detail="媒体请求返回 403",
            processed=1,
            total=3,
            completed=0,
            skipped=0,
            failed=1,
            file_completed=1,
            file_total=1,
        )
    )

    assert item.download_status == "失败：媒体请求返回 403"
    assert row_values[-1] == ("row", "status", "失败：媒体请求返回 403")
    assert configured[-1] == {"mode": "determinate", "maximum": 3, "value": 1}
    assert "下载进度 1 / 3" in statuses[-1]
    assert "失败 1" in selections[-1]


def test_download_selected_reports_work_missing_after_refresh(tmp_path):
    class Cleaner:
        @staticmethod
        def filter_name(value, default=""):
            return value or default

    class FakeDownloader:
        @staticmethod
        def generate_detail_name(data):
            return f"{data['create_time']}_{data['desc']}"

    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(root=tmp_path, cookie_state=True)
    )
    backend.service = SimpleNamespace(
        parameter=SimpleNamespace(CLEANER=Cleaner()),
        downloader=FakeDownloader(),
    )
    backend.output_root = tmp_path
    item = work_from_raw(
        raw_work(
            video={"play_addr": {"url_list": ["https://stale/not-used"]}}
        )
    )

    async def refresh_without_match(
        _items,
        *,
        source,
        collection,
        page_handler,
    ):
        assert source == SOURCE_PUBLIC
        assert collection is None
        assert page_handler is not None
        return {item.id}

    backend._stream_refreshed_selected = refresh_without_match
    row = run(backend.download_selected([item], source=SOURCE_PUBLIC))[0]

    assert row.status == (
        "失败：刷新后未找到作品（可能已删除或已不在当前来源）"
    )


def test_download_selected_groups_by_author_and_exports_manifest(
    tmp_path,
    monkeypatch,
):
    active_groups = 0
    max_active_groups = 0
    download_semaphores = []
    refreshed_pages = []
    extracted_media_urls = []

    class Cleaner:
        @staticmethod
        def filter_name(value, default=""):
            return (value or default).replace("/", "_")

    class FakeDownloader:
        dynamic_cover = False

        @staticmethod
        def generate_detail_name(data):
            return f"{data['create_time']}_{data['desc']}"

        async def batch_processing(self, data, root, **kwargs):
            nonlocal active_groups, max_active_groups
            download_semaphores.append(kwargs.get("semaphore"))
            active_groups += 1
            max_active_groups = max(max_active_groups, active_groups)
            await sleep(0)
            callback = kwargs.get("item_progress")
            for item in data:
                if callback:
                    callback(item["id"], "下载中", 0, 1, "0 / 1 个文件")
                root.joinpath(f"{item['gui_file_name']}.mp4").touch()
                if callback:
                    callback(item["id"], "已完成", 1, 1, "1 / 1 个文件成功")
            active_groups -= 1

    class FakeService:
        parameter = SimpleNamespace(CLEANER=Cleaner())
        owner = SimpleNamespace(sec_uid="", nickname="本人")
        downloader = FakeDownloader()

        @staticmethod
        def _configured_owner_info(_sec_user_id):
            return None

        async def _batch_process_detail(self, raw, **_kwargs):
            extracted_media_urls.extend(
                item["video"]["play_addr"]["url_list"][0] for item in raw
            )
            return [
                {
                    "id": item["aweme_id"],
                    "desc": item["desc"],
                    "create_time": "20260102_030405",
                    "nickname": item["author"]["nickname"],
                    "type": "视频",
                    "downloads": item["video"]["play_addr"]["url_list"][0],
                    **(
                        {
                            "play_count": 90,
                            "digg_count": 8,
                            "comment_count": 7,
                            "collect_count": 6,
                            "share_count": 5,
                        }
                        if item["aweme_id"] == "7345678901234567891"
                        else {}
                    ),
                }
                for item in raw
            ]

    class FakeOwnerAccount:
        def __init__(self, _parameter, **_kwargs):
            self.response = []
            self.finished = False

        async def run(self):
            for page in refreshed_pages:
                self.response.extend(page)
                await self._continue_paging()
                if self.finished:
                    break
            return self.response, None, None

        async def _continue_paging(self):
            return None

        @staticmethod
        def is_private_work(item):
            return bool((item.get("status") or {}).get("self_see"))

    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(root=tmp_path, cookie_state=True)
    )
    backend.service = FakeService()
    backend.output_root = tmp_path
    first = work_from_raw(
        raw_work(
            video={"play_addr": {"url_list": ["https://stale/first"]}},
            statistics={
                "play_count": 9000,
                "digg_count": 800,
                "comment_count": 70,
                "collect_count": 60,
                "share_count": 5,
            }
        )
    )
    second = work_from_raw(
        raw_work(
            aweme_id="7345678901234567891",
            video={"play_addr": {"url_list": ["https://stale/second"]}},
            author={
                "nickname": "另一位/作者",
                "uid": "10002",
                "sec_uid": "MS4wLjAC",
            },
        )
    )
    refreshed_pages.extend(
        [
            [
                raw_work(
                    video={
                        "play_addr": {"url_list": ["https://fresh/first"]}
                    },
                ),
                raw_work(
                    aweme_id="7345678901234567891",
                    video={
                        "play_addr": {"url_list": ["https://fresh/second"]}
                    },
                    author={
                        "nickname": "另一位/作者",
                        "uid": "10002",
                        "sec_uid": "MS4wLjAC",
                    },
                ),
            ]
        ]
    )
    monkeypatch.setattr(
        "src.gui_edition.backend.OwnerAccount",
        FakeOwnerAccount,
    )

    progress = []
    rows = run(
        backend.download_selected(
            [first, second],
            source=SOURCE_PUBLIC,
            download_workers=7,
            progress=progress.append,
        )
    )

    assert {Path(row.output_folder).parent.name for row in rows} == {
        "测试作者",
        "另一位_作者",
    }
    assert all(
        row.file_name == "20260102_030405_这是一个超过十个字符.mp4" for row in rows
    )
    assert all(row.status.startswith("已完成") for row in rows)
    assert progress[-1].processed == 2
    assert progress[-1].completed == 2
    assert progress[-1].failed == 0
    assert max_active_groups == 2
    assert len({id(value) for value in download_semaphores}) == 1
    assert download_semaphores[0]._value == 7
    assert extracted_media_urls == [
        "https://fresh/first",
        "https://fresh/second",
    ]
    manifest_paths = list(tmp_path.glob("下载清单_*.xlsx"))
    assert len(manifest_paths) == 1
    first_row = next(row for row in rows if row.work_id == first.id)
    assert (
        first_row.play_count,
        first_row.digg_count,
        first_row.comment_count,
        first_row.collect_count,
        first_row.share_count,
    ) == (9000, 800, 70, 60, 5)
    second_row = next(row for row in rows if row.work_id == second.id)
    assert (
        second_row.play_count,
        second_row.digg_count,
        second_row.comment_count,
        second_row.collect_count,
        second_row.share_count,
    ) == (90, 8, 7, 6, 5)
    sheet = load_workbook(manifest_paths[0])["下载清单"]
    assert [sheet.cell(2, column).value for column in range(14, 19)] == [
        9000,
        800,
        70,
        60,
        5,
    ]


def test_douyin_cookie_conversion_stays_in_memory_and_keeps_embedded_equals():
    cookies = douyin_playwright_cookies(
        "Cookie: sessionid=abc=123; passport_csrf_token=token; malformed"
    )

    assert [(item["name"], item["value"]) for item in cookies] == [
        ("sessionid", "abc=123"),
        ("passport_csrf_token", "token"),
    ]
    assert all(item["domain"] == ".douyin.com" for item in cookies)
    assert all(item["secure"] is True for item in cookies)


def test_douyin_browser_prefers_edge_and_falls_back_to_chrome(tmp_path):
    edge = tmp_path / "msedge.exe"
    chrome = tmp_path / "chrome.exe"
    edge.touch()
    chrome.touch()

    assert find_douyin_browser([edge, chrome]) == edge
    edge.unlink()
    assert find_douyin_browser([edge, chrome]) == chrome


def test_multi_delete_response_maps_success_risk_failure_and_unknown():
    ids = ["100", "200"]
    partial = delete_results_from_batch(
        ids,
        {
            "statusCode": 0,
            "fatalIds": ["200"],
            "isFailForRisk": True,
        },
    )
    unknown = delete_results_from_batch(ids, {"requestError": "timeout"})
    rejected = delete_results_from_batch(ids, {"statusCode": 2190008})

    assert [(item.work_id, item.status) for item in partial] == [
        ("100", "已删除"),
        ("200", "删除失败"),
    ]
    assert "风险限制" in partial[1].detail
    assert all(item.status == "删除结果未知" for item in unknown)
    assert all(item.status == "删除失败" for item in rejected)


def test_delete_batch_calls_official_multi_delete_module():
    captured = {}

    class Page:
        async def evaluate(self, script, arguments):
            captured["script"] = script
            captured["arguments"] = arguments
            return {"statusCode": 0, "fatalIds": [], "isSuccess": True}

    results = run(
        GuiBackend._delete_batch_from_douyin_page(
            Page(),
            ["100", "200"],
        )
    )

    assert captured["arguments"] == {"workIds": ["100", "200"]}
    assert "/aweme/v1/web/aweme/delete/multi/" in captured["script"]
    assert "awemeIds: workIds.join" in captured["script"]
    assert [item.status for item in results] == ["已删除", "已删除"]


def test_delete_page_waits_for_owner_feed_and_enters_batch_manager():
    calls = []

    class Button:
        @staticmethod
        async def wait_for(**kwargs):
            calls.append(("button-ready", kwargs))

        @staticmethod
        async def click():
            calls.append(("button-click", {}))

    class Page:
        @staticmethod
        async def goto(url, **kwargs):
            calls.append(("goto", {"url": url, **kwargs}))

        @staticmethod
        async def wait_for_function(script, **kwargs):
            calls.append(("wait-function", {"script": script, **kwargs}))

        @staticmethod
        def get_by_text(text, **kwargs):
            calls.append(("button", {"text": text, **kwargs}))
            return Button()

    run(GuiBackend._prepare_douyin_delete_page(Page()))

    waits = [value for name, value in calls if name == "wait-function"]
    assert "/aweme/v1/web/private/aweme/" in waits[0]["script"]
    assert "/aweme/v1/web/aweme/delete/multi/" in waits[1]["script"]
    assert ("button", {"text": "批量管理", "exact": True}) in calls
    assert calls.index(("button-click", {})) < calls.index(
        ("wait-function", waits[1])
    )


def test_delete_page_retries_page_preparation_without_submitting_delete():
    calls = []

    class Button:
        @staticmethod
        async def wait_for(**_kwargs):
            return None

        @staticmethod
        async def click():
            calls.append("button-click")

    class Page:
        attempts = 0

        async def goto(self, *_args, **_kwargs):
            self.attempts += 1
            calls.append(f"goto-{self.attempts}")

        async def wait_for_function(self, script, **_kwargs):
            if self.attempts == 1 and "private/aweme" in script:
                raise RuntimeError("temporary network failure")
            calls.append("module-ready" if "delete/multi" in script else "feed-ready")

        @staticmethod
        def get_by_text(*_args, **_kwargs):
            return Button()

        @staticmethod
        async def wait_for_timeout(_value):
            calls.append("retry-wait")

    run(GuiBackend._prepare_douyin_delete_page(Page()))

    assert calls == [
        "goto-1",
        "retry-wait",
        "goto-2",
        "feed-ready",
        "button-click",
        "module-ready",
    ]


def test_delete_collection_owner_works_uses_official_fifty_item_batches(monkeypatch):
    class Button:
        @staticmethod
        async def wait_for(**_kwargs):
            return None

        @staticmethod
        async def click():
            return None

    class Page:
        url = "https://www.douyin.com/user/self"

        @staticmethod
        def set_default_timeout(_value):
            return None

        @staticmethod
        async def goto(*_args, **_kwargs):
            return None

        @staticmethod
        async def wait_for_function(*_args, **_kwargs):
            return None

        @staticmethod
        def get_by_text(*_args, **_kwargs):
            return Button()

    class Context:
        def __init__(self):
            self.page = Page()

        @staticmethod
        async def add_cookies(_cookies):
            return None

        async def new_page(self):
            return self.page

    class Browser:
        def __init__(self):
            self.context = Context()

        async def new_context(self, **_kwargs):
            return self.context

        @staticmethod
        async def close():
            return None

    class Chromium:
        def __init__(self):
            self.browser = Browser()

        async def launch(self, **_kwargs):
            return self.browser

    class PlaywrightManager:
        def __init__(self):
            self.playwright = SimpleNamespace(chromium=Chromium())

        async def __aenter__(self):
            return self.playwright

        @staticmethod
        async def __aexit__(*_args):
            return None

    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(
            cookie_state=True,
            cookie_str="sessionid=test-value",
        )
    )
    class Service:
        owner = SimpleNamespace(url="https://www.douyin.com/user/owner")

        @staticmethod
        async def check_sec_user_id(_url):
            return "MS4wLjAB"

    backend.service = Service()
    backend._owner_works_cache[0] = [raw_work()]
    backend._owner_works_progress_cache[0] = (1, False, 120)
    backend._collection_works_cache[("collection", 0, None)] = [raw_work()]
    items = [
        work_from_raw(raw_work(aweme_id=str(10_000 + index)))
        for index in range(120)
    ]
    batches = []
    progress = []

    async def fake_delete_batch(_page, work_ids):
        batches.append(list(work_ids))
        return [DeleteResult(work_id, "已删除") for work_id in work_ids]

    monkeypatch.setattr(
        "src.gui_edition.backend.find_douyin_browser",
        lambda: Path("msedge.exe"),
    )
    monkeypatch.setattr(
        "playwright.async_api.async_playwright",
        lambda: PlaywrightManager(),
    )
    monkeypatch.setattr(backend, "_delete_batch_from_douyin_page", fake_delete_batch)

    results = run(
        backend.delete_owner_works(
            items,
            source=SOURCE_COLLECTION,
            progress=progress.append,
        )
    )

    assert [len(batch) for batch in batches] == [50, 50, 20]
    assert all(result.status == "已删除" for result in results)
    assert progress[-1].processed == 120
    assert progress[-1].deleted == 120
    assert backend._owner_works_cache == {}
    assert backend._owner_works_progress_cache == {}
    assert backend._collection_works_cache == {}


def test_delete_collection_does_not_pre_reject_author_mismatch(monkeypatch):
    backend = GuiBackend()
    backend.application = SimpleNamespace(
        parameter=SimpleNamespace(
            cookie_state=True,
            cookie_str="sessionid=test-value",
        )
    )

    backend.service = object()
    item = work_from_raw(
        raw_work(
            author={
                "nickname": "其他作者",
                "uid": "other-uid",
                "sec_uid": "other-sec-user-id",
            }
        )
    )

    monkeypatch.setattr(
        "src.gui_edition.backend.find_douyin_browser",
        lambda: (_ for _ in ()).throw(RuntimeError("browser stage reached")),
    )

    with pytest.raises(RuntimeError, match="browser stage reached"):
        run(backend.delete_owner_works([item], source=SOURCE_COLLECTION))


def test_gui_delete_confirmation_cancel_does_not_start_task(monkeypatch):
    item = work_from_raw(raw_work())
    calls = []
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.busy = False
    gui.root = object()
    gui._source = lambda: SOURCE_PUBLIC
    gui._selected = lambda: [item]
    gui.backend = SimpleNamespace(
        delete_owner_works=lambda *_args, **_kwargs: calls.append("called")
    )
    monkeypatch.setattr(
        "src.gui_edition.app.messagebox.askyesno",
        lambda *_args, **_kwargs: False,
    )

    gui.delete_selected()

    assert calls == []


def test_gui_confirmed_delete_submits_collection_owner_works(monkeypatch):
    item = work_from_raw(raw_work())
    submitted = []
    statuses = []
    confirmations = []

    class Backend:
        @staticmethod
        async def delete_owner_works(items, *, source, progress):
            submitted.append(([value.id for value in items], source, progress))
            return []

    class Progress:
        @staticmethod
        def stop():
            return None

        @staticmethod
        def configure(**_kwargs):
            return None

    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.busy = False
    gui.root = object()
    gui.backend = Backend()
    gui.progress = Progress()
    gui.selection_var = SimpleNamespace(set=lambda _value: None)
    gui._source = lambda: SOURCE_COLLECTION
    gui._selected = lambda: [item]
    gui._set_download_status = lambda work_id, value: statuses.append((work_id, value))
    gui._set_busy = lambda *_args, **_kwargs: None

    def submit(coroutine, _success, operation):
        assert operation == "删除 1 个抖音原作品"
        result = run(coroutine)
        assert result == []

    gui._submit_cancellable = submit
    monkeypatch.setattr(
        "src.gui_edition.app.messagebox.askyesno",
        lambda _title, message, **_kwargs: confirmations.append(message) or True,
    )

    gui.delete_selected()

    assert submitted[0][:2] == ([item.id], SOURCE_COLLECTION)
    assert callable(submitted[0][2])
    assert statuses == [(item.id, "等待删除")]
    assert gui.active_delete_ids == {item.id}
    assert "不是移出收藏夹" in confirmations[0]
    assert "非本人作品会由官网拒绝" in confirmations[0]


def test_gui_collection_source_enables_owner_delete():
    states = []

    class Widget:
        @staticmethod
        def configure(**kwargs):
            states.append(kwargs["state"])

    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.busy = False
    gui._source = lambda: SOURCE_COLLECTION
    gui.collection_box = Widget()
    gui.refresh_collections_button = Widget()
    gui.delete_button = Widget()
    gui._clear_tree = lambda: None
    gui.load_collections = lambda: states.append("loaded")

    gui._source_changed()

    assert states == ["readonly", "normal", "normal", "loaded"]


def test_gui_delete_progress_updates_each_row_and_batch_totals():
    configured = []
    statuses = []
    selections = []
    row_values = []

    class Progress:
        @staticmethod
        def stop():
            return None

        @staticmethod
        def configure(**kwargs):
            configured.append(kwargs)

    item = work_from_raw(raw_work())
    gui = DownloaderGUI.__new__(DownloaderGUI)
    gui.closing = False
    gui.active_delete_ids = {item.id}
    gui.works = {"row": item}
    gui.tree = SimpleNamespace(
        set=lambda key, column, value: row_values.append((key, column, value))
    )
    gui.progress = Progress()
    gui.status_var = SimpleNamespace(set=statuses.append)
    gui.selection_var = SimpleNamespace(set=selections.append)

    gui._delete_progress(
        DeleteProgress(
            work_id=item.id,
            status="删除失败",
            detail="平台拒绝",
            processed=50,
            total=120,
            deleted=49,
            failed=1,
            unknown=0,
        )
    )

    assert item.download_status == "删除失败：平台拒绝"
    assert row_values[-1] == ("row", "status", "删除失败：平台拒绝")
    assert configured[-1] == {"mode": "determinate", "maximum": 120, "value": 50}
    assert "删除进度 50 / 120" in statuses[-1]
    assert "失败 1" in selections[-1]
