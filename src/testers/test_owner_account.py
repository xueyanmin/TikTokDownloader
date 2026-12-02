from asyncio import run
from types import SimpleNamespace

from src.application.main_terminal import TikTok
from src.downloader.download import Downloader
from src.extract.extractor import Extractor
from src.interface.owner_account import OwnerAccount


class FakeLogger:
    def __init__(self):
        self.messages = []

    def info(self, message, *args, **kwargs):
        self.messages.append(message)

    def warning(self, message, *args, **kwargs):
        self.messages.append(message)

    def error(self, message, *args, **kwargs):
        self.messages.append(message)


class FakeProgress:
    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        return False

    def add_task(self, *args, **kwargs):
        return 1

    def update(self, *args, **kwargs):
        return None


def build_owner(pages, **kwargs):
    logger = FakeLogger()
    params = SimpleNamespace(
        headers={},
        logger=logger,
        douyin_params=None,
        console=None,
        max_retry=0,
        timeout=1,
        max_pages=pages,
        client=None,
        impersonate="",
        user_agent="test-agent",
    )
    owner = OwnerAccount(params, pages=pages, **kwargs)
    owner.progress_object = FakeProgress
    return owner, logger


def test_owner_account_reads_all_pages_when_max_pages_is_zero():
    owner, logger = build_owner(0)
    cursors = []
    pages = {
        0: {
            "aweme_list": [{"aweme_id": "1"}],
            "max_cursor": 10,
            "has_more": True,
        },
        10: {
            "aweme_list": [{"aweme_id": "2"}],
            "max_cursor": 20,
            "has_more": False,
        },
    }

    async def request_data(url, params=None, **kwargs):
        cursors.append(params["max_cursor"])
        return pages[params["max_cursor"]]

    owner.request_data = request_data
    data, _, _ = run(owner.run())

    assert [item["aweme_id"] for item in data] == ["1", "2"]
    assert cursors == [0, 10]
    assert sum("共获取到" in message for message in logger.messages) == 1


def test_owner_account_respects_page_limit():
    owner, _ = build_owner(1)
    cursors = []

    async def request_data(url, params=None, **kwargs):
        cursors.append(params["max_cursor"])
        return {
            "aweme_list": [{"aweme_id": "1"}],
            "max_cursor": 10,
            "has_more": True,
        }

    owner.request_data = request_data
    data, _, _ = run(owner.run())

    assert [item["aweme_id"] for item in data] == ["1"]
    assert cursors == [0]


def test_owner_account_uses_creator_center_query_without_web_signature():
    owner, _ = build_owner(1)

    query = owner.deal_url_params(owner.post_api, owner.generate_post_params())

    assert "max_cursor=0" in query
    assert "scene=star_atlas" in query
    assert "a_bogus=" not in query


def test_owner_account_filters_only_self_visible_works():
    data = [
        {"aweme_id": "public", "status": {"self_see": False}},
        {"aweme_id": "private-1", "status": {"is_private": True}},
        {"aweme_id": "private-2", "status": {"private_status": 1}},
        {"aweme_id": "private-3", "status": {"self_see": True}},
    ]

    result = OwnerAccount.filter_private_works(data)

    assert [item["aweme_id"] for item in result] == [
        "private-1",
        "private-2",
        "private-3",
    ]


def test_douyin_download_uses_explicit_creator_headers():
    downloader = Downloader.__new__(Downloader)
    downloader.headers = {"Referer": "https://www.douyin.com/"}
    downloader.headers_tiktok = {"Referer": "https://www.tiktok.com/"}
    creator_headers = {
        "Referer": OwnerAccount.referer,
        "Cookie": "private-session=test-only",
    }

    result = downloader._Downloader__adapter_headers(
        creator_headers,
        tiktok=False,
    )

    assert result == creator_headers
    assert result is not creator_headers


def test_owner_account_stops_after_requested_private_batch_is_available():
    owner, _ = build_owner(0, private_start=1, private_count=5)
    cursors = []
    pages = {
        0: {
            "aweme_list": [
                {"aweme_id": "public", "status": {}},
                *[
                    {"aweme_id": f"private-{i}", "status": {"self_see": True}}
                    for i in range(1, 4)
                ],
            ],
            "max_cursor": 10,
            "has_more": True,
        },
        10: {
            "aweme_list": [
                *[
                    {"aweme_id": f"private-{i}", "status": {"self_see": True}}
                    for i in range(4, 7)
                ],
            ],
            "max_cursor": 20,
            "has_more": True,
        },
    }

    async def request_data(url, params=None, **kwargs):
        cursors.append(params["max_cursor"])
        return pages[params["max_cursor"]]

    owner.request_data = request_data
    data, _, _ = run(owner.run())

    selected = OwnerAccount.select_private_works(data, start=1, count=5)
    assert cursors == [0, 10]
    assert [item["aweme_id"] for item in selected] == [
        "private-1",
        "private-2",
        "private-3",
        "private-4",
        "private-5",
    ]


def test_owner_account_selects_later_batch():
    data = [
        {"aweme_id": f"private-{i}", "status": {"self_see": True}}
        for i in range(1, 12)
    ]

    selected = OwnerAccount.select_private_works(data, start=6, count=5)

    assert [item["aweme_id"] for item in selected] == [
        "private-6",
        "private-7",
        "private-8",
        "private-9",
        "private-10",
    ]


def test_owner_mode_accepts_empty_owner_url_configuration():
    terminal = TikTok.__new__(TikTok)
    terminal.owner = SimpleNamespace(mark="", url="")

    info = terminal._configured_owner_info("creator-sec-uid")
    sec_user_id = run(
        terminal._resolve_owner_sec_user_id(
            [{"author": {"sec_uid": "creator-sec-uid"}}]
        )
    )

    assert info is None
    assert sec_user_id == "creator-sec-uid"


def test_creator_video_falls_back_to_play_addr_without_bit_rate():
    extractor = Extractor.__new__(Extractor)
    extractor.download = False
    extractor.original_quality = False
    data = SimpleNamespace(
        video=SimpleNamespace(
            bit_rate=[],
            play_addr=SimpleNamespace(
                height=1920,
                width=1080,
                url_list=[
                    "https://video-cn.douyin.com/private-first",
                    "https://creator.douyin.com/private-last",
                ],
            ),
        )
    )

    height, width, url = run(
        extractor._Extractor__extract_video_download(data)
    )

    assert (height, width) == (1920, 1080)
    assert url == "https://creator.douyin.com/private-last"


def test_collection_download_headers_keep_douyin_authentication():
    terminal = TikTok.__new__(TikTok)
    terminal.parameter = SimpleNamespace(
        headers={
            "Cookie": "private-session=test-only",
            "Referer": "https://www.douyin.com/",
        }
    )

    headers = terminal._collects_download_headers()

    assert headers["Cookie"] == "private-session=test-only"
    assert headers["Referer"].endswith("showTab=favorite_collection")
    assert headers is not terminal.parameter.headers


def test_collection_private_media_prefers_direct_cdn_url():
    redirect = "https://www.douyin.com/aweme/v1/play/?video_id=private"
    direct_primary = "https://video-web-cn.douyin.com/private-primary"
    direct_backup = "https://v11-weba.douyinvod.com/private-backup"
    data = [
        {
            "video": {
                "play_addr": {
                    "url_list": [direct_primary, direct_backup, redirect]
                },
                "bit_rate": [
                    {
                        "play_addr": {
                            "url_list": [direct_primary, redirect]
                        }
                    }
                ],
            }
        }
    ]

    TikTok._prefer_direct_collects_media(data)

    play_urls = data[0]["video"]["play_addr"]["url_list"]
    bitrate_urls = data[0]["video"]["bit_rate"][0]["play_addr"]["url_list"]
    assert play_urls[-1] == direct_primary
    assert bitrate_urls[-1] == direct_primary
    assert redirect not in play_urls
    assert redirect not in bitrate_urls
