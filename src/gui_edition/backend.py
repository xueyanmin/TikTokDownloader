from __future__ import annotations

import asyncio
from asyncio import Semaphore, gather
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from re import search
from typing import Awaitable, Callable, Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from src.application.TikTokDownloader import TikTokDownloader
from src.application.main_terminal import TikTok
from src.interface import Account, Collects, CollectsDetail, OwnerAccount
from src.tools import format_size


SOURCE_PUBLIC = "public"
SOURCE_PRIVATE = "private"
SOURCE_COLLECTION = "collection"

DOUYIN_SELF_MANAGE_URL = (
    "https://www.douyin.com/user/self?showSubTab=private_post&showTab=post"
)
DOUYIN_DELETE_BATCH_SIZE = 50
DOUYIN_DELETE_PAGE_READY_TIMEOUT = 60000
DOUYIN_DELETE_MODULE_READY_TIMEOUT = 15000
DOUYIN_DELETE_REQUEST_TIMEOUT = 60
DOUYIN_DELETE_PAGE_READY_ATTEMPTS = 2
BROWSER_EXECUTABLES = (
    Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"),
    Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
    Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
)

SOURCE_LABELS = {
    SOURCE_PUBLIC: "个人作品",
    SOURCE_PRIVATE: "私密作品",
    SOURCE_COLLECTION: "个人收藏夹",
}

SOURCE_SCOPE_LABELS = {
    SOURCE_PUBLIC: "个人作品（公开）",
    SOURCE_PRIVATE: "私密作品（仅自己可见）",
    SOURCE_COLLECTION: "个人收藏夹",
}

GUI_SETTINGS_PROFILE = {
    "name_format": "create_time desc",
    "date_format": "%Y%m%d_%H%M%S",
    "split": "_",
    "desc_length": 10,
    "folder_mode": False,
}
GUI_DOWNLOAD_WORKERS_KEY = "gui_download_workers"
GUI_DOWNLOAD_WORKERS_DEFAULT = 6
GUI_DOWNLOAD_WORKERS_MIN = 1
GUI_DOWNLOAD_WORKERS_MAX = 12


def normalize_download_workers(value: object) -> int:
    """Return a safe GUI-only media download concurrency."""
    try:
        workers = int(value)
    except (TypeError, ValueError):
        workers = GUI_DOWNLOAD_WORKERS_DEFAULT
    return min(
        max(workers, GUI_DOWNLOAD_WORKERS_MIN),
        GUI_DOWNLOAD_WORKERS_MAX,
    )


@dataclass(slots=True)
class CollectionInfo:
    id: str
    name: str
    count: int = 0


@dataclass(slots=True)
class WorkItem:
    id: str
    description: str
    create_time: str
    timestamp: int
    author: str
    author_id: str
    sec_user_id: str
    media_type: str
    private: bool
    raw: dict
    play_count: int | None = None
    digg_count: int | None = None
    comment_count: int | None = None
    collect_count: int | None = None
    share_count: int | None = None
    estimated_bytes: int | None = None
    unknown_size_files: int = 0
    download_status: str = "未下载"


@dataclass(slots=True)
class ManifestRow:
    source: str
    collection: str
    work_id: str
    author: str
    create_time: str
    media_type: str
    description: str
    file_name: str
    output_folder: str
    status: str
    estimated_bytes: int | None = None
    unknown_size_files: int = 0
    play_count: int | None = None
    digg_count: int | None = None
    comment_count: int | None = None
    collect_count: int | None = None
    share_count: int | None = None


@dataclass(slots=True)
class WorkLoadProgress:
    items: list[WorkItem]
    fetched_count: int
    total_count: int | None
    page: int
    page_limit: int
    more_available: bool
    excluded_count: int = 0
    filter_excluded_count: int = 0
    raw_total_count: int | None = None
    stopped_by_start_date: bool = False


@dataclass(slots=True)
class DownloadProgress:
    work_id: str
    status: str
    detail: str
    processed: int
    total: int
    completed: int
    skipped: int
    failed: int
    file_completed: int = 0
    file_total: int = 0


@dataclass(slots=True)
class DeleteResult:
    work_id: str
    status: str
    detail: str = ""


@dataclass(slots=True)
class DeleteProgress:
    work_id: str
    status: str
    detail: str
    processed: int
    total: int
    deleted: int
    failed: int
    unknown: int


def douyin_playwright_cookies(cookie_header: str) -> list[dict]:
    """Convert a Cookie header without persisting or exposing its values."""
    value = (cookie_header or "").strip()
    if value.lower().startswith("cookie:"):
        value = value.split(":", 1)[1].strip()
    cookies: list[dict] = []
    for fragment in value.split(";"):
        name, separator, cookie_value = fragment.strip().partition("=")
        if not separator or not name:
            continue
        cookies.append(
            {
                "name": name.strip(),
                "value": cookie_value.strip(),
                "domain": ".douyin.com",
                "path": "/",
                "secure": True,
                "sameSite": "Lax",
            }
        )
    return cookies


def find_douyin_browser(
    candidates: Iterable[Path] = BROWSER_EXECUTABLES,
) -> Path:
    for candidate in candidates:
        path = Path(candidate)
        if path.is_file():
            return path
    raise RuntimeError("未找到本机 Edge 或 Chrome，无法启动抖音官网安全签名")


def delete_results_from_batch(
    work_ids: list[str],
    response: dict,
) -> list[DeleteResult]:
    """Map the official multi-delete response back to every selected work."""
    if response.get("setupError"):
        return [
            DeleteResult(
                work_id,
                "删除失败",
                "官网批量管理页面未就绪，请刷新作品后重试",
            )
            for work_id in work_ids
        ]
    if response.get("requestError"):
        detail = (
            "官网删除请求超时，结果无法确认，请刷新作品列表核对"
            if response.get("requestError") == "timeout"
            else "官网删除请求中断，结果无法确认，请刷新作品列表核对"
        )
        return [
            DeleteResult(
                work_id,
                "删除结果未知",
                detail,
            )
            for work_id in work_ids
        ]
    try:
        status_code = int(response.get("statusCode"))
    except (TypeError, ValueError):
        return [
            DeleteResult(
                work_id,
                "删除结果未知",
                "接口未返回明确状态，请刷新作品列表核对",
            )
            for work_id in work_ids
        ]
    fatal_ids = {str(value) for value in response.get("fatalIds") or []}
    if status_code == 0:
        failed_detail = (
            "作品因平台风险限制未能删除"
            if response.get("isFailForRisk")
            else "平台未能删除该作品"
        )
        return [
            (
                DeleteResult(work_id, "删除失败", failed_detail)
                if work_id in fatal_ids
                else DeleteResult(work_id, "已删除")
            )
            for work_id in work_ids
        ]
    second_verify = response.get("secondVerifyType")
    detail = (
        "平台要求二次安全验证，请在抖音官网完成验证后重试"
        if second_verify
        else f"接口状态码 {status_code}"
    )
    return [DeleteResult(work_id, "删除失败", detail) for work_id in work_ids]


def response_total(data: dict) -> int | None:
    """Return a server-reported total without guessing from page size."""
    for key in ("total", "total_count", "aweme_count"):
        value = data.get(key)
        if isinstance(value, bool):
            continue
        try:
            count = int(value)
        except (TypeError, ValueError):
            continue
        if count >= 0:
            return count
    return None


def filter_loaded_works(
    works: list[WorkItem],
    *,
    media_type: str = "",
    start_date: date | None = None,
    end_date: date | None = None,
) -> list[WorkItem]:
    """Apply the GUI load conditions to works already returned by one page."""
    filtered: list[WorkItem] = []
    for item in works:
        if media_type and item.media_type != media_type:
            continue
        published = datetime.fromtimestamp(item.timestamp).date()
        if start_date and published < start_date:
            continue
        if end_date and published > end_date:
            continue
        filtered.append(item)
    return filtered


def page_reached_start_date(raw_items: list[dict], start_date: date | None) -> bool:
    """Return whether a newest-to-oldest page has crossed the inclusive start."""
    if not start_date:
        return False
    timestamps: list[int] = []
    for item in raw_items:
        try:
            timestamps.append(int(item.get("create_time")))
        except (TypeError, ValueError):
            continue
    return bool(
        timestamps
        and datetime.fromtimestamp(timestamps[-1]).date() < start_date
    )


def format_estimated_size(
    estimated_bytes: int | None,
    unknown_size_files: int = 0,
) -> str:
    if estimated_bytes is None:
        return "未估算"
    if unknown_size_files:
        if estimated_bytes:
            return f"至少 {format_size(estimated_bytes)}（{unknown_size_files} 个未知）"
        return f"未知（{unknown_size_files} 个文件）"
    return format_size(estimated_bytes)


def describe_media(item: dict) -> str:
    images = item.get("images") or []
    if images:
        if any(isinstance(image, dict) and image.get("video") for image in images):
            return "实况"
        return "图集"
    return "视频"


def optional_count(value) -> int | None:
    """Return a real non-negative count while preserving missing vs zero."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, float):
        if not value.is_integer():
            return None
        value = int(value)
    elif isinstance(value, str):
        value = value.strip()
        if not value:
            return None
        try:
            value = int(value)
        except ValueError:
            return None
    elif not isinstance(value, int):
        return None
    return value if value >= 0 else None


def statistic_from_raw(item: dict, key: str) -> int | None:
    """Read a Douyin statistic from list, detail, or normalized data."""
    for container in (
        item.get("statistics"),
        item.get("statistics_detail"),
        item,
    ):
        if not isinstance(container, dict) or key not in container:
            continue
        if (value := optional_count(container.get(key))) is not None:
            return value
    return None


def work_from_raw(item: dict) -> WorkItem:
    timestamp = int(item.get("create_time") or 0)
    created = (
        datetime.fromtimestamp(timestamp).strftime("%Y%m%d_%H%M%S")
        if timestamp
        else ""
    )
    author = item.get("author") or {}
    return WorkItem(
        id=str(item.get("aweme_id") or item.get("id") or ""),
        description=str(item.get("desc") or "").strip(),
        create_time=created,
        timestamp=timestamp,
        author=str(author.get("nickname") or "未知作者"),
        author_id=str(author.get("uid") or author.get("id") or ""),
        sec_user_id=str(author.get("sec_uid") or author.get("secUid") or ""),
        media_type=describe_media(item),
        private=OwnerAccount.is_private_work(item),
        raw=item,
        play_count=statistic_from_raw(item, "play_count"),
        digg_count=statistic_from_raw(item, "digg_count"),
        comment_count=statistic_from_raw(item, "comment_count"),
        collect_count=statistic_from_raw(item, "collect_count"),
        share_count=statistic_from_raw(item, "share_count"),
    )


def collection_from_raw(item: dict) -> CollectionInfo:
    collection_id = str(
        item.get("collects_id")
        or item.get("collects_id_str")
        or item.get("collection_id")
        or item.get("id")
        or ""
    )
    name = str(
        item.get("collects_name")
        or item.get("collection_name")
        or item.get("name")
        or collection_id
    )
    count = int(
        item.get("aweme_count")
        or item.get("total_number")
        or item.get("count")
        or 0
    )
    return CollectionInfo(collection_id, name, count)


def expected_file_name(data: dict) -> str:
    base = str(data.get("gui_file_name") or data.get("id") or "")
    media_type = str(data.get("type") or "")
    downloads = data.get("downloads") or []
    if media_type == "视频":
        return f"{base}.mp4"
    if media_type == "图集":
        if len(downloads) == 1:
            return f"{base}_01.jpeg"
        return f"{base}_01..{len(downloads):02d}.jpeg"
    if media_type == "实况":
        if len(downloads) == 1:
            return f"{base}_01.mp4"
        return f"{base}_01..{len(downloads):02d}.*"
    return base


def export_manifest(rows: Iterable[ManifestRow], path: Path) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    rows = list(rows)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "下载清单"
    headers = (
        "来源",
        "收藏夹",
        "作品ID",
        "作者",
        "发布时间",
        "类型",
        "文案",
        "文件名",
        "估算大小",
        "估算字节数",
        "未知大小文件数",
        "保存目录",
        "状态",
        "播放量",
        "点赞数",
        "评论数",
        "收藏数",
        "分享数",
    )
    sheet.append(headers)
    for row in rows:
        sheet.append(
            (
                row.source,
                row.collection,
                row.work_id,
                row.author,
                row.create_time,
                row.media_type,
                row.description,
                row.file_name,
                format_estimated_size(
                    row.estimated_bytes,
                    row.unknown_size_files,
                ),
                row.estimated_bytes,
                row.unknown_size_files,
                row.output_folder,
                row.status,
                row.play_count,
                row.digg_count,
                row.comment_count,
                row.collect_count,
                row.share_count,
            )
        )

    fill = PatternFill("solid", fgColor="1F6F5F")
    for cell in sheet[1]:
        cell.fill = fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    data_last_row = len(rows) + 1
    sheet.auto_filter.ref = f"A1:R{data_last_row}"
    widths = (
        12,
        22,
        22,
        18,
        18,
        10,
        42,
        38,
        28,
        18,
        16,
        48,
        14,
        14,
        14,
        14,
        14,
        14,
    )
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in sheet.iter_cols(min_col=10, max_col=10, min_row=2):
        for item in cell:
            item.number_format = "#,##0"
    for column in sheet.iter_cols(min_col=14, max_col=18, min_row=2):
        for item in column:
            item.number_format = "#,##0"

    estimated = [row for row in rows if row.estimated_bytes is not None]
    if estimated:
        total_bytes = sum(row.estimated_bytes or 0 for row in estimated)
        unknown_files = sum(row.unknown_size_files for row in estimated)
        total_row = data_last_row + 2
        sheet.cell(total_row, 1, "合计")
        sheet.cell(
            total_row,
            9,
            format_estimated_size(total_bytes, unknown_files),
        )
        sheet.cell(total_row, 10, total_bytes)
        sheet.cell(total_row, 11, unknown_files)
        sheet.cell(
            total_row,
            13,
            "存在未知项时，实际总大小可能更大" if unknown_files else "估算完成",
        )
        for cell in sheet[total_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="E2F0D9")
        sheet.cell(total_row, 10).number_format = "#,##0"
    workbook.save(path)
    return path


class GuiBackend:
    """Async adapter used by the native GUI.

    It intentionally reuses the terminal application's tested API and download
    pipeline.  The GUI only adds discovery, selection, naming and manifest
    orchestration on top.
    """

    def __init__(self):
        self.application: TikTokDownloader | None = None
        self.service: TikTok | None = None
        self.last_manifest: list[ManifestRow] = []
        self.output_root: Path | None = None
        self._owner_works_cache: dict[tuple[int, int | None], list[dict]] = {}
        self._owner_works_progress_cache: dict[
            tuple[int, int | None],
            tuple[int, bool, int | None, bool],
        ] = {}
        self._collections_cache: list[CollectionInfo] | None = None
        self._collection_works_cache: dict[
            tuple[str, int, int | None],
            list[dict],
        ] = {}

    async def start(self) -> dict:
        if self.application:
            return self.preferences()
        application = TikTokDownloader()
        await application.__aenter__()
        application.check_config()
        settings = application.settings.read()
        if any(
            settings.get(key) != value
            for key, value in GUI_SETTINGS_PROFILE.items()
        ):
            settings.update(GUI_SETTINGS_PROFILE)
            application.settings.update(settings)
        await application.check_settings(False)
        self.application = application
        self._rebuild_service()
        return self.preferences()

    async def close(self) -> None:
        if self.application:
            application = self.application
            self.application = None
            self.service = None
            await application.__aexit__(None, None, None)

    def _require_ready(self) -> tuple[TikTokDownloader, TikTok]:
        if not self.application or not self.service:
            raise RuntimeError("GUI 后端尚未初始化")
        return self.application, self.service

    def _rebuild_service(self) -> None:
        if not self.application or not self.application.parameter:
            raise RuntimeError("参数尚未初始化")
        self.service = TikTok(
            self.application.parameter,
            self.application.database,
            server_mode=True,
        )
        self.output_root = Path(self.application.parameter.root)
        self.clear_list_cache()
        self._apply_download_profile()

    def clear_list_cache(self) -> None:
        self._owner_works_cache.clear()
        self._owner_works_progress_cache.clear()
        self._collections_cache = None
        self._collection_works_cache.clear()

    def clear_owner_works_cache(self) -> None:
        self._owner_works_cache.clear()
        self._owner_works_progress_cache.clear()

    def clear_collection_works_cache(self) -> None:
        self._collections_cache = None
        self._collection_works_cache.clear()

    def _apply_download_profile(self) -> None:
        _, service = self._require_ready()
        # GUI contract: YYYYMMDD_HHmmss_文案前10字符
        service.extractor.date_format = "%Y%m%d_%H%M%S"
        service.downloader.name_format = ["create_time", "desc"]
        service.downloader.split = "_"
        service.downloader.desc_length = 10
        service.downloader.folder_mode = False

    def preferences(self) -> dict:
        application, _ = self._require_ready()
        parameter = application.parameter
        owner = parameter.owner_url
        stored_settings = application.settings.read()
        return {
            "cookie": parameter.cookie_str,
            "cookie_ready": parameter.cookie_state,
            "owner_url": getattr(owner, "url", ""),
            "output_root": str(parameter.root),
            "dynamic_cover": parameter.dynamic_cover,
            "static_cover": parameter.static_cover,
            "music": parameter.music,
            "original_quality": parameter.original_quality,
            "download_workers": normalize_download_workers(
                stored_settings.get(GUI_DOWNLOAD_WORKERS_KEY)
            ),
            # Keep the persisted value here. Parameter normalizes 0 (unlimited)
            # to 99999 internally, which was confusing when shown in the GUI.
            "max_pages": int(stored_settings.get("max_pages") or 0),
        }

    async def save_preferences(
        self,
        *,
        cookie: str,
        owner_url: str,
        output_root: str,
        dynamic_cover: bool,
        static_cover: bool,
        music: bool,
        original_quality: bool,
        download_workers: int,
        max_pages: int,
    ) -> dict:
        application, _ = self._require_ready()
        settings = application.settings.read()
        owner = dict(settings.get("owner_url") or {})
        owner["url"] = owner_url.strip()
        settings.update(
            {
                "cookie": cookie.strip(),
                "owner_url": owner,
                "root": output_root.strip(),
                "dynamic_cover": bool(dynamic_cover),
                "static_cover": bool(static_cover),
                "music": bool(music),
                "original_quality": bool(original_quality),
                GUI_DOWNLOAD_WORKERS_KEY: normalize_download_workers(
                    download_workers
                ),
                "max_pages": max(int(max_pages), 0),
            }
            | GUI_SETTINGS_PROFILE
        )
        application.settings.update(settings)
        await application.check_settings()
        self._rebuild_service()
        return self.preferences()

    def _require_cookie(self) -> None:
        application, _ = self._require_ready()
        if not application.parameter.cookie_state:
            raise ValueError("请先在“设置”页保存有效的抖音 Cookie")

    async def load_owner_works(
        self,
        source: str,
        pages: int = 0,
        *,
        media_type: str = "",
        start_date: date | None = None,
        end_date: date | None = None,
        force_refresh: bool = False,
        progress: Callable[[WorkLoadProgress], None] | None = None,
    ) -> list[WorkItem]:
        self._require_cookie()
        application, _ = self._require_ready()
        page_limit = max(int(pages), 0)
        # The GUI list limit is intentionally independent from the terminal
        # application's max_pages setting.  API implementations interpret a
        # false-y page count as "use params.max_pages", so pass an explicit
        # large limit for the GUI's 0 = all contract.
        request_pages = page_limit or 99999

        if start_date and end_date and start_date > end_date:
            raise ValueError("开始日期不能晚于结束日期")

        def source_works(raw_items: list[dict]) -> list[WorkItem]:
            if source == SOURCE_PRIVATE:
                raw_items = OwnerAccount.filter_private_works(raw_items)
            elif source == SOURCE_PUBLIC:
                raw_items = [
                    item
                    for item in raw_items
                    if not OwnerAccount.is_private_work(item)
                ]
            else:
                raise ValueError(f"未知作品来源: {source}")
            return [work_from_raw(item) for item in raw_items]

        def summarize(raw_items: list[dict]) -> list[WorkItem]:
            return filter_loaded_works(
                source_works(raw_items),
                media_type=media_type,
                start_date=start_date,
                end_date=end_date,
            )

        cache_key = (
            page_limit,
            start_date.toordinal() if start_date else None,
        )
        cache_hit = not force_refresh and cache_key in self._owner_works_cache
        if not cache_hit:
            class GuiOwnerAccount(OwnerAccount):
                gui_page = 0
                gui_total: int | None = None
                gui_stopped_by_start_date = False

                def check_response(inner_self, data_dict, *args, **kwargs):
                    inner_self.gui_page += 1
                    if (total := response_total(data_dict)) is not None:
                        inner_self.gui_total = total
                    page_items = list(data_dict.get("aweme_list") or [])
                    result = super().check_response(data_dict, *args, **kwargs)
                    if (
                        data_dict.get("has_more")
                        and page_reached_start_date(page_items, start_date)
                    ):
                        inner_self.finished = True
                        inner_self.gui_stopped_by_start_date = True
                    return result

                async def _continue_paging(inner_self) -> None:
                    await super()._continue_paging()
                    if progress:
                        items = summarize(inner_self.response)
                        current_source = source_works(inner_self.response)
                        progress(
                            WorkLoadProgress(
                                items=items,
                                fetched_count=len(inner_self.response),
                                # Creator Center's total describes the combined
                                # owner feed, not this public/private subset.
                                # A category total is only known after paging.
                                total_count=None,
                                page=inner_self.gui_page,
                                page_limit=page_limit,
                                more_available=not inner_self.finished,
                                excluded_count=(
                                    len(inner_self.response) - len(current_source)
                                ),
                                filter_excluded_count=(
                                    len(current_source) - len(items)
                                ),
                                raw_total_count=inner_self.gui_total,
                                stopped_by_start_date=(
                                    inner_self.gui_stopped_by_start_date
                                ),
                            )
                        )

            loader = GuiOwnerAccount(
                application.parameter,
                pages=request_pages,
                count=40,
                request_interval=False,
            )
            raw, _, _ = await loader.run()
            self._owner_works_cache[cache_key] = raw
            self._owner_works_progress_cache[cache_key] = (
                loader.gui_page,
                not loader.finished,
                loader.gui_total,
                loader.gui_stopped_by_start_date,
            )
        raw = self._owner_works_cache[cache_key]
        items = summarize(raw)
        if cache_hit and progress:
            page, more_available, raw_total, stopped_by_start = (
                self._owner_works_progress_cache.get(
                    cache_key,
                    (0, False, None, False),
                )
            )
            current_source = source_works(raw)
            progress(
                WorkLoadProgress(
                    items=items,
                    fetched_count=len(raw),
                    total_count=None,
                    page=page,
                    page_limit=page_limit,
                    more_available=more_available,
                    excluded_count=len(raw) - len(current_source),
                    filter_excluded_count=len(current_source) - len(items),
                    raw_total_count=raw_total,
                    stopped_by_start_date=stopped_by_start,
                )
            )
        return items

    async def load_account_works(
        self, account_url: str, pages: int = 5
    ) -> list[WorkItem]:
        """Load any public DouYin account for the extended GUI toolbox."""
        application, service = self._require_ready()
        if not (sec_user_id := await service.check_sec_user_id(account_url)):
            raise ValueError("无法从主页链接解析账号")
        raw, _, _ = await Account(
            application.parameter,
            sec_user_id=sec_user_id,
            tab="post",
            pages=max(int(pages), 1),
        ).run()
        return [work_from_raw(item) for item in raw]

    async def load_collections(
        self, *, force_refresh: bool = False
    ) -> list[CollectionInfo]:
        self._require_cookie()
        application, _ = self._require_ready()
        if force_refresh or self._collections_cache is None:
            raw = await Collects(
                application.parameter,
                count=20,
                request_interval=False,
            ).run()
            self._collections_cache = [collection_from_raw(item) for item in raw]
        return list(self._collections_cache)

    async def load_collection_works(
        self,
        collection_id: str,
        pages: int = 0,
        *,
        media_type: str = "",
        start_date: date | None = None,
        end_date: date | None = None,
        expected_total: int | None = None,
        force_refresh: bool = False,
        progress: Callable[[WorkLoadProgress], None] | None = None,
    ) -> list[WorkItem]:
        self._require_cookie()
        application, service = self._require_ready()
        if start_date and end_date and start_date > end_date:
            raise ValueError("开始日期不能晚于结束日期")
        page_limit = max(int(pages), 0)
        request_pages = page_limit or 99999
        cache_key = (
            collection_id,
            page_limit,
            start_date.toordinal() if start_date else None,
        )
        if force_refresh or cache_key not in self._collection_works_cache:
            class GuiCollectsDetail(CollectsDetail):
                gui_page = 0
                gui_total: int | None = None
                gui_stopped_by_start_date = False

                def check_response(inner_self, data_dict, *args, **kwargs):
                    inner_self.gui_page += 1
                    if (total := response_total(data_dict)) is not None:
                        inner_self.gui_total = total
                    page_items = list(data_dict.get("aweme_list") or [])
                    result = super().check_response(data_dict, *args, **kwargs)
                    if (
                        data_dict.get("has_more")
                        and page_reached_start_date(page_items, start_date)
                    ):
                        inner_self.finished = True
                        inner_self.gui_stopped_by_start_date = True
                    return result

            collector = GuiCollectsDetail(
                application.parameter,
                collects_id=collection_id,
                pages=request_pages,
                count=20,
                request_interval=False,
            )

            async def report_progress() -> None:
                if progress:
                    fetched_items = [
                        work_from_raw(item) for item in collector.response
                    ]
                    items = filter_loaded_works(
                        fetched_items,
                        media_type=media_type,
                        start_date=start_date,
                        end_date=end_date,
                    )
                    progress(
                        WorkLoadProgress(
                            items=items,
                            fetched_count=len(fetched_items),
                            total_count=(
                                collector.gui_total
                                if collector.gui_total is not None
                                else expected_total
                            ),
                            page=collector.gui_page,
                            page_limit=page_limit,
                            more_available=not collector.finished,
                            filter_excluded_count=(
                                len(fetched_items) - len(items)
                            ),
                            stopped_by_start_date=(
                                collector.gui_stopped_by_start_date
                            ),
                        )
                    )

            raw = await collector.run(callback=report_progress)
            service._prefer_direct_collects_media(raw)
            self._collection_works_cache[cache_key] = raw
        raw = self._collection_works_cache[cache_key]
        return filter_loaded_works(
            [work_from_raw(item) for item in raw],
            media_type=media_type,
            start_date=start_date,
            end_date=end_date,
        )

    @staticmethod
    def _owner_identity(items: list[WorkItem], service: TikTok) -> tuple[str, str]:
        for item in items:
            if item.sec_user_id:
                return item.sec_user_id, item.author
        owner = service.owner
        return getattr(owner, "sec_uid", ""), getattr(owner, "nickname", "本人")

    @staticmethod
    def _safe_folder(service: TikTok, value: str, default: str) -> str:
        return service.parameter.CLEANER.filter_name(value, default=default).strip()

    def _apply_runtime_download_options(
        self,
        *,
        dynamic_cover: bool | None = None,
        static_cover: bool | None = None,
        music: bool | None = None,
        original_quality: bool | None = None,
    ) -> None:
        _, service = self._require_ready()
        if dynamic_cover is not None:
            service.downloader.dynamic_cover = bool(dynamic_cover)
        if static_cover is not None:
            service.downloader.static_cover = bool(static_cover)
        if music is not None:
            service.downloader.music = bool(music)
        if original_quality is not None:
            service.extractor.original_quality = bool(original_quality)

    def _download_context(
        self,
        items: list[WorkItem],
        source: str,
        collection: CollectionInfo | None,
    ) -> tuple[dict | None, str, dict]:
        _, service = self._require_ready()
        headers = None
        mode = "post"
        kwargs: dict = {}
        if source == SOURCE_COLLECTION:
            if collection is None:
                raise ValueError("未选择收藏夹")
            mode = "collects"
            kwargs = {
                "collect_id": collection.id,
                "collect_name": collection.name,
            }
            headers = service._collects_download_headers()
        else:
            sec_user_id, author = self._owner_identity(items, service)
            kwargs = {
                "user_id": sec_user_id,
                "mark": author,
                "info": service._configured_owner_info(sec_user_id),
            }
            if source == SOURCE_PRIVATE:
                headers = service._owner_download_headers()
        return headers, mode, kwargs

    async def _extract_selected(
        self,
        items: list[WorkItem],
        *,
        source: str,
        collection: CollectionInfo | None,
    ) -> tuple[list[dict], dict | None]:
        _, service = self._require_ready()
        headers, mode, kwargs = self._download_context(items, source, collection)
        extracted = await service._batch_process_detail(
            [item.raw for item in items],
            api=True,
            earliest=date(2016, 9, 20),
            latest=date.today(),
            mode=mode,
            download_headers=headers,
            **kwargs,
        )
        if not extracted:
            raise RuntimeError("作品信息提取失败，没有可下载内容")
        return extracted, headers

    async def _stream_refreshed_selected(
        self,
        items: list[WorkItem],
        *,
        source: str,
        collection: CollectionInfo | None,
        page_handler: Callable[[list[WorkItem]], Awaitable[None]],
    ) -> set[str]:
        """Reload selected works from DouYin and handle each fresh page at once.

        Media URLs inside list responses are short-lived.  A large GUI download
        must therefore never reuse ``WorkItem.raw`` from the visible-list cache
        or resolve every selected work before downloading starts.  This method
        reloads the official feed, passes only selected works from the current
        page to ``page_handler``, and waits for that page to finish downloading
        before requesting the next one.

        The returned IDs were not present in the refreshed source.  Deliberately
        do not fall back to their stale cached payloads.
        """
        self._require_cookie()
        application, service = self._require_ready()
        pending = {str(item.id) for item in items}

        async def handle_raw_page(raw_page: list[dict]) -> None:
            if source == SOURCE_COLLECTION:
                service._prefer_direct_collects_media(raw_page)

            fresh_items: list[WorkItem] = []
            for raw in raw_page:
                work_id = str(raw.get("aweme_id") or raw.get("id") or "")
                if not work_id or work_id not in pending:
                    continue
                if source == SOURCE_PRIVATE and not OwnerAccount.is_private_work(raw):
                    continue
                if source == SOURCE_PUBLIC and OwnerAccount.is_private_work(raw):
                    continue
                fresh_items.append(work_from_raw(raw))

            if not fresh_items:
                return
            await page_handler(fresh_items)
            pending.difference_update(item.id for item in fresh_items)

        if source in {SOURCE_PUBLIC, SOURCE_PRIVATE}:
            class FreshOwnerAccount(OwnerAccount):
                fresh_offset = 0

                async def _continue_paging(inner_self) -> None:
                    await super()._continue_paging()
                    raw_page = inner_self.response[inner_self.fresh_offset :]
                    inner_self.fresh_offset = len(inner_self.response)
                    await handle_raw_page(raw_page)
                    if not pending:
                        inner_self.finished = True

            loader = FreshOwnerAccount(
                application.parameter,
                pages=99999,
                count=40,
                request_interval=False,
            )
            await loader.run()
        elif source == SOURCE_COLLECTION:
            if collection is None:
                raise ValueError("未选择收藏夹")
            collector = CollectsDetail(
                application.parameter,
                collects_id=collection.id,
                pages=99999,
                count=20,
                request_interval=False,
            )
            fresh_offset = 0

            async def handle_collection_page() -> None:
                nonlocal fresh_offset
                raw_page = collector.response[fresh_offset:]
                fresh_offset = len(collector.response)
                await handle_raw_page(raw_page)
                if not pending:
                    collector.finished = True

            await collector.run(callback=handle_collection_page)
        else:
            raise ValueError(f"未知作品来源: {source}")

        return pending

    def _prepare_extracted(
        self,
        extracted: list[dict],
        *,
        source: str,
        collection: CollectionInfo | None,
        create_folders: bool,
    ) -> list[tuple[dict, Path]]:
        application, service = self._require_ready()
        output_root = self.output_root or Path(application.parameter.root)
        prepared: list[tuple[dict, Path]] = []
        for data in extracted:
            author = str(data.get("nickname") or "未知作者")
            safe_author = self._safe_folder(service, author, "未知作者")
            source_folder = SOURCE_LABELS[source]
            if collection:
                safe_collection = self._safe_folder(
                    service,
                    collection.name,
                    collection.id,
                )
                source_folder = f"收藏夹_{safe_collection}"
            folder = output_root.joinpath(safe_author, source_folder)
            if create_folders:
                folder.mkdir(parents=True, exist_ok=True)
            data["desc"] = str(data.get("desc") or data.get("id") or "")[:10]
            data["gui_file_name"] = service.downloader.generate_detail_name(data)
            data["gui_album_folder"] = data.get("type") == "图集"
            prepared.append((data, folder))
        return prepared

    @staticmethod
    def _prepared_output_folder(data: dict, folder: Path) -> Path:
        if data.get("gui_album_folder"):
            return folder.joinpath(str(data["gui_file_name"]))
        return folder

    def manifest_from_items(
        self,
        items: list[WorkItem],
        *,
        source: str,
        collection: CollectionInfo | None = None,
    ) -> list[ManifestRow]:
        """Build an exportable manifest from the visible list only.

        This deliberately avoids detail extraction and network requests so a
        list can be exported immediately after it has been loaded.  Estimates
        and completed download states are retained when they are already
        known; otherwise the workbook says 未估算 / 未下载 explicitly.
        """
        if not items:
            raise ValueError("当前没有可导出的作品")
        if source not in SOURCE_LABELS:
            raise ValueError(f"未知作品来源: {source}")
        if source == SOURCE_COLLECTION and collection is None:
            raise ValueError("未选择收藏夹")

        previous = {row.work_id: row for row in self.last_manifest}
        synthetic: list[dict] = []
        for item in items:
            images = item.raw.get("images") or []
            media_count = max(len(images), 1)
            synthetic.append(
                {
                    "id": item.id,
                    "desc": item.description or item.id,
                    "create_time": item.create_time,
                    "nickname": item.author,
                    "type": item.media_type,
                    "downloads": [None] * media_count,
                }
            )

        rows: list[ManifestRow] = []
        for item, (data, folder) in zip(
            items,
            self._prepare_extracted(
                synthetic,
                source=source,
                collection=collection,
                create_folders=False,
            ),
            strict=True,
        ):
            known = previous.get(item.id)
            estimated_bytes = item.estimated_bytes
            unknown_size_files = item.unknown_size_files
            if estimated_bytes is None and known is not None:
                estimated_bytes = known.estimated_bytes
                unknown_size_files = known.unknown_size_files
            status = "未下载"
            if known is not None and known.status.startswith(
                ("已完成", "已跳过", "部分失败", "失败", "已停止")
            ):
                status = known.status
            rows.append(
                ManifestRow(
                    source=SOURCE_LABELS[source],
                    collection=collection.name if collection else "",
                    work_id=item.id,
                    author=item.author,
                    create_time=item.create_time,
                    media_type=item.media_type,
                    description=item.description,
                    file_name=expected_file_name(data),
                    output_folder=str(self._prepared_output_folder(data, folder)),
                    status=status,
                    estimated_bytes=estimated_bytes,
                    unknown_size_files=unknown_size_files,
                    play_count=(
                        item.play_count
                        if item.play_count is not None
                        else known.play_count if known is not None else None
                    ),
                    digg_count=(
                        item.digg_count
                        if item.digg_count is not None
                        else known.digg_count if known is not None else None
                    ),
                    comment_count=(
                        item.comment_count
                        if item.comment_count is not None
                        else known.comment_count if known is not None else None
                    ),
                    collect_count=(
                        item.collect_count
                        if item.collect_count is not None
                        else known.collect_count if known is not None else None
                    ),
                    share_count=(
                        item.share_count
                        if item.share_count is not None
                        else known.share_count if known is not None else None
                    ),
                )
            )
        self.last_manifest = rows
        return rows

    @staticmethod
    def _media_urls(data: dict, service: TikTok) -> list[str]:
        urls: list[str] = []

        def append(value) -> None:
            if isinstance(value, str):
                if value:
                    urls.append(value)
            elif isinstance(value, (list, tuple, set)):
                for item in value:
                    append(item)

        append(data.get("downloads"))
        if service.downloader.dynamic_cover:
            append(data.get("dynamic_cover"))
        if service.downloader.static_cover:
            append(data.get("static_cover"))
        if service.downloader.music:
            append(data.get("music_url"))
        return urls

    @staticmethod
    async def _probe_url_size(
        client,
        url: str,
        headers: dict,
        semaphore: Semaphore,
    ) -> int | None:
        async with semaphore:
            try:
                response = await client.head(url, headers=headers)
                if response.status_code < 400:
                    length = int(response.headers.get("Content-Length") or 0)
                    if length:
                        return length
            except Exception:
                pass

            range_headers = headers.copy()
            range_headers["Range"] = "bytes=0-0"
            try:
                async with client.stream(
                    "GET",
                    url,
                    headers=range_headers,
                ) as response:
                    response.raise_for_status()
                    content_range = response.headers.get("Content-Range") or ""
                    if matched := search(r"/(\d+)$", content_range):
                        return int(matched.group(1))
                    if response.status_code == 200:
                        length = int(response.headers.get("Content-Length") or 0)
                        return length or None
            except Exception:
                return None
        return None

    async def estimate_selected(
        self,
        items: list[WorkItem],
        *,
        source: str,
        collection: CollectionInfo | None = None,
        dynamic_cover: bool | None = None,
        static_cover: bool | None = None,
        music: bool | None = None,
        original_quality: bool | None = None,
    ) -> list[ManifestRow]:
        if not items:
            raise ValueError("请至少选择一个作品")
        application, service = self._require_ready()
        self._apply_runtime_download_options(
            dynamic_cover=dynamic_cover,
            static_cover=static_cover,
            music=music,
            original_quality=original_quality,
        )
        extracted, headers = await self._extract_selected(
            items,
            source=source,
            collection=collection,
        )
        prepared = self._prepare_extracted(
            extracted,
            source=source,
            collection=collection,
            create_folders=False,
        )
        request_headers = (headers or service.downloader.headers).copy()
        semaphore = Semaphore(8)
        groups = [
            (data, folder, self._media_urls(data, service))
            for data, folder in prepared
        ]
        sizes = await gather(
            *(
                self._probe_url_size(
                    application.parameter.client,
                    url,
                    request_headers.copy(),
                    semaphore,
                )
                for _data, _folder, urls in groups
                for url in urls
            )
        )
        rows: list[ManifestRow] = []
        items_by_id = {item.id: item for item in items}
        size_offset = 0
        for data, folder, urls in groups:
            work_sizes = sizes[size_offset : size_offset + len(urls)]
            size_offset += len(urls)
            known_bytes = sum(size for size in work_sizes if size is not None)
            unknown_files = sum(size is None for size in work_sizes)
            if not urls:
                unknown_files = 1
            work_id = str(data.get("id") or "")
            item = items_by_id.get(work_id)

            def count(name: str) -> int | None:
                value = getattr(item, name, None) if item is not None else None
                return value if value is not None else statistic_from_raw(data, name)

            rows.append(
                ManifestRow(
                    source=SOURCE_LABELS[source],
                    collection=collection.name if collection else "",
                    work_id=work_id,
                    author=str(data.get("nickname") or ""),
                    create_time=str(data.get("create_time") or ""),
                    media_type=str(data.get("type") or ""),
                    description=str(data.get("desc") or ""),
                    file_name=expected_file_name(data),
                    output_folder=str(self._prepared_output_folder(data, folder)),
                    status="待下载" if urls else "未提取到媒体地址",
                    estimated_bytes=known_bytes,
                    unknown_size_files=unknown_files,
                    play_count=count("play_count"),
                    digg_count=count("digg_count"),
                    comment_count=count("comment_count"),
                    collect_count=count("collect_count"),
                    share_count=count("share_count"),
                )
            )
        self.last_manifest = rows
        return rows

    async def download_selected(
        self,
        items: list[WorkItem],
        *,
        source: str,
        collection: CollectionInfo | None = None,
        dynamic_cover: bool | None = None,
        static_cover: bool | None = None,
        music: bool | None = None,
        original_quality: bool | None = None,
        download_workers: int = GUI_DOWNLOAD_WORKERS_DEFAULT,
        progress: Callable[[DownloadProgress], None] | None = None,
    ) -> list[ManifestRow]:
        if not items:
            raise ValueError("请至少选择一个作品")
        application, service = self._require_ready()
        self._apply_runtime_download_options(
            dynamic_cover=dynamic_cover,
            static_cover=static_cover,
            music=music,
            original_quality=original_quality,
        )
        output_root = self.output_root or Path(application.parameter.root)
        download_workers = normalize_download_workers(download_workers)
        download_semaphore = Semaphore(download_workers)
        rows = self.manifest_from_items(
            items,
            source=source,
            collection=collection,
        )
        rows_by_id = {row.work_id: row for row in rows}
        states = {item.id: ("等待处理", "") for item in items}
        terminal_statuses = {"已完成", "已跳过", "部分失败", "失败"}

        def publish(
            work_id: str,
            status: str,
            file_completed: int = 0,
            file_total: int = 0,
            detail: str = "",
        ) -> None:
            states[work_id] = (status, detail)
            if not progress:
                return
            processed = sum(
                value[0] in terminal_statuses for value in states.values()
            )
            progress(
                DownloadProgress(
                    work_id=work_id,
                    status=status,
                    detail=detail,
                    processed=processed,
                    total=len(items),
                    completed=sum(
                        value[0] == "已完成" for value in states.values()
                    ),
                    skipped=sum(
                        value[0] == "已跳过" for value in states.values()
                    ),
                    failed=sum(
                        value[0] in {"部分失败", "失败"}
                        for value in states.values()
                    ),
                    file_completed=file_completed,
                    file_total=file_total,
                )
            )

        def finish_manifest() -> list[ManifestRow]:
            for row in rows:
                status, detail = states.get(row.work_id, ("失败", "状态丢失"))
                row.status = f"{status}：{detail}" if detail else status
            self.last_manifest = rows
            manifest_path = output_root.joinpath(
                f"下载清单_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
            )
            export_manifest(rows, manifest_path)
            return rows

        def item_progress(
            work_id: str,
            status: str,
            file_completed: int,
            file_total: int,
            detail: str,
        ) -> None:
            publish(
                str(work_id),
                status,
                file_completed=file_completed,
                file_total=file_total,
                detail=detail,
            )

        async def download_group(
            folder: str,
            group: list[dict],
            headers: dict | None,
        ) -> None:
            try:
                await service.downloader.batch_processing(
                    group,
                    Path(folder),
                    headers=headers,
                    item_progress=item_progress,
                    semaphore=download_semaphore,
                )
            except Exception as error:
                detail = str(error) or type(error).__name__
                for data in group:
                    work_id = str(data.get("id") or "")
                    if states.get(work_id, ("", ""))[0] not in terminal_statuses:
                        publish(work_id, "失败", detail=f"下载异常：{detail}")
            for data in group:
                work_id = str(data.get("id") or "")
                base = str(data["gui_file_name"])
                output_folder = self._prepared_output_folder(data, Path(folder))
                exists = any(
                    path.is_file() for path in output_folder.glob(f"{base}*")
                )
                if states.get(work_id, ("", ""))[0] not in terminal_statuses:
                    publish(
                        work_id,
                        "已完成" if exists else "失败",
                        detail=(
                            "已生成文件"
                            if exists
                            else "下载结束但未生成目标文件"
                        ),
                    )

        async def download_fresh_page(fresh_items: list[WorkItem]) -> None:
            for item in fresh_items:
                publish(item.id, "已刷新", detail="已获取最新地址，准备下载")

            try:
                extracted, headers = await self._extract_selected(
                    fresh_items,
                    source=source,
                    collection=collection,
                )
            except Exception as error:
                detail = str(error) or type(error).__name__
                for item in fresh_items:
                    publish(item.id, "失败", detail=f"刷新后作品解析失败：{detail}")
                return

            grouped: dict[str, list[dict]] = {}
            fresh_by_id = {item.id: item for item in fresh_items}
            prepared = self._prepare_extracted(
                extracted,
                source=source,
                collection=collection,
                create_folders=True,
            )
            extracted_ids: set[str] = set()
            for data, folder in prepared:
                work_id = str(data.get("id") or "")
                extracted_ids.add(work_id)
                grouped.setdefault(str(folder), []).append(data)
                if row := rows_by_id.get(work_id):
                    fresh = fresh_by_id.get(work_id)
                    if fresh:
                        row.author = fresh.author
                        row.create_time = fresh.create_time
                        row.media_type = fresh.media_type
                        row.description = fresh.description
                    row.file_name = expected_file_name(data)
                    row.output_folder = str(
                        self._prepared_output_folder(data, folder)
                    )
                    for name in (
                        "play_count",
                        "digg_count",
                        "comment_count",
                        "collect_count",
                        "share_count",
                    ):
                        if (value := statistic_from_raw(data, name)) is not None:
                            setattr(row, name, value)

            for item in fresh_items:
                if item.id not in extracted_ids:
                    publish(item.id, "失败", detail="刷新后作品详情未能解析")

            # Author/source directories in this fresh page can advance
            # together.  Every page shares the one semaphore created above,
            # preserving the user's existing global concurrency setting.
            await gather(
                *(
                    download_group(folder, group, headers)
                    for folder, group in grouped.items()
                )
            )

        try:
            missing_ids = await self._stream_refreshed_selected(
                items,
                source=source,
                collection=collection,
                page_handler=download_fresh_page,
            )
        except Exception as error:
            detail = str(error) or type(error).__name__
            for item in items:
                if states.get(item.id, ("", ""))[0] not in terminal_statuses:
                    publish(item.id, "失败", detail=f"重新加载作品失败：{detail}")
            return finish_manifest()

        for work_id in missing_ids:
            publish(
                work_id,
                "失败",
                detail="刷新后未找到作品（可能已删除或已不在当前来源）",
            )

        for item in items:
            if states.get(item.id, ("", ""))[0] not in terminal_statuses:
                publish(item.id, "失败", detail="刷新后下载状态丢失")

        return finish_manifest()

    @staticmethod
    async def _prepare_douyin_delete_page(page) -> None:
        """Wait for the owner feed, then enter the lazy-loaded batch manager."""
        last_error: Exception | None = None
        for attempt in range(DOUYIN_DELETE_PAGE_READY_ATTEMPTS):
            try:
                await page.goto(
                    DOUYIN_SELF_MANAGE_URL,
                    wait_until="domcontentloaded",
                    timeout=45000,
                )
                await page.wait_for_function(
                    """
                    () => performance.getEntriesByType("resource").some((entry) => {
                        try {
                            return new URL(entry.name, location.href).pathname ===
                                "/aweme/v1/web/private/aweme/";
                        } catch (_) {
                            return false;
                        }
                    })
                    """,
                    timeout=DOUYIN_DELETE_PAGE_READY_TIMEOUT,
                )
                batch_button = page.get_by_text("批量管理", exact=True)
                await batch_button.wait_for(state="visible", timeout=10000)
                await batch_button.click()
                await page.wait_for_function(
                    """
                    () => {
                        const chunkQueue = window.webpackChunkdouyin_web;
                        if (!Array.isArray(chunkQueue)) {
                            return false;
                        }
                        if (!window.__douyinDeleteWebpackRequire) {
                            chunkQueue.push([
                                [`codex-delete-ready-${Date.now()}`],
                                {},
                                (runtime) => {
                                    window.__douyinDeleteWebpackRequire = runtime;
                                },
                            ]);
                        }
                        const runtime = window.__douyinDeleteWebpackRequire;
                        return Boolean(
                            runtime &&
                            runtime.m &&
                            Object.keys(runtime.m).some((id) =>
                                String(runtime.m[id]).includes(
                                    "/aweme/v1/web/aweme/delete/multi/"
                                )
                            )
                        );
                    }
                    """,
                    timeout=DOUYIN_DELETE_MODULE_READY_TIMEOUT,
                )
                return
            except Exception as error:
                last_error = error
                if attempt + 1 < DOUYIN_DELETE_PAGE_READY_ATTEMPTS:
                    await page.wait_for_timeout(1500)
        raise RuntimeError(
            "抖音官网作品列表或批量管理模块连续两次加载失败，"
            "未提交任何删除请求，请稍后刷新作品再试"
        ) from last_error

    @staticmethod
    async def _delete_batch_from_douyin_page(
        page,
        work_ids: list[str],
    ) -> list[DeleteResult]:
        script = """
            async ({ workIds }) => {
                const chunkQueue = window.webpackChunkdouyin_web;
                if (!Array.isArray(chunkQueue)) {
                    return { setupError: "webpack queue unavailable" };
                }
                let webpackRequire = window.__douyinDeleteWebpackRequire || null;
                if (!webpackRequire) {
                    const probeId = `codex-delete-${Date.now()}-${Math.random()}`;
                    chunkQueue.push([
                        [probeId],
                        {},
                        (runtime) => { webpackRequire = runtime; },
                    ]);
                }
                if (!webpackRequire || !webpackRequire.m) {
                    return { setupError: "webpack runtime unavailable" };
                }
                const moduleId = Object.keys(webpackRequire.m).find((id) =>
                    String(webpackRequire.m[id]).includes(
                        "/aweme/v1/web/aweme/delete/multi/"
                    )
                );
                if (!moduleId) {
                    return { setupError: "multi-delete module unavailable" };
                }
                const api = webpackRequire(moduleId);
                const deleteBatch = Object.values(api).find(
                    (value) =>
                        typeof value === "function" &&
                        String(value).includes(
                            "/aweme/v1/web/aweme/delete/multi/"
                        )
                );
                if (!deleteBatch) {
                    return { setupError: "multi-delete function unavailable" };
                }
                try {
                    return await deleteBatch({
                        awemeIds: workIds.join(","),
                        actionType: "delete",
                    });
                } catch (error) {
                    return { requestError: String(error) };
                }
            }
        """
        try:
            response = await asyncio.wait_for(
                page.evaluate(
                    script,
                    {"workIds": work_ids},
                ),
                timeout=DOUYIN_DELETE_REQUEST_TIMEOUT,
            )
        except asyncio.TimeoutError:
            response = {"requestError": "timeout"}
        except Exception:
            response = {"requestError": "browser interrupted"}
        return delete_results_from_batch(work_ids, response or {})

    async def delete_owner_works(
        self,
        items: list[WorkItem],
        *,
        source: str,
        progress: Callable[[DeleteProgress], None] | None = None,
    ) -> list[DeleteResult]:
        """Permanently delete selected owner works through DouYin web.

        The official page supplies DouYin's current security signature and its
        current multi-delete implementation.  The official client submits at
        most 50 IDs per request; the GUI repeats those batches without the
        website's manual 100-item selection limit.  DouYin remains the source
        of truth for ownership: non-owner IDs are rejected by the server and
        reported per item instead of blocking the whole local batch.  No local-
        file or download-history check is performed by design.
        """
        if not items:
            raise ValueError("请至少选择一个作品")
        if source not in {SOURCE_PUBLIC, SOURCE_PRIVATE, SOURCE_COLLECTION}:
            raise ValueError(f"未知作品来源: {source}")
        self._require_cookie()
        application, _ = self._require_ready()
        cookies = douyin_playwright_cookies(application.parameter.cookie_str)
        if not cookies:
            raise ValueError("当前抖音 Cookie 为空或格式无法识别")

        states = {item.id: ("等待删除", "") for item in items}
        results: list[DeleteResult] = []
        terminal = {"已删除", "删除失败", "删除结果未知"}

        def publish(result: DeleteResult) -> None:
            states[result.work_id] = (result.status, result.detail)
            if not progress:
                return
            statuses = [value[0] for value in states.values()]
            progress(
                DeleteProgress(
                    work_id=result.work_id,
                    status=result.status,
                    detail=result.detail,
                    processed=sum(status in terminal for status in statuses),
                    total=len(items),
                    deleted=statuses.count("已删除"),
                    failed=statuses.count("删除失败"),
                    unknown=statuses.count("删除结果未知"),
                )
            )

        browser_path = find_douyin_browser()
        try:
            from playwright.async_api import async_playwright
        except ImportError as error:
            raise RuntimeError(
                "删除功能缺少 Playwright，请重新安装项目依赖后再试"
            ) from error

        async with async_playwright() as playwright:
            browser = await playwright.chromium.launch(
                executable_path=str(browser_path),
                headless=True,
            )
            try:
                context = await browser.new_context(locale="zh-CN")
                await context.add_cookies(cookies)
                page = await context.new_page()
                page.set_default_timeout(30000)
                if items:
                    publish(
                        DeleteResult(
                            items[0].id,
                            "等待删除",
                            "正在等待官网作品列表和批量管理模块",
                        )
                    )
                await self._prepare_douyin_delete_page(page)

                valid_items: list[WorkItem] = []
                for item in items:
                    if item.id.isdigit():
                        valid_items.append(item)
                    else:
                        result = DeleteResult(item.id, "删除失败", "作品 ID 格式无效")
                        results.append(result)
                        publish(result)
                for offset in range(0, len(valid_items), DOUYIN_DELETE_BATCH_SIZE):
                    batch = valid_items[offset : offset + DOUYIN_DELETE_BATCH_SIZE]
                    batch_ids = [item.id for item in batch]
                    for work_id in batch_ids:
                        publish(DeleteResult(work_id, "正在删除"))
                    batch_results = await self._delete_batch_from_douyin_page(
                        page,
                        batch_ids,
                    )
                    results.extend(batch_results)
                    for result in batch_results:
                        publish(result)
            finally:
                await browser.close()

        if any(result.status == "已删除" for result in results):
            self.clear_owner_works_cache()
            if source == SOURCE_COLLECTION:
                self.clear_collection_works_cache()
        return results

    def export_last_manifest(self, path: Path) -> Path:
        if not self.last_manifest:
            raise ValueError("当前还没有可导出的下载记录")
        return export_manifest(self.last_manifest, path)
