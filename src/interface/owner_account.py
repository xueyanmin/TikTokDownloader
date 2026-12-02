from datetime import date
from typing import TYPE_CHECKING, Union
from urllib.parse import urlencode

from src.interface.account import Account
from src.translation import _

if TYPE_CHECKING:
    from src.config import Parameter
    from src.testers import Params


class OwnerAccount(Account):
    """Fetch works visible to the currently authenticated DouYin creator."""

    post_api = "https://creator.douyin.com/janus/douyin/creator/pc/work_list"
    referer = "https://creator.douyin.com/creator-micro/content/manage"

    def __init__(
        self,
        params: Union["Parameter", "Params"],
        cookie: str = "",
        proxy: str | None = None,
        earliest: str | float | int = "",
        latest: str | float | int = "",
        pages: int = None,
        cursor=0,
        count=12,
        private_start=1,
        private_count=0,
        *args,
        **kwargs,
    ):
        super().__init__(
            params,
            cookie,
            proxy,
            "",
            "post",
            earliest,
            latest,
            pages,
            cursor,
            count,
            *args,
            **kwargs,
        )
        self.text = _("本人作品")
        self.private_start = max(int(private_start), 1)
        self.private_count = max(int(private_count), 0)

    def check_type(self, tab: str, pages: int) -> tuple[str, bool, int]:
        return self.post_api, False, pages or 99999

    def generate_post_params(self) -> dict:
        # Keep these parameters aligned with DouYin Creator Center's own request.
        return {
            "status": 0,
            "count": self.count,
            "max_cursor": self.cursor,
            "scene": "star_atlas",
            "device_platform": "android",
            "aid": 1128,
        }

    @staticmethod
    def is_private_work(item: dict) -> bool:
        status = item.get("status", {})
        return any(
            status.get(key)
            for key in (
                "is_private",
                "private_status",
                "self_see",
            )
        )

    @classmethod
    def filter_private_works(cls, data: list[dict]) -> list[dict]:
        return [item for item in data if cls.is_private_work(item)]

    @classmethod
    def select_private_works(
        cls,
        data: list[dict],
        start: int = 1,
        count: int = 5,
    ) -> list[dict]:
        private_works = cls.filter_private_works(data)
        offset = max(start - 1, 0)
        return private_works[offset : offset + count]

    def deal_url_params(
        self,
        url: str,
        params: dict,
        data: dict | None = None,
        method="GET",
        **kwargs,
    ) -> str:
        """Serialize Creator Center params without DouYin web-page signatures."""
        return urlencode(params or {}, doseq=True)

    async def run(self, *args, **kwargs) -> tuple[list[dict], date, date]:
        self.set_referer(self.referer)
        await self.run_batch(
            data_key="aweme_list",
            error_text=_(
                "未获取到本人作品，请确认 Cookie 对应当前账号且仍处于登录状态"
            ),
            cursor="max_cursor",
            has_more="has_more",
            params=self.generate_post_params,
            callback=self._continue_paging,
        )
        return self.response, self.earliest, self.latest

    async def _continue_paging(self) -> None:
        # Creator Center cursors are opaque and cannot be interpreted as timestamps.
        if not self.private_count:
            return None
        target = self.private_start - 1 + self.private_count
        if len(self.filter_private_works(self.response)) >= target:
            self.finished = True
