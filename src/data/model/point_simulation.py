"""四类测点共用的模拟配置。"""

from typing import TypedDict

from sqlalchemy import Boolean, Double
from sqlalchemy.orm import Mapped, mapped_column


class PointSimulationDict(TypedDict):
    simulate_step: float
    simulate_fixed_value: float | None
    simulate_enabled: bool


class PointSimulationColumns:
    simulate_step: Mapped[float] = mapped_column(Double, server_default="1", comment="模拟步长")
    simulate_fixed_value: Mapped[float | None] = mapped_column(Double, comment="模拟定值")
    simulate_enabled: Mapped[bool] = mapped_column(Boolean, server_default="1", comment="参与模拟")
