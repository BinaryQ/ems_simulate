from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock

from openpyxl import Workbook
import pytest
from sqlalchemy import create_engine, select, text
from sqlalchemy.orm import sessionmaker

from src.data.controller.db_controller import DbController
from src.data.dao import point_dao
from src.data.model.base import Base
from src.data.model.point_yc import PointYc
from src.data.model.point_yx import PointYx
from src.data.service.point_service import PointService
from src.device.core.data.data_exporter import DataExporter
from src.device.core.point.point_manager import PointManager
from src.device.simulator.point_simulator import PointSimulator
from src.device.simulator.simulation_controller import SimulationController
from src.enums.modbus_def import ProtocolType
from src.enums.point_data import SimulateMethod, Yc
from src.tools import excel_point_importer
from src.tools.excel_point_importer import ExcelPointImporter
from src.web.api.channel import import_points as routes

SAMPLE = Path(__file__).parents[3] / "data/point_csv/point_sample_modbus.csv"


@pytest.fixture
def sessions(monkeypatch):
    engine = create_engine("sqlite://")
    Base.metadata.create_all(engine)
    factory = sessionmaker(engine)
    monkeypatch.setattr(point_dao, "local_session", factory)
    monkeypatch.setattr(excel_point_importer, "local_session", factory)
    yield factory
    engine.dispose()


def load_controller():
    protocol = ProtocolType.ModbusTcpServer
    controller = SimulationController(SimpleNamespace(protocol_type=protocol))
    for point in PointService.get_all_points(7, protocol):
        controller.add_point(point, SimulateMethod.Random, 1, is_running=True)
    return controller


@pytest.mark.parametrize("low, high", [(10000, 800000), (200000, 800000), (-900000, -200000), (120000, 120000)])
def test_random_uses_point_limits_without_clipping(monkeypatch, low, high):
    point = Yc(address=362, code="Meter_P", decode="INT32_ABCD", min_value_limit=low, max_value_limit=high)
    uniform = Mock(return_value=(low + high) / 2)
    monkeypatch.setattr("src.device.simulator.point_simulator.random.uniform", uniform)
    PointSimulator(point, SimulateMethod.Random, 1).simulate()
    uniform.assert_called_once_with(low, high)
    assert point.real_value == (low + high) / 2


def test_import_and_restart_with_saved_simulation(sessions):
    assert ExcelPointImporter(7).import_from_csv(SAMPLE) == (1, 1, 1, 1)
    controller = load_controller()
    assert controller.get_point_info("Meter_P")["min_value"] == 10000
    assert controller.get_point_info("Meter_P")["max_value"] == 800000
    assert controller.get_point_info("Power_Set")["simulate_method"] == "None"
    assert controller.get_point_info("Start")["simulate_method"] == "None"
    assert controller.get_point_info("Run")["fixed_value"] == 1
    with sessions() as session:
        signal = session.scalar(select(PointYx))
        assert signal.bit == 0
        assert signal.reverse is False

    assert controller.set_single_point_simulate_method("Meter_P", SimulateMethod.FixedValue, 325000)
    assert controller.set_point_simulation_range("Meter_P", -200000, 600000)
    controller = load_controller()
    meter = controller.get_point_info("Meter_P")
    assert (meter["simulate_method"], meter["fixed_value"]) == ("FixedValue", 325000)
    assert (meter["min_value"], meter["max_value"]) == (-200000, 600000)
    applied, failed = controller.apply_configuration(
        [{"point_code": "Meter_P", "simulate_method": "AutoIncrement", "step": 0.25, "enabled": True}]
    )
    assert (applied, failed) == (["Meter_P"], [])
    restarted = load_controller()
    meter = restarted.get_point_info("Meter_P")
    assert (meter["simulate_method"], meter["step"]) == ("AutoIncrement", 0.25)
    assert not restarted.get_point_info("Run")["is_running"]


def test_reimport_does_not_restore_stale_settings(sessions, tmp_path):
    ExcelPointImporter(7).import_from_csv(SAMPLE)
    old = load_controller()
    old.set_single_point_step("Meter_P", 25)
    old.set_point_simulation_range("Meter_P", 10, 90)
    new_table = tmp_path / "points.csv"
    new_table.write_text(
        "frame_type,code,reg_addr,simulate_method,fixed_value,step,min_limit,max_limit\n"
        "YC,Meter_P,362,FixedValue,480000,5,10000,800000\n",
        encoding="utf8",
    )
    ExcelPointImporter(7).import_from_csv(new_table)
    controller = load_controller()
    controller.restore_configuration(old.snapshot_configuration(), use_point_table_methods=True)
    meter = controller.get_point_info("Meter_P")
    assert (meter["simulate_method"], meter["fixed_value"], meter["step"]) == ("FixedValue", 480000, 5)
    assert (meter["min_value"], meter["max_value"]) == (10000, 800000)


def test_gb18030_csv_and_rejected_replacement(sessions, tmp_path):
    path = tmp_path / "test.csv"
    header = "测点类型,测点编码,测点名称,寄存器地址,模拟方法,定值\n"
    path.write_text(header + 'YC,M1,"功率,测试",0x016A,定值模拟,0\n', encoding="gb18030")
    assert ExcelPointImporter(7).import_from_csv(path) == (1, 0, 0, 0)
    path.write_text(header + "遥测,M2,新值,0,Random,\nYX,S,状态,1,未知方法,\n", encoding="utf8")
    with pytest.raises(ValueError, match="第 3 行.*模拟方法"):
        ExcelPointImporter(7).import_from_csv(path)
    with sessions() as session:
        old = session.scalar(select(PointYc))
        assert (old.code, old.name, old.simulate_method, old.simulate_fixed_value) == (
            "M1",
            "功率,测试",
            "FixedValue",
            0,
        )


def test_excel_method_and_same_code_in_different_slaves(sessions, tmp_path):
    path = tmp_path / "points.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "遥测"
    sheet.append(
        [
            "测点编码",
            "测点名称",
            "从机地址",
            "寄存器地址",
            "功能码",
            "解析码",
            "乘系数",
            "加系数",
            "上限值",
            "下限值",
            "模拟方法",
            "步长",
        ]
    )
    sheet.append(["P", "功率", 1, 362, 3, "INT32_ABCD", 1, 0, 800000, 10000])
    sheet.append(["P", "功率", 2, 362, 3, "INT32_ABCD", 1, 0, 800000, 10000, "自增", 1000])
    workbook.save(path)
    workbook.close()
    assert ExcelPointImporter(7).import_from_excel(path) == (2, 0, 0, 0)
    controller = load_controller()
    assert controller.get_point_info("P", 2)["step"] == 1000
    assert controller.set_single_point_simulate_method("P", SimulateMethod.NoSimulation, slave_id=2)
    restarted = load_controller()
    assert restarted.get_point_info("P", 2)["simulate_method"] == "None"
    assert restarted.get_point_info("P", 1)["simulate_method"] == "Random"


def test_upgrade_legacy_point_tables_is_idempotent():
    engine = create_engine("sqlite://")
    controller = DbController()
    controller.db_config = SimpleNamespace(engine=engine)
    tables = ("point_yc", "point_yx", "point_yk", "point_yt")
    with engine.begin() as connection:
        for table in tables:
            connection.execute(text(f"CREATE TABLE {table} (code TEXT)"))
            connection.execute(text(f"INSERT INTO {table} VALUES ('P')"))
    controller._migrate_point_simulation_schema()
    controller._migrate_point_simulation_schema()
    with engine.connect() as connection:
        for table in tables:
            row = connection.execute(
                text(f"SELECT code, simulate_method, simulate_step, simulate_enabled FROM {table}")
            ).one()
            assert tuple(row) == ("P", "Random", 1, 1)
    engine.dispose()


@pytest.mark.parametrize("keyword", ["362", "0x016A", "0X16a", " 016a ", "功率", "Meter_P"])
def test_address_search_before_pagination(keyword):
    manager = PointManager()
    manager.add_point(1, Yc(address=0, code="U", name="电压"))
    manager.add_point(1, Yc(address=362, code="Meter_P", name="功率"))
    exporter = DataExporter(manager)
    rows, total = exporter.get_table_data(1, name=keyword, page_size=1)
    assert total == 1 and rows[0][0] == "362"
    assert exporter.get_table_data(1, name="0")[0][0][0] == "0"


@pytest.mark.asyncio
@pytest.mark.parametrize("was_running", [True, False])
async def test_modbus_reimport_replaces_runtime_and_resumes(monkeypatch, was_running):
    device = Mock(protocol_type=ProtocolType.ModbusTcpServer)
    device.get_auto_read_status.return_value = {}
    device.is_protocol_running.return_value = was_running
    device.isSimulationRunning.return_value = True
    controller = Mock()
    controller.get_device_by_id.return_value = device
    replacement = Mock(start=AsyncMock(return_value=True))
    rebuild = AsyncMock(return_value=replacement)
    monkeypatch.setattr(routes, "reload_device_instance", rebuild)
    request = SimpleNamespace(app=SimpleNamespace(state=SimpleNamespace(device_controller=controller)))
    await routes._sync_imported_points(request, 7)
    rebuild.assert_awaited_once_with(controller, 7, is_start=False, use_point_table_methods=True)
    assert replacement.start.await_count == int(was_running)
    replacement.startSimulation.assert_called_once()
