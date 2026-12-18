import pandas as pd
import pytest

from excel_tools import list_sheets, read_sheet, workbook_info, write_sheet
from excel_tools.cli import main


@pytest.fixture
def df() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "id": [1, 2, 3],
            "name": ["Анна", "Борис", "Вера"],
            "amount": [10.5, 20.0, 30.25],
        }
    )


@pytest.fixture
def xlsx(tmp_path, df) -> str:
    path = tmp_path / "test.xlsx"
    write_sheet(df, path, sheet="Данные")
    return str(path)


def test_write_and_read_roundtrip(xlsx, df):
    result = read_sheet(xlsx, sheet="Данные")
    pd.testing.assert_frame_equal(result, df)


def test_list_sheets(xlsx):
    assert list_sheets(xlsx) == ["Данные"]


def test_append_sheet(xlsx, df):
    write_sheet(df.head(1), xlsx, sheet="Ещё", append=True)
    assert list_sheets(xlsx) == ["Данные", "Ещё"]
    assert len(read_sheet(xlsx, sheet="Ещё")) == 1


def test_workbook_info(xlsx):
    info = workbook_info(xlsx)
    assert info["sheets"][0]["name"] == "Данные"
    assert info["sheets"][0]["rows"] == 4  # заголовок + 3 строки
    assert info["sheets"][0]["header"] == ["id", "name", "amount"]


def test_cli_info_and_read(xlsx, capsys):
    assert main(["info", xlsx]) == 0
    assert "Данные" in capsys.readouterr().out

    assert main(["read", xlsx, "--sheet", "Данные", "--json"]) == 0
    out = capsys.readouterr().out
    assert '"name":"Анна"' in out


def test_cli_write(tmp_path, capsys):
    csv = tmp_path / "in.csv"
    csv.write_text("a,b\n1,x\n2,y\n", encoding="utf-8")
    out_file = tmp_path / "out.xlsx"
    assert main(["write", str(csv), str(out_file), "--sheet", "Лист1"]) == 0
    assert "Записано 2 строк" in capsys.readouterr().out
    assert len(read_sheet(out_file, sheet="Лист1")) == 2
