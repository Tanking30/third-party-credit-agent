"""Data input/output helpers."""

from __future__ import annotations

import configparser
from pathlib import Path
from typing import Any

import pandas as pd

from .config import ConfigError, resolve_path
from .progress import progress


def ensure_dir(path: str | Path) -> Path:
    """Create and return a directory."""
    directory = Path(path)
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def read_table(config: dict[str, Any], source: dict[str, Any]) -> pd.DataFrame:
    """Read a table from csv, excel, parquet, feather, or MaxCompute."""
    source_type = source.get("type", "csv").lower()
    if source_type in {"csv", "file"}:
        path = resolve_path(config, source["path"])
        progress(f"读取 CSV 数据: {path}")
        return pd.read_csv(path, encoding=source.get("encoding", "utf-8"))
    if source_type == "excel":
        path = resolve_path(config, source["path"])
        progress(f"读取 Excel 数据: {path}")
        return pd.read_excel(path, sheet_name=source.get("sheet_name", 0))
    if source_type == "parquet":
        path = resolve_path(config, source["path"])
        progress(f"读取 Parquet 数据: {path}")
        return pd.read_parquet(path)
    if source_type == "feather":
        path = resolve_path(config, source["path"])
        progress(f"读取 Feather 数据: {path}")
        return pd.read_feather(path)
    if source_type in {"odps", "maxcompute"}:
        return _read_odps_table(config, source)
    if source_type == "none":
        return pd.DataFrame()
    raise ConfigError(f"Unsupported data source type: {source_type}")


def _read_odps_table(config: dict[str, Any], source: dict[str, Any]) -> pd.DataFrame:
    """Read a MaxCompute table through PyODPS."""
    try:
        from odps import ODPS
    except ImportError as exc:
        raise ConfigError("PyODPS is required for data source type 'odps'.") from exc

    cfg_path = resolve_path(config, source.get("config", "odps_config.ini"))
    cfg = configparser.ConfigParser()
    cfg.read(cfg_path, encoding="utf-8")
    if "settings" not in cfg:
        raise ConfigError(f"ODPS config missing [settings]: {cfg_path}")
    settings = cfg["settings"]

    table = source["table"]
    project = source.get("project")
    if "." in table:
        table_project, table_name = table.split(".", 1)
        if not project:
            project = table_project
        elif project == table_project:
            table = table_name
    project = project or settings.get("project_name")
    odps = ODPS(
        settings.get("access_id").strip(),
        settings.get("access_key").strip(),
        project=project.strip() if project else None,
        endpoint=settings.get("end_point").strip(),
    )

    full_table_name = f"{project}.`{table}`" if project else f"`{table}`"
    columns = source.get("columns")
    if columns:
        select_cols = ", ".join(_quote_odps_identifier(col) for col in columns)
    else:
        select_cols = "*"
    sql = f"select {select_cols} from {full_table_name}"
    if source.get("where"):
        sql += f" where {source['where']}"
    if source.get("limit"):
        sql += f" limit {int(source['limit'])}"

    progress(
        f"提交 MaxCompute 取数任务: {full_table_name}, "
        f"columns={len(columns) if columns else '*'}"
    )
    instance = odps.execute_sql(sql)
    progress("MaxCompute SQL 执行完成，开始下载结果")
    with instance.open_reader(tunnel=True) as reader:
        if hasattr(reader, "to_pandas"):
            data = reader.to_pandas()
            progress(f"MaxCompute 数据下载完成: rows={len(data)}, cols={len(data.columns)}")
            return data
        rows = [record.values for record in reader]
        names = columns or [col.name for col in odps.get_table(table, project=project).schema.columns]
        data = pd.DataFrame(rows, columns=names)
        progress(f"MaxCompute 数据下载完成: rows={len(data)}, cols={len(data.columns)}")
        return data


def _quote_odps_identifier(identifier: str) -> str:
    if identifier == "*":
        return identifier
    return f"`{identifier}`"


def read_many_tables(
    config: dict[str, Any], source: dict[str, Any]
) -> pd.DataFrame:
    """Read one or multiple third-party files and concatenate columns."""
    files = source.get("files")
    if not files:
        return read_table(config, source)

    frames: list[pd.DataFrame] = []
    for item in files:
        item_source = dict(source)
        if isinstance(item, dict):
            item_source.update(item)
        else:
            item_source["path"] = item
        item_source.pop("files", None)
        frames.append(read_table(config, item_source))
    if not frames:
        return pd.DataFrame()
    return pd.concat(frames, axis=1)


def write_table(df: pd.DataFrame, path: str | Path) -> Path:
    """Write a dataframe according to file extension."""
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    suffix = output.suffix.lower()
    if suffix == ".csv":
        df.to_csv(output, index=False, encoding="utf-8-sig")
    elif suffix == ".xlsx":
        df.to_excel(output, index=False)
    elif suffix == ".parquet":
        df.to_parquet(output, index=False)
    else:
        raise ConfigError(f"Unsupported output table suffix: {suffix}")
    return output
