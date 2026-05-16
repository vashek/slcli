import json
from pathlib import Path

import keyring
import requests
import typer

from html_to_markdown import convert
from save_as_xlsx import SaveAsXlsx, ColumnWidth

USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/146.0.0.0 Safari/537.36 Edg/146.0.0.0"
REFERRER = "https://app.storylane.io/"

SERVICE = "slcli"
USERNAME = "api-key"


def _get_key(override: str | None) -> str:
    if override:
        return override
    key = keyring.get_password(SERVICE, USERNAME)
    if not key:
        key = typer.prompt("Storylane API key", hide_input=True)
        keyring.set_password(SERVICE, USERNAME, key)
    return key


class StorylaneSession(requests.Session):
    def __init__(self, key: str, output_dir: Path | None = None) -> None:
        super().__init__()
        self.output_dir = output_dir
        self.headers.update({
            "User-Agent": USER_AGENT,
            "Referer": REFERRER,
            "Origin": REFERRER,
            "Authorization": f"Bearer {key}",
        })

    def get_json(self, path: str, params=None, save: str = None) -> dict:
        path = path.removeprefix("/")
        result = self.get("https://api.storylane.io/" + path, params=params)
        try:
            result.raise_for_status()
        except requests.HTTPError:
            if result.status_code == 401:
                typer.echo(
                    "Authentication failed. The cached API key may be stale — run `slcli logout` and try again.",
                    err=True,
                )
                raise typer.Exit(code=1)
            raise
        data = result.json()
        if save and self.output_dir is not None:
            (self.output_dir / f"{save}.json").write_text(json.dumps(data, indent=2))
        return data


app = typer.Typer(no_args_is_help=True)


@app.command()
def export(
    project_id: str = typer.Argument(..., help="Storylane project UUID"),
    output_dir: Path = typer.Option(Path("output"), "--output", "-o", help="Directory for JSON dumps"),
    xlsx: Path | None = typer.Option(None, "--xlsx", "-x", help="Path to the output Excel file (default: <output-dir>/texts.xlsx)"),
    key: str | None = typer.Option(None, "--key", help="Override the cached API key (does not write to keyring)"),
):
    """Export the text content of a Storylane demo to an Excel file."""
    output_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = xlsx if xlsx is not None else output_dir / "texts.xlsx"

    s = StorylaneSession(_get_key(key), output_dir)
    project = s.get_json("/api/v1/company/projects/" + project_id, save="project")
    pages = s.get_json("/api/v1/company/pages", params={"project_id": project_id}, save="pages")
    s.get_json(f"/api/v1/company/projects/{project_id}/links", save="links")
    s.get_json(f"/api/v1/company/projects/{project_id}/flowlists", save="flowlists")
    s.get_json(f"/api/v1/company/themes", save="themes")

    texts = []
    for flow in project["project"]["flows"]:
        for widget in flow["widgets"]:
            texts.append({
                "project_id": project_id,
                "flow_name": flow["name"],
                "flow_id": flow["id"],
                "widget_id": widget["id"],
                "cta": widget["cta"],
                "url": next((page["url"] for page in pages["pages"] if page["id"] == widget["page_id"]), None),
                "html_text": widget["options"].get("description", {}).get("value"),
                "text": convert(widget["options"].get("description", {}).get("value") or "").strip(),
            })
    with SaveAsXlsx(xlsx_path, texts, column_order=list(texts[0].keys()) + ["new text"], column_width={
        "flow_name": ColumnWidth.AUTOFIT,
        "project_id": ColumnWidth.HIDE,
        "flow_id": ColumnWidth.HIDE,
        "widget_id": ColumnWidth.HIDE,
        "cta": ColumnWidth.AUTOFIT,
        "url": -10,
    }) as saver:
        # https://xlsxwriter.readthedocs.io/worksheet.html#worksheet-protect
        saver.worksheet.protect("", {
            "format_columns": True,
            "format_rows": True,
            "format_cells": True,
            "sort": True,
            "autofilter": True,
            "delete_columns": True,
            "delete_rows": True,
            "insert_columns": True,
            "insert_rows": True,
        })
        saver.worksheet.unprotect_range(saver.column_ref("new text"))


@app.command()
def logout():
    """Clear the cached Storylane API key."""
    try:
        keyring.delete_password(SERVICE, USERNAME)
        typer.echo("Cached API key cleared.")
    except keyring.errors.PasswordDeleteError:
        typer.echo("No cached API key to clear.")


if __name__ == "__main__":
    app()
