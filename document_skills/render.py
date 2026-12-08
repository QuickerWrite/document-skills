"""Stateless Office rendering, shared by the standalone worker and queue adapter."""

import os, re, shutil, signal, subprocess, tempfile, time, zipfile
from pathlib import Path
from io import BytesIO
from defusedxml import ElementTree

MAX_BYTES = 80 * 1024 * 1024
MAX_PAGES = 200


class RenderCancelled(Exception):
    pass


def _bounded_bytes(data: bytes) -> bytes:
    if not data or len(data) > MAX_BYTES:
        raise ValueError("文档为空或超过 80 MB 处理限制")
    return data


def _guard_word_fields(root) -> None:
    """Field instructions can fetch files or invoke DDE without relationships.

    Word commonly splits an instruction across runs, so checking individual
    instrText nodes misses e.g. INCLUDE + TEXT. Never send those fields to LO.
    """
    namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    stack, instructions, detached = [], [], []
    for node in root.iter():
        if node.tag in {namespace + "altChunk", namespace + "object", namespace + "control"}:
            raise ValueError("不处理包含活动嵌入内容的 Word 文件")
        if node.tag == namespace + "fldSimple":
            instructions.append(node.get(namespace + "instr", ""))
        elif node.tag == namespace + "fldChar":
            kind = node.get(namespace + "fldCharType")
            if kind == "begin":
                stack.append([])
            elif kind == "end":
                if not stack:
                    raise ValueError("Word 字段结构不完整")
                instructions.append("".join(stack.pop()))
        elif node.tag == namespace + "instrText":
            (stack[-1] if stack else detached).append(node.text or "")
    if stack:
        raise ValueError("Word 字段结构不完整")
    instructions.append("".join(detached))
    for instruction in instructions:
        if re.match(r"\s*(?:DDEAUTO|DDE|INCLUDETEXT|INCLUDEPICTURE|LINK|DATABASE|IMPORT|RD)\b", instruction, re.I):
            raise ValueError("不处理会访问外部网络、文件或程序的 Word 字段")


def _read_zip_member_bounded(
    package: zipfile.ZipFile,
    part: zipfile.ZipInfo,
    *,
    max_member_bytes: int,
    remaining_total_bytes: int,
    keep_bytes: bool,
) -> tuple[bytes, int]:
    """按块解压并强制校验真实解压字节数，防止伪造 ZipInfo.file_size 的解压炸弹。"""
    cap = min(max_member_bytes, remaining_total_bytes)
    chunks: list[bytes] = []
    total = 0
    with package.open(part) as stream:
        while True:
            chunk = stream.read(65536)
            if not chunk:
                break
            total += len(chunk)
            if total > cap:
                raise ValueError("Office 文档解压后过大")
            if keep_bytes:
                chunks.append(chunk)
    return (b"".join(chunks) if keep_bytes else b""), total


def _guard_ooxml(data: bytes) -> None:
    """在 LO 打开之前拒绝解压炸弹、宏和链接资源。"""
    _bounded_bytes(data)
    max_total_bytes = 250 * 1024 * 1024
    max_member_bytes = 50 * 1024 * 1024
    try:
        with zipfile.ZipFile(BytesIO(data)) as package:
            parts = package.infolist()
            if (
                len(parts) > 12000
                or sum(item.file_size for item in parts) > max_total_bytes
            ):
                raise ValueError("Office 文档解压后过大")
            names = [item.filename for item in parts]
            if len(names) != len(set(names)):
                raise ValueError("Duplicate ZIP members are not supported")
            if "[Content_Types].xml" not in names:
                raise ValueError("Missing OOXML content types")
            actual_total_bytes = 0
            for part in parts:
                name = part.filename.lower()
                if (
                    name.startswith("/")
                    or "\\" in name
                    or ".." in name.split("/")
                    or part.flag_bits & 1
                ):
                    raise ValueError("Unsafe ZIP member")
                if any(
                    marker in name
                    for marker in ("/embeddings/", "/activex/", "_xmlsignatures/")
                ):
                    raise ValueError(
                        "Embedded objects, ActiveX and signatures are unsupported"
                    )
                if part.file_size > max_member_bytes:
                    raise ValueError("Office 文档包含超大内部资源")
                if (
                    "vbaproject" in name
                    or name == "xl/connections.xml"
                    or name.startswith(
                        (
                            "xl/externallinks/",
                            "xl/macrosheets/",
                            "xl/dialogsheets/",
                            "xl/querytables/",
                        )
                    )
                ):
                    raise ValueError("不处理包含宏或外部工作簿链接的 Office 文件")
                needs_xml = name.endswith(".rels") or name.endswith(".xml")
                member_bytes, member_size = _read_zip_member_bounded(
                    package,
                    part,
                    max_member_bytes=max_member_bytes,
                    remaining_total_bytes=max_total_bytes - actual_total_bytes,
                    keep_bytes=needs_xml,
                )
                actual_total_bytes += member_size
                if name.endswith(".rels"):
                    root = ElementTree.fromstring(member_bytes)
                    for rel in root:
                        if rel.get("TargetMode") == "External" and not rel.get(
                            "Type", ""
                        ).endswith("/hyperlink"):
                            raise ValueError("请先将文档外部引用资源嵌入文件后再转换")
                if name.endswith(".xml"):
                    root = ElementTree.fromstring(member_bytes)
                    root_ns = root.tag.split("}", 1)[0][1:] if root.tag.startswith("{") else ""
                    is_word_xml = name.startswith("word/") or "wordprocessingml" in root_ns.lower()
                    is_sheet_xml = name.startswith("xl/") or "spreadsheetml" in root_ns.lower()
                    if is_word_xml:
                        _guard_word_fields(root)
                    for node in root.iter():
                        if name == "[content_types].xml" and any(
                            marker in node.get("ContentType", "").lower()
                            for marker in (
                                "macroenabled",
                                "macrosheet",
                                "vbaproject",
                                "activex",
                                "connections+xml",
                                "externallink+xml",
                                "querytable+xml",
                                "dialogsheet+xml",
                            )
                        ):
                            raise ValueError(
                                "Macro-enabled or externally linked Office packages are unsupported"
                            )
                        node_ns = node.tag.split("}", 1)[0][1:] if node.tag.startswith("{") else ""
                        if (is_sheet_xml or "spreadsheetml" in node_ns.lower()) and node.tag.rsplit("}", 1)[-1] in {
                            "f",
                            "definedName",
                            "formula",
                            "formula1",
                            "formula2",
                        }:
                            _check_formula("=" + (node.text or ""))
    except zipfile.BadZipFile as exc:
        raise ValueError("Office 文件不是有效的 OOXML 压缩包") from exc


def _check_formula(value: str) -> None:
    if not isinstance(value, str) or not value.startswith("=") or len(value) > 8192:
        raise ValueError("公式必须以 = 开头，且不能超过 8192 字符")
    if (
        re.search(
            r"(?:WEBSERVICE|FILTERXML|RTD|DDE|CALL|REGISTER(?:\.ID)?|EXEC|HYPERLINK|IMAGE|IMPORTDATA|IMPORTXML)\s*\(",
            value,
            re.I,
        )
        or "|" in value
        or re.search(r"\[[^]]+\].*!", value)
    ):
        raise ValueError("不允许访问外部网络、文件或执行程序的公式")


def _convert_office(
    data: bytes, extension: str, cancelled=lambda: False, output_format="pdf"
) -> bytes:
    if extension not in {".docx", ".pptx", ".xlsx"}:
        raise ValueError("Unsupported Office format")
    _guard_ooxml(data)
    binary = (
        os.environ.get("LIBREOFFICE_BIN", "").strip()
        or shutil.which("libreoffice")
        or shutil.which("soffice")
    )
    if not binary:
        raise RuntimeError("Office PDF 转换引擎未安装，未生成转换结果")
    with tempfile.TemporaryDirectory(prefix="qw-office-convert-") as temporary:
        folder = Path(temporary)
        source = folder / ("source" + extension)
        source.write_bytes(data)
        profile = folder / "profile"
        (profile / "user").mkdir(parents=True)
        (profile / "user" / "registrymodifications.xcu").write_text(
            '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry">'
            '<item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>'
            '<item oor:path="/org.openoffice.Office.Common/Load"><prop oor:name="UpdateDocMode" oor:op="fuse"><value>0</value></prop></item>'
            "</oor:items>",
            encoding="utf-8",
        )
        (folder / "out").mkdir()
        command = [
            str(binary),
            "-env:UserInstallation=" + profile.as_uri(),
            "--headless",
            "--nologo",
            "--nodefault",
            "--nolockcheck",
            "--norestore",
            "--convert-to",
            output_format,
            "--outdir",
            str(folder / "out"),
            str(source),
        ]
        # Command arguments are fixed and every path points into this task's
        # freshly-created private directory; shell execution is never used.
        process = subprocess.Popen(
            command,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            start_new_session=True,
        )  # nosec B603
        start = time.monotonic()
        try:
            while True:
                try:
                    _, error = process.communicate(timeout=0.5)
                    break
                except subprocess.TimeoutExpired:
                    if cancelled():
                        raise RenderCancelled("Office conversion cancelled")
                    if time.monotonic() - start > 180:
                        raise RuntimeError("Office PDF 转换超时，未交付不完整文件")
            target = folder / "out" / ("source." + output_format)
            if process.returncode != 0 or not target.is_file():
                raise RuntimeError("Office PDF 转换失败，请检查文档或转换引擎")
            with target.open("rb") as stream:
                output = _bounded_bytes(stream.read(MAX_BYTES + 1))
            if output_format == "xlsx":
                _guard_ooxml(output)
            elif not output.startswith(b"%PDF-"):
                raise RuntimeError("转换引擎未返回有效 PDF")
            return output
        finally:
            if process.poll() is None:
                try:
                    os.killpg(process.pid, signal.SIGKILL)
                except ProcessLookupError:
                    pass
                process.communicate()


def _pdf_document(data: bytes):
    import pypdfium2 as pdfium

    document = pdfium.PdfDocument(_bounded_bytes(data))
    if not 1 <= len(document) <= MAX_PAGES:
        document.close()
        raise ValueError(f"PDF 必须为 1 至 {MAX_PAGES} 页")
    return document


def _page_png(document, number: int, width: int = 1000) -> tuple[bytes, float, float]:
    if (
        type(number) is not int
        or not 1 <= number <= len(document)
        or not 64 <= width <= 4096
    ):
        raise ValueError("Invalid page or preview width (64..4096)")
    page = document[number - 1]
    try:
        page_width, page_height = page.get_size()
        bitmap = page.render(
            scale=min(width / max(page_width, 1), 1800 / max(page_height, 1))
        )
        try:
            image = bitmap.to_pil()
            output = BytesIO()
            image.save(output, format="PNG")
            return output.getvalue(), page_width, page_height
        finally:
            bitmap.close()
    finally:
        page.close()


def _libreoffice_pdf(data: bytes, extension: str, cancelled=lambda: False) -> bytes:
    return _convert_office(data, extension, cancelled)


def recalculate_xlsx(data: bytes, cancelled=lambda: False) -> bytes:
    """Re-save through LibreOffice. May change unsupported Excel features; keep source."""
    return _convert_office(data, ".xlsx", cancelled, output_format="xlsx")
