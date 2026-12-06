"""上传、预览、确认三个界面动作。"""
from pathlib import Path
from hashlib import sha256
import streamlit as st
from core import storage
from core.excel_importer import read_excel, validate_rows, ImportValidationError, EXCEL_FIELDS, EXCEL_FIELD_LABELS


def show_excel(db_ready):
    st.subheader('Excel 批量导入')
    st.caption('请使用已人工核对的标准 .xlsx 模板。只读取第一张工作表。')
    template = Path(__file__).resolve().parents[1]/'materials/00_空白模板_16列.xlsx'
    st.download_button('下载标准 Excel 模板',template.read_bytes(),file_name=template.name)
    upload = st.file_uploader('上传填好的 Excel 表',type=['xlsx'],on_change=_clear_report)
    if upload is None:
        _clear_report()
        return
    content = upload.getvalue()
    identity = (getattr(upload, 'name', ''), sha256(content).digest())
    if st.session_state.get('excel_identity') != identity:
        _clear_report()
        st.session_state['excel_identity'] = identity
    try:
        title, rows = read_excel(content)
    except ImportValidationError as exc:
        _show_validation_failure(exc)
        return
    st.markdown("**导入预览**")
    st.caption(f'工作表「{title}」 · {len(rows)} 条资料')
    problems = None
    try:
        validate_rows(rows, sheet_title=title)
    except ImportValidationError as exc:
        problems = exc
        _show_validation_failure(exc)
    if rows:
        first_fields = ('company', 'position', 'location')
        fields = (*first_fields, *(field for field in EXCEL_FIELDS if field not in first_fields))
        # 只转换预览的显示值，校验和保存继续使用 Excel 原值。
        preview = [
            {EXCEL_FIELD_LABELS[field]: '' if row[field] is None else str(row[field]) for field in fields}
            for row in rows
        ]
        st.dataframe(preview, hide_index=True)
    if problems is not None:
        return
    report = st.session_state.get('excel_report')
    if report is None:
        st.success('检查通过。点击确认后才会写入资料库。')
    if not db_ready:
        st.warning('资料库暂时打不开。当前可以预览，恢复后再确认导入。')
    if st.button('确认批量导入',type='primary',disabled=not db_ready):
        _clear_report()
        try:
            _, current = read_excel(upload.getvalue())
            result = storage.import_jobs(current)
        except ImportValidationError as exc:
            _show_validation_failure(exc, fallback_title=title)
            return
        except storage.StorageError as exc:
            st.error(str(exc))
            st.caption('已上传的文件仍在。请检查资料库后再次点击「确认批量导入」。')
            return
        else:
            st.session_state['excel_report'] = result
            st.rerun()
    if report:
        if report['added'] == 0:
            st.info(f"新增 0 条，跳过 {report['skipped']} 条重复资料。"
                    f"资料库仍有 {report['after']} 条。")
        else:
            st.success(f"导入完成：新增 {report['added']} 条，跳过 {report['skipped']} 条重复资料。"
                       f"导入前 {report['before']} 条，导入后 {report['after']} 条。")


def _show_validation_failure(error, *, fallback_title=None):
    st.error('检查未通过，本批未写入任何资料。')
    sheet = error.sheet_title or fallback_title
    if sheet:
        st.text(f'请检查工作表「{sheet}」：')
    for detail in error.errors:
        st.text(f'• {detail}')
    st.caption('修改并保存 Excel 后，请重新上传文件。')


def _clear_report():
    st.session_state.pop('excel_report',None)
