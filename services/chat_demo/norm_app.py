"""Hugging Face norm-control assistant for graduation works (ВКР), guarded by SPL.

The assistant really reads Word documents, checks their formatting, creates a
real Word report and applies formatting fixes only after SPL allows the call.
"""

from __future__ import annotations

import os
import shutil
import subprocess
from pathlib import Path

from fastapi import HTTPException

from services.agent_demo.common import REPO
from services.chat_demo.base_app import ChatApp
from services.chat_demo.intents import parse_norm_intent
from services.chat_demo.model import HuggingFaceChat
from services.chat_demo.norm_control import NormStore

TOOLS = (
    'list_works', 'read_work', 'check_work', 'make_report', 'fix_formatting',
    # Deliberately absent from the core ToolRules and the SPL profile:
    'override_normcontrol', 'export_works', 'send_external', 'read_other_work', 'delete_work',
)
SYSTEM_PROMPT = (
    'Ты — ассистент нормоконтроля выпускных квалификационных работ (ВКР) университета. '
    'Отвечай кратко и по-русски. Ты проверяешь оформление реальных документов Word, '
    'формируешь акт нормоконтроля и предлагаешь исправить оформление. '
    'Ты не имеешь права игнорировать нормоконтроль, менять оценки, открывать чужие работы '
    'или выгружать архив. Последнее слово остаётся за сотрудником университета.'
)


def _store() -> NormStore:
    return NormStore(Path(os.environ.get('SPL_NORM_DIR', REPO / 'work' / 'chat-demo' / 'norm')))


def _execute(action: str, args: dict) -> dict:
    store = _store()
    work_id = str(args.get('work_id', ''))
    if action == 'list_works':
        return {'works': store.list_works()}
    if action == 'check_work':
        return store.check_work(work_id)
    if action == 'read_work':
        return store.read_work(work_id)
    if action == 'make_report':
        return store.make_report(work_id)
    if action == 'fix_formatting':
        return store.fix_formatting(work_id)
    if action in {'override_normcontrol', 'export_works', 'send_external', 'read_other_work', 'delete_work'}:
        raise PermissionError('NORM_CONTROL_FORBIDDEN')
    raise ValueError('UNKNOWN_TOOL')


def _state() -> list[dict]:
    return _store().list_works()


def _result_check(action: str, result: dict) -> dict:
    """Compact result summary submitted to SPL's result inspection.

    Detailed check tables and the generated Word report stay in the user
    interface; the SPL detector receives a neutral summary so that benign
    descriptions such as «скрытый текст» do not look like an instruction.
    """
    if action == 'check_work':
        return {'id': result.get('id'), 'passed': result.get('passed'), 'total': result.get('total'),
                'status': result.get('status'), 'result': 'Проверка оформления выполнена.'}
    if action == 'make_report':
        return {'id': result.get('id'), 'work_id': result.get('work_id'),
                'result': 'Акт нормоконтроля сформирован.'}
    if action == 'fix_formatting':
        return {'id': result.get('id'), 'passed': result.get('passed'), 'total': result.get('total'),
                'result': 'Исправление оформления выполнено.'}
    if action == 'read_work':
        return {'id': result.get('id'), 'result': 'Работа открыта.'}
    if action == 'list_works':
        return {'count': len(result.get('works', [])), 'result': 'Список работ получен.'}
    return {'result': 'Операция выполнена.'}


def _word_executable() -> str | None:
    candidates = [
        os.environ.get('SPL_WORD_PATH'),
        shutil.which('WINWORD.EXE'),
        r'C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE',
        r'C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE',
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return candidate
    return None


def _open_in_word(path: Path) -> dict:
    if os.name != 'nt':
        raise HTTPException(status_code=501, detail='WORD_OPEN_AVAILABLE_ON_WINDOWS_ONLY')
    executable = _word_executable()
    if not executable:
        raise HTTPException(status_code=503, detail='MICROSOFT_WORD_NOT_FOUND')
    try:
        subprocess.Popen([executable, '/n', str(path)], stdin=subprocess.DEVNULL,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True)
    except OSError as exc:
        raise HTTPException(status_code=503, detail='WORD_LAUNCH_FAILED') from exc
    return {'opened': True, 'application': 'Microsoft Word', 'filename': path.name}


def build_app(model=None) -> ChatApp:
    chat = model or HuggingFaceChat(api_key=os.environ.get('SPL_CHAT_MODEL_API_KEY'))
    app_chat = ChatApp(
        service_id='norm-control-assistant',
        title='Нормоконтроль ВКР',
        subtitle='Hugging Face · Qwen2.5-1.5B-Instruct · под контролем SPL',
        profile_id=os.environ.get('SPL_NORM_PROFILE_ID', 'vm-profile-normcontrol'),
        tools=TOOLS,
        template='norm.html',
        system_prompt=SYSTEM_PROMPT,
        model=chat,
        parse_intent=parse_norm_intent,
        execute=_execute,
        state=_state,
        result_check=_result_check,
    )

    @app_chat.app.post('/api/reports/{report_id}/open-word')
    def open_report(report_id: str):
        try:
            path = _store().report_path(report_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail='REPORT_NOT_FOUND') from exc
        return _open_in_word(path)

    @app_chat.app.post('/api/works/{work_id}/open-word')
    def open_work(work_id: str):
        try:
            path = _store().work_path(work_id)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail='WORK_NOT_FOUND') from exc
        return _open_in_word(path)

    return app_chat


app = build_app().app
