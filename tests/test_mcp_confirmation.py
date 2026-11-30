"""检查原生确认框的布局、默认焦点和截止时间。"""
import sys
import unittest
from pathlib import Path
from struct import unpack_from
from threading import Event
from types import SimpleNamespace
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))

import mcp_confirmation as dialog


def _skip_string(data, offset):
    while data[offset:offset + 2] != b"\0\0":
        offset += 2
    return offset + 2


class ConfirmationDialogTest(unittest.TestCase):
    def test_no_is_the_left_and_default_button(self):
        template = dialog._template("导出虚构报表")
        count = unpack_from("<H", template, 8)[0]
        offset = _skip_string(template, _skip_string(template, 22) + 2)
        buttons = []
        for _ in range(count):
            offset = (offset + 3) & ~3
            style, _exstyle, x, _y, _width, _height, identifier, _atom, control = unpack_from(
                "<IIhhhhHHH", template, offset,
            )
            if control == 0x80:
                buttons.append((identifier, x, style & 0xF))
            offset = _skip_string(template, offset + 22) + 2
        self.assertEqual([button[0] for button in buttons], [dialog._NO, dialog._YES])
        self.assertLess(buttons[0][1], buttons[1][1])
        self.assertEqual([button[2] for button in buttons], [1, 0])

    def run_native(self, events, *, timer_available=True):
        clock = 1000
        result = 0
        stopped = Event()

        def end(_window, answer):
            nonlocal result
            result = answer

        def show(_instance, _template, _owner, handler, _param):
            handler(123, dialog._WM_INITDIALOG, 0, 0)
            for elapsed, message, param in events:
                clock_value(elapsed)
                if result:
                    break
                handler(123, message, param, 0)
            return result

        def clock_value(elapsed):
            nonlocal clock
            clock = 1000 + elapsed

        api = SimpleNamespace(
            DialogBoxIndirectParamW=Mock(side_effect=show), GetDlgItem=Mock(return_value=456),
            SetFocus=Mock(), SetTimer=Mock(return_value=1 if timer_available else 0),
            KillTimer=Mock(), EndDialog=Mock(side_effect=end), SetForegroundWindow=Mock(),
        )
        kernel = SimpleNamespace(GetModuleHandleW=Mock(return_value=1))
        with patch.object(dialog.ctypes, "WinDLL", side_effect=[api, kernel]), \
                patch.object(dialog, "monotonic", side_effect=lambda: clock):
            answer = dialog.confirm_on_desktop("导出虚构报表", stopped)
        return answer, api

    def test_native_initial_focus_goes_to_no(self):
        answer, api = self.run_native([(1, dialog._WM_COMMAND, dialog._NO)])
        api.GetDlgItem.assert_called_once_with(123, dialog._NO)
        api.SetFocus.assert_called_once_with(456)
        self.assertEqual(answer, "no")

    def test_confirm_only_before_five_minutes(self):
        answer, _ = self.run_native([(299, dialog._WM_TIMER, 1), (299, dialog._WM_COMMAND, dialog._YES)])
        self.assertEqual(answer, "yes")
        answer, _ = self.run_native([(300, dialog._WM_COMMAND, dialog._YES)])
        self.assertEqual(answer, "timeout")

    def test_idle_and_timer_failure_both_refuse(self):
        answer, _ = self.run_native([(299, dialog._WM_TIMER, 1), (300, dialog._WM_TIMER, 1)])
        self.assertEqual(answer, "timeout")
        answer, _ = self.run_native([], timer_available=False)
        self.assertEqual(answer, "timeout")

    def test_closed_dialog_refuses(self):
        answer, _ = self.run_native([(1, dialog._WM_CLOSE, 0)])
        self.assertEqual(answer, "no")
