"""COM connection tests with activation and ROT access mocked."""

import os
import threading
import unittest
from unittest.mock import Mock, patch

from inventor import connection as c


def error(code):
    return c.pywintypes.com_error(code, "test", None, None)


class ConnectionTests(unittest.TestCase):
    def setUp(self):
        def start(patcher):
            self.addCleanup(patcher.stop)
            return patcher.start()

        start(patch.dict(os.environ, INVENTOR_MCP_ATTACH_ONLY=""))
        self.lookup = start(patch.object(c.pythoncom, "GetActiveObject"))
        self.launch = start(patch.object(c.win32com.client, "DispatchEx"))
        self.wrap = start(patch.object(c.win32com.client.gencache, "EnsureDispatch"))
        self.dynamic = start(patch.object(c.win32com.client.dynamic, "Dispatch"))
        self.events = start(patch.object(c, "win32event"))
        self.events.WaitForSingleObject.return_value = self.events.WAIT_OBJECT_0
        start(patch.object(c, "win32api"))
        start(patch.object(c, "_launched_app", None))
        self.missing = error(c.winerror.MK_E_UNAVAILABLE)

    def test_running(self):
        self.assertIs(c.get_app(), self.wrap.return_value)
        self.wrap.assert_called_once_with(self.lookup.return_value.QueryInterface.return_value)
        self.launch.assert_not_called()
        self.assertFalse(self.wrap.return_value.Documents.mock_calls)

    def test_attach_only(self):
        os.environ["INVENTOR_MCP_ATTACH_ONLY"] = " Yes "
        self.lookup.side_effect = self.missing
        with self.assertRaisesRegex(RuntimeError, "0x800401E3.*ATTACH_ONLY"):
            c.get_app()
        self.lookup.assert_called_once_with(c.PROG_ID)
        self.events.CreateMutex.assert_not_called()
        self.launch.assert_not_called()

    def test_lookup_denied(self):
        self.lookup.side_effect = error(c.winerror.E_ACCESSDENIED)
        with self.assertRaisesRegex(RuntimeError, "ROT lookup.*0x80070005"):
            c.get_app()
        self.launch.assert_not_called()

    def test_interface_failure_is_not_absence(self):
        self.lookup.return_value.QueryInterface.side_effect = self.missing
        with self.assertRaisesRegex(RuntimeError, "attachment.*0x800401E3"):
            c.get_app()
        self.launch.assert_not_called()

    def test_dynamic_reuses_interface(self):
        self.wrap.side_effect = KeyError("_dispobj_")
        self.assertIs(c.get_app(), self.dynamic.return_value)
        self.dynamic.assert_called_once_with(self.lookup.return_value.QueryInterface.return_value)
        self.launch.assert_not_called()

    def test_other_wrapper_error(self):
        self.wrap.side_effect = KeyError("other")
        with self.assertRaisesRegex(RuntimeError, "attachment.*other"):
            c.get_app()
        self.dynamic.assert_not_called()
        self.launch.assert_not_called()

    def test_dynamic_failure_does_not_launch(self):
        self.wrap.side_effect = KeyError("_dispobj_")
        self.dynamic.side_effect = error(c.winerror.E_ACCESSDENIED)
        with self.assertRaisesRegex(RuntimeError, "attachment.*0x80070005"):
            c.get_app()
        self.launch.assert_not_called()

    def test_another_process_started(self):
        self.lookup.side_effect = [self.missing, Mock()]
        self.assertIs(c.get_app(), self.wrap.return_value)
        self.launch.assert_not_called()

    def test_mutex_timeout(self):
        self.lookup.side_effect = self.missing
        self.events.WaitForSingleObject.return_value = 258
        with self.assertRaisesRegex(RuntimeError, "mutex"):
            c.get_app()
        self.events.ReleaseMutex.assert_not_called()
        c.win32api.CloseHandle.assert_called_once()
        self.launch.assert_not_called()

    def test_default_launch_once(self):
        self.lookup.side_effect = [self.missing, self.missing, Mock()]
        self.assertIs(c.get_app(), self.wrap.return_value)
        self.launch.assert_called_once_with(c.PROG_ID)
        self.wrap.assert_called_once_with(self.launch.return_value._oleobj_)

    def test_launch_failure(self):
        self.lookup.side_effect = self.missing
        self.launch.side_effect = error(-2146959355)
        with self.assertRaisesRegex(RuntimeError, "startup.*0x80080005"):
            c.get_app()
        self.launch.assert_called_once()
        self.events.ReleaseMutex.assert_called_once()

    def test_worker_balances_com(self):
        with patch.object(c.pythoncom, "CoInitializeEx") as init, patch.object(
            c.pythoncom, "CoUninitialize"
        ) as release:
            worker = threading.Thread(target=lambda: (c.get_app(), c.get_app()))
            worker.start()
            worker.join()
            init.assert_called_once()
            release.assert_called_once()
            self.assertEqual(self.lookup.call_count, 2)

    def test_existing_apartment_is_not_released(self):
        with patch.object(
            c.pythoncom, "CoInitializeEx", side_effect=error(c.winerror.RPC_E_CHANGED_MODE)
        ), patch.object(c.pythoncom, "CoUninitialize") as release:
            apartment = c._Apartment()
            del apartment
            release.assert_not_called()
