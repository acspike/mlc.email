"""Entry point for the Windows local COM server and its registration."""

import subprocess
import sys
import winreg
from ctypes import WinDLL, c_void_p, c_wchar_p
from pathlib import Path

from comtypes import CLSCTX_LOCAL_SERVER, COMObject, hresult
from comtypes.automation import DISPATCH_METHOD, IDispatch, VT_BYREF, VT_ERROR
from comtypes.server import localserver

from mlc_email import Email, EmailError


# Keep the original pywin32 method order and DISPIDs.
METHODS = {
    1000: ('setFrom', 1, 2),
    1001: ('setSubject', 1, 1),
    1002: ('addTo', 1, 1),
    1003: ('addCc', 1, 1),
    1004: ('addBcc', 1, 1),
    1005: ('setHeader', 2, 2),
    1006: ('addText', 1, 1),
    1007: ('addHTMLBody', 1, 1),
    1008: ('addFile', 1, 1),
    1009: ('setServer', 1, 1),
    1010: ('send', 0, 0),
    1011: ('setData', 2, 2),
    1012: ('getData', 1, 1),
    1013: ('clearData', 0, 0),
}
DISPIDS = {name.lower(): dispid for dispid, (name, _, _) in METHODS.items()}
sys_alloc_string = WinDLL('oleaut32').SysAllocString
sys_alloc_string.argtypes = [c_wchar_p]
sys_alloc_string.restype = c_void_p


class EmailServer(COMObject):
    _com_interfaces_ = [IDispatch]
    _reg_progid_ = 'MLC.Email'
    _reg_verprogid_ = 'MLC.Email.1'
    _reg_clsid_ = '{88A05252-816B-4214-AC83-05190632D498}'
    _reg_clsctx_ = CLSCTX_LOCAL_SERVER

    def __init__(self):
        super().__init__()
        self.email = Email()

    def IDispatch_GetIDsOfNames(self, this, iid, names, count, lcid, dispids):
        if count != 1:
            return hresult.DISP_E_UNKNOWNNAME
        dispids[0] = DISPIDS.get(names[0].lower(), -1)
        return hresult.S_OK if dispids[0] != -1 else hresult.DISP_E_UNKNOWNNAME

    def IDispatch_Invoke(self, this, dispid, iid, lcid, flags, params, result, error, arg_error):
        if not flags & DISPATCH_METHOD or dispid not in METHODS:
            return hresult.DISP_E_MEMBERNOTFOUND
        call = params.contents
        if call.cNamedArgs:
            return hresult.DISP_E_NONAMEDARGS
        name, minimum, maximum = METHODS[dispid]
        if not minimum <= call.cArgs <= maximum:
            return hresult.DISP_E_BADPARAMCOUNT

        # Automation delivers positional arguments in reverse order.
        # ByRef variants are input-only for this interface.
        inputs = [call.rgvarg[index] for index in reversed(range(call.cArgs))]
        if name == 'setFrom' and len(inputs) == 2 and inputs[1].vt == VT_ERROR:
            inputs.pop()
        try:
            args = [value[0] if value.vt & VT_BYREF else value.value for value in inputs]
            returned = getattr(self.email, name)(*args)
            if result:
                result[0].value = returned
        except (TypeError, ValueError, NotImplementedError):
            return hresult.DISP_E_TYPEMISMATCH
        except EmailError as exc:
            if error:
                # COM owns the BSTR returned in EXCEPINFO and frees it.
                info = error.contents
                info.scode = hresult.E_FAIL
                description = c_void_p.from_buffer(info, type(info).bstrDescription.offset)
                description.value = sys_alloc_string(str(exc))
            return hresult.DISP_E_EXCEPTION
        return hresult.S_OK


def register(root, remove):
    progid = EmailServer._reg_progid_
    versioned = EmailServer._reg_verprogid_
    clsid = EmailServer._reg_clsid_
    class_key = f'CLSID\\{clsid}'
    command = [sys.executable]
    if not getattr(sys, 'frozen', False):
        command.append(str(Path(__file__).resolve()))
    command = subprocess.list2cmdline(command)
    local_server = f'{class_key}\\LocalServer32'
    entries = {
        class_key: 'MLC Email COM',
        f'{class_key}\\ProgID': versioned,
        f'{class_key}\\VersionIndependentProgID': progid,
        progid: 'MLC Email COM',
        f'{progid}\\CLSID': clsid,
        f'{progid}\\CurVer': versioned,
        versioned: 'MLC Email COM',
        f'{versioned}\\CLSID': clsid,
        local_server: command,
    }
    prefix = 'Software\\Classes\\'
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        if remove:
            try:
                with winreg.OpenKey(root, prefix + local_server, access=winreg.KEY_READ | view) as key:
                    if winreg.QueryValueEx(key, '')[0] != command:
                        continue
            except FileNotFoundError:
                continue
            for path in reversed(entries):
                # ProgIDs are shared between views. Their keys may already be gone.
                try:
                    winreg.DeleteKeyEx(root, prefix + path, view)
                except FileNotFoundError:
                    pass
        else:
            # Clear obsolete registration left by a source installation.
            for old in ('InprocServer32', 'PythonCOM', 'PythonCOMPath', 'PythonCOMPolicy', 'PythonCOMDispatcher'):
                try:
                    winreg.DeleteKeyEx(root, prefix + f'{class_key}\\{old}', view)
                except FileNotFoundError:
                    pass
            for path, value in entries.items():
                with winreg.CreateKeyEx(root, prefix + path, access=winreg.KEY_WRITE | view) as key:
                    winreg.SetValueEx(key, '', 0, winreg.REG_SZ, value)
                    if path == local_server:
                        winreg.SetValueEx(key, 'ServerExecutable', 0, winreg.REG_SZ, sys.executable)


def main():
    args = [arg.lower().lstrip('/-') for arg in sys.argv[1:]]
    if args == ['embedding']:
        localserver.run([EmailServer])
    elif args in (['register'], ['unregister'], ['register', 'user'], ['unregister', 'user']):
        root = winreg.HKEY_CURRENT_USER if args[-1] == 'user' else winreg.HKEY_LOCAL_MACHINE
        try:
            register(root, remove=args[0] == 'unregister')
        except OSError as exc:
            if sys.stderr:
                print(exc, file=sys.stderr)
            return 1
    else:
        sys.exit('Usage: mlc_email /register | /unregister [ /user ]')


if __name__ == '__main__':
    sys.exit(main())
