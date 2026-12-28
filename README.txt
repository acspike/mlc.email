MLC Email COM
=============

MLC Email COM sends text and HTML email with Mustache templates and attachments
from applications such as Access, VBA, and VBScript.

Install
-------

Run the versioned MLCEmailCOMInstaller-*-x64.exe from dist on Windows x64. Setup requires administrator
rights and includes the Python runtime. If Windows Settings lists the legacy
32-bit MLC Email COM installer, uninstall that version before installing this one.
Close applications using the COM server before upgrading or uninstalling.
For unattended setup or removal, pass /S to the installer or uninstaller.

The native x64 server is out of process. The 32-bit and 64-bit clients use the
same MLC.Email and MLC.Email.1 ProgIDs and the same CLSID.

VBScript can pass variables directly:

    Set mail = CreateObject("MLC.Email.1")
    sender = "sender@example.com"
    recipient = "recipient@example.com"
    mail.setFrom sender
    mail.addTo recipient
    mail.setServer "localhost"
    mail.setSubject "Hello {{name}}"
    mail.setData "name", "Renée"
    mail.addText "Plain text"
    mail.addHTMLBody "<p>Hello {{name}}</p>"
    mail.send

setServer accepts a host or host:port. Use a trusted SMTP relay that accepts
unauthenticated connections. The component uses plain SMTP.

Pass a full path to addFile. For example, test_email.vbs attaches itself with
addFile WScript.ScriptFullName. The COM server runs in a separate process, so
relative paths are resolved against the server's working directory.

Build
-----

Use CPython 3.14 x64 and NSIS 3.13 on Windows. From this directory in PowerShell:

    py -3.14 -m venv build\venv
    .\build\venv\Scripts\python.exe -m pip install -r requirements-build.txt
    .\build.ps1 -Makensis 'C:\path\to\makensis.exe'

The result is dist\MLCEmailCOMInstaller-1.0.0-x64.exe for version 1.0.0. PyInstaller packages the
server and its runtime in dist\mlc_email. Keep that whole folder together if
running the executable without the installer.

Test
----

On an account without an existing MLC Email COM registration, test automatic
activation from 32-bit and 64-bit VBScript and send only to a loopback SMTP sink:

    $python = '.\build\venv\Scripts\python.exe'
    & $python server.py /register /user
    try { & $python tests\smoke.py }
    finally { & $python server.py /unregister /user }

Run those commands from a standard, non-elevated PowerShell session. To test
the packaged server, use dist\mlc_email\mlc_email.exe with the same registration
switches and wait for the registration process to finish before running the test.

To test setup, an in-place upgrade, and removal, run this command from an
administrator PowerShell session on a clean Windows test machine:

    .\tests\installer.ps1 -Installer .\dist\MLCEmailCOMInstaller-1.0.0-x64.exe -Python .\build\venv\Scripts\python.exe

Project license: MIT. Third-party notices accompany the installed application.
