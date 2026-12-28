"""Exercise both Windows Script Host architectures against a registered server."""

import os
import socketserver
import subprocess
from email import policy
from email.parser import BytesParser
from pathlib import Path
from queue import Queue
from tempfile import TemporaryDirectory
from threading import Thread


class SMTPHandler(socketserver.StreamRequestHandler):
    def handle(self):
        self.connection.settimeout(15)
        self.wfile.write(b'220 localhost test SMTP\r\n')
        recipients = []
        for line in self.rfile:
            command = line.upper()
            if command.startswith(b'RCPT TO:'):
                recipients.append(line.split(b':', 1)[1].strip().strip(b'<>'))
            elif command == b'DATA\r\n':
                self.wfile.write(b'354 End with a period\r\n')
                data = bytearray()
                for line in self.rfile:
                    if line == b'.\r\n':
                        break
                    data.extend(line[1:] if line.startswith(b'..') else line)
                self.server.messages.put((recipients, bytes(data)))
            self.wfile.write(b'250 OK\r\n')


def main():
    script = Path(__file__).with_name('automation.vbs')
    with TemporaryDirectory() as tmp, socketserver.ThreadingTCPServer(
        ('127.0.0.1', 0), SMTPHandler
    ) as smtp:
        smtp.messages = Queue()
        thread = Thread(target=smtp.serve_forever, daemon=True)
        thread.start()
        try:
            attachment = Path(tmp) / 'test café.txt'
            attachment.write_bytes(b'Attachment bytes.\r\n')
            for system in ('System32', 'SysWOW64'):
                host = Path(os.environ['WINDIR']) / system / 'cscript.exe'
                run = subprocess.run(
                    [host, '//nologo', script, f'127.0.0.1:{smtp.server_address[1]}', attachment],
                    check=True, capture_output=True, text=True, timeout=75,
                )
                expected = ['MLC.Email passed', 'MLC.Email.1 passed']
                assert run.stdout.splitlines() == expected, run.stdout + run.stderr
                for _ in expected:
                    recipients, data = smtp.messages.get(timeout=5)
                    assert set(recipients) == {
                        b'to@example.invalid', b'cc@example.invalid', b'blind@example.invalid',
                    }, recipients
                    message = BytesParser(policy=policy.default).parsebytes(data)
                    assert message['From'].addresses[0].display_name == 'Renée'
                    assert message['Subject'] == 'Hello Renée'
                    assert message['X-MLC-Test'] == 'Renée'
                    assert message['Bcc'] is None
                    alternative, plain, attached = message.iter_parts()
                    generated, html = alternative.iter_parts()
                    assert 'Hello Renée' in generated.get_content()
                    assert '<p>Hello Renée</p>' in html.get_content()
                    assert plain.get_content() == 'plain'
                    assert attached.get_filename() == attachment.name
                    assert attached.get_payload(decode=True) == attachment.read_bytes()
                print(f'{system}: both ProgIDs passed COM and SMTP checks', flush=True)
        finally:
            smtp.shutdown()


if __name__ == '__main__':
    main()
