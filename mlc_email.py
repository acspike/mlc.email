#
# mlc_email.py
# Copyright (c) 2012-2013 Aaron C Spike
#
# Permission is hereby granted, free of charge, to any person obtaining a copy
# of this software and associated documentation files (the "Software"), to deal
# in the Software without restriction, including without limitation the rights
# to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
# copies of the Software, and to permit persons to whom the Software is
# furnished to do so, subject to the following conditions:
#
# The above copyright notice and this permission notice shall be included in
# all copies or substantial portions of the Software.
#
# THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
# IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
# FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
# AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
# LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
# OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
# THE SOFTWARE.
#

import re
import smtplib
from email import encoders, policy
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import COMMASPACE, formataddr, formatdate
from pathlib import Path

import html2text
import pystache


class EmailError(Exception):
    pass


class Email:
    def __init__(self):
        self.From = ''
        self.Subject = ''
        self.To = set()
        self.Cc = set()
        self.Bcc = set()
        self.Headers = {}
        self.Body = []
        self.htmlBody = ''
        self.Files = []
        self.Server = 'localhost'
        self.data = {}

    def setData(self, key, value):
        self.data[key] = value

    def getData(self, key):
        try:
            return self.data[key]
        except KeyError as exc:
            raise EmailError('Template data key not found') from exc

    def clearData(self):
        self.data.clear()

    def setFrom(self, addr, name=""):
        self.From = formataddr((name, addr), charset='utf-8')

    def setSubject(self, subj):
        self.Subject = str(subj)

    def addTo(self, addr):
        self.To.add(str(addr))

    def addCc(self, addr):
        self.Cc.add(str(addr))

    def addBcc(self, addr):
        self.Bcc.add(str(addr))

    def setHeader(self, name, val):
        self.Headers[str(name)] = str(val)

    def addText(self, text):
        self.Body.append(str(text))

    def addHTMLBody(self, html):
        self.htmlBody = html

    def addFile(self, filepath):
        self.Files.append(filepath)

    def setServer(self, server):
        self.Server = str(server)

    def _message(self):
        msg = MIMEMultipart()
        headers = {
            'From': self.From,
            'To': COMMASPACE.join(sorted(self.To)),
            'Date': formatdate(localtime=True),
            'Subject': pystache.render(self.Subject, self.data),
        }
        if self.Cc:
            headers['Cc'] = COMMASPACE.join(sorted(self.Cc))

        custom_headers = [
            (pystache.render(name, self.data), pystache.render(value, self.data))
            for name, value in self.Headers.items()
        ]
        for name, value in [*headers.items(), *custom_headers]:
            if not re.fullmatch(r'[!-9;-~]+', name) or '\r' in value or '\n' in value:
                raise ValueError('Invalid message header')
            if name.lower() != 'bcc':
                msg[name] = policy.SMTP.header_factory(name, value)

        if self.htmlBody:
            inner = MIMEMultipart('alternative')
            html = pystache.render(self.htmlBody, self.data)
            inner.attach(MIMEText(html2text.html2text(html), 'plain'))
            inner.attach(MIMEText(html, 'html'))
            msg.attach(inner)

        msg.attach(MIMEText('\n'.join(self.Body)))
        for template in self.Files:
            filepath = Path(pystache.render(template, self.data))
            try:
                data = filepath.read_bytes()
            except OSError as exc:
                raise EmailError(f'Unable to attach file: {filepath}') from exc
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(data)
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', 'attachment', filename=filepath.name)
            msg.attach(part)
        return msg.as_bytes(policy=policy.SMTP)

    def send(self):
        try:
            message = self._message()
        except EmailError:
            raise
        except Exception as exc:
            raise EmailError('Unable to build message') from exc

        try:
            smtp = smtplib.SMTP(self.Server, timeout=30)
            try:
                smtp.sendmail(self.From, sorted(self.To | self.Cc | self.Bcc), message)
            finally:
                smtp.close()
        except (OSError, ValueError) as exc:
            raise EmailError('Unable to send message') from exc
