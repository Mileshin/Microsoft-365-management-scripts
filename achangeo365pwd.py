# -*- coding: utf-8 -*-
# Runs changepasswords.ps1 on a Windows host over SSH.
# Usage: achangeo365pwd.py <UPN> <password>
# Works with Python 2 (also old 2.4/2.5: no print_function, no bytes) and Python 3.

import base64
import os
import re
import sys

import paramiko

# Remote host and account come from the environment, the host key must already be known
# (ssh-keyscan / a previous interactive ssh login adds it to known_hosts).
REMOTE_SCRIPT = os.environ.get("M365_REMOTE_PASSWORD_SCRIPT", u"C:\\taskscheduller\\changepasswords.ps1")

# The UPN may be built from data a user chooses (e.g. an alias), so the arguments must never become
# part of the remote command line as plain text: cmd.exe / PowerShell would run injected code
# (e.g. alias "a;Remove-Item ...;#"). They are validated and passed inside -EncodedCommand
# (base64 of UTF-16LE text), which contains only [A-Za-z0-9+/=].
PASSWORD_RE = re.compile(r'^[\x21-\x7e]+$')   # printable ASCII without spaces

try:
    TEXT_TYPE = unicode   # Python 2
except NameError:
    TEXT_TYPE = str       # Python 3


def to_text(value):
    if isinstance(value, TEXT_TYPE):
        return value
    return value.decode('utf-8')


def ps_quote(value):
    # PowerShell single-quoted string: only ' is special (it is doubled). The arguments are
    # ASCII-only (checked by the regexes), so typographic quotes, which PowerShell also treats
    # as quotes, cannot appear.
    return u"'" + value.replace(u"'", u"''") + u"'"


def build_command(upn, password, domain, script=REMOTE_SCRIPT):
    upn = to_text(upn)
    password = to_text(password)
    upn_re = re.compile(r'^[A-Za-z0-9._-]+@' + re.escape(to_text(domain)) + r'$')
    if not upn_re.match(upn) or not PASSWORD_RE.match(password):
        raise ValueError('invalid arguments')
    ps = u"& %s -UPN %s -Password %s" % (ps_quote(to_text(script)), ps_quote(upn), ps_quote(password))
    encoded = base64.b64encode(ps.encode('utf-16-le')).decode('ascii')
    ##Supported -OutputFormat Text, XML, none
    return u"powershell -InputFormat none -OutputFormat TEXT -EncodedCommand " + encoded


def main():
    if len(sys.argv) != 3:
        print("Error: invalid arguments")
        return
    host = os.environ["M365_REMOTE_HOST"]
    username = os.environ["M365_REMOTE_USERNAME"]
    domain = os.environ["M365_UPN_DOMAIN"]
    try:
        cmd = build_command(sys.argv[1], sys.argv[2], domain)
    except ValueError:
        print("Error: invalid arguments")
        return

    ssh = paramiko.SSHClient()
    ssh.load_system_host_keys()
    ssh.connect(hostname=host, username=username)
    try:
        stdin, stdout, stderr = ssh.exec_command(cmd)
        message = stdout.read()
    finally:
        ssh.close()
    if not isinstance(message, str):   # Python 3: bytes -> text (Python 2: str is already bytes)
        message = message.decode("utf-8", "replace")
    if "Success" in message:
        print("Success")
    else:
        print(message)


if __name__ == '__main__':
    main()
