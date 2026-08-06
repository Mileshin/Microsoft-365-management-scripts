# -*- coding: utf-8 -*-
import os
import sys

import paramiko

host = os.environ["M365_REMOTE_HOST"]
username = os.environ["M365_REMOTE_USERNAME"]
ssh = paramiko.SSHClient()
ssh.load_system_host_keys()
ssh.connect(hostname=host, username=username)
##Supported -OutputFormat Text, XML, none
cmd = "powershell -InputFormat none -OutputFormat TEXT C:\\taskscheduller\\changepasswords.ps1 "+sys.argv[1] + " " +sys.argv[2]
stdin, stdout, stderr = ssh.exec_command(cmd)
#print stdout.read()
message = stdout.read()
if b"Success" in message:
        print("Success")
else:
        print(message.decode("utf-8", errors="replace"))
