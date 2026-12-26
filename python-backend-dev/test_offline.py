"""Imported first by every test: tests use synthetic data only and never reach a real tenant.

Connections other than to this computer are refused, and PowerShell runs behind nextjs-frontend/tests/offline.ps1, which
refuses the real Microsoft 365 modules and the network. Real settings, .env files and the user's profile stay out of reach.
"""
import asyncio
import atexit
import base64
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

try:
    import dotenv
except ImportError:
    dotenv = None

HERE = Path(__file__).resolve().parent
GUARD = HERE.parent / "nextjs-frontend" / "tests" / "offline.ps1"

# The same names as in nextjs-frontend/tests/offline.mjs.
PRIVATE = re.compile(r"SECRET|TOKEN|PASSW|CREDENTIAL|THUMBPRINT|CONNECTION_?STRING|API_?KEY|_KEY(_|$)|^(AZURE|COSMOS|OPENAI|AGENT"
                     r"|ENTRA|INTUNE|EXCHANGE|DEFENDER|PURVIEW|ALERT_POLICY|SHAREPOINT|TEAMS|M365|NEXTAUTH|NEXT_PUBLIC|MSAL|MSI"
                     r"|IDENTITY)_", re.I)

if not hasattr(socket.socket, "offline"):
    _connect, _connect_ex, _start = socket.socket.connect, socket.socket.connect_ex, subprocess.Popen.__init__
    for _name in [name for name in os.environ if PRIVATE.search(name)]:
        del os.environ[_name]
    # load_dotenv() looks for a .env file in the parent folders too.
    if dotenv:
        dotenv.load_dotenv = dotenv.main.load_dotenv = lambda *args, **kwargs: False
    _profile = tempfile.mkdtemp(prefix="offline-profile-")
    atexit.register(shutil.rmtree, _profile, True)

    def _local(host):
        return host in (None, "", "localhost", "127.0.0.1", "::1", b"localhost", b"127.0.0.1")

    def _checked(call):
        def connect(self, *args):
            address = args[-1]
            if isinstance(address, tuple) and not _local(address[0]):
                raise RuntimeError(f"Tests are offline: a connection to {address[0]} was refused.")
            return call(self, *args)
        return connect

    def _local_only(lookup):
        def checked(host, *args, **kwargs):
            if not _local(host):
                raise RuntimeError(f"Tests are offline: a DNS request for {host} was refused.")
            return lookup(host, *args, **kwargs)
        return checked

    def _refused(*args, **kwargs):
        raise RuntimeError("Tests are offline: a UDP message was refused.")

    def _guarded_environment(given):
        """An empty profile instead of the user's; a folder that the test chose itself stays."""
        env = dict(os.environ if given is None else given)
        for name, folder in (("USERPROFILE", ""), ("HOME", ""), ("APPDATA", "AppData/Roaming"), ("LOCALAPPDATA", "AppData/Local")):
            for key in [key for key in env if key.upper() == name and env[key] == os.environ.get(key)]:
                env[key] = str(Path(_profile, folder))
                os.makedirs(env[key], exist_ok=True)
        env["PSModuleAnalysisCachePath"] = str(Path(tempfile.gettempdir(), "offline-module-index"))
        return env

    def _popen(self, args, *rest, **kwargs):
        program = Path(str(args if isinstance(args, str) else args[0])).stem.lower()
        if program in ("powershell", "pwsh"):
            if isinstance(args, str) or not {"-File", "-EncodedCommand"} & set(args):
                raise RuntimeError("Tests are offline: start PowerShell with -File or -EncodedCommand.")
            args = list(args)
            if len(rest) > 9:
                raise RuntimeError("Tests are offline: pass the environment of PowerShell by name.")
            kwargs["env"] = _guarded_environment(kwargs.get("env"))
            if "-File" in args:
                args.insert(args.index("-File") + 1, str(GUARD))
            else:
                index = args.index("-EncodedCommand") + 1
                guard = str(GUARD).replace("'", "''")
                command = f". ([ScriptBlock]::Create([IO.File]::ReadAllText('{guard}')))\n" \
                    + base64.b64decode(args[index]).decode("utf-16le")
                args[index] = base64.b64encode(command.encode("utf-16le")).decode("ascii")
        _start(self, args, *rest, **kwargs)

    socket.socket.connect, socket.socket.connect_ex = _checked(_connect), _checked(_connect_ex)
    for _name in ("getaddrinfo", "gethostbyname", "gethostbyname_ex", "gethostbyaddr"):
        setattr(socket, _name, _local_only(getattr(socket, _name)))
    subprocess.Popen.__init__, socket.socket.sendto, socket.socket.offline = _popen, _refused, True
    if sys.platform == "win32":  # asyncio connects without socket.connect here
        asyncio.IocpProactor.connect = _checked(asyncio.IocpProactor.connect)


class Offline(unittest.TestCase):
    def test_every_test_module_loads_the_guard_first(self):
        for file in sorted(HERE.glob("test_*.py")):
            if file.name != Path(__file__).name:
                first = re.search(r"^(?:import|from) .*$", file.read_text(encoding="utf-8-sig"), re.M).group()
                self.assertTrue(first.startswith("import test_offline"), file.name)

    def test_other_computers_are_refused(self):
        with self.assertRaisesRegex(RuntimeError, "Tests are offline"):
            socket.create_connection(("login.microsoftonline.com", 443), 5)
        with socket.socket() as connection, self.assertRaisesRegex(RuntimeError, "Tests are offline"):
            connection.connect(("192.0.2.1", 443))
        with self.assertRaisesRegex(RuntimeError, "Tests are offline"):
            asyncio.run(asyncio.open_connection("192.0.2.1", 443))
        with socket.socket(type=socket.SOCK_DGRAM) as message, self.assertRaisesRegex(RuntimeError, "Tests are offline"):
            message.sendto(b"x", ("192.0.2.1", 53))
        with self.assertRaisesRegex(RuntimeError, "Tests are offline"):
            socket.gethostbyname("login.microsoftonline.com")
        self.assertTrue(socket.getfqdn("127.0.0.1"))  # Python's own web server asks for it

    def test_no_real_setting_reaches_a_test(self):
        names = ("COSMOS_DB_KEY", "ENTRA_RENDER_SECRET", "AZURE_CLIENT_SECRET", "AGENT_OPENAI_KEY", "NEXTAUTH_SECRET")
        with tempfile.TemporaryDirectory() as folder:
            Path(folder, ".env").write_text("FROM_FILE=synthetic\n", encoding="utf-8")
            program = (f"import sys; sys.path.insert(0, {str(HERE)!r}); import test_offline as guard, os; "
                       f"load = guard.dotenv.load_dotenv if guard.dotenv else str; load(); load('.env'); print([n for n in {names + ('FROM_FILE',)!r} if n in os.environ])")
            run = subprocess.run([sys.executable, "-c", program], capture_output=True, text=True, timeout=60, cwd=folder,
                                 env={**os.environ, **dict.fromkeys(names, "synthetic")})
        self.assertEqual(run.stdout.strip(), "[]", run.stderr)

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is unavailable")
    def test_powershell_has_no_real_module_and_no_network(self):
        check = """$found = @('ExchangeOnlineManagement','MicrosoftTeams','PnP.PowerShell' | Where-Object { Get-Module -ListAvailable -Name $_ })
$reached = $true
try { $null = Invoke-WebRequest -Uri 'https://login.microsoftonline.com/' -UseBasicParsing -TimeoutSec 10 } catch { $reached = $false }
Write-Output ('modules=' + $found.Count + ' reached=' + $reached + ' profile=' + ($env:USERPROFILE -match 'offline-profile-'))
$env:PSModulePath = [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), 'PowerShell', 'Modules')
Import-Module Offline.Real
Write-Output 'continued'"""
        encoded = base64.b64encode(check.encode("utf-16le")).decode("ascii")
        run = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
                             capture_output=True, text=True, timeout=60)
        self.assertEqual((run.stdout.strip(), run.returncode), ("modules=0 reached=False profile=True", 97), run.stderr)


if __name__ == "__main__":
    unittest.main()
