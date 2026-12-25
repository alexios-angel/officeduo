"""A very small Word, Excel and PowerPoint, as pywin32 shows them. It knows only what tests ask."""

import shutil
import types
from pathlib import Path


class ComError(Exception):
    """pywin32's own error: a number, words, and the facts that the program gave."""

    def __init__(self, said):
        super().__init__(-2147352567, "Exception occurred.", (0, "Word", said, None, 0, 0), None)
        self.hresult, self.strerror, self.excepinfo = self.args[:3]


class Gone:
    """What is left of a program or a document after a crash: each question fails."""

    def __getattr__(self, name):
        error = ComError("")
        error.hresult, error.strerror = -2147023174, "The RPC server is unavailable."
        raise error


class Document:
    def __init__(self, app, path=""):
        self.Application, self.FullName = app, path
        self.Saved, self.ActiveWindow = True, types.SimpleNamespace(Hwnd=app.number)
        self.ReadOnly, self.writes = False, b""

    def SaveAs(self, path, number, *how):
        Path(path).write_bytes(self.writes)
        self.FullName, self.number = path, number

    SaveAs2 = SaveAs

    def Close(self, *how):
        assert how in ((), (0,), (False,))  # never save
        self.Application.open.remove(self)


class Documents:
    def __init__(self, app):
        self.app = app

    def __iter__(self):
        return iter(list(self.app.open))

    def Add(self, *how):
        self.app.open.append(Document(self.app))
        return self.app.open[-1]

    def Open(self, path, *how):
        self.app.opened_with.append((path, how, self.app.AutomationSecurity))
        if "broken" in path:
            raise ComError("The file is\r\ncorrupt.")
        self.app.open.append(Document(self.app, path))
        return self.app.open[-1]


class App:
    def __init__(self, name, number):
        self.Name, self.number, self.Hwnd = f"Microsoft {name}", number, number
        self.open, self.opened_with, self.seen = [], [], []
        self.Documents = self.Workbooks = self.Presentations = Documents(self)
        self.ProtectedViewWindows = Windows()
        self.Options = types.SimpleNamespace(UpdateLinksAtOpen=True)
        self.AutomationSecurity, self.Visible, self.DisplayAlerts = 1, True, True
        self.has_quit = False

    def Quit(self):
        self.has_quit = True


class Windows(list):
    @property
    def Count(self):
        return len(self)


class Desktop:
    """The programs that run. What the user has open is put in `users` by name."""

    def __init__(self):
        self.users, self.started = {}, []

    def DispatchEx(self, name):
        name = name.removesuffix(".Application")
        if name == "PowerPoint" and name in self.users:
            return self.users[name]
        self.started.append(App(name, 100 + len(self.started)))
        return self.started[-1]

    def GetActiveObject(self, name):
        name = name.removesuffix(".Application")
        if name not in self.users:
            raise ComError("Operation unavailable")
        return self.users[name]

    def user_opens(self, name, *paths):
        app = self.users.setdefault(name, App(name, 7))
        app.open += [Document(app, path) for path in paths]
        return app

    def modules(self):
        """What `import` gives the helper."""
        client = types.SimpleNamespace(
            DispatchEx=self.DispatchEx, GetActiveObject=self.GetActiveObject
        )
        return {
            "pythoncom": types.SimpleNamespace(com_error=ComError, Missing=object()),
            "win32com": types.SimpleNamespace(client=client),
            "win32com.client": client,
            "win32file": types.SimpleNamespace(CopyFile=lambda old, new, _: shutil.copy(old, new)),
            "win32process": types.SimpleNamespace(GetWindowThreadProcessId=lambda n: (1, n)),
        }


class Range:
    """Some of a text in Word, with a search that reads ^ as Word does."""

    def __init__(self, document, start, end):
        self.Document, self.Start, self.End = document, start, end
        self.Find = types.SimpleNamespace(Execute=self.execute)

    @property
    def Duplicate(self):
        return Range(self.Document, self.Start, self.End)

    @property
    def Text(self):
        return self.Document.words[self.Start : self.End]

    @property
    def Revisions(self):
        return Changes(
            c for c in self.Document.Revisions if c.start < self.End and c.end > self.Start
        )

    def SetRange(self, start, end):
        self.Start, self.End = start, end

    def execute(self, what, *how):
        assert len(what) <= 255
        at = self.Document.words.find(what.replace("^^", "^"), self.Start, self.End)
        if at >= 0:
            self.SetRange(at, at + len(what.replace("^^", "^")))
        return at >= 0


class Changes(list):
    @property
    def Count(self):
        return len(self)


class Paper:
    """A document in Word that has only words, and marks on some that they are deleted."""

    def __init__(self, words, *deleted):
        self.words, self.Revisions = words, Changes()
        for start, end in deleted:
            place = types.SimpleNamespace(Start=start, End=end)
            change = types.SimpleNamespace(Type=2, Range=place, start=start, end=end)
            self.Revisions.append(change)

    @property
    def Content(self):
        return Range(self, 0, len(self.words))

    def Range(self, start, end):
        return Range(self, start, end)
