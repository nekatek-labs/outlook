import datetime as dt
import io
import json

import pytest

import outlook_read_mail as m


class Att:
    def __init__(self, name):
        self.FileName = name


class Atts(list):
    @property
    def Count(self):
        return len(self)


class Item:
    def __init__(self, n, days_ago=0, sender="Banco", subject="Hola", unread=False, cls=43, atts=(), body="cuerpo"):
        self.EntryID = f"id{n}"
        self.ReceivedTime = dt.datetime(2026, 12, 1) - dt.timedelta(days=days_ago)
        self.SenderName, self.Subject, self.UnRead, self.Class = sender, subject, unread, cls
        self.Attachments = Atts(Att(a) for a in atts)
        self.Body, self.To, self.CC = body, "yo@x.com", ""


class Items(list):
    @property
    def Count(self):
        return len(self)

    def Sort(self, *_):
        pass


class Folder:
    def __init__(self, name, items=(), children=()):
        self.Name, self.Items, self.Folders = name, Items(items), list(children)
        self.FolderPath = f"\\\\acct\\{name}"


class NS:
    def __init__(self, inbox, other=()):
        self.inbox = inbox
        self.Folders = [Folder("acct", children=[inbox, *other])]
        self.by_id = {i.EntryID: i for i in inbox.Items}

    def GetDefaultFolder(self, n):
        assert n == 6
        return self.inbox

    def GetItemFromID(self, eid):
        if eid not in self.by_id:
            raise Exception("not found")
        return self.by_id[eid]


def mailbox():
    items = [
        Item(1, 0, "Banco Loja", "Estado de cuenta", unread=True, atts=["a.pdf"]),
        Item(2, 1, "Ana", "Reunión"),
        Item(3, 2, "Evento", "Cita", cls=26),
        Item(4, 10, "Banco Loja", "Aviso"),
    ]
    return NS(Folder("Bandeja de entrada", items))


def test_collect_skips_non_mail_and_orders():
    rows = m.collect(mailbox().inbox.Items)
    assert [r.entry_id for r in rows] == ["id1", "id2", "id4"]


def test_filters():
    items = mailbox().inbox.Items
    assert [r.entry_id for r in m.collect(items, sender="banco")] == ["id1", "id4"]
    assert [r.entry_id for r in m.collect(items, subject="reuni")] == ["id2"]
    assert [r.entry_id for r in m.collect(items, unread=True)] == ["id1"]


def test_since_stops_early_and_limit_scan():
    items = mailbox().inbox.Items
    assert [r.entry_id for r in m.collect(items, since=dt.datetime(2026, 11, 29))] == ["id1", "id2"]
    assert len(m.collect(items, limit=1)) == 1
    assert len(m.collect(items, scan=1)) == 1


def test_parse_date():
    assert m.parse_date("2026-11-01") == dt.datetime(2026, 11, 1)
    with pytest.raises(ValueError):
        m.parse_date("01/11/2026")


def test_truncate_and_read():
    assert m.truncate("abcdef", 3) == ("abc", True)
    msg = m.read_message(Item(1, atts=["x.pdf"], body="a" * 50), 10)
    assert msg["body_truncated"] and len(msg["body"]) == 10
    assert msg["attachments"] == ["x.pdf"]
    assert "untrusted" in msg["note"]


def test_cli_list_json():
    out = io.StringIO()
    assert m.main(["--json", "list", "--from", "ana"], ns=mailbox(), out=out) == 0
    data = json.loads(out.getvalue())
    assert [d["entry_id"] for d in data] == ["id2"]


def test_cli_folders_and_unknown_folder(capsys):
    out = io.StringIO()
    assert m.main(["folders"], ns=mailbox(), out=out) == 0
    assert "Bandeja de entrada" in out.getvalue()
    assert m.main(["list", "--folder", "nope"], ns=mailbox(), out=io.StringIO()) == 1


def test_cli_read_and_missing():
    out = io.StringIO()
    assert m.main(["--json", "read", "id1"], ns=mailbox(), out=out) == 0
    assert json.loads(out.getvalue())["subject"] == "Estado de cuenta"
    assert m.main(["read", "zzz"], ns=mailbox(), out=io.StringIO()) == 2


def test_bad_date_is_usage_error():
    assert m.main(["list", "--since", "ayer"], ns=mailbox(), out=io.StringIO()) == 1


def test_no_send_delete_move_in_source():
    src = open(m.__file__, encoding="utf-8").read()
    for forbidden in (".Send(", ".Delete(", ".Move(", ".SaveAs(", "SaveAsFile", ".Copy(", ".Forward("):
        assert forbidden not in src


class Recorder:
    def __init__(self):
        self.calls = []
        self.To = self.CC = self.Subject = self.Body = ""
        self.EntryID = "draft1"
        self.Attachments = Atts()
        self.Attachments.Add = lambda p: self.Attachments.append(Att(p.rsplit("\\", 1)[-1].rsplit("/", 1)[-1]))

    def Save(self):
        self.calls.append("Save")

    def Display(self):
        self.calls.append("Display")

    def Send(self):  # must never be called
        raise AssertionError("Send called")


class DraftNS(NS):
    def __init__(self):
        super().__init__(mailbox().inbox)
        self.rec = Recorder()
        self.Application = self
        self.reply = Recorder()
        self.synced = 0
        self.by_id["id1"].Reply = lambda: self.reply

    def SendAndReceive(self, show):
        assert show is False
        self.synced += 1

    def CreateItem(self, kind):
        assert kind == 0
        return self.rec


def test_draft_new_saves_never_sends(tmp_path):
    f = tmp_path / "a.txt"
    f.write_text("x")
    ns = DraftNS()
    res = m.create_draft(ns, to=["a@x.com; b@x.com"], cc=["c@x.com"], subject="Hola", body="Texto", attachments=[f], sync_wait=0)
    assert ns.rec.calls == ["Save"]
    assert ns.rec.To == "a@x.com; b@x.com" and ns.rec.CC == "c@x.com"
    assert res["attachments"] == ["a.txt"] and "NOT sent" in res["status"]


def test_draft_show_opens_window():
    ns = DraftNS()
    m.create_draft(ns, to=["a@x.com"], show=True, sync_wait=0)
    assert ns.rec.calls == ["Save", "Display"]


def test_draft_reply_keeps_quote():
    ns = DraftNS()
    ns.reply.Body = "citado"
    m.create_draft(ns, to=[], reply_to="id1", body="Gracias", sync_wait=0)
    assert ns.reply.Body == "Gracias\n\ncitado" and ns.reply.calls == ["Save"]


def test_draft_validation(tmp_path):
    ns = DraftNS()
    with pytest.raises(ValueError):
        m.create_draft(ns, to=[])
    with pytest.raises(ValueError):
        m.create_draft(ns, to=["no-es-correo"])
    with pytest.raises(ValueError):
        m.create_draft(ns, to=["a@x.com"], attachments=[tmp_path / "nada.pdf"])
    assert ns.rec.calls == []


def test_cli_draft_json():
    ns, out = DraftNS(), io.StringIO()
    assert m.main(["--json", "draft", "--to", "a@x.com", "--subject", "S", "--body", "B", "--no-sync"], ns=ns, out=out) == 0
    assert json.loads(out.getvalue())["subject"] == "S"
    assert m.main(["draft", "--to", "malo", "--no-sync"], ns=DraftNS(), out=io.StringIO()) == 1


def test_draft_syncs_by_default_and_can_skip():
    ns = DraftNS()
    m.create_draft(ns, to=["a@x.com"], sync_wait=0)
    assert ns.synced == 1 and ns.rec.calls == ["Save"]
    ns2 = DraftNS()
    m.create_draft(ns2, to=["a@x.com"], sync=False)
    assert ns2.synced == 0


def test_sync_failure_does_not_lose_draft():
    ns = DraftNS()
    ns.SendAndReceive = lambda show: (_ for _ in ()).throw(RuntimeError("busy"))
    res = m.create_draft(ns, to=["a@x.com"], sync_wait=0)
    assert res["entry_id"] == "draft1"
