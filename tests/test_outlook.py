import datetime as dt
import io
import json

import pytest

import outlook as o


# ------------------------------- fakes ------------------------------------


class Att:
    def __init__(self, name, content="x"):
        self.FileName, self.content = name, content

    def SaveAsFile(self, path):
        open(path, "w").write(self.content)


class Atts(list):
    @property
    def Count(self):
        return len(self)

    def Add(self, path):
        self.append(Att(path.replace("\\", "/").rsplit("/", 1)[-1]))


class Item:
    _n = 0

    def __init__(self, cls=43, **kw):
        Item._n += 1
        self.EntryID = f"id{Item._n}"
        self.Class = cls
        self.Attachments = Atts()
        self.calls = []
        self.Parent = None
        self.__dict__.update(kw)

    def Save(self):
        self.calls.append("Save")

    def Send(self):
        self.calls.append("Send")
        self.sent = True

    def Display(self):
        self.calls.append("Display")

    def Delete(self):
        self.calls.append("Delete")

    def Move(self, folder):
        self.calls.append("Move")
        folder.Items.append(self)
        self.Parent = folder
        return self

    def Reply(self):
        return Item(To=self.SenderName, Subject="RE: " + self.Subject, Body="citado", CC="")

    ReplyAll = Reply

    def Forward(self):
        return Item(To="", Subject="FW: " + self.Subject, Body="citado", CC="")

    def MarkComplete(self):
        self.Complete = True


def mail(subject="Hola", sender="Banco", days=0, unread=False, atts=(), addr="info@banco.com", **kw):
    m = Item(43, Subject=subject, SenderName=sender, SenderEmailAddress=addr, SenderEmailType="SMTP", UnRead=unread, To="yo@x.com", CC="", Body="cuerpo",
             ReceivedTime=dt.datetime(2026, 12, 1) - dt.timedelta(days=days), **kw)
    for a in atts:
        m.Attachments.append(Att(a))
    return m


class Items(list):
    @property
    def Count(self):
        return len(self)

    def Sort(self, *_):
        pass

    def Restrict(self, text):
        self.restrict_text = text
        return self


class FolderList(list):
    def Add(self, name):
        f = Folder(name)
        self.append(f)
        return f


class Rule:
    def __init__(self, name):
        self.Name, self.Enabled, self.ExecutionOrder = name, True, 1
        self.Conditions = type("C", (), {"Subject": type("S", (), {"Enabled": False, "Text": ()})()})()
        self.Actions = type("A", (), {"MoveToFolder": type("M", (), {"Enabled": False, "Folder": None})()})()


class Rules(list):
    saved = 0

    def Create(self, name, kind):
        assert kind == 0
        r = Rule(name)
        self.append(r)
        return r

    def Save(self, show):
        Rules.saved += 1


class Folder:
    def __init__(self, name, items=()):
        self.Name, self.Items, self.Folders = name, Items(items), FolderList()
        self.EntryID = f"folder-{name}"
        self.FolderPath = f"\\\\acct\\{name}"
        for i in items:
            i.Parent = self


class NS:
    def __init__(self):
        self.f = {n: Folder(n) for n in ("inbox", "sent", "drafts", "deleted", "junk", "outbox", "cal", "contacts", "tasks")}
        self.ids = {"inbox": 6, "sent": 5, "drafts": 16, "deleted": 3, "junk": 23, "outbox": 4, "cal": 9, "contacts": 10, "tasks": 13}
        self.Folders = [Folder("acct")]
        self.Folders[0].Folders.extend([self.f["inbox"], Folder("Proyectos")])
        self.rules = Rules()
        self.DefaultStore = type("Store", (), {"GetRootFolder": lambda st: self.Folders[0], "GetRules": lambda st: self.rules})()
        self.Application = self
        self.sync_calls = 0
        self.created = []

    def GetDefaultFolder(self, n):
        return next(self.f[k] for k, v in self.ids.items() if v == n)

    def GetItemFromID(self, eid):
        def walk(folder):
            yield folder
            for c in folder.Folders:
                yield from walk(c)

        for f in list(self.f.values()) + list(walk(self.Folders[0])):
            for i in f.Items:
                if i.EntryID == eid:
                    return i
        raise Exception("nope")

    def SendAndReceive(self, show):
        assert show is False
        self.sync_calls += 1

    def CreateItem(self, kind):
        item = Item({0: 43, 1: 26, 2: 40, 3: 48}[kind], Subject="", Body="", To="", CC="", Recipients=Atts(),
                    MeetingStatus=0, FullName="", Email1Address="", CompanyName="", MobileTelephoneNumber="",
                    BusinessTelephoneNumber="", Complete=False, PercentComplete=0, DueDate=None, Location="",
                    AllDayEvent=False, Organizer="")
        item.Recipients.ResolveAll = lambda: None
        self.created.append(item)
        # saved items land in their folder, as Outlook does
        orig_save = item.Save
        folder = {0: "drafts", 1: "cal", 2: "contacts", 3: "tasks"}[kind]

        def save():
            orig_save()
            if item not in self.f[folder].Items:
                self.f[folder].Items.append(item)
                item.Parent = self.f[folder]

        item.Save = save
        return item


@pytest.fixture(autouse=True)
def log_to_tmp(tmp_path, monkeypatch):
    monkeypatch.setenv("OUTLOOK_SKILL_LOG", str(tmp_path / "log.jsonl"))


def run(ns, *argv):
    out = io.StringIO()
    code = o.main(["--json", *argv], ns=ns, out=out, sync_wait=0)
    return code, (json.loads(out.getvalue()) if out.getvalue() else None)


def logged(tmp_path):
    p = tmp_path / "log.jsonl"
    return [json.loads(x) for x in p.read_text().splitlines()] if p.exists() else []


@pytest.fixture
def ns():
    n = NS()
    inbox = [mail("Estado de cuenta", "Banco Loja", 0, True, ["a.pdf"]), mail("Reunión", "Ana", 1), mail("Aviso", "Banco Loja", 10)]
    n.f["inbox"].Items = Items(inbox)
    for i in inbox:
        i.Parent = n.f["inbox"]
    return n


# ------------------------------- read -------------------------------------


def test_list_filters(ns):
    code, data = run(ns, "mail", "list", "--from", "banco")
    assert code == 0 and [d["subject"] for d in data] == ["Estado de cuenta", "Aviso"]
    assert [d["subject"] for d in run(ns, "mail", "list", "--unread")[1]] == ["Estado de cuenta"]
    assert [d["subject"] for d in run(ns, "mail", "list", "--since", "2026-11-29")[1]] == ["Estado de cuenta", "Reunión"]
    assert len(run(ns, "mail", "list", "--limit", "1")[1]) == 1


def test_list_uses_server_side_filter_and_escapes(ns):
    flt = o.dasl_filter("o'brien", "50% off", True)
    assert flt.startswith("@SQL=") and "o''brien" in flt
    assert "50 off" in flt and "50% off" not in flt  # user % removed, only our wildcards remain
    assert '"urn:schemas:httpmail:read" = 0' in flt
    assert o.dasl_filter(None, None, False) is None
    run(ns, "mail", "list", "--subject", "Aviso")
    assert ns.f["inbox"].Items.restrict_text.startswith("@SQL=")


def test_read_truncates_and_flags_untrusted(ns):
    ns.f["inbox"].Items[0].Body = "a" * 50
    code, msg = run(ns, "mail", "read", ns.f["inbox"].Items[0].EntryID, "--max-chars", "10")
    assert code == 0 and msg["body_truncated"] and len(msg["body"]) == 10 and "untrusted" in msg["note"]
    assert msg["attachments"] == ["a.pdf"]


def test_not_found_and_bad_inputs(ns):
    assert run(ns, "mail", "read", "zzz")[0] == 2
    assert run(ns, "mail", "list", "--since", "ayer")[0] == 1
    assert run(ns, "mail", "list", "--folder", "nope")[0] == 1


# ------------------------------- drafts / send ----------------------------


def test_draft_saves_never_sends_and_syncs(ns):
    code, res = run(ns, "mail", "draft", "--to", "a@x.com", "--subject", "S", "--body", "B")
    assert code == 0 and res["synced"] is True and "NOT sent" in res["status"]
    d = ns.created[0]
    assert d.calls == ["Save"] and ns.sync_calls == 1


def test_send_without_confirm_does_nothing(ns, tmp_path):
    code, _ = run(ns, "mail", "send", "--to", "a@x.com", "--subject", "S", "--body", "B")
    assert code == 3 and ns.created == [] and ns.sync_calls == 0 and logged(tmp_path) == []


def test_send_with_confirm_sends_syncs_logs(ns, tmp_path):
    code, res = run(ns, "mail", "send", "--to", "a@x.com", "--subject", "S", "--body", "B", "--confirm")
    assert code == 0 and res["status"] == "sent" and res["synced"] is True
    assert ns.created[0].calls == ["Send"]
    assert logged(tmp_path)[0]["action"] == "mail.send" and "B" not in json.dumps(logged(tmp_path)[0]["subject"]).replace("S", "")


def test_send_validates_before_confirm(ns):
    assert run(ns, "mail", "send", "--to", "malo", "--confirm")[0] == 1
    assert run(ns, "mail", "send", "--subject", "x", "--confirm")[0] == 1
    assert ns.created == []


def test_reply_and_forward(ns):
    mid = ns.f["inbox"].Items[1].EntryID
    code, res = run(ns, "mail", "send", "--reply-to", mid, "--body", "Gracias")
    assert code == 3  # needs confirm
    code, res = run(ns, "mail", "draft", "--reply-to", mid, "--body", "Gracias")
    assert code == 0 and res["subject"] == "RE: Reunión"
    code, res = run(ns, "mail", "send", "--forward", mid, "--to", "z@x.com", "--confirm")
    assert code == 0 and res["subject"] == "FW: Reunión"
    assert run(ns, "mail", "send", "--forward", mid, "--confirm")[0] == 1  # no --to


def test_attachment_must_exist(ns, tmp_path):
    assert run(ns, "mail", "draft", "--to", "a@x.com", "--attach", str(tmp_path / "no.pdf"))[0] == 1
    f = tmp_path / "a.txt"
    f.write_text("x")
    code, res = run(ns, "mail", "draft", "--to", "a@x.com", "--attach", str(f))
    assert code == 0 and res["attachments"] == ["a.txt"]


def test_send_draft_needs_confirm(ns):
    d = mail("Borrador")
    ns.f["drafts"].Items.append(d)
    d.Parent = ns.f["drafts"]
    assert run(ns, "mail", "send-draft", d.EntryID)[0] == 3 and "Send" not in d.calls
    assert run(ns, "mail", "send-draft", d.EntryID, "--confirm")[0] == 0 and d.calls == ["Send"]


# ------------------------------- change / delete --------------------------


def test_mark_and_move(ns):
    m = ns.f["inbox"].Items[0]
    code, res = run(ns, "mail", "mark", m.EntryID, "--read")
    assert code == 0 and m.UnRead is False and res["synced"]
    code, res = run(ns, "mail", "move", m.EntryID, "--to-folder", "junk")
    assert code == 0 and res["folder"] == "junk" and "Move" in m.calls


def test_delete_requires_confirm_and_uses_deleted_items(ns, tmp_path):
    m = ns.f["inbox"].Items[0]
    assert run(ns, "mail", "delete", m.EntryID)[0] == 3 and "Delete" not in m.calls
    code, res = run(ns, "mail", "delete", m.EntryID, "--confirm")
    assert code == 0 and m.calls == ["Delete"] and res["synced"]
    assert logged(tmp_path)[-1]["action"] == "mail.delete"


def test_delete_refuses_permanent(ns):
    m = mail("Ya borrado")
    ns.f["deleted"].Items.append(m)
    m.Parent = ns.f["deleted"]
    code, _ = run(ns, "mail", "delete", m.EntryID, "--confirm")
    assert code == 1 and m.calls == []


def test_save_attachments_sanitizes_and_skips_risky(ns, tmp_path):
    m = mail("Con adjuntos", atts=["../../evil.txt", "ok.pdf", "run.exe", "ok.pdf"])
    ns.f["inbox"].Items.append(m)
    m.Parent = ns.f["inbox"]
    dest = tmp_path / "out"
    code, res = run(ns, "mail", "save-attachments", m.EntryID, "--dir", str(dest))
    assert code == 0
    names = sorted(p.name for p in dest.iterdir())
    assert names == ["evil.txt", "ok (1).pdf", "ok.pdf"]
    assert res["skipped"][0]["name"] == "run.exe"
    assert all(dest in p.parents for p in dest.iterdir())


# ------------------------------- calendar ---------------------------------


def test_calendar_create_without_attendees_just_saves(ns):
    code, res = run(ns, "calendar", "create", "--subject", "Dentista", "--start", "2026-12-03 10:00", "--minutes", "30")
    assert code == 0 and res["status"] == "saved" and res["end"] == "2026-12-03 10:30"
    assert ns.created[0].calls == ["Save"] and res["synced"]


def test_all_day_end_is_inclusive_in_and_out(ns):
    code, res = run(ns, "calendar", "create", "--subject", "Feriado", "--start", "2026-12-06", "--end", "2026-12-07", "--all-day")
    assert code == 0
    a = ns.created[0]
    assert a.AllDayEvent and a.Start == dt.datetime(2026, 12, 6) and a.End == dt.datetime(2026, 12, 8)
    assert (res["start"], res["end"]) == ("2026-12-06", "2026-12-07")
    code, res = run(ns, "calendar", "create", "--subject", "Un dia", "--start", "2026-12-06", "--all-day")
    assert (res["start"], res["end"]) == ("2026-12-06", "2026-12-06")


def test_calendar_invite_needs_confirm(ns):
    args = ("calendar", "create", "--subject", "Reunión", "--start", "2026-12-03 10:00", "--attendee", "a@x.com")
    assert run(ns, *args)[0] == 3 and ns.created == []
    code, res = run(ns, *args, "--confirm")
    assert code == 0 and ns.created[0].calls == ["Send"] and res["status"] == "invitations sent"


def test_calendar_validation(ns):
    assert run(ns, "calendar", "create", "--subject", "x", "--start", "2026-12-03 10:00", "--end", "2026-12-03 09:00")[0] == 1
    assert run(ns, "calendar", "create", "--subject", "x", "--start", "mañana")[0] == 1


def test_calendar_move_delete_refuse_meetings(ns):
    solo = Item(26, Subject="Solo", Start=dt.datetime(2026, 12, 3, 9), End=dt.datetime(2026, 12, 3, 10), Location="",
                AllDayEvent=False, Organizer="", MeetingStatus=0, Recipients=Atts())
    meet = Item(26, Subject="Equipo", Start=dt.datetime(2026, 12, 3, 9), End=dt.datetime(2026, 12, 3, 10), Location="",
                AllDayEvent=False, Organizer="", MeetingStatus=1, Recipients=Atts([Att("x")]))
    for i in (solo, meet):
        ns.f["cal"].Items.append(i)
        i.Parent = ns.f["cal"]
    code, res = run(ns, "calendar", "move", solo.EntryID, "--start", "2026-12-04 09:00")
    assert code == 0 and res["end"] == "2026-12-04 10:00"
    assert run(ns, "calendar", "move", meet.EntryID, "--start", "2026-12-04 09:00")[0] == 1
    assert run(ns, "calendar", "delete", meet.EntryID, "--confirm")[0] == 1 and meet.calls == []
    assert run(ns, "calendar", "delete", solo.EntryID)[0] == 3
    assert run(ns, "calendar", "delete", solo.EntryID, "--confirm")[0] == 0 and "Delete" in solo.calls


def test_calendar_list_range_and_restrict(ns):
    ev = Item(26, Subject="E", Start=dt.datetime(2026, 12, 2, 9), End=dt.datetime(2026, 12, 2, 10), Location="L",
              AllDayEvent=False, Organizer="", MeetingStatus=0, Recipients=Atts())
    old = Item(26, Subject="Viejo", Start=dt.datetime(2026, 11, 1, 9), End=dt.datetime(2026, 11, 1, 10), Location="",
               AllDayEvent=False, Organizer="", MeetingStatus=0, Recipients=Atts())
    ns.f["cal"].Items.extend([ev, old])
    code, data = run(ns, "calendar", "list", "--from", "2026-12-01", "--days", "7")
    assert code == 0 and [d["subject"] for d in data] == ["E"]
    assert "[Start] <=" in ns.f["cal"].Items.restrict_text and ns.f["cal"].Items.IncludeRecurrences


def test_restrict_date_format_follows_regional_order():
    s, e = dt.datetime(2026, 12, 1), dt.datetime(2026, 12, 11, 8, 30)
    assert "'11/12/2026 08:30'" in o.restrict_dates(s, e, "d/M/yyyy")
    assert "'12/11/2026 08:30'" in o.restrict_dates(s, e, "M/d/yyyy")
    assert "'2026/12/11 08:30'" in o.restrict_dates(s, e, "yyyy-MM-dd")
    assert "'12/11/2026" in o.restrict_dates(s, e, "")  # unknown -> US order


def test_date_only_values_do_not_shift_with_timezone():
    utc_midnight = dt.datetime(2026, 12, 5, tzinfo=dt.timezone.utc)
    assert o._date_only(utc_midnight) == "2026-12-05"
    assert o._date_only(dt.datetime(4501, 1, 1)) == "" and o._date_only(None) == ""


def test_utc_aware_values_become_local():
    utc = dt.datetime(2026, 12, 3, 15, 0, tzinfo=dt.timezone.utc)
    assert o.naive(utc) == utc.astimezone().replace(tzinfo=None)
    assert o._iso(dt.datetime(2026, 12, 3, 10, 0)) == "2026-12-03 10:00"


# ------------------------------- contacts / tasks -------------------------


def test_contacts_create_search_update_delete(ns):
    assert run(ns, "contacts", "create")[0] == 1
    assert run(ns, "contacts", "create", "--name", "Ana", "--email", "malo")[0] == 1
    code, res = run(ns, "contacts", "create", "--name", "Ana Pérez", "--email", "ana@x.com", "--company", "UIDE")
    assert code == 0 and res["company"] == "UIDE"
    assert [c["name"] for c in run(ns, "contacts", "search", "--query", "uide")[1]] == ["Ana Pérez"]
    assert run(ns, "contacts", "search", "--query", "zzz")[1] == []
    cid = res["entry_id"]
    assert run(ns, "contacts", "update", cid, "--mobile", "099")[1]["mobile"] == "099"
    assert run(ns, "contacts", "delete", cid)[0] == 3
    assert run(ns, "contacts", "delete", cid, "--confirm")[0] == 0


def test_tasks_flow(ns):
    code, res = run(ns, "tasks", "create", "--subject", "Pagar luz", "--due", "2026-12-05")
    assert code == 0 and res["due"] == "2026-12-05" and not res["complete"]
    assert len(run(ns, "tasks", "list", "--open")[1]) == 1
    assert run(ns, "tasks", "complete", res["entry_id"])[1]["complete"] is True
    assert run(ns, "tasks", "list", "--open")[1] == []
    assert run(ns, "tasks", "delete", res["entry_id"])[0] == 3
    assert run(ns, "tasks", "delete", res["entry_id"], "--confirm")[0] == 0


# ------------------------------- sync -------------------------------------


def test_every_mutation_syncs_and_reads_do_not(ns):
    run(ns, "mail", "list")
    run(ns, "calendar", "list")
    assert ns.sync_calls == 0
    run(ns, "tasks", "create", "--subject", "t")
    run(ns, "contacts", "create", "--name", "n")
    run(ns, "calendar", "create", "--subject", "c", "--start", "2026-12-03")
    assert ns.sync_calls == 3


def test_unconfirmed_sync_is_reported(ns):
    ns.f["outbox"].Items.append(mail("atascado"))  # Outbox never drains
    code, res = run(ns, "tasks", "create", "--subject", "t")
    assert code == 4 and res["synced"] is False


def test_sync_exception_reported(ns):
    ns.SendAndReceive = lambda show: (_ for _ in ()).throw(RuntimeError("busy"))
    code, res = run(ns, "tasks", "create", "--subject", "t")
    assert code == 4 and res["synced"] is False and ns.created[0].calls == ["Save"]


def test_no_permanent_delete_and_no_shell_exec_in_source():
    src = open(o.__file__, encoding="utf-8").read()
    for forbidden in ("os.system", "subprocess", "Empty(", "HardDelete", "DeletePermanently"):
        assert forbidden not in src


# ------------------------------- delete-many ------------------------------


@pytest.fixture
def spam_ns(ns):
    spam = [mail(f"Promo {i}", "Canva", i, unread=(i % 2 == 0), addr="hello@engage.canva.com") for i in range(5)]
    code = mail("Tu enlace seguro", "Anthropic", 3, addr="no-reply@mail.anthropic.com")
    ns.f["inbox"].Items.extend(spam + [code])
    for m in spam + [code]:
        m.Parent = ns.f["inbox"]
    return ns, spam, code


def test_delete_many_requires_a_selector(ns):
    assert run(ns, "mail", "delete-many", "--confirm")[0] == 1
    assert all("Delete" not in m.calls for m in ns.f["inbox"].Items)


def test_delete_many_preview_deletes_nothing(spam_ns):
    ns, spam, _ = spam_ns
    code, _ = run(ns, "mail", "delete-many", "--from-domain", "engage.canva.com")
    assert code == 3 and all("Delete" not in m.calls for m in ns.f["inbox"].Items) and ns.sync_calls == 0


def test_delete_many_by_domain_only_matching(spam_ns, tmp_path):
    ns, spam, code_mail = spam_ns
    code, res = run(ns, "mail", "delete-many", "--from-domain", "engage.canva.com", "--confirm")
    assert code == 0 and res["deleted"] == 5 and res["failed"] == [] and res["synced"] is True
    assert all(m.calls == ["Delete"] for m in spam)
    assert code_mail.calls == [] and all(m.calls == [] for m in ns.f["inbox"].Items if m not in spam)
    entry = logged(tmp_path)[-1]
    assert entry["action"] == "mail.delete_many" and entry["count"] == 5


def test_delete_many_domain_is_exact_not_substring(spam_ns):
    ns, spam, code_mail = spam_ns
    code, res = run(ns, "mail", "delete-many", "--from-domain", "canva.com", "--confirm")
    assert code == 0 and res["deleted"] == 0  # engage.canva.com is a different domain


def test_delete_many_cap_refuses(spam_ns):
    ns, spam, _ = spam_ns
    code, _ = run(ns, "mail", "delete-many", "--from-domain", "engage.canva.com", "--max", "3", "--confirm")
    assert code == 1 and all(m.calls == [] for m in spam)


def test_delete_many_before_and_subject_combine(spam_ns):
    ns, spam, _ = spam_ns
    code, res = run(ns, "mail", "delete-many", "--from-domain", "engage.canva.com", "--subject-contains", "promo",
                    "--before", "2026-11-29", "--confirm")  # received 2026-12-01 minus i days: i>=3 -> 11-28, 11-27
    assert code == 0 and res["deleted"] == 2
    assert [m.calls for m in spam] == [[], [], [], ["Delete"], ["Delete"]]


def test_delete_many_from_csv_rechecks_ids(spam_ns, tmp_path):
    ns, spam, code_mail = spam_ns
    f = tmp_path / "r.csv"
    lines = ["categoria,entry_id", f"Marketing,{spam[0].EntryID}", f"Marketing,{spam[1].EntryID}",
             f"Codigo,{code_mail.EntryID}", "Marketing,nope"]
    f.write_text("\n".join(lines) + "\n", encoding="utf-8")
    code, res = run(ns, "mail", "delete-many", "--csv", str(f), "--category", "Marketing", "--confirm")
    assert code == 0 and res["deleted"] == 2 and code_mail.calls == []
    assert run(ns, "mail", "delete-many", "--csv", str(f), "--category", "Inexistente", "--confirm")[0] == 1


def test_delete_many_counts_items_that_become_unreadable_after_delete(spam_ns):
    """Real Outlook raises on ANY access to an item once it was moved to Deleted Items."""
    ns, spam, _ = spam_ns
    for m in spam:
        def delete(m=m):
            m.calls.append("Delete")
            m.__class__ = type("Gone", (Item,), {"__getattribute__": _gone_getattribute})
        m.Delete = delete
    code, res = run(ns, "mail", "delete-many", "--from-domain", "engage.canva.com", "--confirm")
    assert code == 0 and res["deleted"] == 5 and res["failed"] == []


def _gone_getattribute(self, name):
    if name in ("Subject", "ReceivedTime", "UnRead", "SenderName", "Parent", "EntryID"):
        raise Exception("Se movió o eliminó el elemento.")
    return object.__getattribute__(self, name)


def test_delete_many_skips_items_already_in_deleted_items(spam_ns):
    ns, spam, _ = spam_ns
    spam[0].Parent = ns.f["deleted"]
    code, res = run(ns, "mail", "delete-many", "--from-domain", "engage.canva.com", "--confirm")
    assert code == 0 and res["deleted"] == 4 and len(res["failed"]) == 1 and spam[0].calls == []


# ------------------------------- mark-many --------------------------------


def _csv(tmp_path, items, cat="a"):
    f = tmp_path / "m.csv"
    lines = ["categoria,entry_id"] + [f"{cat},{i.EntryID}" for i in items] + [f"{cat},ghost"]
    f.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return str(f)


def test_mark_many_preview_then_marks_only_unread_mail(ns, tmp_path):
    a, b, c = ns.f["inbox"].Items
    a.UnRead, b.UnRead, c.UnRead = True, True, False
    f = _csv(tmp_path, [a, b, c])
    code, _ = run(ns, "mail", "mark-many", "--csv", f)
    assert code == 3 and a.UnRead and b.UnRead and ns.sync_calls == 0
    code, res = run(ns, "mail", "mark-many", "--csv", f, "--confirm")
    assert code == 0 and res["changed"] == 2 and res["synced"] and not a.UnRead and not b.UnRead
    assert a.calls == ["Save"] and c.calls == []  # c was already read: untouched


def test_mark_many_category_cap_and_unread_flag(ns, tmp_path):
    a, b, _ = ns.f["inbox"].Items
    a.UnRead = b.UnRead = False
    f = _csv(tmp_path, [a, b], cat="x")
    assert run(ns, "mail", "mark-many", "--csv", f, "--category", "otra", "--confirm")[0] == 1
    assert run(ns, "mail", "mark-many", "--csv", f, "--unread", "--max", "1", "--confirm")[0] == 1
    code, res = run(ns, "mail", "mark-many", "--csv", f, "--category", "x", "--unread", "--confirm")
    assert code == 0 and res["changed"] == 2 and a.UnRead and b.UnRead


# ------------------------------- folders / move-many / rules --------------


def _write_moves(path, dests, items):
    lines = ["destino,entry_id"] + [f"{d},{getattr(i, 'EntryID', i)}" for d, i in zip(dests, items)]
    path.write_text(chr(10).join(lines) + chr(10), encoding="utf-8")


def test_folder_create_nested_and_idempotent(ns):
    code, res = run(ns, "mail", "folder-create", "--path", "Practicas/Firmas")
    assert code == 0 and res["created"] is True and res["synced"]
    root = ns.Folders[0]
    assert [f.Name for f in root.Folders[-1].Folders] == ["Firmas"]
    code, res = run(ns, "mail", "folder-create", "--path", "practicas/firmas")  # case-insensitive
    assert code == 0 and res["created"] is False and len(root.Folders) == 3


def test_move_many_preview_then_moves_by_destination(ns, tmp_path):
    run(ns, "mail", "folder-create", "--path", "Practicas/A")
    run(ns, "mail", "folder-create", "--path", "Practicas/B")
    a, b, c = ns.f["inbox"].Items
    f = tmp_path / "m.csv"
    _write_moves(f, ['Practicas/A', 'Practicas/A', 'Practicas/B'], [a.EntryID, b.EntryID, c.EntryID])
    code, _ = run(ns, "mail", "move-many", "--csv", str(f))
    assert code == 3 and a.calls == []
    code, res = run(ns, "mail", "move-many", "--csv", str(f), "--confirm")
    assert code == 0 and res["moved"] == 3 and res["by_folder"] == {"Practicas/A": 2, "Practicas/B": 1} and res["synced"]
    assert a.Parent.Name == "A" and c.Parent.Name == "B"


def test_move_many_missing_folder_or_cap_changes_nothing(ns, tmp_path):
    a = ns.f["inbox"].Items[0]
    f = tmp_path / "m.csv"
    _write_moves(f, ['NoExiste/X'], [a.EntryID])
    assert run(ns, "mail", "move-many", "--csv", str(f), "--confirm")[0] == 1 and a.calls == []
    _write_moves(f, ['Proyectos', 'Proyectos'], [a.EntryID, a.EntryID])
    assert run(ns, "mail", "move-many", "--csv", str(f), "--max", "1", "--confirm")[0] == 1 and a.calls == []


def test_rule_create_needs_confirm_and_builds_move_rule(ns):
    args = ("mail", "rule-create", "--name", "Registro de horas", "--subject-contains", "Registro de horas recibido",
            "--subject-contains", "Otro", "--move-to", "Proyectos")
    code, _ = run(ns, *args)
    assert code == 3 and len(ns.rules) == 0
    code, res = run(ns, *args, "--confirm")
    r = ns.rules[0]
    assert code == 0 and res["status"] == "created" and r.Name == "Registro de horas"
    assert r.Conditions.Subject.Enabled and r.Conditions.Subject.Text == ("Registro de horas recibido", "Otro")
    assert r.Actions.MoveToFolder.Enabled and r.Actions.MoveToFolder.Folder.Name == "Proyectos" and Rules.saved >= 1
    assert run(ns, *args, "--confirm")[0] == 1  # duplicate name refused
    assert [x["name"] for x in run(ns, "mail", "rule-list")[1]] == ["Registro de horas"]


def test_rule_create_validates(ns):
    assert run(ns, "mail", "rule-create", "--name", "x", "--move-to", "Proyectos", "--confirm")[0] == 1
    assert run(ns, "mail", "rule-create", "--name", "x", "--subject-contains", "a", "--move-to", "NoExiste", "--confirm")[0] == 1
    assert len(ns.rules) == 0
