import json

import pytest

import outlook as o
from test_outlook import Folder, mail, ns, run, log_to_tmp  # noqa: F401  (fixtures)


class FakeTable:
    def __init__(self, folder):
        self.rows = [[i.EntryID, i.Subject, i.ReceivedTime, i.SenderName, i.UnRead] for i in folder.Items]
        self.Columns = type("Cols", (), {"RemoveAll": lambda s: None, "Add": lambda s, n: None})()
        self.pos = 0

    @property
    def EndOfTable(self):
        return self.pos >= len(self.rows)

    def GetNextRow(self):
        row = self.rows[self.pos]
        self.pos += 1
        return type("Row", (), {"GetValues": lambda s: row})()


Folder.GetTable = lambda self: FakeTable(self)


@pytest.fixture
def practicas(ns):
    """Folder 'Practicas' with two target subfolders and mixed messages."""
    root = ns.Folders[0]
    pr = root.Folders.Add("Practicas")
    for n in ("Horas", "Firmas"):
        pr.Folders.Add(n)
    msgs = [mail("Registro de horas recibido · UIDE", "Ruta"), mail("Firma requerida: documento 5", "Ruta"),
            mail("Registro de horas recibido · otro", "Ruta"), mail("Algo distinto", "Ruta")]
    for m in msgs:
        pr.Items.append(m)
        m.Parent = pr
    return ns, pr, msgs


def test_scan_reads_table_and_recurses(practicas, tmp_path):
    ns, pr, msgs = practicas
    code, rows = run(ns, "mail", "scan", "--path", "Practicas")
    assert code == 0 and len(rows) == 4 and rows[0]["subject"].startswith("Registro")
    pr.Folders[0].Items.append(mail("En subcarpeta"))
    code, rows = run(ns, "mail", "scan", "--path", "Practicas", "--recursive", "--csv", str(tmp_path / "s.csv"))
    assert len(rows) == 5 and {r["folder"] for r in rows} == {"Practicas", "Practicas/Horas"}
    assert "entry_id" in (tmp_path / "s.csv").read_text(encoding="utf-8-sig").splitlines()[0]
    assert run(ns, "mail", "scan", "--path", "Practicas", "--limit", "2")[1].__len__() == 2


def _rules_file(tmp_path):
    f = tmp_path / "r.json"
    f.write_text(json.dumps([
        {"subject_contains": ["Registro de horas"], "move_to": "Practicas/Horas"},
        {"subject_contains": ["Firma requerida"], "move_to": "Practicas/Firmas"},
    ]), encoding="utf-8")
    return str(f)


def test_organize_preview_then_moves_only_matches(practicas, tmp_path):
    ns, pr, msgs = practicas
    rf = _rules_file(tmp_path)
    code, _ = run(ns, "mail", "organize", "--rules", rf, "--path", "Practicas")
    assert code == 3 and all(m.calls == [] for m in msgs)
    code, res = run(ns, "mail", "organize", "--rules", rf, "--path", "Practicas", "--confirm")
    assert code == 0 and res["moved"] == 3 and res["by_folder"] == {"Practicas/Horas": 2, "Practicas/Firmas": 1}
    assert res["synced"] and msgs[3].calls == []  # unmatched stays
    assert msgs[0].Parent.Name == "Horas" and msgs[1].Parent.Name == "Firmas"


def test_organize_sender_guard_leaves_people_alone(practicas, tmp_path):
    ns, pr, msgs = practicas
    person = mail("RE: Registro de horas recibido · UIDE", "María Pérez")  # a human replying with the same subject
    pr.Items.append(person)
    person.Parent = pr
    rf = tmp_path / "guard.json"
    rf.write_text(json.dumps([{"subject_contains": ["Registro de horas"], "sender_contains": ["Ruta"],
                               "move_to": "Practicas/Horas"}]), encoding="utf-8")
    code, res = run(ns, "mail", "organize", "--rules", str(rf), "--path", "Practicas", "--confirm")
    assert code == 0 and res["moved"] == 2  # the two automated ones only
    assert person.calls == [] and person.Parent.Name == "Practicas"


def test_organize_with_nothing_to_do_is_quiet_and_skips_sync(practicas, tmp_path):
    ns, pr, msgs = practicas
    rf = tmp_path / "none.json"
    rf.write_text(json.dumps([{"subject_contains": ["no coincide con nada"], "move_to": "Practicas/Horas"}]), encoding="utf-8")
    code, res = run(ns, "mail", "organize", "--rules", str(rf), "--path", "Practicas", "--confirm")
    assert code == 0 and res["matched"] == 0 and "synced" not in res and ns.sync_calls == 0


def test_organize_missing_destination_or_cap_changes_nothing(practicas, tmp_path):
    ns, pr, msgs = practicas
    bad = tmp_path / "bad.json"
    bad.write_text(json.dumps([{"subject_contains": ["Registro"], "move_to": "NoExiste"}]), encoding="utf-8")
    assert run(ns, "mail", "organize", "--rules", str(bad), "--path", "Practicas", "--confirm")[0] == 1
    assert run(ns, "mail", "organize", "--rules", _rules_file(tmp_path), "--path", "Practicas", "--max", "1", "--confirm")[0] == 1
    assert all(m.calls == [] for m in msgs)


def test_rule_disable_and_enable_existing_rule_by_name(ns):
    from test_outlook import Rule, Rules
    ns.rules.append(Rule("Registro de horas recibido "))  # real names can carry a trailing space
    ns.rules.append(Rule("Otra"))
    code, _ = run(ns, "mail", "rule-disable", "--name", "registro de horas recibido")
    assert code == 3 and ns.rules[0].Enabled is True  # preview only
    code, res = run(ns, "mail", "rule-disable", "--name", "registro de horas recibido", "--confirm")
    assert code == 0 and res["enabled"] is False and ns.rules[0].Enabled is False and ns.rules[1].Enabled is True
    assert Rules.saved >= 1
    code, res = run(ns, "mail", "rule-enable", "--name", "Registro de horas recibido", "--confirm")
    assert code == 0 and ns.rules[0].Enabled is True
    assert run(ns, "mail", "rule-disable", "--name", "no existe", "--confirm")[0] == 1


def test_rule_save_refusal_gives_actionable_message(ns, capsys):
    class Refusing(list):
        def Create(self, name, kind):
            return o_rule()

        def Save(self, show):
            raise Exception("No se pueden guardar una o varias reglas")

    from test_outlook import Rule

    def o_rule():
        return Rule("x")

    ns.rules = Refusing()
    code, _ = run(ns, "mail", "rule-create", "--name", "x", "--subject-contains", "a", "--move-to", "Proyectos", "--confirm")
    assert code == 1
    err = capsys.readouterr().err
    assert "organize" in err and "Rules" in err


class com_error(Exception):  # same class name pywin32 uses; main retries only these
    pass


def test_transient_com_error_is_retried_without_swapping_the_namespace(ns, monkeypatch):
    monkeypatch.setattr(o.time, "sleep", lambda s: None)
    monkeypatch.setattr(o, "connect", lambda: pytest.fail("must not reconnect a caller-supplied namespace"))
    calls = {"n": 0}
    real = ns.GetDefaultFolder

    def flaky(n):
        calls["n"] += 1
        if calls["n"] == 1:
            raise com_error("rpc busy")
        return real(n)

    ns.GetDefaultFolder = flaky
    code, rows = run(ns, "mail", "list")
    assert code == 0 and calls["n"] >= 2


def test_persistent_com_error_reports_cleanly(ns, monkeypatch, capsys):
    monkeypatch.setattr(o.time, "sleep", lambda s: None)
    ns.GetDefaultFolder = lambda n: (_ for _ in ()).throw(com_error("rpc down"))
    code, _ = run(ns, "mail", "list")
    assert code == 1 and "did not answer" in capsys.readouterr().err


def test_wait_connected_retries_then_fails(monkeypatch):
    monkeypatch.setattr(o.time, "sleep", lambda s: None)
    calls = {"n": 0}

    class Store:
        def GetRules(self):
            calls["n"] += 1
            if calls["n"] < 3:
                raise Exception("offline")
            return []

    o.wait_connected(type("NS", (), {"DefaultStore": Store()})(), timeout=60)
    assert calls["n"] == 3

    class Dead:
        def GetRules(self):
            raise Exception("offline")

    clock = iter([0, 1, 100, 200])
    monkeypatch.setattr(o.time, "monotonic", lambda: next(clock))
    with pytest.raises(RuntimeError):
        o.wait_connected(type("NS", (), {"DefaultStore": Dead()})(), timeout=5)


# ------------------------------- HTML body --------------------------------


def test_strip_html_gives_readable_preview():
    h = "<p>Hola <b>Johanna</b></p><table><tr><th>N.º</th><th>Certificación</th></tr><tr><td>1</td><td>A &amp; B</td></tr></table>"
    t = o.strip_html(h)
    assert "Hola Johanna" in t and "N.º | Certificación" in t and "1 | A & B" in t and "<" not in t


def test_send_with_html_body_sets_htmlbody_and_previews_text(ns, tmp_path):
    hf = tmp_path / "b.html"
    hf.write_text("<p>Estimada <b>Johanna</b></p><table><tr><td>1</td><td>Cert</td></tr></table>", encoding="utf-8")
    args = ["mail", "send", "--to", "a@x.com", "--subject", "S", "--html-body-file", str(hf)]
    code, _ = run(ns, *args)
    assert code == 3 and ns.created == []  # preview first, nothing created
    code, res = run(ns, *args, "--confirm")
    m = ns.created[0]
    assert code == 0 and res["status"] == "sent" and m.calls == ["Send"]
    assert "<table>" in m.HTMLBody and "Estimada" in m.HTMLBody


def test_html_is_refused_for_replies(ns, tmp_path):
    hf = tmp_path / "b.html"
    hf.write_text("<p>x</p>", encoding="utf-8")
    mid = ns.f["inbox"].Items[0].EntryID
    code, _ = run(ns, "mail", "draft", "--reply-to", mid, "--html-body-file", str(hf))
    assert code == 1


def test_draft_with_html_body(ns, tmp_path):
    hf = tmp_path / "b.html"
    hf.write_text("<table><tr><td>1</td></tr></table>", encoding="utf-8")
    code, res = run(ns, "mail", "draft", "--to", "a@x.com", "--subject", "S", "--html-body-file", str(hf))
    assert code == 0 and "<table>" in ns.created[0].HTMLBody and ns.created[0].calls == ["Save"]


# ------------------------------- connection-aware sync --------------------


def test_exchange_connected_modes():
    for mode, expected in ((0, True), (100, False), (200, False), (300, False), (400, False), (500, True), (700, True), (800, True)):
        assert o.exchange_connected(type("N", (), {"ExchangeConnectionMode": mode})()) is expected
    assert o.exchange_connected(type("N", (), {})()) is True  # no property: assume connected


def test_disconnected_outlook_is_never_reported_as_synced(ns):
    ns.ExchangeConnectionMode = 400  # "cached, disconnected": the silent trap
    code, res = run(ns, "tasks", "create", "--subject", "t")
    assert code == 4 and res["synced"] is False and ns.sync_calls == 0  # did not pretend to sync


def test_sync_waits_for_reconnection(ns, monkeypatch):
    modes = iter([400, 400, 700, 700, 700])
    monkeypatch.setattr(o.time, "sleep", lambda s: None)
    type(ns).ExchangeConnectionMode = property(lambda self: next(modes))
    try:
        assert o.ensure_sync(ns, wait=0, timeout=60) is True
        assert ns.sync_calls == 1
    finally:
        del type(ns).ExchangeConnectionMode
