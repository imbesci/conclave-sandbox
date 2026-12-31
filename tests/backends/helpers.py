from types import SimpleNamespace


class FakeCustom:
    def __init__(self):
        self.created, self.deleted, self.polls = [], [], 0

    def create_namespaced_custom_object(self, group, version, ns, plural, body):
        self.created.append((group, plural, body))

    def get_namespaced_custom_object(self, group, version, ns, plural, name):
        if plural == "sandboxclaims":
            self.polls += 1
            return {"status": {"sandbox": {"name": "pool-abc"}}} if self.polls > 1 else {"status": {}}
        return {"status": {"selector": "agents.x-k8s.io/sandbox-name-hash=abc"}}

    def delete_namespaced_custom_object(self, group, version, ns, plural, name):
        self.deleted.append(name)


class FakeCore:
    def list_namespaced_pod(self, ns, label_selector):
        assert label_selector == "agents.x-k8s.io/sandbox-name-hash=abc"
        pod = SimpleNamespace(
            metadata=SimpleNamespace(name="pool-abc"),
            status=SimpleNamespace(phase="Running", container_statuses=[SimpleNamespace(ready=True)]),
        )
        return SimpleNamespace(items=[pod])
