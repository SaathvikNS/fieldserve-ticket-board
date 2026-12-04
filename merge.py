def merge_field(baseline, server, local):
    if local == baseline:
        return server, "server"

    if server == baseline:
        return local, "local"

    if server == local:
        return server, "same_change"

    return server, "conflict"


def merge_ticket(baseline, server, local):
    merged = {}
    actions = {}

    fields = set(baseline) | set(server) | set(local)

    for field in fields:
        value, action = merge_field(
            baseline.get(field),
            server.get(field),
            local.get(field),
        )

        merged[field] = value
        actions[field] = action

    return merged, actions
