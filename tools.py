from tools_catalog import TOOLS_BY_GROUP, GROUPS, ALL_TOOLS

MAX_TOOLS_IN_CONTEXT = 15

def get_tools_for_groups(group_ids):
    tools, used = [], []
    for gid in group_ids:
        if gid in TOOLS_BY_GROUP:
            tools.extend(TOOLS_BY_GROUP[gid])
            used.append(gid)
    return tools, used

def check_tool_budget(tools):
    return len(tools) <= MAX_TOOLS_IN_CONTEXT

__all__ = ["get_tools_for_groups", "check_tool_budget", "TOOLS_BY_GROUP", "GROUPS", "ALL_TOOLS"]
