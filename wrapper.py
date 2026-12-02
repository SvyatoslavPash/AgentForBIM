import win32com.client

class IndorCADWrapper:
    def __init__(self):
        try:
            self.app = win32com.client.GetActiveObject("IndorCAD.Application")
        except Exception:
            self.app = win32com.client.Dispatch("IndorCAD.Application")
        self.app.TerminateOnRelease = False

    def _ni(self, name):
        raise NotImplementedError(f"Нужен VBA-макрос для {name}")

    # Группа A
    def create_route_by_tangential_path(self, **kw): self._ni("create_route_by_tangential_path")
    def create_route_by_geometric_shapes(self, **kw): self._ni("create_route_by_geometric_shapes")
    def create_route_by_polyline(self, **kw): self._ni("create_route_by_polyline")
    def delete_route(self, **kw): self._ni("delete_route")

    # Группа B
    def set_route_main_properties(self, **kw): self._ni("set_route_main_properties")
    def set_route_constraints(self, **kw): self._ni("set_route_constraints")
    def set_route_display(self, **kw): self._ni("set_route_display")
    def get_route_info(self, route_id, **kw):
        return {"status": "ok", "route_id": route_id, "stub": True,
                "data": {"length": 200.0, "vertices": 2, "split": False}}

    # Группа C
    def set_picket_settings(self, **kw): self._ni("set_picket_settings")
    def create_picket_change_point(self, **kw): self._ni("create_picket_change_point")
    def delete_picket_change_point(self, **kw): self._ni("delete_picket_change_point")

    # Группа D
    def create_vpp_template(self, **kw): self._ni("create_vpp_template")
    def set_vpp_template_for_route(self, **kw): self._ni("set_vpp_template_for_route")
    def edit_vpp_template(self, **kw): self._ni("edit_vpp_template")
    def list_vpp_templates(self, **kw):
        return {"status": "ok", "templates": ["default_two_lanes"], "stub": True}

    # Группа E
    def split_route_into_cross_sections(self, **kw): self._ni("split_route_into_cross_sections")
    def resplit_route(self, **kw): self._ni("resplit_route")
    def remove_route_split(self, **kw): self._ni("remove_route_split")
    def create_additional_cross_section(self, **kw): self._ni("create_additional_cross_section")
    def delete_cross_section(self, **kw): self._ni("delete_cross_section")
    def set_cross_section_properties(self, **kw): self._ni("set_cross_section_properties")
    def thinning_cross_sections(self, **kw): self._ni("thinning_cross_sections")
    def shift_cross_sections_for_picket_rounding(self, **kw): self._ni("shift_cross_sections_for_picket_rounding")
    def create_route_section(self, **kw): self._ni("create_route_section")

    # Группа F
    def analyze_curvature(self, **kw): self._ni("analyze_curvature")
    def check_route_constraints(self, **kw): self._ni("check_route_constraints")

    # Группа G
    def split_route(self, **kw): self._ni("split_route")
    def merge_routes(self, **kw): self._ni("merge_routes")
    def invert_route(self, **kw): self._ni("invert_route")
    def copy_route(self, **kw): self._ni("copy_route")
    def create_route_group(self, **kw): self._ni("create_route_group")
    def move_route_to_group(self, **kw): self._ni("move_route_to_group")
    def delete_route_group(self, **kw): self._ni("delete_route_group")
    def set_group_as_default_for_new(self, **kw): self._ni("set_group_as_default_for_new")

    # Группа H
    def set_global_route_display_lines(self, **kw): self._ni("set_global_route_display_lines")
    def set_global_cross_section_display(self, **kw): self._ni("set_global_cross_section_display")
    def set_global_picket_display(self, **kw): self._ni("set_global_picket_display")
    def set_global_picket_change_display(self, **kw): self._ni("set_global_picket_change_display")
    def set_global_z_layer(self, **kw): self._ni("set_global_z_layer")
    def set_global_3d_display(self, **kw): self._ni("set_global_3d_display")
