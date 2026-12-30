"""python -m unittest discover tests"""
import copy
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import weldment as w

SPEC = json.loads((ROOT / "specs" / "W-001.json").read_text())


RAIL = json.loads((ROOT / "specs" / "W-005.json").read_text())
GUSSET = json.loads((ROOT / "specs" / "W-009.json").read_text())
POST = json.loads((ROOT / "specs" / "W-006.json").read_text())


def changed(base=SPEC, **new):
    spec = copy.deepcopy(base)
    for name, values in new.items():
        if isinstance(values, dict) and name in spec:
            spec[name].update(values)
        else:
            spec[name] = values
    return spec


class Weldment(unittest.TestCase):
    def test_weld_lines_by_hand(self):
        base = w.plan(SPEC)["plates"][0]
        # Rear side plate: one line 3/8 from both ends. Rib at 6: two lines from
        # its front end to 3/8 before the rear edge. Shared rib at 23.875: one line
        self.assertEqual(base.etch, [((0.375, -7.75), (23.625, -7.75)), ((6, -7.625), (6, -0.75)),
                                     ((6.25, -7.625), (6.25, -0.75)), ((23.875, -7.625), (23.875, -0.75))])
        self.assertEqual(base.etch_side, 1)       # the ribs stand on top

    def test_ribs_carry_nothing(self):
        for rib in w.plan(SPEC)["plates"][4:]:
            self.assertEqual((rib.etch, rib.etch_side), ([], 0))

    def test_quantities(self):
        result = w.plan(SPEC)
        self.assertEqual([(r["qty"], r["total"]) for r in result["parts_list"]], [(2, 4), (2, 4), (3, 6)])
        self.assertEqual([b["name"] for b in result["boxes"]],
                         ["W-001-1_1", "W-001-1_2", "W-001-2_1", "W-001-2_2", "W-001-3"])
        self.assertIn("QTY: 3*2 =6", result["boxes"][-1]["text"])

    def test_without_marks_identical_pieces_stay_together(self):
        result = w.plan(changed(etch_match_marks={"value": "no"}))
        self.assertEqual([b["qty"] for b in result["boxes"]], [2, 2, 3])

    def test_both_sides_of_a_joint_have_the_same_letters(self):
        plates = w.plan(SPEC)["plates"]
        self.assertEqual(plates[0].marks[0][0], plates[1].marks[0][0])
        self.assertEqual(plates[2].marks[0][0], plates[3].marks[0][0])
        self.assertNotEqual(plates[0].marks[0][0], plates[2].marks[0][0])
        self.assertAlmostEqual(plates[0].marks[0][1], 24 - 1.25)
        self.assertAlmostEqual(plates[1].marks[0][1], 24 + 1.25)

    def test_a_turned_over_plate_is_the_same_piece(self):
        # The holes of plate 2 are a mirror image of plate 1
        self.assertEqual(*[p.item for p in w.plan(SPEC)["plates"][:2]])
        moved = w.plan(changed(hole_4={"x": 44}))["plates"]
        self.assertNotEqual(moved[0].item, moved[1].item)

    def test_a_line_stops_before_a_hole(self):
        lines = w.plan(changed(hole_1={"x": 5.5, "z": -4}))["plates"][0].etch
        at_six = [q for q in lines if q[0][0] == q[1][0] == 6]
        self.assertEqual(len(at_six), 2)
        reach = 0.813 / 2 + 0.375
        for a, b in at_six:
            for u, v in (a, b):
                self.assertGreaterEqual(((u - 5.5) ** 2 + (v + 4) ** 2) ** .5, reach - 1e-6)

    def test_wrong_forms_stop(self):
        for spec, words in (
                (changed(plate_5={"y": 0.2}), "run into each other"),
                (changed(plate_5={"y": 0.3, "z": -7.7, "dz": 6.9}), "do not touch"),
                (changed(plate_5={"dy": 0.25, "dx": 0.25}), "thickness"),
                (changed(hole_1={"x": 0.2}), "not inside"),
                (changed(hole_1={"y": 1}), "give x and z"),
                (changed(hole_2={"x": 3.5}), "another hole"),
                (changed(etch_weld_lines={"value": "maybe"}), "yes or no"),
                (changed(material={"value": "STEEL"}), "material must be"),
                (changed(plate_6={"description": "BRACE"}), "different descriptions")):
            with self.subTest(words), self.assertRaisesRegex(w.PlanError, words):
                w.plan(spec)

    def test_a_scaled_size_blocks(self):
        self.assertEqual(w.plan(changed(plate_3={"status": "scaled"}))["blocked"], ["plate_3"])

    def test_parts_on_both_faces_give_a_warning(self):
        spec = changed(plate_count=8, plate_8={**SPEC["plate_5"], "description": "1/4 FOOT", "y": -5, "dy": 5})
        self.assertIn("both faces", w.plan(spec)["warnings"][0])

    def test_letters(self):
        self.assertEqual([w.letters(n) for n in (0, 7, 8, 23, 24, 25)], ["AA", "HH", "JJ", "ZZ", "AB", "AC"])

    def test_weight_by_hand(self):
        # 24 x 8 x 1/4 less two holes
        self.assertAlmostEqual(w.plan(SPEC)["parts_list"][0]["weight_each"],
                               round((192 - 2 * 3.14159265 * 0.813 ** 2 / 4) * 0.25 * 0.284, 2))


class Bent(unittest.TestCase):
    def test_flat_length_by_hand(self):
        # 3.75 + 5.75 straight, one bend: pi/2 x (0.25 + 0.434 x 0.25)
        rail = w.plan(RAIL)["plates"][0]
        self.assertAlmostEqual(rail.developed, 9.5 + 1.5707963 * 0.3585, 5)
        # The wall stays, the floor turns down into its plane
        self.assertAlmostEqual(rail.hi[1], 6)
        self.assertAlmostEqual(rail.lo[1], 6 - rail.developed)

    def test_outside_legs_are_shorter_by_radius_and_thickness(self):
        channel = w.plan(POST)["plates"][0]
        self.assertEqual([g.size for g in channel.legs], [2.625, 4.25, 2.625])
        self.assertEqual(channel.bends[0].centre, [0.375, 0, -0.375])
        self.assertAlmostEqual(channel.volume(), (9.5 * 0.1875 + 2 * 3.14159265 / 4 * (0.375 ** 2 - 0.1875 ** 2)) * 18, 6)

    def test_inside_reads_up_outside_reads_down(self):
        rail, channel = w.plan(RAIL)["plates"][0], w.plan(POST)["plates"][0]
        self.assertTrue(rail.bend_is_up(rail.bends[0]))
        self.assertFalse(any(channel.bend_is_up(b) for b in channel.bends))

    def test_bend_marks_only_if_asked_and_only_up(self):
        asked = w.plan(RAIL)["plates"][0].etch
        plain = w.plan(changed(RAIL, etch_bend_marks={"value": "no"}))["plates"][0].etch
        at = 0.25 - 0.3585 * 1.5707963 / 2
        marks = [q for q in asked if q not in plain]
        self.assertEqual([[round(x[0], 3) for x in q] for q in marks], [[0.375, 0.75], [19.25, 19.625]])
        self.assertTrue(all(abs(x[1] - at) < 1e-6 for q in marks for x in q))

    def test_left_and_right_are_different_pieces(self):
        plates = w.plan(POST)["plates"]
        self.assertNotEqual(plates[2].item, plates[3].item)
        # With the holes in the middle one can be turned around into the other
        middle = w.plan(changed(POST, hole_1={"y": 4}, hole_2={"y": 4}))["plates"]
        self.assertEqual(middle[2].item, middle[3].item)

    def test_other_face_and_other_direction_give_the_same_piece(self):
        one = w.plan(POST)["plates"][2]
        # The same ear described on its other face and from its other end
        other = w.plan(changed(POST, plate_3={"x": -2.5, "z": -0.6875, "legs": "+x 2.3125, -z 1.8125", "side": "+z"},
                               hole_1={"leg": 1}))["plates"][2]
        self.assertEqual(w.shape(one), w.shape(other))
        self.assertEqual([[round(x, 6) for x in g.lo + g.hi] for g in one.legs],
                         [[round(x, 6) for x in g.lo + g.hi] for g in other.legs[::-1]])

    def test_a_cut_corner_makes_room_for_the_radius(self):
        plan = w.plan(GUSSET)
        angle, gusset = plan["plates"][:2]
        self.assertEqual(len(plan["contacts"]), 6)          # every gusset touches both legs
        self.assertAlmostEqual(gusset.volume(), (48 - 0.125 - 4.5) * 0.25)
        # On the wall the gusset touches from 0.5 to 8, on the floor from 0.5 to 6.
        # The line also stays 3/8 away from the bend, which ends at 0.5 - 0.25
        wall = [q for q in angle.etch if q[0][0] == q[1][0] == 4 and q[1][1] > 1]
        self.assertEqual(wall, [((4, 0.625), (4, 8))])
        floor = [q for q in angle.etch if q[0][0] == q[1][0] == 4 and q[1][1] < 0]
        self.assertAlmostEqual(floor[0][1][1] - floor[0][0][1], 5.625 - 0.625)
        for text, words in (("", "run into"), ("0.1 -y -z", "run into"), ("0.5 -x -z", "two directions"),
                            ("7 -y -z", "no edge"), ("0.5 -y", "written like")):
            with self.subTest(text), self.assertRaisesRegex(w.PlanError, words):
                w.plan(changed(GUSSET, plate_2={"clips": text}))

    def test_a_line_stops_before_a_cut_corner(self):
        spec = changed(plate_1={"clips": "2 +x +z"})
        rear = w.plan(changed(plate_1={"clips": "2 -x -z"}))["plates"][0].etch
        self.assertIn(((2 - 0.25 + 0.375, -7.75), (23.625, -7.75)), rear)
        self.assertNotEqual(*[p.item for p in w.plan(spec)["plates"][:2]])

    def test_wrong_forms_stop(self):
        for spec, words in (
                (changed(RAIL, plate_1={"run": "+z"}), "three different"),
                (changed(RAIL, plate_1={"legs": "-z 4, -z 6"}), "not at 90"),
                (changed(RAIL, plate_1={"legs": "-z 4, +y 0.2"}), "shorter than its bends"),
                (changed(RAIL, plate_1={"run": "+w"}), "not a direction"),
                (changed(RAIL, plate_3={"clips": "0.1 -y -z"}), "plate 1 and plate 3 run into"),
                (changed(RAIL, hole_1={"y": 0.4}), "touches a bend"),
                (changed(RAIL, hole_1={"leg": 3}), "no leg 3"),
                (changed(RAIL, hole_1={"plate": 6}), "leave out the leg"),
                (changed(RAIL, etch_bend_marks={"value": "maybe"}), "yes or no"),
                (changed(POST, plate_1={"legs": "+z 3, +x 5, -z 3, -x 5"}), "runs into|run into")):
            with self.subTest(words), self.assertRaisesRegex(w.PlanError, words):
                w.plan(spec)
        for name in ("k_factor", "etch_bend_marks"):
            spec = changed(RAIL)
            del spec[name]
            with self.assertRaisesRegex(w.PlanError, name):
                w.plan(spec)


if __name__ == "__main__":
    unittest.main()
