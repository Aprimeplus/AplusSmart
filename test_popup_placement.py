from popup_placement import target_position

SECOND = (1920, 0, 3840, 1040)                 # จอที่สองอยู่ด้านขวาของจอหลัก
APP = (2000, 50, 3600, 950)


def test_popup_on_same_screen_is_left_alone():
    assert target_position((2100, 100, 2700, 600), APP, SECOND) is None
    assert target_position((1920, 0, 2200, 200), APP, SECOND) is None      # มุมจอ ไม่อยู่กลางแอปก็ไม่ย้าย


def test_popup_on_other_screen_moves_to_parent_center():
    assert target_position((300, 200, 900, 600), APP, SECOND) == (2500, 300, 600, 400)


def test_popup_off_screen_and_too_big_is_clamped():
    x, y, w, h = target_position((-5000, -5000, -2000, -3000), APP, SECOND)
    assert (w, h) == (1920, 1040)
    assert (x, y) == (1920, 0)


def test_negative_coordinates_left_monitor():
    left = (-1920, 0, 0, 1040)
    assert target_position((100, 100, 500, 400), (-1800, 100, -200, 900), left) == (-1200, 350, 400, 300)
