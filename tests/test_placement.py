"""Where append_to_page puts the first new item (pure layout math; OneNote isn't touched).

Run: uv run --with pytest pytest tests/test_placement.py
"""
from onenote_bridge.layout import IMAGE_CLEAR_IN, Box, PageLayout, first_y, gap_under, snap

SMALL = 1 / 6


def squares_below(y: float, bottom: float) -> float:
    return (y - bottom) / SMALL


def test_two_squares_under_handwriting():
    # Stor 445 › Final Exam › Part 1: the writing ends at 13.40 inches
    y = first_y(13.40, SMALL, 0.0, 2 * SMALL, below_image=False)
    assert abs(y - snap(y, SMALL)) < 1e-6  # on a grid line
    assert 2 <= squares_below(y, 13.40) < 3


def test_on_a_line_already():
    y = first_y(10.0, SMALL, 0.0, 2 * SMALL, below_image=False)
    assert abs(y - (10.0 + 2 * SMALL)) < 1e-6


def test_page_ending_with_unworked_image_gets_no_work_space():
    # The bug: a page whose lowest thing is an image with nothing written under it
    # got ~3.5 inches of blank space before the new image.
    lay = PageLayout(outlines=[Box(0.5, 17.7, 6.5, 0.3)], inline=[(5.0, 2.812)],
                     ink=Box(1.7, 1.7, 5.0, 13.4 - 1.7))
    bottom = 17.7 + 2.812 + 0.3  # image plus its caption line
    below_image = lay.ends_with_image(bottom)
    assert below_image
    y = first_y(bottom, SMALL, 0.0, 2 * SMALL, below_image)
    assert y - bottom >= IMAGE_CLEAR_IN - 1e-6  # clear of the image's own box
    assert y - bottom < IMAGE_CLEAR_IN + SMALL  # and no more than that


def test_medium_grid_origin():
    med, oy = 0.39375, 0.145
    y = first_y(5.0, med, oy, 2 * med, below_image=False)
    assert abs((y - oy) / med - round((y - oy) / med)) < 1e-6
    assert 2 * med <= y - 5.0 < 3 * med


def test_no_work_space_between_images_by_default():
    # The user: "it should just put it 2 lines under the last thing always"
    assert gap_under(2 * SMALL, below_image=False) == 2 * SMALL
    assert gap_under(2 * SMALL, below_image=True) == IMAGE_CLEAR_IN  # only the box-join minimum
    assert gap_under(2 * SMALL, below_image=True, work=3.0) == 3.0  # only when asked for
