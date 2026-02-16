"""Generate icon in InfoCaption style: blue/purple circle with speech bubble tail + yellow bell."""

from PIL import Image, ImageDraw
import math

SIZE = 512
CENTER = SIZE // 2
RADIUS = SIZE // 2 - 30

# Colors matched from reference
BLUE = (115, 103, 240)
BLUE_DARK = (80, 70, 200)
YELLOW_LIGHT = (255, 210, 60)
YELLOW_DARK = (240, 180, 30)

img = Image.new("RGBA", (SIZE, SIZE), (0, 0, 0, 0))
draw = ImageDraw.Draw(img)

# --- Speech bubble tail (bottom-left, like InfoCaption) ---
tail_points = [
    (CENTER - RADIUS * 0.55, CENTER + RADIUS * 0.75),
    (CENTER - RADIUS * 0.95, CENTER + RADIUS * 1.15),
    (CENTER - RADIUS * 0.15, CENTER + RADIUS * 0.92),
]
draw.polygon(tail_points, fill=BLUE_DARK)

# --- Shadow circle (offset for depth) ---
draw.ellipse(
    [CENTER - RADIUS + 8, CENTER - RADIUS + 8,
     CENTER + RADIUS + 8, CENTER + RADIUS + 8],
    fill=(60, 50, 160, 60),
)

# --- Main circle ---
draw.ellipse(
    [CENTER - RADIUS, CENTER - RADIUS,
     CENTER + RADIUS, CENTER + RADIUS],
    fill=BLUE,
)

# --- Yellow bell ---
bell_cx = CENTER
bell_cy = CENTER - 10
bell_scale = RADIUS * 0.52

# Bell body (rounded trapezoid shape using ellipse + rectangle)
# Top dome
dome_r = bell_scale * 0.55
draw.ellipse(
    [bell_cx - dome_r, bell_cy - dome_r * 1.1,
     bell_cx + dome_r, bell_cy + dome_r * 0.5],
    fill=YELLOW_LIGHT,
)

# Bell flare (wider bottom part)
flare_top = bell_cy + dome_r * 0.1
flare_bot = bell_cy + bell_scale * 0.85
flare_w_top = dome_r * 0.9
flare_w_bot = bell_scale * 0.85

# Draw bell body as polygon
body_points = [
    (bell_cx - flare_w_top, flare_top),
    (bell_cx + flare_w_top, flare_top),
    (bell_cx + flare_w_bot, flare_bot),
    (bell_cx - flare_w_bot, flare_bot),
]
draw.polygon(body_points, fill=YELLOW_LIGHT)

# Bell rim (wider bar at bottom)
rim_h = bell_scale * 0.12
rim_w = bell_scale * 0.95
draw.rounded_rectangle(
    [bell_cx - rim_w, flare_bot - 2,
     bell_cx + rim_w, flare_bot + rim_h],
    radius=rim_h // 2,
    fill=YELLOW_DARK,
)

# Bell top knob (small circle on top)
knob_r = bell_scale * 0.12
knob_y = bell_cy - dome_r * 0.95
draw.ellipse(
    [bell_cx - knob_r, knob_y - knob_r,
     bell_cx + knob_r, knob_y + knob_r],
    fill=YELLOW_DARK,
)

# Bell clapper (small circle hanging below)
clapper_r = bell_scale * 0.1
clapper_y = flare_bot + rim_h + clapper_r + 4
draw.ellipse(
    [bell_cx - clapper_r, clapper_y - clapper_r,
     bell_cx + clapper_r, clapper_y + clapper_r],
    fill=YELLOW_DARK,
)

# --- Save as .ico (multiple sizes for Windows) ---
img_256 = img.resize((256, 256), Image.LANCZOS)
img_128 = img.resize((128, 128), Image.LANCZOS)
img_64 = img.resize((64, 64), Image.LANCZOS)
img_48 = img.resize((48, 48), Image.LANCZOS)
img_32 = img.resize((32, 32), Image.LANCZOS)
img_16 = img.resize((16, 16), Image.LANCZOS)

img_256.save(
    "icon.ico",
    format="ICO",
    sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    append_images=[img_128, img_64, img_48, img_32, img_16],
)

img.save("icon.png")
print("Saved icon.ico and icon.png")
