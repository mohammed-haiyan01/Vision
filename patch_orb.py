import shutil

shutil.copy("vision.py", "vision_backup_before_waves.py")
src = open("vision.py", encoding="utf-8").read()

NEW = '''    def draw_sphere(self, p, t, cx, cy, R):
        # How strong each wave size is (change these numbers to your taste)
        BIG_WAVE = 0.11
        MID_WAVE = 0.07
        SMALL_WAVE = 0.035

        s = self.speak_amt
        lv = self.level
        X, Y, Z = self.X, self.Y, self.Z

        # gentle movement all the time
        calm = np.sin(3.0 * X + t * 1.2) * np.sin(3.3 * Y - t * 0.9) * np.sin(2.7 * Z + t * 1.1)

        # three wave sizes, each pulsing at its own speed
        low = s * (0.35 + 0.65 * lv) * (0.6 + 0.4 * math.sin(t * 3.1))
        mid = s * (0.30 + 0.70 * lv) * (0.6 + 0.4 * math.sin(t * 5.7 + 1.0))
        high = s * (0.25 + 0.75 * lv) * (0.6 + 0.4 * math.sin(t * 8.3 + 2.0))

        big_wave = np.sin(1.7 * X + 1.2 * Z + t * 2.4) * np.sin(1.3 * Y - t * 1.9 + 0.7)
        mid_wave = np.sin(4.5 * X - t * 4.2) * np.sin(4.0 * Y + 3.0 * Z + t * 3.6)
        small_wave = np.sin(11.0 * Y - t * 9.0) * np.sin(9.0 * X + 8.0 * Z + t * 7.5)

        k = (1.0 + 0.02 * math.sin(t * 1.5) + 0.035 * calm
             + BIG_WAVE * low * big_wave
             + MID_WAVE * mid * mid_wave
             + SMALL_WAVE * high * small_wave
             + 0.03 * s * lv)
        k = np.clip(k, 0.7, 1.4)

        ang = t * 0.30
        ca, sa = math.cos(ang), math.sin(ang)
        x = (X * ca + Z * sa) * k
        z = (-X * sa + Z * ca) * k
        y = Y * k
        tilt = 0.35
        cb, sb = math.cos(tilt), math.sin(tilt)
        y2 = y * cb - z * sb
        z2 = y * sb + z * cb

        f = 1.0 / (1.0 - 0.15 * z2)
        px = cx + R * x * f
        py = cy + R * y2 * f

        rim = 1.0 - np.minimum(1.0, np.abs(z2))
        alpha = (30 + 215 * rim ** 1.8) * (0.65 + 0.35 * (z2 + 1.0) / 2.0)
        alpha = alpha * (1.0 + 0.25 * s)

        pen = QPen()
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setWidthF(max(1.3, R / 85.0))
        for lo, hi, a_val in ((0, 70, 55), (70, 130, 105), (130, 190, 160), (190, 9999, 230)):
            m = (alpha >= lo) & (alpha < hi)
            if not m.any():
                continue
            pen.setColor(QColor(225, 235, 255, a_val))
            p.setPen(pen)
            p.drawPoints(polygon(px[m], py[m]))

'''

start = src.index("    def draw_sphere(")
end = src.index("    def draw_rings(")
src = src[:start] + NEW + src[end:]
src = src.replace("        self.draw_rings(p, t, cx, cy, R)\n", "")
open("vision.py", "w", encoding="utf-8").write(src)
print("Done: the rings are removed and the sphere has the new waves.")
