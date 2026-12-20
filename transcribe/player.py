# -*- coding: utf-8 -*-
"""เล่นเสียงช่วงสั้น ๆ สำหรับหน้าตรวจแก้ (miniaudio: ใช้ได้ทั้ง Windows / Mac / Linux ไม่ต้องติดตั้งอะไรเพิ่ม)
- เล่นช่วง start-end ของไฟล์ เปลี่ยนความเร็วได้โดยเสียงไม่เพี้ยนสูงต่ำ (overlap-add)
- รายงานตำแหน่งที่กำลังเล่น ให้หน้าจอแสดงเวลา
"""
from __future__ import annotations

import os
import threading
import time

import numpy as np

SR = 24000


def stretch(x: np.ndarray, speed: float) -> np.ndarray:
    """เปลี่ยนความเร็วเสียงพูดโดยคงระดับเสียง (WSOLA แบบง่าย) int16 -> int16"""
    if abs(speed - 1.0) < 0.01 or len(x) < SR // 5:
        return x
    y = x.astype(np.float32)
    n = int(0.04 * SR)                 # เฟรม 40 ms
    hs = n // 2                        # ระยะเลื่อนฝั่งเขียน
    ha = int(round(hs * speed))        # ระยะเลื่อนฝั่งอ่าน
    tol = n // 4                       # ค้นหาตำแหน่งที่คลื่นต่อกันเนียนที่สุด
    win = np.hanning(n).astype(np.float32)
    out_len = int(len(y) / speed) + n * 2
    out = np.zeros(out_len, np.float32)
    norm = np.zeros(out_len, np.float32)
    prev = y[:n].copy()
    pos_in, pos_out = 0, 0
    while pos_in + n + tol < len(y) and pos_out + n < out_len:
        lo, hi = max(0, pos_in - tol), min(len(y) - n, pos_in + tol)
        target = prev[hs:hs + n // 2] if len(prev) >= hs + n // 2 else None
        best = pos_in
        if target is not None and hi > lo:
            seg = y[lo:hi + n // 2]
            if len(seg) >= len(target):
                c = np.correlate(seg, target, mode="valid")
                best = lo + int(np.argmax(c[:hi - lo + 1]))
        frame = y[best:best + n]
        if len(frame) < n:
            break
        out[pos_out:pos_out + n] += frame * win
        norm[pos_out:pos_out + n] += win
        prev = y[best:best + n + hs] if best + n + hs <= len(y) else frame
        pos_in += ha
        pos_out += hs
    norm[norm < 1e-3] = 1.0
    z = (out / norm)[:pos_out + n]
    return np.clip(z, -32768, 32767).astype(np.int16)


class Player:
    """เล่นเสียงทีละช่วง callback ไม่เรียกจาก thread หน้าจอ: หน้าจอให้อ่าน position / playing เอง"""

    def __init__(self):
        self.dev = None
        self.playing = False
        self.start_s = 0.0
        self.speed = 1.0
        self._pos_frames = 0
        self._token = 0
        self.error = ""
        self.lock = threading.Lock()

    @property
    def position(self) -> float:
        return self.start_s + self._pos_frames / SR * self.speed

    def stop(self):
        with self.lock:
            self._token += 1
            self.playing = False
            if self.dev is not None:
                try:
                    self.dev.close()
                except Exception:  # noqa: BLE001
                    pass
                self.dev = None

    def play_samples(self, x: np.ndarray, start_s: float, speed: float = 1.0):
        """เล่นเสียง int16 mono 24 kHz (เรียกจาก thread ใดก็ได้)"""
        import miniaudio
        self.stop()
        y = stretch(x, speed)
        with self.lock:
            self._token += 1
            token = self._token
            self.start_s, self.speed, self._pos_frames = start_s, speed, 0

            def gen():
                pos = 0
                need = yield b""
                while pos < len(y) and token == self._token:
                    chunk = y[pos:pos + need]
                    pos += len(chunk)
                    self._pos_frames = pos
                    need = yield chunk.tobytes()
                if token == self._token:
                    self.playing = False

            try:
                kw = {}
                if os.environ.get("ARUNLAB_ASR_NULL_AUDIO"):   # ทดสอบในเครื่องที่ไม่มีลำโพง (CI)
                    kw["backends"] = [miniaudio.Backend.NULL]
                self.dev = miniaudio.PlaybackDevice(output_format=miniaudio.SampleFormat.SIGNED16, nchannels=1,
                                                    sample_rate=SR, buffersize_msec=120, **kw)
                g = gen()
                next(g)
                self.dev.start(g)
                self.playing = True
                self.error = ""
            except Exception as e:  # noqa: BLE001  ไม่มีลำโพง/ไดรเวอร์เสียง
                self.dev = None
                self.playing = False
                self.error = f"เล่นเสียงไม่ได้: {e}"

    def wait(self, timeout: float = 60):
        t0 = time.time()
        while self.playing and time.time() - t0 < timeout:
            time.sleep(0.02)
