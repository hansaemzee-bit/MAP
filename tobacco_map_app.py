import math
import os
import threading
import time
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from tkinter import filedialog, messagebox, ttk


class TobaccoMapApp:
    """기존 소매인 위치 기준 도보권(50m/100m) 범위 지도 생성 앱."""

    ADDRESS_COL = "업소도로명주소"
    NAME_COL = "업소명"

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("담배 소매인 도보권 지도 생성 프로그램")
        self.root.geometry("560x340")
        self.root.resizable(False, False)

        self.distance_option = tk.StringVar(value="100")
        self.address_cache: dict[str, tuple[float | None, float | None]] = {}
        self.latest_debug_log = ""

        frame = tk.Frame(root, padx=20, pady=20)
        frame.pack(fill="both", expand=True)

        tk.Label(frame, text="도보권 기준 선택", font=("맑은 고딕", 11, "bold")).pack(pady=(0, 8))

        radio_frame = tk.Frame(frame)
        radio_frame.pack()
        tk.Radiobutton(radio_frame, text="50M", variable=self.distance_option, value="50").pack(side="left", padx=8)
        tk.Radiobutton(radio_frame, text="100M", variable=self.distance_option, value="100").pack(side="left", padx=8)

        tk.Button(frame, text="엑셀 파일 선택", command=self.load_file, width=22).pack(pady=16)

        self.progress = ttk.Progressbar(frame, length=480, mode="determinate")
        self.progress.pack(pady=8)

        self.status_label = tk.Label(frame, text="대기 중", fg="#444")
        self.status_label.pack(pady=6)

    def _set_status(self, text: str) -> None:
        self.root.after(0, lambda: self.status_label.config(text=text))

    def _set_progress_max(self, maximum: int) -> None:
        self.root.after(0, lambda: self.progress.config(maximum=maximum, value=0))

    def _set_progress_value(self, value: int) -> None:
        self.root.after(0, lambda: self.progress.config(value=value))

    def _show_error(self, title: str, msg: str) -> None:
        self.root.after(0, lambda: messagebox.showerror(title, msg))

    def _show_detailed_error(self, title: str, summary: str, detail: str) -> None:
        def _open() -> None:
            win = tk.Toplevel(self.root)
            win.title(title)
            win.geometry("900x520")
            tk.Label(win, text=summary, anchor="w", justify="left", fg="#b00020").pack(fill="x", padx=10, pady=10)

            frame = tk.Frame(win)
            frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))
            scrollbar = tk.Scrollbar(frame)
            scrollbar.pack(side="right", fill="y")
            text = tk.Text(frame, wrap="word", yscrollcommand=scrollbar.set)
            text.pack(side="left", fill="both", expand=True)
            scrollbar.config(command=text.yview)
            text.insert("1.0", detail)
            text.config(state="disabled")

        self.root.after(0, _open)

    def _write_debug_log(self, detail: str) -> str:
        filename = f"tobacco_map_debug_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        with open(filename, "w", encoding="utf-8") as f:
            f.write(detail)
        self.latest_debug_log = os.path.abspath(filename)
        return self.latest_debug_log

    @staticmethod
    def _normalize_address(address: str) -> list[str]:
        import re

        base = (address or "").strip()
        if not base:
            return [""]

        stripped = re.sub(r"\([^)]*\)", "", base).strip()
        no_dot = re.sub(r"[.]", " ", stripped)
        no_dot = re.sub(r"\s+", " ", no_dot).strip()
        no_floor = re.sub(r"\b(B?\d+F|\d+층|지하\d+층)\b", "", no_dot, flags=re.IGNORECASE)
        no_floor = re.sub(r"\s+", " ", no_floor).strip()

        core_match = re.search(r"^(.*?길\s*(?:지하\s*)?\d+(?:-\d+)?)", stripped)
        if not core_match:
            core_match = re.search(r"^(.*?로\s*(?:지하\s*)?\d+(?:-\d+)?)", stripped)
        core_road = core_match.group(1).strip() if core_match else ""

        candidates: list[str] = []
        for c in [core_road, stripped, no_dot, no_floor, base]:
            if c and c not in candidates:
                candidates.append(c)
        return candidates

    def load_file(self) -> None:
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if not file_path:
            return
        threading.Thread(target=self.process_data, args=(file_path,), daemon=True).start()

    def process_data(self, file_path: str) -> None:
        try:
            import pandas as pd

            self._set_status("엑셀 파일 로딩 중...")
            df = pd.read_excel(file_path)

            if self.ADDRESS_COL not in df.columns:
                self._show_error("오류", f"'{self.ADDRESS_COL}' 컬럼이 없습니다.")
                self._set_status("실패")
                return

            if self.NAME_COL not in df.columns:
                df[self.NAME_COL] = "이름없음"

            df[self.ADDRESS_COL] = df[self.ADDRESS_COL].astype(str).str.strip()
            unique_addresses = [a for a in df[self.ADDRESS_COL].dropna().unique().tolist() if a and a != "nan"]

            self._set_status("주소 좌표 변환 중...")
            self._set_progress_max(len(unique_addresses))
            geocode_stats = self._parallel_geocode(unique_addresses)

            df[["lat", "lon"]] = df[self.ADDRESS_COL].apply(
                lambda x: pd.Series(self.address_cache.get(x, (None, None)))
            )

            self._set_status("도보권 폴리곤 생성 중...")
            radius = int(self.distance_option.get())
            map_obj = self._build_map(df, radius)
            if map_obj is None:
                unresolved_examples = df[df["lat"].isna()][[self.NAME_COL, self.ADDRESS_COL]].head(20)
                detail = (
                    "[지도 생성 실패] 유효한 좌표가 0건입니다.\n\n"
                    f"- 총 행 수: {len(df)}\n"
                    f"- 지오코딩 성공 건수: {geocode_stats['success']}\n"
                    f"- 지오코딩 실패 건수: {geocode_stats['failed']}\n"
                    f"- Nominatim 429 건수: {geocode_stats['rate_limited']}\n"
                    f"- ArcGIS 폴백 성공 건수: {geocode_stats['arcgis_success']}\n"
                    f"- 예외 건수: {geocode_stats['exceptions']}\n\n"
                    "[실패 주소 예시 최대 20건]\n"
                    f"{unresolved_examples.to_string(index=False)}\n\n"
                    "[예외 상세]\n"
                    + "\n".join(geocode_stats["error_samples"])
                )
                log_path = self._write_debug_log(detail)
                self._show_detailed_error("유효한 좌표 없음", f"상세 로그: {log_path}", detail)
                self._set_status("실패")
                return

            self._save_map_with_dialog(map_obj)

        except Exception:
            import traceback

            detail = f"[Unhandled Exception]\n{traceback.format_exc()}"
            log_path = self._write_debug_log(detail)
            self._show_detailed_error("오류", f"오류가 발생했습니다. 로그: {log_path}", detail)
            self._set_status("실패")

    def _parallel_geocode(self, unique_addresses: list[str]) -> dict:
        from geopy.exc import GeocoderRateLimited
        from geopy.geocoders import ArcGIS, Nominatim

        uncached = [addr for addr in unique_addresses if addr not in self.address_cache]
        done = len(unique_addresses) - len(uncached)
        self._set_progress_value(done)

        stats = {
            "success": 0,
            "failed": 0,
            "exceptions": 0,
            "rate_limited": 0,
            "arcgis_success": 0,
            "cache_hits": done,
            "cache_miss": len(uncached),
            "error_samples": [],
        }

        if not uncached:
            stats["success"] = done
            return stats

        nominatim = Nominatim(user_agent="tobacco_map_app_stable_geocode", timeout=8)
        arcgis = ArcGIS(timeout=6)

        progress = done
        for address in uncached:
            candidates = self._normalize_address(address)
            resolved = (None, None)
            err: str | None = None

            for cand in candidates:
                for attempt in range(2):
                    try:
                        loc = nominatim.geocode(cand, exactly_one=True, language="ko")
                        if loc:
                            resolved = (loc.latitude, loc.longitude)
                            break
                    except GeocoderRateLimited as exc:
                        stats["rate_limited"] += 1
                        err = f"GeocoderRateLimited: {exc}"
                        time.sleep(0.7 + attempt * 0.6)
                    except Exception as exc:
                        err = f"{type(exc).__name__}: {exc}"
                        break

                if resolved[0] is not None:
                    break

                try:
                    arc = arcgis.geocode(cand)
                    if arc:
                        resolved = (arc.latitude, arc.longitude)
                        stats["arcgis_success"] += 1
                        break
                except Exception as exc:
                    err = f"ArcGIS {type(exc).__name__}: {exc}"

            self.address_cache[address] = resolved
            if resolved[0] is None:
                stats["failed"] += 1
                if err:
                    stats["exceptions"] += 1
                    if len(stats["error_samples"]) < 30:
                        stats["error_samples"].append(f"- {address} => {err} | candidates={candidates}")
            else:
                stats["success"] += 1

            progress += 1
            self._set_progress_value(progress)
            time.sleep(0.22)

        stats["success"] += stats["cache_hits"]
        if not stats["error_samples"]:
            stats["error_samples"].append("- 예외 없음 (단순 미매칭 주소 포함)")
        return stats

    @staticmethod
    def _fetch_osrm_distances(origin, points):
        import requests

        coord_query = ";".join([f"{origin[1]:.8f},{origin[0]:.8f}"] + [f"{lon:.8f},{lat:.8f}" for lat, lon in points])
        destinations = ";".join(str(i) for i in range(1, len(points) + 1))
        url = (
            "https://router.project-osrm.org/table/v1/foot/"
            f"{coord_query}?sources=0&destinations={destinations}&annotations=distance"
        )
        res = requests.get(url, timeout=10)
        res.raise_for_status()
        return res.json().get("distances", [[None]])[0]

    def _build_walking_isochrone_polygon_exact(self, lat: float, lon: float, radius_m: int):
        bearings = list(range(0, 360, 15))

        low = [max(10.0, radius_m * 0.3)] * len(bearings)
        high = [max(radius_m * 2.5, 250.0)] * len(bearings)

        for _ in range(6):
            mid_points = []
            mids = []
            for i, b in enumerate(bearings):
                mid = (low[i] + high[i]) / 2.0
                mids.append(mid)
                rad = math.radians(b)
                d_lat = (mid / 111320.0) * math.cos(rad)
                d_lon = (mid / (111320.0 * max(0.1, math.cos(math.radians(lat))))) * math.sin(rad)
                mid_points.append((lat + d_lat, lon + d_lon))

            distances = self._fetch_osrm_distances((lat, lon), mid_points)

            for i, d in enumerate(distances):
                if d is None:
                    high[i] = mids[i]
                elif d <= radius_m:
                    low[i] = mids[i]
                else:
                    high[i] = mids[i]

        polygon = []
        for i, b in enumerate(bearings):
            dist = low[i]
            rad = math.radians(b)
            d_lat = (dist / 111320.0) * math.cos(rad)
            d_lon = (dist / (111320.0 * max(0.1, math.cos(math.radians(lat))))) * math.sin(rad)
            polygon.append((lat + d_lat, lon + d_lon))

        return polygon if len(polygon) >= 8 else None

    def _build_isochrones_parallel(self, rows, radius: int):
        def worker(item):
            idx, row = item
            lat, lon = float(row["lat"]), float(row["lon"])
            try:
                poly = self._build_walking_isochrone_polygon_exact(lat, lon, radius)
            except Exception:
                poly = None
            return idx, poly

        max_workers = min(10, max(4, os.cpu_count() or 4))
        out = {}
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = [executor.submit(worker, item) for item in rows]
            for fut in as_completed(futures):
                idx, poly = fut.result()
                out[idx] = poly
        return out

    def _build_map(self, df, radius: int):
        import folium
        from folium.plugins import Geocoder

        valid_points = df[df["lat"].notna() & df["lon"].notna()]
        if valid_points.empty:
            return None

        center = [valid_points["lat"].mean(), valid_points["lon"].mean()]
        map_obj = folium.Map(location=center, zoom_start=15, control_scale=True)
        Geocoder(collapsed=False, add_marker=True, position="topright").add_to(map_obj)

        rows = list(valid_points.iterrows())
        isochrones = self._build_isochrones_parallel(rows, radius)

        for idx, row in rows:
            poly = isochrones.get(idx)
            if poly:
                folium.Polygon(
                    locations=poly,
                    color="#cc0000",
                    fill=True,
                    fill_opacity=0.18,
                    weight=2,
                    tooltip=f"도보 {radius}m 범위",
                ).add_to(map_obj)

            folium.Marker(
                location=(row["lat"], row["lon"]),
                popup=f"{row[self.NAME_COL]}\n{row[self.ADDRESS_COL]}",
                tooltip=row[self.NAME_COL],
            ).add_to(map_obj)

        return map_obj

    def _save_map_with_dialog(self, map_obj) -> None:
        temp_file = "_tobacco_map_temp.html"
        map_obj.save(temp_file)

        def ask_and_save() -> None:
            target = filedialog.asksaveasfilename(
                title="지도를 저장할 위치와 파일명을 선택하세요",
                defaultextension=".html",
                filetypes=[("HTML files", "*.html")],
                initialfile="tobacco_map.html",
            )

            if not target:
                os.remove(temp_file)
                self.status_label.config(text="저장이 취소되었습니다.")
                return

            os.replace(temp_file, target)
            self.status_label.config(text=f"완료! 저장 위치: {target}")
            messagebox.showinfo("완료", f"지도 파일이 저장되었습니다.\n{target}")

        self.root.after(0, ask_and_save)


if __name__ == "__main__":
    root = tk.Tk()
    app = TobaccoMapApp(root)
    root.mainloop()
