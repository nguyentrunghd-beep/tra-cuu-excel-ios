from pathlib import Path
import flet as ft
import openpyxl

SHEET_NAME = "Cau_Hoi_Dap_An"
COL_CAU_HOI_IDX = 3  # Cột D (đếm từ 0)
COL_DAP_AN_IDX = 5  # Cột F (đếm từ 0)


def doc_cau_hoi_tu_excel(file_path: str) -> list[tuple[str, str]]:
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        if SHEET_NAME not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy sheet '{SHEET_NAME}'.")

        ws = wb[SHEET_NAME]
        rows_iter = ws.iter_rows(values_only=True)
        header = next(rows_iter, None)
        if header is None or len(header) <= max(COL_CAU_HOI_IDX, COL_DAP_AN_IDX):
            raise ValueError("Sheet không đủ cột D (cột 4) và cột F (cột 6).")

        danh_sach: list[tuple[str, str]] = []
        for row in rows_iter:
            cau_hoi = "" if row[COL_CAU_HOI_IDX] is None else str(row[COL_CAU_HOI_IDX]).strip()
            dap_an = "" if row[COL_DAP_AN_IDX] is None else str(row[COL_DAP_AN_IDX]).strip()
            if cau_hoi or dap_an:
                danh_sach.append((cau_hoi, dap_an))
        return danh_sach
    finally:
        wb.close()


def main(page: ft.Page) -> None:
    page.title = "Tra cứu Câu hỏi & Đáp án"
    page.scroll = ft.ScrollMode.AUTO
    page.padding = 16

    du_lieu: list[tuple[str, str]] = []

    lbl_trang_thai = ft.Text(
        "Chưa chọn file Excel (.xlsx).",
        color=ft.Colors.GREY_700,
        size=13,
    )
    txt_tu_khoa = ft.TextField(
        label="Nhập từ khóa cần tìm",
        hint_text="Nhập từ khóa...",
        expand=True,
    )
    chk_tim_dap_an = ft.Checkbox(label="Tìm cả trong cột Đáp án (F)", value=False)
    ds_ket_qua = ft.Column(spacing=10)

    def tim_kiem(_=None) -> None:
        ds_ket_qua.controls.clear()
        if not du_lieu:
            ds_ket_qua.controls.append(
                ft.Text("⚠️ Hãy chọn file Excel trước.", color=ft.Colors.AMBER_800)
            )
            page.update()
            return

        kw = (txt_tu_khoa.value or "").strip().lower()
        if not kw:
            ds_ket_qua.controls.append(
                ft.Text("⚠️ Vui lòng nhập từ khóa.", color=ft.Colors.AMBER_800)
            )
            page.update()
            return

        ket_qua = [
            (q, a)
            for q, a in du_lieu
            if (kw in q.lower()) or (chk_tim_dap_an.value and kw in a.lower())
        ]

        if not ket_qua:
            ds_ket_qua.controls.append(ft.Text("Không tìm thấy câu hỏi phù hợp."))
        else:
            ds_ket_qua.controls.append(
                ft.Text(f"Tìm thấy {len(ket_qua)} kết quả:", weight=ft.FontWeight.BOLD)
            )
            for i, (q, a) in enumerate(ket_qua, start=1):
                ds_ket_qua.controls.append(
                    ft.Card(
                        content=ft.Container(
                            padding=12,
                            content=ft.Column(
                                [
                                    ft.Text(f"{i}. Câu hỏi: {q}", weight=ft.FontWeight.BOLD),
                                    ft.Text(f"Đáp án: {a}"),
                                ],
                                spacing=4,
                            ),
                        )
                    )
                )
        page.update()

    def khi_chon_file(e: ft.FilePickerResultEvent) -> None:
        nonlocal du_lieu
        if not e.files:
            return
        file_path = e.files[0].path
        if not file_path:
            lbl_trang_thai.value = "❌ Không lấy được đường dẫn file."
            lbl_trang_thai.color = ft.Colors.RED_700
            page.update()
            return
        try:
            du_lieu = doc_cau_hoi_tu_excel(file_path)
            lbl_trang_thai.value = (
                f"✔ {Path(file_path).name} | Sheet '{SHEET_NAME}' ({len(du_lieu)} câu)"
            )
            lbl_trang_thai.color = ft.Colors.GREEN_700
        except Exception as ex:
            du_lieu = []
            lbl_trang_thai.value = f"❌ Lỗi: {ex}"
            lbl_trang_thai.color = ft.Colors.RED_700
        page.update()

    file_picker = ft.FilePicker(on_result=khi_chon_file)
    page.overlay.append(file_picker)
    txt_tu_khoa.on_submit = tim_kiem

    page.add(
        ft.ElevatedButton(
            "Chọn file Excel",
            icon=ft.Icons.UPLOAD_FILE,
            on_click=lambda _: file_picker.pick_files(
                allowed_extensions=["xlsx"], allow_multiple=False
            ),
        ),
        lbl_trang_thai,
        ft.Row([txt_tu_khoa, ft.ElevatedButton("Tìm", on_click=tim_kiem)]),
        chk_tim_dap_an,
        ft.Divider(),
        ds_ket_qua,
    )


if __name__ == "__main__":
    ft.app(target=main)
