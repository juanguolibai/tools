"""启动 Windows 便携版，使用桌面窗口管理本地服务。"""

from queue import Empty, SimpleQueue
from threading import Thread
from tkinter import Tk, messagebox, ttk
from webbrowser import open as open_browser

from PIL import Image, ImageDraw
from pystray import Icon, Menu, MenuItem
from werkzeug.serving import make_server

from app import create_app


def tray_image():
    image = Image.new("RGBA", (64, 64))
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((0, 0, 63, 63), radius=12, fill="#006b5d")
    for x, top in ((12, 32), (27, 22), (42, 12)):
        draw.rectangle((x, top, x + 9, 51), fill="white")
    return image


def main():
    window = Tk()
    window.title("多平台订单汇总工具")
    window.resizable(False, False)
    try:
        server = make_server("127.0.0.1", 0, create_app(), threaded=True)
    except (OSError, SystemExit) as error:
        messagebox.showerror("启动失败", f"无法启动本地订单服务。\n{error}", parent=window)
        window.destroy()
        return

    address = f"http://127.0.0.1:{server.server_port}/"

    def open_page():
        if not open_browser(address):
            messagebox.showinfo("打开汇总页面", f"请在浏览器打开 {address}", parent=window)

    def show_window():
        window.deiconify()
        window.lift()
        window.focus_force()
        tray.visible = False

    def hide_window():
        if not ready:
            window.iconify()
            return
        try:
            tray.visible = True
        except OSError:
            window.iconify()
            return
        window.withdraw()

    def quit_app():
        tray.stop()
        server.shutdown()
        server.server_close()
        window.destroy()

    # 托盘回调运行在后台线程，所有 Tk 操作由主线程执行。
    actions = SimpleQueue()
    ready = False

    def poll_tray():
        nonlocal ready
        try:
            action = actions.get_nowait()
        except Empty:
            pass
        else:
            if action is quit_app:
                quit_app()
                return
            if action is None:
                ready = True
            else:
                action()
        window.after(100, poll_tray)

    tray = Icon(
        "order-summary", tray_image(), window.title(),
        Menu(
            MenuItem("显示窗口", lambda: actions.put(show_window), default=True),
            MenuItem("打开汇总页面", lambda: actions.put(open_page)),
            MenuItem("退出", lambda: actions.put(quit_app)),
        ),
    )
    tray.run_detached(setup=lambda icon: actions.put(None))
    window.after(100, poll_tray)

    panel = ttk.Frame(window, padding=24)
    panel.pack(fill="both", expand=True)
    ttk.Label(panel, text="订单汇总工具正在运行").pack(anchor="w")
    ttk.Label(panel, text="点 × 隐藏到系统托盘，点「退出」才会关闭工具。").pack(anchor="w", pady=(6, 14))
    ttk.Button(panel, text="打开汇总页面", command=open_page).pack(side="left")
    ttk.Button(panel, text="退出", command=quit_app).pack(side="left", padx=(8, 0))
    window.protocol("WM_DELETE_WINDOW", hide_window)
    Thread(target=server.serve_forever, daemon=True).start()
    window.after(100, open_page)
    window.mainloop()


if __name__ == "__main__":
    main()
