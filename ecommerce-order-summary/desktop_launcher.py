"""启动 Windows 便携版，使用桌面窗口管理本地服务。"""

from threading import Thread
from tkinter import Tk, messagebox, ttk
from webbrowser import open as open_browser

from werkzeug.serving import make_server

from app import create_app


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

    def quit_app():
        server.shutdown()
        server.server_close()
        window.destroy()

    panel = ttk.Frame(window, padding=24)
    panel.pack(fill="both", expand=True)
    ttk.Label(panel, text="订单汇总工具正在运行").pack(anchor="w")
    ttk.Label(panel, text="关闭此窗口会退出工具。").pack(anchor="w", pady=(6, 14))
    ttk.Button(panel, text="打开汇总页面", command=open_page).pack(side="left")
    ttk.Button(panel, text="退出", command=quit_app).pack(side="left", padx=(8, 0))
    window.protocol("WM_DELETE_WINDOW", quit_app)
    Thread(target=server.serve_forever, daemon=True).start()
    window.after(100, open_page)
    window.mainloop()


if __name__ == "__main__":
    main()
