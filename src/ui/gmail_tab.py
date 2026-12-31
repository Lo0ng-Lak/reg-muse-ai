"""Isolated desktop tab for direct Muse.ai signup using pre-provided Gmails
and a single master Gmail IMAP mailbox for OTP retrieval.

Completely independent from the legacy temp-mail tabs (Muse.ai, Meta, Relogin):
uses its own proxy pool, Gmail list, master IMAP credentials, invite seed,
and dedicated Excel output file.
"""

from pathlib import Path
import threading
import tkinter as tk
from tkinter import messagebox, ttk

import gmail_imap
import gmail_mode_store
import paths
import storage
from coordinator import CardRunState, RunSettings
from ui.setup_panel import SetupError, SetupPanel


class GmailTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, padding=16)
        self.app = app
        self.coordinator = app.coordinator
        self.columnconfigure(0, weight=1)

        ttk.Label(
            self,
            text="Đăng ký Muse.ai bằng Gmail (Mail tổng)",
            font=("Segoe UI", 16, "bold"),
        ).grid(row=0, column=0, sticky="w")
        ttk.Label(
            self,
            text=(
                "Luồng tách biệt hoàn toàn: mở trình duyệt qua proxy → nhập Gmail "
                "→ lấy OTP từ mail tổng (chỉ nhận mail tạo mới 'Confirm your email "
                "for your new Meta account', tự bỏ qua mail đã có acc 'Use code ... to log in') "
                "→ nhập thẻ → lấy mã giới thiệu → nhập mã giới thiệu của luồng trước "
                "→ chỉ tài khoản tạo mới mới tính PASS và lưu file Excel riêng."
            ),
            wraplength=720,
        ).grid(row=1, column=0, sticky="ew", pady=(6, 0))

        # Section 1: Master Gmail IMAP configuration
        master_frame = ttk.LabelFrame(
            self, text="Mail tổng lấy mã OTP (Gmail IMAP)", padding=10
        )
        master_frame.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        master_frame.columnconfigure(1, weight=1)

        ttk.Label(master_frame, text="Email mail tổng:").grid(
            row=0, column=0, sticky="w"
        )
        self.master_email_entry = ttk.Entry(master_frame, width=36)
        self.master_email_entry.grid(
            row=0, column=1, sticky="ew", padx=(6, 6)
        )
        self.save_master_button = ttk.Button(
            master_frame, text="Lưu cấu hình", command=self._save_master_config
        )
        self.save_master_button.grid(row=0, column=2)
        self.test_imap_button = ttk.Button(
            master_frame, text="Kiểm tra IMAP", command=self._test_imap
        )
        self.test_imap_button.grid(row=0, column=3, padx=(6, 0))

        ttk.Label(master_frame, text="App Password:").grid(
            row=1, column=0, sticky="w", pady=(6, 0)
        )
        self.app_password_entry = ttk.Entry(master_frame, width=36, show="•")
        self.app_password_entry.grid(
            row=1, column=1, sticky="ew", padx=(6, 6), pady=(6, 0)
        )
        ttk.Label(
            master_frame,
            text="16 ký tự từ Google Account → Security → App passwords",
        ).grid(row=1, column=2, columnspan=2, sticky="w", pady=(6, 0))

        # Section 2: Pre-provided Gmail list
        list_frame = ttk.LabelFrame(
            self, text="Danh sách Gmail đăng ký (mỗi dòng 1 Gmail)", padding=10
        )
        list_frame.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        list_frame.columnconfigure(0, weight=1)

        self.gmail_list_text = tk.Text(list_frame, height=5, width=78)
        self.gmail_list_text.grid(row=0, column=0, sticky="ew")
        self.gmail_list_text.bind("<KeyRelease>", lambda _e: self.refresh_status())

        list_actions = ttk.Frame(list_frame)
        list_actions.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.import_file_button = ttk.Button(
            list_actions,
            text="Nạp file (.txt/.xlsx)…",
            command=self._import_gmail_file,
        )
        self.import_file_button.pack(side="left")
        self.prune_done_button = ttk.Button(
            list_actions,
            text="Xoá mail đã xong khỏi ô",
            command=self._prune_done_gmails,
        )
        self.prune_done_button.pack(side="left", padx=(6, 0))
        self.reset_used_button = ttk.Button(
            list_actions,
            text="Reset trạng thái đã dùng",
            command=self._reset_used_status,
        )
        self.reset_used_button.pack(side="left", padx=(6, 0))

        self.gmail_summary_var = tk.StringVar(value="")
        ttk.Label(list_frame, textvariable=self.gmail_summary_var).grid(
            row=2, column=0, sticky="w", pady=(6, 0)
        )

        # Section 3: Dedicated Excel output file
        out_row = ttk.Frame(self)
        out_row.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        out_row.columnconfigure(1, weight=1)
        ttk.Label(out_row, text="File Excel kết quả:").grid(
            row=0, column=0, sticky="w"
        )
        self.output_excel_entry = ttk.Entry(out_row, width=40)
        self.output_excel_entry.grid(row=0, column=1, sticky="ew", padx=(6, 6))
        self.browse_output_button = ttk.Button(
            out_row, text="Chọn nơi lưu…", command=self._browse_output_excel
        )
        self.browse_output_button.grid(row=0, column=2)
        self.open_output_button = ttk.Button(
            out_row, text="Mở file Excel", command=self._open_output_excel
        )
        self.open_output_button.grid(row=0, column=3, padx=(6, 0))

        # Section 4: Invite seed and Start button
        run_row = ttk.Frame(self)
        run_row.grid(row=5, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(run_row, text="Mã mời:").pack(side="left")
        self.invite_entry = ttk.Entry(run_row, width=10)
        self.invite_entry.pack(side="left", padx=(6, 12))
        self.single_invite_var = tk.BooleanVar(value=False)
        self.single_invite_check = ttk.Checkbutton(
            run_row,
            text="Chỉ dùng 1 mã mời này",
            variable=self.single_invite_var,
        )
        self.single_invite_check.pack(side="left", padx=(0, 12))
        self.start_button = ttk.Button(
            run_row,
            text="Bắt đầu đăng ký Gmail",
            command=self._start_gmail_registration,
        )
        self.start_button.pack(side="left")

        # Section 5: Card Vault directly inside GmailTab
        vault_frame = ttk.LabelFrame(self, text="Kho thẻ", padding=10)
        vault_frame.grid(row=6, column=0, sticky="ew", pady=(10, 0))
        vault_frame.columnconfigure(0, weight=1)
        self.vault_tree = ttk.Treeview(
            vault_frame,
            columns=("limit", "used", "status"),
            show="tree headings",
            height=4,
            selectmode="extended",
        )
        self.vault_tree.heading("#0", text="Tên thẻ")
        self.vault_tree.heading("limit", text="Giới hạn")
        self.vault_tree.heading("used", text="Đã dùng")
        self.vault_tree.heading("status", text="Trạng thái")
        self.vault_tree.column("#0", width=180)
        self.vault_tree.column("limit", width=70, anchor="center")
        self.vault_tree.column("used", width=70, anchor="center")
        self.vault_tree.column("status", width=140)
        self.vault_tree.grid(row=0, column=0, sticky="ew")
        self.vault_tree.bind("<<TreeviewSelect>>", self._on_vault_select)
        self.vault_tree.bind("<Control-a>", self._select_all_vault_cards)
        self.vault_tree.bind("<Control-A>", self._select_all_vault_cards)

        ttk.Label(
            vault_frame,
            text=(
                "Dán danh sách thẻ (mỗi dòng 1 thẻ: số thẻ|MM/YY|CVV, "
                "tùy chọn |ZIP|nhãn). Ô dán tự xoá ngay sau khi nhập."
            ),
            wraplength=700,
        ).grid(row=1, column=0, sticky="w", pady=(6, 4))
        self.bulk_card_text = tk.Text(vault_frame, height=3, width=78)
        self.bulk_card_text.grid(row=2, column=0, sticky="ew")
        self.import_bulk_button = ttk.Button(
            vault_frame,
            text="Nhập kho thẻ",
            command=self._import_bulk_cards,
        )
        self.import_bulk_button.grid(row=3, column=0, sticky="w", pady=(6, 0))

        vault_actions = ttk.Frame(vault_frame)
        vault_actions.grid(row=4, column=0, sticky="ew", pady=(8, 0))
        self.select_card_button = ttk.Button(
            vault_actions,
            text="Chọn thẻ này",
            command=self._select_vault_card,
        )
        self.select_card_button.pack(side="left")
        self.auto_rotate_button = ttk.Button(
            vault_actions,
            text="Tự động xoay",
            command=self._auto_rotate_cards,
        )
        self.auto_rotate_button.pack(side="left", padx=(6, 0))
        self.delete_vault_card_button = ttk.Button(
            vault_actions,
            text="Xoá thẻ đã chọn",
            command=self._delete_vault_card,
        )
        self.delete_vault_card_button.pack(side="left", padx=(6, 0))
        self.delete_all_cards_button = ttk.Button(
            vault_actions,
            text="Xoá hết thẻ",
            command=self._delete_all_vault_cards,
        )
        self.delete_all_cards_button.pack(side="left", padx=(6, 0))
        ttk.Label(vault_actions, text="Giới hạn / thẻ:").pack(
            side="left", padx=(12, 0)
        )
        self.card_limit_var = tk.IntVar(value=0)
        self.card_limit_spin = ttk.Spinbox(
            vault_actions,
            from_=0,
            to=100,
            width=5,
            textvariable=self.card_limit_var,
        )
        self.card_limit_spin.pack(side="left", padx=(6, 6))
        self.save_limit_button = ttk.Button(
            vault_actions,
            text="Lưu giới hạn",
            command=self._save_vault_limit,
        )
        self.save_limit_button.pack(side="left")
        self.apply_limit_all_button = ttk.Button(
            vault_actions,
            text="Áp dụng cho tất cả thẻ",
            command=self._apply_vault_limit_to_all,
        )
        self.apply_limit_all_button.pack(side="left", padx=(6, 0))

        # Section 6: Dedicated SetupPanel (isolated proxy pool & bad proxies)
        self.panel = SetupPanel(
            self,
            self.coordinator,
            pool_file=paths.data_file(gmail_mode_store.GMAIL_PROXIES_FILE),
            bad_file=paths.data_file(gmail_mode_store.GMAIL_BAD_PROXIES_FILE),
            show_provider=False,
        )
        self.panel.grid(row=7, column=0, sticky="ew", pady=(10, 0))

        self._load_initial()

    def _load_initial(self):
        cfg = gmail_mode_store.load_config()
        if cfg["master_email"]:
            self.master_email_entry.insert(0, cfg["master_email"])
        saved_pwd = gmail_mode_store.load_master_app_password()
        if saved_pwd:
            self.app_password_entry.insert(0, saved_pwd)
        self.output_excel_entry.insert(0, cfg["output_excel"])
        saved_list = gmail_mode_store.load_gmail_list_text().strip()
        if saved_list:
            self.gmail_list_text.insert("1.0", saved_list)
        saved_invite = gmail_mode_store.load_gmail_invite()
        if saved_invite:
            self.invite_entry.insert(0, saved_invite)
        self.refresh_status()

    def refresh_status(self):
        """Refresh Gmail pending/done counters and card vault table."""
        raw = self.gmail_list_text.get("1.0", "end")
        all_gmails = gmail_mode_store.parse_gmail_lines(raw)
        output_path = self.output_excel_entry.get().strip()
        counts = gmail_mode_store.gmail_counts(all_gmails, output_path)
        self.gmail_summary_var.set(
            f"Tổng: {counts['total']} Gmail · Chưa chạy: {counts['pending']} · "
            f"Pass (tạo mới): {counts['passed']} · "
            f"Acc cũ: {counts['existing']} · "
            f"Mất OTP (>2p): {counts['otp_timeout']}"
        )
        self._refresh_vault()

    def _refresh_vault(self):
        """Reload the card vault table from storage."""
        for item in self.vault_tree.get_children():
            self.vault_tree.delete(item)
        active = storage._load_vault_active()
        self._vault_cards = storage._load_vault()
        for card in self._vault_cards:
            if card["id"] == active:
                status = "Đang chọn"
            elif card["limit"] > 0 and card["used"] >= card["limit"]:
                status = "Đủ giới hạn"
            elif card["limit"] == 0:
                status = "Sẵn sàng (∞)"
            else:
                status = "Sẵn sàng"
            limit = card["limit"] if card["limit"] > 0 else "∞"
            self.vault_tree.insert(
                "",
                "end",
                iid=card["id"],
                text=card["label"],
                values=(limit, card["used"], status),
            )

    def _vault_selections(self):
        selected = set(self.vault_tree.selection())
        if not selected:
            return []
        return [
            card
            for card in getattr(self, "_vault_cards", [])
            if card["id"] in selected
        ]

    def _vault_selection(self):
        cards = self._vault_selections()
        return cards[0] if cards else None

    def _select_all_vault_cards(self, _event=None):
        if self.coordinator.running:
            return "break"
        children = self.vault_tree.get_children()
        if children:
            self.vault_tree.selection_set(children)
        return "break"

    def _on_vault_select(self, _event=None):
        card = self._vault_selection()
        if card is None:
            return
        self.card_limit_var.set(card["limit"])

    def _import_bulk_cards(self):
        if self.coordinator.running:
            return
        text = self.bulk_card_text.get("1.0", "end")
        self.bulk_card_text.delete("1.0", "end")
        if not text.strip():
            messagebox.showwarning(
                "Chưa có thẻ để nhập",
                "Dán danh sách thẻ vào ô trên — mỗi dòng 1 thẻ: số thẻ|MM/YY|CVV.",
            )
            return
        try:
            added, errors, skipped = storage._import_bulk_cards(text)
        except Exception as error:
            messagebox.showerror("Không nhập được thẻ", str(error))
            return
        self._refresh_vault()
        summary = []
        if added:
            summary.append(
                f"Đã thêm {len(added)} thẻ vào kho: {', '.join(added)}."
            )
        if errors:
            detail = "; ".join(
                f"dòng {line_no}: {reason}" for line_no, reason in errors
            )
            summary.append(f"{len(errors)} dòng lỗi — {detail}.")
        if skipped:
            summary.append(f"Đã bỏ qua {skipped} dòng không phải thẻ.")
        message = " ".join(summary) or "Không có dòng thẻ nào để nhập."
        if added and not errors:
            self.app.append_log(message)
        else:
            messagebox.showwarning("Kết quả nhập thẻ", message)
            self.app.append_log(message)

    def _select_vault_card(self):
        if self.coordinator.running:
            return
        card = self._vault_selection()
        if card is None:
            messagebox.showwarning(
                "Chưa chọn thẻ",
                "Chọn một thẻ trong danh sách kho thẻ trước.",
            )
            return
        storage._save_vault_active(card["id"])
        self._refresh_vault()
        self.app.append_log(
            f"Đã chọn thẻ {card['label']} — lượt chạy chỉ dùng thẻ này."
        )

    def _auto_rotate_cards(self):
        if self.coordinator.running:
            return
        storage._save_vault_active("")
        self._refresh_vault()
        self.app.append_log(
            "Đã chuyển kho thẻ sang chế độ tự động xoay theo thứ tự."
        )

    def _delete_vault_card(self):
        if self.coordinator.running:
            return
        cards = self._vault_selections()
        if not cards:
            messagebox.showwarning(
                "Chưa chọn thẻ",
                "Chọn một hoặc nhiều thẻ trong danh sách kho thẻ trước "
                "(giữ Ctrl / Shift để chọn nhiều thẻ, hoặc Ctrl+A để chọn hết).",
            )
            return
        if len(cards) == 1:
            prompt = f"Xoá thẻ {cards[0]['label']} khỏi kho thẻ?"
        else:
            prompt = f"Xoá {len(cards)} thẻ đã chọn khỏi kho thẻ?"
        if not messagebox.askokcancel("Xoá thẻ", prompt):
            return
        deleted = 0
        try:
            for card in cards:
                storage._delete_vault_card(card["id"])
                deleted += 1
        except Exception as error:
            self._refresh_vault()
            messagebox.showerror("Không xoá được thẻ", str(error))
            return
        self._refresh_vault()
        if deleted == 1:
            self.app.append_log(f"Đã xoá thẻ {cards[0]['label']} khỏi kho thẻ.")
        else:
            self.app.append_log(f"Đã xoá {deleted} thẻ khỏi kho thẻ.")

    def _delete_all_vault_cards(self):
        if self.coordinator.running:
            return
        cards = list(getattr(self, "_vault_cards", []))
        if not cards:
            messagebox.showinfo("Kho thẻ đang trống", "Không có thẻ nào để xoá.")
            return
        if not messagebox.askokcancel(
            "Xoá hết thẻ",
            f"Xoá toàn bộ {len(cards)} thẻ trong kho thẻ?",
        ):
            return
        try:
            for card in cards:
                storage._delete_vault_card(card["id"])
        except Exception as error:
            self._refresh_vault()
            messagebox.showerror("Không xoá được thẻ", str(error))
            return
        self._refresh_vault()
        self.app.append_log(f"Đã xoá toàn bộ {len(cards)} thẻ khỏi kho thẻ.")

    def _save_vault_limit(self):
        if self.coordinator.running:
            return
        cards = self._vault_selections()
        if not cards:
            messagebox.showwarning(
                "Chưa chọn thẻ",
                "Chọn một hoặc nhiều thẻ trong danh sách kho thẻ trước.",
            )
            return
        try:
            limit = int(self.card_limit_var.get())
        except (tk.TclError, ValueError):
            limit = 0
        limit = max(0, min(limit, 100))
        if len(cards) == 1:
            if not storage._set_vault_card_limit(cards[0]["id"], limit):
                messagebox.showerror(
                    "Không lưu được giới hạn", "Thẻ này không còn trong kho."
                )
                self._refresh_vault()
                return
            self._refresh_vault()
            limit_text = f"{limit} tài khoản" if limit > 0 else "không giới hạn"
            self.app.append_log(
                f"Đã đặt giới hạn thẻ {cards[0]['label']}: {limit_text}."
            )
            return
        count = storage._set_vault_card_limits([c["id"] for c in cards], limit)
        self._refresh_vault()
        limit_text = f"{limit} tài khoản" if limit > 0 else "không giới hạn"
        self.app.append_log(
            f"Đã đặt giới hạn {limit_text} cho {count} thẻ đã chọn."
        )

    def _apply_vault_limit_to_all(self):
        if self.coordinator.running:
            return
        try:
            limit = int(self.card_limit_var.get())
        except (tk.TclError, ValueError):
            limit = 0
        limit = max(0, min(limit, 100))
        count = storage._set_all_vault_card_limits(limit)
        if not count:
            messagebox.showwarning(
                "Kho thẻ đang trống",
                "Chưa có thẻ nào trong kho để đặt giới hạn.",
            )
            return
        self._refresh_vault()
        limit_text = f"{limit} tài khoản" if limit > 0 else "không giới hạn"
        self.app.append_log(
            f"Đã đặt giới hạn chung {limit_text} cho tất cả {count} thẻ trong kho."
        )

    def set_invite(self, code):
        """Update the isolated invite field when a lane harvests a new invite."""
        was_disabled = self.invite_entry.instate(["disabled"])
        if was_disabled:
            self.invite_entry.configure(state="normal")
        self.invite_entry.delete(0, "end")
        self.invite_entry.insert(0, code or "")
        if was_disabled:
            self.invite_entry.configure(state="disabled")

    def _save_master_config(self):
        master_email = self.master_email_entry.get().strip()
        app_password = self.app_password_entry.get().strip()
        output_excel = self.output_excel_entry.get().strip()
        if not master_email or "@" not in master_email:
            messagebox.showwarning(
                "Thiếu email mail tổng",
                "Nhập địa chỉ Gmail tổng dùng để nhận OTP.",
            )
            return
        if not app_password:
            messagebox.showwarning(
                "Thiếu App Password",
                "Nhập App Password (16 ký tự) của Gmail tổng rồi bấm Lưu cấu hình.",
            )
            return
        try:
            gmail_mode_store.save_config(
                master_email=master_email,
                output_excel=output_excel or str(gmail_mode_store.DEFAULT_OUTPUT_EXCEL),
            )
            gmail_mode_store.save_master_app_password(app_password)
        except Exception as error:
            messagebox.showerror(
                "Không lưu được cấu hình",
                f"Lỗi lưu cấu hình Mail tổng: {error}",
            )
            return
        self.app.append_log(
            f"Đã lưu Mail tổng ({master_email}) và App Password vào Windows Credential Manager."
        )

    def _test_imap(self):
        master_email = self.master_email_entry.get().strip()
        app_password = (
            self.app_password_entry.get().strip()
            or gmail_mode_store.load_master_app_password()
        )
        if not master_email or "@" not in master_email:
            messagebox.showwarning(
                "Thiếu email mail tổng",
                "Nhập địa chỉ Gmail tổng trước khi kiểm tra IMAP.",
            )
            return
        if not app_password:
            messagebox.showwarning(
                "Thiếu App Password",
                "Nhập App Password của Gmail tổng trước khi kiểm tra IMAP.",
            )
            return
        self.test_imap_button.configure(state="disabled")
        self.app.append_log(f"Đang kiểm tra kết nối IMAP cho {master_email}...")

        def _work():
            try:
                result = gmail_imap.test_connection(master_email, app_password)
                self.coordinator.events.put(
                    (
                        "log",
                        f"✔ Kết nối IMAP thành công ({master_email}) — "
                        f"INBOX đang có {result['inbox_count']} thư.",
                    )
                )
            except Exception as error:
                self.coordinator.events.put(
                    ("log", f"✘ Kiểm tra IMAP thất bại: {error}")
                )
            finally:
                try:
                    self.after(
                        0,
                        lambda: self.test_imap_button.configure(state="normal"),
                    )
                except Exception:
                    pass

        threading.Thread(target=_work, daemon=True).start()

    def _import_gmail_file(self):
        from tkinter import filedialog

        path = filedialog.askopenfilename(
            title="Chọn file danh sách Gmail",
            filetypes=[
                ("Text / Excel / CSV", "*.txt *.xlsx *.csv"),
                ("Tất cả", "*.*"),
            ],
        )
        if not path:
            return
        try:
            imported = gmail_mode_store.import_gmails_from_file(path)
        except Exception as error:
            messagebox.showerror("Không nạp được file", str(error))
            return
        if not imported:
            messagebox.showwarning(
                "Không tìm thấy email",
                "File đã chọn không có địa chỉ email hợp lệ nào.",
            )
            return
        current = gmail_mode_store.parse_gmail_lines(
            self.gmail_list_text.get("1.0", "end")
        )
        merged = gmail_mode_store.parse_gmail_lines(
            "\n".join(current + imported)
        )
        added = len(merged) - len(current)
        self.gmail_list_text.delete("1.0", "end")
        self.gmail_list_text.insert("1.0", "\n".join(merged))
        gmail_mode_store.save_gmail_list_text("\n".join(merged))
        self.refresh_status()
        self.app.append_log(
            f"Đã nạp {len(imported)} Gmail từ {Path(path).name} "
            f"(thêm mới {added}, tổng {len(merged)})."
        )

    def _prune_done_gmails(self):
        if self.coordinator.running:
            return
        all_gmails = gmail_mode_store.parse_gmail_lines(
            self.gmail_list_text.get("1.0", "end")
        )
        output_path = self.output_excel_entry.get().strip()
        pending = gmail_mode_store.pending_gmails(all_gmails, output_path)
        removed = len(all_gmails) - len(pending)
        if removed == 0:
            messagebox.showinfo(
                "Không có mail đã xong",
                "Không có Gmail nào trong ô nằm trong danh sách đã đăng ký xong.",
            )
            return
        self.gmail_list_text.delete("1.0", "end")
        if pending:
            self.gmail_list_text.insert("1.0", "\n".join(pending))
        gmail_mode_store.save_gmail_list_text("\n".join(pending))
        self.refresh_status()
        self.app.append_log(
            f"Đã xoá {removed} Gmail đã đăng ký xong khỏi ô danh sách (còn {len(pending)})."
        )

    def _reset_used_status(self):
        if self.coordinator.running:
            return
        if not messagebox.askokcancel(
            "Reset trạng thái đã dùng",
            "Xoá lịch sử đánh dấu Gmail đã dùng (gmail_used.json)?\n"
            "Lưu ý: các Gmail đã nằm trong file Excel kết quả hiện tại vẫn sẽ "
            "tự động được bỏ qua trừ khi bạn chọn file Excel mới.",
        ):
            return
        try:
            gmail_mode_store.reset_used_map()
        except OSError as error:
            messagebox.showerror("Không reset được", str(error))
            return
        self.refresh_status()
        self.app.append_log("Đã reset trạng thái đã dùng của chế độ Gmail.")

    def _browse_output_excel(self):
        from tkinter import filedialog

        path = filedialog.asksaveasfilename(
            title="Chọn file Excel lưu kết quả Gmail",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        self.output_excel_entry.delete(0, "end")
        self.output_excel_entry.insert(0, path)
        try:
            gmail_mode_store.save_config(output_excel=path)
        except OSError as error:
            messagebox.showerror("Không lưu được đường dẫn", str(error))
        self.refresh_status()

    def _open_output_excel(self):
        path = self.output_excel_entry.get().strip()
        if not path or not Path(path).is_file():
            messagebox.showwarning(
                "Chưa có file Excel",
                "Chưa có file kết quả Gmail nào được tạo. Hãy chạy đăng ký trước.",
            )
            return
        try:
            import os

            os.startfile(path)
        except OSError as error:
            messagebox.showerror("Không mở được Excel", str(error))

    def _run_cards(self):
        chosen, manual = storage.vault_cards_for_run()
        return (
            [
                CardRunState(
                    card_id=card["id"],
                    label=card["label"],
                    limit=card["limit"],
                    used=card["used"],
                )
                for card in chosen
            ],
            manual,
        )

    def _check_cards_before_run(self, cards, manual_card):
        if not cards:
            return True
        if manual_card:
            card = cards[0]
            if card.limit > 0 and card.used >= card.limit:
                messagebox.showwarning(
                    "Thẻ đã đủ giới hạn",
                    f"Thẻ {card.label} đã đủ giới hạn {card.limit} tài khoản. "
                    "Sang tab Muse.ai chọn thẻ khác hoặc tăng giới hạn rồi chạy lại.",
                )
                return False
            return True
        if all(card.limit > 0 and card.used >= card.limit for card in cards):
            messagebox.showwarning(
                "Toàn bộ thẻ đã đủ giới hạn",
                "Tất cả thẻ trong kho đều đã đủ giới hạn. "
                "Tăng giới hạn hoặc thêm thẻ ở tab Muse.ai rồi chạy lại.",
            )
            return False
        return True

    def _start_gmail_registration(self):
        if self.coordinator.running:
            return
        master_email = self.master_email_entry.get().strip()
        if not master_email or "@" not in master_email:
            messagebox.showwarning(
                "Thiếu Mail tổng",
                "Nhập địa chỉ Gmail tổng dùng để đọc mã OTP.",
            )
            return
        entered_pwd = self.app_password_entry.get().strip()
        saved_pwd = gmail_mode_store.load_master_app_password()
        if entered_pwd:
            try:
                gmail_mode_store.save_master_app_password(entered_pwd)
                saved_pwd = entered_pwd
            except Exception as error:
                messagebox.showerror(
                    "Không lưu được App Password", str(error)
                )
                return
        if not saved_pwd:
            messagebox.showwarning(
                "Thiếu App Password",
                "Nhập App Password của Gmail tổng rồi bấm Lưu cấu hình trước khi chạy.",
            )
            return

        output_excel = (
            self.output_excel_entry.get().strip()
            or str(gmail_mode_store.DEFAULT_OUTPUT_EXCEL)
        )
        try:
            gmail_mode_store.save_config(
                master_email=master_email,
                output_excel=output_excel,
            )
        except OSError as error:
            messagebox.showerror("Không lưu được cấu hình", str(error))
            return

        raw_list = self.gmail_list_text.get("1.0", "end")
        all_gmails = gmail_mode_store.save_gmail_list_text(raw_list)
        if not all_gmails:
            messagebox.showwarning(
                "Thiếu danh sách Gmail",
                "Dán danh sách Gmail (mỗi dòng 1 địa chỉ) hoặc nạp từ file trước khi chạy.",
            )
            return
        pending = gmail_mode_store.pending_gmails(all_gmails, output_excel)
        if not pending:
            messagebox.showinfo(
                "Đã đăng ký hết Gmail",
                f"Tất cả {len(all_gmails)} Gmail trong danh sách đều đã đăng ký xong.",
            )
            return

        try:
            setup = self.panel.read_setup()
        except SetupError as error:
            messagebox.showwarning(error.title, error.message)
            return

        cards, manual_card = self._run_cards()
        if not cards:
            if not messagebox.askokcancel(
                "Chưa có thẻ trong kho",
                "Chưa có thẻ nào trong kho. Mỗi tài khoản tới bước thẻ sẽ chờ "
                "bạn nhập tay trong cửa sổ Chromium (tối đa 4 phút). Vẫn chạy?",
            ):
                return
        if not self._check_cards_before_run(cards, manual_card):
            return

        invite = gmail_mode_store.save_gmail_invite(self.invite_entry.get())
        if not invite:
            seed = gmail_mode_store.last_invite_from_gmail_excel(output_excel)
            if seed:
                self.set_invite(seed)
                invite = gmail_mode_store.save_gmail_invite(seed)
                self.app.append_log(
                    f"Ô Mã mời trống — tự lấy mã {seed} từ file Excel Gmail làm đầu chuỗi."
                )

        single_invite = bool(self.single_invite_var.get())
        cfg = gmail_mode_store.load_config()
        settings = RunSettings(
            total=setup["total"],
            pool=setup["pool"],
            per_proxy=setup["per_proxy"],
            lanes=setup["lanes"],
            direct=setup["direct"],
            invite=invite,
            single_invite=single_invite,
            cards=cards,
            manual_card=manual_card,
            bad_file=self.panel.bad_file,
            bad_mapping=setup["bad_mapping"],
            ip_target=self.panel,
            headless=setup["headless"],
            gmail_mode=True,
            gmail_list=pending,
            gmail_master_email=master_email,
            gmail_imap_host=cfg["imap_host"],
            gmail_imap_port=cfg["imap_port"],
            gmail_output_path=output_excel,
        )
        try:
            self.app.on_run_started(self.panel)
            planned = (
                len(pending)
                if setup["total"] == 0
                else min(setup["total"], len(pending))
            )
            self.app.append_log(
                f"--- Bắt đầu CHẾ ĐỘ GMAIL (MAIL TỔNG): {planned}/{len(pending)} Gmail chưa chạy ---"
            )
            self.app.append_log(
                f"Mail tổng lấy OTP: {master_email} ({cfg['imap_host']}:{cfg['imap_port']}). "
                f"File xuất riêng: {Path(output_excel).name}."
            )
            if setup["direct"]:
                self.app.append_log(
                    "Chế độ kết nối: IP MÁY (VPN) — chạy trực tiếp qua IP máy."
                )
            else:
                self.app.append_log(
                    f"Kho proxy riêng Gmail: {len(setup['pool'])} proxy, "
                    f"mỗi proxy {setup['per_proxy']} tài khoản."
                )
            if not self.coordinator.start(settings):
                self.app.set_running(False)
                self.app.append_log(
                    "⛔ Đã có một lượt chạy khác đang chạy — bấm lại sau khi lượt đó xong."
                )
        except Exception as error:
            try:
                self.app.set_running(False)
            except Exception:
                pass
            self.app.append_log(
                f"⛔ Không bắt đầu được chế độ Gmail: {type(error).__name__}: {error}"
            )

    def set_running(self, running):
        self.panel.set_running(running)
        self.vault_tree.state(["disabled"] if running else ["!disabled"])
        state = "disabled" if running else "normal"
        for widget in (
            self.master_email_entry,
            self.app_password_entry,
            self.save_master_button,
            self.gmail_list_text,
            self.import_file_button,
            self.prune_done_button,
            self.reset_used_button,
            self.output_excel_entry,
            self.browse_output_button,
            self.invite_entry,
            self.single_invite_check,
            self.start_button,
            self.bulk_card_text,
            self.import_bulk_button,
            self.select_card_button,
            self.auto_rotate_button,
            self.delete_vault_card_button,
            self.delete_all_cards_button,
            self.card_limit_spin,
            self.save_limit_button,
            self.apply_limit_all_button,
        ):
            widget.configure(state=state)
        self.open_output_button.configure(state=state)
