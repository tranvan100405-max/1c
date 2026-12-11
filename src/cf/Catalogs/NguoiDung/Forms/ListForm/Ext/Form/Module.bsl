&AtClient
Procedure DongBoTaiKhoan1C(Command)
	SoLuong = DongBoTaiKhoan1CAtServer();
	Items.List.Refresh();
	ShowUserNotification(
		"Đồng bộ người dùng",
		,
		"Đã đồng bộ " + Format(SoLuong, "NG=0") + " tài khoản 1C cùng vai trò tương ứng."
	);
EndProcedure

&AtServerNoContext
Function DongBoTaiKhoan1CAtServer()
	Return DungChungServer.DongBoNguoiDungTuTaiKhoan1C();
EndFunction
