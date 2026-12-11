&AtServer
Procedure OnCreateAtServer(Cancel, StandardProcessing)
	// Nạp danh sách tài khoản 1C vào dropdown chọn
	Items.TaiKhoan1C.ChoiceList.Clear();
	For Each TK In DungChungServer.DanhSachTaiKhoan1C() Do
		ChuoiUUID = String(TK.UUID);
		Items.TaiKhoan1C.ChoiceList.Add(ChuoiUUID, TK.TenHienThi);
		If ValueIsFilled(Object.TaiKhoanId) And Object.TaiKhoanId = TK.UUID Then
			TaiKhoan1C = ChuoiUUID;
		EndIf;
	EndDo;
EndProcedure

&AtClient
Procedure TaiKhoan1COnChange(Item)
	CapNhatTuTaiKhoan1CAtServer();
EndProcedure

&AtServer
Procedure CapNhatTuTaiKhoan1CAtServer()
	If IsBlankString(TaiKhoan1C) Then
		Return;
	EndIf;
	MaUUID = New UUID(TaiKhoan1C);
	Object.TaiKhoanId = MaUUID;

	// Tự điền tên hiển thị nếu đang trống
	If IsBlankString(Object.Description) Then
		For Each TK In DungChungServer.DanhSachTaiKhoan1C() Do
			If TK.UUID = MaUUID Then
				Object.Description = ?(IsBlankString(TK.FullName), TK.Name, TK.FullName);
				Break;
			EndIf;
		EndDo;
	EndIf;

	// Tự đồng bộ bảng phần VaiTro theo đúng Role 1C (không cần nhập tay)
	Object.VaiTro.Clear();
	For Each Vai In DungChungServer.LayVaiTroTuTaiKhoan1C(MaUUID) Do
		DongMoi = Object.VaiTro.Add();
		DongMoi.VaiTro = Vai;
	EndDo;
EndProcedure
