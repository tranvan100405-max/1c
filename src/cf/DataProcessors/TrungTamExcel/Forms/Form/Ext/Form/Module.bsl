&AtServer
Procedure OnCreateAtServer(Cancel, StandardProcessing)
	TuNgay = BegOfMonth(CurrentSessionDate());
	DenNgay = EndOfDay(CurrentSessionDate());
EndProcedure

&AtClient
Async Procedure XuatSoThuChi(Command)
	DiaChiTam = XuatSoThuChiAtServer();
	If Not IsBlankString(DiaChiTam) Then
		Await GetFileFromServerAsync(DiaChiTam, "SoThuChi.xlsx");
	EndIf;
EndProcedure

&AtServer
Function XuatSoThuChiAtServer()
	XuLy = FormAttributeToValue("Object");
	DuongDan = XuLy.XuatSoThuChiXLSX(TuNgay, DenNgay);
	DuLieu = New BinaryData(DuongDan);
	DeleteFiles(DuongDan);
	Return PutToTempStorage(DuLieu, UUID);
EndFunction

&AtClient
Async Procedure XuatCongNo(Command)
	DiaChiTam = XuatCongNoAtServer();
	If Not IsBlankString(DiaChiTam) Then
		Await GetFileFromServerAsync(DiaChiTam, "CongNoKhach.xlsx");
	EndIf;
EndProcedure

&AtServer
Function XuatCongNoAtServer()
	XuLy = FormAttributeToValue("Object");
	DuongDan = XuLy.XuatCongNoKhachXLSX();
	DuLieu = New BinaryData(DuongDan);
	DeleteFiles(DuongDan);
	Return PutToTempStorage(DuLieu, UUID);
EndFunction

&AtClient
Async Procedure TaiLenKhachHang(Command)
	ThamSoHoi = New PutFilesDialogParameters;
	ThamSoHoi.Title = "Chọn file Excel danh sách khách hàng";
	ThamSoHoi.Filter = "Excel (*.xlsx)|*.xlsx";
	KetQuaDuaLen = Await PutFileToServerAsync(, , , ThamSoHoi);
	If KetQuaDuaLen = Undefined Then
		Return;
	EndIf;
	KetQuaTaiLen = XuLyTaiLenKhachHangAtServer(KetQuaDuaLen.Address, KetQuaDuaLen.FileRef.Name);
EndProcedure

&AtServer
Function XuLyTaiLenKhachHangAtServer(DiaChiTam, TenFile)
	DuLieu = GetFromTempStorage(DiaChiTam);
	DuongDanTam = GetTempFileName("xlsx");
	DuLieu.Write(DuongDanTam);
	XuLy = FormAttributeToValue("Object");
	KQ = XuLy.TaiLenKhachHangTuXLSX(DuongDanTam, TenFile);
	DeleteFiles(DuongDanTam);
	If KQ.ThanhCong Then
		Return "Thành công: Đã ghi " + Format(KQ.SoDongGhi, "NG=0") + " khách hàng.";
	Else
		Return "Thất bại (không ghi dòng nào):" + Chars.LF + StrConcat(KQ.DanhSachLoi, Chars.LF);
	EndIf;
EndFunction
