&AtServer
Procedure OnCreateAtServer(Cancel, StandardProcessing)
	TaiDanhSachAtServer();
EndProcedure

&AtServer
Procedure TaiDanhSachAtServer()
	BangDuLieu = UuTienServer.DanhSachDotChoSales();
	DanhSachDot.Load(BangDuLieu);
EndProcedure

&AtClient
Procedure TaiLai(Command)
	TaiDanhSachAtServer();
EndProcedure

&AtClient
Procedure TaoDon(Command)
	DongHienTai = Items.DanhSachDot.CurrentData;
	If DongHienTai = Undefined Then
		Return;
	EndIf;
	ThamSo = New Structure("Dot", DongHienTai.Dot);
	OpenForm("Document.DonDatTour.ObjectForm", ThamSo);
EndProcedure

&AtClient
Procedure DangKyCho(Command)
	DongHienTai = Items.DanhSachDot.CurrentData;
	If DongHienTai = Undefined Then
		Return;
	EndIf;
	ThongBaoServerCall.DangKyChoTour(DongHienTai.Dot);
	ShowUserNotification("Chờ tour", , "Đã đăng ký nhận thông báo khi đợt có chỗ trống.");
EndProcedure
