// Tạo thông báo chéo vai và xử lý đăng ký chờ tour

Procedure GuiChoNguoi(NguoiNhan, Loai, NoiDung, DoiTuong = Undefined) Export
	If Not ValueIsFilled(NguoiNhan) Then
		Return;
	EndIf;
	ThongBaoObj = Catalogs.ThongBao.CreateItem();
	ThongBaoObj.Description = Left(NoiDung, 150);
	ThongBaoObj.NguoiNhan = NguoiNhan;
	ThongBaoObj.Loai = Loai;
	ThongBaoObj.NoiDung = Left(NoiDung, 500);
	ThongBaoObj.DaDoc = False;
	ThongBaoObj.Ngay = CurrentSessionDate();
	If DoiTuong <> Undefined Then
		ThongBaoObj.DoiTuong = DoiTuong;
	EndIf;
	ThongBaoObj.Write();
EndProcedure

Procedure GuiChoVai(VaiTro, Loai, NoiDung, DoiTuong = Undefined) Export
	Query = New Query;
	Query.Text =
		"SELECT DISTINCT
		|	BangVaiTro.Ref AS NguoiDung
		|FROM
		|	Catalog.NguoiDung.VaiTro AS BangVaiTro
		|WHERE
		|	BangVaiTro.VaiTro = &VaiTro
		|	AND NOT BangVaiTro.Ref.DeletionMark";
	Query.SetParameter("VaiTro", VaiTro);
	Selection = Query.Execute().Select();
	While Selection.Next() Do
		GuiChoNguoi(Selection.NguoiDung, Loai, NoiDung, DoiTuong);
	EndDo;
EndProcedure

Procedure ThongBaoCoChoTrong(DotRef) Export
	If Not ValueIsFilled(DotRef) Then
		Return;
	EndIf;
	SoChoTrong = QuyChoServer.ChoTrong(DotRef);
	If SoChoTrong <= 0 Then
		Return;
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT
		|	DangKyChoTour.NguoiDung AS NguoiDung
		|FROM
		|	InformationRegister.DangKyChoTour AS DangKyChoTour
		|WHERE
		|	DangKyChoTour.Dot = &Dot";
	Query.SetParameter("Dot", DotRef);
	Selection = Query.Execute().Select();
	NoiDung = "Tour bạn đang chờ vừa có chỗ trống: " + Format(SoChoTrong, "NG=0") + " chỗ.";
	While Selection.Next() Do
		GuiChoNguoi(Selection.NguoiDung, Enums.LoaiThongBao.CoChoTrong, NoiDung, DotRef);
	EndDo;
EndProcedure

Procedure XoaDangKyCho(NguoiDungRef, DotRef) Export
	If Not ValueIsFilled(NguoiDungRef) Or Not ValueIsFilled(DotRef) Then
		Return;
	EndIf;
	RecordManager = InformationRegisters.DangKyChoTour.CreateRecordManager();
	RecordManager.NguoiDung = NguoiDungRef;
	RecordManager.Dot = DotRef;
	RecordManager.Delete();
EndProcedure

Procedure DangKyCho(DotRef) Export
	NguoiDungHT = SessionParameters.NguoiDungHienTai;
	If Not ValueIsFilled(NguoiDungHT) Or Not ValueIsFilled(DotRef) Then
		Return;
	EndIf;
	If Not (DungChungServer.CoVai(Enums.VaiTro.Sales, NguoiDungHT) Or DungChungServer.CoVai(Enums.VaiTro.Sep, NguoiDungHT)) Then
		Raise "Chỉ Sales hoặc Sếp được đăng ký chờ tour.";
	EndIf;
	RecordManager = InformationRegisters.DangKyChoTour.CreateRecordManager();
	RecordManager.NguoiDung = NguoiDungHT;
	RecordManager.Dot = DotRef;
	RecordManager.NgayDangKy = CurrentSessionDate();
	RecordManager.Write(True);
EndProcedure
