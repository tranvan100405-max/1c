// Module đặc quyền dùng chung cho kiểm tra vai trò và cập nhật chéo vai an toàn

Function NguoiDungHienTai() Export
	Return SessionParameters.NguoiDungHienTai;
EndFunction

Function LaSep(NguoiDung = Undefined) Export
	If NguoiDung = Undefined Then
		Return SessionParameters.LaSep;
	EndIf;
	Return CoVai(Enums.VaiTro.Sep, NguoiDung);
EndFunction

Function CoVai(VaiTroCanKiemTra, NguoiDung = Undefined) Export
	If NguoiDung = Undefined Then
		NguoiDung = SessionParameters.NguoiDungHienTai;
	EndIf;
	If Not ValueIsFilled(NguoiDung) Or Not ValueIsFilled(VaiTroCanKiemTra) Then
		Return False;
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT TOP 1
		|	BangVaiTro.VaiTro AS VaiTro
		|FROM
		|	Catalog.NguoiDung.VaiTro AS BangVaiTro
		|WHERE
		|	BangVaiTro.Ref = &NguoiDung
		|	AND BangVaiTro.VaiTro = &VaiTro
		|	AND NOT BangVaiTro.Ref.DeletionMark";
	Query.SetParameter("NguoiDung", NguoiDung);
	Query.SetParameter("VaiTro", VaiTroCanKiemTra);
	Return Not Query.Execute().IsEmpty();
EndFunction

Procedure BaoLoi(NoiDung, Truong = "", DoiTuong = Undefined) Export
	Msg = New UserMessage;
	Msg.Text = NoiDung;
	If Not IsBlankString(Truong) Then
		Msg.Field = Truong;
	EndIf;
	If DoiTuong <> Undefined Then
		Msg.SetData(DoiTuong);
	EndIf;
	Msg.Message();
EndProcedure

Procedure KhoiTaoHangSoMacDinh() Export
	// Khởi tạo giá trị mặc định cho các hằng số nếu chưa có giá trị
	If Constants.HanCocMacDinh.Get() = 0 Then
		Constants.HanCocMacDinh.Set(24);
	EndIf;
	If Constants.HanCocToiThieu.Get() = 0 Then
		Constants.HanCocToiThieu.Set(2);
	EndIf;
	If Constants.HanCocToiDa.Get() = 0 Then
		Constants.HanCocToiDa.Set(72);
	EndIf;
	If Constants.SoDotToiThieuXepHang.Get() = 0 Then
		Constants.SoDotToiThieuXepHang.Set(30);
	EndIf;
EndProcedure

Function LayDuLieuDonCu(DonDatRef) Export
	Query = New Query;
	Query.Text =
		"SELECT
		|	DonDatTour.Posted AS Posted,
		|	DonDatTour.TrangThai AS TrangThai,
		|	DonDatTour.Dot AS Dot,
		|	DonDatTour.KhachHang AS KhachHang,
		|	DonDatTour.Sales AS Sales,
		|	DonDatTour.SoKhach AS SoKhach,
		|	DonDatTour.GiaChot AS GiaChot,
		|	DonDatTour.HanCocGio AS HanCocGio,
		|	DonDatTour.HanGiu AS HanGiu,
		|	DonDatTour.TrangThaiDuyetGia AS TrangThaiDuyetGia,
		|	DonDatTour.GiaDuocDuyet AS GiaDuocDuyet,
		|	DonDatTour.NguoiDuyet AS NguoiDuyet,
		|	DonDatTour.LyDoHuy AS LyDoHuy,
		|	DonDatTour.PhiPhat AS PhiPhat
		|FROM
		|	Document.DonDatTour AS DonDatTour
		|WHERE
		|	DonDatTour.Ref = &Ref";
	Query.SetParameter("Ref", DonDatRef);
	KetQua = Query.Execute();
	If KetQua.IsEmpty() Then
		Return Undefined;
	EndIf;
	Selection = KetQua.Select();
	Selection.Next();
	DuLieu = New Structure;
	DuLieu.Insert("Posted", Selection.Posted);
	DuLieu.Insert("TrangThai", Selection.TrangThai);
	DuLieu.Insert("Dot", Selection.Dot);
	DuLieu.Insert("KhachHang", Selection.KhachHang);
	DuLieu.Insert("Sales", Selection.Sales);
	DuLieu.Insert("SoKhach", Selection.SoKhach);
	DuLieu.Insert("GiaChot", Selection.GiaChot);
	DuLieu.Insert("HanCocGio", Selection.HanCocGio);
	DuLieu.Insert("HanGiu", Selection.HanGiu);
	DuLieu.Insert("TrangThaiDuyetGia", Selection.TrangThaiDuyetGia);
	DuLieu.Insert("GiaDuocDuyet", Selection.GiaDuocDuyet);
	DuLieu.Insert("NguoiDuyet", Selection.NguoiDuyet);
	DuLieu.Insert("LyDoHuy", Selection.LyDoHuy);
	DuLieu.Insert("PhiPhat", Selection.PhiPhat);
	Return DuLieu;
EndFunction

Function LayDuLieuPhieuCu(PhieuRef) Export
	Query = New Query;
	Query.Text =
		"SELECT
		|	PhieuThuChi.Posted AS Posted,
		|	PhieuThuChi.DonDat AS DonDat,
		|	PhieuThuChi.LoaiPhieu AS LoaiPhieu,
		|	PhieuThuChi.SoTien AS SoTien
		|FROM
		|	Document.PhieuThuChi AS PhieuThuChi
		|WHERE
		|	PhieuThuChi.Ref = &Ref";
	Query.SetParameter("Ref", PhieuRef);
	KetQua = Query.Execute();
	If KetQua.IsEmpty() Then
		Return Undefined;
	EndIf;
	Selection = KetQua.Select();
	Selection.Next();
	DuLieu = New Structure;
	DuLieu.Insert("Posted", Selection.Posted);
	DuLieu.Insert("DonDat", Selection.DonDat);
	DuLieu.Insert("LoaiPhieu", Selection.LoaiPhieu);
	DuLieu.Insert("SoTien", Selection.SoTien);
	Return DuLieu;
EndFunction

Function DotDaCoDonThamChieu(DotRef) Export
	Query = New Query;
	Query.Text =
		"SELECT TOP 1
		|	DonDatTour.Ref AS Ref
		|FROM
		|	Document.DonDatTour AS DonDatTour
		|WHERE
		|	DonDatTour.Dot = &Dot";
	Query.SetParameter("Dot", DotRef);
	Return Not Query.Execute().IsEmpty();
EndFunction

Function SoDuCongNoDon(DonDatRef) Export
	Query = New Query;
	Query.Text =
		"SELECT
		|	ISNULL(CongNoKhachBalance.PhaiThuBalance, 0) AS PhaiThu,
		|	ISNULL(CongNoKhachBalance.DaThuBalance, 0) AS DaThu
		|FROM
		|	AccumulationRegister.CongNoKhach.Balance(, DonDat = &DonDat) AS CongNoKhachBalance";
	Query.SetParameter("DonDat", DonDatRef);
	KetQua = Query.Execute();
	PhaiThu = 0;
	DaThu = 0;
	If Not KetQua.IsEmpty() Then
		Selection = KetQua.Select();
		Selection.Next();
		PhaiThu = Selection.PhaiThu;
		DaThu = Selection.DaThu;
	EndIf;
	Return New Structure("PhaiThu, DaThu, ConNo", PhaiThu, DaThu, PhaiThu - DaThu);
EndFunction

Procedure CapNhatTrangThaiDonTuPhieuThuChi(DonDatRef, LoaiPhieu) Export
	// Chỉ Kế toán hoặc Sếp mới được kích hoạt chuyển trạng thái đơn từ Phiếu thu chi
	If Not (CoVai(Enums.VaiTro.KeToan) Or CoVai(Enums.VaiTro.Sep)) Then
		Raise "Chỉ Kế toán hoặc Sếp được ghi phiếu thu chi cập nhật đơn.";
	EndIf;

	DonObj = DonDatRef.GetObject();
	If DonObj = Undefined Then
		Raise "Không tìm thấy đơn đặt tour liên quan.";
	EndIf;

	// Bước 1: Nếu là phiếu Cọc và đơn đang GiuCho -> chuyển sang DaCoc
	If LoaiPhieu = Enums.LoaiPhieu.Coc And DonObj.TrangThai = Enums.TrangThaiDon.GiuCho Then
		DonObj.TrangThai = Enums.TrangThaiDon.DaCoc;
		DonObj.AdditionalProperties.Insert("TuPhieuThuChi", True);
		DonObj.Write(DocumentWriteMode.Posting);
	EndIf;

	// Bước 2: Nếu đơn đang DaCoc và còn nợ <= 0 -> chuyển sang DaThuDu
	If DonObj.TrangThai = Enums.TrangThaiDon.DaCoc Then
		CongNo = SoDuCongNoDon(DonDatRef);
		If CongNo.ConNo <= 0 Then
			DonObj = DonDatRef.GetObject();
			DonObj.TrangThai = Enums.TrangThaiDon.DaThuDu;
			DonObj.AdditionalProperties.Insert("TuPhieuThuChi", True);
			DonObj.Write(DocumentWriteMode.Posting);
		EndIf;
	EndIf;
EndProcedure

Procedure HoanTatDon(DonDatRef) Export
	// Lệnh Hoàn tất tay Giai đoạn 1: chỉ Sếp hoặc Điều hành
	If Not (CoVai(Enums.VaiTro.Sep) Or CoVai(Enums.VaiTro.DieuHanh)) Then
		Raise "Chỉ Sếp hoặc Điều hành được hoàn tất đơn.";
	EndIf;

	BeginTransaction();
	Try
		Khoa = New DataLock;
		MucKhoa = Khoa.Add("Document.DonDatTour");
		MucKhoa.Mode = DataLockMode.Exclusive;
		MucKhoa.SetValue("Ref", DonDatRef);
		Khoa.Lock();

		DonObj = DonDatRef.GetObject();
		If DonObj.TrangThai <> Enums.TrangThaiDon.DaThuDu Then
			Raise "Chỉ được hoàn tất đơn ở trạng thái Đã thu đủ.";
		EndIf;
		DonObj.TrangThai = Enums.TrangThaiDon.HoanTat;
		DonObj.AdditionalProperties.Insert("TuLenhHoanTat", True);
		DonObj.Write(DocumentWriteMode.Posting);

		CommitTransaction();
	Except
		If TransactionActive() Then
			RollbackTransaction();
		EndIf;
		Raise;
	EndTry;
EndProcedure

// --- Đồng bộ Catalog.NguoiDung với InfoBaseUsers (Cách 1) ---

Function DanhSachTaiKhoan1C() Export
	KetQua = New Array;
	For Each User1C In InfoBaseUsers.GetUsers() Do
		TenHienThi = ?(IsBlankString(User1C.FullName), User1C.Name, User1C.Name + " (" + User1C.FullName + ")");
		KetQua.Add(New Structure("UUID, Name, FullName, TenHienThi", User1C.UUID, User1C.Name, User1C.FullName, TenHienThi));
	EndDo;
	Return KetQua;
EndFunction

Function LayVaiTroTuTaiKhoan1C(TaiKhoanUUID) Export
	DanhSachVai = New Array;
	If Not ValueIsFilled(TaiKhoanUUID) Then
		Return DanhSachVai;
	EndIf;
	User1C = InfoBaseUsers.FindByUUID(TaiKhoanUUID);
	If User1C = Undefined Then
		Return DanhSachVai;
	EndIf;
	For Each RoleMD In User1C.Roles Do
		If RoleMD.Name = "Sep" Then
			DanhSachVai.Add(Enums.VaiTro.Sep);
		ElsIf RoleMD.Name = "Sales" Then
			DanhSachVai.Add(Enums.VaiTro.Sales);
		ElsIf RoleMD.Name = "DieuHanh" Then
			DanhSachVai.Add(Enums.VaiTro.DieuHanh);
		ElsIf RoleMD.Name = "KeToan" Then
			DanhSachVai.Add(Enums.VaiTro.KeToan);
		EndIf;
	EndDo;
	Return DanhSachVai;
EndFunction

Function DongBoNguoiDungTuTaiKhoan1C() Export
	// Chỉ cho phép tài khoản có quyền Administration hoặc vai Sep
	If Not (AccessRight("Administration", Metadata) Or LaSep()) Then
		Raise "Chỉ Sếp hoặc Quản trị viên được đồng bộ tài khoản 1C.";
	EndIf;

	KhoiTaoHangSoMacDinh();
	SoDongBo = 0;
	TaiKhoanHT = InfoBaseUsers.CurrentUser();

	For Each User1C In InfoBaseUsers.GetUsers() Do
		// Tìm bản ghi NguoiDung theo TaiKhoanId trước
		Query = New Query;
		Query.Text =
			"SELECT TOP 1
			|	NguoiDung.Ref AS Ref
			|FROM
			|	Catalog.NguoiDung AS NguoiDung
			|WHERE
			|	NguoiDung.TaiKhoanId = &TaiKhoanId
			|	AND NOT NguoiDung.DeletionMark";
		Query.SetParameter("TaiKhoanId", User1C.UUID);
		KetQua = Query.Execute();

		If Not KetQua.IsEmpty() Then
			Sel = KetQua.Select();
			Sel.Next();
			Obj = Sel.Ref.GetObject();
		Else
			Obj = Catalogs.NguoiDung.CreateItem();
			Obj.TaiKhoanId = User1C.UUID;
		EndIf;

		TenChuan = ?(IsBlankString(User1C.FullName), User1C.Name, User1C.FullName);
		Obj.Description = TenChuan;

		// Tự động đồng bộ bảng phần VaiTro theo đúng Role 1C
		Obj.VaiTro.Clear();
		CoVaiSepNay = False;
		For Each Vai In LayVaiTroTuTaiKhoan1C(User1C.UUID) Do
			DongMoi = Obj.VaiTro.Add();
			DongMoi.VaiTro = Vai;
			If Vai = Enums.VaiTro.Sep Then
				CoVaiSepNay = True;
			EndIf;
		EndDo;

		Obj.Write();
		If TaiKhoanHT <> Undefined And User1C.UUID = TaiKhoanHT.UUID Then
			SessionParameters.NguoiDungHienTai = Obj.Ref;
			SessionParameters.LaSep = CoVaiSepNay;
		EndIf;
		SoDongBo = SoDongBo + 1;
	EndDo;

	Return SoDongBo;
EndFunction
