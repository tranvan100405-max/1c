#If Server Or ThickClientOrdinaryApplication Or ExternalConnection Then

Function ChuanHoaSDT(GiaTri)
	Chuoi = TrimAll(String(GiaTri));
	Chuoi = StrReplace(Chuoi, " ", "");
	Chuoi = StrReplace(Chuoi, ".", "");
	Chuoi = StrReplace(Chuoi, "-", "");
	If StrStartsWith(Chuoi, "+84") Then
		Chuoi = "0" + Mid(Chuoi, 4);
	EndIf;
	Return Chuoi;
EndFunction

Function ChiGomChuSo(Chuoi)
	If IsBlankString(Chuoi) Then
		Return False;
	EndIf;
	For ChiSo = 1 To StrLen(Chuoi) Do
		KyTu = Mid(Chuoi, ChiSo, 1);
		If KyTu < "0" Or KyTu > "9" Then
			Return False;
		EndIf;
	EndDo;
	Return True;
EndFunction

Function XuatSoThuChiXLSX(TuNgay, DenNgay) Export
	// Xuất Sổ thu chi 7 cột ra file tạm .xlsx, trả về đường dẫn file tạm
	Query = New Query;
	Query.Text =
		"SELECT
		|	PhieuThuChi.Date AS Ngay,
		|	PhieuThuChi.Number AS SoPhieu,
		|	PhieuThuChi.LoaiPhieu AS LoaiPhieu,
		|	PhieuThuChi.DonDat AS DonDat,
		|	PhieuThuChi.DonDat.KhachHang AS KhachHang,
		|	PhieuThuChi.SoTien AS SoTien,
		|	PhieuThuChi.HinhThuc AS HinhThuc
		|FROM
		|	Document.PhieuThuChi AS PhieuThuChi
		|WHERE
		|	PhieuThuChi.Posted
		|	AND PhieuThuChi.Date BETWEEN &TuNgay AND &DenNgay
		|ORDER BY
		|	PhieuThuChi.Date ASC";
	Query.SetParameter("TuNgay", BegOfDay(TuNgay));
	Query.SetParameter("DenNgay", EndOfDay(DenNgay));

	TabDoc = New SpreadsheetDocument;
	TabDoc.Area(1, 1, 1, 1).Text = "Ngày";
	TabDoc.Area(1, 2, 1, 2).Text = "Số phiếu";
	TabDoc.Area(1, 3, 1, 3).Text = "Loại";
	TabDoc.Area(1, 4, 1, 4).Text = "Đơn";
	TabDoc.Area(1, 5, 1, 5).Text = "Khách";
	TabDoc.Area(1, 6, 1, 6).Text = "Số tiền";
	TabDoc.Area(1, 7, 1, 7).Text = "Hình thức";

	Dong = 2;
	Selection = Query.Execute().Select();
	While Selection.Next() Do
		TabDoc.Area(Dong, 1, Dong, 1).Text = Format(Selection.Ngay, "DF=dd/MM/yyyy HH:mm");
		TabDoc.Area(Dong, 2, Dong, 2).Text = TrimAll(Selection.SoPhieu);
		TabDoc.Area(Dong, 3, Dong, 3).Text = String(Selection.LoaiPhieu);
		TabDoc.Area(Dong, 4, Dong, 4).Text = String(Selection.DonDat);
		TabDoc.Area(Dong, 5, Dong, 5).Text = String(Selection.KhachHang);
		TabDoc.Area(Dong, 6, Dong, 6).Value = Selection.SoTien;
		TabDoc.Area(Dong, 7, Dong, 7).Text = String(Selection.HinhThuc);
		Dong = Dong + 1;
	EndDo;

	DuongDanTam = GetTempFileName("xlsx");
	TabDoc.Write(DuongDanTam, SpreadsheetDocumentFileType.XLSX);
	Return DuongDanTam;
EndFunction

Function XuatCongNoKhachXLSX() Export
	// Xuất Công nợ khách 5 cột từ số dư CongNoKhach
	Query = New Query;
	Query.Text =
		"SELECT
		|	CongNoKhachBalance.DonDat AS DonDat,
		|	CongNoKhachBalance.DonDat.KhachHang AS KhachHang,
		|	CongNoKhachBalance.PhaiThuBalance AS PhaiThu,
		|	CongNoKhachBalance.DaThuBalance AS DaThu,
		|	CongNoKhachBalance.PhaiThuBalance - CongNoKhachBalance.DaThuBalance AS ConNo
		|FROM
		|	AccumulationRegister.CongNoKhach.Balance AS CongNoKhachBalance
		|ORDER BY
		|	CongNoKhachBalance.DonDat ASC";

	TabDoc = New SpreadsheetDocument;
	TabDoc.Area(1, 1, 1, 1).Text = "Đơn";
	TabDoc.Area(1, 2, 1, 2).Text = "Khách";
	TabDoc.Area(1, 3, 1, 3).Text = "Phải thu";
	TabDoc.Area(1, 4, 1, 4).Text = "Đã thu";
	TabDoc.Area(1, 5, 1, 5).Text = "Còn nợ";

	Dong = 2;
	Selection = Query.Execute().Select();
	While Selection.Next() Do
		TabDoc.Area(Dong, 1, Dong, 1).Text = String(Selection.DonDat);
		TabDoc.Area(Dong, 2, Dong, 2).Text = String(Selection.KhachHang);
		TabDoc.Area(Dong, 3, Dong, 3).Value = Selection.PhaiThu;
		TabDoc.Area(Dong, 4, Dong, 4).Value = Selection.DaThu;
		TabDoc.Area(Dong, 5, Dong, 5).Value = Selection.ConNo;
		Dong = Dong + 1;
	EndDo;

	DuongDanTam = GetTempFileName("xlsx");
	TabDoc.Write(DuongDanTam, SpreadsheetDocumentFileType.XLSX);
	Return DuongDanTam;
EndFunction

Function TaiLenKhachHangTuXLSX(DuongDanFile, TenFileGoc = "") Export
	// Đọc toàn bộ file .xlsx, kiểm tra toàn bộ trước BeginTransaction(), gom lỗi theo dòng, ghi Event Log
	KetQua = New Structure("ThanhCong, SoDongGhi, DanhSachLoi", False, 0, New Array);

	TabDoc = New SpreadsheetDocument;
	Try
		TabDoc.Read(DuongDanFile);
	Except
		KetQua.DanhSachLoi.Add("Không đọc được file Excel: " + ErrorDescription());
		GhiNhatKyTaiLen(TenFileGoc, 0, 1, KetQua.DanhSachLoi);
		Return KetQua;
	EndTry;

	// Kiểm tra dòng tiêu đề (cột 1: TenKhachHang, cột 2: SoDienThoai)
	TieuDe1 = TrimAll(TabDoc.Area(1, 1, 1, 1).Text);
	TieuDe2 = TrimAll(TabDoc.Area(1, 2, 1, 2).Text);
	If TieuDe1 <> "TenKhachHang" Or TieuDe2 <> "SoDienThoai" Then
		KetQua.DanhSachLoi.Add("Dòng 1: Sai mẫu cột (yêu cầu đúng thứ tự: TenKhachHang, SoDienThoai).");
		GhiNhatKyTaiLen(TenFileGoc, 0, 1, KetQua.DanhSachLoi);
		Return KetQua;
	EndIf;

	BangTam = New ValueTable;
	BangTam.Columns.Add("SoDong", New TypeDescription("Number"));
	BangTam.Columns.Add("TenKhachHang", New TypeDescription("String"));
	BangTam.Columns.Add("SoDienThoai", New TypeDescription("String", New StringQualifiers(15)));

	DaGapTrongFile = New Map;
	For Dong = 2 To TabDoc.TableHeight Do
		TenKH = TrimAll(TabDoc.Area(Dong, 1, Dong, 1).Text);
		SDTGoc = TrimAll(TabDoc.Area(Dong, 2, Dong, 2).Text);
		If IsBlankString(TenKH) And IsBlankString(SDTGoc) Then
			Continue;
		EndIf;

		CoLoiDong = False;
		If IsBlankString(TenKH) Then
			KetQua.DanhSachLoi.Add("Dòng " + Format(Dong, "NG=0") + ": Thiếu tên khách hàng.");
			CoLoiDong = True;
		EndIf;

		SDTChuan = ChuanHoaSDT(SDTGoc);
		If Not ChiGomChuSo(SDTChuan) Then
			KetQua.DanhSachLoi.Add("Dòng " + Format(Dong, "NG=0") + ": Số điện thoại không hợp lệ (" + SDTGoc + ").");
			CoLoiDong = True;
		ElsIf DaGapTrongFile.Get(SDTChuan) <> Undefined Then
			KetQua.DanhSachLoi.Add("Dòng " + Format(Dong, "NG=0") + ": Trùng số điện thoại trong file với dòng " + Format(DaGapTrongFile.Get(SDTChuan), "NG=0") + ".");
			CoLoiDong = True;
		Else
			DaGapTrongFile.Insert(SDTChuan, Dong);
		EndIf;

		If Not CoLoiDong Then
			R = BangTam.Add();
			R.SoDong = Dong;
			R.TenKhachHang = TenKH;
			R.SoDienThoai = SDTChuan;
		EndIf;
	EndDo;

	// Kiểm tra trùng SĐT với CSDL bằng 1 truy vấn gộp duy nhất (bảng tạm)
	If BangTam.Count() > 0 Then
		SetPrivilegedMode(True);
		Try
			Query = New Query;
			Query.Text =
				"SELECT
				|	BangTam.SoDong AS SoDong,
				|	BangTam.SoDienThoai AS SoDienThoai
				|INTO TempSDT
				|FROM
				|	&BangTam AS BangTam
				|;
				|SELECT
				|	TempSDT.SoDong AS SoDong,
				|	TempSDT.SoDienThoai AS SoDienThoai
				|FROM
				|	TempSDT AS TempSDT
				|		INNER JOIN Catalog.KhachHang AS KhachHang
				|		ON TempSDT.SoDienThoai = KhachHang.SoDienThoai
				|		AND NOT KhachHang.DeletionMark";
			Query.SetParameter("BangTam", BangTam);
			SelTrung = Query.Execute().Select();
			While SelTrung.Next() Do
				KetQua.DanhSachLoi.Add("Dòng " + Format(SelTrung.SoDong, "NG=0") + ": Số điện thoại " + SelTrung.SoDienThoai + " đã tồn tại trong hệ thống.");
			EndDo;
		Except
			SetPrivilegedMode(False);
			Raise;
		EndTry;
		SetPrivilegedMode(False);
	EndIf;

	// Có ít nhất 1 lỗi -> KHÔNG ghi bất kỳ dòng nào
	If KetQua.DanhSachLoi.Count() > 0 Then
		GhiNhatKyTaiLen(TenFileGoc, 0, KetQua.DanhSachLoi.Count(), KetQua.DanhSachLoi);
		Return KetQua;
	EndIf;

	// Không có lỗi -> ghi tất cả trong 1 giao dịch
	BeginTransaction();
	Try
		NguoiDungHT = SessionParameters.NguoiDungHienTai;
		For Each DongGhi In BangTam Do
			KHObj = Catalogs.KhachHang.CreateItem();
			KHObj.Description = DongGhi.TenKhachHang;
			KHObj.SoDienThoai = DongGhi.SoDienThoai;
			If ValueIsFilled(NguoiDungHT) Then
				KHObj.Sales = NguoiDungHT;
			EndIf;
			KHObj.Write();
		EndDo;
		CommitTransaction();
		KetQua.ThanhCong = True;
		KetQua.SoDongGhi = BangTam.Count();
	Except
		If TransactionActive() Then
			RollbackTransaction();
		EndIf;
		KetQua.DanhSachLoi.Add("Lỗi ghi dữ liệu: " + ErrorDescription());
		GhiNhatKyTaiLen(TenFileGoc, 0, 1, KetQua.DanhSachLoi);
		Return KetQua;
	EndTry;

	GhiNhatKyTaiLen(TenFileGoc, KetQua.SoDongGhi, 0, KetQua.DanhSachLoi);
	Return KetQua;
EndFunction

Procedure GhiNhatKyTaiLen(TenFile, SoThanhCong, SoLoi, DanhSachLoi)
	Muc = ?(SoLoi > 0, EventLogLevel.Warning, EventLogLevel.Information);
	NguoiThucHien = String(SessionParameters.NguoiDungHienTai);
	ThoiDiem = Format(CurrentSessionDate(), "DF=dd/MM/yyyy HH:mm:ss");
	MoTa = "Người thực hiện: " + NguoiThucHien
		+ "; Thời điểm: " + ThoiDiem
		+ "; Tên file: " + TenFile
		+ "; Thành công: " + Format(SoThanhCong, "NG=0")
		+ "; Lỗi: " + Format(SoLoi, "NG=0");
	If DanhSachLoi.Count() > 0 Then
		MoTa = MoTa + "; Chi tiết: " + StrConcat(DanhSachLoi, " | ");
	EndIf;
	WriteLogEvent("TourCore.TaiLenExcel", Muc, , , MoTa);
EndProcedure

#EndIf
