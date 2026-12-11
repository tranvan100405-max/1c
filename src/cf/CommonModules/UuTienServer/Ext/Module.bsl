// Đọc cấu hình ưu tiên và dựng danh sách đợt đã sắp xếp cho Sales (không lộ cột điểm)

Function DiemUuTien(TourMauRef) Export
	// Giai đoạn 1 lấy điểm từ TrongSo của CauHinhUuTien; GĐ 3 chỉ đổi nguồn điểm tại hàm này
	KetQua = New Structure("Ghim, Khoa, Diem", False, False, 0);
	If Not ValueIsFilled(TourMauRef) Then
		Return KetQua;
	EndIf;

	Query = New Query;
	Query.Text =
		"SELECT
		|	CauHinhUuTien.Ghim AS Ghim,
		|	CauHinhUuTien.Khoa AS Khoa,
		|	CauHinhUuTien.TrongSo AS TrongSo
		|FROM
		|	InformationRegister.CauHinhUuTien AS CauHinhUuTien
		|WHERE
		|	CauHinhUuTien.TourMau = &TourMau";
	Query.SetParameter("TourMau", TourMauRef);
	Result = Query.Execute();
	If Not Result.IsEmpty() Then
		Selection = Result.Select();
		Selection.Next();
		KetQua.Ghim = Selection.Ghim;
		KetQua.Khoa = Selection.Khoa;
		KetQua.Diem = Selection.TrongSo;
	EndIf;
	Return KetQua;
EndFunction

Function DanhSachDotChoSales() Export
	// Trả về bảng 4 cột (Dot, TourMau, NgayDi, ChoTrong), tuyệt đối không chứa cột điểm/trọng số
	BangKetQua = New ValueTable;
	BangKetQua.Columns.Add("Dot", New TypeDescription("DocumentRef.MoDotKhoiHanh"));
	BangKetQua.Columns.Add("TourMau", New TypeDescription("CatalogRef.TourMau"));
	BangKetQua.Columns.Add("NgayDi", New TypeDescription("Date"));
	BangKetQua.Columns.Add("ChoTrong", New TypeDescription("Number", New NumberQualifiers(4, 0)));

	Query = New Query;
	Query.Text =
		"SELECT
		|	MoDotKhoiHanh.Ref AS Dot,
		|	MoDotKhoiHanh.TourMau AS TourMau,
		|	MoDotKhoiHanh.NgayDi AS NgayDi,
		|	MoDotKhoiHanh.TongSoCho - ISNULL(QuyCho.SoChoDangChiem, 0) AS ChoTrong,
		|	ISNULL(CauHinhUuTien.Ghim, FALSE) AS Ghim,
		|	ISNULL(CauHinhUuTien.TrongSo, 0) AS TrongSo
		|FROM
		|	Document.MoDotKhoiHanh AS MoDotKhoiHanh
		|		LEFT JOIN InformationRegister.CauHinhUuTien AS CauHinhUuTien
		|		ON MoDotKhoiHanh.TourMau = CauHinhUuTien.TourMau
		|		LEFT JOIN (SELECT
		|			QuyChoBalance.Dot AS Dot,
		|			SUM(QuyChoBalance.SoChoBalance) AS SoChoDangChiem
		|		FROM
		|			AccumulationRegister.QuyCho.Balance AS QuyChoBalance
		|		GROUP BY
		|			QuyChoBalance.Dot) AS QuyCho
		|		ON MoDotKhoiHanh.Ref = QuyCho.Dot
		|WHERE
		|	MoDotKhoiHanh.Posted
		|	AND MoDotKhoiHanh.NgayDi >= &DauNgayHomNay
		|	AND MoDotKhoiHanh.TourMau.TrangThaiTour = VALUE(Enum.TrangThaiTour.DangBan)
		|	AND NOT ISNULL(CauHinhUuTien.Khoa, FALSE)
		|ORDER BY
		|	Ghim DESC,
		|	TrongSo DESC,
		|	NgayDi ASC";
	Query.SetParameter("DauNgayHomNay", BegOfDay(CurrentSessionDate()));

	Selection = Query.Execute().Select();
	While Selection.Next() Do
		DongMoi = BangKetQua.Add();
		DongMoi.Dot = Selection.Dot;
		DongMoi.TourMau = Selection.TourMau;
		DongMoi.NgayDi = Selection.NgayDi;
		DongMoi.ChoTrong = ?(Selection.ChoTrong < 0, 0, Selection.ChoTrong);
	EndDo;

	Return BangKetQua;
EndFunction
