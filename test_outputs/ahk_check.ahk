#Requires AutoHotkey v2.0
#SingleInstance Force
SendMode "Input"
SetTitleMatchMode 2

DetectHiddenWindows true
myTitle := A_ScriptFullPath " ahk_class AutoHotkey"

for hwnd in WinGetList("ahk_class AutoHotkey") {
    if (hwnd != WinExist(myTitle))
        WinClose(hwnd)
}

F4::{
	; ngày bắt đầu vận chuyển (ngày làm chứng từ)
	send "01012026"

	send "{tab}^a{Delete}"

	; giờ bắt đầu vận chuyển
	send "08"

	send "{tab}"

	; ngày kết thúc vận chuyển
	send "02012026"

	send "{tab}^a{Delete}"

	; giờ kết thúc vận chuyển
	send "12"

	send "{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}^a{Delete}"
	send "DINH KEM BANG KE SO . DONG CHUNG XE VOI TO KHAI"
	send "{tab}^a{Delete}"

	; số bk
	send "123"

	send "{tab}{tab}^a{Delete}"

	; tên hàng
	send ""

	send "{tab}^a{Delete}"

	; mã hs
	send ""

	send "{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}"

	; mã iso của nước ship đến
	send ""

	send "ZZZ"
	send "{tab}{tab}{tab}^a{Delete}"

	; ptvc / ngày
	send "AB12/01JAN"

	send "{tab}{tab}"

	; ngày ptvc đi
	send "01012026"

	send "{tab}{tab}"

	; tên người nhập khẩu
	send ""

	send "{tab}"

	; địa chỉ người nhập khẩu
	send ""

	send "{tab}{tab}"
	send "TAOGLAS LIMITED (IRELAND)"
	send "{tab}"
	send "U5 Kilcannon Business Park,Old Dublin Road,Enniscorthy Co. Wexford Y21 XW56 IRELAND"
	send "{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}{tab}"

	; số lượng kiện
	send "1"

	send "{tab}"

	; đơn vị kiện ct / pp
	send "pp"

	send "{tab}"

	; gw (kgs)
	send "10"

	send "{tab}"
	send "kgm"
	send "{tab}"

	; thể tích
	send "0.0"

	send "{tab}"
	send "mtq"
	send "{tab}"
}
