; [Help] https://ahkscript.github.io/ja/docs/v2/

;	#NoTrayIcon						; スクリプトのタスクトレイアイコンを非表示にする。
	#Warn All						; Enable warnings to assist with detecting common errors.
	#SingleInstance force			; このスクリプトが再度呼び出されたらリロードして置き換え
	#WinActivateForce				; ウィンドウのアクティブ化時に、穏やかな方法を試みるのを省略して常に強制的な方法でアクティブ化を行う。（タスクバーアイコンが点滅する現象が起こらなくなる）
	SendMode "Input"				; WindowsAPIの SendInput関数を利用してシステムに一連の操作イベントをまとめて送り込む方式。

;* ***************************************************************
;* Parse parameters
;* ***************************************************************
; {{{
global gbEnableMute := False
for n, param in A_Args
{
    ; MsgBox "Parameter number " n " is " param "."
	if (param == "/mute") {
		gbEnableMute := True
	}
}
; }}}

;* ***************************************************************
;* Setting value
;* ***************************************************************
; {{{
global gsDOC_DIR_PATH := "C:\Users\" . A_Username . "\Dropbox\100_Documents"
global gsUSER_PROFILE_PATH := EnvGet("USERPROFILE")
global gsCONFIG_DIR_NAME := "UserDefHotKey"
global giSCREEN_BRIGHTNESS_STEP := 10 ; 0～100 [%]
global giSCREEN_BRIGHTNESS_MIN := giSCREEN_BRIGHTNESS_STEP ; 0～100 [%]
global giSCREEN_BRIGHTNESS_MAX := 100 ; 0～100 [%]
global giSCREEN_BRIGHTNESS_INIT_DAY := giSCREEN_BRIGHTNESS_MAX
global giSCREEN_BRIGHTNESS_INIT_NIGHT := giSCREEN_BRIGHTNESS_MAX
global giSCREEN_BRIGHTNESS_DAY_START_TIME := 7
global giSCREEN_BRIGHTNESS_DAY_END_TIME := 20
global giSTART_PRG_TOOLTIP_SHOW_TIME_MS := 2000
global giSLEEPPREVENT_INTERVAL_TIME_MS := 120000
global giSLEEPPREVENT_EXE_NAME := "javaw.exe" ; TurboVNC
global giSLEEPPREVENT_PROGRAM_NAME := "TurboVNC"
global giSLEEPPREVENT_KEY_NAME := " "
global gbSLEEPPREVENT_SHOW_TRAYTIP_WITH_ACT := False
global giJUMPCURSOL_KEYPRESS_NUM := 3
global giMOVECURSOL_MOVE_OFFSET_NEAR := 50
global giMOVECURSOL_MOVE_OFFSET_FAR := 150
global gbRALT2APPSKEY_RALT_TO_APPSKEY := false
global gfKITCHENTIMER_INIT_MIN := 3
global gbKITCHENTIMER_SAVE_INIT_MIN := true
global giKITCHENTIMER_TRAYTIP_DURATION_MS := 5000
global gsKITCHENTIMER_CONFIG_FILE_NAME := "KitchenTimer.cfg"
global giKITCHENTIMER_SNOOZE_MSG_DURATION_SEC := 10
global gfKITCHENTIMER_SNOOZE_INIT_SEC := 0.5
global giALARMTIMER_TRAYTIP_DURATION_MS := 5000
global gbALARMTIMER_INITTIME_CUR := false
global giALARMTIMER_INITTIME_MIN_STEP := 30 ;「0より大きい」「60以下」「60の約数である」をすべて満たす必要がある
global aiALARMTIMER_EVERYDAY_TRGT_WEEKDAY := [] ; 1:Sun, 2:Mon, ... 7:Sat
global giALARMTIMER_SNOOZE_MSG_DURATION_SEC := 10
global gfALARMTIMER_SNOOZE_INIT_SEC := 0.5
global gbALTTABFLASH_ENABLE := False
global giALTTABFLASH_COUNT := 2
global giALTTABFLASH_TRANSPARENCY := 150 ; 0(透明) ～ 255(不透明)
global giALTTABFLASH_INTERVAL := 40
global giALTTABFLASH_COLOR := "004000"
global gbACTWINBORDER_ENABLE := False			; アクティブウィンドウ赤枠表示の有効/無効
global giACTWINBORDER_INTERVAL_MS := 200		; 監視間隔 [ms]
global giACTWINBORDER_THICKNESS := 6			; 枠の太さ [px]
global gsACTWINBORDER_COLOR := "FF0000"		; 枠の色（HTMLカラーコード）
global gasWINTEMPHIDE_TARGETS := ["msedge.exe", "mpc-be64.exe"]
global giTEAMSCAPTURE_COPYAREA_X_LT := 3		; コピー領域左上X＠Teams
global giTEAMSCAPTURE_COPYAREA_Y_LT := 124		; コピー領域左上Y＠Teams
global giTEAMSCAPTURE_COPYAREA_X_RB := 1603		; コピー領域右下X＠Teams
global giTEAMSCAPTURE_COPYAREA_Y_RB := 1153		; コピー領域右下Y＠Teams
global giTEAMSCAPTURE_PASTESIZE := 21			; ペースト画像サイズ＠Excel
global giMON_POSSIZE_INFOS :=
[
	;				sMonName,	iX(left),	iY(top),	iWidth,	iHeight
;	MonPosSizeInfo( "MAIN",		0,			0,			1739,	1201	),
;	MonPosSizeInfo( "4K",		4480,		-1103,		2161,	3760	),
;	MonPosSizeInfo( "MOBILE",	0,			1200,		1921,	1161	),
;	MonPosSizeInfo( "DUALUP",	1920,		-373,		2561,	2800	)
	MonPosSizeInfo( "MAIN",		-1927,		454,		1739,	1201	),
	MonPosSizeInfo( "4K",		2561,		-645,		2161,	3760	),
	MonPosSizeInfo( "MOBILE",	-1928,		1646,		1921,	1161	),
	MonPosSizeInfo( "DUALUP",	0,			0,			2561,	2800	)
]
global giMON_POS_TORELANCE := 100 ; [pxl]
global giMON_SIZE_TORELANCE := 200 ; [pxl]
global giWINSNAP_IDX_CLEAR_INTERVAL_MS := 10000
global giWINSNAP_WIN_NARROW_SIZE := 2 ; [px]
global giWINSNAP_4K_HEIGHT_RATE := 0.81 ; 0～1
global _WINSIZEINFO_FULL :=
[
	;				sMonName,		dXStartPosRate,	dYStartPosRate,						dMonWidthRate,	dMonHeightRate
	MonSnapInfo(	"DUALUP",		0.0,			0.0,								1.0,			1.0,						),
	MonSnapInfo(	"4K",			0.0,			1.0-giWINSNAP_4K_HEIGHT_RATE,		1.0,			giWINSNAP_4K_HEIGHT_RATE,	),
	MonSnapInfo(	"MAIN",			0.0,			0.0,								1.0,			1.0,						),
	MonSnapInfo(	"MOBILE",		0.0,			0.0,								1.0,			1.0,						),
]
global _WINSIZEINFO_HALF :=
[
	;				sMonName,		dXStartPosRate,	dYStartPosRate,						dMonWidthRate,	dMonHeightRate
	MonSnapInfo(	"DUALUP",		0.0,			0.0,								1.0,			0.5,						),
	MonSnapInfo(	"DUALUP",		0.0,			0.5,								1.0,			0.5,						),
	MonSnapInfo(	"DUALUP",		0.0,			0.15,								1.0,			0.7,						),
	MonSnapInfo(	"4K",			0.0,			1.0-giWINSNAP_4K_HEIGHT_RATE,		1.0,			giWINSNAP_4K_HEIGHT_RATE/2,	),
	MonSnapInfo(	"4K",			0.0,			1.0-giWINSNAP_4K_HEIGHT_RATE/2,		1.0,			giWINSNAP_4K_HEIGHT_RATE/2,	),
	MonSnapInfo(	"MAIN",			0.0,			0.0,								1.0,			1.0,						),
	MonSnapInfo(	"MOBILE",		0.0,			0.0,								1.0,			1.0,						),
]
global gaWINSNAP_WIN_SIZE_INFO := [
	_WINSIZEINFO_FULL,	; PATTEN0
	_WINSIZEINFO_HALF,	; PATTEN1
]
global gasMINIMIZE_EXE_LIST := ["Slack.exe", "ms-teams.exe", "olk.exe"]
; }}}

;* ***************************************************************
;* Preprocess
;* ***************************************************************
; {{{
TraySetIcon "UserDefHotKey2.ico"
if (gbEnableMute) {
	SoundSetMute true	; 起動時自動ミュート
}
StoreCurYearMonths()
InitScreenBrightness()
CorrectMonIndexMap()
InitWinSnapIdx()
InitSleepPreventing()
;InitRAltAppsKeyMode()
InitKitchenTimer()
InitAlermTimer()
InitWinTempHide()
InitAltTab()
InitActiveWindowBorder()
RestartAlermTimer()
RestartKitchenTimer()
SetEveryDayAlermTimer()
ShowAutoHideTrayTip("", A_ScriptName . " is loaded.", 2000)
;StartDesktopClock()
MinimizeWindows()
; }}}

;* ***************************************************************
;* Keys
;*  [参考URL]
;*		https://www.autohotkey.com/docs/v2/KeyList.htm
;*			修飾キー
;*				^		Control
;*				+		Shift
;*				!		Alt
;*				#		Windowsロゴキー
;*			モディファイア
;*				*		ホットキーに記号が含まれていない修飾キーを押していても、ホットキーが発火する
;*				~		ホットキーを設定しても元々のキーも動くようにする
;*				$		自己送信（例: a::Send "a"）によるループを防ぐ
;*			特殊キー
;*				VK1C	変換キー（スペースの右隣）
;*				VK1D	無変換キー（スペースの左隣）
;*				VKF2	かなキー
;*				VKF3	半角/全角キー
;*				VKF4	半角/全角キー
;*				VKE2	バックスラッシュ（スラッシュの隣のキー）
;*				VKBA	コロン
;*  [備考]
;*		Pause … HP製PC以外) Alt+Pause(Fn＋Shift)、HP製PC) Shift+Alt+Fn
;* ***************************************************************

;***** ホットキー（Global） *****
	;キー置き換え ; {{{
		Insert::Return																				; Insertキー
		PrintScreen::return																			; PrintScreenキー
		
		VKF2::Send "{AppsKey}"																		; かなキー -> AppsKey
		VKF3::Esc																					; 半角全角 -> Esc
		VKF4::Esc																					; 半角全角 -> Esc
		^VKF3::VKF3																					; Ctrl+半角全角 -> 半角全角
		^VKF4::VKF3																					; Ctrl+半角全角 -> 半角全角
		
		VK1C::VK1C																					; 単押しはそのまま機能させる
		VK1C & w::			MoveCursor("Up")														; カーソル移動（上）
		VK1C & s::			MoveCursor("Down")														; カーソル移動（下）
		VK1C & d::			MoveCursor("Right")														; カーソル移動（右）
		VK1C & a::			MoveCursor("Left")														; カーソル移動（左）
		
		VK1C & Space::																				; マウスクリック
		{
			if (GetKeyState("Shift","P")) {
				Click "Right"
			} else {
				Click
			}
		}
		
		VK1D::VK1D																					; 単押しはそのまま機能させる
		
		VK1D & VKF3::Send "{Esc}"																	; 無変換+半角/全角 -> Esc
		VK1D & VKF4::Send "{Esc}"																	; 無変換+半角/全角 -> Esc
		VK1D & Space::Send "{Esc}"																	; 無変換+Space -> Esc
		
		VK1D & p::			SendKeyWithModKeyCurPressing( "AppsKey" )
	;	VK1D & x::			SendKeyWithModKeyCurPressing( "Del" )
		VK1D & Bs::			SendKeyWithModKeyCurPressing( "Del" )
		
		VK1D & h::			SendKeyWithModKeyCurPressing( "Left" )
		VK1D & j::			SendKeyWithModKeyCurPressing( "Down" )
		VK1D & k::			SendKeyWithModKeyCurPressing( "Up" )
		VK1D & l::			SendKeyWithModKeyCurPressing( "Right" )
		
		VK1D & a::			SendKeyWithModKeyCurPressing( "Left" )
		VK1D & s::			SendKeyWithModKeyCurPressing( "Down" )
		VK1D & w::			SendKeyWithModKeyCurPressing( "Up" )
		VK1D & d::			SendKeyWithModKeyCurPressing( "Right" )
		
		VK1D & n::			SendKeyWithModKeyCurPressing( "Home" )
		VK1D & m::			SendKeyWithModKeyCurPressing( "PgDn" )
		VK1D & ,::			SendKeyWithModKeyCurPressing( "PgUp" )
		VK1D & .::			SendKeyWithModKeyCurPressing( "End" )
		
		VK1D & y::			SendKeyWithModKeyCurPressing( "WheelLeft" )
		VK1D & u::			SendKeyWithModKeyCurPressing( "WheelDown" )
		VK1D & i::			SendKeyWithModKeyCurPressing( "WheelUp" )
		VK1D & o::			SendKeyWithModKeyCurPressing( "WheelRight" )
		
		VK1D & 1::			SendKeyWithModKeyCurPressing( "F1" )
		VK1D & 2::			SendKeyWithModKeyCurPressing( "F2" )
		VK1D & 3::			SendKeyWithModKeyCurPressing( "F3" )
		VK1D & 4::			SendKeyWithModKeyCurPressing( "F4" )
		VK1D & 5::			SendKeyWithModKeyCurPressing( "F5" )
		VK1D & 6::			SendKeyWithModKeyCurPressing( "F6" )
		VK1D & 7::			SendKeyWithModKeyCurPressing( "F7" )
		VK1D & 8::			SendKeyWithModKeyCurPressing( "F8" )
		VK1D & 9::			SendKeyWithModKeyCurPressing( "F9" )
		VK1D & 0::			SendKeyWithModKeyCurPressing( "F10" )
		VK1D & -::			SendKeyWithModKeyCurPressing( "F11" )
		VK1D & ^::			SendKeyWithModKeyCurPressing( "F12" )
		
	;	SendCursorKey( sSendKey, iRepeatCnt )
	;	{
	;	;	bIsPressKana := GetKeyState("VKF2","P")
	;	;	if(bIsPressKana) {
	;	;		Send "{" . sSendKey . " " . iRepeatCnt . "}"
	;	;	} else {
	;			Send "{" . sSendKey . "}"
	;	;	}
	;		return
	;	}
	; }}}
	;ファイル/サイトオープン ; {{{
		^+!a::			StartProgramAndActivate( EnvGet("MYEXEPATH_GVIM"), A_ScriptFullPath )											; UserDefHotKey.ahk
		^+!j::																															; #todo.itmz
		{
			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\#todo.smmx", 1 )
			SimpleMind_FocusCentralTopicAndWinCenter()
		}
		~^+!Space::		StartProgramAndActivateFile( gsDOC_DIR_PATH . "\#note.txt" )													; #note.txt
		~^+!n::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\#note.xlsm" )													; #note.xlsm
		~^+!#n::		StartProgramAndActivateFile( gsDOC_DIR_PATH . "\#note.drawio", 1 )												; #note.drawio
		^+!\::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\200_【財務】家計\100_予算管理.xlsm" )							; 予算管理.xlsm
		^+!#\::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\..\000_Public\家計\ライフプラン.xlsx" )							; ライフプラン.xlsx
		^+!p::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\120_【書類】デジタルデータ\#prompt.txt" )						; #prompt.txt
		^+!g::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\120_【書類】デジタルデータ\#gripes.txt" )						; #gripes.txt
		^+!d::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\310_【生活】住居\200_DIY\DIY設計.xlsx" )						; DIY設計.xlsx
		^+!0::			StartProgramAndActivateFile( gsDOC_DIR_PATH . "\320_【生活】車\900_他\車探し_YYMMDD\車検討.xlsx" )				; 車検討.xlsx
		^+!i::			StartProgramAndActivateFile( "C:\github_io\index.md" )															; github_io\index.md
		^+!o::			StartProgramAndActivateFile( "C:\other\template\#object.xlsm" )													; #object.xlsm
		^+!/::			StartProgramAndActivateFile( "C:\other\words\words.xlsx" )														; 用語集
		^+!c::			StartProgramAndActivateFile( "C:\other\言語チートシート.xlsx" )													; 言語チートシート
		^+!s::			StartProgramAndActivateFile( "C:\other\ショートカットキー一覧.xlsx" )											; ショートカットキー一覧
		^+!u::			StartProgramAndActivateFile( "C:\other\PC移行時チェックリスト.xlsx" )											; PC移行時チェックリスト.xlsx
		^+!VKE2::		StartProgramAndActivateFile( "C:\other\ショートカットキー配列表.jpg" )											; ショートカットキー配列表.jpg
		^+!#VKE2::		StartProgramAndActivateFile( "C:\other\ショートカットキー配列表.drawio", 1 )									; ショートカットキー配列表.drawio
		^+!1::			Run "https://draemonash2.github.io/"																			; Github.io
		^+!2::			Run "https://mail.yahoo.co.jp/u/pc/f/list/1"																	; Yahooメール
		^+!3::																															; 天気
		{
			Run "https://weather.yahoo.co.jp/weather/jp/28/6310/28111.html"
			Run "https://tenki.jp/forecast/6/31/6310/28100/3hours.html"
		}
		^+!h::			Run "https://www.deepl.com//translator"																			; 翻訳サイト
	; }}}
	;ファイル/サイトオープン（仕事用） ; {{{
		^+!#-::			Run "https://platform.levtech.jp/p/workreport/"																	; レバテック作業報告書
	; }}}
	;プログラム起動 ; {{{
		^+!y::			StartProgramAndActivateFile( EnvGet("MYDIRPATH_CODES") . "\_sync_github-codes-remote.bat" )						; codes同期
	;	^+!k::			StartProgramAndActivateFile( EnvGet("MYDIRPATH_CODES") . "\vbs\tools\win\other\KitchenTimer.vbs" )				; KitchenTimer.vbs
	;	^+!k::			Run A_ComSpec . " /c start ms-clock:"																			; クロックアプリ
		^+!k::			SetKitchenTimer()																								; キッチンタイマー
		^+!r::			SetAlermTimer()																									; アラームタイマー
		^+!t::			StartProgramAndActivateFile( EnvGet("MYDIRPATH_CODES") . "\vbs\tools\win\other\PeriodicKeyTransmission.bat" )	; 定期キー送信
		^+!w::			StartProgramAndActivateFile( EnvGet("MYDIRPATH_CODES") . "\vbs\tools\win\file_ope\CopyRefFileFromWeb.vbs" )		; Webから参照ファイル取得
	;	^+!;::			StartProgramAndActivateExe( EnvGet("MYEXEPATH_CALC"), True )													; cCalc.exe
		^+!;::			Run A_ComSpec . " /c calc"																						; 電卓アプリ
		^+!x::																															; rapture.exe
		{
			SetBrightnessTemporary(giSCREEN_BRIGHTNESS_MAX, 5000)
			StartProgramAndActivateExe( EnvGet("MYEXEPATH_RAPTURE"), False, False )
		}
		^+!z::																															; ファイラ―
		{
			;xf.exe
			StartProgramAndActivateExe( EnvGet("MYEXEPATH_XF"), 1 )
		;	;エクスプローラー
		;	StartProgramAndActivateFile( gsDOC_DIR_PATH )
		;	Sleep 100
		;	Send "+{tab}"
		}
	;	^+!F12::																														; Programsフォルダ表示
	;	{
	;		StartProgramAndActivateFile( "C:\Users\" . A_Username . "\AppData\Roaming\Microsoft\Windows\Start Menu\Programs" )
	;		Sleep 100
	;		Send "+{tab}"
	;	}
	; }}}
	;ウィンドウ関連 ; {{{
		#w::			ExecuteWinSnap(1, 0, false)																						; Windowスナップ
		#+w::			ExecuteWinSnap(2, 0, false)																							; Windowスナップ
		#f::			ToggleAlwaysOnTopEnable()																						; Window最前面化
		#[::			BrightenScreen()																								; 画面の明るさを下げる
		#]::			DarkenScreen()																									; 画面の明るさを上げる
		#h::			ToggleWinTempHide()																								; Windows一時非表示
		~!Tab::			PressAltTab()																									; Alt+Tab ウィンドウ切り替え検出
		^!SC146::																														; RDP切り替え
		{
			WinActivate "ahk_exe mstsc.exe"
			SendEvent "^!{SC146}"
		}
	; }}}
	;その他 ; {{{
		^+!Enter::		ReloadMe()																										; スクリプトリロード
		^+!#Enter::		OutputMonitorInfos()																							; 画面情報出力
	;	^+!r::			SetSleepPreventingMode("Toggle", True)																			; TurboVNCスリープ抑制
	;	^+!F11::		SwitchRAltAppsKeyMode()																							; 右Alt->AppsKey置換え切替え
	;	Ctrl::																															; モニタ中心にカーソル移動
	;	{
	;		Loop giJUMPCURSOL_KEYPRESS_NUM - 1
	;		{
	;			Sleep 100
	;			iIsTimeout := KeyWait("Ctrl", "D T0.2")
	;			If (iIsTimeout == 0){
	;				Return
	;			}
	;		}
	;		;MsgBox "Ctrlキーが" . giJUMPCURSOL_KEYPRESS_NUM . "回押されました"
	;		MoveCursolToMonitorCenter()
	;	}
	; }}}
	;テスト用 ; {{{
		/*
		^Pause::	MsgBox "ctrlpause"
		+Pause::	MsgBox "shiftpause"
		^1::
		{
			MouseGetPos,x,y,hwnd,ctrl,3
			MouseClick, left, 1209, 932
			Sleep 100
			MouseClick, left, 1127, 1184
			Sleep 100
			MouseClick, left, 2089, 302
			Sleep 100
			MouseMove, x, y
		}
		^1::
		{
			;sImgFilePath := "C:\Users\draem\OneDrive\デスクトップ\schedule.jpg"
			;sOptions := "W300 H300"
			MyGui := Gui("+Resize")
			MyBtn := MyGui.Add("Button", "default", "&Load New Image")
			MyBtn.OnEvent("Click", LoadNewImage)
			MyRadio := MyGui.Add("Radio", "ym+5 x+10 checked", "Load &actual size")
			MyGui.Add("Radio", "ym+5 x+10", "Load to &fit screen")
			MyPic := MyGui.Add("Pic", "xm")
			MyGui.Show()
			LoadNewImage(*)
			{
				;Image := FileSelect(,, "Select an image:", "Images (*.gif; *.jpg; *.bmp; *.png; *.tif; *.ico; *.cur; *.ani; *.exe; *.dll)")
				;if Image = ""
				;	return
				Image := "C:\Users\draem\OneDrive\デスクトップ\schedule.jpg"
				if (MyRadio.Value)  ; Display image at its actual size.
				{
					Width := 0
					Height := 0
				}
				else ; Second radio is selected: Resize the image to fit the screen.
				{
					Width := A_ScreenWidth - 28  ; Minus 28 to allow room for borders and margins inside.
					Height := -1  ; "Keep aspect ratio" seems best.
				}
				MyPic.Value := Format("*w{1} *h{2} {3}", Width, Height, Image)  ; Load the image.
				MyGui.Title := Image
				MyGui.Show("xCenter y0 AutoSize")  ; Resize the window to match the picture size.
			}
		}
		^1::
		{
			ShowAutoHideToolTip("テストToolTip", 1000)
			ShowAutoHideTrayTip("", "テストTrayTip", 1000)
		}
		^1::
		{
			sMonStr := ""
			iMonIdx := 1
			ActualN := MonitorGetWorkArea(iMonIdx, &Left, &Top, &Right, &Bottom)
			sMonStr := sMonStr . "`n" . Format("monitor={1}: left={2}, top={3}, right={4}, bottom={5}", iMonIdx, Left, Top, Right, Bottom)
			iMonIdx := 2
			ActualN := MonitorGetWorkArea(iMonIdx, &Left, &Top, &Right, &Bottom)
			sMonStr := sMonStr . "`n" . Format("monitor={1}: left={2}, top={3}, right={4}, bottom={5}", iMonIdx, Left, Top, Right, Bottom)
			iMonIdx := 3
			ActualN := MonitorGetWorkArea(iMonIdx, &Left, &Top, &Right, &Bottom)
			sMonStr := sMonStr . "`n" . Format("monitor={1}: left={2}, top={3}, right={4}, bottom={5}", iMonIdx, Left, Top, Right, Bottom)
			iMonIdx := 4
			ActualN := MonitorGetWorkArea(iMonIdx, &Left, &Top, &Right, &Bottom)
			sMonStr := sMonStr . "`n" . Format("monitor={1}: left={2}, top={3}, right={4}, bottom={5}", iMonIdx, Left, Top, Right, Bottom)
			MsgBox sMonStr
		}
		*/
		/*
		^1::Send "^!{SC146}"
		*/
	; }}}

;***** ホットキー(Software local) *****
	#HotIf !WinActive("ahk_exe WindowsTerminal.exe") ; {{{
	;	RAlt::PressRAlt()		;右Altキーをコンテキストメニュー表示に変更
		#Hotif gbRALT2APPSKEY_RALT_TO_APPSKEY
			RAlt::Send "{AppsKey}"	;右Altキーをコンテキストメニュー表示に変更
		#HotIf
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe msedge.exe") ; {{{
	;	RButton::RButton
		~RButton & WheelUp::Send "{Blind}^+{Tab}"
		~RButton & WheelDown::Send "{Blind}^{Tab}"
		^!t::	;タブを複製して、Webページを和訳
		{
		;	;タブを複製
		;	Send "^+k"
		;	sleep 1000
			;Webページを和訳
			Send "{F5}"
			sleep 1000
			Send "{AppsKey}"
			sleep 300
			Send "t"
		}
	;	^+1::	; Windows Difender Smartscreen 回避
	;	{
	;		Send "{Tab 2}"
	;		sleep 100
	;		Send "{Enter}"
	;		sleep 100
	;		Send "{Tab 4}"
	;		sleep 100
	;		Send "{Enter}"
	;	}
	;	^+1::
	;	{
	;		; URI置換
	;		iCnt := 0
	;		iMax := 1
	;		while iMax > iCnt
	;		{
	;			ReplaceFavUrl()
	;			iCnt := iCnt + 1
	;		}
	;	}
	;		ReplaceFavUrl()
	;		{
	;			Send "{Appskey}"
	;			sleep 100
	;			Send "e"
	;			sleep 100
	;			Send "{Tab}{Home}"
	;			sleep 100
	;			Send "^{Right}^{Right}{Left}{Del 3}123.com{Enter}"
	;			sleep 100
	;			Send "{Up}"
	;		}
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe explorer.exe") ; {{{
		+F1::	Run EnvGet("MYDIRPATH_CODES") . "\vbs\tools\wimmerge\CompareWithWinmerge.vbs " . GetSelFilePathAtExplorer(1)		; winmergeで開く
		+F2::	StartProgramAndActivate( EnvGet("MYEXEPATH_GVIM"), GetSelFilePathAtExplorer(1) )									; vimで開く
		+F3::	StartProgramAndActivate( EnvGet("MYEXEPATH_VSCODE"), GetSelFilePathAtExplorer(1) )									; VSCodeで開く
		+F4::	StartProgramAndActivate( EnvGet("MYEXEPATH_HIDEMARU"), GetSelFilePathAtExplorer(1) )								; 秀丸で開く
		+F5::	StartProgramAndActivate( EnvGet("MYEXEPATH_EXCEL"), GetSelFilePathAtExplorer(1) )									; EXCELで開く
		+F9::	RunWait EnvGet("MYDIRPATH_CODES") . "\vbs\tools\win\file_ope\CopyAsWorkFile.vbs " . GetSelFilePathAtExplorer(1)		; 作業ファイルとしてコピー
		^+F3::	Send("!vhh")																										; 隠しファイル 表示非表示切替え
		^+F4::	StartProgramAndActivate( EnvGet("MYEXEPATH_DISKINFO3"), GetCurDirPathAtExplorer() )									; フォルダサイズ解析＠DiskInfo
		^+F8::	RunWait EnvGet("MYDIRPATH_CODES") . "\vbs\tools\ctags,gtags\CreateTagFiles.vbs " . GetCurDirPathAtExplorer()		; タグファイルを作成する
		^+F9::	Run EnvGet("MYDIRPATH_CODES") . "\vbs\tools\vim\OpenAllFilesWithVim.vbs " . GetCurDirPathAtExplorer()				; 配下全てをVimで開く
		^+F10::	Run A_ComSpec . " /k cd " . GetCurDirPathAtExplorer()																; コマンドプロンプトを開く
		^+F11::	CreateSlctCmndWindowPathList()																						; パス一覧作成
		^+c::	SetClipboard(GetSelFilePathAtExplorer(0))																			; ファイルパスコピー
		^+d::	SetClipboard(GetSelFileNameAtExplorer())																			; ファイル名コピー
		^+g::	StartProgramAndActivate( EnvGet("MYEXEPATH_TRESGREP"), GetCurDirPathAtExplorer() )									; Grep検索＠TresGrep
		^+z::	CreateSlctCmndWindowZip()																							; 圧縮/パスワード圧縮/解凍
		^+l::	CreateSlctCmndWindowLink()																							; ショートカット/シンボリックリンク作成
		^+r::	RunWait EnvGet("MYDIRPATH_CODES") . "\vbs\tools\win\file_ope\CreateRenameBat.vbs " . GetSelFilePathAtExplorer(1)	; リネーム用バッチファイル作成
		^s::																														; ファイル作成
		{
			IB := InputBox("テキストファイルを作成します。`n処理を選択してください。", "", , ".txt"), sFileName := IB.Value, ErrorLevel := IB.Result="OK" ? 0 : IB.Result="CANCEL" ? 1 : IB.Result="Timeout" ? 2 : "ERROR"
			Sleep(500)	; explorerのファイル選択ペインへの遷移待ち処理
			RunWait A_ComSpec " /c copy nul " sFileName, GetCurDirPathAtExplorer()
			;FocusFileDirListAtExplorer()
		}
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe EXCEL.EXE") ; {{{
		F1::return	;F1ヘルプ無効化
		+Space::	;IME ON状態でShift+Space(行選択)が効かない対策
		{
			if (IME_GET() == 1) {
				IME_SET(0)
				Sleep 50
				Send "+{Space}"
				Sleep 50
				IME_SET(1)
			} else {
				Send "+{Space}"
			}
		}
	;	;Ctrl+Shift+ホイールUp/Downで右/左スクロール（旧Excel用）
	;	^+WheelUp::
	;	{
	;		SetScrollLockState True
	;		Send "{Left 5}"
	;		SetScrollLockState False
	;	}
	;	^+WheelDown::
	;	{
	;		SetScrollLockState True
	;		Send "{Right 5}"
	;		SetScrollLockState False
	;	}
		^+1::	; 選択した文字列を上付き文字にする
		{
			Send "^1"
			Sleep 100
			Send "!e"
			Sleep 100
			Send "{Enter}"
		}
		^+!q::	; Teamsビデオ領域スクショ＆Excel貼り付け
		{
			CaptureTeamsVideoToClipboard(
				giTEAMSCAPTURE_COPYAREA_X_LT,
				giTEAMSCAPTURE_COPYAREA_Y_LT,
				giTEAMSCAPTURE_COPYAREA_X_RB,
				giTEAMSCAPTURE_COPYAREA_Y_RB
			)
			PasteCaptureImgAndResize(giTEAMSCAPTURE_PASTESIZE)
		}
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe SimpleMindPro.exe") ; {{{
		VK1D & Enter::SimpleMind_FocusCentralTopicAndWinCenter()																		; セントラルトピックにフォーカス＆画面中心化
		VK1D & VKBA::SimpleMind_WinCenter()																								; 選択トピック画面中心化
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe Rapture.exe") ; {{{
		Esc::!F4						; Esc -> 終了
		VKF3::!F4						; Esc(半角/全角) -> 終了
		VKF4::!F4						; Esc(半角/全角) -> 終了
		VK1D & Space::!F4				; Esc(無変換+スペース) -> 終了
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe vimrun.exe") ; {{{
		Esc::!F4	;Escで終了
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe XF.exe") ; {{{
		^WheelUp::Send "^+{Tab}"	; Next tab.
		^WheelDown::Send "^{Tab}"	; Previous tab.
	;	~RButton & WheelUp::Send "{Blind}^+{Tab}"	; Next tab.
	;	~RButton & WheelDown::Send "{Blind}^{Tab}"	; Previous tab.
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe chrome.exe") ; {{{
	;	^WheelUp::Send ^+{Tab}		; Next tab.
	;	^WheelDown::Send ^{Tab}	; Previous tab.
	#HotIf ; }}}
	#HotIf WinActive("ahk_class MPC-BE") ; {{{
		]::Send "{Space}"
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe PDFXEdit.exe") ; {{{
		MButton::	Send "^z" ;元に戻す
		XButton1::	Send "!5" ;下線
		XButton2::	Send "!4" ;テキストハイライト
	#HotIf ; }}}
	#HotIf WinActive("ahk_exe java.exe") and WinActive("TurboVNC: ") ; {{{
		; 特定位置へカーソル移動
		;   UbuntuのターミナルからGUIプログラムを起動後、
		;   自動的にターミナルにフォーカスを戻すために用意したマクロ
		VK1C & v::
		{
			MouseMove 1550, 70
		;	sleep 1000
			Click
		}
	#HotIf ; }}}

;* ***************************************************************
;* Functions (macro)
;* ***************************************************************
	; 起動＆アクティベート処理 (実行プログラム＆ファイルパス指定)
	StartProgramAndActivate( sExePath, sFilePath, bLaunchSingleProcess:=False, bShowToolTip:=True ) ; {{{
	{
		;*** preprocess ***
		If ( sExePath == "" or sFilePath == "" )
		{
			MsgBox "[ERROR] please specify arguments to StartProgramAndActivate()."
			return
		}
		sExeName := ExtractFileName(sExePath)
		sExeDirPath := ExtractDirPath(sExePath)
		sFileName := ExtractFileName(sFilePath)
		;MsgBox "sExePath = " . sExePath . "`nsExeName = " . sExeName . "`nsExeDirPath = " . sExeDirPath . "`nsFilePath = sFilePath" . "`nbLaunchSingleProcess = " . bLaunchSingleProcess
		
		;*** show tooltip ***
		If ( bShowToolTip == True ) {
			ShowAutoHideToolTip(sFileName . " is starting...", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
		}
		
		;*** check if the program is running ***
		If ( bLaunchSingleProcess == True ) {
			iPID := ProcessExist(sExeName)
			If (iPID != 0)
			{
				WinActivate "ahk_pid " . iPID
				return
			}
		}
		
		;*** start program ***
		Try {
			Run sExePath . " " . sFilePath, sExeDirPath, , &sOutputVarPID
			WinWait("ahk_pid " . sOutputVarPID, , 1)
			WinActivate "ahk_pid " . sOutputVarPID
		;	BringActiveWindowToTop()
		} Catch Error as err {
		;	MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
		;		, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
			return
		}
		ToolTip()
		return
	} ; }}}
	
	; 起動＆アクティベート処理 (ファイルパス指定のみ)
	;
	; 備考：
	;   ・単一プロセス起動は指定不可。
	;       理由）単一プロセス起動は、プログラム名を基にしたプロセスの起動有無を
	;             確認することで実現できる。本関数はプログラム名を指定しないため、
	;             単一プロセス起動を実現できない。
	StartProgramAndActivateFile( sFilePath, iWinSnapIdx?, bShowToolTip:=True ) ; {{{
	{
		;*** preprocess ***
		If ( sFilePath == "" )
		{
			MsgBox "[ERROR] please specify arguments to StartProgramAndActivateFile()."
			return
		}
		sFileName := ExtractFileName(sFilePath)
		;MsgBox "sFilePath = " . sFilePath . "`nsFileName = " . sFileName
		
		;*** show tooltip ***
		If ( bShowToolTip == True ) {
			ShowAutoHideToolTip(sFileName . " is starting...", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
		}
		
		;*** start program ***
		Try {
			Run sFilePath, , , &sOutputVarPID
			WinWait("ahk_pid " . sOutputVarPID, , 1)
			WinActivate "ahk_pid " . sOutputVarPID
		;	BringActiveWindowToTop()
		} Catch Error as err {
		;	MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
		;		, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
			return
		}
		ToolTip()
		
		if (IsSet(iWinSnapIdx)) {
			ExecuteWinSnap(1, iWinSnapIdx, false)
		}
		return
	} ; }}}
	
	; 起動＆アクティベート処理 (実行プログラム指定のみ)
	StartProgramAndActivateExe( sExePath, bLaunchSingleProcess:=False, bShowToolTip:=True ) ; {{{
	{
		;*** preprocess ***
		If ( sExePath == "" )
		{
			MsgBox "[ERROR] please specify arguments to StartProgramAndActivateExe()."
			return
		}
		
		sExeName := ExtractFileName(sExePath)
		sExeDirPath := ExtractDirPath(sExePath)
		;MsgBox "sExePath = " . sExePath . "`nsExeName = " . sExeName . "`nsExeDirPath = " . sExeDirPath . "`nbLaunchSingleProcess = " . bLaunchSingleProcess
		
		;*** show tooltip ***
		If ( bShowToolTip == True ) {
			ShowAutoHideToolTip(sExeName . " is starting...", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
		}
		
		;*** check if the program is running ***
		If ( bLaunchSingleProcess == True ) {
			iPID := ProcessExist(sExeName)
			If (iPID != 0)
			{
				WinActivate "ahk_pid " . iPID
				return
			}
		}
		
		;*** start program ***
		Try {
			Run sExePath, sExeDirPath, , &sOutputVarPID
			WinWait("ahk_pid " . sOutputVarPID, , 1)
			WinActivate "ahk_pid " . sOutputVarPID
		;	BringActiveWindowToTop()
		} Catch Error as err {
		;	MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
		;		, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
			return
		}
		ToolTip()
		return
	} ; }}}
	BringActiveWindowToTop() ; {{{
	{
		Try {
			;常に最前面ON→OFFにより、アクティブウィンドウを最前面に設定する
			Sleep 100
			WinSetAlwaysOnTop 1, "A" ; 常に最前面ON
			Sleep 100
			WinSetAlwaysOnTop 0, "A" ; 常に最前面OFF
		} Catch Error as err {
		;	MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
		;		, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
			return
		}
	} ; }}}

	; 今押している修飾キーと共にキー送信する
	SendKeyWithModKeyCurPressing( sSendKey, bBlind:=true ) ; {{{
	{
		sBlind := (bBlind) ? "{Blind}" : ""
		sShift := GetKeyState("Shift","P") ? "+" : ""
		sCtrl := GetKeyState("Ctrl","P") ? "^" : ""
		sAlt := GetKeyState("Alt","P") ? "!" : ""
		sWin := GetKeyState("LWin","P") ? "#" : ""
		SendEvent sBlind . sShift . sCtrl . sAlt . sWin . "{" . sSendKey . "}"
	} ; }}}

	; Windowスナップ
	; {{{
	class MonSnapInfo {
		__New(sMonName, dXStartPosRate, dYStartPosRate, dMonWidthRate, dMonHeightRate) {
			this.sMonName := sMonName
			this.dXStartPosRate := dXStartPosRate	; 0.0(LeftSide) ~ 1.0(RightSide)
			this.dYStartPosRate := dYStartPosRate	; 0.0(TopSide) ~ 1.0(BottomSide)
			this.dMonWidthRate := dMonWidthRate		; 0.0(Thin) ~ 1.0(Thick)
			this.dMonHeightRate := dMonHeightRate	; 0.0(Thin) ~ 1.0(Thick)
		}
	}
	InitWinSnapIdx() ; {{{
	{
		global giWinSnapIdx
		global giWinSnapPattern
		giWinSnapIdx := 0
		giWinSnapPattern := 1
		;ShowAutoHideTrayTip("タイルモードクリアタイマー", "タイルモードをクリアしました", 5000)
		Return
	} ; }}}
	SetClearTimerWinSnapIdx() ; {{{
	{
		SetTimer InitWinSnapIdx, giWINSNAP_IDX_CLEAR_INTERVAL_MS
	} ; }}}
	ExecuteWinSnap(iWinSnapPattern:=1, iWinSnapIdx:=0, bIsInvert:=False) ; {{{
	{
		global giWinSnapPattern
		if (iWinSnapPattern != giWinSnapPattern) {
			InitWinSnapIdx()
		}
		giWinSnapPattern := iWinSnapPattern
		
		SetClearTimerWinSnapIdx()
		if (iWinSnapIdx > 0) {
			SetWinSnapIdx(iWinSnapIdx)
		} else {
			if (bIsInvert) {
				DecrementWinSnapIdx()
			} else {
				IncrementWinSnapIdx()
			}
		}
		ApplyWinSnap()
	} ; }}}
	IncrementWinSnapIdx() ; {{{
	{
		global giWinSnapIdx
		global giWinSnapPattern
		global gaWINSNAP_WIN_SIZE_INFO
		iWinSnapIdxMax := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern].Length
		
		Loop iWinSnapIdxMax {
			giWinSnapIdx += 1
			if ( giWinSnapIdx > iWinSnapIdxMax ) {
				giWinSnapIdx := 1
			}
			sMonName := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].sMonName
			if gmMonIdxMap.Has(sMonName) {
				break
			}
		}
	;	MsgBox "[DBG] IncrementWinSnapIdx()" . "`ngiWinSnapIdx = " . giWinSnapIdx
	} ; }}}
	DecrementWinSnapIdx() ; {{{
	{
		global giWinSnapIdx
		global giWinSnapPattern
		global gaWINSNAP_WIN_SIZE_INFO
		iWinSnapIdxMax := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern].Length
		
		Loop iWinSnapIdxMax {
			giWinSnapIdx -= 1
			if ( giWinSnapIdx < 1 ) {
				giWinSnapIdx := iWinSnapIdxMax
			}
			sMonName := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].sMonName
			if gmMonIdxMap.Has(sMonName) {
				break
			}
		}
	;	MsgBox "[DBG] DecrementWinSnapIdx()" . "`ngiWinSnapIdx = " . giWinSnapIdx
	} ; }}}
	SetWinSnapIdx(iWinSnapIdx) ; {{{
	{
		global giWinSnapIdx
		global giWinSnapPattern
		global gaWINSNAP_WIN_SIZE_INFO
		iWinSnapIdxMax := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern].Length
		giWinSnapIdx := CropValue(iWinSnapIdx, 1, iWinSnapIdxMax)
		sMonName := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].sMonName
		if !gmMonIdxMap.Has(sMonName) {
			MsgBox "[error] Unknown iWinSnapIdx: " . iWinSnapIdx
		}
	;	MsgBox "[DBG] SetWinSnapIdx()" . "`ngiWinSnapIdx = " . giWinSnapIdx
	} ; }}}
	ApplyWinSnap() ; {{{
	{
		global giWinSnapIdx
		global giWinSnapPattern
		global gaWINSNAP_WIN_SIZE_INFO
		global gmMonIdxMap
		
		sMonName := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].sMonName
		if !gmMonIdxMap.Has(sMonName) {	; 該当モニタなし（スナップ先未検出）：何もしない
			return
		}
		iMonIdx := gmMonIdxMap[sMonName]
		dXStartPosRate := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].dXStartPosRate
		dYStartPosRate := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].dYStartPosRate
		dMonWidthRate := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].dMonWidthRate
		dMonHeightRate := gaWINSNAP_WIN_SIZE_INFO[giWinSnapPattern][giWinSnapIdx].dMonHeightRate
		
		clsMonPosInfo := GetMonitorPosInfo(iMonIdx)
		iWinX := Integer(clsMonPosInfo.iX + (clsMonPosInfo.iWidth * dXStartPosRate))
		iWinY := Integer(clsMonPosInfo.iY + (clsMonPosInfo.iHeight * dYStartPosRate))
		iWinWidth := Integer(clsMonPosInfo.iWidth * dMonWidthRate)
		iWinHeight := Integer(clsMonPosInfo.iHeight * dMonHeightRate)
		
		iWinNarrowSize := giWINSNAP_WIN_NARROW_SIZE / 2
		iWinX		:= iWinX + iWinNarrowSize
		iWinY		:= iWinY + iWinNarrowSize
		iWinWidth	:= iWinWidth - giWINSNAP_WIN_NARROW_SIZE
		iWinHeight	:= iWinHeight - giWINSNAP_WIN_NARROW_SIZE
		
	;	global giWinSnapIdx
	;	MsgBox "[DBG] MoveActiveWin() " .
	;		"`n giWinSnapIdx = " . giWinSnapIdx . 
	;		"`n iWinX = " . iWinX . 
	;		"`n iWinY = " . iWinY . 
	;		"`n iWinWidth = " . iWinWidth . 
	;		"`n iWinHeight = " . iWinHeight . 
	;		""
		Try {
			WinMove iWinX, iWinY, iWinWidth, iWinHeight, "A"
		} Catch Error as err {
		;	MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
		;		, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
			return
		}
		return
	} ; }}}
	; }}}

	; Window一括最小化
	MinimizeWindows() { ; {{{
		for exe in gasMINIMIZE_EXE_LIST {
			hwndList := WinGetList("ahk_exe " exe)
			for hwnd in hwndList {
				WinMinimize("ahk_id " hwnd)
			}
		}
	} ; }}}

	; ファイル名取得
	ExtractFileName( sFilePath ) ; {{{
	{
		SplitPath sFilePath, &sFileName, &sDirPath, &sExtName, &sFileBaseName, &sDrive
		sFileName := StrReplace(sFileName, "`"", )
	;	MsgBox sFilePath . "`n" . sFileName . "`n" . sDirPath . "`n" . sExtName . "`n" . sFileBaseName . "`n" . sDrive
		return sFileName
	} ; }}}
	; ファイル名取得
	ExtractFileBaseName( sFilePath ) ; {{{
	{
		SplitPath sFilePath, &sFileName, &sDirPath, &sExtName, &sFileBaseName, &sDrive
		sFileBaseName := StrReplace(sFileBaseName, "`"", )
	;	MsgBox sFilePath . "`n" . sFileName . "`n" . sDirPath . "`n" . sExtName . "`n" . sFileBaseName . "`n" . sDrive
		return sFileBaseName
	} ; }}}
	; ディレクトリパス取得
	ExtractDirPath( sFilePath ) ; {{{
	{
		SplitPath sFilePath, &sFileName, &sDirPath, &sExtName, &sFileBaseName, &sDrive
		sDirPath := StrReplace(sDirPath, "`"", )
	;	MsgBox sFilePath . "`n" . sFileName . "`n" . sDirPath . "`n" . sExtName . "`n" . sFileBaseName . "`n" . sDrive
		return sDirPath
	} ; }}}

	; 選択ファイルパス取得＠explorer
	GetSelFilePathAtExplorer( bIsDelimiterSpace ) ; {{{
	{
		clipboard_old := A_Clipboard
		A_Clipboard := ""
		Send "!hcp"
		ClipWait
		sTrgtPaths := A_Clipboard
		A_Clipboard := clipboard_old
		if ( bIsDelimiterSpace = 1 ) {
			sTrgtPaths := StrReplace(sTrgtPaths, "`r`n", A_Space)
		}
	;	MsgBox "sTrgtPaths = " . sTrgtPaths
		return sTrgtPaths
	} ; }}}
	; 現在フォルダパス取得＠explorer
	GetCurDirPathAtExplorer() ; {{{
	{
		clipboard_old := A_Clipboard
		A_Clipboard := ""
		Send "!d"
		Send "^c"
		ClipWait
	;	Send "{ESC}"
		Send "+{Tab 4}"
		sTrgtPaths := A_Clipboard
		A_Clipboard := clipboard_old
	;	MsgBox "sTrgtPaths = " . sTrgtPaths
		return sTrgtPaths
	} ; }}}
	; 選択ファイル名取得＠explorer
	GetSelFileNameAtExplorer() ; {{{
	{
		sFilePaths := GetSelFilePathAtExplorer(0)
		sDirPaths := GetCurDirPathAtExplorer()
		sTrgtPaths := StrReplace(sFilePaths, sDirPaths . "\", )
		sTrgtPaths := StrReplace(sTrgtPaths, "`"", )
	;	MsgBox "sTrgtPaths = " . sTrgtPaths . "`nsFilePaths = " . sFilePaths . "`nsDirPaths = " . sDirPaths
		return sTrgtPaths
	} ; }}}
	; ファイルリストへフォーカスを移す＠explorer
	;FocusFileDirListAtExplorer() ; {{{
	;{
	;	Sleep 100
	;	ControlFocus, SysTreeView321
	;	If ErrorLevel=0
	;	{
	;	;	MsgBox "ControlFocus success"
	;		Sleep 100
	;		Send "{Tab}"
	;	}
	;} ; }}}
	FocusFileDirListAtExplorer() ; {{{
	{
		WinActivate "ahk_class CabinetWClass ahk_exe Explorer.EXE"
		Sleep 200
		Send "^f"
		Sleep 200
		Send "{Tab}"
		Sleep 200
		Send "{Tab}"
		return
	} ; }}}

	; ツールチップ表示
	; （カーソル付近に表示されるメッセージ）
	ShowAutoHideToolTip(sMsg, iShowPeriodMs) ; {{{
	{
		ToolTip(sMsg)
		SetTimer () => ToolTip(), -1 * iShowPeriodMs
		Return
	} ; }}}

	; トレイチップ表示
	; （Windowsのタスクトレイ付近に表示されるメッセージ）
	ShowAutoHideTrayTip(sTitle, sMsg, iShowPeriodMs) ; {{{
	{
		TrayTip sMsg, sTitle, 1
		SetTimer () => TrayTip(), -1 * iShowPeriodMs
		Return
	} ; }}}

	; 画面明るさ設定
	InitScreenBrightness() ; {{{
	{
		global giBrightness
		iNowHour := Integer(FormatTime(A_Now, "H"))
		if (giSCREEN_BRIGHTNESS_DAY_START_TIME < iNowHour && iNowHour < giSCREEN_BRIGHTNESS_DAY_END_TIME)
		{
			giBrightness := giSCREEN_BRIGHTNESS_INIT_DAY
		} else {
			giBrightness := giSCREEN_BRIGHTNESS_INIT_NIGHT
		}
		global gasDimId := Array()
		iMonitorCount := MonitorGetCount()
	;	MsgBox "iMonitorCount = " . iMonitorCount . ", giBrightness = " . giBrightness
		Loop iMonitorCount
		{
			MonitorGet(A_Index, &MonitorLeft, &MonitorTop, &MonitorRight, &MonitorBottom)
			Width := MonitorRight - MonitorLeft
			Height := MonitorBottom - MonitorTop
			oDimGui := Gui()
			oDimGui.Opt("+LastFound +ToolWindow -Disabled -SysMenu -Caption +E0x20 +AlwaysOnTop")
			oDimGui.BackColor := "000000"	;フィルタの色（HTMLカラーコード参照）
			oDimGui.Title := "DimMonitor" . A_Index
			oDimGui.Show("X" . MonitorLeft . " Y" . MonitorTop . " W" . Width . " H" . Height)
			gasDimId.push WinGetId("DimMonitor" . A_Index . " ahk_class AutoHotkeyGUI")
			iDimId := gasDimId[A_Index]
			iTransparency := 100 - giBrightness
			WinSetTransparent(Integer(iTransparency * 255 / 100), "ahk_id " . iDimId)
		;	MsgBox "iMonitorCount = " . iMonitorCount . ", A_Index = " . A_Index . ", iDimId = " . iDimId
		}
		Return
	} ; }}}
	BrightenScreen() ; {{{
	{
		global giBrightness
		giBrightness += giSCREEN_BRIGHTNESS_STEP
		if (giBrightness > giSCREEN_BRIGHTNESS_MAX)
		{
			giBrightness := giSCREEN_BRIGHTNESS_MAX
		}
		ApplyBrightness(True)
	} ; }}}
	DarkenScreen() ; {{{
	{
		global giBrightness
		giBrightness -= giSCREEN_BRIGHTNESS_STEP
		if (giBrightness < giSCREEN_BRIGHTNESS_MIN)
		{
			giBrightness := giSCREEN_BRIGHTNESS_MIN
		}
		ApplyBrightness(True)
	} ; }}}
	FlashScreen(iDarkBrightness:=10, iFlashCount:=10, iFlashIntervalMs:=50, iFlashSleepMs:=200) ; {{{
	{
		iFlashIntervalMs := 50
		iFlashSleepMs := 100
		Loop iFlashCount
		{
			SetBrightnessTemporary(iDarkBrightness, iFlashIntervalMs)
			sleep iFlashSleepMs
		}
	} ; }}}
	SetBrightness(iBrightness) ; {{{
	{
		global giBrightness
		giBrightness := iBrightness
		ApplyBrightness(True)
	} ; }}}
	SetBrightnessTemporary(iBrightness, iWaitTimeMs) ; {{{
	{
		global giBrightness
		global giBrightnessOld := giBrightness
		giBrightness := iBrightness
		ApplyBrightness(False)
		SetTimer(SetOldBrightness, -1 * iWaitTimeMs)
	} ; }}}
	SetOldBrightness() ; {{{
	{
		global giBrightness
		global giBrightnessOld
		giBrightness := giBrightnessOld
		ApplyBrightness(False)
	} ; }}}
	ApplyBrightness(bShowToolTip:=True) ; {{{
	{
		global giBrightness
		iMonitorCount := MonitorGetCount()
		Loop iMonitorCount
		{
			iDimId := gasDimId[A_Index]
			iTransparency := 100 - giBrightness
			WinSetTransparent(Integer(iTransparency * 255 / 100), "ahk_id " . iDimId)
		}
		If ( bShowToolTip == True ) {
			ShowAutoHideToolTip("明るさ：" . giBrightness . "%", 500)
		}
		Return
	} ; }}}

	;クリップボード設定
	SetClipboard(sStr) ; {{{
	{
		A_Clipboard := ""
		A_Clipboard := sStr
		ClipWait
	} ; }}}

	; GUI
	CreateSlctCmndWindowZip() ; {{{
	{
		global gmyGui
		global gogcListBoxAnswer
		gmyGui := Gui()
		gmyGui.Add("Text", , "圧縮/パスワード圧縮/解凍を実行します。`n処理を選択してください。")
		gogcListBoxAnswer := gmyGui.Add("ListBox", "vAnswer Choose1 R3", ["圧縮", "パスワード圧縮", "解凍"])
		ogcButtonZipEnter := gmyGui.Add("Button", "Hidden w0 h0 Default", "ZipEnter")
		ogcButtonZipEnter.OnEvent("Click", EventClickAtZip.Bind("Normal"))
		gmyGui.OnEvent("Close", EventEscape)
		gmyGui.OnEvent("Escape", EventEscape)
		gmyGui.Show("Center")
	} ; }}}
	EventClickAtZip(A_GuiEvent, GuiCtrlObj, Info, *) ; {{{
	{
		global gmyGui
		global gogcListBoxAnswer
		vAnswer := gogcListBoxAnswer.Text
		;MsgBox vAnswer
		gmyGui.Destroy()
		sTrgtPaths := GetSelFilePathAtExplorer(1)
		sDirPath := EnvGet("MYDIRPATH_CODES")
		switch vAnswer
		{
			case "圧縮":
				RunWait(sDirPath . "\vbs\tools\7zip\ZipFile.vbs " . sTrgtPaths)
			case "パスワード圧縮":
				RunWait(sDirPath . "\vbs\tools\7zip\ZipPasswordFile.vbs " . sTrgtPaths)
			case "解凍":
				RunWait(sDirPath . "\vbs\tools\7zip\UnzipFile.vbs " . sTrgtPaths)
			default:
				MsgBox "[ERROR] 圧縮/パスワード圧縮/解凍 選択"
		}
		;FocusFileDirListAtExplorer()
		return
	} ; }}}
	CreateSlctCmndWindowLink() ; {{{
	{
		global gmyGui
		global gogcListBoxAnswer
		gmyGui := Gui()
		gmyGui.Add("Text", , "ショートカット/シンボリックリンクを作成します。`n処理を選択してください。")
		gogcListBoxAnswer := gmyGui.Add("ListBox", "vAnswer Choose1 R2", ["ショートカット作成", "シンボリックリンク作成"])
		ogcButtonSelLinkEnter := gmyGui.Add("Button", "Hidden w0 h0 Default", "SelLinkEnter")
		ogcButtonSelLinkEnter.OnEvent("Click", EventClickAtLink.Bind("Normal"))
		gmyGui.OnEvent("Close", EventEscape)
		gmyGui.OnEvent("Escape", EventEscape)
		gmyGui.Show("Center")
	} ; }}}
	EventClickAtLink(A_GuiEvent, GuiCtrlObj, Info, *) ; {{{
	{
		global gmyGui
		global gogcListBoxAnswer
		vAnswer := gogcListBoxAnswer.Text
		gmyGui.Destroy()
		sTrgtPaths := GetSelFilePathAtExplorer(1)
		sDirPath := EnvGet("MYDIRPATH_CODES")
		switch vAnswer
		{
			case "ショートカット作成":
				RunWait(sDirPath . "\vbs\command\CreateShortcutFile.vbs " . sTrgtPaths . ".lnk " . sTrgtPaths)
			case "シンボリックリンク作成":
				RunWait(sDirPath . "\vbs\tools\win\file_ope\CreateSymbolicLink.vbs " . sTrgtPaths)
			default:
				MsgBox "[ERROR] ショートカット/シンボリックリンク作成"
		}
		;FocusFileDirListAtExplorer()
		return
	} ; }}}
	CreateSlctCmndWindowPathList() ; {{{
	{
		global gmyGui
		global gogcListBoxAnswer
		gmyGui := Gui()
		gmyGui.Add("Text", , "パス一覧を作成します。`n処理を選択してください。")
		gogcListBoxAnswer := gmyGui.Add("ListBox", "vAnswer Choose1 R4", ["ファイル＆フォルダ一覧作成", "ファイル一覧作成", "フォルダ一覧作成", "フォルダツリー作成"])
		ogcButtonPathListEnter := gmyGui.Add("Button", "Hidden w0 h0 Default", "PathListEnter")
		ogcButtonPathListEnter.OnEvent("Click", EventClickPathList.Bind("Normal"))
		gmyGui.OnEvent("Close", EventEscape)
		gmyGui.OnEvent("Escape", EventEscape)
		gmyGui.Show("Center")
	} ; }}}
	EventClickPathList(A_GuiEvent, GuiCtrlObj, Info, *) ; {{{
	{
		global gmyGui
		global gogcListBoxAnswer
		vAnswer := gogcListBoxAnswer.Text
		gmyGui.Destroy()
		sDirPath := GetCurDirPathAtExplorer()
		switch vAnswer
		{
			case "ファイル＆フォルダ一覧作成":
				RunWait(A_ComSpec " /c dir /s /b /a > `"" sDirPath "\_PathList_FileDir.txt`"", sDirPath)
			case "ファイル一覧作成":
				RunWait(A_ComSpec " /c dir *.* /b /s /a:a-d > `"" sDirPath "\_PathList_File.txt`"", sDirPath)
			case "フォルダ一覧作成":
				RunWait(A_ComSpec " /c dir /b /s /a:d > `"" sDirPath "\_PathList_Dir.txt`"", sDirPath)
			case "フォルダツリー作成":
				RunWait(A_ComSpec " /c tree /f > `"" sDirPath "\_DirTree.txt`"", sDirPath)
			default:
				MsgBox "[ERROR] パス一覧作成"
		}
		;FocusFileDirListAtExplorer()
	} ; }}}
	EventEscape(*) ; {{{
	{
		global gmyGui
	;	MsgBox "エスケープされました"
		gmyGui.Destroy()
	} ; }}}

	; IME.ahk
	; [URL] https://github.com/s-show/AutoHotKey/blob/AutoHotKey/IME.ahk
	;-----------------------------------------------------------
	; IMEの状態の取得
	;   WinTitle="A"    対象Window
	;   戻り値          1:ON / 0:OFF
	;-----------------------------------------------------------
	IME_GET(WinTitle:="A")  { ; {{{
		Controls := WinGetControlsHwnd(WinTitle)
		hwnd := ControlGetHWND(Controls[1], WinTitle)
		if (WinActive(WinTitle))    {
			PtrSize := !A_PtrSize ? 4 : A_PtrSize
			stGTI := Buffer(cbSize:=4+4+(PtrSize*6)+16, 0) ; V1toV2: if 'stGTI' is a UTF-16 string, use 'VarSetStrCapacity(&stGTI, cbSize:=4+4+(PtrSize*6)+16)'
			NumPut "UInt", cbSize, stGTI   ;    DWORD   cbSize;
			hwnd := DllCall("GetGUIThreadInfo", "Uint", 0, "Ptr", stGTI)
					 ? NumGet(stGTI, 8+PtrSize, "UInt") : hwnd
		}
		return DllCall("SendMessage", "UInt", DllCall("imm32\ImmGetDefaultIMEWnd", "Uint", hwnd), "UInt", 0x0283, "Int", 0x0005, "Int", 0)
	} ; }}}
	;-----------------------------------------------------------
	; IMEの状態をセット
	;	SetSts			1:ON / 0:OFF
	;	WinTitle="A"	対象Window
	;	戻り値			0:成功 / 0以外:失敗
	;-----------------------------------------------------------
	IME_SET(SetSts, WinTitle:="A")    { ; {{{
		Controls := WinGetControlsHwnd(WinTitle)
		hwnd := ControlGetHWND(Controls[1], WinTitle)
		if (WinActive(WinTitle))    {
			PtrSize := !A_PtrSize ? 4 : A_PtrSize
			stGTI := Buffer(cbSize:=4+4+(PtrSize*6)+16, 0) ; V1toV2: if 'stGTI' is a UTF-16 string, use 'VarSetStrCapacity(&stGTI, cbSize:=4+4+(PtrSize*6)+16)'
			NumPut("UInt", cbSize, stGTI, 0)   ;    DWORD   cbSize;
			hwnd := DllCall("GetGUIThreadInfo", "Uint", 0, "Ptr", stGTI)
					 ? NumGet(stGTI, 8+PtrSize, "UInt") : hwnd
		}
		return DllCall("SendMessage", "UInt", DllCall("imm32\ImmGetDefaultIMEWnd", "Uint", hwnd), "UInt", 0x0283, "Int", 0x006, "Int", SetSts)
	} ; }}}

	; 本スクリプトをリロードする
	ReloadMe() ; {{{
	{
		Reload
		Sleep 1000 ; リロードに成功した場合、リロードはスリープ中にこのインスタンスを閉じるので、以下の行に到達することはない
		MsgBox "スクリプト" . A_ScriptName . "の再読み込みに失敗しました"
	} ; }}}

	; 今月/先月の月日を取得する
	StoreCurYearMonths() ; {{{
	{
		global gsYearCur := ""
		global gsMonth1DegCur := ""
		global gsMonth2DegCur := ""
		global gsYearLast := ""
		global gsMonth1DegLast := ""
		global gsMonth2DegLast := ""
		GetYearMonth(A_YYYY, A_MM, &gsYearCur, &gsMonth1DegCur, &gsMonth2DegCur)
		GetYearMonth(A_YYYY, A_MM, &gsYearLast, &gsMonth1DegLast, &gsMonth2DegLast, -1)
		;MsgBox gsYearCur . "/" . gsMonth1DegCur . "," . gsMonth2DegCur . "`n" . gsYearLast . "/" . gsMonth1DegLast . "," . gsMonth2DegLast
	} ; }}}
	; 月日を取得する
	GetYearMonth(sInYear, sInMonth, &sOutYear, &sOutMonth1Deg, &sOutMonth2Deg, iOffset:=0 ) ; {{{
	{
		if (iOffset > 12 || iOffset < -12)
		{
			MsgBox "[error] GetYearMonth() iOffset is " . iOffset . ". iOffset must be keep within -12~12."
			return
		}
		;MsgBox sInYear . "/" . sInMonth
		
		iTrgtMonth := Integer(sInMonth) + iOffset
		iTrgtYear := Integer(sInYear)
		if (iTrgtMonth < 1)
		{
			iTrgtMonth := 12 + iTrgtMonth
			iTrgtYear := iTrgtYear - 1
		}
		else if (iTrgtMonth > 12)
		{
			iTrgtMonth := iTrgtMonth - 12
			iTrgtYear := iTrgtYear + 1
		}
		else
		{
			; Do Nothing
		}
		;MsgBox String(iTrgtYear) . "/" . String(iTrgtMonth)
		sOutYear := Format("{1:04d}" , String(iTrgtYear))
		sOutMonth1Deg := Format("{1:d}" , String(iTrgtMonth))
		sOutMonth2Deg := Format("{1:02d}" , String(iTrgtMonth))
	} ; }}}
		Test_GetYearMonth() { ; {{{
			sYear := ""
			sMonth1Deg := ""
			sMonth2Deg := ""
			sOutStr := ""
			sInYear := "2022"
			sInMonth := "01"
			iTestCase := 1
			
			if (iTestCase == 0) {
				; normal case
				GetYearMonth(A_YYYY, A_MM, &sYear, &sMonth1Deg, &sMonth2Deg)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, 0)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, 1)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, 2)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, 12)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, -1)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, -2)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, -12)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
			} else {
				; error case
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, 13)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
				
				GetYearMonth(sInYear, sInMonth, &sYear, &sMonth1Deg, &sMonth2Deg, -13)
				sOutStr := sOutStr . "`n" . sYear . "/" . sMonth1Deg . "," . sMonth2Deg
			}
			
			MsgBox sOutStr
		} ; }}}

	; Window最前面化
	ToggleAlwaysOnTopEnable() ; {{{
	{
		static bEnableAlwaysOnTop := False
		WinSetAlwaysOnTop -1, "A"
		sActiveWinTitle := WinGetTitle("A")
		if (bEnableAlwaysOnTop == False)
		{
			ShowAutoHideTrayTip("", "Window最前面を【有効】にします`n`n" . sActiveWinTitle, 2000)
			bEnableAlwaysOnTop := True
		}
		else
		{
			ShowAutoHideTrayTip("", "Window最前面を【解除】します`n`n" . sActiveWinTitle, 2000)
			bEnableAlwaysOnTop := False
		}
	} ; }}}

	; ウィンドウ一時非表示
	InitWinTempHide() ; {{{
	{
		global gaWinTempHideHiddenHwnds := []
		global gbWinTempHideIsHidden := false
	} ; }}}
	ToggleWinTempHide() { ; {{{
		global gaWinTempHideHiddenHwnds
		global gbWinTempHideIsHidden
		if (!gbWinTempHideIsHidden) {
			Send "{Media_Play_Pause}"
			SoundSetMute true
			
			gaWinTempHideHiddenHwnds := []
			for proc in gasWINTEMPHIDE_TARGETS {
				for hwnd in WinGetList("ahk_exe " proc) {
					gaWinTempHideHiddenHwnds.Push(hwnd)
					WinHide("ahk_id " hwnd)
				}
			}
			gbWinTempHideIsHidden := true
		} else {
			SoundSetMute false
			
			prev := A_DetectHiddenWindows
			DetectHiddenWindows true
			for hwnd in gaWinTempHideHiddenHwnds {
				try WinShow("ahk_id " hwnd)
			}
			DetectHiddenWindows prev
			gaWinTempHideHiddenHwnds := []
			gbWinTempHideIsHidden := false
		}
	} ; }}}

	; ウィンドウスリープ抑制
	InitSleepPreventing() ; {{{
	{
		SetSleepPreventingMode("Disable", False)
	} ; }}}
	SetSleepPreventingMode(sMode, bShowToolTip:=True) ; {{{
	{
		static bEnablePreventWindow
		switch sMode {
			case "Toggle":
				if (bEnablePreventWindow = False) {
					bEnablePreventWindow := True
				} else {
					bEnablePreventWindow := False
				}
			case "Enable":
				bEnablePreventWindow := True
			case "Disable":
				bEnablePreventWindow := False
			default:
				MsgBox "[ERROR] SetSleepPreventing() unknown mode : " . sMode
		}
		
		if (bEnablePreventWindow = True) {
			if (bShowToolTip == True) {
				ShowAutoHideTrayTip("", giSLEEPPREVENT_PROGRAM_NAME . " のスリープ抑制を【有効化】します", 2000)
			}
			SetTimer ActivateTargetWindow, giSLEEPPREVENT_INTERVAL_TIME_MS
		} else {
			if (bShowToolTip == True) {
				ShowAutoHideTrayTip("", giSLEEPPREVENT_PROGRAM_NAME . " のスリープ抑制を【解除】します", 2000)
			}
			SetTimer ActivateTargetWindow, 0
		}
	} ; }}}
	ActivateTargetWindow() ; {{{
	{
		if (gbSLEEPPREVENT_SHOW_TRAYTIP_WITH_ACT == True) {
			ShowAutoHideTrayTip("", giSLEEPPREVENT_PROGRAM_NAME . " アクティベート実行", 2000)
		}
		Try {
			iActiveWindowIdOld := WinGetID("A")
			WinActivate "ahk_exe " . giSLEEPPREVENT_EXE_NAME
			Send giSLEEPPREVENT_KEY_NAME
			Sleep 200
			WinActivate "ahk_id " . iActiveWindowIdOld
		} Catch Error as err {
			;MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
			;	, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
		}
	} ; }}}

	; モニタ中心にカーソル移動
	MoveCursolToMonitorCenter() { ; {{{
		static iMoveTrgtMonNum := 1
		clsMon := GetMonitorPosInfo(iMoveTrgtMonNum)
		dCurX := clsMon.iX + Integer(clsMon.iWidth / 2)
		dCurY := clsMon.iY + Integer(clsMon.iHeight / 2)
		CoordMode "Mouse", "Screen"
		MouseMove dCurX, dCurY
		CoordMode "Mouse"
		Sleep 100
		Send("{Ctrl down}")
		Sleep 100
		Send("{Ctrl up}")
		
		iMonNum := GetMonitorNum()
		If ( iMoveTrgtMonNum >= iMonNum ) {
			iMoveTrgtMonNum := 1
		} Else {
			iMoveTrgtMonNum := iMoveTrgtMonNum + 1
		}
	} ; }}}

	; カーソル移動
	MoveCursor(sDirection) ; {{{
	{
		iMoveOffset := 0
		if (GetKeyState("Shift","P")) {
			iMoveOffset := giMOVECURSOL_MOVE_OFFSET_FAR
		} else {
			iMoveOffset := giMOVECURSOL_MOVE_OFFSET_NEAR
		}
		switch sDirection {
			case "Left":
				MouseMove -iMoveOffset, 0, 0, "R"
			case "Right":
				MouseMove iMoveOffset, 0, 0, "R"
			case "Up":
				MouseMove 0, -iMoveOffset, 0, "R"
			case "Down":
				MouseMove 0, iMoveOffset, 0, "R"
			default:
				MsgBox "[ERROR] MoveCursor() unknown direction : " . sDirection
		}
	} ; }}}

	; 右Alt->AppsKey置換え
	InitRAltAppsKeyMode() { ; {{{
		global gbReplaceRAlt2AppsKey
		gbReplaceRAlt2AppsKey := gbRALT2APPSKEY_RALT_TO_APPSKEY
	} ; }}}
	SwitchRAltAppsKeyMode() { ; {{{
		global gbReplaceRAlt2AppsKey
		if (gbReplaceRAlt2AppsKey) {
			ShowAutoHideTrayTip("", "右Alt->AppsKey置換えを【無効】にします。", 2000)
			gbReplaceRAlt2AppsKey := false
		} else {
			ShowAutoHideTrayTip("", "右Alt->AppsKey置換えを【有効】にします。", 2000)
			gbReplaceRAlt2AppsKey := true
		}
	} ; }}}
	PressRAlt() ; {{{
	{
		global gbReplaceRAlt2AppsKey
		if (gbReplaceRAlt2AppsKey) {
			Send "{AppsKey}"	;右Altキーをコンテキストメニュー表示に変更
		} else {
			Send "{RAlt}"
		}
	} ; }}}

	; キッチンタイマー
	InitKitchenTimer() ; {{{
	{
		global gclsKitchenTimerMap
		gclsKitchenTimerMap := Map()
	} ; }}}
	ClearKitchenTimers() ; {{{
	{
		global gclsKitchenTimerMap
		clsKitchenTimerMapCloned := gclsKitchenTimerMap.Clone()
		For sLogFilePath, clsKitchenTimer in clsKitchenTimerMapCloned
		{
			clsKitchenTimer.Stop()
		}
		gclsKitchenTimerMap.Clear()
		MsgBox "全てのキッチンタイマーを終了します。"
	} ; }}}
	OutputKitchenTimers() ; {{{
	{
		global gclsKitchenTimerMap
		sOutputStr := "＜設定済みキッチンタイマー一覧＞"
		For sLogFilePath, clsKitchenTimer in gclsKitchenTimerMap
		{
			sLogFileBaseName := ExtractFileBaseName(sLogFilePath)
			sOutputStr := sOutputStr . "`n" . A_Index . ": " .  sLogFileBaseName
		}
		MsgBox sOutputStr
	} ; }}}
	SetKitchenTimer(fIntervalMin:=0.0, fSnoozeTimeMin?, bShowMsgs:=true, bCreateLogFile:=true) ; {{{
	{
		kitchen_timer := KitchenTimer(bShowMsgs, bCreateLogFile)
		if (IsSet(fSnoozeTimeMin)) {
			kitchen_timer.SetTimeWithIntervalMin(fIntervalMin, fSnoozeTimeMin)
		} else {
			kitchen_timer.SetTimeWithIntervalMin(fIntervalMin)
		}
		kitchen_timer.Start()
	} ; }}}
	RestartKitchenTimer() ; {{{
	{
		sFilePattern := EnvGet("MYDIRPATH_DESKTOP") . "\KitchenTimer_*.log"
		Loop Files, sFilePattern
		{
			sFileName := A_LoopFileName
			sFilePath := EnvGet("MYDIRPATH_DESKTOP") . "\" . sFileName
			
			kitchen_timer := KitchenTimer(false, true)
			kitchen_timer.SetTimeWithLogFile(sFilePath)
			kitchen_timer.Start()
		}
	} ; }}}
	class KitchenTimer { ; {{{
		__New(bShowMsgs:=true, bCreateLogFile:=true) { ; {{{
			this.bShowMsgs := bShowMsgs
			this.bCreateLogFile := bCreateLogFile
			this.objCallbackFunc := ObjBindMethod(this, "TimerCallback")
			this.fIntervalMin := 0.0
			this.sLogFilePath := ""
			this.bIsRestart := false
			this.bReadyToStart := false
			this.fSnoozeTimeMin := 0.0
		} ; }}}
		SetTimeWithLogFile(sLogFilePath) { ; {{{
			this.bIsRestart := true
			if (!FileExist(sLogFilePath)) {
				MsgBox "ファイルが存在しません。`n  " . sLogFilePath . "`n`n処理を中断します。"
				Return
			}
			sFileLines := FileRead(sLogFilePath)
			asFileLines := StrSplit(sFileLines, "`n")
			sTargetDateTime := asFileLines[1]
			fOrigIntervalMin := Float(asFileLines[2])
			sOrigStartDateTime := asFileLines[3]
			fSnoozeTimeMin := asFileLines[4]
			;MsgBox sTargetDateTime . "`n" . String(fOrigIntervalMin) . "`n" . sOrigStartDateTime . "`n" . fSnoozeTimeMin
			
			this.fOrigIntervalMin := fOrigIntervalMin
			this.sOrigStartDateTime := sOrigStartDateTime
			
			DeleteFile(sLogFilePath)
			
			fIntervalMin := 0.0
			sStartDateTime := A_Now
			iElapsedSecond := DateDiff(sTargetDateTime, sStartDateTime, "Seconds")
			;MsgBox sTargetDateTime . "`n" . sStartDateTime . "`n" . iElapsedSecond
			if (iElapsedSecond > 0) {
				fIntervalMin := Float(iElapsedSecond / 60)
			}
			;MsgBox fIntervalMin
			this.fIntervalMin := fIntervalMin
			this.fSnoozeTimeMin := fSnoozeTimeMin
			this.bReadyToStart := true
		} ; }}}
		SetTimeWithIntervalMin(fIntervalMin:=0.0, fSnoozeTimeMin?) { ; {{{
			this.bIsRestart := false
			this.fOrigIntervalMin := 0.0
			this.sOrigStartDateTime := ""
			
			; 時間設定
			if (fIntervalMin = 0.0) {
				; 初期値取得
				if (gbKITCHENTIMER_SAVE_INIT_MIN) {
					sConfigDirPath := EnvGet("MYDIRPATH_DOCUMENTS") . "\" . gsCONFIG_DIR_NAME
					sConfigFilePath := sConfigDirPath . "\" . gsKITCHENTIMER_CONFIG_FILE_NAME
					if (FileExist(sConfigFilePath)) {
						sFileLines := FileRead(sConfigFilePath)
						asFileLines := StrSplit(sFileLines, "`n")
						fIntervalMin := Float(asFileLines[1])
					} else {
						fIntervalMin := gfKITCHENTIMER_INIT_MIN
					}
				} else {
					fIntervalMin := gfKITCHENTIMER_INIT_MIN
				}
				
				; 時間設定
				Try {
					InputBoxObj := InputBox("キッチンタイマーを設定します。`n時間[分]を設定してください。", "キッチンタイマー", , String(fIntervalMin))
					if (InputBoxObj.Result = "Cancel") {
						MsgBox "キャンセルされたため、処理を中断します。"
						Return
					}
					sIntervalMin := InputBoxObj.Value
					fIntervalMin := Float(sIntervalMin)
					if (fIntervalMin <= 0.0) {
						throw
					}
				} Catch Error as err {
					MsgBox "不正な時間が指定されました。`n" . sIntervalMin . "`n`n処理を中断します。"
					Return
				}
				
				; 初期値保存
				if (gbKITCHENTIMER_SAVE_INIT_MIN) {
					DirCreate sConfigDirPath
					sFileContents := String(fIntervalMin)
					DeleteFile(sConfigFilePath)
					FileAppend sFileContents, sConfigFilePath
				}
			}
			If (fIntervalMin <= 0.0) {
				MsgBox "不正な時間が指定されました。`n" . fIntervalMin . "`n`n処理を中断します。"
				Return
			}
			this.fIntervalMin := fIntervalMin
			
			; スヌーズ時間設定
			if (!IsSet(fSnoozeTimeMin)) {
				;スヌーズ時間入力
				InputBoxObj := InputBox("スヌーズ時間を設定します。`n0.0より大きい値（e.g. 0.5）を設定してください。", "キッチンタイマー", , gfKITCHENTIMER_SNOOZE_INIT_SEC)
				if (InputBoxObj.Result = "Cancel") {
					MsgBox "キャンセルされたため、処理を中断します。"
					Return
				}
				sSnoozeTimeMin := InputBoxObj.Value
				Try {
					fSnoozeTimeMin := Float(sSnoozeTimeMin)
				} Catch Error as err {
					MsgBox "不正なスヌーズ時間が指定されました。`n" . sSnoozeTimeMin . "`n`n処理を中断します。"
					Return
				}
			}
			; スヌーズ時間フォーマットチェック
			Try {
				if (fSnoozeTimeMin < 0.0) {
					throw
				}
			} Catch Error as err {
				MsgBox "不正なスヌーズ時間が指定されました。`n" . sSnoozeTimeMin . "`n`n処理を中断します。"
				Return
			}
			this.fSnoozeTimeMin := fSnoozeTimeMin
			
			this.bReadyToStart := true
		} ; }}}
		SetSnoozeTime(fSnoozeTimeMin) { ; {{{
			if (!isFloat(fSnoozeTimeMin)) {
				Return
			}
			this.fSnoozeTimeMin := fSnoozeTimeMin
		} ; }}}
		Start() { ; {{{
			global gclsKitchenTimerMap
			; 事前チェック
			If (!this.bReadyToStart) {
				Return
			}
			
			; タイマー開始
			if (this.bShowMsgs) {
				sMsg := Round(this.fIntervalMin, 1) . "分タイマーを開始します！"
				ShowAutoHideTrayTip("キッチンタイマー", sMsg, giKITCHENTIMER_TRAYTIP_DURATION_MS)
			}
			iIntervalMs := Integer(this.fIntervalMin * 60 * 1000)
			fSnoozeTimeMin := this.fSnoozeTimeMin
			SetTimer this.objCallbackFunc, iIntervalMs
			
			; ログファイル生成
			if (this.bCreateLogFile) {
				sStartDateTime := A_Now
				sTargetDateTime := DateAdd(sStartDateTime, Integer(iIntervalMs / 1000), "Seconds")
				if (this.bIsRestart) {
					sLogStartDateTime := this.sOrigStartDateTime
					fLogIntervalMin := this.fOrigIntervalMin
				} else {
					sLogStartDateTime := sStartDateTime
					fLogIntervalMin := this.fIntervalMin
				}
				sLogFilePath :=
					EnvGet("MYDIRPATH_DESKTOP") . "\KitchenTimer_" .
					FormatTime(sLogStartDateTime, "yyyyMMdd-HHmmss") . "_" .
					Round(fLogIntervalMin, 1) . "min.log"
				sFileContents := sTargetDateTime . "`n" . fLogIntervalMin . "`n" . sLogStartDateTime . "`n" . fSnoozeTimeMin
				FileAppend sFileContents, sLogFilePath
				this.sLogFilePath := sLogFilePath
				gclsKitchenTimerMap[this.sLogFilePath] := this
			}
		} ; }}}
		Stop() { ; {{{
			global gclsKitchenTimerMap
			SetTimer this.objCallbackFunc, 0
			; ログファイル削除
			if (this.bCreateLogFile) {
				DeleteFile(this.sLogFilePath)
				if (gclsKitchenTimerMap.Has(this.sLogFilePath)) {
					gclsKitchenTimerMap.Delete(this.sLogFilePath)
				}
			}
		} ; }}}
		TimerCallback() { ; {{{
			; 画面フラッシュ
			FlashScreen()
			
			if (this.fSnoozeTimeMin > 0.0) {
				sAnswer := MsgBox("スヌーズを停止しますか？", "キッチンタイマー", "Y/N T" . String(giKITCHENTIMER_SNOOZE_MSG_DURATION_SEC) . " Default2")
				if (sAnswer == "Yes") {
					; タイマークリア
					if (this.bIsRestart) {
						sMsg := Round(this.fOrigIntervalMin, 1) . "分タイマーが終了しました！"
					} else {
						sMsg := Round(this.fIntervalMin, 1) . "分タイマーが終了しました！"
					}
					ShowAutoHideTrayTip("キッチンタイマー", sMsg, giKITCHENTIMER_TRAYTIP_DURATION_MS)
					this.Stop()
				} else { ; sAnswer == "No" or "Timeout"
					sMsg := this.fSnoozeTimeMin . "分間のスヌーズを設定しました！"
					ShowAutoHideTrayTip("キッチンタイマー", sMsg, giKITCHENTIMER_TRAYTIP_DURATION_MS)
					
					; タイマー再設定
					iIntervalMs := Integer(this.fSnoozeTimeMin * 60 * 1000)
					SetTimer this.objCallbackFunc, iIntervalMs
				}
			} else {
				this.Stop()
			}
		} ; }}}
	} ; }}}

	; アラームタイマー
	InitAlermTimer() ; {{{
	{
		global gclsAlermTimerMap
		gclsAlermTimerMap := Map()
		gclsAlermTimerMap.Clear()
	} ; }}}
	ClearAlermTimers() ; {{{
	{
		global gclsAlermTimerMap
		clsAlermTimerMapCloned := gclsAlermTimerMap.Clone()
		For sLogFilePath, clsAlermTimer in clsAlermTimerMapCloned
		{
			clsAlermTimer.Stop()
		}
		gclsAlermTimerMap.Clear()
		MsgBox "全てのアラームタイマーを終了します。"
	} ; }}}
	OutputAlermTimers() ; {{{
	{
		global gclsAlermTimerMap
		sOutputStr := "＜設定済みアラームタイマー一覧＞"
		For sLogFilePath, clsAlermTimer in gclsAlermTimerMap
		{
			sLogFileBaseName := ExtractFileBaseName(sLogFilePath)
			sOutputStr := sOutputStr . "`n" . A_Index . ": " .  sLogFileBaseName
		}
		MsgBox sOutputStr
	} ; }}}
	SetEveryDayAlermTimer() ; {{{
	{
		iCurWeekDay := Integer(FormatTime(A_Now, "WDay")) ; 1:Sun, 2:Mon, ... 7:Sat
		bIsTargetWeekDay := ExistArrayValue(aiALARMTIMER_EVERYDAY_TRGT_WEEKDAY, iCurWeekDay)
		if (bIsTargetWeekDay) {
			SetAlermTimer("8:57", 0.0, false, false)
			SetAlermTimer("11:57", 0.0, false, false)
			SetAlermTimer("12:57", 0.0, false, false)
			SetAlermTimer("17:57", 0.0, false, false)
		}
	} ; }}}
	SetAlermTimer(sTargetClock:="", fSnoozeTimeMin?, bShowMsgs:=true, bCreateLogFile:=true) ; {{{
	{
		alerm_timer := AlermTimer(bShowMsgs, bCreateLogFile)
		if (IsSet(fSnoozeTimeMin)) {
			alerm_timer.SetTimeWithClock(sTargetClock, fSnoozeTimeMin)
		} else {
			alerm_timer.SetTimeWithClock(sTargetClock)
		}
		alerm_timer.Start()
	} ; }}}
	RestartAlermTimer() ; {{{
	{
		sFilePattern := EnvGet("MYDIRPATH_DESKTOP") . "\AlermTimer_*.log"
		Loop Files, sFilePattern
		{
			sFileName := A_LoopFileName
			sFilePath := EnvGet("MYDIRPATH_DESKTOP") . "\" . sFileName
			
			alerm_timer := AlermTimer(false, true)
			alerm_timer.SetTimeWithLogFile(sFilePath)
			alerm_timer.Start()
		}
	} ; }}}
	class AlermTimer { ; {{{
		__New(bShowMsgs:=true, bCreateLogFile:=true) { ; {{{
			this.objCallbackFunc := ObjBindMethod(this, "TimerCallback")
			this.bShowMsgs := bShowMsgs
			this.bCreateLogFile := bCreateLogFile
			this.sTargetDateTime := ""
			this.bIsRestart := false
			this.bReadyToStart := false
			this.fSnoozeTimeMin := 0.0
			this.sLogFilePath := ""
		} ; }}}
		SetTimeWithLogFile(sLogFilePath) { ; {{{
			this.bIsRestart := true
			if (!FileExist(sLogFilePath)) {
				MsgBox "ファイルが存在しません。`n  " . sLogFilePath . "`n`n処理を中断します。"
				Return
			}
			sFileLines := FileRead(sLogFilePath)
			asFileLines := StrSplit(sFileLines, "`n")
			sTargetDateTime := asFileLines[1]
			sOrigStartDateTime := asFileLines[2]
			fSnoozeTimeMin := asFileLines[3]
			;MsgBox sTargetDateTime . "`n" . sOrigStartDateTime . "`n" . fSnoozeTimeMin
			
			this.sOrigStartDateTime := sOrigStartDateTime
			
			DeleteFile(sLogFilePath)
			
			sStartDateTime := A_Now
			iSecond := DateDiff(sTargetDateTime, sStartDateTime, "Seconds")
			if (iSecond > 0) {
				this.sTargetDateTime := sTargetDateTime
				this.fSnoozeTimeMin := fSnoozeTimeMin
				this.bReadyToStart := true
			}
		} ; }}}
		SetTimeWithClock(sTargetClock:="", fSnoozeTimeMin?) { ; {{{
			this.bIsRestart := false
			sCurDateTime := A_Now
			; アラーム時刻設定
			if (sTargetClock == "") {
				; 時刻初期値生成
				sInitTime := ""
				if (gbALARMTIMER_INITTIME_CUR) {
					sInitTime := FormatTime(sCurDateTime, "HH:mm")
				} else {
					iCurHour := Integer(FormatTime(sCurDateTime, "HH"))
					iCurMinutes := Integer(FormatTime(sCurDateTime, "mm"))
					sInitHour := ""
					sInitMinute := ""
					if (
					  (giALARMTIMER_INITTIME_MIN_STEP <= 0) ||
					  (giALARMTIMER_INITTIME_MIN_STEP > 60) ||
					  (Mod(60, giALARMTIMER_INITTIME_MIN_STEP) != 0)
					) {
						MsgBox "[fatal error] 時刻初期値設定に誤りがあるため、処理を中断します。"
						Return
					}
					iMinTrgt := 0
					while iCurMinutes >= iMinTrgt
					{
						iMinTrgt := iMinTrgt + giALARMTIMER_INITTIME_MIN_STEP
					}
					if (iMinTrgt = 60) {
						if (iCurHour < 23) {
							sInitHour := iCurHour + 1
						} else {
							sInitHour := "00"
						}
						sInitMinute := "00"
					} else {
						sInitHour := iCurHour
						sInitMinute := Format("{1:02d}" , String(iMinTrgt))
					}
					sInitTime := sInitHour . ":" . sInitMinute
				}
				
				; 時刻入力
				InputBoxObj := InputBox("アラームを設定します。`n時刻（e.g. 12:30）を設定してください。", "アラームタイマー", , sInitTime)
				if (InputBoxObj.Result = "Cancel") {
					MsgBox "キャンセルされたため、処理を中断します。"
					Return
				}
				sTargetClock := InputBoxObj.Value
			}
			; アラーム時刻フォーマットチェック
			Try {
				iDelimiterPos := Integer(InStr(sTargetClock, ":"))
				;MsgBox String(iDelimiterPos)
				if (iDelimiterPos = 0) { ; delimiter not found
					throw
				}
				iTargetHour := Integer(SubStr(sTargetClock, 1, iDelimiterPos-1))
				iTargetMinutes := Integer(SubStr(sTargetClock, iDelimiterPos+1, 2))
				;MsgBox iTargetHour . " " . iTargetMinutes
				if (iTargetHour < 0 || iTargetHour > 23) {
					throw
				}
				if (iTargetMinutes < 0 || iTargetMinutes > 59) {
					throw
				}
			} Catch Error as err {
				MsgBox "不正な時刻が指定されました。`n" . sTargetClock . "`n`n処理を中断します。"
				Return
			}
			sTargetDateTime := A_YYYY . A_MM . A_DD . Format("{1:02d}" , String(iTargetHour)) . Format("{1:02d}" , String(iTargetMinutes)) . "00"
			if (DateDiff(sTargetDateTime, sCurDateTime, "Seconds") < 0) {
				sTargetDateTime := DateAdd(sTargetDateTime, 1, "days")
			}
			this.sTargetDateTime := sTargetDateTime
			
			; スヌーズ時間設定
			if (!IsSet(fSnoozeTimeMin)) {
				;スヌーズ時間入力
				InputBoxObj := InputBox("スヌーズ時間を設定します。`n0.0より大きい値（e.g. 0.5）を設定してください。", "アラームタイマー", , gfALARMTIMER_SNOOZE_INIT_SEC)
				if (InputBoxObj.Result = "Cancel") {
					MsgBox "キャンセルされたため、処理を中断します。"
					Return
				}
				sSnoozeTimeMin := InputBoxObj.Value
				Try {
					fSnoozeTimeMin := Float(sSnoozeTimeMin)
				} Catch Error as err {
					MsgBox "不正なスヌーズ時間が指定されました。`n" . sSnoozeTimeMin . "`n`n処理を中断します。"
					Return
				}
			}
			; スヌーズ時間フォーマットチェック
			Try {
				if (fSnoozeTimeMin < 0.0) {
					throw
				}
			} Catch Error as err {
				MsgBox "不正なスヌーズ時間が指定されました。`n" . sSnoozeTimeMin . "`n`n処理を中断します。"
				Return
			}
			this.fSnoozeTimeMin := fSnoozeTimeMin
			
			this.bReadyToStart := true
		} ; }}}
		SetTimeWithTargetDateTime(sTargetDateTime) { ; {{{
			sTargetYear := FormatTime(sTargetDateTime, "yyyy")
			if (sTargetYear = "") {
				MsgBox "不正な時刻が指定されました。`n" . sTargetDateTime . "`n`n処理を中断します。"
				Return
			}
			this.sTargetDateTime := sTargetDateTime
			this.bReadyToStart := true
		} ; }}}
		SetSnoozeTime(fSnoozeTimeMin) { ; {{{
			if (!isFloat(fSnoozeTimeMin)) {
				Return
			}
			this.fSnoozeTimeMin := fSnoozeTimeMin
		} ; }}}
		Start() { ; {{{
			global gclsAlermTimerMap
			; sTargetDateTime: target date time. this time must be YYYYMMDDHH24MISS format.
			; 事前チェック
			if (!this.bReadyToStart) {
				Return
			}
			sTargetDateTime := this.sTargetDateTime
			fSnoozeTimeMin := this.fSnoozeTimeMin
			
			sStartDateTime := A_Now
			iIntervalMs := DateDiff(sTargetDateTime, sStartDateTime, "Seconds") * 1000
			iIntervalMin := DateDiff(sTargetDateTime, sStartDateTime, "Minutes")
			;MsgBox iIntervalMs . "`n" . sStartDateTime
			
			; タイマー開始
			sIntervalTime := ""
			if (iIntervalMin >= 60) {
				sIntervalTime := Format("{1:d}" , iIntervalMin / 60) . "時間" . String(Mod(iIntervalMin, 60)) . "分"
			} else {
				sIntervalTime := iIntervalMin . "分"
			}
			
			if (this.bShowMsgs) {
				sMsg := FormatTime(sTargetDateTime, "HH:mm") . "（" . sIntervalTime . "後）にアラームを設定しました！"
				ShowAutoHideTrayTip("アラームタイマー", sMsg, giALARMTIMER_TRAYTIP_DURATION_MS)
			}
			SetTimer this.objCallbackFunc, iIntervalMs
			
			; ログファイル生成
			if (this.bCreateLogFile) {
				if (this.bIsRestart) {
					sLogStartDateTime := this.sOrigStartDateTime
				} else {
					sLogStartDateTime := sStartDateTime
				}
				sLogFilePath :=
					EnvGet("MYDIRPATH_DESKTOP") . "\AlermTimer_" .
					FormatTime(sLogStartDateTime, "yyyyMMdd-HHmmss") .  "_to_" .
					FormatTime(sTargetDateTime, "yyyyMMdd-HHmmss") . ".log"
				sContents := sTargetDateTime . "`n" . sLogStartDateTime . "`n" . fSnoozeTimeMin
				FileAppend sContents, sLogFilePath
				this.sLogFilePath := sLogFilePath
				gclsAlermTimerMap[this.sLogFilePath] := this
			}
		} ; }}}
		Stop() { ; {{{
			global gclsAlermTimerMap
			SetTimer this.objCallbackFunc, 0
			; ログファイル削除
			if (this.bCreateLogFile) {
				DeleteFile(this.sLogFilePath)
				if (gclsAlermTimerMap.Has(this.sLogFilePath)) {
					gclsAlermTimerMap.Delete(this.sLogFilePath)
				}
			}
		} ; }}}
		TimerCallback() { ; {{{
			; 画面フラッシュ
			FlashScreen()
			
			; タイマー満了通知
			sMsg := FormatTime(this.sTargetDateTime, "HH:mm") . "になりました！"
			ShowAutoHideTrayTip("アラームタイマー", sMsg, giALARMTIMER_TRAYTIP_DURATION_MS)
			
			if (this.fSnoozeTimeMin > 0.0) {
				sAnswer := MsgBox("スヌーズを停止しますか？", "アラームタイマー", "Y/N T" . String(giALARMTIMER_SNOOZE_MSG_DURATION_SEC) . " Default2")
				if (sAnswer == "Yes") {
					; タイマークリア
					sMsg := this.fSnoozeTimeMin . "分間のスヌーズを停止しました！"
					ShowAutoHideTrayTip("アラームタイマー", sMsg, giALARMTIMER_TRAYTIP_DURATION_MS)
					this.Stop()
				} else { ; sAnswer == "No" or "Timeout"
					sMsg := this.fSnoozeTimeMin . "分間のスヌーズを設定しました！"
					ShowAutoHideTrayTip("アラームタイマー", sMsg, giALARMTIMER_TRAYTIP_DURATION_MS)
					
					; タイマー再設定
					iIntervalMs := Integer(this.fSnoozeTimeMin * 60 * 1000)
					SetTimer this.objCallbackFunc, iIntervalMs
				}
			} else {
				this.Stop()
			}
		} ; }}}
	} ; }}}

	; SimpleMind固有
	SimpleMind_FocusCentralTopic() ; {{{
	{
		Send "^a{Esc}"
	} ; }}}
	SimpleMind_WinCenter() ; {{{
	{
		Send "!c"
	} ; }}}
	SimpleMind_FocusCentralTopicAndWinCenter() ; {{{
	{
		SimpleMind_FocusCentralTopic()
		SimpleMind_WinCenter()
	} ; }}}

	; Alt+Tab後にアクティブウィンドウをフラッシュ
	InitAltTab() { ; {{{
		global isAltTabDown
		isAltTabDown := false
	} ; }}}
	PressAltTab() { ; {{{
		if (!gbALTTABFLASH_ENABLE) {
			return
		}
		global isAltTabDown
		if (!isAltTabDown) {
			isAltTabDown := true
			SetTimer(CheckAltTabUp, 30)
		}
	} ; }}}
	CheckAltTabUp() { ; {{{
		global isAltTabDown
		global giALTTABFLASH_COUNT, giALTTABFLASH_TRANSPARENCY, giALTTABFLASH_INTERVAL
		if (GetKeyState("Alt", "P")) {
			return
		}
		SetTimer(CheckAltTabUp, 0)
		isAltTabDown := false
		Sleep 80
		FlashActiveWindow(giALTTABFLASH_COUNT, giALTTABFLASH_TRANSPARENCY, giALTTABFLASH_INTERVAL, giALTTABFLASH_COLOR)
	} ; }}}

	; アクティブウィンドウ赤枠表示
	; {{{
	; 0.2s毎にアクティブウィンドウを監視し、四辺に赤枠（クリック透過のオーバーレイ）を表示する。
	InitActiveWindowBorder() { ; {{{
		global gaActWinBorderGui := []	; [top, bottom, left, right]
		if (!gbACTWINBORDER_ENABLE) {
			return
		}
		; 四辺分のクリック透過オーバーレイを生成（+E0x20 = WS_EX_TRANSPARENT）
		Loop 4 {
			oGui := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x20 -DPIScale")
			oGui.BackColor := gsACTWINBORDER_COLOR
			gaActWinBorderGui.Push(oGui)
		}
		SetTimer(UpdateActiveWindowBorder, giACTWINBORDER_INTERVAL_MS)
		Return
	} ; }}}
	UpdateActiveWindowBorder() { ; {{{
		global gaActWinBorderGui
		global giACTWINBORDER_THICKNESS
		hwnd := WinExist("A")
		if (!hwnd) {
			HideActiveWindowBorder()
			return
		}
		; 自身（枠オーバーレイ）がアクティブになった場合は更新しない
		for oGui in gaActWinBorderGui {
			if (hwnd == oGui.Hwnd) {
				return
			}
		}
		Try {
			if (WinGetMinMax("ahk_id " hwnd) == -1) {	; 最小化中は非表示
				HideActiveWindowBorder()
				return
			}
			WinGetPos(&x, &y, &w, &h, "ahk_id " hwnd)
		} Catch {
			HideActiveWindowBorder()
			return
		}
		t := giACTWINBORDER_THICKNESS
		; ウィンドウの内側を囲うように四辺を配置する
		gaActWinBorderGui[1].Show("NA x" x			" y" y			" w" w	" h" t)			; 上辺
		gaActWinBorderGui[2].Show("NA x" x			" y" (y + h - t)	" w" w	" h" t)			; 下辺
		gaActWinBorderGui[3].Show("NA x" x			" y" y			" w" t	" h" h)			; 左辺
		gaActWinBorderGui[4].Show("NA x" (x + w - t)	" y" y			" w" t	" h" h)			; 右辺
		Return
	} ; }}}
	HideActiveWindowBorder() { ; {{{
		global gaActWinBorderGui
		for oGui in gaActWinBorderGui {
			oGui.Hide()
		}
		Return
	} ; }}}
	; }}}

	; Teamsビデオ領域スクショ＆Excel貼り付け
	CaptureTeamsVideoToClipboard(iX1, iY1, iX2, iY2) ; {{{
	{
		;*** 対象ウィンドウの特定 ***
		;   アクティブウィンドウを優先し、無ければ TeamsWebView の全ウィンドウから最初のものを使う
		hWin := WinActive("ahk_class TeamsWebView")
		if (!hWin) {
			for , hw in WinGetList("ahk_class TeamsWebView") {
				hWin := hw
				break
			}
		}
		if (!hWin) {
			ShowAutoHideToolTip("[ERROR] ahk_class TeamsWebView が見つかりません", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
			return False
		}
		
		;*** クライアント座標 → スクリーン座標へ変換 ***
		pt := Buffer(8, 0)
		NumPut("Int", iX1, "Int", iY1, pt)
		if (!DllCall("ClientToScreen", "Ptr", hWin, "Ptr", pt)) {
			ShowAutoHideToolTip("[ERROR] ClientToScreen に失敗しました", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
			return False
		}
		iX := NumGet(pt, 0, "Int")
		iY := NumGet(pt, 4, "Int")
		iW := iX2 - iX1
		iH := iY2 - iY1
		if (iW <= 0 or iH <= 0) {
			ShowAutoHideToolTip("[ERROR] 対象領域のサイズが不正です (" . iW . "x" . iH . ")", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
			return False
		}
		
		;*** 画面からビットマップへコピー (GDI) ***
		hdcScreen := DllCall("GetDC", "Ptr", 0, "Ptr")
		hdcMem := DllCall("CreateCompatibleDC", "Ptr", hdcScreen, "Ptr")
		hBmp := DllCall("CreateCompatibleBitmap", "Ptr", hdcScreen, "Int", iW, "Int", iH, "Ptr")
		hBmpOld := DllCall("SelectObject", "Ptr", hdcMem, "Ptr", hBmp, "Ptr")
		; SRCCOPY(0x00CC0020) | CAPTUREBLT(0x40000000): レイヤードウィンドウも含めて取得
		bBlt := DllCall("BitBlt", "Ptr", hdcMem, "Int", 0, "Int", 0, "Int", iW, "Int", iH, "Ptr", hdcScreen, "Int", iX, "Int", iY, "UInt", 0x40CC0020)
		DllCall("SelectObject", "Ptr", hdcMem, "Ptr", hBmpOld)
		DllCall("DeleteDC", "Ptr", hdcMem)
		DllCall("ReleaseDC", "Ptr", 0, "Ptr", hdcScreen)
		if (!bBlt) {
			DllCall("DeleteObject", "Ptr", hBmp)
			ShowAutoHideToolTip("[ERROR] BitBlt に失敗しました", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
			return False
		}
		
		;*** クリップボードへ設定 (CF_BITMAP = 2) ***
		;   SetClipboardData 成功後はビットマップの所有権がシステムへ移るため DeleteObject しない
		bOk := False
		Loop 10 {
			if (DllCall("OpenClipboard", "Ptr", A_ScriptHwnd)) {
				DllCall("EmptyClipboard")
				bOk := DllCall("SetClipboardData", "UInt", 2, "Ptr", hBmp, "Ptr") ? True : False
				DllCall("CloseClipboard")
				break
			}
			Sleep 50
		}
		if (!bOk) {
			DllCall("DeleteObject", "Ptr", hBmp)
			ShowAutoHideToolTip("[ERROR] クリップボードへの設定に失敗しました", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
			return False
		}
		
		ShowAutoHideToolTip("Teams ビデオ領域をコピーしました (" . iW . "x" . iH . ")", giSTART_PRG_TOOLTIP_SHOW_TIME_MS)
		return True
	} ; }}}
	PasteCaptureImgAndResize(iSize) ; {{{
	{
		xl := ComObjActive("Excel.Application")
		xl.ActiveSheet.Paste()
		sr := xl.Selection.ShapeRange
		sr.LockAspectRatio := -1                   ; msoTrue
		sr.Width := xl.CentimetersToPoints(iSize)
	} ; }}}

;* ***************************************************************
;* Functions (common)
;* ***************************************************************
	; 値のクリッピング
	CropValue(iValue, iMin, iMax) ; {{{
	{
		if ( iValue < iMin ) {
			return iMin
		} else {
			if ( iValue > iMax ) {
				return iMax
			} else {
				return iValue
			}
		}
	} ; }}}
	; 配列内の値存在確認
	ExistArrayValue(axArray, xValue) ; {{{
	{
		bIsExist := false
		Loop (axArray.Length) {
			if (xValue == axArray[A_Index]) {
				bIsExist := true
			}
		}
		return bIsExist
	} ; }}}
	; ファイル削除
	DeleteFile(sFilePattern) ; {{{
	{
		if (FileExist(sFilePattern)) {
			FileDelete sFilePattern
		}
	} ; }}}
	; モニタ数取得
	GetMonitorNum() ; {{{
	{
		return SysGet(80) ; SM_CMONITORS: Number of display monitors on the desktop (not including "non-display pseudo-monitors").
	} ; }}}
	; モニタ情報取得
	class MonPosSizeInfo { ; {{{
		__New(sMonName:="", iX:=0, iY:=0, iWidth:=0, iHeight:=0) {
			this.sMonName := sMonName
			this.iX := iX
			this.iY := iY
			this.iWidth := iWidth
			this.iHeight := iHeight
		}
	}
	GetMonitorPosInfo( iMonIdx )
	{
		clsMonPosSizeInfo := MonPosSizeInfo()
		iMonNum := GetMonitorNum()
		if ( iMonIdx > iMonNum)
		{
			return clsMonPosSizeInfo
		}
		
		try
		{
			ActualN := MonitorGetWorkArea(iMonIdx, &iLeft, &iTop, &iRight, &iBottom)
		;	MsgBox "iLeft: " iLeft " -- iTop: " iTop " -- iRight: " iRight " -- iBottom: " iBottom
		} Catch Error as err {
			MsgBox Format("{1}: {2}.`n`nFile:`t{3}`nLine:`t{4}`nWhat:`t{5}`nStack:`n{6}"
				, type(err), err.Message, err.File, err.Line, err.What, err.Stack)
			return
		}
		if ( iLeft < iRight ) {
			iX := iLeft
			iWidth := iRight - iLeft + 1
		} else {
			iX := iRight
			iWidth := iLeft - iRight + 1
		}
		iY := iTop
		iHeight := iBottom - iTop + 1
	;	MsgBox "[DBG] GetMonitorPosInfo() 01" . "`n iMonIdx = " . iMonIdx . "`n iX = " . iX . "`n iY = " . iY . "`n iWidth = " . iWidth . "`n iHeight = " . iHeight
		
		clsMonPosSizeInfo.iX := iX
		clsMonPosSizeInfo.iY := iY
		clsMonPosSizeInfo.iWidth := iWidth
		clsMonPosSizeInfo.iHeight := iHeight
	;	MsgBox "[DBG] GetMonitorPosInfo() 02" . "`n iMonIdx = " . iMonIdx . "`n iX = " . iX . "`n iY = " . iY . "`n iWidth = " . iWidth . "`n iHeight = " . iHeight
		return clsMonPosSizeInfo
	} ; }}}
	; モニタ情報出力
	OutputMonitorInfos() ; {{{
	{
		global gmMonIdxMap
		iMonNum := GetMonitorNum()
		iMonIdx := 1
		sMonStr := ""
		
		sMonStr := sMonStr . "`n" . "### Monitor size and positions"
		sMonStr := sMonStr . "`n" . "MonIdx:	MonName,	X(left),	Y(top),	Width,	Height"
		while iMonIdx <= iMonNum
		{
		;	ActualN := MonitorGetWorkArea(iMonIdx, &Left, &Top, &Right, &Bottom)
		;	sMonStr := sMonStr . "`n" . Format("monitor={1}: left={2}, top={3}, right={4}, bottom={5}", iMonIdx, Left, Top, Right, Bottom)
			clsMonPosSizeInfo := GetMonitorPosInfo( iMonIdx )
			sMonStr := sMonStr . "`n" . Format("{1}:	{2},	{3},	{4},	{5},	{6}", iMonIdx, MonitorGetName(iMonIdx), clsMonPosSizeInfo.iX, clsMonPosSizeInfo.iY, clsMonPosSizeInfo.iWidth, clsMonPosSizeInfo.iHeight)
			
			iMonIdx += 1
		}
		
		sMonStr := sMonStr . "`n"
		sMonStr := sMonStr . "`n" . "### giMON_POSSIZE_INFOS"
		sMonStr := sMonStr . "`n" . "	MonName,	X(left),	Y(top),	Width,	Height"
		for , mon_possize_info in giMON_POSSIZE_INFOS {
			sMonStr := sMonStr . "`n" . Format("	{1},		{2},	{3},	{4},	{5}", mon_possize_info.sMonName, mon_possize_info.iX, mon_possize_info.iY, mon_possize_info.iWidth, mon_possize_info.iHeight)
		}

		sMonStr := sMonStr . "`n"
		sMonStr := sMonStr . "`n" . "### Monitor names"
		For sMonName, iMonIdx in gmMonIdxMap {
			sMonStr := sMonStr . "`n" . sMonName . ": " . iMonIdx
		}

		MsgBox sMonStr
	} ; }}}
	; モニタ番号収集
	CorrectMonIndexMap() { ; {{{
		global gmMonIdxMap := Map()  ; sMonName: iMonIdx
		iMonNum := GetMonitorNum()
		Loop iMonNum {
			iMonIdx := A_Index
			clsMon := GetMonitorPosInfo(iMonIdx)
			for , mon_possize_info in giMON_POSSIZE_INFOS {
				if (
					((mon_possize_info.iX - giMON_POS_TORELANCE) <= clsMon.iX) and (clsMon.iX <= (mon_possize_info.iX + giMON_POS_TORELANCE)) and
					((mon_possize_info.iY - giMON_POS_TORELANCE) <= clsMon.iY) and (clsMon.iY <= (mon_possize_info.iY + giMON_POS_TORELANCE)) and
					((mon_possize_info.iWidth - giMON_SIZE_TORELANCE) <= clsMon.iWidth) and (clsMon.iWidth <= (mon_possize_info.iWidth + giMON_SIZE_TORELANCE)) and
					((mon_possize_info.iHeight - giMON_SIZE_TORELANCE) <= clsMon.iHeight) and (clsMon.iHeight <= (mon_possize_info.iHeight + giMON_SIZE_TORELANCE))
				) {
					gmMonIdxMap[mon_possize_info.sMonName] := iMonIdx
				}
			}
		}
		if (gmMonIdxMap.Count = 0) {
			gmMonIdxMap["MAIN"] := MonitorGetPrimary()
		}
	} ; }}}
	; アクティブウィンドウフラッシュ
	FlashActiveWindow(iCount:=1, iTransparency:=150, iInterval:=80, sColor:="000000") { ; {{{
		hwnd := WinExist("A")
		if (!hwnd) {
			return
		}
		WinGetPos(&x, &y, &w, &h, hwnd)
		; Create black click-through overlay (+E0x20 = WS_EX_TRANSPARENT)
		oGui := Gui("+AlwaysOnTop -Caption +ToolWindow +E0x20")
		oGui.BackColor := sColor
		WinSetTransparent(iTransparency, oGui)
		Loop iCount {
			oGui.Show("x" x " y" y " w" w " h" h " NoActivate")
			Sleep iInterval
			oGui.Hide()
			Sleep iInterval
		}
		oGui.Destroy()
	} ; }}}
