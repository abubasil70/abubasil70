#Requires AutoHotkey v2.0

; --- 1. CSV File Path Setup ---
Global CSV_FilePath := A_ScriptDir "\quran.csv"  ; ضع ملف quran.csv في نفس مجلد السكريبت
Global QuranData := Map()  ; خريطة لتخزين بيانات القرآن
Global PageData := Map()   ; خريطة لتخزين الآيات حسب الصفحة
Global SettingsFile := A_ScriptDir "\setting.ini"  ; ملف الإعدادات

; --- 2. Load CSV Data ---
LoadCSVData()

; --- 3. State Variables ---
Global IsPlaying := false
Global IsPaused  := false
Global MaxAyaCount := 0
Global CurrentAyaID := 0
Global CurrentPage := 1
Global CurrentSura := 1
Global AudioPath := ""  ; مسار الصوتيات المختار

; --- 4. GUI Building ---
MyGui := Gui("+AlwaysOnTop", "القرآن الكريم")
MyGui.SetFont("s11", "Segoe UI")

; Media Player (Hidden)
Global WMP := MyGui.Add("ActiveX", "w0 h0", "WMPlayer.OCX").Value

; Surah Names Array
SuraNames := ["الفاتحة","البقرة","آل عمران","النساء","المائدة","الأنعام","الأعراف","الأنفال","التوبة","يونس","هود","يوسف","الرعد","إبراهيم","الحجر","النحل","الإسراء","الكهف","مريم","طه","الأنبياء","الحج","المؤمنون","النور","الفرقان","الشعراء","النمل","القصص","العنكبوت","الروم","لقمان","السجدة","الأحزاب","سبأ","فاطر","يس","الصافات","ص","الزمر","غافر","فصلت","الشورى","الزخرف","الدخان","الجاثية","الأحقاف","محمد","الفتح","الحجرات","ق","الذاريات","الطور","النجم","القمر","الرحمن","الواقعة","الحديد","المجادلة","الحشر","الممتحنة","الصف","الجمعة","المنافقون","التغابن","الطلاق","التحريم","الملك","القلم","الحاقة","المعارج","نوح","الجن","المزمل","المدثر","القيامة","الإنسان","المرسلات","النبأ","النازعات","عبس","التكوير","الانفطار","المطففين","الانشقاق","البروج","الطارق","الأعلى","الغاشية","الفجر","البلد","الشمس","الليل","الضحى","الشرح","التين","العلق","القدر","البينة","الزلزلة","العاديات","القارعة","التكاثر","العصر","الهمزة","الفيل","قريش","الماعون","الكوثر","الكافرون","النصر","المسد","الإخلاص","الفلق","الناس"]

; Layout: إعادة ترتيب العناصر - استبدال قراءة وتوقف
BtnStop  := MyGui.Add("Button", "x20 y15 w70 h35", "توقف")
BtnPause := MyGui.Add("Button", "x95 y15 w70 h35", "إيقاف")
BtnPlay  := MyGui.Add("Button", "x170 y15 w70 h35", "قراءة")

MyGui.Add("Text", "x394 y20 w50", "القارئ")
ReadersList := GetReadersList()
if (ReadersList.Length = 0) {
    ReadersList.Push("لا يوجد قراء")
}
ReaderSelect := MyGui.Add("DropDownList", "x260 y17 w120 vReader Choose1", ReadersList)
ReaderSelect.OnEvent("Change", UpdateAudioPath)

MyGui.Add("Text", "x544 y20 w50", ":الآية ")
AyaSelect := MyGui.Add("DropDownList", "x476 y17 w50 vAyaNum")

SuraList := []
for i, name in SuraNames
    SuraList.Push(Format("{:03} - {}", i, name))
SuraSelect := MyGui.Add("DropDownList", "x610 y17 w120 vSuraNum Choose1", SuraList)
MyGui.Add("Text", "x740 y20 w40", ":السورة")

; HTML ActiveX for Display
Global WB := MyGui.Add("ActiveX", "x20 y70 w760 h450", "Shell.Explorer").Value
WB.Silent := true
WB.Navigate("about:blank")
while WB.ReadyState != 4
    Sleep(10)

; Oracle APEX Style Template - مع تحسين التنسيق
HTML_Template := "
(
<!DOCTYPE html>
<html>
<head>
<meta http-equiv='X-UA-Compatible' content='IE=edge'>
<style>
    body { 
        font-family: 'Traditional Arabic', serif; 
        font-size: 32px; 
        direction: rtl; 
        text-align: justify; 
        background-color: #fcf3cf; 
        padding: 30px;
        line-height: 1.6;
        margin: 0;
        font-weight: bold;
    }
    .ayah { 
        padding: 2px 10px; 
        border-radius: 8px; 
        transition: all 0.4s; 
        color: #2c3e50; 
        display: inline;
        font-weight: bold;
    }
    .highlight { 
        background-color: #90EE90 !important;
        color: #000;
        box-shadow: 0px 2px 5px rgba(0,0,0,0.1);
        font-weight: bold;
    }
    .aya-num { 
        color: #2980b9; 
        font-size: 26px; 
        font-weight: bold; 
        margin: 0 5px; 
    }
    .page-indicator {
        position: fixed;
        bottom: 10px;
        left: 50%;
        transform: translateX(-50%);
        background-color: rgba(52, 73, 94, 0.8);
        color: white;
        padding: 8px 15px;
        border-radius: 5px;
        font-size: 18px;
        font-weight: bold;
        z-index: 1000;
    }
</style>

</head>
<body oncontextmenu="return false">

<div id='content'></div>
<div class='page-indicator' id='pageNum'>صفحة: ١</div>
</body>
</html>
)"
WB.Document.write(HTML_Template)

; Events
SuraSelect.OnEvent("Change", UpdateAyaList)
SuraSelect.OnEvent("Change", SaveSettings)  ; حفظ عند تغيير السورة
AyaSelect.OnEvent("Change", SaveSettings)   ; حفظ عند تغيير الآية
BtnPlay.OnEvent("Click", StartPlayback)
BtnPause.OnEvent("Click", TogglePause)
BtnStop.OnEvent("Click", StopPlayback)
MyGui.OnEvent("Close", Cleanup)

; تحديث مسار الصوتيات الأولي
UpdateAudioPath()

; تحميل الإعدادات المحفوظة
LoadSettings()

MyGui.Show("w800 h540")

; --- 5. Functions ---

GetReadersList() {
    ; الحصول على قائمة القراء من مجلد audio
    AudioFolder := A_ScriptDir "\audio"
    ReadersList := []
    
    ; التحقق من وجود مجلد audio
    if !DirExist(AudioFolder) {
        MsgBox("مجلد audio غير موجود!`n`nيرجى إنشاء مجلد 'audio' في نفس مجلد السكريبت ووضع مجلدات القراء بداخله")
        return ReadersList
    }
    
    ; البحث عن جميع المجلدات داخل audio
    Loop Files, AudioFolder "\*", "D"  ; D = Directories only
    {
        ReadersList.Push(A_LoopFileName)
    }
    
    return ReadersList
}

UpdateAudioPath(*) {
    ; تحديث مسار الصوتيات بناءً على القارئ المختار
    SelectedReader := ReaderSelect.Text
    
    if (SelectedReader = "لا يوجد قراء" || SelectedReader = "") {
        Global AudioPath := ""
        return
    }
    
    Global AudioPath := A_ScriptDir "\audio\" SelectedReader "\"
    
    ; حفظ القارئ المختار
    SaveSettings()
}

LoadCSVData() {
    ; تحميل بيانات CSV إلى الذاكرة
    if !FileExist(CSV_FilePath) {
        MsgBox("ملف CSV غير موجود: " CSV_FilePath "`n`nيرجى وضع ملف quran.csv في نفس مجلد السكريبت")
        ExitApp()
    }
    
    FileContent := FileRead(CSV_FilePath, "UTF-8")
    Lines := StrSplit(FileContent, "`n", "`r")
    
    ; تجاوز السطر الأول (العناوين)
    Loop Lines.Length {
        if (A_Index = 1)
            continue
            
        Line := Trim(Lines[A_Index])
        if (Line = "")
            continue
            
        ; تحليل CSV مع معالجة الفواصل داخل علامات الاقتباس
        Fields := ParseCSVLine(Line)
        
        if (Fields.Length >= 5) {
            qid := Fields[1]
            sura := Fields[2]
            ayanum := Fields[3]
            ayah := Fields[4]
            page := Fields[5]
            
            ; إنشاء مفتاح للسورة إذا لم يكن موجوداً
            if !QuranData.Has(sura)
                QuranData[sura] := Map()
            
            ; تخزين الآية مع رقم الصفحة
            QuranData[sura][ayanum] := {text: ayah, page: page}
            
            ; تخزين الآيات حسب الصفحة
            if !PageData.Has(page)
                PageData[page] := []
            PageData[page].Push({sura: sura, ayanum: ayanum, ayah: ayah})
        }
    }
}

ParseCSVLine(Line) {
    ; دالة لتحليل سطر CSV مع معالجة علامات الاقتباس
    Fields := []
    InQuotes := false
    CurrentField := ""
    
    Loop Parse, Line {
        char := A_LoopField
        
        if (char = '"') {
            InQuotes := !InQuotes
        } else if (char = "," && !InQuotes) {
            Fields.Push(Trim(CurrentField, '"'))
            CurrentField := ""
        } else {
            CurrentField .= char
        }
    }
    
    ; إضافة الحقل الأخير
    if (CurrentField != "")
        Fields.Push(Trim(CurrentField, '"'))
    
    return Fields
}

ToHindi(n) {
    ; دالة تحويل الأرقام إلى هندية
    hindi := ["٠","١","٢","٣","٤","٥","٦","٧","٨","٩"]
    out := ""
    for char in StrSplit(String(n))
        out .= hindi[Integer(char) + 1]
    return out
}

UpdateAyaList(*) {
    SelectedSura := Integer(SubStr(SuraSelect.Text, 1, 3))
    Global CurrentSura := SelectedSura
    
    ; حفظ القيمة المختارة حالياً قبل حذف القائمة
    CurrentAyaValue := 0
    try {
        CurrentAyaValue := Integer(AyaSelect.Text)
    }
    
    AyaSelect.Delete()
    
    ; التحقق من وجود السورة في البيانات
    if !QuranData.Has(String(SelectedSura)) {
        MsgBox("السورة رقم " SelectedSura " غير موجودة في ملف CSV")
        return
    }
    
    SuraData := QuranData[String(SelectedSura)]
    
    ; الحصول على أول آية لمعرفة الصفحة الأولى
    FirstAyaData := ""
    for ayanum, data in SuraData {
        FirstAyaData := data
        Global CurrentPage := Integer(data.page)
        break
    }
    
    ; بناء قائمة الآيات لهذه السورة
    AyaArray := []
    for AyaNum in SuraData
        AyaArray.Push(Integer(AyaNum))
    
    BubbleSort(&AyaArray)
    AyaSelect.Add(AyaArray)
    
    ; محاولة استعادة القيمة السابقة إذا كانت موجودة
    RestoredIndex := 0
    if (CurrentAyaValue != 0) {
        for i, num in AyaArray {
            if (num = CurrentAyaValue) {
                RestoredIndex := i
                break
            }
        }
    }
    
    ; تعيين القيمة المستعادة أو الآية الأولى
    if (RestoredIndex != 0) {
        AyaSelect.Value := RestoredIndex
        ; عرض الصفحة الصحيحة للآية المختارة
        AyaPage := GetAyaPage(SelectedSura, CurrentAyaValue)
        if (AyaPage != 0) {
            DisplayPage(AyaPage, SelectedSura)
        } else {
            DisplayPage(CurrentPage, SelectedSura)
        }
    } else {
        AyaSelect.Value := 1
        ; عرض الصفحة الأولى مع تصفية السورة المختارة
        DisplayPage(CurrentPage, SelectedSura)
    }
}

DisplayPage(PageNum, FilterSura := 0) {
    ; عرض صفحة واحدة فقط مع تصفية حسب السورة إذا لزم الأمر
    Global CurrentPage := PageNum
    
    if !PageData.Has(String(PageNum)) {
        return
    }
    
    PageAyahs := PageData[String(PageNum)]
    HTML_Content := ""
    Global MaxAyaCount := 0
    
    ; بناء محتوى HTML للصفحة مع التصفية حسب السورة
    for ayaData in PageAyahs {
        ; إذا تم تحديد سورة معينة، نعرض فقط آيات هذه السورة
        if (FilterSura != 0 && Integer(ayaData.sura) != FilterSura)
            continue
            
        AyaText := ayaData.ayah
        AyaNum := ayaData.ayanum
        HindiNum := ToHindi(AyaNum)
        
        HTML_Content .= "<span class='ayah' id='aya" AyaNum "_s" ayaData.sura "'>" AyaText " <span class='aya-num'>(" HindiNum ")</span></span> "
        MaxAyaCount++
    }
    
    ; تحديث المحتوى
    WB.Document.getElementById("content").innerHTML := HTML_Content
    WB.Document.getElementById("pageNum").innerHTML := "صفحة: " ToHindi(PageNum)
}

GetAyaPage(SuraNum, AyaNum) {
    ; الحصول على رقم الصفحة لآية معينة
    if QuranData.Has(String(SuraNum)) {
        SuraData := QuranData[String(SuraNum)]
        if SuraData.Has(String(AyaNum)) {
            return Integer(SuraData[String(AyaNum)].page)
        }
    }
    return 0
}

BubbleSort(&arr) {
    ; فرز بسيط للأرقام
    n := arr.Length
    Loop n - 1 {
        i := A_Index
        Loop n - i {
            j := A_Index
            if (arr[j] > arr[j + 1]) {
                temp := arr[j]
                arr[j] := arr[j + 1]
                arr[j + 1] := temp
            }
        }
    }
}

StartPlayback(*) {
    if IsPlaying 
        return
    Global IsPlaying := true
    Global IsPaused  := false
    
    Loop {
        if !IsPlaying
            break
        while IsPaused {
            if !IsPlaying
                break
            Sleep(200)
        }

        SuraNum := Integer(SubStr(SuraSelect.Text, 1, 3))
        AyaNum  := Integer(AyaSelect.Text)

        ; التحقق من تغيير الصفحة
        AyaPage := GetAyaPage(SuraNum, AyaNum)
        if (AyaPage != CurrentPage && AyaPage != 0) {
            DisplayPage(AyaPage, SuraNum)  ; تصفية حسب السورة الحالية
            Sleep(300) ; انتظار قصير لتحميل الصفحة
        }

        HighlightAya(SuraNum, AyaNum)

        SuraIdx := Format("{:03}", SuraNum)
        AyaIdx  := Format("{:03}", AyaNum)
        FilePath := AudioPath . SuraIdx . AyaIdx . ".mp3"
        
        ; التحقق من وجود مسار صحيح
        if (AudioPath = "") {
            MsgBox("يرجى اختيار قارئ من القائمة أولاً!")
            StopPlayback()
            break
        }
        
        if FileExist(FilePath) {
            WMP.url := FilePath
            WMP.controls.play()
            while (WMP.playState != 1 && IsPlaying) {
                if IsPaused {
                    Sleep(200)
                    continue
                }
                Sleep(200)
            }
            if !IsPlaying
                break
        } else {
            MsgBox("File not found: " . FilePath)
            StopPlayback()
            break
        }

        ; الانتقال للآية التالية
        if !QuranData.Has(String(SuraNum)) {
            StopPlayback()
            break
        }
        
        SuraData := QuranData[String(SuraNum)]
        AyaNums := []
        for num in SuraData
            AyaNums.Push(Integer(num))
        BubbleSort(&AyaNums)
        
        ; البحث عن الآية التالية
        NextAya := 0
        for i, num in AyaNums {
            if (num = AyaNum && i < AyaNums.Length) {
                NextAya := AyaNums[i + 1]
                break
            }
        }
        
        if (NextAya != 0) {
            ; تحديث اختيار الآية
            for i, num in AyaNums {
                if (num = NextAya) {
                    AyaSelect.Value := i
                    break
                }
            }
        } else {
            ; الانتقال للسورة التالية
            if (SuraNum < 114) {
                SuraSelect.Value += 1
                UpdateAyaList()
            } else {
                StopPlayback()
                break
            }
        }
        
        ; حفظ الموضع الحالي
        SaveSettings()
    }
}

HighlightAya(SuraNum, TargetAya) {
    Global CurrentAyaID
    if (CurrentAyaID != 0) {
        try WB.Document.getElementById("aya" CurrentAyaID "_s" CurrentSura).className := "ayah"
    }
    try {
        Element := WB.Document.getElementById("aya" TargetAya "_s" SuraNum)
        Element.className := "ayah highlight"
        Element.scrollIntoView(true) ; true = التمرير لأعلى الصفحة
        Global CurrentAyaID := TargetAya
        Global CurrentSura := SuraNum
    }
}

TogglePause(*) {
    Global IsPaused := !IsPaused
    if IsPaused
        WMP.controls.pause()
    else
        WMP.controls.play()
}

StopPlayback(*) {
    Global IsPlaying := false
    Global IsPaused  := false
    WMP.controls.stop()
    WMP.url := "" 
}

Cleanup(*) {
    Global IsPlaying := false
    try WMP.controls.stop()
    
    ; حفظ الإعدادات قبل الإغلاق
    SaveSettings()
    
    ExitApp()
}

; --- 6. Settings Functions ---

SaveSettings(*) {
    ; حفظ الإعدادات الحالية في ملف INI
    try {
        ; الحصول على السورة والآية الحاليين
        CurrentSuraNum := Integer(SubStr(SuraSelect.Text, 1, 3))
        CurrentAyaNum := Integer(AyaSelect.Text)
        CurrentReader := ReaderSelect.Text
        
        ; كتابة الإعدادات
        IniWrite(CurrentSuraNum, SettingsFile, "LastPosition", "Sura")
        IniWrite(CurrentAyaNum, SettingsFile, "LastPosition", "Aya")
        IniWrite(CurrentReader, SettingsFile, "Audio", "Reader")
    } catch as err {
        ; في حالة حدوث خطأ، نتجاهله لعدم إزعاج المستخدم
    }
}

LoadSettings() {
    ; تحميل الإعدادات المحفوظة
    try {
        if !FileExist(SettingsFile)
            return
        
        ; قراءة الإعدادات المحفوظة
        SavedSura := IniRead(SettingsFile, "LastPosition", "Sura", "1")
        SavedAya := IniRead(SettingsFile, "LastPosition", "Aya", "1")
        SavedReader := IniRead(SettingsFile, "Audio", "Reader", "")
        
        ; تطبيق القارئ المحفوظ
        if (SavedReader != "" && SavedReader != "لا يوجد قراء") {
            ; البحث عن القارئ في القائمة
            Loop ReadersList.Length {
                if (ReadersList[A_Index] = SavedReader) {
                    ReaderSelect.Value := A_Index
                    UpdateAudioPath()
                    break
                }
            }
        }
        
        ; تطبيق السورة المحفوظة
        SuraNum := Integer(SavedSura)
        AyaNum := Integer(SavedAya)
        
        if (SuraNum >= 1 && SuraNum <= 114) {
            ; تعيين السورة
            SuraSelect.Value := SuraNum
            
            ; تحديث قائمة الآيات مع الاحتفاظ بالآية المطلوبة
            SelectedSura := SuraNum
            Global CurrentSura := SelectedSura
            AyaSelect.Delete()
            
            ; التحقق من وجود السورة في البيانات
            if !QuranData.Has(String(SelectedSura)) {
                return
            }
            
            SuraData := QuranData[String(SelectedSura)]
            
            ; بناء قائمة الآيات
            AyaArray := []
            for num in SuraData
                AyaArray.Push(Integer(num))
            BubbleSort(&AyaArray)
            AyaSelect.Add(AyaArray)
            
            ; البحث عن الآية المحفوظة وتطبيقها
            AyaIndex := 1
            for i, num in AyaArray {
                if (num = AyaNum) {
                    AyaIndex := i
                    break
                }
            }
            
            ; تطبيق الآية
            AyaSelect.Value := AyaIndex
            
            ; عرض الصفحة الصحيحة
            AyaPage := GetAyaPage(SuraNum, AyaNum)
            if (AyaPage != 0) {
                DisplayPage(AyaPage, SuraNum)
            }
        }
    } catch as err {
        ; في حالة حدوث خطأ في القراءة، نبدأ من البداية
        UpdateAyaList()
    }
}
