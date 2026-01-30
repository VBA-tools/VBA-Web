on FileExists(filePath)
    tell application "System Events"
		return (exists disk item filePath) and class of disk item filePath = file
	end tell
end FileExists

on DeleteFile(filePath)
    if FileExists(filePath) then
        do shell script "rm " & quoted form of POSIX path of filePath
    end if
end DeleteFile

on BrowseForProjectPath()
    set fileTypes to {"com.microsoft.Excel.xls", "org.openxmlformats.spreadsheetml.sheet.macroenabled"}
    set chosenFile to choose file of type fileTypes with prompt "Choose Project (Excel or Access)" without multiple selections allowed
    return POSIX path of chosenFile
end BrowseForProjectPath