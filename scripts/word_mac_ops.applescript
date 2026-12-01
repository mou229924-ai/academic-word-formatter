-- Microsoft Word for Mac AppleScript helper invoked by word_ops.sh on macOS.
-- Arguments:
--   1: action      (UpdateFields | ExportPdf | UpdateAndExportPdf | ConvertToTransitional)
--   2: sourcePath  (canonical POSIX path to input .docx)
--   3: workPath    (canonical POSIX path to final output .docx; used so FILENAME fields match final name)
--   4: stagePdf    (POSIX path to temporary staged .pdf, or empty string)
--
-- Safety & Error handling:
--   - Resolves the opened document strictly by matching its full POSIX path against openPosix
--     (NEVER blindly operates on or closes an unrelated active document).
--   - Does NOT swallow AppleScript errors during field/TOC/header/footer updates. Any error closes
--     ONLY the verified docRef without saving and re-raises to the caller so word_ops.sh rolls back outputs.
-- Note: macOS Word AppleScript does not expose Windows Fields.Update() integer error indices.
--       First run on macOS may trigger a system Automation / file access permission prompt.

on normalizePosixPath(p)
	set s to p as text
	if (length of s) > 1 and s ends with "/" then
		set s to text 1 thru -2 of s
	end if
	return s
end normalizePosixPath

on resolveDocPosixPath(rawFullName)
	set fnText to rawFullName as text
	if fnText starts with "/" then
		return my normalizePosixPath(fnText)
	end if
	try
		return my normalizePosixPath(POSIX path of (fnText as alias))
	on error
		try
			return my normalizePosixPath(POSIX path of fnText)
		on error
			return ""
		end try
	end try
end resolveDocPosixPath

on run argv
	if (count of argv) < 4 then
		error "Usage: word_mac_ops.applescript <action> <sourcePath> <workPath> <stagePdf>"
	end if

	set actionName to item 1 of argv
	set sourcePosix to my normalizePosixPath(item 2 of argv)
	set workPosix to my normalizePosixPath(item 3 of argv)
	set pdfPosix to item 4 of argv

	set openPosix to workPosix
	if actionName is "ConvertToTransitional" or actionName is "ExportPdf" then
		set openPosix to sourcePosix
	end if

	set openFile to POSIX file openPosix
	set docRef to missing value

	tell application "Microsoft Word"
		try
			open openFile

			-- Locate ONLY the exact document matching openPosix (never touch an unrelated active document)
			repeat with candDoc in (every document)
				try
					set candFull to full name of candDoc
					if my resolveDocPosixPath(candFull) is openPosix then
						set docRef to candDoc
						exit repeat
					end if
				end try
			end repeat

			if docRef is missing value then
				error "Opened document could not be matched by exact path (refusing to touch unrelated active document): " & openPosix
			end if

			if actionName is "ConvertToTransitional" then
				set outHfs to (POSIX file workPosix) as text
				save as docRef file name outHfs file format format document
			end if

			if actionName is "UpdateFields" or actionName is "UpdateAndExportPdf" then
				if (count of fields of docRef) > 0 then
					update field every field of docRef
				end if

				if (count of tables of contents of docRef) > 0 then
					repeat with tocItem in (every table of contents of docRef)
						update tocItem
					end repeat
				end if

				repeat with secItem in (every section of docRef)
					repeat with idx in {header footer primary, header footer first page, header footer even pages}
						set hdrObj to get header secItem index idx
						if exists hdrObj then
							set hdrRange to text object of hdrObj
							if (count of fields of hdrRange) > 0 then
								update field every field of hdrRange
							end if
						end if
						set ftrObj to get footer secItem index idx
						if exists ftrObj then
							set ftrRange to text object of ftrObj
							if (count of fields of ftrRange) > 0 then
								update field every field of ftrRange
							end if
						end if
					end repeat
				end repeat

				save docRef
			end if

			if actionName is "ExportPdf" or actionName is "UpdateAndExportPdf" then
				set pdfHfs to (POSIX file pdfPosix) as text
				save as docRef file name pdfHfs file format format PDF
			end if

			close docRef saving no
			set docRef to missing value
		on error errMsg number errNum
			if docRef is not missing value then
				try
					close docRef saving no
				end try
			end if
			error ("Microsoft Word macOS automation failed during " & actionName & ": " & errMsg) number errNum
		end try
	end tell
end run
