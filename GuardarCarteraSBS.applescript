using terms from application "Mail"
	on perform mail action with messages theMessages for rule theRule
		set targetFolder to "/Users/Usuario/Library/CloudStorage/OneDrive-Personal/SBS/reportes/"
		tell application "Mail"
			repeat with eachMessage in theMessages
				try
					set theAttachments to mail attachments of eachMessage
					repeat with theAttachment in theAttachments
						set attName to name of theAttachment
						if attName ends with ".pdf" then
							set savePath to targetFolder & attName
							try
								save theAttachment in POSIX file savePath
							end try
						end if
					end repeat
				end try
			end repeat
		end tell
	end perform mail action with messages
end using terms from
