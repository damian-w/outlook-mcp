/**
 * Every AppleScript this server can run. All scripts are fixed text: values from tool calls are
 * passed as `argv` and never spliced into the source, and every script passes `assertReadOnly`.
 *
 * Conventions (enforced by guard.ts):
 *  - every script variable, loop variable, script object and script property is `vSomething`;
 *  - reads only. The only side effect allowed is `save vX in (POSIX file vPath)` for copying an
 *    attachment or a message to a local file;
 *  - nothing that makes Outlook contact Exchange (no sync, autodiscover, queries, downloads);
 *  - no `whose` filters or Outlook search: filtering happens in TypeScript over plain reads;
 *  - the account, folder or message is always checked against the configured Exchange account
 *    (same class, id and address), so "On My Computer" folders and any other account are unreachable;
 *  - folders and messages must also sit under the account's own mailbox root (the Inbox's parent),
 *    so shared, delegated and public folders that Outlook shows inside the account are unreachable;
 *  - content of rights-protected (IRM) or S/MIME-encrypted messages is never read or saved, because
 *    that can make Outlook contact a rights server or ask for keys.
 *
 * argv[1] is always the configured account's email address.
 */

const RUN_START = `
on run argv
	if application "Microsoft Outlook" is not running then error "OUTLOOK_MCP:NOT_RUNNING" number 1000
	set vWanted to item 1 of argv
	script vMemo
		property vOkIds : {}
	end script
	tell application "Microsoft Outlook"
		with timeout of 900 seconds
			set vAcct to my findAccount(vWanted)
			set vMe to {vCls:class of vAcct, vAid:id of vAcct, vAem:email address of vAcct, vRoot:my mailboxRoot(vAcct), vMemo:vMemo}
`;

const RUN_END = `
		end timeout
	end tell
end run
`;

const HANDLERS = `
on findAccount(vWanted)
	tell application "Microsoft Outlook"
		repeat with vA in (exchange accounts)
			set vEmail to ""
			try
				set vEmail to email address of vA
			end try
			if vEmail is vWanted then return contents of vA
		end repeat
	end tell
	error "OUTLOOK_MCP:ACCOUNT_NOT_FOUND" number 1001
end findAccount

on sameAccount(vX, vMe)
	tell application "Microsoft Outlook"
		try
			if (class of vX) is not (vCls of vMe) then return false
			if (id of vX) is not (vAid of vMe) then return false
			if (email address of vX) is not (vAem of vMe) then return false
			return true
		end try
	end tell
	return false
end sameAccount

on mailboxRoot(vAcct)
	tell application "Microsoft Outlook"
		try
			set vR to container of (inbox of vAcct)
			if (class of vR) is mail folder then return id of vR
		end try
	end tell
	return missing value
end mailboxRoot

on inMailbox(vF, vMe)
	tell application "Microsoft Outlook"
		try
			set vRoot to vRoot of vMe
			if vRoot is missing value then return false
			set vS to vMemo of vMe
			set vC to vF
			set vChain to {}
			repeat 64 times
				set vCid to id of vC
				if vCid is vRoot or vCid is in vS's vOkIds then
					repeat with vP in vChain
						set end of vS's vOkIds to (contents of vP)
					end repeat
					return true
				end if
				set end of vChain to vCid
				set vC to container of vC
				if (class of vC) is not mail folder then return false
			end repeat
		end try
	end tell
	return false
end inMailbox

on checkFolder(vFid, vMe)
	tell application "Microsoft Outlook"
		set vOk to false
		try
			set vF to mail folder id vFid
			set vOk to my sameAccount(account of vF, vMe) and my inMailbox(vF, vMe)
		end try
		if not vOk then error "OUTLOOK_MCP:FOLDER_NOT_FOUND" number 1002
		return vF
	end tell
end checkFolder

on checkMessage(vMid, vMe)
	tell application "Microsoft Outlook"
		set vOk to false
		try
			set vM to message id vMid
			set vOk to my sameAccount(account of vM, vMe) and my inMailbox(folder of vM, vMe)
		end try
		if not vOk then error "OUTLOOK_MCP:MESSAGE_NOT_FOUND" number 1003
		return vM
	end tell
end checkMessage

on isProtected(vM)
	tell application "Microsoft Outlook"
		set vP to false
		try
			if is rights protected of vM then set vP to true
		end try
		try
			if smime encrypted of vM then set vP to true
		end try
		return vP
	end tell
end isProtected

on epoch2001()
	set vE to current date
	set day of vE to 1
	set year of vE to 2001
	set month of vE to 1
	set day of vE to 1
	set time of vE to 0
	return vE
end epoch2001

on toSeconds(vDates, vE)
	script vBox
		property vIn : vDates
		property vRes : {}
	end script
	repeat with vI from 1 to (count of vBox's vIn)
		set vD to item vI of vBox's vIn
		if class of vD is date then
			set end of vBox's vRes to (vD - vE)
		else
			set end of vBox's vRes to missing value
		end if
	end repeat
	return vBox's vRes
end toSeconds

on oneSecond(vD, vE)
	if class of vD is date then return (vD - vE)
	return missing value
end oneSecond

on senderParts(vSenders)
	script vBox
		property vIn : vSenders
		property vNames : {}
		property vAddrs : {}
	end script
	using terms from application "Microsoft Outlook"
		repeat with vI from 1 to (count of vBox's vIn)
			set vS to item vI of vBox's vIn
			set vN to ""
			set vA to ""
			try
				set vN to name of vS
			end try
			try
				set vA to address of vS
			end try
			if vN is missing value then set vN to ""
			if vA is missing value then set vA to ""
			set end of vBox's vNames to vN
			set end of vBox's vAddrs to vA
		end repeat
	end using terms from
	return {vBox's vNames, vBox's vAddrs}
end senderParts

on countTrue(vFlags)
	script vBox
		property vIn : vFlags
	end script
	set vN to 0
	repeat with vI from 1 to (count of vBox's vIn)
		if item vI of vBox's vIn is true then set vN to vN + 1
	end repeat
	return vN
end countTrue

on splitIds(vText)
	set AppleScript's text item delimiters to ","
	set vParts to text items of vText
	set AppleScript's text item delimiters to ""
	set vRes to {}
	repeat with vP in vParts
		if (contents of vP) is not "" then set end of vRes to ((contents of vP) as integer)
	end repeat
	return vRes
end splitIds

on recipientList(vRecips)
	set vSP to my senderParts(vRecips)
	return {vNames:item 1 of vSP, vAddrs:item 2 of vSP}
end recipientList

on messageDetail(vM, vE, vWantHtml, vWantHeaders)
	tell application "Microsoft Outlook"
		with timeout of 300 seconds
			set vId to id of vM
			set vPartial to is partially downloaded of vM
			set vFolderId to missing value
			try
				set vFolderId to id of (folder of vM)
			end try
			set vSubject to subject of vM
			set vSP to my senderParts({sender of vM})
			set vSent to missing value
			try
				set vSent to my oneSecond(time sent of vM, vE)
			end try
			set vReceived to missing value
			try
				set vReceived to my oneSecond(time received of vM, vE)
			end try
			set vIsRead to is read of vM
			set vPriority to ""
			try
				set vPriority to (priority of vM) as string
			end try
			set vFlag to ""
			try
				set vFlag to (todo flag of vM) as string
			end try
			set vCats to {}
			try
				repeat with vC in (categories of vM)
					set end of vCats to (name of vC)
				end repeat
			end try
			set vTo to my recipientList(email address of to recipients of vM)
			set vCc to my recipientList(email address of cc recipients of vM)
			set vBcc to my recipientList(email address of bcc recipients of vM)
			set vHasHtml to false
			try
				set vHasHtml to has html of vM
			end try
			set vRights to false
			try
				set vRights to is rights protected of vM
			end try
			set vEncrypted to false
			try
				set vEncrypted to smime encrypted of vM
			end try
			set vText to missing value
			set vHtml to missing value
			set vHeaders to missing value
			set vAttNames to {}
			set vAttTypes to {}
			set vAttSizes to {}
			if not vPartial and not vRights and not vEncrypted then
				set vText to plain text content of vM
				if vWantHtml or vText is missing value or vText is "" then
					if vHasHtml then set vHtml to content of vM
				end if
				if vWantHeaders then set vHeaders to headers of vM
				set vAttNames to name of attachments of vM
				set vAttTypes to content type of attachments of vM
				set vAttSizes to file size of attachments of vM
			end if
		end timeout
	end tell
	return {vId:vId, vPartial:vPartial, vFolderId:vFolderId, vSubject:vSubject, vFromName:item 1 of item 1 of vSP, vFromAddr:item 1 of item 2 of vSP, vSent:vSent, vReceived:vReceived, vIsRead:vIsRead, vPriority:vPriority, vFlag:vFlag, vCats:vCats, vTo:vTo, vCc:vCc, vBcc:vBcc, vHasHtml:vHasHtml, vRights:vRights, vEncrypted:vEncrypted, vText:vText, vHtml:vHtml, vHeaders:vHeaders, vAttNames:vAttNames, vAttTypes:vAttTypes, vAttSizes:vAttSizes}
end messageDetail
`;

function script(body: string): string {
  return `${RUN_START}${body}${RUN_END}${HANDLERS}`;
}

/** argv: account */
export const ACCOUNT_INFO = script(`
			set vEmail to email address of vAcct
			set vConnected to missing value
			try
				set vConnected to is connected of vAcct
			end try
			set vPartialMode to missing value
			try
				set vPartialMode to receive partial messages of vAcct
			end try
			set vOffline to missing value
			try
				set vOffline to working offline
			end try
			set vIsDefault to false
			try
				set vIsDefault to ((email address of default account) is vEmail)
			end try
			return {vEmail:vEmail, vConnected:vConnected, vPartialMode:vPartialMode, vOffline:vOffline, vIsDefault:vIsDefault}
`);

/**
 * argv: account, level ("0" structure, "1" plus counts, "2" plus the newest message)
 * Returns only the configured account's own mailbox folders (the root and everything below it),
 * with parent ids and well-known folder ids.
 */
export const FOLDERS = script(`
			-- item 2: "0" structure only, "1" plus message counts, "2" plus the newest message's id and date
			set vLevel to (item 2 of argv) as integer
			set vWantCounts to vLevel > 0
			set vWantHeads to vLevel > 1
			set vE to my epoch2001()
			set vIds to id of every mail folder
			set vNames to name of every mail folder
			set vUnread to unread count of every mail folder
			set vParents to {}
			try
				set vParents to id of container of every mail folder
			end try
			set vEmails to {}
			set vAccIds to {}
			set vAccCls to {}
			try
				set vEmails to email address of account of every mail folder
				set vAccIds to id of account of every mail folder
				set vAccCls to class of account of every mail folder
			end try
			script vBox
				property vAllIds : vIds
				property vAllNames : vNames
				property vAllUnread : vUnread
				property vAllParents : vParents
				property vAllEmails : vEmails
				property vAllAccIds : vAccIds
				property vAllAccCls : vAccCls
				property vKIds : {}
				property vKNames : {}
				property vKUnread : {}
				property vKParents : {}
				property vKCounts : {}
				property vKHeads : {}
				property vKHeadDates : {}
				property vInside : {}
			end script
			set vN to count of vBox's vAllIds
			if (count of vBox's vAllParents) is not vN then
				set vBox's vAllParents to {}
				repeat with vI from 1 to vN
					set vPid to missing value
					try
						set vPid to id of (container of mail folder id (item vI of vBox's vAllIds))
					end try
					set end of vBox's vAllParents to vPid
				end repeat
			end if
			-- Only the mailbox root (the Inbox's parent) and folders below it: shared, delegated and
			-- public folders hang elsewhere and are left out.
			if (vRoot of vMe) is not missing value then
				set end of vBox's vInside to (vRoot of vMe)
				repeat 64 times
					set vGrew to false
					repeat with vI from 1 to vN
						set vFid to item vI of vBox's vAllIds
						if vFid is not in vBox's vInside and (item vI of vBox's vAllParents) is in vBox's vInside then
							set end of vBox's vInside to vFid
							set vGrew to true
						end if
					end repeat
					if not vGrew then exit repeat
				end repeat
			end if
			set vBulkAcct to (count of vBox's vAllEmails) = vN and (count of vBox's vAllAccIds) = vN and (count of vBox's vAllAccCls) = vN
			repeat with vI from 1 to vN
				set vFid to item vI of vBox's vAllIds
				set vMine to false
				if vFid is in vBox's vInside then
					if vBulkAcct then
						try
							set vMine to (item vI of vBox's vAllAccCls) is (vCls of vMe) and (item vI of vBox's vAllAccIds) is (vAid of vMe) and (item vI of vBox's vAllEmails) is (vAem of vMe)
						end try
					else
						try
							set vMine to my sameAccount(account of mail folder id vFid, vMe)
						end try
					end if
				end if
				if vMine then
					set vPid to item vI of vBox's vAllParents
					set end of vBox's vKIds to vFid
					set end of vBox's vKNames to item vI of vBox's vAllNames
					set end of vBox's vKUnread to item vI of vBox's vAllUnread
					set end of vBox's vKParents to vPid
					if vWantCounts then
						set vFo to mail folder id vFid
						set vC to count of messages of vFo
						set end of vBox's vKCounts to vC
						set vH to missing value
						set vHd to missing value
						if vWantHeads and vC > 0 then
							try
								set vM to message 1 of vFo
								set vH to id of vM
								set vHd to my oneSecond(time received of vM, vE)
							end try
						end if
						set end of vBox's vKHeads to vH
						set end of vBox's vKHeadDates to vHd
					end if
				end if
			end repeat
			set vRoles to {}
			repeat with vRole in {"inbox", "sent", "drafts", "deleted", "junk", "outbox"}
				set vRid to missing value
				try
					if (contents of vRole) is "inbox" then set vRid to id of (inbox of vAcct)
					if (contents of vRole) is "sent" then set vRid to id of (sent items of vAcct)
					if (contents of vRole) is "drafts" then set vRid to id of (drafts of vAcct)
					if (contents of vRole) is "deleted" then set vRid to id of (deleted items of vAcct)
					if (contents of vRole) is "junk" then set vRid to id of (junk mail of vAcct)
					if (contents of vRole) is "outbox" then set vRid to id of (outbox of vAcct)
				end try
				set end of vRoles to vRid
			end repeat
			return {vIds:vBox's vKIds, vNames:vBox's vKNames, vUnread:vBox's vKUnread, vParents:vBox's vKParents, vCounts:vBox's vKCounts, vHeads:vBox's vKHeads, vHeadDates:vBox's vKHeadDates, vRoles:vRoles}
`);

/**
 * argv: account, folderId, start, end (1-based, inclusive), full ("1" = include subject + sender)
 * Messages come back newest first. Lists are re-read until the id list is stable, so fields can't
 * be misaligned by mail arriving mid-read.
 */
export const LIST_RANGE = script(`
			set vF to my checkFolder((item 2 of argv) as integer, vMe)
			set vStart to (item 3 of argv) as integer
			set vEnd to (item 4 of argv) as integer
			set vFull to (item 5 of argv) is "1"
			set vTotal to count of messages of vF
			set vUnread to unread count of vF
			if vStart > vTotal or vEnd < vStart then return {vTotal:vTotal, vUnread:vUnread, vStable:true, vIds:{}, vSubjects:{}, vNames:{}, vAddrs:{}, vDates:{}, vRead:{}, vPartial:{}}
			if vEnd > vTotal then set vEnd to vTotal
			set vE to my epoch2001()
			set vStable to false
			set vSubjects to {}
			set vSenders to {}
			repeat with vTry from 1 to 3
				set vIds to id of messages vStart thru vEnd of vF
				if vFull then
					set vSubjects to subject of messages vStart thru vEnd of vF
					set vSenders to sender of messages vStart thru vEnd of vF
				end if
				set vDates to time received of messages vStart thru vEnd of vF
				set vRead to is read of messages vStart thru vEnd of vF
				set vPartial to is partially downloaded of messages vStart thru vEnd of vF
				set vIdsAfter to id of messages vStart thru vEnd of vF
				if vIdsAfter = vIds then
					set vStable to true
					exit repeat
				end if
			end repeat
			set vSP to my senderParts(vSenders)
			return {vTotal:vTotal, vUnread:vUnread, vStable:vStable, vIds:vIds, vSubjects:vSubjects, vNames:item 1 of vSP, vAddrs:item 2 of vSP, vDates:my toSeconds(vDates, vE), vRead:vRead, vPartial:vPartial}
`);

/**
 * argv: account, then one "folderId,start,end" per folder (1-based, inclusive)
 * Message ids only, newest first, to check a search index against its folder. Several folders go in
 * one call. A folder that fails the checks or can't be read comes back with vOk false; vStable is
 * false when the message count changed during the read.
 */
export const LIST_IDS = script(`
			set vOut to {}
			repeat with vI from 2 to (count of argv)
				set vReq to my splitIds(item vI of argv)
				set vRec to {vFid:(item 1 of vReq), vOk:false, vTotal:0, vStable:false, vIds:{}}
				try
					set vF to my checkFolder(item 1 of vReq, vMe)
					set vStart to item 2 of vReq
					set vEnd to item 3 of vReq
					set vTotal to count of messages of vF
					if vEnd > vTotal then set vEnd to vTotal
					set vIds to {}
					if vStart <= vEnd then set vIds to id of messages vStart thru vEnd of vF
					set vStable to (count of messages of vF) = vTotal
					set vRec to {vFid:(item 1 of vReq), vOk:true, vTotal:vTotal, vStable:vStable, vIds:vIds}
				end try
				set end of vOut to vRec
			end repeat
			return vOut
`);

/** argv: account, folderId — how many messages Outlook holds and how many are not fully downloaded. */
export const DOWNLOAD_COUNT = script(`
			set vF to my checkFolder((item 2 of argv) as integer, vMe)
			set vFlags to is partially downloaded of every message of vF
			return {vTotal:(count of vFlags), vNotDownloaded:my countTrue(vFlags)}
`);

/**
 * argv: account, comma-separated message ids, withPreview ("1"/"0")
 * Attachment counts (and optional 200-character previews) for a page of messages. Messages that
 * are not fully downloaded are reported as such and not opened further.
 */
export const PAGE_EXTRAS = script(`
			set vWantPreview to (item 3 of argv) is "1"
			set vOut to {}
			repeat with vMid in my splitIds(item 2 of argv)
				set vRec to {vId:(contents of vMid), vOk:false, vPartial:missing value, vProtected:missing value, vAttachments:missing value, vPreview:missing value}
				try
					set vM to my checkMessage(contents of vMid, vMe)
					set vPartial to is partially downloaded of vM
					set vProt to my isProtected(vM)
					set vAttCount to missing value
					set vPreview to missing value
					if not vPartial and not vProt then
						set vAttCount to count of attachments of vM
						if vWantPreview then
							set vText to plain text content of vM
							if vText is not missing value then
								if (count of vText) > 200 then
									set vPreview to text 1 thru 200 of vText
								else
									set vPreview to vText
								end if
							end if
						end if
					end if
					set vRec to {vId:(contents of vMid), vOk:true, vPartial:vPartial, vProtected:vProt, vAttachments:vAttCount, vPreview:vPreview}
				end try
				set end of vOut to vRec
			end repeat
			return vOut
`);

/** argv: account, messageId, wantHtml ("1"/"0"), wantHeaders ("1"/"0") */
export const GET_MESSAGE = script(`
			set vM to my checkMessage((item 2 of argv) as integer, vMe)
			return my messageDetail(vM, my epoch2001(), (item 3 of argv) is "1", (item 4 of argv) is "1")
`);

/**
 * argv: account, messageId, directory
 * Saves attachment N to "<directory>/N". The directory must already exist; TypeScript chose it and
 * renames the files afterwards, so attachment names never become part of a path here.
 */
export const SAVE_ATTACHMENTS = script(`
			set vM to my checkMessage((item 2 of argv) as integer, vMe)
			if is partially downloaded of vM then error "OUTLOOK_MCP:NOT_DOWNLOADED" number 1004
			if my isProtected(vM) then error "OUTLOOK_MCP:PROTECTED" number 1005
			set vDir to item 3 of argv
			set vAtts to attachments of vM
			set vNames to {}
			set vTypes to {}
			set vSizes to {}
			set vSaved to {}
			repeat with vI from 1 to (count of vAtts)
				set vAtt to item vI of vAtts
				set vAttName to ""
				try
					set vAttName to name of vAtt
				end try
				set end of vNames to vAttName
				set vAttType to ""
				try
					set vAttType to content type of vAtt
				end try
				set end of vTypes to vAttType
				set vAttSize to missing value
				try
					set vAttSize to file size of vAtt
				end try
				set end of vSizes to vAttSize
				set vPath to vDir & "/" & vI
				set vOk to false
				try
					save vAtt in (POSIX file vPath)
					set vOk to true
				end try
				set end of vSaved to vOk
			end repeat
			return {vNames:vNames, vTypes:vTypes, vSizes:vSizes, vSaved:vSaved}
`);

/**
 * argv: account, exportDir, comma-separated message ids, wantEml ("1"/"0"), wantAttachments ("1"/"0")
 * For each message: re-checks it is fully downloaded, reads its details, saves "<dir>/eml/<id>.eml"
 * and attachments to "<dir>/attachments/<id>/<n>". TypeScript creates those directories first.
 */
export const EXPORT_BATCH = script(`
			set vDir to item 2 of argv
			set vWantEml to (item 4 of argv) is "1"
			set vWantAtts to (item 5 of argv) is "1"
			set vE to my epoch2001()
			set vOut to {}
			repeat with vMid in my splitIds(item 3 of argv)
				set vRec to {vId:(contents of vMid), vStatus:"error", vError:"not found"}
				try
					set vM to my checkMessage(contents of vMid, vMe)
					if is partially downloaded of vM then
						set vRec to {vId:(contents of vMid), vStatus:"not_downloaded", vError:missing value}
					else if my isProtected(vM) then
						set vRec to {vId:(contents of vMid), vStatus:"protected", vError:missing value, vDetail:my messageDetail(vM, vE, false, false)}
					else
						set vDetail to my messageDetail(vM, vE, false, false)
						set vEmlOk to missing value
						if vWantEml then
							set vEmlOk to false
							try
								set vEmlPath to vDir & "/eml/" & (contents of vMid) & ".eml"
								save vM in (POSIX file vEmlPath)
								set vEmlOk to true
							end try
						end if
						set vSaved to {}
						if vWantAtts then
							set vAtts to attachments of vM
							repeat with vI from 1 to (count of vAtts)
								set vAtt to item vI of vAtts
								set vOk to false
								try
									set vPath to vDir & "/attachments/" & (contents of vMid) & "/" & vI
									save vAtt in (POSIX file vPath)
									set vOk to true
								end try
								set end of vSaved to vOk
							end repeat
						end if
						set vRec to {vId:(contents of vMid), vStatus:"ok", vError:missing value, vDetail:vDetail, vEmlOk:vEmlOk, vAttSaved:vSaved}
					end if
				on error vMsg
					set vRec to {vId:(contents of vMid), vStatus:"error", vError:vMsg}
				end try
				set end of vOut to vRec
			end repeat
			return vOut
`);

/** Every script, for tests and the startup self-check. */
export const ALL_SCRIPTS: Readonly<Record<string, string>> = {
  ACCOUNT_INFO,
  FOLDERS,
  LIST_RANGE,
  LIST_IDS,
  DOWNLOAD_COUNT,
  PAGE_EXTRAS,
  GET_MESSAGE,
  SAVE_ATTACHMENTS,
  EXPORT_BATCH,
};
