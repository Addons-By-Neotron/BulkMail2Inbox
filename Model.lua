local _, ns = ...
local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox
local L = mod.L
local S = ns.state
local inboxCache = ns.inboxCache

local issecretvalue = issecretvalue or function() return false end
local GetItemInfoInstant = (C_Item and C_Item.GetItemInfoInstant) or GetItemInfoInstant
local GetItemInfo = (C_Item and C_Item.GetItemInfo) or GetItemInfo

local sortFields = { 'itemLink', 'qty', 'returnable', 'sender', 'daysLeft', 'index' }

--[[----------------------------------------------------------------------------
Table Handling
------------------------------------------------------------------------------]]
local newHash, del
do
    local list = setmetatable({}, {__mode='k'})
    function newHash(...)
        local t = next(list)
        if t then
            list[t] = nil
        else
            t = {}
        end
        for i = 1, select('#', ...), 2 do
            t[select(i, ...)] = select(i+1, ...)
        end
        return t
    end

    function del(t)
        for k in pairs(t) do
            t[k] = nil
        end
        list[t] = true
        return nil
    end
end

--[[----------------------------------------------------------------------------
Local Processing
------------------------------------------------------------------------------]]
-- Build a table with info about all items and money in the Inbox
local _sortNameCache = {}
local function _sortInboxFunc(itemA,itemB)
    if not (itemA and itemB) then return false end
    local sf = sortFields[BulkMailInbox.db.char.sortField] or 'itemLink'
    local a, b = itemA[sf], itemB[sf]
    if sf == 'itemLink' then
        a = a and _sortNameCache[a] or a
        b = b and _sortNameCache[b] or b
    elseif sf == 'qty' then
        a = a or itemA["money"]
        b = b or itemB["money"]
    end
    a = type(a) == "nil" and 0 or type(a) == "boolean" and tostring(a) or a
    b = type(b) == "nil" and 0 or type(b) == "boolean" and tostring(b) or b
    -- A field can be nil on one entry and a string on another (e.g. the link
    -- of an item the client hasn't cached yet): comparing number with string
    -- throws, and that error aborts MAIL_SHOW before the window is shown.
    if type(a) ~= type(b) then a, b = tostring(a), tostring(b) end
    if a ~= b then
        if mod.db.char.sortReversed then return a > b end
        return a < b
    end
    -- tie-break so the order is strict and stable between rebuilds
    local ia, ib = itemA.index or 0, itemB.index or 0
    if ia ~= ib then return ia < ib end
    return (itemA.attachment or 0) < (itemB.attachment or 0)
end

-- These are the patterns that indicate that the item was received from the AH
-- In that case the items are not returnable
local AHReceivedPatterns = {
    (gsub(AUCTION_REMOVED_MAIL_SUBJECT, "%%s", ".*")),
    (gsub(AUCTION_EXPIRED_MAIL_SUBJECT, "%%s", ".*")),
    (gsub(AUCTION_WON_MAIL_SUBJECT, "%%s", ".*"))
}

-- Expired and cancelled auctions: unsold items the AH sends back. Built from
-- Blizzard's localized subject strings, so it works in every locale.
local function _subjectPattern(fmtStr)
    if not fmtStr then return nil end
    local pre, post = fmtStr:match("^(.-)%%s(.*)$")
    if not pre then return nil end
    local function esc(t) return (t:gsub("[%^%$%(%)%%%.%[%]%*%+%-%?]", "%%%0")) end
    return "^" .. esc(pre) .. ".*" .. esc(post) .. "$"
end

local AHReturnPatterns = {}
for _, fmtStr in ipairs({ AUCTION_EXPIRED_MAIL_SUBJECT, AUCTION_REMOVED_MAIL_SUBJECT }) do
    local p = _subjectPattern(fmtStr)
    if p then AHReturnPatterns[#AHReturnPatterns + 1] = p end
end

local function isAuctionReturn(subject)
    if type(subject) ~= "string" or issecretvalue(subject) then return false end
    for _, pattern in ipairs(AHReturnPatterns) do
        if subject:find(pattern) then return true end
    end
    return false
end

local function _isAHSentMail(subject)
    if subject then
        for key,pattern in ipairs(AHReceivedPatterns) do
            if subject:find(pattern) ~= nil then
                return true
            end
        end
    end
end

-- True if the search text is empty or found in any of the given texts
-- (item name, mail subject, sender), so e.g. "expired" finds expired auctions.
local function _matchesFilter(...)
    if not S.filterText or S.filterText:len() == 0 then
        return true
    end
    for i = 1, select("#", ...) do
        local text = select(i, ...)
        if type(text) == "string" and not issecretvalue(text)
                and text:lower():find(S.filterText, 1, true) then
            return true
        end
    end
    return false
end

--[[----------------------------------------------------------------------------
Signatures

Mail indices shift when mails are emptied/deleted, so queued actions store the
(index, attachment) they were made for plus a signature to check (or find) the
target again. daysLeft is left out on purpose: it drifts while the mailbox is
open. Identical mails (BulkMail2 sends many) share a signature, which is fine
for item takes but means whole-mail actions must refuse when ambiguous.
------------------------------------------------------------------------------]]
local function _sigValue(v)
    if v == nil then return "" end
    if issecretvalue(v) then return "?" end
    return tostring(v)
end

local _attachParts = {}
-- Signature of a whole mail: header fields plus every attachment (link x count).
local function mailSignature(index)
    local _, _, sender, subject, money, cod = GetInboxHeaderInfo(index)
    wipe(_attachParts)
    for j = 1, ATTACHMENTS_MAX_RECEIVE do
        local name, _, _, count = GetInboxItem(index, j)
        if name then
            _attachParts[#_attachParts + 1] = (GetInboxItemLink(index, j) or name) .. "x" .. _sigValue(count)
        else
            _attachParts[#_attachParts + 1] = ""
        end
    end
    return table.concat({ _sigValue(sender), _sigValue(subject), _sigValue(money), _sigValue(cod), table.concat(_attachParts, ",") }, "|")
end

-- Signature of a single attachment (attachment 0 = the mail's money).
local function itemSignature(index, attachment)
    local _, _, sender, subject, money = GetInboxHeaderInfo(index)
    if not attachment or attachment == 0 then
        return table.concat({ _sigValue(sender), _sigValue(subject), "money", _sigValue(money) }, "|")
    end
    local name, _, _, count = GetInboxItem(index, attachment)
    if not name then return nil end
    return table.concat({ _sigValue(sender), _sigValue(subject), GetInboxItemLink(index, attachment) or name, _sigValue(count) }, "|")
end

local function _maxStack(itemID)
    if not itemID then return nil end
    return (select(8, GetItemInfo(itemID)))
end

local function _classID(itemID)
    if not itemID or not GetItemInfoInstant then return nil end
    return (select(6, GetItemInfoInstant(itemID)))
end

-- Stable selection keys (bmid). daysLeft counts down between refreshes, so a key built
-- from it drifts and the legacy UI loses its selection. Instead each attachment gets a
-- key that is carried over to the next build when the same signature shows up with
-- (nearly) the same expiry time. Keys whose mail is gone are dropped, with their mark.
local _bmidRecs, _bmidSeq = {}, 0 -- sig -> list of { bmid, expiry }
local BMID_EXPIRY_SLACK = 60 -- seconds

local function _expiryOf(daysLeft, now)
    if type(daysLeft) ~= "number" or issecretvalue(daysLeft) then return nil end
    return now + daysLeft * 86400
end

local function _claimBmid(sig, expiry, claimed)
    sig = sig or "?"
    local recs = _bmidRecs[sig]
    if not recs then
        recs = {}
        _bmidRecs[sig] = recs
    end
    local best, bestDiff
    for _, rec in ipairs(recs) do
        if not claimed[rec] then
            local diff = (rec.expiry and expiry) and math.abs(rec.expiry - expiry) or 0
            if diff <= BMID_EXPIRY_SLACK and (not bestDiff or diff < bestDiff) then
                best, bestDiff = rec, diff
            end
        end
    end
    if not best then
        _bmidSeq = _bmidSeq + 1
        best = { bmid = "bm" .. _bmidSeq }
        recs[#recs + 1] = best
    end
    best.expiry = expiry
    claimed[best] = true
    return best.bmid
end

-- Drop keys (and their marks) for mail no longer in the inbox.
local function _pruneBmids(claimed)
    for sig, recs in pairs(_bmidRecs) do
        for n = #recs, 1, -1 do
            if not claimed[recs[n]] then
                ns.markTable[recs[n].bmid] = nil
                table.remove(recs, n)
            end
        end
        if #recs == 0 then _bmidRecs[sig] = nil end
    end
end

local function inboxCacheBuild()
    local start = GetTime()
    -- Entries are not recycled: the modern UI and queued actions may still hold
    -- references to the previous ones (they resolve by signature).
    wipe(inboxCache)
    S.inboxCash, S.numInboxItems, S.numExpiredMails = 0, 0, 0
    local shown, total = GetInboxNumItems()
    S.numMailsShown, S.numMailsTotal = shown or 0, total or shown or 0
    local now, claimed = time(), {}
    for i = 1, GetInboxNumItems() do
        local _, _, sender, subject, money, cod, daysLeft, numItems, _, wasReturned, _, canReply, isGM = GetInboxHeaderInfo(i)
        local mailSig = mailSignature(i)
        local expiry = _expiryOf(daysLeft, now)
        if numItems and cod == 0 and isAuctionReturn(subject) then
            S.numExpiredMails = S.numExpiredMails + 1
        end
        local canReturnMail = not wasReturned
        if isGM or not canReply or _isAHSentMail(subject) then
            canReturnMail = false
        end
        if money > 0 then
            local sig = itemSignature(i, 0)
            local bmid = _claimBmid(sig, expiry, claimed)
            local _, itemName = GetInboxInvoiceInfo(i)
            local title = itemName and ITEM_SOLD_COLON..' '..itemName or L["Cash"]
            if _matchesFilter(title, subject, sender) then
                -- Contributed by Scott Centoni
                table.insert(inboxCache, newHash(
                        'index', i, 'sender', sender, 'bmid', bmid, 'returnable', canReturnMail, 'cod', cod,
                        'daysLeft', daysLeft, 'itemLink', title, 'money', money, 'texture', "Interface\\Icons\\INV_Misc_Coin_01",
                        'subject', subject, 'isInvoice', itemName and true or nil, 'wasReturned', wasReturned and true or nil,
                        'sig', sig, 'mailSig', mailSig
                ))
                if not issecretvalue(money) then S.inboxCash = S.inboxCash + money end
            end
        end
        if numItems then
            local canReturnItem = not wasReturned
            if isGM or not canReply or _isAHSentMail(subject) then
                canReturnItem = false
            end
            for j=1, ATTACHMENTS_MAX_RECEIVE do
                local itemName, itemID, itemTexture, itemCount = GetInboxItem(i, j)
                local sig = itemName and itemSignature(i, j)
                local bmid = itemName and _claimBmid(sig, expiry, claimed)
                if itemName and _matchesFilter(itemName, subject, sender) then
                    table.insert(inboxCache, newHash(
                            'index', i, 'attachment', j, 'sender', sender, 'bmid', bmid, 'returnable', canReturnItem, 'cod', cod,
                            'daysLeft', daysLeft, 'itemLink', GetInboxItemLink(i,j), 'qty', itemCount, 'texture', itemTexture,
                            'subject', subject, 'itemID', itemID, 'maxStack', _maxStack(itemID), 'classID', _classID(itemID),
                            'wasReturned', wasReturned and true or nil,
                            'sig', sig, 'mailSig', mailSig
                    ))
                    S.numInboxItems = S.numInboxItems + 1
                end
            end
        end
    end
    if (shown or 0) > 0 then _pruneBmids(claimed) end
    wipe(_sortNameCache)
    for _, entry in ipairs(inboxCache) do
        local link = entry.itemLink
        if link and not _sortNameCache[link] then
            _sortNameCache[link] = GetItemInfo(link) or link
        end
    end
    table.sort(inboxCache, _sortInboxFunc)
end

--[[----------------------------------------------------------------------------
Groups (for the modern UI)

Built from inboxCache, so the search filter applies. Each group:
  key, label, texture, itemID, classID, children (cache entries),
  qty (items) or money (gold group), stacks, mails, soonest (min daysLeft),
  hasCOD
"item" view: one group per itemID, plus one "money" group.
"mail" view: one group per mail index.
"sender" view: one group per sender.
"none" view: a single group holding every entry (a flat list).
sortBy: "default", "name", "qty", "expiry" or "sender".
------------------------------------------------------------------------------]]
local groups, groupByKey, _groupMails = {}, {}, {}

local function _newGroup(key, entry)
    local g = {
        key = key, children = {}, qty = 0, money = 0, stacks = 0, mails = 0,
        soonest = entry.daysLeft, hasCOD = false, texture = entry.texture,
    }
    groups[#groups + 1] = g
    groupByKey[key] = g
    _groupMails[g] = {}
    return g
end

local function _addToGroup(g, entry)
    local children = g.children
    children[#children + 1] = entry
    if entry.money then
        if not issecretvalue(entry.money) then g.money = g.money + entry.money end
    else
        g.stacks = g.stacks + 1
        if entry.qty and not issecretvalue(entry.qty) then g.qty = g.qty + entry.qty end
    end
    if not _groupMails[g][entry.index] then
        _groupMails[g][entry.index] = true
        g.mails = g.mails + 1
    end
    if entry.daysLeft and (not g.soonest or entry.daysLeft < g.soonest) then
        g.soonest = entry.daysLeft
    end
    if entry.cod and not issecretvalue(entry.cod) and entry.cod > 0 then
        g.hasCOD = true
    end
end

local function _byExpiry(a, b)
    if a.daysLeft ~= b.daysLeft then return (a.daysLeft or 0) < (b.daysLeft or 0) end
    if a.index ~= b.index then return a.index > b.index end
    return (a.attachment or 0) < (b.attachment or 0)
end

local function _byAttachment(a, b)
    return (a.attachment or 0) < (b.attachment or 0)
end

local function _entryName(e)
    if e.money then return "" end
    local link = e.itemLink
    return tostring(link and _sortNameCache[link] or link or ""):lower()
end

local function _entryAmount(e)
    local v = e.money or e.qty or 0
    return issecretvalue(v) and 0 or v
end

-- comparators for entries in a flat list (ties: soonest expiry, then inbox position)
local _entrySorts = {
    name   = function(a, b) return _entryName(a), _entryName(b), false end,
    qty    = function(a, b) return _entryAmount(a), _entryAmount(b), true end,
    sender = function(a, b) return tostring(a.sender or ""):lower(), tostring(b.sender or ""):lower(), false end,
}

local function _sortEntries(list, sortBy)
    local get = _entrySorts[sortBy]
    table.sort(list, function(a, b)
        if get then
            local x, y, desc = get(a, b)
            if x ~= y then
                if desc then return x > y end
                return x < y
            end
        end
        return _byExpiry(a, b)
    end)
end

local function _groupName(g)
    return tostring(g.label or ""):lower()
end

local function _groupAmount(g)
    return g.isMoney and g.money or g.qty
end

local function _groupSender(g)
    if g.sender then return tostring(g.sender):lower() end
    local first = g.children[1]
    return first and tostring(first.sender or ""):lower() or ""
end

local _groupSorts = {
    name   = function(a, b) return _groupName(a), _groupName(b), false end,
    qty    = function(a, b) return _groupAmount(a), _groupAmount(b), true end,
    expiry = function(a, b) return a.soonest or 0, b.soonest or 0, false end,
    sender = function(a, b) return _groupSender(a), _groupSender(b), false end,
}

-- default order per view: mails in inbox order, everything else by name
local function _defaultGroupOrder(view, a, b)
    if view == "mail" then return a.index < b.index end
    local x, y = _groupName(a), _groupName(b)
    if x ~= y then return x < y end
    return tostring(a.key) < tostring(b.key)
end

-- Returns the list of groups for the given view ("item", "mail", "sender" or
-- "none") in the given order. The returned tables are reused on the next call.
local function buildGroups(view, sortBy)
    wipe(groups)
    wipe(groupByKey)
    wipe(_groupMails)
    for _, entry in ipairs(inboxCache) do
        local key
        if view == "none" then
            key = "all"
        elseif view == "mail" then
            key = entry.index
        elseif view == "sender" then
            key = "s:" .. tostring(entry.sender or "")
        elseif entry.money then
            key = "money"
        else
            key = entry.itemID or entry.itemLink
        end
        local g = groupByKey[key]
        if not g then
            g = _newGroup(key, entry)
            if view == "mail" then
                g.index = entry.index
                g.label = entry.subject
                g.sender = entry.sender
                g.mailSig = entry.mailSig
                g.returnable = entry.returnable
                g.wasReturned = entry.wasReturned
            elseif view == "sender" then
                g.label = entry.sender or ""
                g.sender = entry.sender
                g.isSender = true
            elseif view == "none" then
                g.label = ""
            elseif entry.money then
                g.label = L["Cash"]
                g.isMoney = true
            else
                g.itemID = entry.itemID
                g.classID = entry.classID
                g.maxStack = entry.maxStack
                g.label = entry.itemLink and _sortNameCache[entry.itemLink] or entry.itemLink
                g.link = entry.itemLink
            end
        end
        _addToGroup(g, entry)
    end
    for _, g in ipairs(groups) do
        if view == "mail" then
            table.sort(g.children, _byAttachment)
        elseif view == "none" or view == "sender" then
            _sortEntries(g.children, sortBy)
        else
            table.sort(g.children, _byExpiry)
        end
    end
    local get = _groupSorts[sortBy]
    table.sort(groups, function(a, b)
        -- the gold group stays on top in the item view
        if a.isMoney ~= b.isMoney then return a.isMoney and true or false end
        if get then
            local x, y, desc = get(a, b)
            if x ~= y then
                if desc then return x > y end
                return x < y
            end
        end
        return _defaultGroupOrder(view, a, b)
    end)
    return groups
end

-- Find the current (index, attachment) of an action target.
-- Checks the stored position first, then scans for the signature.
-- whole = true matches on the mail signature (return/delete/loot mail); in that
-- case an ambiguous signature (more than one mail) resolves to nil, unless
-- anyMatch is set (identical mails are interchangeable, e.g. empty ones).
local function resolve(index, attachment, sig, whole, anyMatch)
    if not sig then return nil end
    local num = GetInboxNumItems()
    if whole then
        if index and index <= num and mailSignature(index) == sig then
            return index
        end
        local found
        for i = num, 1, -1 do
            if mailSignature(i) == sig then
                if anyMatch then return i end
                if found then return nil end -- ambiguous
                found = i
            end
        end
        return found
    end
    if index and index <= num and itemSignature(index, attachment) == sig then
        return index, attachment
    end
    -- Identical attachments are interchangeable: take the highest index first so
    -- auto-deleted empty mails only shift mails that were already handled.
    for i = num, 1, -1 do
        if attachment == 0 then
            if itemSignature(i, 0) == sig then return i, 0 end
        else
            for j = 1, ATTACHMENTS_MAX_RECEIVE do
                if itemSignature(i, j) == sig then return i, j end
            end
        end
    end
end

ns.inboxCacheBuild = inboxCacheBuild
ns.matchesFilter = _matchesFilter
ns.isAuctionReturn = isAuctionReturn
ns.buildGroups = buildGroups
ns.mailSignature = mailSignature
ns.itemSignature = itemSignature
ns.resolve = resolve
