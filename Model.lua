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
    local sf = sortFields[BulkMailInbox.db.char.sortField]
    if itemA and itemB then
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
        if mod.db.char.sortReversed then
            if a > b then return true end
        else
            if a < b then return true end
        end
    end
end

-- These are the patterns that indicate that the item was received from the AH
-- In that case the items are not returnable
local AHReceivedPatterns = {
    (gsub(AUCTION_REMOVED_MAIL_SUBJECT, "%%s", ".*")),
    (gsub(AUCTION_EXPIRED_MAIL_SUBJECT, "%%s", ".*")),
    (gsub(AUCTION_WON_MAIL_SUBJECT, "%%s", ".*"))
}

local function _isAHSentMail(subject)
    if subject then
        for key,pattern in ipairs(AHReceivedPatterns) do
            if subject:find(pattern) ~= nil then
                return true
            end
        end
    end
end

local function _matchesFilter(text)
    if not S.filterText or S.filterText:len() == 0 then
        return true
    end
    return text:lower():find(S.filterText, 1, true) ~= nil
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

local function inboxCacheBuild()
    local start = GetTime()
    -- Entries are not recycled: the modern UI and queued actions may still hold
    -- references to the previous ones (they resolve by signature).
    wipe(inboxCache)
    S.inboxCash, S.numInboxItems = 0, 0
    local shown, total = GetInboxNumItems()
    S.numMailsShown, S.numMailsTotal = shown or 0, total or shown or 0
    for i = 1, GetInboxNumItems() do
        local _, _, sender, subject, money, cod, daysLeft, numItems, _, wasReturned, _, canReply, isGM = GetInboxHeaderInfo(i)
        local mailSig = mailSignature(i)
        local canReturnMail = not wasReturned
        if isGM or not canReply or _isAHSentMail(subject) then
            canReturnMail = false
        end
        if money > 0 then
            local _, itemName = GetInboxInvoiceInfo(i)
            local title = itemName and ITEM_SOLD_COLON..' '..itemName or L["Cash"]
            if _matchesFilter(title) then
                -- Contributed by Scott Centoni
                table.insert(inboxCache, newHash(
                        'index', i, 'sender', sender, 'bmid', daysLeft..subject..0, 'returnable', canReturnMail, 'cod', cod,
                        'daysLeft', daysLeft, 'itemLink', title, 'money', money, 'texture', "Interface\\Icons\\INV_Misc_Coin_01",
                        'subject', subject, 'isInvoice', itemName and true or nil, 'wasReturned', wasReturned and true or nil,
                        'sig', itemSignature(i, 0), 'mailSig', mailSig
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
                if itemName and _matchesFilter(itemName) then
                    table.insert(inboxCache, newHash(
                            'index', i, 'attachment', j, 'sender', sender, 'bmid', daysLeft..subject..j, 'returnable', canReturnItem, 'cod', cod,
                            'daysLeft', daysLeft, 'itemLink', GetInboxItemLink(i,j), 'qty', itemCount, 'texture', itemTexture,
                            'subject', subject, 'itemID', itemID, 'maxStack', _maxStack(itemID), 'classID', _classID(itemID),
                            'wasReturned', wasReturned and true or nil,
                            'sig', itemSignature(i, j), 'mailSig', mailSig
                    ))
                    S.numInboxItems = S.numInboxItems + 1
                end
            end
        end
    end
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

-- Returns the list of groups for the given view ("item" or "mail").
-- The returned tables are reused on the next call.
local function buildGroups(view)
    wipe(groups)
    wipe(groupByKey)
    wipe(_groupMails)
    for _, entry in ipairs(inboxCache) do
        local key
        if view == "mail" then
            key = entry.index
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
        table.sort(g.children, view == "mail" and _byAttachment or _byExpiry)
    end
    if view == "mail" then
        table.sort(groups, function(a, b) return a.index < b.index end)
    else
        table.sort(groups, function(a, b)
            if a.isMoney ~= b.isMoney then return a.isMoney and true or false end
            return tostring(a.label or "") < tostring(b.label or "")
        end)
    end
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
ns.buildGroups = buildGroups
ns.mailSignature = mailSignature
ns.itemSignature = itemSignature
ns.resolve = resolve
