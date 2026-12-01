local _, ns = ...
local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox
local L = mod.L
local S = ns.state
local inboxCache = ns.inboxCache

local issecretvalue = issecretvalue or function() return false end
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

local function inboxCacheBuild()
    local start = GetTime()
    for k in ipairs(inboxCache) do inboxCache[k] = del(inboxCache[k]) end
    S.inboxCash, S.numInboxItems = 0, 0
    for i = 1, GetInboxNumItems() do
        local _, _, sender, subject, money, cod, daysLeft, numItems, _, wasReturned, _, canReply, isGM = GetInboxHeaderInfo(i)
        if money > 0 then
            local _, itemName = GetInboxInvoiceInfo(i)
            local title = itemName and ITEM_SOLD_COLON..' '..itemName or L["Cash"]
            if _matchesFilter(title) then
                -- Contributed by Scott Centoni
                table.insert(inboxCache, newHash(
                        'index', i, 'sender', sender, 'bmid', daysLeft..subject..0, 'returnable', not wasReturned, 'cod', cod,
                        'daysLeft', daysLeft, 'itemLink', title, 'money', money, 'texture', "Interface\\Icons\\INV_Misc_Coin_01"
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
                            'daysLeft', daysLeft, 'itemLink', GetInboxItemLink(i,j), 'qty', itemCount, 'texture', itemTexture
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

ns.inboxCacheBuild = inboxCacheBuild
ns.matchesFilter = _matchesFilter
