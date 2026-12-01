local _, ns = ...
local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox
local L = mod.L
local S = ns.state
local inboxCache = ns.inboxCache
local markTable = ns.markTable
local inboxCacheBuild = ns.inboxCacheBuild
local _matchesFilter = ns.matchesFilter

local fmt = string.format
local hasCommandPending = C_Mail and C_Mail.IsCommandPending
local issecretvalue = issecretvalue or function() return false end
local GetItemInfo = (C_Item and C_Item.GetItemInfo) or GetItemInfo
local GetContainerNumFreeSlots = (C_Container and C_Container.GetContainerNumFreeSlots) or GetContainerNumFreeSlots
local GetContainerNumSlots = (C_Container and C_Container.GetContainerNumSlots) or GetContainerNumSlots
local GetContainerItemID = (C_Container and C_Container.GetContainerItemID) or GetContainerItemID
local NUM_BAG_SLOTS = NUM_BAG_SLOTS or 4

local ibAttachIndex, cleanPass, cashOnly, markOnly

--[[----------------------------------------------------------------------------
Bag space
------------------------------------------------------------------------------]]
-- Free slots in general-purpose bags (backpack + equipped bags; profession
-- and reagent bags are not counted, so this errs on the safe side).
local function freeBagSlots()
    local free = 0
    for bag = 0, NUM_BAG_SLOTS do
        local n, family = GetContainerNumFreeSlots(bag)
        if n and (family == nil or family == 0) then
            free = free + n
        end
    end
    return free
end

local function containerStackCount(bag, slot)
    if C_Container and C_Container.GetContainerItemInfo then
        local info = C_Container.GetContainerItemInfo(bag, slot)
        return info and info.stackCount
    end
    return select(2, GetContainerItemInfo(bag, slot))
end

-- True if count of itemID can be merged into a partial stack already in the bags.
local function stackFitsInBags(itemID, count)
    if not itemID or not count then return false end
    local maxStack = select(8, GetItemInfo(itemID))
    if not maxStack or maxStack <= 1 then return false end
    for bag = 0, NUM_BAG_SLOTS do
        for slot = 1, GetContainerNumSlots(bag) or 0 do
            if GetContainerItemID(bag, slot) == itemID then
                local cnt = containerStackCount(bag, slot)
                if cnt and not issecretvalue(cnt) and cnt + count <= maxStack then
                    return true
                end
            end
        end
    end
    return false
end

local stoppedForReserve
-- Free slots we expect after the takes issued this run. Bag contents can lag
-- behind the mail server, so checks use min(actual, expected) to never
-- overshoot the reserve. Only shrinks during a run; reset on a fresh run.
local expectedFree

local function effectiveFreeSlots()
    local free = freeBagSlots()
    if expectedFree and expectedFree < free then
        free = expectedFree
    end
    return free
end

-- markedSlots is resolved from markTable before taking, so the take loop
-- doesn't need to reconstruct bmid keys (which drift due to daysLeft changing).
local markedSlots = {}

local function takeAll(cash, mark)
    -- Ace3 timers only allow one arg so support that hack
    if type(cash) == "table" then
        -- continuation pass scheduled by TakeNextItemFromMailbox
        mark = cash.markOnly
        cash = cash.cashOnly
    else
        -- fresh run started by the user: re-check bag space from scratch
        S.invFull = false
        stoppedForReserve = nil
        expectedFree = nil
    end

    cashOnly = cash
    markOnly = mark

    -- Resolve marked items to (index, attachment) pairs using the current
    -- cache BEFORE rebuilding, so we don't depend on bmid key stability.
    wipe(markedSlots)
    if mark then
        for _, entry in ipairs(inboxCache) do
            if markTable[entry.bmid] then
                markedSlots[entry.index * 1000 + (entry.attachment or 0)] = true
            end
        end
    end

    S.ibIndex = GetInboxNumItems()
    ibAttachIndex = 0
    S.takeAllInProgress = true
    inboxCacheBuild()
    mod:TakeNextItemFromMailbox()
end

ns.takeAll = takeAll

-- Take next inbox item or money skip past CoD items and letters.
local prevSubject = ''

local POLL_INTERVAL = 0.05    -- 50ms between polls
local FALLBACK_DELAY = 0.15  -- fixed delay when C_Mail.IsCommandPending unavailable
local POLL_TIMEOUT = 5.0     -- safety timeout to avoid getting stuck

local pollStartTime = 0

function mod:PollAndTakeNext()
    if not S.takeAllInProgress then return end
    if hasCommandPending and C_Mail.IsCommandPending() then
        if (GetTime() - pollStartTime) < POLL_TIMEOUT then
            self:SmartScheduleTimer('BMI_TakeNextItem', true, "PollAndTakeNext", POLL_INTERVAL)
            return
        end
        -- Timed out waiting for server, proceed anyway
    end
    self:TakeNextItemFromMailbox()
end

function mod:ScheduleNextMailAction()
    pollStartTime = GetTime()
    if hasCommandPending then
        self:SmartScheduleTimer('BMI_TakeNextItem', true, "PollAndTakeNext", POLL_INTERVAL)
    else
        self:SmartScheduleTimer('BMI_TakeNextItem', true, "TakeNextItemFromMailbox", FALLBACK_DELAY)
    end
end

function mod:TakeNextItemFromMailbox()
    ns.updateSpinner()
    if not S.takeAllInProgress then
        return
    end

    local numMails = GetInboxNumItems()
    cashOnly = cashOnly or (S.invFull and not mod.db.char.takeStackable)

    if S.ibIndex <= 0 then
        if cleanPass or numMails <= 0 then
            S.takeAllInProgress = false
            S.invFull = false
            if stoppedForReserve then
                stoppedForReserve = nil
                self:Print(fmt(L["Stopped taking items to keep %d bag slot(s) free."], mod.db.char.reserveSlots))
            end
            return self:RefreshInboxGUI()
        else
            S.ibIndex = numMails
            ibAttachIndex = 0
            cleanPass = true
            return self:SmartScheduleTimer('BMI_takeAll', true, takeAll, .1, { cashOnly = cashOnly, markOnly = markOnly })
        end
    end

    local curIndex, curAttachIndex = S.ibIndex, ibAttachIndex
    local sender, subject, money, cod, daysLeft, item, _, _, text, _, isGM = select(3, GetInboxHeaderInfo(curIndex))

    if subject then
        prevSubject = subject
    else
        subject = prevSubject
    end

    if curAttachIndex == ATTACHMENTS_MAX_RECEIVE then
        S.ibIndex = S.ibIndex - 1
        ibAttachIndex = 0
    else
        ibAttachIndex = ibAttachIndex + 1
    end

    -- Fast path: loot entire mail at once when no filtering is needed and
    -- every attachment fits while still leaving the reserved bag slots free.
    local reserve = mod.db.char.reserveSlots or 0
    local fitsWholeMail, freeAfterLoot = true, nil
    if curAttachIndex == 0 and item then
        local numAttachments = 0
        for j = 1, ATTACHMENTS_MAX_RECEIVE do
            if GetInboxItem(curIndex, j) then numAttachments = numAttachments + 1 end
        end
        freeAfterLoot = effectiveFreeSlots() - numAttachments
        fitsWholeMail = freeAfterLoot >= reserve
    end
    if curAttachIndex == 0 and not cashOnly and not markOnly
            and (not S.filterText or S.filterText == "")
            and cod == 0 and not S.invFull and fitsWholeMail
            and (money > 0 or item)
            and not string.find(subject, "Sale Pending") then
        if item then
            AutoLootMailItem(curIndex)
            expectedFree = freeAfterLoot
        end
        if money > 0 then
            TakeInboxMoney(curIndex)
        end
        S.ibIndex = curIndex - 1
        ibAttachIndex = 0
        cleanPass = false
        self:SmartScheduleTimer('BMI_RefreshInboxGUI', false, "RefreshInboxGUI", 2.0)
        self:ScheduleNextMailAction()
        S.fetchCount = S.fetchCount + 1
        return
    end

    local itemName, itemID, _, itemCount = GetInboxItem(curIndex, curAttachIndex)
    local slotKey = curIndex * 1000 + curAttachIndex

    if (sender == "The Postmaster" or sender == "Thaumaturge Vashreen") and not itemName and money == 0 and not item then
        DeleteInboxItem(curIndex)
        self:ScheduleNextMailAction()
        return
    end

    if curAttachIndex > 0 and not itemName or markOnly and not markedSlots[slotKey] or itemName and not _matchesFilter(itemName)
    then
        return self:TakeNextItemFromMailbox()
    end
    local actionTaken
    if not string.find(subject, "Sale Pending") then
        if curAttachIndex == 0 and money > 0 then
            local _, itemName = GetInboxInvoiceInfo(curIndex)
            local title = itemName and ITEM_SOLD_COLON..' '..itemName or L["Cash"]
            if _matchesFilter(title) then
                cleanPass = false
                actionTaken = true
                TakeInboxMoney(curIndex)
            end
        elseif not cashOnly and cod == 0 then
            -- Treat the bags as full once only the reserved slots are left
            local free = effectiveFreeSlots()
            if not S.invFull and free <= reserve then
                S.invFull = true
                stoppedForReserve = reserve > 0
            end
            cleanPass = S.invFull -- this ensures we'll die properly after a full mailbox iteration
            local inboxitem = GetInboxItemLink(curIndex,curAttachIndex)
            if inboxitem and
                    (not S.invFull or -- inventory not full
                            (mod.db.char.takeStackable and -- or keep taking items that merge into an existing stack
                                    stackFitsInBags(itemID, itemCount))) then
                TakeInboxItem(curIndex, curAttachIndex)
                if not S.invFull then
                    -- may merge into an existing stack, but assume it needs a slot
                    expectedFree = free - 1
                end
                markedSlots[slotKey] = nil
                actionTaken = true
            end
        end
    end

    if actionTaken then
        -- Since we did something, we'll add a delay to prevent erroring out
        self:SmartScheduleTimer('BMI_RefreshInboxGUI', false, "RefreshInboxGUI", 2.0)
        self:ScheduleNextMailAction()
        S.fetchCount = S.fetchCount + 1
    else
        -- We didn't take any items so let's move on
        self:TakeNextItemFromMailbox()
    end
end
