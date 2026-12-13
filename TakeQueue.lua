local _, ns = ...
local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox
local L = mod.L
local S = ns.state
local inboxCache = ns.inboxCache
local markTable = ns.markTable
local _matchesFilter = ns.matchesFilter

local fmt = string.format
local hasCommandPending = C_Mail and C_Mail.IsCommandPending
local issecretvalue = issecretvalue or function() return false end
local GetItemInfo = (C_Item and C_Item.GetItemInfo) or GetItemInfo
local GetContainerNumFreeSlots = (C_Container and C_Container.GetContainerNumFreeSlots) or GetContainerNumFreeSlots
local GetContainerNumSlots = (C_Container and C_Container.GetContainerNumSlots) or GetContainerNumSlots
local GetContainerItemID = (C_Container and C_Container.GetContainerItemID) or GetContainerItemID
local NUM_BAG_SLOTS = NUM_BAG_SLOTS or 4

-- Debug trace of take runs (kept across reloads):
-- /run BulkMailInbox.db.global.debug = true
local function dbg(...)
    if mod.debug or (mod.db and mod.db.global.debug) then
        mod:Print("|cff7fbfff[take]|r", fmt(...))
    end
end
ns.dbg = dbg
-- Retail/Forever: the reagent bag(s) follow the regular bags. Not defined in
-- classic flavors, where bag NUM_BAG_SLOTS + 1 is a bank bag.
local LAST_BAG = NUM_TOTAL_EQUIPPED_BAG_SLOTS or NUM_BAG_SLOTS


--[[----------------------------------------------------------------------------
Bag space
------------------------------------------------------------------------------]]
-- Free slots in general-purpose bags (backpack + equipped bags; profession
-- and reagent bags are not counted, so this errs on the safe side). The
-- reagent bag reports the general family, so it's left out by bag index.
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

ns.freeBagSlots = freeBagSlots

local function freeReagentBagSlots()
    local free = 0
    for bag = NUM_BAG_SLOTS + 1, LAST_BAG do
        free = free + (GetContainerNumFreeSlots(bag) or 0)
    end
    return free
end

local function isCraftingReagent(itemID)
    return itemID and LAST_BAG > NUM_BAG_SLOTS and select(17, GetItemInfo(itemID)) == true
end

local function containerStackCount(bag, slot)
    if C_Container and C_Container.GetContainerItemInfo then
        local info = C_Container.GetContainerItemInfo(bag, slot)
        return info and info.stackCount
    end
    return select(2, GetContainerItemInfo(bag, slot))
end

-- True if count of itemID can be merged into a partial stack already in the
-- bags (reagent bag included).
local function stackFitsInBags(itemID, count)
    if not itemID or not count then return false end
    local maxStack = select(8, GetItemInfo(itemID))
    if not maxStack or maxStack <= 1 then return false end
    for bag = 0, LAST_BAG do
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
-- overshoot the reserve. Only counts takes that need a new slot, and is
-- dropped again once the bags have caught up (BAG_UPDATE_DELAYED with no mail
-- command in flight), so a wrong guess can't stop a run early.
local expectedFree, expectedReagentFree
-- Amount per item already sent to partial stacks this run and maybe not in
-- the bags yet, so two takes don't both count on the same room in a stack.
local pendingStack = {}

local function effectiveFreeSlots()
    local free = freeBagSlots()
    if expectedFree and expectedFree < free then
        free = expectedFree
    end
    return free
end

local function effectiveReagentFreeSlots()
    local free = freeReagentBagSlots()
    if expectedReagentFree and expectedReagentFree < free then
        free = expectedReagentFree
    end
    return free
end

-- Where a take of count x itemID ends up: "stack" (merges into a partial
-- stack), "reagent" (new slot in the reagent bag) or "bag" (new general slot).
-- extra: amounts (itemID -> count) to add on top, for attachments of one mail.
local function slotNeeded(itemID, count, extra)
    if itemID and count then
        local pending = (pendingStack[itemID] or 0) + (extra and extra[itemID] or 0)
        if stackFitsInBags(itemID, count + pending) then return "stack" end
    end
    if isCraftingReagent(itemID) and effectiveReagentFreeSlots() > 0 then return "reagent" end
    return "bag"
end

-- Book the slot a take uses against the expected free counts.
local function useSlot(where, free, itemID, count)
    if where == "stack" then
        pendingStack[itemID] = (pendingStack[itemID] or 0) + count
    elseif where == "bag" then
        expectedFree = free - 1
    elseif where == "reagent" then
        expectedReagentFree = effectiveReagentFreeSlots() - 1
    end
end

function mod:BAG_UPDATE_DELAYED()
    if hasCommandPending and C_Mail.IsCommandPending() then return end
    if expectedFree or expectedReagentFree then
        dbg("bags updated: free %d (expected %s)", freeBagSlots(), tostring(expectedFree))
    end
    expectedFree = nil
    expectedReagentFree = nil
    wipe(pendingStack)
end

--[[----------------------------------------------------------------------------
Take queue

A run is a queue of actions, executed one mail command at a time, highest mail
index first: emptied mails get auto-deleted and that only shifts mails that
were already handled. Each action stores the (index, attachment) it was made
for plus a signature; it is resolved again right before it runs and skipped if
the target is gone. The mail found is always re-checked (COD, Sale Pending)
before anything is taken, since a signature can match a different copy.

Run modes:
  "all"/"cash": the inbox is scanned into a queue; after the queue is drained
                it is scanned again while the last round made progress (picks
                up mail delivered by the server mid-run), up to MAX_ROUNDS.
  "list":       explicit actions (selected items, Take N); one round.

S.takeAllInProgress is the run flag. Clearing it from anywhere cancels the
run at the next step. It also tells the external-action hooks in Core that
these mail commands are our own.
------------------------------------------------------------------------------]]
local MAX_ROUNDS = 10

-- The last mail command sent. Like Blizzard's Open All and TSM, the next
-- command only goes out once the server has answered this one (inbox update,
-- MAIL_SUCCESS / CLOSE_INBOX_ITEM, or a failure): C_Mail.IsCommandPending()
-- alone clears too early, and commands sent on top of an unanswered one get
-- "Internal mail database error." and are dropped.
local cmd = {}

local function _clearCommand()
    wipe(cmd)
end

-- Per run: items the server refused to deliver (MAIL_FAILED names the item,
-- e.g. a unique item already carried) and actions given up on after the
-- retries. Both are skipped for the rest of the run, so a rescan doesn't try
-- them again every round.
local failedItems, gaveUp = {}, {}

local queue = {}
local qpos = 1
local runMode, round, roundProgress
local runSerial = 0 -- changes with every run, see takeEntries

-- Auction sold, gold not paid out yet. The invoice type works in every
-- locale; the subject check is kept for clients that don't report it.
local function _isSalePending(index, subject)
    if GetInboxInvoiceInfo(index) == "seller_temp_invoice" then return true end
    return type(subject) == "string" and string.find(subject, "Sale Pending", 1, true) ~= nil
end

-- English clients only: there is no locale independent way to tell.
local function _isPostmaster(sender)
    return sender == "The Postmaster" or sender == "Thaumaturge Vashreen"
end

local function _newAction(op, index, attachment, sig)
    local a = { op = op, index = index, attachment = attachment }
    if sig then
        a.sig = sig
    elseif op == "item" or op == "money" then
        a.sig = ns.itemSignature(index, attachment)
    else
        a.sig = ns.mailSignature(index)
    end
    return a
end

local function _byMailOrder(a, b)
    if a.index ~= b.index then return a.index > b.index end
    return (a.attachment or 0) < (b.attachment or 0)
end

local function _queueMoney(i, check)
    local _, itemName = GetInboxInvoiceInfo(i)
    local title = itemName and ITEM_SOLD_COLON..' '..itemName or L["Cash"]
    local _, _, sender, subject = GetInboxHeaderInfo(i)
    if not check or _matchesFilter(title, subject, sender) then
        queue[#queue + 1] = _newAction("money", i, 0)
    end
end

-- Scan the inbox into the queue for a take all / take cash run.
local skippedCOD = 0

-- expired: only expired / cancelled auction mail.
local function scanInbox(cash, expired)
    wipe(queue)
    qpos = 1
    skippedCOD = 0
    -- bags full and partial stacks not wanted: only money is left to take
    cash = cash or (S.invFull and not mod.db.char.takeStackable)
    local filtered = S.filterText and S.filterText ~= ""
    for i = GetInboxNumItems(), 1, -1 do
        local _, _, sender, subject, money, cod, _, hasItem = GetInboxHeaderInfo(i)
        if expired and not ns.isAuctionReturn(subject) then
            -- not an auction return: leave it
        elseif _isPostmaster(sender) and money == 0 and not hasItem then
            local a = _newAction("delete", i)
            a.emptyOnly = true
            queue[#queue + 1] = a
        elseif not _isSalePending(i, subject) then
            if hasItem and not cash and cod > 0 then
                skippedCOD = skippedCOD + 1
            end
            if hasItem and not cash and not filtered and cod == 0 then
                -- whole mail at once; split up at run time if it doesn't fit
                queue[#queue + 1] = _newAction("loot", i)
            else
                if money > 0 then
                    _queueMoney(i, true)
                end
                if hasItem and not cash and cod == 0 then
                    for j = 1, ATTACHMENTS_MAX_RECEIVE do
                        local name = GetInboxItem(i, j)
                        if name and _matchesFilter(name, subject, sender) then
                            queue[#queue + 1] = _newAction("item", i, j)
                        end
                    end
                end
            end
        end
    end
    -- already in mail order; sorted anyway so the invariant doesn't depend on the loop
    table.sort(queue, _byMailOrder)
end

-- Replace a whole-mail loot that doesn't fit with per-attachment actions,
-- inserted where the loot action was.
local function _expandLoot(i)
    local actions = {}
    local money = select(5, GetInboxHeaderInfo(i))
    if money > 0 then
        actions[#actions + 1] = _newAction("money", i, 0)
    end
    for j = 1, ATTACHMENTS_MAX_RECEIVE do
        if GetInboxItem(i, j) then
            actions[#actions + 1] = _newAction("item", i, j)
        end
    end
    for k = #actions, 1, -1 do
        table.insert(queue, qpos, actions[k])
    end
end

-- Run one action. Returns the mail index a command was sent for (wait for
-- the answer before the next), or false if nothing was sent.
local function _execute(a)
    local op = a.op
    local reserve = mod.db.char.reserveSlots or 0

    if op == "item" then
        if (runMode == "cash" and not a.explicit) or (S.invFull and not mod.db.char.takeStackable) then
            dbg("item %d/%d skipped: cash run or bags full (invFull=%s)", a.index, a.attachment, tostring(S.invFull))
            return false
        end
        local i, j = ns.resolve(a.index, a.attachment, a.sig)
        if not i then
            dbg("item %d/%d NOT FOUND (%d mails)\n  want: %s\n  have: %s", a.index, a.attachment, GetInboxNumItems(),
                    tostring(a.sig), tostring(ns.itemSignature(a.index, a.attachment)))
            return false
        end
        local _, _, _, subject, _, cod = GetInboxHeaderInfo(i)
        if _isSalePending(i, subject) then
            dbg("item %d/%d skipped: sale pending", i, j)
            return false
        end
        -- COD is only paid for actions the player confirmed, and never more
        -- than the amount they confirmed
        if cod > 0 and not (a.codLimit and cod <= a.codLimit and cod <= GetMoney()) then
            dbg("item %d/%d skipped: COD %d (confirmed %s)", i, j, cod, tostring(a.codLimit))
            return false
        end
        local itemName, itemID, _, itemCount = GetInboxItem(i, j)
        if not itemName then
            dbg("item %d/%d skipped: attachment empty", i, j)
            return false
        end
        if (itemID and failedItems[itemID]) or gaveUp[a.sig] then
            dbg("item %d/%d skipped: failed earlier in this run", i, j)
            return false
        end
        -- Treat the bags as full once only the reserved slots are left.
        -- Not sticky: the estimate is re-checked for every item, so the run
        -- goes on once the bags catch up. S.invFull itself is only set by
        -- the server's "Inventory is full" error.
        local free = effectiveFreeSlots()
        local where = slotNeeded(itemID, itemCount)
        local full = S.invFull or (where == "bag" and free <= reserve)
        if not full then
            stoppedForReserve = nil
        elseif not S.invFull then
            stoppedForReserve = reserve > 0
        end
        if not full or -- room for it
                (mod.db.char.takeStackable and where == "stack") then -- or it merges into an existing stack
            dbg("take %d/%d (stored %d/%d) %s x%s -> %s, free %d (actual %d), reserve %d",
                    i, j, a.index, a.attachment, GetInboxItemLink(i, j) or itemName, tostring(itemCount), where, free, freeBagSlots(), reserve)
            TakeInboxItem(i, j)
            useSlot(where, free, itemID, itemCount)
            return i
        end
        dbg("item %d/%d skipped: bags full (free %d, actual %d, reserve %d, invFull=%s, %s)",
                i, j, free, freeBagSlots(), reserve, tostring(S.invFull), where)
        return false

    elseif op == "money" then
        local i = ns.resolve(a.index, 0, a.sig)
        if not i then return false end
        local _, _, _, subject, money = GetInboxHeaderInfo(i)
        if _isSalePending(i, subject) or not (money > 0) then return false end
        dbg("money %d (stored %d)", i, a.index)
        TakeInboxMoney(i)
        return i

    elseif op == "loot" then
        local i = ns.resolve(a.index, nil, a.sig, true)
        if not i then
            dbg("loot mail %d NOT FOUND or ambiguous", a.index)
            return false
        end
        local _, _, _, subject, money, cod, _, hasItem = GetInboxHeaderInfo(i)
        if _isSalePending(i, subject) or cod > 0 or gaveUp[a.sig] then return false end
        if not hasItem then
            if money > 0 then
                TakeInboxMoney(i)
                return i
            end
            return false
        end
        -- loot the whole mail only if every attachment fits while still
        -- leaving the reserved bag slots free
        local bagSlots, reagentSlots, hasFailed = 0, 0, false
        local lootStack = {}
        for j = 1, ATTACHMENTS_MAX_RECEIVE do
            local name, itemID, _, count = GetInboxItem(i, j)
            if name then
                if itemID and failedItems[itemID] then hasFailed = true end
                local where = slotNeeded(itemID, count, lootStack)
                if where == "stack" then
                    lootStack[itemID] = (lootStack[itemID] or 0) + count
                elseif where == "bag" then
                    bagSlots = bagSlots + 1
                elseif where == "reagent" then
                    reagentSlots = reagentSlots + 1
                end
            end
        end
        local freeAfterLoot = effectiveFreeSlots() - bagSlots
        -- also split up when it holds an item that failed: the rest is taken one by one
        if hasFailed or S.invFull or freeAfterLoot < reserve or reagentSlots > effectiveReagentFreeSlots() then
            dbg("loot mail %d split up: needs %d bag/%d reagent slot(s), free %d", i, bagSlots, reagentSlots, effectiveFreeSlots())
            _expandLoot(i)
            return false
        end
        dbg("loot mail %d (stored %d): %d bag/%d reagent slot(s), free %d", i, a.index, bagSlots, reagentSlots, effectiveFreeSlots())
        AutoLootMailItem(i)
        if bagSlots > 0 then expectedFree = freeAfterLoot end
        if reagentSlots > 0 then expectedReagentFree = effectiveReagentFreeSlots() - reagentSlots end
        for id, n in pairs(lootStack) do
            pendingStack[id] = (pendingStack[id] or 0) + n
        end
        -- No TakeInboxMoney here: AutoLootMailItem takes the money too, and a
        -- second command on top of it is rejected by the server. Money that
        -- is still there is picked up by the next round's scan.
        stoppedForReserve = nil
        return i

    elseif op == "delete" or op == "return" then
        local i = ns.resolve(a.index, nil, a.sig, true, a.emptyOnly)
        if not i then return false end
        local _, _, sender, _, money, cod, _, hasItem, _, wasReturned, _, canReply = GetInboxHeaderInfo(i)
        if op == "delete" then
            if a.emptyOnly then
                if money > 0 or hasItem then return false end
            elseif not wasReturned then
                return false -- only returned mail can be deleted (its items are lost)
            end
            DeleteInboxItem(i)
        else
            if wasReturned or not canReply then return false end
            ReturnInboxItem(i)
        end
        return i
    end
    return false
end

local function _start(mode)
    local shown, total = GetInboxNumItems()
    dbg("start %s run: %d action(s), %d/%d mails shown, free %d, reserve %d",
            mode, #queue, shown, total or shown, freeBagSlots(), mod.db.char.reserveSlots or 0)
    runMode = mode
    runSerial = runSerial + 1
    round = 1
    roundProgress = false
    qpos = 1
    S.takeAllInProgress = true
    if hasCommandPending and C_Mail.IsCommandPending() then
        -- a mail command (ours or another addon's) is still in flight
        mod:ScheduleNextMailAction()
    else
        mod:TakeNextItemFromMailbox()
    end
end

local function _resetRun()
    mod:SmartCancelTimer('BMI_takeAll')
    mod:SmartCancelTimer('BMI_TakeNextItem')
    S.invFull = false
    stoppedForReserve = nil
    expectedFree = nil
    expectedReagentFree = nil
    wipe(pendingStack)
    wipe(failedItems)
    wipe(gaveUp)
    _clearCommand()
end

local _finish

local function _nextRound()
    if mod.timers then mod.timers['BMI_takeAll'] = nil end
    if not S.takeAllInProgress then return end
    round = round + 1
    roundProgress = false
    dbg("round %d", round)
    -- an error must end the run, not leave it flagged as running with no timer
    local ok, err = pcall(function()
        -- keep explicit actions added while the rescan was pending
        local keep = {}
        for i = qpos, #queue do keep[#keep + 1] = queue[i] end
        scanInbox(runMode == "cash", runMode == "expired")
        if #keep > 0 then
            for _, a in ipairs(keep) do queue[#queue + 1] = a end
            table.sort(queue, _byMailOrder)
        end
    end)
    if not ok then
        dbg("run aborted by error: %s", tostring(err))
        _finish()
        return geterrorhandler()(err)
    end
    mod:TakeNextItemFromMailbox()
end

function _finish()
    _clearCommand()
    if runMode == "all" and skippedCOD > 0 then
        mod:Print(fmt(L["Skipped %d cash on delivery mail(s). Select them and use Take Selected to pay."], skippedCOD))
    end
    skippedCOD = 0
    dbg("run done: %d action(s) queued, invFull=%s, free %d", #queue, tostring(S.invFull), freeBagSlots())
    wipe(queue)
    qpos = 1
    S.takeAllInProgress = false
    S.invFull = false
    if stoppedForReserve then
        stoppedForReserve = nil
        mod:Print(fmt(L["Stopped taking items to keep %d bag slot(s) free."], mod.db.char.reserveSlots))
    end
    return mod:RefreshInboxGUI()
end

-- Queue explicit actions. If a run is going, they join it (the not yet run
-- part of the queue is re-sorted); otherwise a new "list" run starts.
-- A live run always has a timer pending (next action or next round). A run
-- that lost its timers (e.g. an error mid-run) would otherwise swallow every
-- action queued into it.
local function _runAlive()
    if not S.takeAllInProgress then return false end
    -- handles are dropped when a timer fires (SmartScheduleTimer), so a
    -- handle means a pending timer, also one that is due this frame
    local timers = mod.timers or {}
    return (timers['BMI_TakeNextItem'] or timers['BMI_takeAll']) ~= nil
end

local function _enqueue(actions)
    dbg("enqueue %d action(s), run in progress=%s, alive=%s", #actions, tostring(S.takeAllInProgress), tostring(_runAlive()))
    if #actions == 0 then return end
    for _, a in ipairs(actions) do a.explicit = true end
    if S.takeAllInProgress and not _runAlive() then
        dbg("previous run was stuck, starting a new one")
        S.takeAllInProgress = false
    end
    if S.takeAllInProgress then
        local pending = {}
        for i = qpos, #queue do pending[#pending + 1] = queue[i] end
        for _, a in ipairs(actions) do pending[#pending + 1] = a end
        table.sort(pending, _byMailOrder)
        for i = #queue, qpos, -1 do queue[i] = nil end
        for _, a in ipairs(pending) do queue[#queue + 1] = a end
        return
    end
    _resetRun()
    skippedCOD = 0
    wipe(queue)
    for _, a in ipairs(actions) do queue[#queue + 1] = a end
    table.sort(queue, _byMailOrder)
    _start("list")
end

-- Take explicit entries (inbox cache entries, money or item).
-- payCOD: the player confirmed paying the COD of these entries.
-- A row is queued once per run: its entry is marked with the run it was
-- queued in (a refresh builds new entries), so a second click on a row that
-- is still shown doesn't go on to take an identical item from another mail.
local function _queuedThisRun(e, field)
    return S.takeAllInProgress and e[field] == runSerial
end

local function takeEntries(entries, payCOD)
    local actions, used = {}, {}
    for _, e in ipairs(entries) do
        if _queuedThisRun(e, "queuedRun") then
            -- already queued
        elseif e.money then
            actions[#actions + 1] = _newAction("money", e.index, 0, e.sig)
            used[#used + 1] = e
        elseif e.attachment then
            local a = _newAction("item", e.index, e.attachment, e.sig)
            if payCOD and e.cod and not issecretvalue(e.cod) and e.cod > 0 then
                a.codLimit = e.cod
            end
            actions[#actions + 1] = a
            used[#used + 1] = e
        end
    end
    _enqueue(actions)
    -- marked after _enqueue, which may have started a new run
    for _, e in ipairs(used) do e.queuedRun = runSerial end
end

-- Legacy entry point: take everything (filtered), only cash, or the selection.
local function takeAll(cash, mark)
    if mark then
        -- resolve the selection from the current cache
        local entries = {}
        for _, entry in ipairs(inboxCache) do
            if markTable[entry.bmid] then
                entries[#entries + 1] = entry
            end
        end
        return takeEntries(entries)
    end
    _resetRun()
    scanInbox(cash)
    _start(cash and "cash" or "all")
end

-- Take everything from expired / cancelled auction mail.
local function takeExpired()
    _resetRun()
    scanInbox(false, true)
    _start("expired")
end
ns.takeExpired = takeExpired

-- Queue whole-mail actions ("return" / "delete") for the given cache entries.
local function mailAction(op, entries)
    local actions, seen, used = {}, {}, {}
    for _, e in ipairs(entries) do
        if not seen[e.index] and not _queuedThisRun(e, "queuedMailRun") then
            seen[e.index] = true
            actions[#actions + 1] = _newAction(op, e.index, nil, e.mailSig)
            used[#used + 1] = e
        end
    end
    _enqueue(actions)
    for _, e in ipairs(used) do e.queuedMailRun = runSerial end
end

-- Shift/ctrl/alt click on a row of our own windows: the same actions as on the
-- Blizzard inbox (options apply), but through the queue, so the target is
-- found by signature. The row's mail index can be stale by the time of the
-- click. takeFunc: how to take the entry (default: takeEntries, which leaves
-- COD mail alone).
local function entryModifierClick(e, takeFunc)
    local char = mod.db.char
    if char.shiftTake and IsShiftKeyDown() then
        (takeFunc or takeEntries)({ e })
    elseif char.ctrlRet and IsControlKeyDown() and not e.wasReturned then
        mailAction("return", { e })
    elseif char.altDel and IsAltKeyDown() and e.wasReturned then
        mailAction("delete", { e })
    end
end

ns.takeAll = takeAll
ns.takeEntries = takeEntries
ns.mailAction = mailAction
ns.entryModifierClick = entryModifierClick

local POLL_INTERVAL = 0.05   -- 50ms between polls
local POLL_TIMEOUT = 2.0     -- go on if the server never answers
local PENDING_TIMEOUT = 15.0 -- but never on top of a command the client still waits for
local RETRY_DELAY = 0.5      -- back off after the server rejected a command
local MAX_RETRIES = 3

local pollStartTime = 0

-- Mail events from Core. A failure marks the last command for a retry.
-- An inbox update only answers the command if its mail changed (or the mail
-- count did): updates also come in for new mail and inbox checks.
function ns.onMailEvent(event, msg)
    if not S.takeAllInProgress or not cmd.action then return end
    if event == "MAIL_FAILED" or (event == "UI_ERROR_MESSAGE" and msg == ERR_MAIL_DATABASE_ERROR) then
        if not cmd.failed then
            cmd.failed = true
            dbg("%s failed (%s)", cmd.action.op, event == "MAIL_FAILED" and event or tostring(msg))
        end
        -- MAIL_FAILED carries the item the server couldn't deliver
        if event == "MAIL_FAILED" and type(msg) == "number" then
            cmd.failedItem = msg
        end
    elseif event == "UI_ERROR_MESSAGE" then
        -- full bags are an answer too: nothing to wait for or to retry
        if msg == ERR_INV_FULL then cmd.full = true end
    elseif event == "MAIL_INBOX_UPDATE" then
        if GetInboxNumItems() ~= cmd.num or ns.mailSignature(cmd.index) ~= cmd.sig then
            cmd.done = true
        end
    else
        cmd.done = true
    end
end

function mod:PollAndTakeNext()
    -- cancelled: let the next step clean up
    if not S.takeAllInProgress then return self:TakeNextItemFromMailbox() end
    local pending = hasCommandPending and C_Mail.IsCommandPending()
    local answered = not cmd.action or cmd.done or cmd.failed or cmd.full
    if pending or not answered then
        local waited = GetTime() - pollStartTime
        if waited < (pending and PENDING_TIMEOUT or POLL_TIMEOUT) then
            self:SmartScheduleTimer('BMI_TakeNextItem', true, "PollAndTakeNext", POLL_INTERVAL)
            return
        end
        dbg("no answer from the mail server after %.1fs (pending=%s), going on", waited, tostring(pending))
    end
    local a, done, failed, full, failedItem = cmd.action, cmd.done, cmd.failed, cmd.full, cmd.failedItem
    -- an item refused for lack of room may fit later (or elsewhere): only
    -- other refusals rule it out for the rest of the run
    local itemFailed = failedItem and not full
    if itemFailed then failedItems[failedItem] = true end
    _clearCommand()
    if a and full then
        dbg("%s %s/%s: bags full", a.op, tostring(a.index), tostring(a.attachment))
    elseif a and failed then
        if itemFailed then
            -- the item can't be delivered: a retry won't help. A whole-mail
            -- loot may have taken the rest, so let the next round split up
            -- what is left.
            if a.op == "loot" then roundProgress = true end
            dbg("%s %s/%s: item refused, not retried", a.op, tostring(a.index), tostring(a.attachment))
        else
            a.retries = (a.retries or 0) + 1
            if a.retries <= MAX_RETRIES then
                dbg("retry %d of %s %s/%s", a.retries, a.op, tostring(a.index), tostring(a.attachment))
                table.insert(queue, qpos, a)
                return self:SmartScheduleTimer('BMI_TakeNextItem', true, "TakeNextItemFromMailbox", RETRY_DELAY)
            end
            dbg("giving up on %s %s/%s", a.op, tostring(a.index), tostring(a.attachment))
            if a.sig then gaveUp[a.sig] = true end
        end
    elseif a and done then
        -- only a command the server answered counts as progress: another
        -- round is pointless when nothing could be taken
        roundProgress = true
        if ns.onActionDone then ns.onActionDone(a) end
    end
    self:TakeNextItemFromMailbox()
end

function mod:ScheduleNextMailAction()
    pollStartTime = GetTime()
    self:SmartScheduleTimer('BMI_TakeNextItem', true, "PollAndTakeNext", POLL_INTERVAL)
end


local _takeNext

function mod:TakeNextItemFromMailbox()
    -- an error must end the run, not leave it flagged as running with no timer
    local ok, err = pcall(_takeNext, self)
    if not ok then
        dbg("run aborted by error: %s", tostring(err))
        _finish()
        geterrorhandler()(err)
    end
end

function _takeNext(self)
    ns.updateSpinner()
    if not S.takeAllInProgress then
        if #queue > 0 then
            dbg("run cancelled at action %d of %d", qpos, #queue)
        end
        wipe(queue)
        qpos = 1
        _resetRun()
        -- show what is left (also drops the per-run marks on the rows)
        self:SmartScheduleTimer('BMI_RefreshInboxGUI', true, "RefreshInboxGUI", 0.5)
        return
    end

    while qpos <= #queue do
        local a = queue[qpos]
        qpos = qpos + 1
        local index = _execute(a)
        if index then
            -- the mail as it is now, to tell this command's answer from other inbox updates
            cmd.action, cmd.index = a, index
            cmd.num, cmd.sig = GetInboxNumItems(), ns.mailSignature(index)
            self:SmartScheduleTimer('BMI_RefreshInboxGUI', false, "RefreshInboxGUI", 2.0)
            self:ScheduleNextMailAction()
            S.fetchCount = S.fetchCount + 1
            return
        end
    end

    -- Queue drained. Scan again while rounds make progress, which also picks
    -- up mail the server delivered during the run.
    if runMode ~= "list" and roundProgress and round < MAX_ROUNDS then
        return self:SmartScheduleTimer('BMI_takeAll', true, _nextRound, .1)
    end
    return _finish()
end
