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

ns.freeBagSlots = freeBagSlots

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

local queue = {}
local qpos = 1
local runMode, round, roundProgress
local prevSubject = ''

local function _isSalePending(subject)
    return subject and string.find(subject, "Sale Pending") ~= nil
end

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
    if not check or _matchesFilter(title) then
        queue[#queue + 1] = _newAction("money", i, 0)
    end
end

-- Scan the inbox into the queue for a take all / take cash run.
local function scanInbox(cash)
    wipe(queue)
    qpos = 1
    -- bags full and partial stacks not wanted: only money is left to take
    cash = cash or (S.invFull and not mod.db.char.takeStackable)
    local filtered = S.filterText and S.filterText ~= ""
    for i = GetInboxNumItems(), 1, -1 do
        local _, _, sender, subject, money, cod, _, hasItem = GetInboxHeaderInfo(i)
        if subject then prevSubject = subject else subject = prevSubject end
        if _isPostmaster(sender) and money == 0 and not hasItem then
            local a = _newAction("delete", i)
            a.emptyOnly = true
            queue[#queue + 1] = a
        elseif not _isSalePending(subject) then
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
                        if name and _matchesFilter(name) then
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

-- Run one action. Returns true if a mail command was sent (wait before the next).
local function _execute(a)
    local op = a.op
    local reserve = mod.db.char.reserveSlots or 0

    if op == "item" then
        if (runMode == "cash" and not a.explicit) or (S.invFull and not mod.db.char.takeStackable) then return false end
        local i, j = ns.resolve(a.index, a.attachment, a.sig)
        if not i then return false end
        local _, _, _, subject, _, cod = GetInboxHeaderInfo(i)
        if _isSalePending(subject) or cod > 0 then return false end
        local itemName, itemID, _, itemCount = GetInboxItem(i, j)
        if not itemName then return false end
        -- Treat the bags as full once only the reserved slots are left
        local free = effectiveFreeSlots()
        if not S.invFull and free <= reserve then
            S.invFull = true
            stoppedForReserve = reserve > 0
        end
        if not S.invFull then
            roundProgress = true -- with full bags another round won't help
        end
        if not S.invFull or -- inventory not full
                (mod.db.char.takeStackable and -- or keep taking items that merge into an existing stack
                        stackFitsInBags(itemID, itemCount)) then
            TakeInboxItem(i, j)
            if not S.invFull then
                -- may merge into an existing stack, but assume it needs a slot
                expectedFree = free - 1
            end
            return true
        end
        return false

    elseif op == "money" then
        local i = ns.resolve(a.index, 0, a.sig)
        if not i then return false end
        local _, _, _, subject, money = GetInboxHeaderInfo(i)
        if _isSalePending(subject) or not (money > 0) then return false end
        TakeInboxMoney(i)
        roundProgress = true
        return true

    elseif op == "loot" then
        local i = ns.resolve(a.index, nil, a.sig, true)
        if not i then return false end
        local _, _, _, subject, money, cod, _, hasItem = GetInboxHeaderInfo(i)
        if _isSalePending(subject) or cod > 0 then return false end
        if not hasItem then
            if money > 0 then
                TakeInboxMoney(i)
                roundProgress = true
                return true
            end
            return false
        end
        -- loot the whole mail only if every attachment fits while still
        -- leaving the reserved bag slots free
        local numAttachments = 0
        for j = 1, ATTACHMENTS_MAX_RECEIVE do
            if GetInboxItem(i, j) then numAttachments = numAttachments + 1 end
        end
        local freeAfterLoot = effectiveFreeSlots() - numAttachments
        if S.invFull or freeAfterLoot < reserve then
            _expandLoot(i)
            return false
        end
        AutoLootMailItem(i)
        expectedFree = freeAfterLoot
        if money > 0 then
            TakeInboxMoney(i)
        end
        roundProgress = true
        return true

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
        return true
    end
    return false
end

local function _start(mode)
    runMode = mode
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
end

local function _nextRound()
    if mod.timers then mod.timers['BMI_takeAll'] = nil end
    if not S.takeAllInProgress then return end
    round = round + 1
    roundProgress = false
    -- keep explicit actions added while the rescan was pending
    local keep = {}
    for i = qpos, #queue do keep[#keep + 1] = queue[i] end
    inboxCacheBuild()
    scanInbox(runMode == "cash")
    if #keep > 0 then
        for _, a in ipairs(keep) do queue[#queue + 1] = a end
        table.sort(queue, _byMailOrder)
    end
    mod:TakeNextItemFromMailbox()
end

local function _finish()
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
local function _enqueue(actions)
    if #actions == 0 then return end
    for _, a in ipairs(actions) do a.explicit = true end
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
    wipe(queue)
    for _, a in ipairs(actions) do queue[#queue + 1] = a end
    table.sort(queue, _byMailOrder)
    _start("list")
end

-- Take explicit entries (inbox cache entries, money or item).
local function takeEntries(entries)
    local actions = {}
    for _, e in ipairs(entries) do
        if e.money then
            actions[#actions + 1] = _newAction("money", e.index, 0, e.sig)
        elseif e.attachment then
            actions[#actions + 1] = _newAction("item", e.index, e.attachment, e.sig)
        end
    end
    _enqueue(actions)
end

-- Legacy entry point: take everything (filtered), only cash, or the selection.
local function takeAll(cash, mark)
    if mark then
        -- resolve the selection from the current cache (bmid keys drift with daysLeft)
        local entries = {}
        for _, entry in ipairs(inboxCache) do
            if markTable[entry.bmid] then
                entries[#entries + 1] = entry
            end
        end
        return takeEntries(entries)
    end
    _resetRun()
    inboxCacheBuild()
    scanInbox(cash)
    _start(cash and "cash" or "all")
end

-- Queue whole-mail actions ("return" / "delete") for the given cache entries.
local function mailAction(op, entries)
    local actions, seen = {}, {}
    for _, e in ipairs(entries) do
        if not seen[e.index] then
            seen[e.index] = true
            actions[#actions + 1] = _newAction(op, e.index, nil, e.mailSig)
        end
    end
    _enqueue(actions)
end

ns.takeAll = takeAll
ns.takeEntries = takeEntries
ns.mailAction = mailAction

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
        wipe(queue)
        qpos = 1
        return
    end

    while qpos <= #queue do
        local a = queue[qpos]
        qpos = qpos + 1
        if _execute(a) then
            -- Since we did something, we'll add a delay to prevent erroring out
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
