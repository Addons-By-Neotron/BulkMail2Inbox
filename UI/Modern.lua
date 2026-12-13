local _, ns = ...
local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox
local L = mod.L
local S = ns.state
local inboxCache = ns.inboxCache
local inboxCacheBuild = ns.inboxCacheBuild

local MagicUtil = LibStub("LibMagicUtil-1.0")
local abacus = LibStub("LibAbacus-3.0")

local fmt = string.format
local issecretvalue = issecretvalue or function() return false end
local GetCoinTextureString = GetCoinTextureString or (C_CurrencyInfo and C_CurrencyInfo.GetCoinTextureString)

--[[----------------------------------------------------------------------------
Modern inbox window

A docked (or free) window with a scrolling list, no pages. Two views:
  item: one row per item (by item ID) plus a Gold row; expand for each stack.
  mail: one row per mail; its attachments listed underneath.
Row buttons are always visible. All mail commands go through the take queue
(TakeQueue.lua), shared with the legacy window. No keyboard capture anywhere.

Active when db.profile.uiStyle == "modern"; the Show/Hide/Refresh methods at
the bottom dispatch between this window and the legacy one.
------------------------------------------------------------------------------]]

local ROW_H = 22
local INDENT = 16
local FRAME_W = 620
local MIN_W, MIN_H = 560, 300
local minW = MIN_W -- raised in createFrame so translated toolbar/footer/row buttons fit
local BTN_W = 58 -- row button width; widened to fit the translated labels in createFrame
local spinnerText = { "   ", ".  ", ".. ", "..." }

local frame, scrollBox, amountFrame
-- Selection is kept per signature with a count, so it survives mail indices
-- shifting. Entries with the same signature are interchangeable; the first n
-- of them (in list order) show as checked.
local selected = {}     -- sig -> count
local checked = {}      -- entry -> true, rebuilt with the rows
local mailExpanded = {} -- mailSig -> expanded (mail view, session only)
local senderExpanded = {} -- sender key -> expanded (sender view, session only)

local function selKey(e)
    return e.sig or (e.index .. ":" .. (e.attachment or 0))
end

local function setSelected(e, on)
    if (checked[e] and true or false) == on then return end
    local k = selKey(e)
    local n = (selected[k] or 0) + (on and 1 or -1)
    selected[k] = n > 0 and n or nil
    checked[e] = on or nil
end

local function color(text, c)
    return fmt("|cff%s%s|r", c, text or "")
end

local function moneyText(m)
    if not m then return "" end
    if issecretvalue(m) then return "?" end
    return abacus:FormatMoneyFull(m)
end

local function daysText(d)
    if not d then return "" end
    return color(fmt("%.1f%s", d, L["d"]), d < 3 and "ff4040" or "a0a0a0")
end

local PLURAL = {
    mail  = { L["%d mail"], L["%d mails"] },
    item  = { L["%d item"], L["%d items"] },
    stack = { L["%d stack"], L["%d stacks"] },
}

-- "1 mail" / "2 mails"
local function count(n, what)
    local forms = PLURAL[what]
    return fmt(n == 1 and forms[1] or forms[2], n)
end

local function isCOD(e)
    return e.cod and not issecretvalue(e.cod) and e.cod > 0
end

--[[----------------------------------------------------------------------------
Categories (item view filter)
------------------------------------------------------------------------------]]
local CATEGORIES = { "all", "gold", "trade", "consumable", "gear", "other" }
local CATEGORY_LABEL = {
    all = L["All"], gold = L["Gold"], trade = L["Trade Goods"],
    consumable = L["Consumables"], gear = L["Gear"], other = L["Other"],
}

local function entryCategory(e)
    if e.money then return "gold" end
    local c = e.classID
    if c == 7 or c == 5 then return "trade" end    -- Tradegoods, Reagent
    if c == 0 then return "consumable" end
    if c == 2 or c == 4 then return "gear" end     -- Weapon, Armor
    return "other"
end

--[[----------------------------------------------------------------------------
Row data
------------------------------------------------------------------------------]]
local function profile() return mod.db.profile end

local function isExpanded(g, view)
    if view == "none" then return true end
    if view == "mail" or view == "sender" then
        local v
        if view == "mail" then v = mailExpanded[g.mailSig] else v = senderExpanded[g.key] end
        if v == nil then return true end
        return v
    end
    return profile().expandedItems[g.key] and true or false
end

local function setExpanded(g, view, value)
    if view == "none" then return end
    if view == "mail" then
        mailExpanded[g.mailSig] = value
    elseif view == "sender" then
        senderExpanded[g.key] = value
    else
        profile().expandedItems[g.key] = value or nil
    end
end

-- entries per category in the current list, used to gray out empty ones
local catCounts = {}

local function buildRows()
    local rows = {}
    wipe(catCounts)
    local view = profile().view
    local cat = profile().category
    local present, remaining = {}, {}
    for k, n in pairs(selected) do remaining[k] = n end
    wipe(checked)
    for _, g in ipairs(ns.buildGroups(view, profile().sortBy)) do
        local children = {}
        for _, e in ipairs(g.children) do
            local k = selKey(e)
            present[k] = (present[k] or 0) + 1
            if (remaining[k] or 0) > 0 then
                checked[e] = true
                remaining[k] = remaining[k] - 1
            end
            local ec = entryCategory(e)
            catCounts[ec] = (catCounts[ec] or 0) + 1
            if cat == "all" or ec == cat then
                children[#children + 1] = e
            end
        end
        if #children > 0 then
            -- mail view: keep showing the whole mail when one item matches
            if view == "mail" then children = g.children end
            local kind = view == "mail" and "mail" or "group"
            -- the flat list has no header row
            if view ~= "none" then
                rows[#rows + 1] = { kind = kind, group = g, children = children, view = view }
            end
            if isExpanded(g, view) then
                for _, e in ipairs(children) do
                    rows[#rows + 1] = { kind = "child", entry = e, group = g, view = view, flat = view == "none" }
                end
            end
        end
    end
    -- drop selections for items that are gone
    for k, n in pairs(selected) do
        local p = present[k] or 0
        if n > p then selected[k] = p > 0 and p or nil end
    end
    return rows
end

--[[----------------------------------------------------------------------------
Actions
------------------------------------------------------------------------------]]
local function takeable(list)
    local out = {}
    for _, e in ipairs(list) do
        if not isCOD(e) then out[#out + 1] = e end
    end
    return out
end

-- COD mails are only taken after the player confirms paying for them.
StaticPopupDialogs["BULKMAILINBOX_CONFIRM_COD"] = {
    text = L["Pay %s cash on delivery for %s?"],
    button1 = ACCEPT,
    button2 = CANCEL,
    OnAccept = function(_, data) if data then ns.takeEntries(data, true) end end,
    timeout = 0,
    whileDead = true,
    hideOnEscape = true,
    showAlert = true,
    preferredIndex = 3,
}

-- Total COD of the distinct mails in list, and how many mails that is.
local function codTotal(list)
    local total, mails, seen = 0, 0, {}
    for _, e in ipairs(list) do
        if isCOD(e) and not seen[e.index] then
            seen[e.index] = true
            total = total + e.cod
            mails = mails + 1
        end
    end
    return total, mails
end

local function takeEntries(list)
    local cod = {}
    local plain = takeable(list)
    for _, e in ipairs(list) do
        if isCOD(e) then cod[#cod + 1] = e end
    end
    if #plain > 0 then ns.takeEntries(plain) end
    if #cod > 0 then
        local total, mails = codTotal(cod)
        if total > GetMoney() then
            mod:Print(fmt(L["Not enough gold to pay the cash on delivery (%s)."], GetCoinTextureString(total)))
            return
        end
        StaticPopup_Show("BULKMAILINBOX_CONFIRM_COD", GetCoinTextureString(total), count(mails, "mail"), cod)
    end
end

local function takeSelected()
    local list, remaining = {}, {}
    for k, n in pairs(selected) do remaining[k] = n end
    for _, e in ipairs(inboxCache) do
        local k = selKey(e)
        if (remaining[k] or 0) > 0 then
            list[#list + 1] = e
            remaining[k] = remaining[k] - 1
        end
    end
    wipe(selected)
    wipe(checked)
    takeEntries(list)
end

StaticPopupDialogs["BULKMAILINBOX_CONFIRM_DELETE"] = {
    text = L["Delete this mail? Any items still in it are lost."],
    button1 = YES,
    button2 = NO,
    OnAccept = function(_, data) if data then ns.mailAction("delete", data) end end,
    timeout = 0,
    whileDead = true,
    hideOnEscape = true,
    preferredIndex = 3,
}

local function deleteMail(e)
    StaticPopup_Show("BULKMAILINBOX_CONFIRM_DELETE", nil, nil, { e })
end

local function returnMail(e)
    ns.mailAction("return", { e })
end

--[[----------------------------------------------------------------------------
Take N popup
------------------------------------------------------------------------------]]
local backdropTemplate = (TooltipBackdropTemplateMixin and "TooltipBackdropTemplate") or (BackdropTemplateMixin and "BackdropTemplate")

local function applyTooltipBackdrop(f)
    if TooltipBackdropTemplateMixin then
        f.layoutType = GameTooltip.layoutType
        if GameTooltip.layoutType and f.NineSlice then
            f.NineSlice:SetCenterColor(GameTooltip.NineSlice:GetCenterColor())
            f.NineSlice:SetBorderColor(GameTooltip.NineSlice:GetBorderColor())
        end
    elseif f.SetBackdrop then
        local backdrop = GameTooltip:GetBackdrop()
        f:SetBackdrop(backdrop)
        if backdrop then
            f:SetBackdropColor(GameTooltip:GetBackdropColor())
            f:SetBackdropBorderColor(GameTooltip:GetBackdropBorderColor())
        end
    end
end

local MODE_LABEL = { atLeast = L["At least"], atMost = L["At most"], nearest = L["Nearest"] }

local function amountSelection()
    local f = amountFrame
    local n = tonumber(f.editBox:GetText() or "")
    if not n or n <= 0 then return nil end
    return ns.selectStacks(f.stacks, n, profile().takeNMode), n
end

local function updateAmountPreview()
    local f = amountFrame
    local chosen, total, n = nil, 0, nil
    chosen, total = amountSelection()
    n = tonumber(f.editBox:GetText() or "")
    if not chosen then
        f.preview:SetText(fmt(L["%d available in %s"], f.available, count(#f.stacks, "stack")))
        f.ok:Disable()
        return
    end
    local mails = {}
    local numMails = 0
    for _, c in ipairs(chosen) do
        if not mails[c.entry.index] then mails[c.entry.index] = true numMails = numMails + 1 end
    end
    f.preview:SetText(fmt(L["Takes %d of %d (%s from %s)"], total, n, count(#chosen, "stack"), count(numMails, "mail")))
    if #chosen > 0 then f.ok:Enable() else f.ok:Disable() end
end

local function doTakeAmount()
    local chosen = amountSelection()
    amountFrame:Hide()
    if not chosen then return end
    local list = {}
    for _, c in ipairs(chosen) do list[#list + 1] = c.entry end
    takeEntries(list)
end

local function createAmountFrame()
    local f = CreateFrame("Frame", nil, UIParent, backdropTemplate)
    f:SetSize(280, 112)
    f:SetFrameStrata("DIALOG")
    f:SetClampedToScreen(true)
    f:EnableMouse(true)
    applyTooltipBackdrop(f)

    f.title = f:CreateFontString(nil, "ARTWORK", "GameFontNormal")
    f.title:SetPoint("TOPLEFT", 12, -10)
    f.title:SetPoint("TOPRIGHT", -12, -10)
    f.title:SetJustifyH("LEFT")
    f.title:SetWordWrap(false)

    f.mode = f:CreateFontString(nil, "ARTWORK", "GameFontHighlightSmall")
    f.mode:SetPoint("TOPLEFT", f.title, "BOTTOMLEFT", 0, -10)

    local eb = CreateFrame("EditBox", nil, f, "InputBoxTemplate")
    eb:SetSize(90, 20)
    eb:SetPoint("LEFT", f.mode, "RIGHT", 10, 0)
    eb:SetAutoFocus(false)
    eb:SetNumeric(true)
    eb:SetMaxLetters(7)
    eb:SetScript("OnTextChanged", updateAmountPreview)
    eb:SetScript("OnEnterPressed", doTakeAmount)
    eb:SetScript("OnEscapePressed", function() f:Hide() end)
    f.editBox = eb

    f.preview = f:CreateFontString(nil, "ARTWORK", "GameFontHighlightSmall")
    f.preview:SetPoint("TOPLEFT", f.mode, "BOTTOMLEFT", 0, -10)
    f.preview:SetPoint("RIGHT", -12, 0)
    f.preview:SetJustifyH("LEFT")

    local cancel = CreateFrame("Button", nil, f, "UIPanelButtonTemplate")
    cancel:SetSize(80, 22)
    cancel:SetPoint("BOTTOMRIGHT", -10, 10)
    cancel:SetText(CANCEL)
    cancel:SetScript("OnClick", function() f:Hide() end)

    local ok = CreateFrame("Button", nil, f, "UIPanelButtonTemplate")
    ok:SetSize(80, 22)
    ok:SetPoint("RIGHT", cancel, "LEFT", -6, 0)
    ok:SetText(L["Take"])
    ok:SetScript("OnClick", doTakeAmount)
    f.ok = ok

    f:Hide()
    amountFrame = f
end

local function openAmount(g, children, anchor)
    if not amountFrame then createAmountFrame() end
    local f = amountFrame
    local stacks, available = {}, 0
    for _, e in ipairs(takeable(children)) do
        if e.qty and not issecretvalue(e.qty) then
            stacks[#stacks + 1] = { count = e.qty, daysLeft = e.daysLeft, index = e.index, entry = e }
            available = available + e.qty
        end
    end
    f.stacks, f.available = stacks, available
    f.title:SetText(g.link or g.label or "")
    f.mode:SetText(fmt(L["Amount (%s):"], MODE_LABEL[profile().takeNMode] or MODE_LABEL.atLeast))
    f.editBox:SetText("")
    f:ClearAllPoints()
    f:SetPoint("TOPRIGHT", anchor, "BOTTOMRIGHT", 0, -2)
    f:Show()
    f.editBox:SetFocus()
    updateAmountPreview()
end

--[[----------------------------------------------------------------------------
Rows
------------------------------------------------------------------------------]]
local refreshList -- forward

local function showButtonTooltip(b)
    if not b.tip or profile().disableTooltips then return end
    GameTooltip:SetOwner(b, "ANCHOR_TOP")
    GameTooltip:AddLine(b.tip, 1, 0.82, 0, true)
    GameTooltip:Show()
end

local function hideTooltip()
    GameTooltip:Hide()
end

local function toggleCompare()
    if IsShiftKeyDown() then
        GameTooltip_ShowCompareItem()
    else
        if GameTooltip.shoppingTooltips then
            for _, tip in pairs(GameTooltip.shoppingTooltips) do tip:Hide() end
        end
        GameTooltip.comparing = false
    end
end

local function rowOnEnter(row)
    local data = row.data
    if not data then return end
    GameTooltip:SetOwner(row, "ANCHOR_RIGHT")
    if data.kind == "child" then
        local e = data.entry
        if e.attachment and GetInboxItem(e.index, e.attachment) then
            GameTooltip:SetInboxItem(e.index, e.attachment)
        else
            GameTooltip:AddLine(e.itemLink or L["Cash"])
        end
        if e.money and not issecretvalue(e.money) then
            GameTooltip:AddLine(ENCLOSED_MONEY .. ": " .. GetCoinTextureString(e.money), 1, 1, 1)
        end
        if isCOD(e) then
            GameTooltip:AddLine(COD_AMOUNT .. ": " .. GetCoinTextureString(e.cod), 1, 1, 1)
        end
        GameTooltip:AddLine(fmt("%s: %s", L["Sender"], e.sender or ""), 0.8, 0.8, 0.8)
        if IsShiftKeyDown() then GameTooltip_ShowCompareItem() end
        mod:RegisterEvent("MODIFIER_STATE_CHANGED", toggleCompare)
    elseif data.kind == "group" and data.group.link then
        GameTooltip:SetHyperlink(data.group.link)
    else
        local g = data.group
        GameTooltip:AddLine(g.label or L["Cash"])
        if g.sender and not g.isSender then GameTooltip:AddLine(g.sender, 1, 1, 1) end
    end
    GameTooltip:Show()
end

local function rowOnLeave(row)
    mod:UnregisterEvent("MODIFIER_STATE_CHANGED")
    GameTooltip:Hide()
end

local function setChildrenSelected(children, value)
    for _, e in ipairs(children) do
        setSelected(e, value)
    end
end

local function allSelected(children)
    for _, e in ipairs(children) do
        if not checked[e] then return false end
    end
    return #children > 0
end

local function rowOnClick(row, button)
    local data = row.data
    if not data then return end
    if data.kind == "child" then
        local e = data.entry
        if IsModifierKeyDown() then
            -- same shift/ctrl/alt actions as the Blizzard inbox (options apply)
            ns.entryModifierClick(e, takeEntries)
            return
        end
        setSelected(e, not checked[e])
    else
        setExpanded(data.group, data.view, not isExpanded(data.group, data.view))
    end
    refreshList()
end

local function checkOnClick(cb)
    local data = cb:GetParent().data
    if not data then return end
    local on = cb:GetChecked() and true or false
    if data.kind == "child" then
        setSelected(data.entry, on)
    else
        setChildrenSelected(data.children, on)
    end
    refreshList()
end

local function buttonOnClick(b)
    if b.onClick then b.onClick(b) end
end

local function createRow(row)
    row:SetHeight(ROW_H)
    row:RegisterForClicks("LeftButtonUp")
    row:SetHighlightTexture("Interface\\QuestFrame\\UI-QuestTitleHighlight", "ADD")

    row.bg = row:CreateTexture(nil, "BACKGROUND")
    row.bg:SetAllPoints()

    row.arrow = row:CreateTexture(nil, "ARTWORK")
    row.arrow:SetSize(14, 14)

    row.check = CreateFrame("CheckButton", nil, row, "UICheckButtonTemplate")
    row.check:SetSize(20, 20)
    row.check:SetPoint("LEFT", row.arrow, "RIGHT", 2, 0)
    row.check:SetScript("OnClick", checkOnClick)

    row.icon = row:CreateTexture(nil, "ARTWORK")
    row.icon:SetSize(18, 18)
    row.icon:SetPoint("LEFT", row.check, "RIGHT", 2, 0)

    row.buttons = {}
    local prev
    for i = 1, 3 do
        local b = CreateFrame("Button", nil, row, "UIPanelButtonTemplate")
        b:SetSize(BTN_W, 18)
        if prev then
            b:SetPoint("RIGHT", prev, "LEFT", -2, 0)
        else
            b:SetPoint("RIGHT", row, "RIGHT", -2, 0)
        end
        b:SetNormalFontObject("GameFontNormalSmall")
        b:SetHighlightFontObject("GameFontHighlightSmall")
        b:SetDisabledFontObject("GameFontDisableSmall")
        b:SetScript("OnClick", buttonOnClick)
        b:SetScript("OnEnter", showButtonTooltip)
        b:SetScript("OnLeave", hideTooltip)
        row.buttons[i] = b
        prev = b
    end

    row.info = row:CreateFontString(nil, "ARTWORK", "GameFontHighlightSmall")
    row.info:SetPoint("RIGHT", row, "RIGHT", -(3 * (BTN_W + 2) + 8), 0)
    row.info:SetWidth(190)
    row.info:SetJustifyH("RIGHT")
    row.info:SetWordWrap(false)

    row.name = row:CreateFontString(nil, "ARTWORK", "GameFontHighlightSmall")
    row.name:SetPoint("LEFT", row.icon, "RIGHT", 4, 0)
    row.name:SetPoint("RIGHT", row.info, "LEFT", -6, 0)
    row.name:SetJustifyH("LEFT")
    row.name:SetWordWrap(false)

    row:SetScript("OnClick", rowOnClick)
    row:SetScript("OnEnter", rowOnEnter)
    row:SetScript("OnLeave", rowOnLeave)
    row.created = true
end

local function setButton(row, i, text, enabled, tip, onClick)
    local b = row.buttons[i]
    if not text then
        b:Hide()
        return
    end
    b:SetText(text)
    b.tip = tip
    b.onClick = onClick
    if enabled then b:Enable() else b:Disable() end
    b:Show()
end

local function groupInfo(g, children)
    local cod = g.hasCOD and (" " .. color(L["COD"], "ff4040")) or ""
    if g.isMoney then
        return fmt("%s  %s  %s", moneyText(g.money), count(g.mails, "mail"), daysText(g.soonest)) .. cod
    end
    return fmt("%s  %s  %s", color(g.qty, "ffffff"), count(g.stacks, "stack") .. " / " .. count(g.mails, "mail"), daysText(g.soonest)) .. cod
end

local function mailInfo(g)
    local parts = {}
    if g.stacks > 0 then parts[#parts + 1] = count(g.stacks, "item") end
    if g.money > 0 then parts[#parts + 1] = moneyText(g.money) end
    parts[#parts + 1] = daysText(g.soonest)
    local s = table.concat(parts, "  ")
    if g.hasCOD then s = s .. " " .. color(L["COD"], "ff4040") end
    return s
end

local function senderInfo(g)
    local parts = {}
    if g.stacks > 0 then parts[#parts + 1] = count(g.stacks, "item") end
    if g.money > 0 then parts[#parts + 1] = moneyText(g.money) end
    parts[#parts + 1] = count(g.mails, "mail")
    parts[#parts + 1] = daysText(g.soonest)
    local s = table.concat(parts, "  ")
    if g.hasCOD then s = s .. " " .. color(L["COD"], "ff4040") end
    return s
end

local function initRow(row, data)
    if not row.created then createRow(row) end
    row.data = data
    local child = data.kind == "child"
    local g = data.group
    row.arrow:ClearAllPoints()
    row.arrow:SetPoint("LEFT", row, "LEFT", 4 + ((child and not data.flat) and INDENT or 0), 0)

    if child then
        local e = data.entry
        row.arrow:Hide()
        row.bg:SetColorTexture(0, 0, 0, 0)
        row.check:SetChecked(checked[e] and true or false)
        row.icon:SetTexture(e.texture)
        row.name:SetText(e.itemLink or L["Cash"])
        local cod = isCOD(e) and (" " .. color(L["COD"], "ff4040")) or ""
        if e.money then
            row.info:SetText(fmt("%s  %s  %s", moneyText(e.money), e.sender or "", daysText(e.daysLeft)) .. cod)
        elseif data.view == "mail" then
            row.info:SetText(fmt("x%s", tostring(e.qty or 1)) .. cod)
        elseif data.view == "sender" then
            row.info:SetText(fmt("x%s  %s", tostring(e.qty or 1), daysText(e.daysLeft)) .. cod)
        else
            row.info:SetText(fmt("x%s  %s  %s", tostring(e.qty or 1), e.sender or "", daysText(e.daysLeft)) .. cod)
        end
        setButton(row, 1, L["Take"], true, isCOD(e) and fmt(L["Cash on delivery: you will be asked to confirm paying %s."], GetCoinTextureString(e.cod)) or L["Take this item."],
                function() takeEntries({ e }) end)
        if data.view == "mail" then
            setButton(row, 2)
            setButton(row, 3)
        else
            setButton(row, 2, L["Return"], e.returnable, L["Return the mail containing this item to its sender."],
                    function() returnMail(e) end)
            setButton(row, 3, L["Delete"], e.wasReturned, L["Delete the mail containing this item (returned mail only)."],
                    function() deleteMail(e) end)
        end
        return
    end

    row.arrow:Show()
    row.arrow:SetTexture(isExpanded(g, data.view) and "Interface\\Buttons\\UI-MinusButton-Up" or "Interface\\Buttons\\UI-PlusButton-Up")
    row.bg:SetColorTexture(1, 1, 1, 0.06)
    row.check:SetChecked(allSelected(data.children))

    if data.kind == "mail" then
        local first = g.children[1]
        local icon = "Interface\\Icons\\INV_Letter_15"
        for _, e in ipairs(g.children) do
            if e.attachment then icon = e.texture break end
        end
        row.icon:SetTexture(icon)
        row.name:SetText(fmt("%s  %s", color(g.sender or "", "ffd200"), g.label or ""))
        row.info:SetText(mailInfo(g))
        setButton(row, 1, L["Take"], true, g.hasCOD and fmt(L["Cash on delivery: you will be asked to confirm paying %s."], GetCoinTextureString((codTotal(g.children)))) or L["Take everything in this mail."],
                function() takeEntries(g.children) end)
        setButton(row, 2, L["Return"], g.returnable, L["Return this mail to its sender."],
                function() returnMail(first) end)
        setButton(row, 3, L["Delete"], g.wasReturned, L["Delete this mail (returned mail only)."],
                function() deleteMail(first) end)
        return
    end

    if g.isSender then
        row.icon:SetTexture(g.texture)
        row.name:SetText(color(g.label ~= "" and g.label or UNKNOWN, "ffd200"))
        row.info:SetText(senderInfo(g))
        setButton(row, 1, L["Take"], #data.children > 0, L["Take everything from this sender."],
                function() takeEntries(data.children) end)
        setButton(row, 2)
        setButton(row, 3)
        return
    end

    -- item / gold group
    row.icon:SetTexture(g.texture)
    row.name:SetText(g.isMoney and L["Gold"] or (g.link or g.label or ""))
    row.info:SetText(groupInfo(g, data.children))
    local list = takeable(data.children)
    setButton(row, 1, L["Take"], #data.children > 0, g.isMoney and L["Take all gold in this list."] or L["Take all of this item."],
            function() takeEntries(data.children) end)
    if g.isMoney then
        setButton(row, 2)
    else
        setButton(row, 2, L["Take..."], #list > 0, L["Take a specific amount. Whole stacks are taken, as close to the amount as possible."],
                function(b) openAmount(g, data.children, b) end)
    end
    setButton(row, 3)
end

--[[----------------------------------------------------------------------------
Window
------------------------------------------------------------------------------]]
local function updateFooter()
    if not frame then return end
    local f = frame
    f.goldText:SetText(fmt("%s: %s", L["Gold"], moneyText(S.inboxCash or 0)))
    if (S.inboxCash or 0) > 0 then f.takeGold:Enable() else f.takeGold:Disable() end
    if (S.numExpiredMails or 0) > 0 then f.takeExpired:Enable() else f.takeExpired:Disable() end
    if next(selected) then
        f.takeSelected:Enable()
        f.clearSelected:Enable()
    else
        f.takeSelected:Disable()
        f.clearSelected:Disable()
    end
    local shown, total = S.numMailsShown or 0, S.numMailsTotal or 0
    local status = fmt(L["Mails: %d"], shown)
    if total > shown then
        status = status .. " " .. color(fmt(L["(+%d on server)"], total - shown), "ffd200")
    end
    status = status .. "   " .. fmt(L["Free bag slots: %d"], ns.freeBagSlots and ns.freeBagSlots() or 0)
    f.status:SetText(status)
    if S.takeAllInProgress then
        f.progress:SetText(L["Working"] .. spinnerText[1 + math.fmod(S.fetchCount or 0, #spinnerText)])
        f.cancel:Show()
    else
        f.progress:SetText("")
        f.cancel:Hide()
    end
end

function refreshList()
    if not frame then return end
    local p = profile()
    frame.viewMenu:GenerateMenu()
    frame.category:GenerateMenu()
    local rows = buildRows()
    frame.empty:SetShown(#rows == 0)
    scrollBox:SetDataProvider(CreateDataProvider(rows), ScrollBoxConstants.RetainScrollPosition)
    updateFooter()
end

local function anchorFrame()
    local mailFrame, isTSM = MagicUtil:GetMailFrame()
    if isTSM and mailFrame then return mailFrame end
    if OpenMailFrame and OpenMailFrame:IsShown() then return OpenMailFrame end
    if MailFrame and MailFrame:GetRight() then return MailFrame end
end

local function position()
    local p = profile()
    frame:SetScale(p.scale or 1)
    local anchor = anchorFrame()
    local size = p.modernSize
    local w, h = FRAME_W, nil
    if size then
        w, h = size.w, size.h
    elseif anchor and anchor:GetHeight() and anchor:GetHeight() > 0 then
        h = anchor:GetHeight() * anchor:GetEffectiveScale() / frame:GetEffectiveScale()
    end
    frame:SetSize(math.max(w or FRAME_W, minW), math.max(h or 440, MIN_H))
    if frame.moved then return end
    frame:ClearAllPoints()
    if p.freePosition and p.modernPos then
        local pos = p.modernPos
        frame:SetPoint(pos.point, UIParent, pos.relPoint, pos.x, pos.y)
    elseif anchor then
        frame:SetPoint("TOPLEFT", anchor, "TOPRIGHT", 5, 0)
    else
        frame:SetPoint("CENTER", UIParent, "CENTER")
    end
end

-- width is the minimum; the button grows to fit translated text
local function footerButton(parent, text, width, tip, onClick)
    local b = CreateFrame("Button", nil, parent, "UIPanelButtonTemplate")
    b:SetText(text)
    b:SetSize(math.max(width, math.ceil(b:GetTextWidth()) + 24), 22)
    b.tip = tip
    b:SetScript("OnClick", onClick)
    b:SetScript("OnEnter", showButtonTooltip)
    b:SetScript("OnLeave", hideTooltip)
    return b
end

local VIEWS = { "item", "mail", "sender", "none" }
local VIEW_LABEL = { item = L["Item"], mail = L["Mail"], sender = L["Sender"], none = L["None"] }
local SORTS = { "default", "name", "qty", "expiry", "sender" }
local SORT_LABEL = {
    default = L["Default"], name = L["Name"], qty = L["Quantity"],
    expiry = L["Expiry"], sender = L["Sender"],
}

local function isView(v)
    local cur = profile().view
    if not VIEW_LABEL[cur] then cur = "item" end
    return cur == v
end

local function setView(v)
    profile().view = v
    refreshList()
end

local function isSort(v)
    local cur = profile().sortBy
    if not SORT_LABEL[cur] then cur = "default" end
    return cur == v
end

local function setSort(v)
    profile().sortBy = v
    refreshList()
end

local function setCategory(cat)
    profile().category = cat
    refreshList()
end

local function isCategory(cat)
    local cur = profile().category
    if CATEGORY_LABEL[cur] == nil then cur = "all" end
    return cur == cat
end

local function expandAll(value)
    local view = profile().view
    for _, g in ipairs(ns.buildGroups(view, profile().sortBy)) do
        setExpanded(g, view, value)
    end
    refreshList()
end

-- widest row button label in this locale, so "Take..." / "Return" etc. fit
local function measureRowButtons(parent)
    local fs = parent:CreateFontString(nil, "ARTWORK", "GameFontNormalSmall")
    local w = 0
    for _, text in ipairs({ L["Take"], L["Take..."], L["Return"], L["Delete"] }) do
        fs:SetText(text)
        w = math.max(w, fs:GetStringWidth())
    end
    fs:Hide()
    BTN_W = math.max(BTN_W, math.ceil(w) + 16)
end

-- dropdown width for its longest label: at least 110, at most 150 (longer text is truncated)
local function fitDropdown(dd, labels)
    local w = 0
    for _, text in pairs(labels) do
        dd.Text:SetText(text)
        w = math.max(w, dd.Text:GetUnboundedStringWidth())
    end
    dd:SetWidth(math.min(150, math.max(110, math.ceil(w) + 40)))
end

local function createFrame()
    local f = CreateFrame("Frame", "BulkMailInboxFrame", UIParent, "ButtonFrameTemplate")
    ButtonFrameTemplate_HidePortrait(f)
    measureRowButtons(f)
    f:SetFrameStrata("HIGH")
    f:SetToplevel(true)
    f:SetClampedToScreen(true)
    f:EnableMouse(true)
    f:SetMovable(true)
    f:SetResizable(true)
    f:RegisterForDrag("LeftButton")
    f:SetScript("OnDragStart", f.StartMoving)
    f:SetScript("OnDragStop", function()
        f:StopMovingOrSizing()
        f.moved = true
        if profile().freePosition then
            local point, _, relPoint, x, y = f:GetPoint()
            profile().modernPos = { point = point, relPoint = relPoint, x = x, y = y }
        end
    end)

    local title = L["Bulk Mail Inbox"]
    if f.SetTitle then
        f:SetTitle(title)
    else
        local t = f.TitleText or (f.TitleContainer and f.TitleContainer.TitleText)
        if t then t:SetText(title) end
    end
    if f.CloseButton then
        f.CloseButton:SetScript("OnClick", function() mod:HideInboxGUI() end)
    end

    -- toolbar
    local search = CreateFrame("EditBox", "BulkMailInboxFrameSearch", f, "SearchBoxTemplate")
    search:SetSize(150, 20)
    search:SetPoint("TOPLEFT", f, "TOPLEFT", 16, -30)
    search:SetAutoFocus(false)
    search:HookScript("OnTextChanged", function(eb)
        local text = (eb:GetText() or ""):lower()
        if text == (S.filterText or "") then return end
        -- stop taking when the filter changes, or we might take things we didn't mean to
        mod:SmartCancelTimer('BMI_takeAll')
        S.takeAllInProgress = false
        ns.updateSpinner()
        S.filterText = text
        wipe(selected)
        wipe(checked)
        mod:RefreshInboxGUI()
    end)
    f.search = search

    local viewMenu = CreateFrame("DropdownButton", nil, f, "WowStyle1DropdownTemplate")
    fitDropdown(viewMenu, VIEW_LABEL)
    viewMenu:SetPoint("LEFT", search, "RIGHT", 10, 0)
    viewMenu:SetupMenu(function(_, root)
        root:CreateTitle(L["Group by"])
        for _, v in ipairs(VIEWS) do
            root:CreateRadio(VIEW_LABEL[v], isView, setView, v)
        end
        root:CreateDivider()
        root:CreateTitle(L["Sort by"])
        for _, v in ipairs(SORTS) do
            root:CreateRadio(SORT_LABEL[v], isSort, setSort, v)
        end
    end)
    -- both sections have a selection; show the grouping, plus the sort when it isn't the default
    viewMenu:SetSelectionText(function()
        local p = profile()
        local text = VIEW_LABEL[p.view] or VIEW_LABEL.item
        if SORT_LABEL[p.sortBy] and p.sortBy ~= "default" then
            text = text .. ", " .. SORT_LABEL[p.sortBy]
        end
        return text
    end)
    f.viewMenu = viewMenu

    local category = CreateFrame("DropdownButton", nil, f, "WowStyle1DropdownTemplate")
    fitDropdown(category, CATEGORY_LABEL)
    category:SetPoint("LEFT", viewMenu, "RIGHT", 8, 0)
    category:SetupMenu(function(_, root)
        for _, c in ipairs(CATEGORIES) do
            local radio = root:CreateRadio(CATEGORY_LABEL[c], isCategory, setCategory, c)
            -- keep the current choice clickable so it never looks stuck
            if c ~= "all" and not catCounts[c] and not isCategory(c) then
                radio:SetEnabled(false)
            end
        end
    end)
    f.category = category

    f.viewMenu, f.categoryMenu = viewMenu, category
    local expand = footerButton(f, "+", 24, L["Expand all"], function() expandAll(true) end)
    expand:SetPoint("LEFT", category, "RIGHT", 8, 0)
    local collapse = footerButton(f, "-", 24, L["Collapse all"], function() expandAll(false) end)
    collapse:SetPoint("LEFT", expand, "RIGHT", 2, 0)

    local legacy = footerButton(f, L["Classic"], 64, L["Switch to the classic inbox list."], function() mod:SwitchInboxUI("legacy") end)
    legacy:SetPoint("TOPRIGHT", f, "TOPRIGHT", -12, -30)
    f.expand, f.collapse, f.legacy = expand, collapse, legacy

    -- list
    f.Inset:ClearAllPoints()
    f.Inset:SetPoint("TOPLEFT", f, "TOPLEFT", 8, -58)
    f.Inset:SetPoint("BOTTOMRIGHT", f, "BOTTOMRIGHT", -8, 56)

    scrollBox = CreateFrame("Frame", nil, f.Inset, "WowScrollBoxList")
    scrollBox:SetPoint("TOPLEFT", f.Inset, "TOPLEFT", 4, -4)
    scrollBox:SetPoint("BOTTOMRIGHT", f.Inset, "BOTTOMRIGHT", -20, 4)
    local bar = CreateFrame("EventFrame", nil, f.Inset, "MinimalScrollBar")
    bar:SetPoint("TOPLEFT", scrollBox, "TOPRIGHT", 6, 0)
    bar:SetPoint("BOTTOMLEFT", scrollBox, "BOTTOMRIGHT", 6, 0)
    local view = CreateScrollBoxListLinearView()
    view:SetElementExtent(ROW_H)
    view:SetElementInitializer("Button", initRow)
    ScrollUtil.InitScrollBoxListWithScrollBar(scrollBox, bar, view)

    f.empty = f.Inset:CreateFontString(nil, "ARTWORK", "GameFontDisable")
    f.empty:SetPoint("CENTER")
    f.empty:SetText(L["No items"])

    -- footer
    f.goldText = f:CreateFontString(nil, "ARTWORK", "GameFontHighlight")
    f.goldText:SetPoint("BOTTOMLEFT", f, "BOTTOMLEFT", 14, 36)
    f.takeGold = footerButton(f, L["Take Gold"], 90, L["Take all money from the mailbox. If the search filter is used,\nmoney will only be taken from mails which the search term."], function() ns.takeAll(true) end)
    f.takeGold:SetPoint("LEFT", f.goldText, "RIGHT", 8, 0)
    f.takeExpired = footerButton(f, L["Take Expired"], 100, L["Take all items from expired and cancelled auctions."], function() ns.takeExpired() end)
    f.takeExpired:SetPoint("LEFT", f.takeGold, "RIGHT", 2, 0)

    f.clearSelected = footerButton(f, L["Clear"], 64, L["Clear the list of selected items."], function() wipe(selected) wipe(checked) refreshList() end)
    f.clearSelected:SetPoint("BOTTOMRIGHT", f, "BOTTOMRIGHT", -10, 30)
    f.takeSelected = footerButton(f, L["Take Selected"], 110, L["Take all selected items from the mailbox."], takeSelected)
    f.takeSelected:SetPoint("RIGHT", f.clearSelected, "LEFT", -2, 0)
    f.takeAll = footerButton(f, L["Take All"], 90, L["Take all items from the mailbox. If the search filter is used,\nonly items matching the search term will be taken."], function() ns.takeAll() end)
    f.takeAll:SetPoint("RIGHT", f.takeSelected, "LEFT", -2, 0)

    f.status = f:CreateFontString(nil, "ARTWORK", "GameFontHighlightSmall")
    f.status:SetPoint("BOTTOMLEFT", f, "BOTTOMLEFT", 14, 12)
    f.status:SetJustifyH("LEFT")

    f.cancel = footerButton(f, CANCEL, 70, L["Cancel taking items from the inbox."], function()
        S.takeAllInProgress = nil
        updateFooter()
    end)
    f.cancel:SetPoint("BOTTOMRIGHT", f, "BOTTOMRIGHT", -26, 6)
    f.progress = f:CreateFontString(nil, "ARTWORK", "GameFontNormal")
    f.progress:SetPoint("RIGHT", f.cancel, "LEFT", -6, 0)
    f.progress:SetWidth(80)
    f.progress:SetJustifyH("LEFT")

    -- Minimum width: whatever the toolbar, footer and rows need in this locale.
    -- Gold text is measured with a large amount so it doesn't run into the buttons.
    f.goldText:SetText(fmt("%s: %s", L["Gold"], moneyText(99999 * 10000 + 9999)))
    local goldW = f.goldText:GetStringWidth()
    f.goldText:SetText("")
    local toolbarW = 16 + search:GetWidth() + 10 + viewMenu:GetWidth() + 8 + category:GetWidth()
        + 8 + expand:GetWidth() + 2 + collapse:GetWidth() + 10 + legacy:GetWidth() + 12
    local footerW = 14 + goldW + 8 + f.takeGold:GetWidth() + 2 + f.takeExpired:GetWidth() + 16
        + f.takeAll:GetWidth() + 2 + f.takeSelected:GetWidth() + 2 + f.clearSelected:GetWidth() + 10
    -- check + icon + some name + info + three buttons + scrollbar and insets
    local rowW = 60 + 140 + 190 + 3 * (BTN_W + 2) + 8 + 40
    minW = math.ceil(math.max(MIN_W, toolbarW, footerW, rowW))
    if f.SetResizeBounds then
        f:SetResizeBounds(minW, MIN_H)
    elseif f.SetMinResize then
        f:SetMinResize(minW, MIN_H)
    end

    -- resize grip
    local grip = CreateFrame("Button", nil, f)
    grip:SetSize(16, 16)
    grip:SetPoint("BOTTOMRIGHT", f, "BOTTOMRIGHT", -2, 2)
    grip:SetNormalTexture("Interface\\ChatFrame\\UI-ChatIM-SizeGrabber-Up")
    grip:SetHighlightTexture("Interface\\ChatFrame\\UI-ChatIM-SizeGrabber-Highlight")
    grip:SetPushedTexture("Interface\\ChatFrame\\UI-ChatIM-SizeGrabber-Down")
    grip:SetScript("OnMouseDown", function() f:StartSizing("BOTTOMRIGHT") end)
    grip:SetScript("OnMouseUp", function()
        f:StopMovingOrSizing()
        profile().modernSize = { w = f:GetWidth(), h = f:GetHeight() }
        -- StartSizing can re-anchor the frame; keep the docked position
        if not f.moved then position() end
    end)

    f:SetScript("OnHide", function()
        if amountFrame then amountFrame:Hide() end
        if mod.inboxGUI == f then mod.inboxGUI = nil end
    end)
    f:Hide()
    frame = f
end

--[[----------------------------------------------------------------------------
Modern window interface
------------------------------------------------------------------------------]]
local Modern = {}

function Modern:Show()
    if not mod.db.char.inboxUI then return end
    -- If inbox was empty on open and GUI isn't shown yet, suppress until mail arrives
    if mod._suppressEmptyShow and not mod.inboxGUI then return end
    if not next(inboxCache) then inboxCacheBuild() end
    if not frame then createFrame() end
    mod.inboxGUI = frame
    if frame.search:GetText() ~= (S.filterText or "") and not frame.search:HasFocus() then
        frame.search:SetText(S.filterText or "")
    end
    position()
    if not frame:IsShown() then
        -- start every visit to the mailbox unfiltered
        profile().category = "all"
    end
    frame:Show()
    refreshList()
end

function Modern:Hide()
    if S.takeAllInProgress and ns.dbg then ns.dbg("run stopped: inbox window hidden") end
    mod:SmartCancelTimer('BMI_takeAll')
    mod:SmartCancelTimer('BMI_TakeNextItem')
    mod:SmartCancelTimer('BMI_RefreshInboxGUI')
    -- the timers driving a take run are gone, so the run is over
    S.takeAllInProgress = false
    if frame then
        frame.moved = nil
        frame:Hide()
    end
    if amountFrame then amountFrame:Hide() end
    mod.inboxGUI = nil
    mod._wantGui = nil
end

function Modern:Refresh(resetMoved)
    ns.updateSpinner()
    mod:SmartCancelTimer('BMI_RefreshInboxGUI')
    if not mod.db.char.inboxUI then return end
    inboxCacheBuild()
    if frame and frame:IsShown() and mod.inboxGUI == frame then
        if resetMoved then frame.moved = nil end
        position()
        refreshList()
    end
end

--[[----------------------------------------------------------------------------
Dispatch between the legacy and modern windows. Core, hooks and timers call
these methods by name, so they pick up the active style at call time.
------------------------------------------------------------------------------]]
local legacyShow = mod.ShowInboxGUI
local legacyHide = mod.HideInboxGUI
local legacyRefresh = mod.RefreshInboxGUI
local legacyOpenMailFrameChanged = mod.OnOpenMailFrameChanged
local legacySpinner = ns.updateSpinner

local function useModern()
    return mod.db and mod.db.profile.uiStyle == "modern"
end

function mod:ShowInboxGUI(...)
    if useModern() then return Modern:Show() end
    return legacyShow(self, ...)
end

function mod:HideInboxGUI(...)
    if useModern() then return Modern:Hide() end
    return legacyHide(self, ...)
end

function mod:RefreshInboxGUI(...)
    if useModern() then return Modern:Refresh(...) end
    return legacyRefresh(self, ...)
end

function mod:OnOpenMailFrameChanged(...)
    if useModern() then
        if frame and frame:IsShown() and not frame.moved then position() end
        return
    end
    return legacyOpenMailFrameChanged(self, ...)
end

ns.updateSpinner = function()
    legacySpinner()
    if frame and frame:IsShown() then updateFooter() end
end

-- A take run reports every action the server confirmed: take it off the list
-- right away. No inbox scan, so this is cheap enough to do per action; the
-- periodic full refresh corrects any drift.
ns.onActionDone = function(a)
    if not (useModern() and frame and frame:IsShown() and mod.inboxGUI == frame) then return end
    if ns.cacheRemove(a) then refreshList() end
end

-- Switch between "legacy" and "modern", keeping the window open if it was.
function mod:SwitchInboxUI(style)
    if style == mod.db.profile.uiStyle then return end
    local wasShown = mod.inboxGUI ~= nil
    mod:HideInboxGUI()
    mod.db.profile.uiStyle = style
    -- they've found it, no need for the first-time callout
    if style == "modern" then mod.db.global.modernTipSeen = true end
    if wasShown then mod:ShowInboxGUI() end
end

-- The visible top-level inbox frame, for addons that anchor next to it
-- (BulkMail2's send queue). nil when hidden.
function mod:GetAnchorFrame()
    local gui = mod.inboxGUI
    if not gui or not gui:IsShown() then return nil end
    if not useModern() and mod._toolbar and mod._toolbar:IsShown() then
        return mod._toolbar
    end
    return gui
end
