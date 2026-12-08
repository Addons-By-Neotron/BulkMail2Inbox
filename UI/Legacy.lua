local _, ns = ...
local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox
local L = mod.L
local S = ns.state
local inboxCache = ns.inboxCache
local markTable = ns.markTable
local inboxCacheBuild = ns.inboxCacheBuild
local takeAll = ns.takeAll
local color = ns.color

local media  = LibStub("LibSharedMedia-3.0")
local abacus = LibStub("LibAbacus-3.0")
local QTIP   = LibStub("LibQTip-1.0")
local MagicUtil = LibStub("LibMagicUtil-1.0")

local fmt = string.format
local issecretvalue = issecretvalue or function() return false end
local GetCoinTextureString = GetCoinTextureString or (C_CurrencyInfo and C_CurrencyInfo.GetCoinTextureString)

local spinnerText = { "Working   ", "Working.  ", "Working.. ", "Working..." }

local _lastCount = -1
local function _updateSpinner()
    local spinner = mod._toolbar and mod._toolbar.spinner
    if not spinner or (S.takeAllInProgress and S.fetchCount == _lastCount) then return end
    _lastCount = S.fetchCount
    local isVisible = mod.buttons.Cancel:IsVisible()
    if S.takeAllInProgress then
        spinner:SetText(spinnerText[1+math.fmod(S.fetchCount, #spinnerText)]);
        if not isVisible then
            mod.buttons.Cancel:Show()
        end
    elseif isVisible then
        mod.buttons.Cancel:Hide()
        spinner:SetText("")
    end
end
ns.updateSpinner = _updateSpinner

-- Inbox Items Tablet
local function highlightSameMailItems(index, ...)
    if self.db.char.altDel and IsAltKeyDown() or self.db.char.ctrlRet and IsControlKeyDown() then
        for i = 1, select('#', ...) do
            local row = select(i, ...)
            if row.col6 and row.col6:GetText() == index then
                row.highlight:Show()
            end
        end
    end
end

local function unhighlightSameMailItems(index, ...)
    for i = 1, select('#', ...) do
        local row = select(i, ...)
        if row.col6 and row.col6:GetText() == index then
            row.highlight:Hide()
        end
    end
end

--[[----------------------------------------------------------------------------
QTip GUI
------------------------------------------------------------------------------]]
-- For pagination
local startPage = 0

local function _closeHelpTooltip(parentFrame)
    if mod.helpTooltip and mod.helpTooltip.owner == parentFrame then
        mod.helpTooltip.owner = nil
        QTIP:Release(mod.helpTooltip)
        mod.helpTooltip = nil
    end
end

local function _openHelpTooltip(parentFrame, header, text)
    if self.db.profile.disableTooltips then return end
    local tooltip = mod.helpTooltip or QTIP:Acquire("BulkMailInboxHelpTooltip")
    mod.helpTooltip = tooltip
    tooltip:Clear()

    tooltip.owner = parentFrame
    tooltip:SetColumnLayout(1, "LEFT")
    tooltip:AddHeader(header)
    tooltip:AddLine(color(text, "ffd200"))
    tooltip:SmartAnchorTo(parentFrame)
    tooltip:SetClampedToScreen(true)
    tooltip:Show()
end

local function _addTooltipToFrame(frame, header, text)
    frame:SetScript("OnEnter", function(self) _openHelpTooltip(self, header, text) end)
    frame:SetScript("OnLeave", _closeHelpTooltip)
end


local function _addIndentedCell(tooltip, text, indentation, func, arg)
    local y, x = tooltip:AddLine()
    tooltip:SetCell(y, x, text, tooltip:GetFont(), "LEFT", 1, nil, indentation)
    if func then
        tooltip:SetLineScript(y, "OnMouseUp", func, arg)
    end
    return y, x
end

local function _addColspanCell(tooltip, text, colspan, func, arg, y)
    y = y or tooltip:AddLine()
    tooltip:SetCell(y, 1, text, tooltip:GetFont(), "LEFT", colspan)
    if func then
        tooltip:SetLineScript(y, "OnMouseUp", func, true)
    else
        tooltip:SetLineScript(y, "OnMouseUp", nil)
    end
    return y
end

function mod:HideInboxGUI()
    mod:SmartCancelTimer('BMI_takeAll')
    mod:SmartCancelTimer('BMI_TakeNextItem')
    mod:SmartCancelTimer('BMI_RefreshInboxGUI')
    -- the timers driving a take run are gone, so the run is over
    S.takeAllInProgress = false

    if mod._toolbar then
        mod._toolbar:Hide()
        mod._toolbar:SetParent(nil)
    end

    if mod.tooltipShowing then
        mod.tooltipShowing = nil
        mod:UnregisterEvent("MODIFIER_STATE_CHANGED")
    end

    local tooltip = mod.inboxGUI
    if tooltip then
        mod.inboxGUI = nil
        tooltip:EnableMouse(false)
        tooltip:SetScript("OnDragStart", nil)
        tooltip:SetScript("OnDragStop", nil)
        tooltip:SetMovable(false)
        tooltip:RegisterForDrag()
        tooltip:SetFrameStrata("TOOLTIP")
        tooltip.moved = nil
        tooltip:SetScale(GameTooltip:GetScale())
        -- LibQTip pools frames across addons: hand it back without keyboard
        -- capture so another addon's tooltip can't swallow keys.
        tooltip:SetScript("OnKeyDown", nil)
        tooltip:SetScript("OnKeyUp", nil)
        if not InCombatLockdown() then
            tooltip:SetPropagateKeyboardInput(true)
            tooltip:EnableKeyboard(false)
        end
        QTIP:Release(tooltip)
    end
    mod._wantGui = nil
end

function mod:RefreshInboxGUI(resetMoved)
    _updateSpinner()
    mod:SmartCancelTimer('BMI_RefreshInboxGUI')
    if not mod.db.char.inboxUI then return end
    inboxCacheBuild()
    if mod.inboxGUI then
        if resetMoved then
            mod.inboxGUI.moved = nil
            mod._matchMailRows = nil

        end
        -- Rebuild it since it's visible
        mod:ShowInboxGUI()
    end
end


local function _onLeaveFunc(frame, info)
    if mod.tooltipShowing == frame then
        GameTooltip:Hide()
        mod.tooltipShowing = nil
        mod:UnregisterEvent("MODIFIER_STATE_CHANGED")
    end
end

local function _toggleCompareItem()
    if IsShiftKeyDown() then
        GameTooltip_ShowCompareItem()
    else
        -- There appears to be no other way. Sigh.
        if ( GameTooltip.shoppingTooltips ) then
            for _, frame in pairs(GameTooltip.shoppingTooltips) do
                frame:Hide()
            end
        end
        GameTooltip.comparing = false
    end
end

local function _onEnterFunc(frame, info)  -- contributed by bigzero
    mod.tooltipShowing = frame
    GameTooltip:SetOwner(frame, 'ANCHOR_BOTTOMRIGHT', 0, 0)
    if info.index and info.attachment and GetInboxItem(info.index, info.attachment) then
        GameTooltip:SetInboxItem(info.index, info.attachment)
    end
    if IsShiftKeyDown() then
        GameTooltip_ShowCompareItem()
    end
    if info.money and not issecretvalue(info.money) then
        GameTooltip:AddLine(ENCLOSED_MONEY..": "..GetCoinTextureString(info.money), "", 1, 1, 1)
    end
    if (info.cod or 0) > 0 and not issecretvalue(info.cod) then
        GameTooltip:AddLine(COD_AMOUNT..": "..GetCoinTextureString(info.cod), "", 1, 1, 1)
    end
    GameTooltip:Show()
    -- Toggle the comparison tooltip when shift is pressed/released while hovering.
    -- Uses the event rather than key scripts so no frame needs keyboard input.
    mod:RegisterEvent("MODIFIER_STATE_CHANGED", _toggleCompareItem)
end

local function _createButton(title, parent, onclick, anchorTo, xoffset, tooltipHeader, tooltipText)
    local buttons = mod.buttons or {}
    mod.buttons = buttons

    local button = CreateFrame("Button", nil, parent, "UIPanelButtonTemplate")
    button:SetText(title)
    button:SetWidth(25)
    button:SetHeight(20)
    button:SetScript("OnClick", onclick)
    buttons[title] = button
    button:SetPoint("RIGHT", anchorTo, "LEFT", xoffset, 0)
    _addTooltipToFrame(button, tooltipHeader, tooltipText)
    return button
end

-- One-time callout above the "UI" button advertising the modern window
local modernTip

local function _dismissModernTip()
    mod.db.global.modernTipSeen = true
    if modernTip then modernTip:Hide() end
end

local function _showModernTip()
    if mod.db.global.modernTipSeen then return end
    local anchor = mod.buttons and mod.buttons.UI
    if not anchor then return end
    if not modernTip then
        local template = (TooltipBackdropTemplateMixin and "TooltipBackdropTemplate") or (BackdropTemplateMixin and "BackdropTemplate")
        local f = CreateFrame("Frame", nil, mod._toolbar, template)
        f:SetSize(240, 96)
        f:SetClampedToScreen(true)
        f:EnableMouse(true)
        if f.SetBackdrop and not TooltipBackdropTemplateMixin then
            f:SetBackdrop(GameTooltip:GetBackdrop())
            f:SetBackdropColor(GameTooltip:GetBackdropColor())
        end
        if f.NineSlice then
            f.NineSlice:SetBorderColor(1, 0.82, 0)
        elseif f.SetBackdropBorderColor then
            f:SetBackdropBorderColor(1, 0.82, 0)
        end

        local title = f:CreateFontString(nil, "ARTWORK", "GameFontNormal")
        title:SetPoint("TOPLEFT", 10, -10)
        title:SetPoint("TOPRIGHT", -10, -10)
        title:SetJustifyH("LEFT")
        title:SetText(L["New: Modern inbox window"])

        local text = f:CreateFontString(nil, "ARTWORK", "GameFontHighlightSmall")
        text:SetPoint("TOPLEFT", title, "BOTTOMLEFT", 0, -4)
        text:SetPoint("TOPRIGHT", title, "BOTTOMRIGHT", 0, -4)
        text:SetJustifyH("LEFT")
        text:SetText(L["Items grouped and combined, take a specific amount, scrolling instead of pages. Click UI to try it; the Classic button switches back."])

        local try = CreateFrame("Button", nil, f, "UIPanelButtonTemplate")
        try:SetSize(80, 20)
        try:SetPoint("BOTTOMRIGHT", f, "BOTTOM", -2, 8)
        try:SetText(L["Try it"])
        try:SetScript("OnClick", function()
            _dismissModernTip()
            mod:SwitchInboxUI("modern")
        end)

        local later = CreateFrame("Button", nil, f, "UIPanelButtonTemplate")
        later:SetSize(80, 20)
        later:SetPoint("BOTTOMLEFT", f, "BOTTOM", 2, 8)
        later:SetText(L["Not now"])
        later:SetScript("OnClick", _dismissModernTip)

        f:SetScript("OnShow", function(self)
            local h = 10 + title:GetStringHeight() + 4 + text:GetStringHeight() + 8 + 20 + 8
            self:SetHeight(h)
        end)
        modernTip = f
    end
    modernTip:SetFrameStrata("FULLSCREEN_DIALOG")
    modernTip:ClearAllPoints()
    modernTip:SetPoint("BOTTOM", anchor, "TOP", 0, 8)
    modernTip:Show()
end

local function _createOrAttachSearchBar(tooltip)
    local toolbar = mod._toolbar
    if not toolbar then
        local template = (TooltipBackdropTemplateMixin and "TooltipBackdropTemplate") or (BackdropTemplateMixin and "BackdropTemplate")

        toolbar = CreateFrame("Frame", nil, UIParent, template)
        toolbar:SetHeight(49)

        local closeButton =  CreateFrame("Button", "BulkMailInboxToolbarCloseButton", toolbar, "UIPanelCloseButton")
        closeButton:SetPoint("TOPRIGHT", toolbar, "TOPRIGHT", 0, 0)
        closeButton:SetScript("OnClick", function() mod:HideInboxGUI() end)
        _addTooltipToFrame(closeButton, L["Close"], L["Close the window and stop taking items from the inbox."])

        local nextButton = CreateFrame("Button", nil, toolbar)
        nextButton:SetNormalTexture([[Interface\Buttons\UI-SpellbookIcon-NextPage-Up]])
        nextButton:SetPushedTexture([[Interface\Buttons\UI-SpellbookIcon-NextPage-Down]])
        nextButton:SetDisabledTexture([[Interface\Buttons\UI-SpellbookIcon-NextPage-Disabled]])
        nextButton:SetHighlightTexture([[Interface\Buttons\UI-Common-MouseHilight]], "ADD")
        nextButton:SetPoint("TOP", closeButton, "BOTTOM", 0, 9)
        nextButton:SetScript("OnClick", function() startPage = startPage + 1 mod:ShowInboxGUI() end)
        nextButton:SetWidth(25)
        nextButton:SetHeight(25)
        _addTooltipToFrame(nextButton, L["Next Page"], L["Go to the next page of items."])

        local prevButton = CreateFrame("Button", nil, toolbar)
        prevButton:SetNormalTexture([[Interface\Buttons\UI-SpellbookIcon-PrevPage-Up]])
        prevButton:SetPushedTexture([[Interface\Buttons\UI-SpellbookIcon-PrevPage-Down]])
        prevButton:SetDisabledTexture([[Interface\Buttons\UI-SpellbookIcon-PrevPage-Disabled]])
        prevButton:SetHighlightTexture([[Interface\Buttons\UI-Common-MouseHilight]], "ADD")
        prevButton:SetPoint("RIGHT", nextButton, "LEFT", 0, 0)
        prevButton:SetScript("OnClick", function() startPage = startPage - 1 mod:ShowInboxGUI() end)
        prevButton:SetWidth(25)
        prevButton:SetHeight(25)
        _addTooltipToFrame(prevButton, L["Previous Page"], L["Go to the previous page of items."])

        local pageText = toolbar:CreateFontString(nil, nil, "GameFontNormalSmall")
        pageText:SetTextColor(1,210/255.0,0,1)
        pageText:SetPoint("RIGHT", prevButton, "LEFT", 0, 0)
        toolbar.pageText = pageText

        local itemText = toolbar:CreateFontString(nil, nil, "GameFontNormalSmall")
        itemText:SetTextColor(1,210/255.0,0,1)
        itemText:SetPoint("TOPRIGHT", pageText, "TOPLEFT", 0, 0)
        itemText:SetPoint("BOTTOMRIGHT", pageText, "BOTTOMLEFT", 0, 0)
        itemText:SetPoint("LEFT", toolbar, "LEFT", 5, 0)
        itemText:SetJustifyH("LEFT")
        toolbar.itemText = itemText


        local button = _createButton("CS", toolbar, function() wipe(markTable) self:RefreshInboxGUI() end, closeButton, -2,
                L["Clear Selected"], L["Clear the list of selected items."])
        button = _createButton("TS", toolbar, function() takeAll(false, true) end, button, -2,
                L["Take Selected"], L["Take all selected items from the mailbox."])
        button = _createButton("TC", toolbar, function() takeAll(true) end, button, -2,
                L["Take Cash"], L["Take all money from the mailbox. If the search filter is used,\nmoney will only be taken from mails which the search term."])
        button = _createButton("TE", toolbar, function() ns.takeExpired() end, button, -2,
                L["Take Expired"], L["Take all items from expired and cancelled auctions."])
        button = _createButton("TA", toolbar, function() takeAll() end, button, -2,
                L["Take All"], L["Take all items from the mailbox. If the search filter is used,\nonly items matching the search term will be taken."])
        button = _createButton("UI", toolbar, function() _dismissModernTip() mod:SwitchInboxUI("modern") end, button, -2,
                L["Modern View"], L["Switch to the modern inbox window."])

        mod.buttons.prev = prevButton
        mod.buttons.next = nextButton
        mod.buttons.close = closeButton

        local editBox = CreateFrame("EditBox", "BulkMailInboxSearchFilterEditBox", toolbar, "InputBoxTemplate")
        editBox:SetWidth(100)
        editBox:SetHeight(30)
        editBox:SetScript("OnTextChanged",
                function()
                    -- stop taking items when search terms change or we might
                    -- end up taking stuff we didn't mean to take
                    mod:SmartCancelTimer('BMI_takeAll')
                    S.takeAllInProgress = false
                    _updateSpinner()
                    S.filterText = editBox:GetText():lower()
                    wipe(markTable)
                    mod:RefreshInboxGUI()
                end)

        editBox:SetScript("OnEscapePressed", editBox.ClearFocus)
        editBox:SetScript("OnEnterPressed", editBox.ClearFocus)

        editBox:SetAutoFocus(false)
        editBox:SetPoint("RIGHT", button, "LEFT", -10, 0)
        _addTooltipToFrame(editBox, L["Search"], L["Filter the inbox display to items matching the term entered here.\nTake All and Take Cash actions are limited to items matching the inbox filter."])


        local text = toolbar:CreateFontString(nil, nil, "GameFontNormal")
        text:SetTextColor(1,210/255.0,0,1)
        text:SetText(L["Search"]..": ")
        text:SetPoint("RIGHT", editBox, "LEFT", -5, 0)



        local spinner = toolbar:CreateFontString(nil, nil, "GameFontNormal")
        spinner:SetTextColor(1,210/255.0,0,1)
        spinner:SetText("")
        spinner:SetPoint("TOPLEFT", text, "BOTTOMLEFT", 0, -10)
        spinner:SetJustifyH("RIGHT")
        toolbar.spinner = spinner

        local cancelButton =  CreateFrame("Button", "BulkMailInboxToolbarCancelButton", toolbar, "UIPanelCloseButton")
        cancelButton:SetPoint("RIGHT", spinner, "LEFT", 0, 0)
        cancelButton:SetScript("OnClick", function(self) S.takeAllInProgress = nil end)
        _addTooltipToFrame(cancelButton, L["Cancel"], L["Cancel taking items from the inbox."])
        mod.buttons.Cancel = cancelButton

        local titleText = toolbar:CreateFontString(nil, nil, "GameTooltipHeaderText")
        titleText:SetTextColor(1,210/255.0,0,1)
        titleText:SetText(L["Bulk Mail Inbox"])
        titleText:SetPoint("TOPRIGHT", text, "TOPLEFT", -5, 0)
        titleText:SetPoint("BOTTOMRIGHT", text, "BOTTOMLEFT", -5, 0)
        titleText:SetPoint("LEFT", toolbar, "LEFT", 5, 0)
        toolbar.titleText = titleText


        if TooltipBackdropTemplateMixin then
            tooltip.layoutType = GameTooltip.layoutType
            if GameTooltip.layoutType then
                tooltip.NineSlice:SetCenterColor(GameTooltip.NineSlice:GetCenterColor())
                tooltip.NineSlice:SetBorderColor(GameTooltip.NineSlice:GetBorderColor())
            end
        else
            local backdrop = GameTooltip:GetBackdrop()

            tooltip:SetBackdrop(backdrop)

            if backdrop then
                tooltip:SetBackdropColor(GameTooltip:GetBackdropColor())
                tooltip:SetBackdropBorderColor(GameTooltip:GetBackdropBorderColor())
            end
        end


        toolbar:EnableMouse(true)
        toolbar:RegisterForDrag("LeftButton")
        toolbar:SetMovable(true)
        mod._toolbar = toolbar
        mod._toolbarEditBox = editBox
    end

    toolbar:SetScript("OnDragStart", function() tooltip:StartMoving() end)
    toolbar:SetScript("OnDragStop", function() tooltip.moved = true tooltip:StopMovingOrSizing() end)

    toolbar:ClearAllPoints()
    toolbar:SetParent(tooltip)

    toolbar:SetPoint("BOTTOMLEFT", tooltip, "TOPLEFT", 0, -4)
    toolbar:SetPoint("BOTTOMRIGHT", tooltip, "TOPRIGHT", 0, -4)

    toolbar:Show()
end



-- This adds the header info, and next prev buttons if needed
local function _addHeaderAndNavigation(tooltip, totalRows, firstRow, lastRow)
    local y
    mod._toolbar.itemText:SetText(fmt(L["Inbox Items (%d mails, %s)"], GetInboxNumItems(), abacus:FormatMoneyShort(S.inboxCash)))
    if firstRow and lastRow then
        mod._toolbar.pageText:SetText(fmt(L["Item %d-%d of %d"], firstRow, lastRow, totalRows))

        if startPage > 0 then
            mod.buttons.prev:Enable()
        else
            mod.buttons.prev:Disable()
        end

        if lastRow < totalRows then
            mod.buttons.next:Enable()
        else
            mod.buttons.next:Disable()
        end
    else
        mod.buttons.next:Disable()
        mod.buttons.prev:Disable()
        if totalRows > 0 then
            mod._toolbar.pageText:SetText(fmt(L["Item %d-%d"], 1, #inboxCache))
        else
            mod._toolbar.pageText:SetText("")
        end
    end

    local sel = function(str, col)
        return color(str, col == mod.db.char.sortField and "ffff7f" or "ffffff")
    end
    y = tooltip:AddLine("", sel(L["Items (Inbox click actions apply)"], 1), sel(L["Qty."], 2), sel(L["Returnable"], 3), sel(L["Sender"], 4), sel(L["TTL"], 5), sel(L["Mail #"], 6))
    local setSortFieldFunc = function(obj, field)
        if mod.db.char.sortField == field then
            mod.db.char.sortReversed = not mod.db.char.sortReversed and true or nil
        else
            mod.db.char.sortReversed = nil
            mod.db.char.sortField = field
        end
        self:RefreshInboxGUI()
    end
    for i = 1,6 do
        tooltip:SetCellScript(y, i+1, "OnMouseUp", setSortFieldFunc, i)
    end
    tooltip:AddSeparator(2)
end

function mod:AdjustSizeAndPosition(tooltip)

    local scale = mod.db.profile.scale

    tooltip:SetScale(scale)
    if not tooltip.moved then
        -- this is needed to get the correct height for some reason.
        tooltip:ClearAllPoints()
        tooltip:SetPoint("TOP", UIParent, "TOP", 0, 0)
    end
    local barHeight = mod._toolbar:GetHeight()*scale
    local sizeMode = not mod.db.profile.freePosition and mod.db.profile.sizeMode or "page"
    local mailFrameH
    if sizeMode == "match" or sizeMode == "max" then
        local mailFrame = MagicUtil:GetMailFrame()
        if mailFrame and mailFrame:GetHeight() and mailFrame:GetHeight() > 0 then
            mailFrameH = (mailFrame:GetHeight() - mod._toolbar:GetHeight()) / scale
        end
    end

    if sizeMode == "max" and mailFrameH then
        tooltip:UpdateScrolling(mailFrameH)
    else
        local uiHeight = UIParent:GetHeight()
        tooltip:UpdateScrolling((uiHeight - barHeight + 10) / scale)
    end

    -- Only adjust point if user hasn't moved manually. This puts it lined up with the mail window
    -- or in the middle of the screen it's too large to fit from the top of the mail window and down
    mod:RepositionTooltip(tooltip, scale, barHeight)

    -- Match mode: set exact height to mail frame
    if sizeMode == "match" and mailFrameH then
        tooltip:SetHeight(mailFrameH)
    end
end

function mod:RepositionTooltip(tooltip, scale, barHeight)
    if not tooltip or tooltip.moved then return end
    -- Free positioning: restore saved position, or fall through to normal anchoring
    if mod.db.profile.freePosition and mod.db.profile.savedPos then
        local saved = mod.db.profile.savedPos
        tooltip:ClearAllPoints()
        tooltip:SetPoint(saved.point, UIParent, saved.relPoint, saved.x, saved.y)
        return
    end
    local mailFrame, isTSM = MagicUtil:GetMailFrame()
    -- Offset down by toolbar height so the toolbar (anchored above the tooltip)
    -- aligns with the top of the mail frame
    local toolbarOffset = mod._toolbar and mod._toolbar:GetHeight() or 0
    tooltip:ClearAllPoints()
    if isTSM then
        tooltip:SetPoint("TOPLEFT", mailFrame, "TOPRIGHT", 5, -toolbarOffset)
    elseif OpenMailFrame and OpenMailFrame:IsShown() then
        tooltip:SetPoint("TOPLEFT", OpenMailFrame, "TOPRIGHT", 5, -toolbarOffset)
    elseif MailFrame and MailFrame:GetRight() then
        tooltip:SetPoint("TOPLEFT", MailFrame, "TOPRIGHT", 5, -toolbarOffset)
    else
        tooltip:SetPoint("TOP", UIParent, "TOP", 0, -toolbarOffset)
    end
end

-- Update the clickability state of all buttons that toggle state
local function _updateButtonStates(tooltip)
    local hasMarked = next(markTable)
    local markColor = hasMarked and "ffd200" or "7f7f7f"

    if hasMarked then
        mod.buttons.CS:Enable()
        mod.buttons.TS:Enable()
    else
        mod.buttons.CS:Disable()
        mod.buttons.TS:Disable()
    end
    if S.inboxCash > 0 then
        mod.buttons.TC:Enable()
    else
        mod.buttons.TC:Disable()
    end
    if (S.numExpiredMails or 0) > 0 then
        mod.buttons.TE:Enable()
    else
        mod.buttons.TE:Disable()
    end

    mod.cells.takeSelected = _addColspanCell(tooltip, color(L["Take Selected"], markColor), 2, hasMarked and function() takeAll(false, true) end, nil, mod.cells.takeSelected)
    mod.cells.clearSelected = _addColspanCell(tooltip, color(L["Clear Selected"], markColor), 2, hasMarked and function() wipe(markTable) self:RefreshInboxGUI() end, nil, mod.cells.clearSelected)

    -- Re-set this or the tooltip freaks out.
    mod:AdjustSizeAndPosition(tooltip)
end


function mod:ShowInboxGUI()
    if not mod.db.char.inboxUI then return end
    -- If inbox was empty on open and GUI isn't shown yet, suppress until mail arrives
    if mod._suppressEmptyShow and not mod.inboxGUI then return end
    if not inboxCache or not next(inboxCache) then
        inboxCacheBuild()
    end

    local tooltip = mod.inboxGUI

    local refocus = false
    local cursorpos = 0
    if mod._toolbarEditBox and mod._toolbarEditBox:HasFocus() then
        refocus = true
        cursorpos = mod._toolbarEditBox:GetCursorPosition()
    end

    if not tooltip then
        tooltip = QTIP:Acquire("BulkMailInboxGUI")
        if tooltip.SetScrollStep then
            tooltip:SetScrollStep(100)
        end
        tooltip:EnableMouse(true)
        tooltip:SetScript("OnDragStart", tooltip.StartMoving)
        tooltip:SetScript("OnDragStop", function()
            tooltip.moved = true
            tooltip:StopMovingOrSizing()
            if mod.db.profile.freePosition then
                local point, _, relPoint, x, y = tooltip:GetPoint()
                mod.db.profile.savedPos = { point = point, relPoint = relPoint, x = x, y = y }
            end
        end)
        tooltip:RegisterForDrag("LeftButton")
        tooltip:SetMovable(true)
        tooltip:SetColumnLayout(7, "LEFT", "LEFT", "CENTER", "CENTER", "CENTER", "CENTER", "CENTER")
        tooltip:EnableMouseWheel(true)
        local baseOnMouseWheel = getmetatable(tooltip).__index.GetScript and tooltip:GetScript("OnMouseWheel")
        tooltip:SetScript("OnMouseWheel", function(self, delta)
            if IsShiftKeyDown() then
                if delta > 0 and startPage > 0 then
                    startPage = startPage - 1
                    mod:ShowInboxGUI()
                elseif delta < 0 then
                    startPage = startPage + 1
                    mod:ShowInboxGUI()
                end
                return
            end
            if baseOnMouseWheel then
                baseOnMouseWheel(self, delta)
            end
        end)
        -- A/D page through the list, but only while the mouse is over the
        -- window; every other key (and A/D elsewhere) passes through to the
        -- game. Keyboard functions are restricted in combat, so do nothing then.
        if not InCombatLockdown() then
            tooltip:EnableKeyboard(true)
            tooltip:SetPropagateKeyboardInput(true)
        end
        tooltip:SetScript("OnKeyDown", function(self, key)
            if InCombatLockdown() then return end
            local page
            if self:IsMouseOver() and not IsModifierKeyDown() then
                if key == "A" and startPage > 0 then
                    page = -1
                elseif key == "D" and mod.buttons.next and mod.buttons.next:IsEnabled() then
                    page = 1
                end
            end
            self:SetPropagateKeyboardInput(not page)
            if page then
                startPage = startPage + page
                mod:ShowInboxGUI()
            end
        end)
        tooltip:SetScript("OnKeyUp", function(self)
            -- always rest in the pass-through state
            if not InCombatLockdown() then
                self:SetPropagateKeyboardInput(true)
            end
        end)
        mod.inboxGUI = tooltip
        startPage = 0
    else
        tooltip:Hide()
        tooltip:Clear()
    end

    local y

    local fontName = media:Fetch("font", mod.db.profile.font)

    local font = mod.font or CreateFont("BulkMailInboxFont")
    font:CopyFontObject(GameFontNormal)
    font:SetFont(fontName, mod.db.profile.fontSize, "")
    mod.font = font
    _createOrAttachSearchBar(tooltip)
    tooltip:SetFont(font)

    local markedColor = function(str, col)
        return color(str, col == mod.db.char.sortField and "ffff7f" or "ffd200")
    end
    local sizeMode = not mod.db.profile.freePosition and mod.db.profile.sizeMode or "page"
    local maxRows = mod.db.profile.pageSize
    if (sizeMode == "match" or sizeMode == "max") and mod.db.profile.autoPageSize then
        maxRows = mod._matchMailRows or 99999
    end
    if inboxCache and #inboxCache > 0 then
        local firstRow, lastRow
        local totalRows = #inboxCache
        if totalRows > maxRows then
            firstRow = maxRows * startPage + 1
            while firstRow > totalRows and startPage >= 0 do
                startPage = startPage - 1
                firstRow = maxRows * startPage + 1
            end
            lastRow = math.min(firstRow + maxRows - 1, totalRows)
            _addHeaderAndNavigation(tooltip, totalRows, firstRow, lastRow)
        else
            startPage = 0
            firstRow = 1
            lastRow = totalRows
            _addHeaderAndNavigation(tooltip, totalRows)
        end
        for i = firstRow, lastRow do
            local info = inboxCache[i]
            local isMarked = markTable[info.bmid]
            local itemText = info.itemLink or L["Cash"]
            if info.texture then
                itemText = fmt("|T%s:18|t%s", info.texture, itemText)
            end
            y = tooltip:AddLine("",
                    itemText,
                    markedColor(info.money and not issecretvalue(info.money) and abacus:FormatMoneyFull(info.money) or info.qty, 2),
                    markedColor(info.returnable and L["Yes"] or L["No"], 3),
                    markedColor(info.sender, 4),
                    markedColor(fmt("%0.1f", info.daysLeft), 5),
                    markedColor(info.index, 6))
            if isMarked then
                tooltip:SetLineColor(y, 1, 1, 1, 0.3)
            end
            tooltip:SetCell(y, 1, isMarked and [[|TInterface\Buttons\UI-CheckBox-Check:18|t]] or [[|TInterface\Buttons\UI-CheckBox-Up:18|t]], nil,  "RIGHT", 1, nil, 0, 0, 18, 15)

            tooltip:SetLineScript(y, "OnMouseUp", function(frame, line)
                if IsAltKeyDown() and not IsShiftKeyDown() and not IsControlKeyDown() then
                    -- Alt-click: select/deselect all items of the same type
                    local link = info.itemLink
                    if link then
                        -- Determine new state: if this item is unmarked, select all; otherwise deselect all
                        local newState = not markTable[info.bmid] and true or nil
                        for _, entry in ipairs(inboxCache) do
                            if entry.itemLink == link then
                                markTable[entry.bmid] = newState
                            end
                        end
                        self:ShowInboxGUI()
                    end
                elseif not IsModifierKeyDown() then
                    if info.bmid then
                        markTable[info.bmid] = not markTable[info.bmid] and true or nil
                        tooltip:SetCell(line, 1, markTable[info.bmid]
                                and [[|TInterface\Buttons\UI-CheckBox-Check:18|t]] or [[|TInterface\Buttons\UI-CheckBox-Up:18|t]], nil,  "RIGHT", 1, nil, 0, 0, 18, 15)
                        if markTable[info.bmid] then
                            tooltip:SetLineColor(line, 1, 1, 1, 0.3)
                        else
                            tooltip:SetLineColor(line, 1, 1, 1, 0.0)
                        end

                        _updateButtonStates(tooltip)
                    end
                elseif info.index and info.attachment then
                    mod:InboxFrame_OnClick(nil, info.index, info.attachment)
                elseif info.index and info.money then
                    mod:InboxFrame_OnClick(nil, info.index, info.money)
                end
            end, y)
            tooltip:SetLineScript(y, "OnEnter", _onEnterFunc, info)
            tooltip:SetLineScript(y, "OnLeave", _onLeaveFunc, info)
        end
    else
        _addHeaderAndNavigation(tooltip, 0)
        tooltip:AddLine(" ", L["No items"])
    end
    tooltip:AddLine(" ")

    local cells = mod.cells or {}
    wipe(cells)
    mod.cells = cells

    _addColspanCell(tooltip, color(L["Take All"], "ffd200"), 7, function() takeAll() end)
    _addColspanCell(tooltip, color(L["Take Cash"], S.inboxCash > 0 and "ffd200" or "7f7f7f"), 7, S.inboxCash > 0 and function() takeAll(true) end)
    local hasExpired = (S.numExpiredMails or 0) > 0
    _addColspanCell(tooltip, color(L["Take Expired"], hasExpired and "ffd200" or "7f7f7f"), 7, hasExpired and function() ns.takeExpired() end)
    _updateButtonStates(tooltip)
    _addColspanCell(tooltip, color(L["Close"], "ffd200"), 7, mod.HideInboxGUI, mod)

    tooltip:AddSeparator(1)
    _addColspanCell(tooltip, color(L["Click - Select/deselect item"], "ffffff"), 7)
    _addColspanCell(tooltip, color(L["Alt-click - Select/deselect all of same item"], "ffffff"), 7)
    if self.db.char.shiftTake then
        _addColspanCell(tooltip, color(L["Shift-click - Take item"], "ffffff"), 7)
    end
    if self.db.char.ctrlRet then
        _addColspanCell(tooltip, color(L["Ctrl-click - Return mail"], "ffffff"), 7)
    end
    if self.db.char.altDel then
        _addColspanCell(tooltip, color(L["Alt-click - Delete mail (returned only)"], "ffffff"), 7)
    end

    tooltip:SetFrameStrata("FULLSCREEN")

    -- Measure actual line heights to calculate how many rows fit in the mail frame
    if (sizeMode == "match" or sizeMode == "max") and not mod._matchMailRows then
        local mailFrame = MagicUtil:GetMailFrame()
        local numDataRows = inboxCache and #inboxCache or 0
        if mailFrame and mailFrame:GetHeight() and mailFrame:GetHeight() > 0 and numDataRows > 0 and tooltip.height then
            local toolbarH = mod._toolbar and mod._toolbar:GetHeight() or 0
            local availHeight = (mailFrame:GetHeight() - toolbarH) / mod.db.profile.scale
            local firstDataLine = tooltip.lines and tooltip.lines[3]
            local rowH = firstDataLine and firstDataLine.height or mod.db.profile.fontSize
            local vMargin = tooltip.cell_margin_v or 3
            local actualRowHeight = rowH + vMargin
            local totalOverhead = tooltip.height - numDataRows * actualRowHeight
            local fitRows = math.floor((availHeight - totalOverhead - 20) / actualRowHeight)
            if fitRows > 0 and fitRows < numDataRows then
                mod._matchMailRows = fitRows
                return self:ShowInboxGUI()
            elseif fitRows >= numDataRows then
                mod._matchMailRows = 99999
            end
        end
    end

    mod:AdjustSizeAndPosition(tooltip)

    tooltip:Show()
    _showModernTip()
    if refocus then
        mod._toolbarEditBox:SetFocus(true)
        mod._toolbarEditBox:HighlightText(0,0)
        mod._toolbarEditBox:SetCursorPosition(cursorpos)
    end
end
