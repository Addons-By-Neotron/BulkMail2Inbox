BulkMailInbox = LibStub("AceAddon-3.0"):NewAddon("BulkMailInbox", "AceConsole-3.0", "AceEvent-3.0", "AceTimer-3.0", "AceHook-3.0")

local mod, self, BulkMailInbox = BulkMailInbox, BulkMailInbox, BulkMailInbox

local _, ns = ...

-- Shared state between the addon files. Tables are created here (Core loads
-- first) so later files can keep local references to them.
local S = { inboxCash = 0, numInboxItems = 0, fetchCount = 0 }
ns.state = S
ns.inboxCache = {}
ns.markTable = {}
local inboxCache = ns.inboxCache

local VERSION = " @project-version@"

local LibStub = LibStub

local L        = LibStub("AceLocale-3.0"):GetLocale("BulkMailInbox", false)

BulkMailInbox.L = L

local media  = LibStub("LibSharedMedia-3.0")
local abacus = LibStub("LibAbacus-3.0")
local QTIP   = LibStub("LibQTip-1.0")
local AC     = LibStub("AceConfig-3.0")
local ACD    = LibStub("AceConfigDialog-3.0")
local DB     = LibStub("AceDB-3.0")
local LDB      = LibStub("LibDataBroker-1.1", true)
local LD       = LibStub("LibDropdown-1.0")
local MagicUtil = LibStub("LibMagicUtil-1.0")

local _G = _G
local fmt = string.format

--[[----------------------------------------------------------------------------
Setup
------------------------------------------------------------------------------]]
local function color(text, color)
    return fmt("|cff%s%s|r", color, text or "")
end

ns.color = color

function mod:OnInitialize()
    if not BulkMail3InboxDB and BulkMail2InboxDB and BulkMail2InboxDB.chars then
        BulkMail3InboxDB = { char = {} }
        for charname, data in pairs(BulkMail2InboxDB) do
            BulkMail3InboxDB.char[charname] = data
        end
    end
    -- New installs start with the modern window. Anyone who already has saved
    -- settings keeps the classic default, so an update never swaps their window.
    -- The flag is saved so the default stays modern for that install.
    local saved = BulkMail3InboxDB
    local modernDefault = saved == nil or (saved.global and saved.global.modernDefault) or false

    self.db = DB:New("BulkMail3InboxDB", {
        char = {
            altDel = false,
            ctrlRet = true,
            shiftTake = true,
            takeAll = true,
            inboxUI = true,
            takeStackable = true,
            reserveSlots = 1,
            sortField = 1,
        },
        profile = {
            disableTooltips = false,
            scale = 1.0,
            font = "Friz Quadrata TT",
            fontSize = 12,
            pageSize = 50,
            autoPageSize = true,
            sizeMode = "page",
            freePosition = false,
            savedPos = nil,
            uiStyle = modernDefault and "modern" or "legacy",
            view = "item",
            sortBy = "default",
            category = "all",
            takeNMode = "atLeast",
            expandedItems = {},
            modernPos = nil,
            modernSize = nil,
        },
        global = {
            modernTipSeen = false,
        },
    }, "Default")
    if modernDefault then
        self.db.global.modernDefault = true
        self.db.global.modernTipSeen = true   -- nothing to advertise
    end

    S.inboxCash = 0
    S.invFull = false

    self.opts = {
        type = 'group',
        args = {
            general = {
                type = 'group', inline = true, order = 1,
                name = L["General"],
                args = {
                    gui = {
                        name = L["Show Inbox GUI"], type = 'toggle',
                        desc = L["Show the Inbox Items GUI"],
                        get = function() return self.db.char.inboxUI end,
                        set = function(args,v) self.db.char.inboxUI = v self:RefreshInboxGUI() end,
                        order = 1,
                    },
                    uiStyle = {
                        name = L["Inbox Window"], type = 'select',
                        desc = L["Classic: the original list with pages. Modern: a scrolling window that groups items, with Item and Mail views and taking a specific amount."],
                        values = { legacy = L["Classic"], modern = L["Modern"] },
                        get = function() return self.db.profile.uiStyle end,
                        set = function(_, v) mod:SwitchInboxUI(v) end,
                        order = 2,
                    },
                    takeStackable = {
                        name = L["Always Take Stackable Items"], type = 'toggle',
                        desc = L["Continue taking partial stacks of stackable items even if the mailbox is full."],
                        get = function() return self.db.char.takeStackable end,
                        set = function(args,v) self.db.char.takeStackable = v end,
                        order = 3,
                    },
                    reserveSlots = {
                        name = L["Keep Free Bag Slots"], type = 'range',
                        desc = L["Stop taking items when only this many bag slots are free. Items that fit on an existing stack in your bags are still taken."],
                        min = 0, max = 10, step = 1,
                        get = function() return self.db.char.reserveSlots end,
                        set = function(args,v) self.db.char.reserveSlots = v end,
                        order = 4,
                    },
                    scale = {
                        type = "range",
                        name = L["GUI Scale"],
                        desc = L["Set the window scale of the Inbox GUI."],
                        min = 0.3, max = 3.0, step = 0.1,
                        set = function(_,val) mod.db.profile.scale = val mod:RefreshInboxGUI(true) end,
                        get = function() return mod.db.profile.scale end,
                        order = 5,
                    },
                    freePosition = {
                        name = L["Free Position"],
                        type = 'toggle',
                        desc = L["Disable automatic anchoring to the mail frame. The window will remember its position when dragged."],
                        get = function() return self.db.profile.freePosition end,
                        set = function(_, v)
                            self.db.profile.freePosition = v
                            if not v then
                                self.db.profile.savedPos = nil
                                self.db.profile.modernPos = nil
                                if mod.inboxGUI then
                                    mod.inboxGUI.moved = false
                                    mod:RefreshInboxGUI(true)
                                end
                            end
                        end,
                        order = 6,
                    },
                    disableTooltips = {
                        name = L["Disable Tooltips"], type = 'toggle',
                        desc = L["Disable the help tooltips for the toolbar buttons."],
                        get = function() return self.db.profile.disableTooltips end,
                        set = function(args,v) self.db.profile.disableTooltips = v end,
                        order = 7,
                    },
                },
            },
            clicks = {
                type = 'group', inline = true, order = 2,
                name = L["Inbox Clicks"],
                args = {
                    shifttake = {
                        name = L["Shift-click Take"], type = 'toggle',
                        desc = L["Enable Shift-click on inbox items to take them."],
                        get = function() return self.db.char.shiftTake end,
                        set = function(args,v) self.db.char.shiftTake = v end,
                        order = 1,
                    },
                    ctrlret = {
                        name = L["Ctrl-click Return"], type = 'toggle',
                        desc = L["Enable Ctrl-click on inbox items to return the mail in which they are contained."],
                        get = function() return self.db.char.ctrlRet end,
                        set = function(args,v) self.db.char.ctrlRet = v end,
                        order = 2,
                    },
                    altdel = {
                        name = L["Alt-click Delete"], type = 'toggle',
                        desc = L["Enable Alt-Click on inbox items to delete the mail in which they are contained."],
                        get = function() return self.db.char.altDel end,
                        set = function(args,v) self.db.char.altDel = v end,
                        order = 3,
                    },
                },
            },
            modern = {
                type = 'group', inline = true, order = 3,
                name = L["Modern Window"],
                args = {
                    takeNMode = {
                        name = L["Take Amount Mode"], type = 'select',
                        desc = L["How Take... picks whole stacks for the amount entered (modern window)."],
                        values = { atLeast = L["At least"], atMost = L["At most"], nearest = L["Nearest"] },
                        get = function() return self.db.profile.takeNMode end,
                        set = function(_, v) self.db.profile.takeNMode = v end,
                        order = 1,
                    },
                    resetModernSize = {
                        name = L["Reset Window Size"], type = 'execute',
                        desc = L["Size the modern window to the mail frame again."],
                        func = function() self.db.profile.modernSize = nil mod:RefreshInboxGUI(true) end,
                        order = 2,
                    },
                },
            },
            legacy = {
                type = 'group', inline = true, order = 4,
                name = L["Classic Window"],
                args = {
                    sizeMode = {
                        name = L["Window Size"],
                        type = 'select',
                        desc = L["How the window height is determined. Page Size uses fixed rows. Match sets height to mail frame. Max limits height to mail frame."],
                        values = {
                            page = L["Page Size"],
                            match = L["Match Mail Frame"],
                            max = L["Max Mail Frame"],
                        },
                        get = function() return self.db.profile.sizeMode end,
                        set = function(_, v) self.db.profile.sizeMode = v mod._matchMailRows = nil mod:RefreshInboxGUI(true) end,
                        disabled = function() return self.db.profile.freePosition end,
                        order = 1,
                    },
                    autoPageSize = {
                        name = L["Auto Page Size"],
                        type = 'toggle',
                        desc = L["Automatically calculate page size to fit the mail frame. When disabled, uses the configured page size. Only applies when Window Size is set to Match or Max."],
                        get = function() return self.db.profile.autoPageSize end,
                        set = function(_, v) self.db.profile.autoPageSize = v mod._matchMailRows = nil mod:RefreshInboxGUI(true) end,
                        disabled = function() return self.db.profile.freePosition or self.db.profile.sizeMode == "page" end,
                        order = 2,
                    },
                    pageSize = {
                        type = "range",
                        name = L["Page Size"],
                        desc = L["Maximum number of items to display per page."],
                        min = 10, max = 100, step = 1,
                        set = function(_,val) mod.db.profile.pageSize = val mod:RefreshInboxGUI(true) end,
                        get = function() return mod.db.profile.pageSize end,
                        order = 3,
                    },
                    font = {
                        type = "select",
                        dialogControl = "LSM30_Font",
                        name = L["Font"],
                        desc = L["Font used in the inbox list"],
                        values = AceGUIWidgetLSMlists.font,
                        set = function(_,key) mod.db.profile.font = key  mod:RefreshInboxGUI() end,
                        get = function() return mod.db.profile.font end,
                        order = 4,
                    },
                    fontsize = {
                        type = "range",
                        name = L["Font size"],
                        min = 6, max = 30, step = 1,
                        set = function(_,val) mod.db.profile.fontSize = val mod:RefreshInboxGUI() end,
                        get = function() return mod.db.profile.fontSize end,
                        order = 5,
                    },
                },
            },
        },
    }

    -- set up LDB, but only if the user doesn't have Bulk Mail already
    if LDB and not BulkMail then
        self.ldb =
        LDB:NewDataObject("BulkMailInbox",
                {
                    type =  "data source",
                    label = L["Bulk Mail Inbox"]..VERSION,
                    icon = [[Interface\Addons\BulkMail2Inbox\icon]],
                    tooltiptext = color(L["Bulk Mail Inbox"]..VERSION.."\n\n", "ffff00")..color(L["Hint:"].." "..L["Left click to open the config panel."].."\n"..
                            L["Right click to open the config menu."], "ffd200"),
                    OnClick = function(clickedframe, button)
                        if button == "RightButton" then
                            mod:OpenConfigMenu(clickedframe)
                        else
                            mod:ToggleConfigDialog()
                        end
                    end,
                })
    end

    self._mainConfig = self:OptReg(L["Bulk Mail Inbox"], self.opts,  { "bmi", "bulkmailinbox" })

    if BulkMail and BulkMail.opts then
        BulkMail.opts.args.inbox = { type = "group",
                                     handler = mod,
                                     name = L["Inbox"],
                                     desc = L["Bulk Mail Inbox Options"],
                                     args = BulkMailInbox.opts.args
        }
    end
end

function mod:OnEnable()
    self:RegisterEvent('MAIL_SHOW')
    self:RegisterEvent('MAIL_CLOSED')
    self:RegisterEvent('PLAYER_ENTERING_WORLD')
    self:RegisterEvent('UI_ERROR_MESSAGE')
    self:RegisterEvent('BAG_UPDATE_DELAYED')
    self:RegisterEvent('MAIL_SUCCESS', 'OnMailCommandEvent')
    self:RegisterEvent('MAIL_FAILED', 'OnMailCommandEvent')
    self:RegisterEvent('CLOSE_INBOX_ITEM', 'OnMailCommandEvent')
    self:RegisterEvent('MAIL_INBOX_UPDATE')
    if not _G.GetContainerItemInfo then
        self:RegisterEvent('PLAYER_INTERACTION_MANAGER_FRAME_HIDE')
    end
    -- Handle being LoD loaded while at the mailbox.
    -- Check both MailFrame (default UI) and the player interaction state
    -- (covers TSM or other addons that replace the mail frame).
    local atMailbox = MailFrame:IsVisible()
    if not atMailbox and C_PlayerInteractionManager and C_PlayerInteractionManager.IsInteractingWithNpcOfType then
        atMailbox = C_PlayerInteractionManager.IsInteractingWithNpcOfType(Enum.PlayerInteractionType.MailInfo)
    end
    if atMailbox then
        self:MAIL_SHOW()
        -- After reload, inbox data may not be available yet; force a
        -- server refresh so MAIL_INBOX_UPDATE fires and clears the
        -- _suppressEmptyShow flag once items are known.
        CheckInbox()
    end
end

function mod:OnDisable()
    self:UnregisterAllEvents()
end

------------------------------------------------------------------------------
-- Events
------------------------------------------------------------------------------
-- Whether any mail holds gold or items, read from the mail headers. Not from
-- inboxCache: that is narrowed by the search filter (which survives closing the
-- mailbox) and skips items whose info isn't loaded yet, so an empty cache would
-- keep the window suppressed for the whole visit.
local function inboxHasLoot()
    for i = 1, GetInboxNumItems() do
        local money, _, _, hasItem = select(5, GetInboxHeaderInfo(i))
        if (money and money ~= 0) or hasItem then return true end
    end
    return false
end

function mod:MAIL_SHOW()
    -- Allow TSM frame detection to re-scan (TSM may create its frame lazily)
    MagicUtil:ResetTSMFrameCache()

    if not self:IsHooked('CheckInbox') then
        self:SecureHook('CheckInbox', 'OnCheckInbox')
        self:SecureHook(GameTooltip, 'SetInboxItem')
        self:Hook('InboxFrame_OnClick', nil, true)
        self:SecureHookScript(MailFrameTab1, 'OnClick', 'ShowInboxGUI')
        self:SecureHookScript(MailFrameTab2, 'OnClick', 'HideInboxGUI')
        -- Reposition when OpenMailFrame is shown or hidden
        if OpenMailFrame then
            self:SecureHookScript(OpenMailFrame, 'OnShow', 'OnOpenMailFrameChanged')
            self:SecureHookScript(OpenMailFrame, 'OnHide', 'OnOpenMailFrameChanged')
        end
        -- Detect external mail operations (TSM, base UI "Open All", etc.)
        self:SecureHook('AutoLootMailItem', 'OnExternalMailAction')
        self:SecureHook('TakeInboxItem', 'OnExternalMailAction')
        self:SecureHook('TakeInboxMoney', 'OnExternalMailAction')
    end

    -- Don't show the GUI on initial open if there are no items or gold
    ns.inboxCacheBuild()
    mod._suppressEmptyShow = not inboxHasLoot()
    if not mod._suppressEmptyShow then
        self:ShowInboxGUI()
    end
    -- Watch for mail frame changes (e.g. TSM toggling between its UI and the default)
    mod._lastMailFrame = nil
    if not mod._mailFrameWatcher then
        mod._mailFrameWatcher = self:ScheduleRepeatingTimer("CheckMailFrameChanged", 0.2)
    end
end

-- The inbox is being asked for again (Blizzard does this after every take
-- while more mail waits on the server). The answer comes as MAIL_INBOX_UPDATE;
-- this only makes sure a refresh follows, without rebuilding the list per call.
function mod:OnCheckInbox()
    if S.takeAllInProgress then return end
    mod:SmartScheduleTimer('BMI_RefreshInboxGUI', false, "RefreshInboxGUI", 0.5)
end

function mod:CheckMailFrameChanged()
    local mailFrame, isTSM = MagicUtil:GetMailFrame()
    if mailFrame ~= mod._lastMailFrame then
        -- Don't commit the change while ShowInboxGUI is suppressed;
        -- we need this to re-trigger once the GUI can actually appear.
        if mod._suppressEmptyShow then return end
        mod._lastMailFrame = mailFrame
        mod._matchMailRows = nil
        if isTSM then
            -- TSM active: always show inbox alongside send queue
            self:ShowInboxGUI()
            -- Tell BulkMail2 to reposition send queue now that inbox is shown
            if BulkMail and BulkMail.sendQueueTooltip then
                BulkMail:ShowSendQueueGUI()
            end
        else
            -- Switching to normal UI: show inbox only if on Inbox tab
            if SendMailFrame and SendMailFrame:IsShown() then
                self:HideInboxGUI()
            else
                self:ShowInboxGUI()
            end
        end
    end
end

function mod:PLAYER_INTERACTION_MANAGER_FRAME_HIDE(_, type)
    if type == Enum.PlayerInteractionType.MailInfo then
        mod:MAIL_CLOSED()
    end
end

function mod:MAIL_CLOSED()
    S.takeAllInProgress = false
    mod._suppressEmptyShow = nil
    if mod._mailFrameWatcher then
        self:CancelTimer(mod._mailFrameWatcher)
        mod._mailFrameWatcher = nil
    end
    mod._lastMailFrame = nil
    self:HideInboxGUI()
    GameTooltip:Hide()
    self:UnhookAll()
end

BulkMailInbox.PLAYER_ENTERING_WORLD = BulkMailInbox.MAIL_CLOSED  -- MAIL_CLOSED doesn't get called if, for example, the player accepts a port with the mail window open

function mod:OnOpenMailFrameChanged()
    if mod.inboxGUI and not mod.inboxGUI.moved then
        mod:RepositionTooltip(mod.inboxGUI, mod.db.profile.scale, mod._toolbar and mod._toolbar:GetHeight() or 0)
    end
end

function mod:UI_ERROR_MESSAGE(event, type, msg)  -- prevent infinite loop when inventory is full
    if S.takeAllInProgress and ns.dbg then ns.dbg("error: %s", tostring(msg)) end
    if ns.onMailEvent then ns.onMailEvent("UI_ERROR_MESSAGE", msg) end
    if msg == ERR_INV_FULL then
        S.invFull = true
    end
end

-- Track external mail operations (TSM, base UI "Open All", etc.)
local lastExternalMailAction = 0

function mod:OnExternalMailAction()
    if not S.takeAllInProgress then
        lastExternalMailAction = GetTime()
    end
end


function mod:SmartCancelTimer(name)
    mod.timers = mod.timers or {}
    if mod.timers[name] then
        mod:CancelTimer(mod.timers[name], true)
        mod.timers[name] = nil
    end
end

function mod:SmartScheduleTimer(name, override, method, timeout, ...)
    mod.timers = mod.timers or {}
    if mod.timers[name] and override then
        mod:CancelTimer(mod.timers[name], true)
        mod.timers[name] = nil
    end
    if not mod.timers[name] then
        -- The handle is dropped when the timer fires, so mod.timers[name] is
        -- set exactly while the timer is pending.
        local n, args = select('#', ...), { ... }
        mod.timers[name] = mod:ScheduleTimer(function()
            mod.timers[name] = nil
            if type(method) == "string" then
                return mod[method](mod, unpack(args, 1, n))
            end
            return method(unpack(args, 1, n))
        end, timeout)
    end
end

function mod:OnMailCommandEvent(event, ...)
    if ns.onMailEvent then ns.onMailEvent(event, ...) end
end

function mod:MAIL_INBOX_UPDATE()
    if ns.onMailEvent then ns.onMailEvent("MAIL_INBOX_UPDATE") end
    if S.takeAllInProgress then return end

    -- Auto-show the GUI if mail with items/gold arrived while suppressed
    if mod._suppressEmptyShow then
        ns.inboxCacheBuild()
        if inboxHasLoot() then
            mod._suppressEmptyShow = nil
            if not mod.inboxGUI then
                local mf = MagicUtil:GetMailFrame()
                if mf and mf:IsVisible() then
                    mod:SmartScheduleTimer('BMI_RefreshInboxGUI', true, "ShowInboxGUI", 1.0)
                    return
                end
            end
        end
    end

    if (GetTime() - lastExternalMailAction) < 2.0 then
        -- External addon/UI is actively processing mail; use non-overriding
        -- timer so we refresh at ~2s intervals instead of on every event
        mod:SmartScheduleTimer('BMI_RefreshInboxGUI', false, "RefreshInboxGUI", 2.0)
    else
        -- Normal operation: coalesce rapid events into one refresh
        mod:SmartScheduleTimer('BMI_RefreshInboxGUI', true, "RefreshInboxGUI", 1.0)
    end
end

--[[----------------------------------------------------------------------------
Hooks
------------------------------------------------------------------------------]]
function mod:SetInboxItem(tooltip, index, attachment, ...)
    if S.takeAllInProgress then return end
    local money, _, _, _, _, wasReturned, _, canReply = select(5, GetInboxHeaderInfo(index))
    if self.db.char.shiftTake then tooltip:AddLine(L["Shift - Take Item"]) end
    if wasReturned then
        if self.db.char.altDel then
            tooltip:AddLine(L["Alt - Delete Containing Mail"])
        end
    elseif canReply and self.db.char.ctrlRet then
        tooltip:AddLine(L["Ctrl - Return Containing Mail"])
    end
end

function mod:InboxFrame_OnClick(parentself, index, attachment, ...)
    S.takeAllInProgress = false
    local _, _, _, _, money, cod, _, hasItem, _, wasReturned, _, canReply = GetInboxHeaderInfo(index)
    if self.db.char.shiftTake and IsShiftKeyDown() then
        if money > 0 then TakeInboxMoney(index)
        elseif cod > 0 then return
        elseif hasItem then TakeInboxItem(index, attachment) end
    elseif self.db.char.ctrlRet and IsControlKeyDown() and not wasReturned and canReply then ReturnInboxItem(index)
    elseif self.db.char.altDel and IsAltKeyDown() and wasReturned then DeleteInboxItem(index)
    elseif parentself and parentself:GetObjectType() == 'CheckButton' then self.hooks.InboxFrame_OnClick(parentself, index, ...) end
    mod:SmartScheduleTimer("BMI_RefreshInboxGUI", true, "RefreshInboxGUI", 0.1)
end

-- Convenience function for registering options tables
function mod:OptReg(optname, tbl, cmd)
    local regtable
    local configPanes = self.configPanes or {}
    self.configPanes = configPanes
    AC:RegisterOptionsTable(optname, tbl, cmd)
    if not BulkMail then
        -- Only add it to the UI if it's not already added to Bulk Mail
        regtable = ACD:AddToBlizOptions(optname, L["Bulk Mail Inbox"])
    end
    configPanes[#configPanes+1] = optname
    return regtable
end

function mod:OpenConfigMenu(parentframe)
    -- create the menu
    local frame = LD:OpenAce3Menu(mod.opts)

    -- Anchor the menu to the mouse
    frame:SetPoint("TOPLEFT", parentframe, "BOTTOMLEFT", 0, 0)
    frame:SetFrameLevel(parentframe:GetFrameLevel()+100)
end

function mod:ToggleConfigDialog()
    if mod._mainConfig then
        InterfaceOptionsFrame_OpenToCategory(mod._mainConfig)
    end
end
