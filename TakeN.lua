local _, ns = ...

--[[----------------------------------------------------------------------------
Take N: pick whole attachments (stacks) whose total is as close as possible to
a target amount. Attachments can't be split.

ns.selectStacks(stacks, n, mode)
  stacks: list of tables with .count (and optionally .daysLeft, .index)
  n:      target amount
  mode:   "atLeast" (default) smallest total >= n
          "atMost"  largest total <= n
          "nearest" closest total, ties go to the larger total
Returns: list of chosen stacks (a new table), their total.

Ties between selections with the same total: fewer stacks, then the
soonest-expiring stacks are taken first. Pure Lua, no game API (unit tested).
------------------------------------------------------------------------------]]

local INF = math.huge
local EXACT_LIMIT = 200000 -- amount x stacks above which full stacks are taken greedily

local function _soonestFirst(a, b)
    local da, db = a.daysLeft or 0, b.daysLeft or 0
    if da ~= db then return da < db end
    return (a.index or 0) > (b.index or 0)
end

local function _largestFirst(a, b)
    if a.count ~= b.count then return a.count > b.count end
    return _soonestFirst(a, b)
end

local function selectStacks(stacks, n, mode)
    mode = mode or "atLeast"
    local chosen, total = {}, 0
    local avail = {}
    local sum, maxW = 0, 0
    for _, s in ipairs(stacks) do
        if s.count and s.count > 0 then
            avail[#avail + 1] = s
            sum = sum + s.count
            if s.count > maxW then maxW = s.count end
        end
    end
    if not n or n <= 0 or #avail == 0 then return chosen, 0 end
    if sum <= n then
        table.sort(avail, _soonestFirst)
        return avail, sum
    end

    -- Greedy part (large requests only): take the largest stacks, in order,
    -- while far from the target, so the exact search below covers a few
    -- stacks' worth of amount instead of all of n. Stops at the first stack
    -- that would get too close, so smaller stacks are left to the exact part.
    -- Small requests are solved exactly.
    table.sort(avail, _largestFirst)
    local rest, r = {}, n
    local greedy = (n + maxW) * #avail > EXACT_LIMIT
    for _, s in ipairs(avail) do
        if greedy and r - s.count < 2 * maxW then greedy = false end
        if greedy then
            chosen[#chosen + 1] = s
            total = total + s.count
            r = r - s.count
        else
            rest[#rest + 1] = s
        end
    end

    -- Exact part: bounded knapsack over the distinct stack sizes left.
    -- best[s] = fewest stacks reaching exactly s.
    local bound = (mode == "atMost") and r or (r + maxW)
    local sizes, bySize = {}, {}
    for _, s in ipairs(rest) do
        local list = bySize[s.count]
        if not list then
            list = {}
            bySize[s.count] = list
            sizes[#sizes + 1] = s.count
        end
        list[#list + 1] = s
    end
    table.sort(sizes, function(a, b) return a > b end)

    local best = { [0] = 0 }
    for s = 1, bound do best[s] = INF end
    local used = {} -- used[g][s] = copies of size g used to reach s at layer g
    for g, w in ipairs(sizes) do
        local maxK = math.min(#bySize[w], math.floor(bound / w))
        local prev = best
        local cur, u = {}, {}
        for s = 0, bound do
            local b, bk = prev[s], 0
            for k = 1, maxK do
                local from = s - k * w
                if from < 0 then break end
                local c = prev[from] + k
                if c < b then b, bk = c, k end
            end
            cur[s], u[s] = b, bk
        end
        best = cur
        used[g] = u
    end

    -- Pick the target sum.
    local target
    if mode == "atMost" then
        for s = bound, 0, -1 do
            if best[s] < INF then target = s break end
        end
    elseif mode == "nearest" then
        local bestDist
        for s = 0, bound do
            if best[s] < INF then
                local d = math.abs(s - r)
                if not bestDist or d < bestDist or (d == bestDist and s > target) then
                    bestDist, target = d, s
                end
            end
        end
    else
        for s = r, bound do
            if best[s] < INF then target = s break end
        end
        if not target then -- can't reach r with what's left: take everything
            for _, s in ipairs(rest) do
                chosen[#chosen + 1] = s
                total = total + s.count
            end
            table.sort(chosen, _soonestFirst)
            return chosen, total
        end
    end

    -- Walk the layers back to find how many of each size to take.
    local s = target or 0
    for g = #sizes, 1, -1 do
        local k = used[g][s]
        if k > 0 then
            local w = sizes[g]
            local list = bySize[w]
            table.sort(list, _soonestFirst)
            for i = 1, k do
                chosen[#chosen + 1] = list[i]
                total = total + w
            end
            s = s - k * w
        end
    end
    table.sort(chosen, _soonestFirst)
    return chosen, total
end

ns.selectStacks = selectStacks
