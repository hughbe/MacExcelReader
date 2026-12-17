-- MAME autoboot script for `dumper excel-test run` (docs/Testing.md). The dumper puts a CONFIG table in front:
--   application  the startup application's name (Excel)
--   volume       the test disk's volume name
--   finder       where the Finder shows Excel's icon, to open it from there: { window, h, v } (the 64K ROM's Mac)
--   drive        the test disk's drive: 2, or 1 where it is also the startup disk (the 64K ROM's 400K disks)
--   colour       true on the Mac II, whose screen is the video card's, at the depth its PRAM sets
--   insert       the test disk's image, to put in the second drive once Excel has started (the Mac II's hard disk)
--   driver       Driver's file name
--   timeout      seconds of emulated time before giving up
--   auto_open    true when Excel runs Driver by itself as it opens it (Excel 1.5's Auto_Open)
--   captures     window titles to bring to the front and capture, in order
--   typing       formulas to type once Driver has finished, in order: { window = title, cell = "B2", text = "=A:B" }
-- It works through the Mac's own memory only: it posts key and mouse events into the Event Manager's queue (the
-- keyboard's microcontroller is not emulated), reads the window list and volume list from the low-memory globals, and copies
-- the screen buffer. Everything it does goes to result.txt in the working folder.

local cpu = manager.machine.devices[":maincpu"]
local mem = cpu.spaces["program"]

local log = io.open("result.txt", "w")
-- Whether Excel took each typed formula: "typed" or "refused", a tab, and the formula's number in CONFIG.typing.
local typed = io.open("typed.txt", "w")
local function say(text)
  log:write(text, "\n")
  log:flush()
end

local function now() return manager.machine.time:as_double() end

-- Low-memory globals (Inside Macintosh).
local SysEvtMask, SysEvtBuf, EventQueue, SysEvtCnt = 0x144, 0x146, 0x14A, 0x154
local Ticks, SFSaveDisk, VCBQHdr, ScrnBase, Mouse = 0x16A, 0x214, 0x356, 0x824, 0x830
local CurApName, WindowList, DAStrings = 0x910, 0x9D6, 0xAA0
local MTemp, RawMouse, CrsrNew, MBState = 0x828, 0x82C, 0x8CE, 0x172
local MainDevice = 0x8A4
local ScrapSize, ScrapHandle, ScrapCount = 0x960, 0x964, 0x968
local suspends = 0

-- TTY printing (`run --tty`): Excel writes to the serial port itself, with CTS handshaking, and the Mac's serial
-- driver sends nothing until an interrupt reports CTS changing. MAME's patch box on each port holds CTS deasserted
-- until Excel's driver enables CTS interrupts on that channel (WR15 bit 5), and raises it half a second later; every
-- byte written to the SCC's data registers goes to tty-printer.bin (channel B) or tty-modem.bin (channel A).
if CONFIG.tty then
  local ports = {
    [0xBFFFF8] = { name = "printer", data = 0xBFFFFC },
    [0xBFFFFA] = { name = "modem", data = 0xBFFFFE },
  }
  local byData = {}
  for control, port in pairs(ports) do
    port.cts = manager.machine.ioport.ports[":" .. port.name .. ":patch:CONF3"].fields["CTS Source (V.24 106)"]
    port.cts.user_value = 14
    port.pointer = 0
    port.out = io.open("tty-" .. port.name .. ".bin", "wb")
    byData[port.data] = port
  end

  TTY_TAP = mem:install_write_tap(0xA00000, 0xBFFFFF, "tty", function(offset, data, mask)
    local byte = data & 0xFF
    local port = ports[offset]
    if port then
      if port.pointer == 0 then
        -- WR0: the register the next write goes to, 8–15 with the Point High command.
        port.pointer = (byte & 0x07) + ((byte & 0x38) == 0x08 and 8 or 0)
      else
        if port.pointer == 15 and byte & 0x20 ~= 0 and not port.raiseAt then
          port.raiseAt = manager.machine.time.seconds + 0.5
        end
        port.pointer = 0
      end
    elseif byData[offset] then
      byData[offset].out:write(string.char(byte))
      byData[offset].out:flush()
    end
  end)
  TTY_CTS = emu.add_machine_frame_notifier(function()
    for _, port in pairs(ports) do
      if port.raiseAt and manager.machine.time.seconds >= port.raiseAt then
        port.cts.user_value = 13
        port.raiseAt = math.huge
      end
    end
  end)
end

local function r8(a) return mem:read_u8(a) end
local function r16(a) return mem:read_u16(a) end
local function r32(a) return mem:read_u32(a) end
local function s16(a) local v = r16(a) return v >= 0x8000 and v - 0x10000 or v end
local function pstring(a)
  local n, t = math.min(r8(a), 63), {}
  for i = 1, n do t[i] = string.char(r8(a + i)) end
  return table.concat(t)
end
local function handle_string(h)
  h = h & 0xFFFFFF
  if h == 0 or r32(h) & 0xFFFFFF == 0 then return "" end
  return pstring(r32(h) & 0xFFFFFF)
end

-- A window's port's origin: the top and left of its bitmap's bounds, in a colour port (portVersion's top two bits
-- set) those of its pixel map.
local function origin(w)
  if r16(w + 6) & 0xC000 == 0xC000 then
    local pm = r32(r32(w + 2) & 0xFFFFFF) & 0xFFFFFF
    return s16(pm + 6), s16(pm + 8)
  end
  return s16(w + 8), s16(w + 10)
end

-- The screen: its first byte, bytes per row, size and bits per pixel. The Mac Plus's is 512 × 342 at ScrnBase; the
-- Mac II's is the main device's pixel map, on the video card. In 24-bit mode the card in slot s is at $s00000, which
-- the Mac II maps to $Fs000000.
local function physical(a)
  a = a & 0xFFFFFF
  if a >= 0x900000 and a < 0xF00000 then return 0xF0000000 | ((a >> 20) << 24) | (a & 0xFFFFF) end
  return a
end
local function screen()
  if not CONFIG.colour then return { base = r32(ScrnBase) & 0xFFFFFF, row = 64, width = 512, height = 342, depth = 1 } end
  local device = r32(r32(MainDevice) & 0xFFFFFF) & 0xFFFFFF
  local pm = r32(r32(device + 22) & 0xFFFFFF) & 0xFFFFFF
  return { base = physical(r32(pm)), row = r16(pm + 4) & 0x3FFF, width = s16(pm + 12) - s16(pm + 8),
    height = s16(pm + 10) - s16(pm + 6), depth = r16(pm + 32), table = r32(r32(pm + 42) & 0xFFFFFF) & 0xFFFFFF }
end
-- Whether the screen's pixel at (x, y) is black: all its bits set, the last colour of the standard tables.
local function black(s, x, y)
  local bit = x * s.depth
  local byte = r8(s.base + y * s.row + (bit >> 3))
  local all = (1 << s.depth) - 1
  return (byte >> (8 - s.depth - (bit & 7))) & all == all
end

-- The front visible window that is a dialog (kind 2) or has a title: its kind, title, and record address. Excel's
-- own windows of kind 8 are skipped: the formula bar, which 1.00 leaves untitled and 1.5 titles with its font's
-- name ("Times"), and the Clipboard. Lists are walked at most 64 deep, in case memory is not yet set up.
local function front()
  local w = r32(WindowList) & 0xFFFFFF
  for _ = 1, 64 do
    if w == 0 then return nil end
    if r8(w + 110) ~= 0 and s16(w + 108) ~= 8 then
      local kind, title = s16(w + 108), handle_string(r32(w + 134))
      if kind == 2 or title ~= "" then return { address = w, kind = kind, title = title } end
    end
    w = r32(w + 144) & 0xFFFFFF
  end
  return nil
end

-- A dialog item's text: a control's own title when it is a control (kind 4 to 7), as the printer driver sets the
-- paper buttons' titles when its dialog opens, and otherwise the text in the item list.
local function item_text(p)
  local kind, length = r8(p + 12) & 0x7F, r8(p + 13)
  if kind >= 4 and kind <= 7 then
    local c = r32(p) & 0xFFFFFF
    if c ~= 0 and r32(c) & 0xFFFFFF ~= 0 then
      local title = pstring((r32(c) & 0xFFFFFF) + 40)
      if title ~= "" then return title end
    end
  end
  local t = {}
  for i = 0, length - 1 do t[#t + 1] = string.char(r8(p + 14 + i)) end
  return table.concat(t)
end

-- A dialog's text: its static-text and button items, and the ParamText strings an alert's "^0" stands for.
local function dialog_text(w)
  local parts = {}
  local items = r32(w + 156)
  if items ~= 0 and r32(items) ~= 0 then
    local p = r32(items) & 0xFFFFFF
    local count = s16(p) + 1
    p = p + 2
    for _ = 1, math.min(count, 64) do
      local kind, length = r8(p + 12) & 0x7F, r8(p + 13)
      if kind == 4 or kind == 5 or kind == 6 or kind == 8 then
        parts[#parts + 1] = item_text(p)
      end
      p = p + 14 + length + (length % 2)
    end
  end
  for i = 0, 3 do
    local s = handle_string(r32(DAStrings + 4 * i))
    if s ~= "" then parts[#parts + 1] = "^" .. i .. "=" .. s end
  end
  return table.concat(parts, " | ")
end

-- Whether a dialog has an editable text item (kind 16), as the Personalize dialog does.
local function has_edit_text(w)
  local items = r32(w + 156)
  if items == 0 or r32(items) == 0 then return false end
  local p = r32(items) & 0xFFFFFF
  local count = s16(p) + 1
  p = p + 2
  for _ = 1, math.min(count, 64) do
    local kind, length = r8(p + 12) & 0x7F, r8(p + 13)
    if kind == 16 then return true end
    p = p + 14 + length + (length % 2)
  end
  return false
end

-- The first visible window with this title, of any kind: Print Preview's is one of Excel's own (kind 8).
local function window_titled(title)
  local w = r32(WindowList) & 0xFFFFFF
  for _ = 1, 64 do
    if w == 0 then return nil end
    if r8(w + 110) ~= 0 and handle_string(r32(w + 134)) == title then return { address = w, title = title } end
    w = r32(w + 144) & 0xFFFFFF
  end
  return nil
end

local function windows()
  local names = {}
  local w = r32(WindowList) & 0xFFFFFF
  for _ = 1, 64 do
    if w == 0 then break end
    local title = handle_string(r32(w + 134))
    if title ~= "" then names[#names + 1] = "\"" .. title .. "\"" .. (r8(w + 110) ~= 0 and "" or " (hidden)") end
    w = r32(w + 144) & 0xFFFFFF
  end
  return table.concat(names, ", ")
end

local function volume(name)
  local v = r32(VCBQHdr + 2) & 0xFFFFFF
  for _ = 1, 16 do
    if v == 0 then return nil end
    if pstring(v + 44) == name then
      return { vrefnum = s16(v + 78), drive = s16(v + 72) }
    end
    v = r32(v) & 0xFFFFFF
  end
  return nil
end

-- PostEvent, done by hand: take a free element of the system event buffer (what = -1), fill it in and append it to
-- the queue, as the ROM's PostEvent does. Only between instructions that run with interrupts enabled, so the
-- queue is never caught half changed.
local pending = {}
local function interrupts_enabled() return (cpu.state["SR"].value & 0x0700) == 0 end
local function enqueue(what, message, modifiers, where)
  if (r16(SysEvtMask) >> what) & 1 == 0 then return true end
  local buffer = r32(SysEvtBuf) & 0xFFFFFF
  for i = 0, r16(SysEvtCnt) do
    local e = buffer + 22 * i
    if r16(e + 6) == 0xFFFF then
      mem:write_u32(e, 0)
      mem:write_u16(e + 4, 4)
      mem:write_u16(e + 6, what)
      mem:write_u32(e + 8, message)
      mem:write_u32(e + 12, r32(Ticks))
      mem:write_u32(e + 16, where or r32(Mouse))
      mem:write_u16(e + 20, modifiers | 0x80)
      local tail = r32(EventQueue + 6)
      if tail == 0 then
        mem:write_u32(EventQueue + 2, e)
      else
        mem:write_u32(tail & 0xFFFFFF, e)
      end
      mem:write_u32(EventQueue + 6, e)
      return true
    end
  end
  return false
end

-- Key codes of the Mac Plus keyboard, and the characters typed with Shift.
local codes = {
  a = 0x00, s = 0x01, d = 0x02, f = 0x03, h = 0x04, g = 0x05, z = 0x06, x = 0x07, c = 0x08, v = 0x09, b = 0x0B,
  q = 0x0C, w = 0x0D, e = 0x0E, r = 0x0F, y = 0x10, t = 0x11, ["1"] = 0x12, ["2"] = 0x13, ["3"] = 0x14,
  ["4"] = 0x15, ["6"] = 0x16, ["5"] = 0x17, ["="] = 0x18, ["9"] = 0x19, ["7"] = 0x1A, ["-"] = 0x1B, ["8"] = 0x1C,
  ["0"] = 0x1D, ["]"] = 0x1E, o = 0x1F, u = 0x20, ["["] = 0x21, i = 0x22, p = 0x23, ["\r"] = 0x24, l = 0x25,
  j = 0x26, ["'"] = 0x27, k = 0x28, [";"] = 0x29, ["\\"] = 0x2A, [","] = 0x2B, ["/"] = 0x2C, n = 0x2D, m = 0x2E,
  ["."] = 0x2F, ["\t"] = 0x30, [" "] = 0x31, ["`"] = 0x32, ["\b"] = 0x33, ["\027"] = 0x35,
}
local shifted = {
  ["!"] = "1", ["@"] = "2", ["#"] = "3", ["$"] = "4", ["%"] = "5", ["^"] = "6", ["&"] = "7", ["*"] = "8",
  ["("] = "9", [")"] = "0", ["_"] = "-", ["+"] = "=", ["{"] = "[", ["}"] = "]", ["|"] = "\\", [":"] = ";",
  ['"'] = "'", ["<"] = ",", [">"] = ".", ["?"] = "/", ["~"] = "`",
}
local CMD, SHIFT, OPTION = 0x0100, 0x0200, 0x0800

-- Queues a key press: a character, with modifiers; char overrides the character the event carries (Option
-- changes it). Characters with no key of their own (accented letters) go with key code 0.
local function key(ch, modifiers, char)
  modifiers = modifiers or 0
  local base = ch:lower()
  if shifted[ch] then base = shifted[ch] modifiers = modifiers | SHIFT
  elseif ch ~= base then modifiers = modifiers | SHIFT end
  local code = codes[base] or 0
  pending[#pending + 1] = { what = 3, message = (code << 8) | string.byte(char or ch), modifiers = modifiers }
end
-- Moves the pointer (its three copies in low memory, and CrsrNew to have the cursor redrawn).
local function point(x, y)
  for _, a in ipairs({ MTemp, RawMouse, Mouse }) do mem:write_u32(a, (y << 16) | x) end
  mem:write_u8(CrsrNew, 1)
end
-- Queues a click: mouse down and up (MBState 0 while the button is down).
local function click()
  pending[#pending + 1] = { what = 1, message = 0, modifiers = 0, button = 0 }
  pending[#pending + 1] = { what = 2, message = 0, modifiers = 0, button = 0x80 }
end
local function type_text(text)
  for i = 1, #text do key(text:sub(i, i)) end
end

-- Queues a click on a dialog's item: a mouse-down and a mouse-up at the middle of its rectangle, in global
-- coordinates. With the mouse-up already queued, TrackControl sees the button released at once, inside the item.
local function click_item(w, item)
  local items = r32(w + 156)
  if items == 0 or r32(items) == 0 then return end
  local p = (r32(items) & 0xFFFFFF) + 2
  for _ = 2, item do
    local length = r8(p + 13)
    p = p + 14 + length + (length % 2)
  end
  local top, left = origin(w)
  local v = (s16(p + 4) + s16(p + 8)) // 2 - top
  local h = (s16(p + 6) + s16(p + 10)) // 2 - left
  local where = ((v & 0xFFFF) << 16) | (h & 0xFFFF)
  pending[#pending + 1] = { what = 1, message = 0, modifiers = 0, where = where, button = 0 }
  pending[#pending + 1] = { what = 2, message = 0, modifiers = 0, where = where, button = 0x80 }
end

-- The number of a dialog's item with this text (a button, check box or static text), or nil.
local function item_named(w, text)
  local items = r32(w + 156)
  if items == 0 or r32(items) == 0 then return nil end
  local p = r32(items) & 0xFFFFFF
  local count = s16(p) + 1
  p = p + 2
  for i = 1, math.min(count, 64) do
    local length = r8(p + 13)
    if item_text(p) == text then return i end
    p = p + 14 + length + (length % 2)
  end
  return nil
end

-- A dialog's item's kind, without the disabled bit: 4 for a push button, 5 for a check box.
local function item_kind(w, item)
  local items = r32(w + 156)
  if items == 0 or r32(items) == 0 then return nil, nil end
  local p = (r32(items) & 0xFFFFFF) + 2
  for _ = 2, item do
    local length = r8(p + 13)
    p = p + 14 + length + (length % 2)
  end
  return r8(p + 12) & 0x7F, p
end

-- Whether a dialog's item is a check box (kind 5) that is already ticked: its control's value is 1.
local function item_checked(w, item)
  local kind, p = item_kind(w, item)
  if kind ~= 5 then return false end
  local c = r32(p) & 0xFFFFFF
  return c ~= 0 and r32(c) & 0xFFFFFF ~= 0 and s16((r32(c) & 0xFFFFFF) + 18) == 1
end

-- Whether the formula bar is being edited: its cancel and enter boxes are drawn only then, the cancel box at about
-- x 99–113 and the enter box at x 117–131, y 21–35 on the screen. The enter box is looked at, clear of the pointer
-- after a click on the cancel box.
local function editing()
  local s, count = screen(), 0
  for y = 21, 35 do
    for x = 117, 131 do
      if black(s, x, y) then count = count + 1 end
    end
  end
  return count > 20
end

-- The screen as "SCRN", its width, height and bits per pixel (16 bits each), its rows packed, and on a screen of more
-- than 1 bit its colour table: each colour's red, green and blue, 8 bits each.
local function save_screen(path)
  local s = screen()
  -- After a crash the screen's pixel map can hold anything: such a screen is not saved.
  if s.width < 1 or s.width > 4096 or s.height < 1 or s.height > 4096
    or not (s.depth == 1 or s.depth == 2 or s.depth == 4 or s.depth == 8) then
    error("the screen's pixel map is not set up (" .. s.width .. " by " .. s.height .. ", depth " .. s.depth .. ")")
  end
  local t = { "SCRN", string.pack(">I2I2I2", s.width, s.height, s.depth) }
  local bytes = (s.width * s.depth + 7) // 8
  for y = 0, s.height - 1 do
    local row = s.base + y * s.row
    for i = 0, bytes - 1 do t[#t + 1] = string.char(r8(row + i)) end
  end
  if s.depth > 1 then
    local colours = {}
    for i = 0, (1 << s.depth) - 1 do colours[i] = "\0\0\0" end
    for i = 0, math.min(s16(s.table + 6), 255) do
      local e = s.table + 8 + 8 * i
      -- A device's table (ctFlags' top bit set) lists the colours in order; another gives each its index.
      local index = r16(s.table + 4) & 0x8000 ~= 0 and i or r16(e)
      if index < (1 << s.depth) then colours[index] = string.char(r8(e + 2), r8(e + 4), r8(e + 6)) end
    end
    for i = 0, (1 << s.depth) - 1 do t[#t + 1] = colours[i] end
  end
  local f = io.open(path, "wb")
  f:write(table.concat(t))
  f:close()
end

-- The script proper, as a coroutine resumed every periodic callback.
local function wait(seconds)
  local stop = now() + seconds
  while now() < stop or #pending > 0 do coroutine.yield() end
end
local function wait_for(what, seconds, test)
  local stop = now() + seconds
  while true do
    local result = test()
    if result then return result end
    if now() > stop then error("timed out waiting for " .. what, 0) end
    coroutine.yield()
  end
end

-- Waits until the screen has stopped changing for a second (at most 30), as a window being drawn slowly, such as
-- Print Preview's shrunk page, needs.
local function settle()
  local function sum()
    local s, total = screen(), 0
    for y = 0, s.height - 1 do
      local row = s.base + y * s.row
      for i = 0, (s.width * s.depth + 7) // 8 - 4, 4 do total = (total * 31 + r32(row + i)) & 0xFFFFFFFF end
    end
    return total
  end
  local stop, last = now() + 30, sum()
  while now() < stop do
    wait(1)
    local current = sum()
    if current == last then return end
    last = current
  end
end

local function describe(w)
  if not w then return "no window" end
  if w.kind == 2 then return "dialog: " .. dialog_text(w.address) end
  return "window \"" .. w.title .. "\""
end

-- Waits for Excel to stop at a dialog. The alert Driver shows when it has finished ends the wait; any other is
-- logged and answered with Return.
-- Which captures have been made, and the function that makes one (below).
local captured = {}
local capture

-- Clicks the control of window w whose title is this, such as a button Excel draws in a window of its own.
local function click_control(w, title)
  local c = r32(w + 140) & 0xFFFFFF
  while c ~= 0 do
    local p = r32(c) & 0xFFFFFF
    if pstring(p + 40) == title then
      local top, left = origin(w)
      local v = (s16(p + 8) + s16(p + 12)) // 2 - top
      local h = (s16(p + 10) + s16(p + 14)) // 2 - left
      local where = ((v & 0xFFFF) << 16) | (h & 0xFFFF)
      pending[#pending + 1] = { what = 1, message = 0, modifiers = 0, where = where, button = 0 }
      pending[#pending + 1] = { what = 2, message = 0, modifiers = 0, where = where, button = 0x80 }
      return true
    end
    c = r32(p) & 0xFFFFFF
  end
  return false
end

local function wait_for_alert(text, seconds)
  local stop = now() + seconds
  while true do
    -- A window Driver's command left up that a --capture-modal names, such as Print Preview's: captured, then
    -- closed with its Cancel button, or moved on with its Next button when the next --capture-modal is another
    -- window (the preview's next page). The captures are made in order.
    local next_modal = nil
    for _, m in ipairs(CONFIG.modal) do
      if not captured[m.index] then next_modal = m break end
    end
    local m = next_modal and window_titled(next_modal.title)
    if m then
      wait(3)
      settle()
      -- A click in the window first, such as on Print Preview's page to see it full size.
      local click_where = nil
      if next_modal.x then
        local top, left = origin(m.address)
        local where = (((s16(m.address + 16) - top + next_modal.y) & 0xFFFF) << 16)
          | ((s16(m.address + 18) - left + next_modal.x) & 0xFFFF)
        pending[#pending + 1] = { what = 1, message = 0, modifiers = 0, where = where, button = 0 }
        pending[#pending + 1] = { what = 2, message = 0, modifiers = 0, where = where, button = 0x80 }
        click_where = where
        wait(3)
        settle()
        say("clicked at " .. next_modal.x .. "," .. next_modal.y .. " in \"" .. next_modal.title .. "\"")
      end
      capture(next_modal.index, next_modal.title, m.address)
      captured[next_modal.index] = true
      local after = nil
      for _, n in ipairs(CONFIG.modal) do
        if not captured[n.index] then after = n break end
      end
      -- Next when the next capture is this window's next page ("Preview: Page 2" after "Preview: Page 1").
      local stem, number = next_modal.title:match("^(.-)(%d+)$")
      local button = (after and stem and after.title == stem .. (tonumber(number) + 1)) and "Next" or "Cancel"
      if next_modal.x then
        -- Clicked into another view, whose buttons are gone, such as Print Preview's full-size page: a second click
        -- goes back before the button.
        pending[#pending + 1] = { what = 1, message = 0, modifiers = 0, where = click_where, button = 0 }
        pending[#pending + 1] = { what = 2, message = 0, modifiers = 0, where = click_where, button = 0x80 }
        wait(3)
        settle()
      end
      if not click_control(m.address, button) then say("no " .. button .. " button in \"" .. next_modal.title .. "\"") end
      wait(2)
    end
    local w = front()
    if w and w.kind == 2 then
      wait(1)
      local t = dialog_text(w.address)
      if t:find(text, 1, true) then return end
      say("dialog: " .. t)
      -- The next --answer, typed into a dialog with a text field (INPUT's), whose text is selected as it opens.
      if has_edit_text(w.address) and #CONFIG.answers > 0 then
        local answer = table.remove(CONFIG.answers, 1)
        type_text(answer)
        wait(1)
        say("answered \"" .. answer .. "\"")
      end
      -- Each --click item the dialog has, before Return. A check box already ticked, as Print's Preview box stays
      -- from one Print to the next, is left as it is. A push button answers the dialog itself, such as "Macro error
      -- at cell"'s Continue, so no Return follows it.
      local answered = false
      for _, name in ipairs(CONFIG.clicks) do
        local item = item_named(w.address, name)
        if item and not answered and not item_checked(w.address, item) then
          answered = item_kind(w.address, item) == 4
          click_item(w.address, item)
          wait(1)
          say("clicked \"" .. name .. "\"")
        end
      end
      if not answered then key("\r") end
      wait(2)
    end
    if now() > stop then error("timed out waiting for \"" .. text .. "\"", 0) end
    coroutine.yield()
  end
end

-- Brings the window with this title to the front with Driver!Next (Option-Command-W, ACTIVATE.NEXT), at most once
-- round the windows: false when the first one comes back without it.
local function bring(title)
  -- Excel 1.00 puts the volume in the title of a file on another disk ("Render:R Basics saved"); 1.03 and 1.5 do
  -- not, so a title with a volume also matches the title without it.
  local bare = title:match("^[^:]+:(.+)$")
  -- The search ends when the first title comes back after another.
  local first, moved = nil, false
  for step = 1, 64 do
    local w = front()
    if w and w.kind ~= 2 and (w.title == title or w.title == bare) then return true end
    if step == 1 then first = w and w.title
    elseif not w or (w.title == first and moved) then return false
    elseif w.title ~= first then moved = true end
    key("w", CMD | OPTION, "\183")
    wait(2)
  end
  return false
end

-- Types a formula into a cell of the front window, as a person would: Formula > Goto (Command-G) selects the
-- cell, then the text and Return. Any alert that follows ("Error in formula", or a circular reference) is logged
-- and answered with Return. A refused formula leaves its text in the formula bar, which Command-period does not
-- cancel in Excel 1.00, so the script clicks the formula bar's cancel box.
local function type_formula(i, entry)
  key("g", CMD)
  wait_for("the Goto dialog", 30, function() local w = front() return w and w.kind == 2 end)
  wait(1)
  type_text(entry.cell)
  key("\r")
  wait_for("Goto to close", 30, function() local w = front() return w and w.kind ~= 2 end)
  wait(1)
  type_text(entry.text)
  key("\r")
  wait(2)
  local w, alert = front(), ""
  if w and w.kind == 2 then
    alert = dialog_text(w.address)
    key("\r")
    wait(2)
  end
  if editing() then
    say("refused " .. entry.cell .. " " .. entry.text .. ": " .. alert)
    typed:write("refused\t", i, "\n")
    point(106, 28)
    wait(0.5)
    click()
    wait(2)
    point(0, 0)
    wait(1)
    if editing() then error("the entry in " .. entry.cell .. " could not be cancelled", 0) end
  else
    say("typed " .. entry.cell .. " " .. entry.text .. (alert ~= "" and "; alert: " .. alert or ""))
    typed:write("typed\t", i, "\n")
  end
end

-- Copies the front window from the screen buffer as capture N: the window around its content, the 19-pixel title
-- bar above, 1 pixel of frame left, and frame and shadow, 2 pixels, right and below. The content's place on the
-- screen is its port rectangle less the port's bitmap bounds.
capture = function(i, title, address)
  local a = address or front().address
  local y0, x0 = origin(a)
  local top, left = s16(a + 16) - y0, s16(a + 18) - x0
  local bottom, right = s16(a + 20) - y0, s16(a + 22) - x0
  save_screen("capture" .. i .. ".bin")
  if CONFIG.memory then
    local t = {}
    for m = 0, 0x3FFFFF, 4 do t[#t + 1] = string.pack(">I4", r32(m)) end
    local f = io.open("capture" .. i .. ".bin.ram", "wb")
    f:write(table.concat(t))
    f:close()
  end
  local f = io.open("capture" .. i .. ".bin.rect", "w")
  f:write(string.format("%d %d %d %d", left - 1, top - 19, right + 2, bottom + 2))
  f:close()
  say("captured \"" .. title .. "\"")
end

local function run()
  say("booting")
  -- On the 64K ROM's Mac the System starts the Finder, since Excel's disk is not yet mounted: Excel's icon is
  -- opened with a double click (this Finder's Open has no Command key). The Finder (4.1) draws an icon 8 pixels right of
  -- and 32 below its location from the top left of the window's content region (contRgn's bounding box, global).
  if CONFIG.finder then
    local f = CONFIG.finder
    local w = wait_for("the Finder's window " .. f.window, 300, function() return window_titled(f.window) end)
    wait(3)
    local content = r32(r32(w.address + 118) & 0xFFFFFF) & 0xFFFFFF
    point(s16(content + 4) + f.h + 8 + 16, s16(content + 2) + f.v + 32 + 16)
    click()
    click()
  end
  wait_for(CONFIG.application .. " to start", 300, function()
    return pstring(CurApName) == CONFIG.application and front() ~= nil
  end)
  wait(3)
  -- On the Mac II, which starts from its hard disk, a test disk in the second drive from the start never mounts: it
  -- goes in now, and GetNextEvent mounts it on the disk-inserted event.
  if CONFIG.insert then
    manager.machine.images[":fdc:1:35dd"]:load(CONFIG.insert)
  end
  -- Excel 1.04 and later ask for a name to personalize the copy with the first time they start: a dialog with a
  -- text field in front before the test disk is mounted gets a name and a click on its first item, OK (Return does
  -- not choose it). Other dialogs, such as 1.5's opening screen, close by themselves.
  local test = wait_for("volume " .. CONFIG.volume, 60, function()
    local w = front()
    if w and w.kind == 2 and has_edit_text(w.address) then
      say("dialog: " .. dialog_text(w.address))
      type_text("Test")
      wait(1)
      click_item(w.address, 1)
      wait(3)
    end
    return volume(CONFIG.volume)
  end)
  wait_for("a window in front", 60, function() local w = front() return w and w.kind ~= 2 end)
  say("started; " .. describe(front()))

  -- The pointer to the top left corner, over the Apple menu, out of any window.
  point(0, 0)

  -- File > Open, on the test disk (Standard File opens the volume SFSaveDisk names), typing Driver's name to
  -- select it.
  mem:write_u16(SFSaveDisk, (-test.vrefnum) & 0xFFFF)
  key("o", CMD)
  local open = wait_for("the Open dialog", 30, function() local w = front() return w and w.kind == 2 and w end)
  wait(2)
  type_text(CONFIG.driver)
  wait(1)
  key("\r")
  wait_for("the Open dialog to close", 60, function() local w = front() return not w or w.address ~= open.address end)
  if CONFIG.auto_open then
    -- Excel 1.5 runs Driver's Auto_Open as it opens it, before its window is drawn.
    say("opening Driver, which runs itself")
  else
    wait_for("Driver to open", 60, function()
      local w = front()
      return w and w.kind ~= 2 and w.title:find(CONFIG.driver, 1, true)
    end)
    wait(2)
    say("opened " .. describe(front()))

    -- Driver!Run, by its shortcut, Option-Command-R.
    key("r", CMD | OPTION, "\168")
  end
  wait_for_alert(CONFIG.finished, CONFIG.timeout)
  key("\r")
  wait(3)
  say("driver finished; windows " .. windows())

  -- The --then steps. A suspend event asking Excel to convert the clipboard (app4Evt, message 0x01000002:
  -- suspend/resume, with convertClipboard), then a resume (0x01000001), as Switcher sends them: Excel writes its
  -- clipboard to the desk scrap on the first and takes the scrap back on the second. Or a macro run by its shortcut,
  -- Option-Command and the letter, which shows Driver's alert when it has done.
  for _, step in ipairs(CONFIG.steps) do
    if step.suspend then
      if (r16(SysEvtMask) >> 15) & 1 == 0 then say("the system event mask leaves out app4Evt") end
      pending[#pending + 1] = { what = 15, message = 0x01000002, modifiers = 0 }
      wait(5)
      say(string.format("suspended; scrap %d bytes, count %d", r32(ScrapSize), s16(ScrapCount)))
      -- The scrap as it stands, its entries (type, length, data padded to even), for run to copy out.
      suspends = suspends + 1
      local size, handle = r32(ScrapSize), r32(ScrapHandle) & 0xFFFFFF
      local f = io.open("scrap" .. suspends .. ".bin", "wb")
      if size > 0 and handle ~= 0 then
        local data = r32(handle) & 0xFFFFFF
        for a = data, data + size - 1 do f:write(string.char(r8(a))) end
      end
      f:close()
      pending[#pending + 1] = { what = 15, message = 0x01000001, modifiers = 0 }
      wait(3)
      say("resumed")
    else
      key(step.key, CMD | OPTION, step.char)
      wait_for_alert(CONFIG.finished, CONFIG.timeout)
      key("\r")
      wait(3)
      say("the " .. step.key .. " macro finished; windows " .. windows())
    end
  end

  -- Each formula to type, after bringing its window to the front; each window is saved in place (Command-S) after
  -- its last formula. A file whose window is missing (Driver could not open it) is skipped.
  local missing = nil
  for i, entry in ipairs(CONFIG.typing) do
    if i == 1 or CONFIG.typing[i - 1].window ~= entry.window then
      missing = not bring(entry.window) and entry.window or nil
      if missing then say("no window \"" .. missing .. "\" to type into; windows " .. windows()) end
      wait(1)
    end
    if entry.window ~= missing then
      type_formula(i, entry)
      if i == #CONFIG.typing or CONFIG.typing[i + 1].window ~= entry.window then
        key("s", CMD)
        wait(3)
        wait_for("the save of " .. entry.window, 60, function() local f = front() return f and f.kind ~= 2 end)
        say("saved \"" .. entry.window .. "\"")
      end
    end
  end

  -- Each drag: its window to the front, the pointer at the first point, MAME's mouse button held (the ROM reads
  -- the button each tick, so a queued mouse-down alone would be released at once), the pointer moved a few pixels
  -- at a time to the second and the button released there, then the file saved in place (Command-S).
  -- The Mac Plus's mouse button: the Mac II's mouse is on ADB, which the run does not drive.
  local mouse = manager.machine.ioport.ports[":MOUSE0"]
  local button = mouse and mouse.fields["Mouse Button"]
  for i, d in ipairs(CONFIG.drags) do
    if bring(d.window) then
      wait(2)
      local a = front().address
      local y0, x0 = origin(a)
      local top, left = s16(a + 16) - y0, s16(a + 18) - x0
      point(left + d.x1, top + d.y1)
      wait(0.5)
      button:set_value(1)
      wait(0.5)
      local steps = math.max(1, math.max(math.abs(d.x2 - d.x1), math.abs(d.y2 - d.y1)) // 4)
      for step = 1, steps do
        point(left + d.x1 + (d.x2 - d.x1) * step // steps, top + d.y1 + (d.y2 - d.y1) * step // steps)
        wait(0.05)
      end
      wait(0.5)
      button:set_value(0)
      wait(2)
      point(0, 0)
      wait(1)
      key("s", CMD)
      wait(3)
      wait_for("the save of " .. d.window, 60, function() local f = front() return f and f.kind ~= 2 end)
      say(string.format("dragged in \"%s\" from %d,%d to %d,%d and saved", d.window, d.x1, d.y1, d.x2, d.y2))
      -- A window dragged in is captured now, before bringing another to the front can change its active pane.
      if i == #CONFIG.drags or CONFIG.drags[i + 1].window ~= d.window then
        for c, title in ipairs(CONFIG.captures) do
          if title == d.window and not captured[c] then
            wait(1)
            capture(c, title)
            captured[c] = true
          end
        end
      end
    else
      say("no window \"" .. d.window .. "\" to drag in; windows " .. windows())
    end
  end

  -- Each other capture: its window to the front, then the screen buffer.
  for i, title in ipairs(CONFIG.captures) do
    if not captured[i] then
      if bring(title) then
        wait(3)
        capture(i, title)
      else
        say("no window \"" .. title .. "\"; windows " .. windows())
      end
    end
  end

  -- Eject the test disk, which flushes it, so the image holds every file Excel wrote. On the Mac Plus, Command-Shift-2:
  -- GetNextEvent takes Command-Shift with a character code below 10 as the number of an FKEY (in the ROM's
  -- GetNextEvent, after SystemEvent); FKEY 2 ejects drive 2. The 64K ROM has no FKEYs, and there the test disk is the
  -- startup disk in drive 1: the Open dialog's Eject button ejects it, as the volume the dialog shows. On the Mac II,
  -- where Command-Shift-2 leaves MAME's second drive's disk in place, so does the Eject button.
  if CONFIG.drive == 2 and not CONFIG.colour then
    key("2", CMD | SHIFT, "\002")
  else
    mem:write_u16(SFSaveDisk, (-test.vrefnum) & 0xFFFF)
    key("o", CMD)
    local open = wait_for("the Open dialog", 30, function() local w = front() return w and w.kind == 2 and w end)
    wait(2)
    click_control(open.address, "Eject")
  end
  wait_for("the test disk to eject", 60, function()
    local v = volume(CONFIG.volume)
    return v == nil or v.drive == 0
  end)
  wait(2)
  save_screen("screen.bin")
  say("done")
end

local co = coroutine.create(run)
local start = now()
local finished = false
emu.register_periodic(function()
  if finished then return end
  if #pending > 0 and interrupts_enabled() then
    -- A mouse event also sets the button's state, which Button and StillDown read. On the Mac II the pointer goes to
    -- the event's point too: there a click on a control misses unless the pointer is on it (TrackControl follows the
    -- pointer; the Mac Plus's settles from the event's point when the mouse-up is already queued) (inferred).
    if pending[1].button ~= nil then mem:write_u8(MBState, pending[1].button) end
    local where = pending[1].where
    if CONFIG.colour and pending[1].button ~= nil and where then point(where & 0xFFFF, (where >> 16) & 0xFFFF) end
    if enqueue(pending[1].what, pending[1].message, pending[1].modifiers, pending[1].where) then
      table.remove(pending, 1)
    end
  end
  local ok, err = coroutine.resume(co)
  if not ok or coroutine.status(co) == "dead" or now() - start > CONFIG.timeout then
    if not ok then say("error: " .. tostring(err) .. "; " .. describe(front())) end
    if ok and coroutine.status(co) ~= "dead" then say("error: timed out; " .. describe(front())) end
    finished = true
    local saved, why = pcall(save_screen, "screen.bin")
    if not saved then say("no screen saved: " .. tostring(why)) end
    -- MAME's own picture of the screen, which needs nothing from the Mac's memory.
    pcall(function() manager.machine.video:snapshot() end)
    log:close()
    typed:close()
    manager.machine:exit()
  end
end)
