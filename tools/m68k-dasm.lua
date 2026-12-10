-- Disassembles 68000 code with MAME's debugger, for code outside Excel's p-code such as a printer driver's PDEF:
--   SDL_VIDEODRIVER=dummy mame macplus -rompath ROMS -debug -debugger none -video none -sound none -nothrottle \
--     -seconds_to_run 10 -autoboot_script tools/m68k-dasm.lua
-- with DASM_INPUT the code's bytes (a resource's data) and DASM_OUTPUT the listing to write. The code is loaded at
-- 0x100000 once the boot code has taken the ROM's overlay off low memory, so it lists from there; MAME names the
-- Toolbox traps.
local input, output = os.getenv("DASM_INPUT"), os.getenv("DASM_OUTPUT")
local base, frames = 0x100000, 0
local subscription
subscription = emu.add_machine_frame_notifier(function()
  frames = frames + 1
  if frames == 120 then
    local file = assert(io.open(input, "rb"))
    local data = file:read("a")
    file:close()
    local space = manager.machine.devices[":maincpu"].spaces["program"]
    for i = 1, #data do
      space:write_u8(base + i - 1, data:byte(i))
    end
    manager.machine.debugger:command(string.format('dasm "%s",%x,%x', output, base, #data))
  elseif frames == 121 then
    manager.machine:exit()
  end
end)
