#!/usr/bin/env python3
"""Disassembles 68000 code from a Macintosh resource fork, naming the Toolbox and OS traps.

    python3 tools/m68k.py Imagewriter.rsrc PDEF 1        # one resource
    python3 tools/m68k.py Imagewriter.rsrc               # list the resources
    python3 tools/m68k.py --raw code.bin [--base 0x100]  # a file of bare code

Needs Capstone (python3 -m pip install --user capstone). Addresses count from the start of the resource (or --base).
"""

import argparse
import struct
import sys

import capstone

# A-line traps by number: OS traps 0xA000-0xA0FF (flag bits 9-10 ignored), Toolbox traps 0xA800-0xABFF.
OS_TRAPS = {
    0x00: "Open", 0x01: "Close", 0x02: "Read", 0x03: "Write", 0x04: "Control", 0x05: "Status", 0x06: "KillIO",
    0x07: "GetVolInfo", 0x08: "Create", 0x09: "Delete", 0x0A: "OpenRF", 0x0B: "Rename", 0x0C: "GetFileInfo",
    0x0D: "SetFileInfo", 0x0E: "UnmountVol", 0x0F: "MountVol", 0x10: "Allocate", 0x11: "GetEOF", 0x12: "SetEOF",
    0x13: "FlushVol", 0x14: "GetVol", 0x15: "SetVol", 0x16: "InitQueue", 0x17: "Eject", 0x18: "GetFPos",
    0x19: "InitZone", 0x1A: "GetZone", 0x1B: "SetZone", 0x1C: "FreeMem", 0x1D: "MaxMem", 0x1E: "NewPtr",
    0x1F: "DisposPtr", 0x20: "SetPtrSize", 0x21: "GetPtrSize", 0x22: "NewHandle", 0x23: "DisposHandle",
    0x24: "SetHandleSize", 0x25: "GetHandleSize", 0x26: "HandleZone", 0x27: "ReallocHandle", 0x28: "RecoverHandle",
    0x29: "HLock", 0x2A: "HUnlock", 0x2B: "EmptyHandle", 0x2C: "InitApplZone", 0x2D: "SetApplLimit",
    0x2E: "BlockMove", 0x2F: "PostEvent", 0x30: "OSEventAvail", 0x31: "GetOSEvent", 0x32: "FlushEvents",
    0x33: "VInstall", 0x34: "VRemove", 0x35: "OffLine", 0x36: "MoreMasters", 0x38: "WriteParam", 0x39: "ReadDateTime",
    0x3A: "SetDateTime", 0x3B: "Delay", 0x3C: "CmpString", 0x3D: "DrvrInstall", 0x3E: "DrvrRemove", 0x3F: "InitUtil",
    0x40: "ResrvMem", 0x41: "SetFilLock", 0x42: "RstFilLock", 0x43: "SetFilType", 0x44: "SetFPos", 0x45: "FlushFile",
    0x46: "GetTrapAddress", 0x47: "SetTrapAddress", 0x48: "PtrZone", 0x49: "HPurge", 0x4A: "HNoPurge",
    0x4B: "SetGrowZone", 0x4C: "CompactMem", 0x4D: "PurgeMem", 0x4E: "AddDrive", 0x4F: "RDrvrInstall",
    0x50: "RelString", 0x54: "UprString", 0x55: "StripAddress", 0x60: "HFSDispatch", 0x61: "MaxBlock",
    0x62: "PurgeSpace", 0x63: "MaxApplZone", 0x64: "MoveHHi", 0x65: "StackSpace", 0x66: "NewEmptyHandle",
    0x67: "HSetRBit", 0x68: "HClrRBit", 0x69: "HGetState", 0x6A: "HSetState",
}

TOOLBOX_TRAPS = {
    0x50: "InitCursor", 0x51: "SetCursor", 0x52: "HideCursor", 0x53: "ShowCursor", 0x55: "ShieldCursor",
    0x56: "ObscureCursor", 0x58: "BitAnd", 0x59: "BitXor", 0x5A: "BitNot", 0x5B: "BitOr", 0x5C: "BitShift",
    0x5D: "BitTst", 0x5E: "BitSet", 0x5F: "BitClr", 0x60: "WaitNextEvent", 0x61: "Random", 0x62: "ForeColor",
    0x63: "BackColor", 0x64: "ColorBit", 0x65: "GetPixel", 0x66: "StuffHex", 0x67: "LongMul", 0x68: "FixMul",
    0x69: "FixRatio", 0x6A: "HiWord", 0x6B: "LoWord", 0x6C: "FixRound", 0x6D: "InitPort", 0x6E: "InitGraf",
    0x6F: "OpenPort", 0x70: "LocalToGlobal", 0x71: "GlobalToLocal", 0x72: "GrafDevice", 0x73: "SetPort",
    0x74: "GetPort", 0x75: "SetPBits", 0x76: "PortSize", 0x77: "MovePortTo", 0x78: "SetOrigin", 0x79: "SetClip",
    0x7A: "GetClip", 0x7B: "ClipRect", 0x7C: "BackPat", 0x7D: "ClosePort", 0x7E: "AddPt", 0x7F: "SubPt",
    0x80: "SetPt", 0x81: "EqualPt", 0x82: "StdText", 0x83: "DrawChar", 0x84: "DrawString", 0x85: "DrawText",
    0x86: "TextWidth", 0x87: "TextFont", 0x88: "TextFace", 0x89: "TextMode", 0x8A: "TextSize", 0x8B: "GetFontInfo",
    0x8C: "StringWidth", 0x8D: "CharWidth", 0x8E: "SpaceExtra", 0x90: "StdLine", 0x91: "LineTo", 0x92: "Line",
    0x93: "MoveTo", 0x94: "Move", 0x95: "ShutDown", 0x96: "HidePen", 0x97: "ShowPen", 0x98: "GetPenState",
    0x99: "SetPenState", 0x9A: "GetPen", 0x9B: "PenSize", 0x9C: "PenMode", 0x9D: "PenPat", 0x9E: "PenNormal",
    0xA0: "StdRect", 0xA1: "FrameRect", 0xA2: "PaintRect", 0xA3: "EraseRect", 0xA4: "InverRect", 0xA5: "FillRect",
    0xA6: "EqualRect", 0xA7: "SetRect", 0xA8: "OffsetRect", 0xA9: "InsetRect", 0xAA: "SectRect", 0xAB: "UnionRect",
    0xAC: "Pt2Rect", 0xAD: "PtInRect", 0xAE: "EmptyRect", 0xAF: "StdRRect", 0xB0: "FrameRoundRect",
    0xB1: "PaintRoundRect", 0xB2: "EraseRoundRect", 0xB3: "InverRoundRect", 0xB4: "FillRoundRect", 0xB6: "StdOval",
    0xB7: "FrameOval", 0xB8: "PaintOval", 0xB9: "EraseOval", 0xBA: "InvertOval", 0xBB: "FillOval",
    0xBC: "SlopeFromAngle", 0xBD: "StdArc", 0xBE: "FrameArc", 0xBF: "PaintArc", 0xC0: "EraseArc", 0xC1: "InvertArc",
    0xC2: "FillArc", 0xC3: "PtToAngle", 0xC4: "AngleFromSlope", 0xC5: "StdPoly", 0xC6: "FramePoly",
    0xC7: "PaintPoly", 0xC8: "ErasePoly", 0xC9: "InvertPoly", 0xCA: "FillPoly", 0xCB: "OpenPoly", 0xCC: "ClosePgon",
    0xCD: "KillPoly", 0xCE: "OffsetPoly", 0xCF: "PackBits", 0xD0: "UnpackBits", 0xD1: "StdRgn", 0xD2: "FrameRgn",
    0xD3: "PaintRgn", 0xD4: "EraseRgn", 0xD5: "InverRgn", 0xD6: "FillRgn", 0xD8: "NewRgn", 0xD9: "DisposRgn",
    0xDA: "OpenRgn", 0xDB: "CloseRgn", 0xDC: "CopyRgn", 0xDD: "SetEmptyRgn", 0xDE: "SetRecRgn", 0xDF: "RectRgn",
    0xE0: "OfsetRgn", 0xE1: "InsetRgn", 0xE2: "EmptyRgn", 0xE3: "EqualRgn", 0xE4: "SectRgn", 0xE5: "UnionRgn",
    0xE6: "DiffRgn", 0xE7: "XorRgn", 0xE8: "PtInRgn", 0xE9: "RectInRgn", 0xEA: "SetStdProcs", 0xEB: "StdBits",
    0xEC: "CopyBits", 0xED: "StdTxMeas", 0xEE: "StdGetPic", 0xEF: "ScrollRect", 0xF0: "StdPutPic",
    0xF1: "StdComment", 0xF2: "PicComment", 0xF3: "OpenPicture", 0xF4: "ClosePicture", 0xF5: "KillPicture",
    0xF6: "DrawPicture", 0xF8: "ScalePt", 0xF9: "MapPt", 0xFA: "MapRect", 0xFB: "MapRgn", 0xFC: "MapPoly",
    0xFE: "InitFonts", 0xFF: "GetFName", 0x100: "GetFNum", 0x101: "FMSwapFont", 0x102: "RealFont",
    0x103: "SetFontLock", 0x104: "DrawGrowIcon", 0x105: "DragGrayRgn", 0x106: "NewString", 0x107: "SetString",
    0x108: "ShowHide", 0x109: "CalcVis", 0x10A: "CalcVBehind", 0x10B: "ClipAbove", 0x10C: "PaintOne",
    0x10D: "PaintBehind", 0x10E: "SaveOld", 0x10F: "DrawNew", 0x110: "GetWMgrPort", 0x111: "CheckUpdate",
    0x112: "InitWindows", 0x113: "NewWindow", 0x114: "DisposWindow", 0x115: "ShowWindow", 0x116: "HideWindow",
    0x117: "GetWRefCon", 0x118: "SetWRefCon", 0x119: "GetWTitle", 0x11A: "SetWTitle", 0x11B: "MoveWindow",
    0x11C: "HiliteWindow", 0x11D: "SizeWindow", 0x11E: "TrackGoAway", 0x11F: "SelectWindow", 0x120: "BringToFront",
    0x121: "SendBehind", 0x122: "BeginUpdate", 0x123: "EndUpdate", 0x124: "FrontWindow", 0x125: "DragWindow",
    0x126: "DragTheRgn", 0x127: "InvalRgn", 0x128: "InvalRect", 0x129: "ValidRgn", 0x12A: "ValidRect",
    0x12B: "GrowWindow", 0x12C: "FindWindow", 0x12D: "CloseWindow", 0x12E: "SetWindowPic", 0x12F: "GetWindowPic",
    0x130: "InitMenus", 0x131: "NewMenu", 0x132: "DisposMenu", 0x133: "AppendMenu", 0x134: "ClearMenuBar",
    0x135: "InsertMenu", 0x136: "DeleteMenu", 0x137: "DrawMenuBar", 0x138: "HiliteMenu", 0x139: "EnableItem",
    0x13A: "DisableItem", 0x13B: "GetMenuBar", 0x13C: "SetMenuBar", 0x13D: "MenuSelect", 0x13E: "MenuKey",
    0x13F: "GetItmIcon", 0x140: "SetItmIcon", 0x141: "GetItmStyle", 0x142: "SetItmStyle", 0x143: "GetItmMark",
    0x144: "SetItmMark", 0x145: "CheckItem", 0x146: "GetItem", 0x147: "SetItem", 0x148: "CalcMenuSize",
    0x149: "GetMHandle", 0x14A: "SetMFlash", 0x14B: "PlotIcon", 0x14C: "FlashMenuBar", 0x14D: "AddResMenu",
    0x14E: "PinRect", 0x14F: "DeltaPoint", 0x150: "CountMItems", 0x151: "InsertResMenu", 0x154: "NewControl",
    0x155: "DisposControl", 0x156: "KillControls", 0x157: "ShowControl", 0x158: "HideControl", 0x159: "MoveControl",
    0x15A: "GetCRefCon", 0x15B: "SetCRefCon", 0x15C: "SizeControl", 0x15D: "HiliteControl", 0x15E: "GetCTitle",
    0x15F: "SetCTitle", 0x160: "GetCtlValue", 0x161: "GetMinCtl", 0x162: "GetMaxCtl", 0x163: "SetCtlValue",
    0x164: "SetMinCtl", 0x165: "SetMaxCtl", 0x166: "TestControl", 0x167: "DragControl", 0x168: "TrackControl",
    0x169: "DrawControls", 0x16A: "GetCtlAction", 0x16B: "SetCtlAction", 0x16C: "FindControl", 0x16E: "Dequeue",
    0x16F: "Enqueue", 0x170: "GetNextEvent", 0x171: "EventAvail", 0x172: "GetMouse", 0x173: "StillDown",
    0x174: "Button", 0x175: "TickCount", 0x176: "GetKeys", 0x177: "WaitMouseUp", 0x179: "CouldDialog",
    0x17A: "FreeDialog", 0x17B: "InitDialogs", 0x17C: "GetNewDialog", 0x17D: "NewDialog", 0x17E: "SelIText",
    0x17F: "IsDialogEvent", 0x180: "DialogSelect", 0x181: "DrawDialog", 0x182: "CloseDialog", 0x183: "DisposDialog",
    0x185: "Alert", 0x186: "StopAlert", 0x187: "NoteAlert", 0x188: "CautionAlert", 0x189: "CouldAlert",
    0x18A: "FreeAlert", 0x18B: "ParamText", 0x18C: "ErrorSound", 0x18D: "GetDItem", 0x18E: "SetDItem",
    0x18F: "SetIText", 0x190: "GetIText", 0x191: "ModalDialog", 0x192: "DetachResource", 0x193: "SetResPurge",
    0x194: "CurResFile", 0x195: "InitResources", 0x196: "RsrcZoneInit", 0x197: "OpenResFile", 0x198: "UseResFile",
    0x199: "UpdateResFile", 0x19A: "CloseResFile", 0x19B: "SetResLoad", 0x19C: "CountResources",
    0x19D: "GetIndResource", 0x19E: "CountTypes", 0x19F: "GetIndType", 0x1A0: "GetResource",
    0x1A1: "GetNamedResource", 0x1A2: "LoadResource", 0x1A3: "ReleaseResource", 0x1A4: "HomeResFile",
    0x1A5: "SizeRsrc", 0x1A6: "GetResAttrs", 0x1A7: "SetResAttrs", 0x1A8: "GetResInfo", 0x1A9: "SetResInfo",
    0x1AA: "ChangedResource", 0x1AB: "AddResource", 0x1AD: "RmveResource", 0x1AF: "ResError",
    0x1B0: "WriteResource", 0x1B1: "CreateResFile", 0x1B2: "SystemEvent", 0x1B3: "SystemClick", 0x1B4: "SystemTask",
    0x1B5: "SystemMenu", 0x1B6: "OpenDeskAcc", 0x1B7: "CloseDeskAcc", 0x1B8: "GetPattern", 0x1B9: "GetCursor",
    0x1BA: "GetString", 0x1BB: "GetIcon", 0x1BC: "GetPicture", 0x1BD: "GetNewWindow", 0x1BE: "GetNewControl",
    0x1BF: "GetRMenu", 0x1C0: "GetNewMBar", 0x1C1: "UniqueID", 0x1C2: "SysEdit", 0x1C6: "Secs2Date",
    0x1C7: "Date2Secs", 0x1C8: "SysBeep", 0x1C9: "SysError", 0x1CB: "TEGetText", 0x1CC: "TEInit",
    0x1CD: "TEDispose", 0x1CE: "TextBox", 0x1CF: "TESetText", 0x1D0: "TECalText", 0x1D1: "TESetSelect",
    0x1D2: "TENew", 0x1D3: "TEUpdate", 0x1D4: "TEClick", 0x1D5: "TECopy", 0x1D6: "TECut", 0x1D7: "TEDelete",
    0x1D8: "TEActivate", 0x1D9: "TEDeactivate", 0x1DA: "TEIdle", 0x1DB: "TEPaste", 0x1DC: "TEKey",
    0x1DD: "TEScroll", 0x1DE: "TEInsert", 0x1DF: "TESetJust", 0x1E0: "Munger", 0x1E1: "HandToHand",
    0x1E2: "PtrToXHand", 0x1E3: "PtrToHand", 0x1E4: "HandAndHand", 0x1E5: "InitPack", 0x1E6: "InitAllPacks",
    0x1E7: "Pack0", 0x1E8: "Pack1", 0x1E9: "Pack2", 0x1EA: "Pack3", 0x1EB: "FP68K", 0x1EC: "Elems68K",
    0x1ED: "Pack6", 0x1EE: "DECSTR68K", 0x1EF: "PtrAndHand", 0x1F0: "LoadSeg", 0x1F1: "UnLoadSeg",
    0x1F2: "Launch", 0x1F3: "Chain", 0x1F4: "ExitToShell", 0x1F5: "GetAppParms", 0x1F6: "GetResFileAttrs",
    0x1F7: "SetResFileAttrs", 0x1F9: "InfoScrap", 0x1FA: "UnlodeScrap", 0x1FB: "LodeScrap", 0x1FC: "ZeroScrap",
    0x1FD: "GetScrap", 0x1FE: "PutScrap", 0x1FF: "Debugger",
}


def trap_name(word):
    if word & 0x0800:
        return TOOLBOX_TRAPS.get(word & 0x03FF)
    return OS_TRAPS.get(word & 0x00FF)


def resources(fork):
    """Yields (type, id, name, data) for each resource in a resource fork."""
    data_offset, map_offset, _, map_length = struct.unpack(">IIII", fork[:16])
    rmap = fork[map_offset:map_offset + map_length]
    types_offset, names_offset = struct.unpack(">HH", rmap[24:28])
    count = struct.unpack(">H", rmap[types_offset:types_offset + 2])[0] + 1
    for i in range(count):
        entry = types_offset + 2 + 8 * i
        rtype, last, refs = struct.unpack(">4sHH", rmap[entry:entry + 8])
        for j in range(last + 1):
            ref = types_offset + refs + 12 * j
            rid, name_at, attrs_offset = struct.unpack(">hHI", rmap[ref:ref + 8])
            at = data_offset + (attrs_offset & 0xFFFFFF)
            length = struct.unpack(">I", fork[at:at + 4])[0]
            name = ""
            if name_at != 0xFFFF:
                n = rmap[names_offset + name_at]
                name = rmap[names_offset + name_at + 1:names_offset + name_at + 1 + n].decode("mac_roman")
            yield rtype.decode("mac_roman"), rid, name, fork[at + 4:at + 4 + length]


def disassemble(code, base, out):
    md = capstone.Cs(capstone.CS_ARCH_M68K, capstone.CS_MODE_M68K_000)
    at = 0
    while at + 1 < len(code):
        word = (code[at] << 8) | code[at + 1]
        if word & 0xF000 == 0xA000:
            name = trap_name(word)
            text = f"_{name}" if name else f"dc.w    ${word:04x}  ; A-line trap"
            out.write(f"{base + at:06X}: {word:04X}{'':16}{text}\n")
            at += 2
            continue
        insn = next(md.disasm(code[at:at + 10], base + at, 1), None)
        if insn is None:
            out.write(f"{base + at:06X}: {word:04X}{'':16}dc.w    ${word:04x}\n")
            at += 2
            continue
        raw = " ".join(insn.bytes[k:k + 2].hex().upper() for k in range(0, insn.size, 2))
        out.write(f"{base + at:06X}: {raw:<20}{insn.mnemonic:<8}{insn.op_str}\n")
        at += insn.size


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("file", help="a resource fork (NAME.rsrc, or FILE/..namedfork/rsrc), or code with --raw")
    parser.add_argument("type", nargs="?", help="the resource type, such as PDEF or CODE")
    parser.add_argument("id", nargs="?", type=int, help="the resource ID")
    parser.add_argument("--raw", action="store_true", help="the file is bare code, not a resource fork")
    parser.add_argument("--base", type=lambda s: int(s, 0), default=0, help="the address of the code's first byte")
    args = parser.parse_args()

    data = open(args.file, "rb").read()
    if args.raw:
        disassemble(data, args.base, sys.stdout)
        return
    if args.type is None:
        for rtype, rid, name, body in resources(data):
            print(f"{rtype} {rid} {len(body)} {name}".rstrip())
        return
    for rtype, rid, _, body in resources(data):
        if rtype.rstrip() == args.type.rstrip() and (args.id is None or rid == args.id):
            disassemble(body, args.base, sys.stdout)
            return
    sys.exit(f"No {args.type} {args.id} in {args.file}")


if __name__ == "__main__":
    main()
