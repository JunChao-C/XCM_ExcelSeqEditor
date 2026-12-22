namespace ExcelSeqEditor;

internal sealed record MethodIcon(string Path, string Ink, string Fill)
{
    // 20 x 20 line icons keep the action visible without relying on color alone.
    static readonly MethodIcon Switch = new("M2,13 H4 M8,13 A2,2 0 1 1 4,13 A2,2 0 1 1 8,13 M16,13 A2,2 0 1 1 12,13 A2,2 0 1 1 16,13 M16,13 H18 M7,11 L15,5", "#0A7565", "#D9F3EA");
    static readonly MethodIcon Clock = new("M18,10 A8,8 0 1 1 2,10 A8,8 0 1 1 18,10 M10,5 V10 L13,12", "#9D590C", "#FFF0CD");
    static readonly MethodIcon Open = new("M10,2 V10 M5,5 A7,7 0 1 0 15,5", "#12724A", "#D9F2DF");
    static readonly MethodIcon Close = new("M18,10 A8,8 0 1 1 2,10 A8,8 0 1 1 18,10 M7,7 L13,13 M7,13 L13,7", "#576779", "#E5EAF0");
    static readonly MethodIcon Send = new("M2,9 L18,2 L12,18 L9,11 Z M9,11 L18,2", "#255EB1", "#E0ECFF");
    static readonly MethodIcon Receive = new("M10,2 V13 M5,8 L10,13 L15,8 M3,12 V17 H17 V12", "#6749A2", "#EEE7FC");
    static readonly MethodIcon Cycle = new("M3,9 A7,7 0 0 1 16,6 L17,7 M17,3 V7 H13 M17,11 A7,7 0 0 1 4,14 L3,13 M3,17 V13 H7", "#1B6FA9", "#DFF1FD");
    static readonly MethodIcon Stop = new("M18,10 A8,8 0 1 1 2,10 A8,8 0 1 1 18,10 M8,7 V13 M12,7 V13", "#995640", "#F8E6E1");
    static readonly MethodIcon MeasureIcon = new("M2,11 H6 L9,4 L12,16 L15,9 H18", "#136B86", "#D8F0F7");
    static readonly MethodIcon Normal = new("M3,3 H17 V17 H3 Z M6,8 H14 M6,12 H11", "#4C637C", "#E8EFF6");

    public static MethodIcon For(string method, string? category) => method switch
    {
        "Wait" => Clock,
        "DOWrite" or "AOWrite" => Switch,
        "CANOpen" or "LINOpen" or "UDSOpen" => Open,
        "CANClose" or "LINClose" or "UDSClose" or "DOOFF" => Close,
        "CANCycMsg" => Cycle,
        "CANDisCycMsg" => Stop,
        "CANReadSig" or "UDSWriteRead" => Receive,
        "CANWriteFrame" or "LINWrite" or "CANModifyWriteSig" => Send,
        "NumTest" or "StrTest" => MeasureIcon,
        _ => category switch { "仪器" => MeasureIcon, "数字与模拟 I/O" => Switch, _ => Normal }
    };
}
