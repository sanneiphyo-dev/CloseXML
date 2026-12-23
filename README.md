# CloseXML နမူနာ ပရောဂျက်

ဤပရောဂျက်သည် **.NET 10** နှင့် **ClosedXML** (`0.105.1`) library ကို အသုံးပြု၍ Excel (`.xlsx`) ဖိုင် ဖန်တီးပုံကို ပြသထားသော Console Application နမူနာ ဖြစ်ပါသည်။

## ClosedXML ဆိုတာ ဘာလဲ?

**ClosedXML** သည် C# / .NET အတွက် Excel ဖိုင်များ (`.xlsx`, `.xlsm`) ကို ဖတ်ခြင်း၊ ရေးခြင်း၊ ပြင်ဆင်ခြင်းများ ပြုလုပ်နိုင်သော အခမဲ့ (Open-source) library တစ်ခု ဖြစ်ပါသည်။

- Microsoft Excel ဆော့ဖ်ဝဲလ်ကို စက်ထဲတွင် ထည့်သွင်းထားရန် မလိုအပ်ပါ။
- OpenXML SDK ကို တိုက်ရိုက်သုံးရတာထက် ပိုမိုလွယ်ကူပြီး ရှင်းလင်းသော syntax ရှိပါသည်။
- `DataTable` ထည့်သွင်းခြင်း၊ Formula ရေးခြင်း၊ Font/Color/Border styling လုပ်ခြင်းနှင့် Column အကျယ် အလိုအလျောက်ညှိခြင်း (Auto-fit) စသည်တို့ကို လွယ်ကူစွာ ပြုလုပ်နိုင်ပါသည်။

## ပရောဂျက် ဖွဲ့စည်းပုံ

- `CloseXML.slnx` - Solution ဖိုင်
- `CloseXML/CloseXML.csproj` - Project ဖိုင် (`ClosedXML` NuGet package ထည့်သွင်းထားပြီး)
- `CloseXML/Program.cs` - နမူနာ Excel report ထုတ်ပေးသည့် အဓိက ကုဒ်

## `Program.cs` ကုဒ်၏ အလုပ်လုပ်ပုံ

1. **နမူနာ Data ပြင်ဆင်ခြင်း (`DataTable`)**
   - `Product`, `Qty`, `Price` column များပါဝင်သော `DataTable` (`SalesReport`) တစ်ခုကို တည်ဆောက်ပြီး နမူနာဒေတာ ၃ ကြောင်း (Apple, Orange, Banana) ထည့်ထားပါသည်။
2. **Excel Workbook အသစ် ဆောက်ခြင်း (`XLWorkbook`)**
   - `using (var workbook = new XLWorkbook())` ဖြင့် Workbook အသစ်ဖန်တီးပြီး `workbook.Worksheets.Add(dt, "Sales")` ဖြင့် `DataTable` ကို `Sales` အမည်ရှိ worksheet ထဲ တစ်ခါတည်း ထည့်လိုက်ပါသည်။ Header နှင့် Table style ကို အလိုအလျောက် ထည့်ပေးပါသည်။
3. **Total Column ထည့်ခြင်း**
   - `D1` cell တွင် `"Total"` ဟု header ရေးပြီး ဒေတာတစ်ကြောင်းချင်းစီအတွက် `=B{row}*C{row}` formula ဖြင့် `Qty * Price` ကို တွက်ချက်ထားပါသည်။
4. **Grand Total ထည့်ခြင်း**
   - အောက်ဆုံး row တွင် `"Grand Total:"` ကို စာလုံးအထူ (`Bold`) ဖြင့် ရေးပြီး `=SUM(D2:D{lastRow})` formula ဖြင့် စုစုပေါင်းကို တွက်ထားပါသည်။ နောက်ခံအရောင်ကိုလည်း `XLColor.LightYellow` ဖြင့် အလှဆင်ထားပါသည်။
5. **Column အကျယ် ညှိခြင်း**
   - `worksheet.Columns().AdjustToContents()` ဖြင့် စာလုံးအကျယ်နှင့် အံဝင်ခွင်ကျ ဖြစ်အောင် အလိုအလျောက် ညှိပေးပါသည်။
6. **ဖိုင်အဖြစ် သိမ်းဆည်းခြင်း**
   - `workbook.SaveAs("SalesReport.xlsx")` ဖြင့် Excel ဖိုင်အဖြစ် သိမ်းဆည်းပေးပါသည်။

## အသုံးပြုနည်း (Run နည်း)

1. Terminal / PowerShell ကို ဖွင့်ပြီး ပရောဂျက် directory ထဲသို့ ဝင်ပါ။
2. အောက်ပါ command ဖြင့် run ပါ။

```powershell
dotnet run --project CloseXML/CloseXML.csproj
```

အောင်မြင်စွာ run ပြီးပါက လက်ရှိ directory ထဲတွင် `SalesReport.xlsx` ဖိုင် ထွက်လာမည် ဖြစ်ပါသည်။

## NuGet Package ထည့်သွင်းနည်း (အသစ်ပြန်လုပ်လိုပါက)

```powershell
dotnet add CloseXML/CloseXML.csproj package ClosedXML
```
