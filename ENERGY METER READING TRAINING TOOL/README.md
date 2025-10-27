# ⚡ Energy Meter Reading Training Tool (Excel + VBA)

## 📘 Overview
The **Energy Meter Reading Training Tool** is an Excel-based simulator designed to train **shift-operations staff** on reading **analogue gauges** in an electricity switch station.  
It mimics real-world conditions by animating dial needles using **Excel shapes** and **VBA-driven rotation**, allowing trainees to practise interpreting live gauge readings safely within a digital environment.

---

## 🧩 Features
- 🎯 **Realistic simulation** – Ten animated gauges (two rows of five) replicate actual station dials.  
- 🔁 **Dynamic rotation** – Each gauge’s needle rotates automatically based on cell-driven values.  
- ▶️ **Start/Reset automation** – The `Start_Button()` macro resets colours and initiates a rolling counter that drives simulated readings.  
- 🧮 **Continuous odometer-style movement** – Incrementing cell values simulate live meter variation for time-pressure training.  
- 📊 **Real-time feedback** – Visual rotation updates occur instantly through the `Worksheet_Change` event handler.  
- 🧰 **Low-maintenance design** – Modular VBA code allows easy extension for new gauges or automated scoring.

---

## ⚙️ Technical Summary
| Component | Purpose | Key VBA Methods |
|------------|----------|----------------|
| **Sheet1** | User controls (Start button, reset logic, odometer simulation) | `Start_Button()`, `DoEvents`, `Range.Value` loops |
| **Sheet2** | Gauge interface (shapes & rotation mapping) | `Worksheet_Change`, `Shape.Rotation`, `Application.EnableEvents` |
| **Module1** | Formatting macros (optional) | `Font`, `Interior`, `Selection` properties |
| **Shapes** | Represent switch-station dials | `Group 130–1525` (top/bottom row needles) |

---

## 🧠 How It Works
1. The operator clicks **Start** to begin a training session.  
2. VBA loops update a range of cells (`F2:J2` and `F17:J17`), cycling digits 0–9 like an odometer.  
3. Linked formulas convert these digits into **rotation angles** stored in cells (`F3:J3` and `F18:J18`).  
4. Each change triggers the `Worksheet_Change` event, which rotates the associated **needle shapes** via `.Rotation`.  
5. The trainee reads and records the simulated dial readings as they move.

---

## 🧮 Core VBA Example

```vb
' Event handler controlling needle rotation
Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo SafeExit
    Application.EnableEvents = False

    Dim watch As Range
    Set watch = Me.Range("F3:J3,F18:J18")

    If Intersect(Target, watch) Is Nothing Then GoTo SafeExit

    Me.Shapes("Group 130").Rotation = Me.Range("J3").Value
    Me.Shapes("Group 315").Rotation = Me.Range("I3").Value
    Me.Shapes("Group 49").Rotation  = Me.Range("H3").Value
    Me.Shapes("Group 76").Rotation  = Me.Range("G3").Value
    Me.Shapes("Group 103").Rotation = Me.Range("F3").Value

    Me.Shapes("Group 1525").Rotation = Me.Range("J18").Value
    Me.Shapes("Group 1536").Rotation = Me.Range("I18").Value
    Me.Shapes("Group 1510").Rotation = Me.Range("H18").Value
    Me.Shapes("Group 1515").Rotation = Me.Range("G18").Value
    Me.Shapes("Group 1520").Rotation = Me.Range("F18").Value

SafeExit:
    Application.EnableEvents = True
End Sub
