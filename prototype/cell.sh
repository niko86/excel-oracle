#!/bin/sh
# One package through the cell route: open, Enable Macros, =Probe() and =NoSuchFunction(), read back, tidy.
d=$(dirname "$0"); pkg=$1
open -g -a "Microsoft Excel" "$pkg"
for i in $(seq 1 60); do
  osascript -e 'tell application "System Events" to tell process "Microsoft Excel" to exists (first window whose value of attribute "AXSubrole" is "AXDialog")' 2>/dev/null | grep -q true && break
  sleep 0.5
done
pid=$(pgrep -x "Microsoft Excel"); echo "pid $pid"
echo "--- screen at open:"; osascript "$d/snap.applescript" 2>&1
osascript -e 'tell application "System Events" to tell process "Microsoft Excel" to click button "Enable Macros" of (first window whose value of attribute "AXSubrole" is "AXDialog")' >/dev/null 2>&1
sleep 2
echo "--- cells:"
osascript <<'AS' 2>&1 &
with timeout of 30 seconds
	tell application "Microsoft Excel"
		set s to worksheet 1 of active workbook
		set formula of range "A1" of s to "=Probe()"
		set formula of range "B1" of s to "=NoSuchFunction()"
		calculate
		set a to string value of range "A1" of s
		set b to string value of range "B1" of s
		return "A1 =Probe() -> class " & ((class of a) as text) & " [" & (a as text) & "]" & linefeed & "B1 =NoSuchFunction() -> class " & ((class of b) as text) & " [" & (b as text) & "]"
	end tell
end timeout
AS
job=$!
sleep 5; echo "--- screen after the formulas:"; osascript "$d/snap.applescript" 2>&1
wait $job
kill -0 "$pid" 2>/dev/null && echo "pid $pid alive" || echo "pid $pid GONE"
osascript -e 'with timeout of 20 seconds
tell application "Microsoft Excel"
close every workbook saving no
quit saving no
end tell
end timeout' 2>&1
for i in $(seq 1 20); do kill -0 "$pid" 2>/dev/null || { echo "Excel quit"; break; }; sleep 1; done
