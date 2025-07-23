# Check for weekly recurring conflicts over next 3 months
python script.py 60 -r -p weekly -l 90

# Check for biweekly conflicts, limiting to 10 occurrences
python script.py 30 -r -p biweekly -c 10

# Summary mode with recurring conflict detection
python script.py 60 -s -r