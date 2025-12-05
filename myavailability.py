import win32com.client
from datetime import datetime, timedelta
import dateutil.parser as parser
import argparse
import sys

def get_next_weekdays(num_weekdays):
    """
    Get the next N weekdays (excluding weekends)
    """
    days = []
    current = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    
    while len(days) < num_weekdays:
        if current.weekday() < 5:  # Monday=0, Friday=4
            days.append(current)
        current += timedelta(days=1)
    
    return min(days), max(days) + timedelta(days=1)

def get_outlook_appointments(days_ahead=None, weekdays_only=True, extended_lookhead=None):
    """
    Retrieve appointments from Outlook for the specified period
    extended_lookhead: additional days to check for recurring meeting conflicts
    """
    try:
        # Connect to Outlook
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        calendar = outlook.GetDefaultFolder(9)  # 9 = olFolderCalendar
        
        # Define date range
        if weekdays_only and days_ahead:
            start_date, end_date = get_next_weekdays(days_ahead)
        else:
            start_date = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
            end_date = start_date + timedelta(days=days_ahead or 7)
        
        # Extended end date for checking recurring conflicts
        extended_end_date = end_date
        if extended_lookhead:
            extended_end_date = start_date + timedelta(days=extended_lookhead)
        
        period_desc = f"next {days_ahead} weekdays" if weekdays_only else f"next {days_ahead or 7} days"
        if extended_lookhead:
            print(f"Checking calendar for {period_desc} ({start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')})")
            print(f"Also checking for recurring conflicts up to {extended_end_date.strftime('%Y-%m-%d')}")
        else:
            print(f"Checking calendar for {period_desc} ({start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')})")
        
        # Get appointments in date range (including extended range for recurring check)
        appointments = calendar.Items
        appointments.Sort("[Start]")
        appointments.IncludeRecurrences = True
        
        # Filter appointments by date range (use extended range)
        restriction = f"[Start] >= '{start_date.strftime('%m/%d/%Y')}' AND [Start] < '{extended_end_date.strftime('%m/%d/%Y')}'"
        filtered_appointments = appointments.Restrict(restriction)
        
        busy_times = []
        extended_busy_times = []  # For the extended period
        
        print("\n=== EXISTING APPOINTMENTS ===")
        for appointment in filtered_appointments:
            start_time = appointment.Start
            end_time = appointment.End
            subject = appointment.Subject
            
            # Convert to Python datetime objects and remove timezone info
            if hasattr(start_time, 'strftime'):
                start_dt = start_time.replace(tzinfo=None) if hasattr(start_time, 'tzinfo') else start_time
            else:
                start_dt = parser.parse(str(start_time)).replace(tzinfo=None)
                
            if hasattr(end_time, 'strftime'):
                end_dt = end_time.replace(tzinfo=None) if hasattr(end_time, 'tzinfo') else end_time
            else:
                end_dt = parser.parse(str(end_time)).replace(tzinfo=None)
            
            # Add to appropriate lists
            if start_dt < end_date:
                busy_times.append((start_dt, end_dt))
                print(f"• {start_dt.strftime('%a %m/%d %I:%M %p')} - {end_dt.strftime('%I:%M %p')}: {subject}")
            
            # Always add to extended list for recurring conflict checking
            extended_busy_times.append((start_dt, end_dt))
        
        return busy_times, extended_busy_times, start_date, end_date, extended_end_date
        
    except Exception as e:
        print(f"Error accessing Outlook: {e}")
        print("Make sure Outlook is running and you have the pywin32 library installed.")
        print("Install with: pip install pywin32")
        return [], [], None, None, None

def check_recurring_conflicts(slot_time, meeting_duration, extended_busy_times, 
                            recurrence_pattern, extended_end_date, recurrence_count=None):
    """
    Check if a proposed time slot would conflict with existing appointments
    when scheduled as a recurring meeting.
    
    recurrence_pattern: 'daily', 'weekly', 'biweekly', 'monthly'
    recurrence_count: number of occurrences to check (if None, checks until extended_end_date)
    """
    conflicts = []
    slot_end_time = slot_time + meeting_duration
    
    # Calculate recurrence delta
    if recurrence_pattern == 'daily':
        delta = timedelta(days=1)
    elif recurrence_pattern == 'weekly':
        delta = timedelta(weeks=1)
    elif recurrence_pattern == 'biweekly':
        delta = timedelta(weeks=2)
    elif recurrence_pattern == 'monthly':
        delta = timedelta(days=30)  # Approximate
    else:
        return []  # Invalid pattern
    
    current_occurrence = slot_time
    occurrence_count = 0
    
    while (current_occurrence < extended_end_date and 
           (recurrence_count is None or occurrence_count < recurrence_count)):
        
        current_end = current_occurrence + meeting_duration
        
        # Check for conflicts with this occurrence
        for busy_start, busy_end in extended_busy_times:
            # Skip weekends for weekly/biweekly patterns
            if recurrence_pattern in ['weekly', 'biweekly'] and current_occurrence.weekday() >= 5:
                break
                
            # Check for overlap
            if (current_occurrence < busy_end and current_end > busy_start):
                conflicts.append({
                    'occurrence_date': current_occurrence,
                    'conflict_start': busy_start,
                    'conflict_end': busy_end,
                    'occurrence_number': occurrence_count + 1
                })
                break
        
        current_occurrence += delta
        occurrence_count += 1
    
    return conflicts

def suggest_available_times(busy_times, extended_busy_times, start_date, end_date, extended_end_date,
                          work_start_hour=8, work_end_hour=17, 
                          meeting_duration_minutes=60, summary_mode=False,
                          check_recurring=False, recurrence_pattern='weekly', recurrence_count=None,
                          free_only=False):
    """
    Suggest available time slots based on busy times, with optional recurring conflict checking
    """
    if not start_date or not end_date:
        return []
    
    print(f"\n=== AVAILABLE TIME SUGGESTIONS ===")
    print(f"\n======= MOUNTAIN TIMEZONE ========")
    if check_recurring:
        print(f"Checking for {recurrence_pattern} recurring meeting conflicts")
    
    if summary_mode:
        print(f"Available blocks that can accommodate a {meeting_duration_minutes}-minute meeting:")
    else:
        print(f"Looking for {meeting_duration_minutes}-minute slots between {work_start_hour}:00 and {work_end_hour}:00")
    
    available_slots = []
    meeting_duration = timedelta(minutes=meeting_duration_minutes)
    
    # Check each day
    current_date = start_date
    while current_date < end_date:
        # Skip weekends
        if current_date.weekday() >= 5:  # 5=Saturday, 6=Sunday
            current_date += timedelta(days=1)
            continue
            
        print(f"\n--- {current_date.strftime('%A, %B %d, %Y')} ---")
        
        # Get busy times for this day
        day_busy_times = [(start, end) for start, end in busy_times 
                         if start.date() == current_date.date()]
        
        # Sort by start time and merge overlapping intervals
        day_busy_times.sort(key=lambda x: x[0])
        if day_busy_times:
            merged = []
            for start, end in day_busy_times:
                if merged and start <= merged[-1][1]:
                    # Overlap or adjacent - merge with the last interval
                    merged[-1] = (merged[-1][0], max(merged[-1][1], end))
                else:
                    merged.append((start, end))
            day_busy_times = merged
        
        # Check for availability throughout the work day
        work_start = current_date.replace(hour=work_start_hour, minute=0, second=0, microsecond=0)
        work_end = current_date.replace(hour=work_end_hour, minute=0, second=0, microsecond=0)
        
        # Find available blocks
        available_blocks = []
        available_today = []
        
        if not day_busy_times:
            # Entire day is free
            if summary_mode:
                available_blocks.append((work_start, work_end))
            else:
                current_time = work_start
                while current_time + meeting_duration <= work_end:
                    # Only allow slots within work hours
                    if current_time >= work_start and (current_time + meeting_duration) <= work_end:
                        available_today.append(current_time)
                    current_time += timedelta(minutes=30)  # 30-minute intervals
        else:
            # Check before first appointment
            first_appointment_start = day_busy_times[0][0]
            if work_start + meeting_duration <= first_appointment_start:
                if summary_mode:
                    block_start = max(work_start, work_start)
                    block_end = min(first_appointment_start, work_end)
                    if block_end - block_start >= meeting_duration:
                        available_blocks.append((block_start, block_end))
                else:
                    current_time = work_start
                    while current_time + meeting_duration <= first_appointment_start:
                        if current_time >= work_start and (current_time + meeting_duration) <= work_end:
                            available_today.append(current_time)
                        current_time += timedelta(minutes=30)
            
            # Check gaps between appointments
            for i in range(len(day_busy_times) - 1):
                gap_start = day_busy_times[i][1]  # End of current appointment
                gap_end = day_busy_times[i + 1][0]  # Start of next appointment
                if gap_end - gap_start >= meeting_duration:
                    if summary_mode:
                        block_start = max(gap_start, work_start)
                        block_end = min(gap_end, work_end)
                        if block_end - block_start >= meeting_duration:
                            available_blocks.append((block_start, block_end))
                    else:
                        current_time = max(gap_start, work_start)
                        # Round up to next 30-minute mark
                        if current_time.minute % 30 != 0:
                            minutes_to_add = 30 - (current_time.minute % 30)
                            current_time += timedelta(minutes=minutes_to_add)
                            current_time = current_time.replace(second=0, microsecond=0)
                        while current_time + meeting_duration <= min(gap_end, work_end):
                            if current_time >= work_start and (current_time + meeting_duration) <= work_end:
                                available_today.append(current_time)
                            current_time += timedelta(minutes=30)
            
            # Check after last appointment
            last_appointment_end = day_busy_times[-1][1]
            if last_appointment_end + meeting_duration <= work_end:
                if summary_mode:
                    block_start = max(last_appointment_end, work_start)
                    block_end = work_end
                    if block_end - block_start >= meeting_duration:
                        available_blocks.append((block_start, block_end))
                else:
                    current_time = max(last_appointment_end, work_start)
                    # Round up to next 30-minute mark
                    if current_time.minute % 30 != 0:
                        minutes_to_add = 30 - (current_time.minute % 30)
                        current_time += timedelta(minutes=minutes_to_add)
                        current_time = current_time.replace(second=0, microsecond=0)
                    while current_time + meeting_duration <= work_end:
                        if current_time >= work_start and (current_time + meeting_duration) <= work_end:
                            available_today.append(current_time)
                        current_time += timedelta(minutes=30)
        
        # Display results for today with recurring conflict checking
        if summary_mode:
            if available_blocks:
                for block_start, block_end in available_blocks:
                    duration_minutes = int((block_end - block_start).total_seconds() / 60)
                    conflict_info = ""
                    conflicts = []
                    if check_recurring:
                        conflicts = check_recurring_conflicts(
                            block_start, meeting_duration, extended_busy_times,
                            recurrence_pattern, extended_end_date, recurrence_count
                        )
                        if conflicts:
                            conflict_info = f" ⚠️ RECURRING CONFLICTS: {len(conflicts)} future occurrences"
                        else:
                            conflict_info = " ✓ No recurring conflicts"
                    if free_only and conflicts:
                        continue
                    print(f"  ✓ {block_start.strftime('%I:%M %p')} - {block_end.strftime('%I:%M %p')} ({duration_minutes} min available){conflict_info}")
            else:
                print("  No available blocks found")
        else:
            if available_today:
                slots_to_show = available_today[:6] if not check_recurring else available_today
                for slot in slots_to_show:
                    end_time = slot + meeting_duration
                    conflict_info = ""
                    conflicts = []
                    if check_recurring:
                        conflicts = check_recurring_conflicts(
                            slot, meeting_duration, extended_busy_times,
                            recurrence_pattern, extended_end_date, recurrence_count
                        )
                        if conflicts:
                            conflict_info = f" ⚠️ {len(conflicts)} recurring conflicts"
                            first_conflict = conflicts[0]
                            conflict_date = first_conflict['occurrence_date'].strftime('%m/%d')
                            conflict_info += f" (first: {conflict_date})"
                        else:
                            conflict_info = " ✓ No recurring conflicts"
                    if free_only and conflicts:
                        continue
                    print(f"  ✓ {slot.strftime('%I:%M %p')} - {end_time.strftime('%I:%M %p')}{conflict_info}")
                
                if not check_recurring and len(available_today) > 6:
                    print(f"  ... and {len(available_today) - 6} more slots")
            else:
                print("  No available slots found")
        
        available_slots.extend(available_today)
        current_date += timedelta(days=1)
    
    return available_slots

def main():
    parser = argparse.ArgumentParser(description="Find available meeting slots in your Outlook calendar")
    parser.add_argument("-u", "--duration_of_meeting", type=int, default=30, nargs="?", help="Meeting duration in minutes (default: 30)")
    parser.add_argument("-d", "--days_to_look_ahead", type=int, default=7, 
                       help="Number of weekdays to look ahead (default: 7)")
    parser.add_argument("-s", "--summary", action="store_true",
                       help="Summary mode: show available time blocks instead of individual slots (default: True)")
    parser.add_argument("-r", "--recurring", action="store_true",
                       help="Check for recurring meeting conflicts")
    parser.add_argument("-p", "--pattern", choices=['daily', 'weekly', 'biweekly', 'monthly'], 
                       default='weekly', help="Recurrence pattern (default: weekly)")
    parser.add_argument("-l", "--lookhead", type=int, default=90,
                       help="Days to look ahead for recurring conflicts (default: 90)")
    parser.add_argument("-c", "--count", type=int,
                       help="Number of recurring occurrences to check (default: check until lookhead date)")
    parser.add_argument("--start-time", type=int, default=8,
                       help="Start of time window (hour in 24-hour format, default: 8)")
    parser.add_argument("--end-time", type=int, default=17,
                       help="End of time window (hour in 24-hour format, default: 17)")
    parser.add_argument("-f", "--free", action="store_true", help="Only show times with no recurring conflicts (use with -r)")
    
    args = parser.parse_args()
    
    # Validate arguments
    if args.duration_of_meeting <= 0:
        print("Error: Duration must be a positive number of minutes")
        sys.exit(1)
        
    if args.days_to_look_ahead <= 0:
        print("Error: Days must be a positive number")
        sys.exit(1)
        
    if args.start_time < 0 or args.start_time > 23:
        print("Error: Start time must be between 0 and 23")
        sys.exit(1)
        
    if args.end_time < 0 or args.end_time > 23:
        print("Error: End time must be between 0 and 23")
        sys.exit(1)
        
    if args.start_time >= args.end_time:
        print("Error: Start time must be before end time")
        sys.exit(1)
    
    print("Outlook Calendar Availability Checker")
    print("=====================================")
    mode_desc = "time blocks" if args.summary else "individual slots"
    recurring_desc = f" (checking {args.pattern} recurring conflicts)" if args.recurring else ""
    time_window = f" between {args.start_time}:00-{args.end_time}:00"
    print(f"Looking for {args.duration_of_meeting}-minute meeting {mode_desc} over the next {args.days_to_look_ahead} weekdays{time_window}{recurring_desc}")
    
    # Get appointments from Outlook
    extended_lookhead = args.lookhead if args.recurring else None
    busy_times, extended_busy_times, start_date, end_date, extended_end_date = get_outlook_appointments(
        days_ahead=args.days_to_look_ahead, weekdays_only=True, extended_lookhead=extended_lookhead)
    
    if not start_date:
        print("Failed to retrieve calendar data.")
        return
    
    if not busy_times:
        print(f"\nNo appointments found in the next {args.days_to_look_ahead} weekdays!")
        print("Your calendar appears to be completely free.")
    
    # Suggest available times
    available_slots = suggest_available_times(
        busy_times, 
        extended_busy_times,
        start_date, 
        end_date,
        extended_end_date,
        work_start_hour=args.start_time,
        work_end_hour=args.end_time,
        meeting_duration_minutes=args.duration_of_meeting,
        summary_mode=args.summary,
        check_recurring=args.recurring,
        recurrence_pattern=args.pattern,
        recurrence_count=args.count,
        free_only=args.free
    )
    
    if not args.summary:
        conflict_note = " (some may have recurring conflicts)" if args.recurring else ""
        print(f"\nFound {len(available_slots)} total available {args.duration_of_meeting}-minute slots over the next {args.days_to_look_ahead} weekdays{conflict_note}.")

if __name__ == "__main__":
    main()