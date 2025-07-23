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

def get_outlook_appointments(days_ahead=None, weekdays_only=True):
    """
    Retrieve appointments from Outlook for the specified period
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
        
        period_desc = f"next {days_ahead} weekdays" if weekdays_only else f"next {days_ahead or 7} days"
        print(f"Checking calendar for {period_desc} ({start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')})")
        
        # Get appointments in date range
        appointments = calendar.Items
        appointments.Sort("[Start]")
        appointments.IncludeRecurrences = True
        
        # Filter appointments by date range
        restriction = f"[Start] >= '{start_date.strftime('%m/%d/%Y')}' AND [Start] < '{end_date.strftime('%m/%d/%Y')}'"
        filtered_appointments = appointments.Restrict(restriction)
        
        busy_times = []
        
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
            
            busy_times.append((start_dt, end_dt))
            print(f"• {start_dt.strftime('%a %m/%d %I:%M %p')} - {end_dt.strftime('%I:%M %p')}: {subject}")
        
        return busy_times, start_date, end_date
        
    except Exception as e:
        print(f"Error accessing Outlook: {e}")
        print("Make sure Outlook is running and you have the pywin32 library installed.")
        print("Install with: pip install pywin32")
        return [], None, None

def suggest_available_times(busy_times, start_date, end_date, 
                          work_start_hour=9, work_end_hour=17, 
                          meeting_duration_minutes=60, summary_mode=False):
    """
    Suggest available time slots based on busy times
    """
    if not start_date or not end_date:
        return []
    
    print(f"\n=== AVAILABLE TIME SUGGESTIONS ===")
    if summary_mode:
        print(f"Available blocks that can accommodate a {meeting_duration_minutes}-minute meeting:")
    else:
        print(f"Looking for {meeting_duration_minutes}-minute slots between {work_start_hour}:00 AM and {work_end_hour}:00 PM")
    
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
        
        # Sort by start time
        day_busy_times.sort(key=lambda x: x[0])
        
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
                    available_today.append(current_time)
                    current_time += timedelta(minutes=30)  # 30-minute intervals
        else:
            # Check before first appointment
            first_appointment_start = day_busy_times[0][0]
            if work_start + meeting_duration <= first_appointment_start:
                if summary_mode:
                    available_blocks.append((work_start, first_appointment_start))
                else:
                    current_time = work_start
                    while current_time + meeting_duration <= first_appointment_start:
                        available_today.append(current_time)
                        current_time += timedelta(minutes=30)
            
            # Check gaps between appointments
            for i in range(len(day_busy_times) - 1):
                gap_start = day_busy_times[i][1]  # End of current appointment
                gap_end = day_busy_times[i + 1][0]  # Start of next appointment
                
                if gap_end - gap_start >= meeting_duration:
                    if summary_mode:
                        available_blocks.append((gap_start, gap_end))
                    else:
                        current_time = gap_start
                        # Round up to next 30-minute mark
                        if current_time.minute % 30 != 0:
                            minutes_to_add = 30 - (current_time.minute % 30)
                            current_time += timedelta(minutes=minutes_to_add)
                            current_time = current_time.replace(second=0, microsecond=0)
                        
                        while current_time + meeting_duration <= gap_end:
                            available_today.append(current_time)
                            current_time += timedelta(minutes=30)
            
            # Check after last appointment
            last_appointment_end = day_busy_times[-1][1]
            if last_appointment_end + meeting_duration <= work_end:
                if summary_mode:
                    available_blocks.append((last_appointment_end, work_end))
                else:
                    current_time = last_appointment_end
                    # Round up to next 30-minute mark
                    if current_time.minute % 30 != 0:
                        minutes_to_add = 30 - (current_time.minute % 30)
                        current_time += timedelta(minutes=minutes_to_add)
                        current_time = current_time.replace(second=0, microsecond=0)
                    
                    while current_time + meeting_duration <= work_end:
                        available_today.append(current_time)
                        current_time += timedelta(minutes=30)
        
        # Display results for today
        if summary_mode:
            if available_blocks:
                for block_start, block_end in available_blocks:
                    duration_minutes = int((block_end - block_start).total_seconds() / 60)
                    print(f"  ✓ {block_start.strftime('%I:%M %p')} - {block_end.strftime('%I:%M %p')} ({duration_minutes} min available)")
            else:
                print("  No available blocks found")
        else:
            if available_today:
                for slot in available_today[:6]:  # Show first 6 slots
                    end_time = slot + meeting_duration
                    print(f"  ✓ {slot.strftime('%I:%M %p')} - {end_time.strftime('%I:%M %p')}")
                if len(available_today) > 6:
                    print(f"  ... and {len(available_today) - 6} more slots")
            else:
                print("  No available slots found")
        
        available_slots.extend(available_today)
        current_date += timedelta(days=1)
    
    return available_slots

def main():
    parser = argparse.ArgumentParser(description="Find available meeting slots in your Outlook calendar")
    parser.add_argument("duration", type=int, help="Meeting duration in minutes")
    parser.add_argument("-d", "--days", type=int, default=7, 
                       help="Number of weekdays to look ahead (default: 7)")
    parser.add_argument("-s", "--summary", action="store_true",
                       help="Summary mode: show available time blocks instead of individual slots")
    
    args = parser.parse_args()
    
    # Validate arguments
    if args.duration <= 0:
        print("Error: Duration must be a positive number of minutes")
        sys.exit(1)
        
    if args.days <= 0:
        print("Error: Days must be a positive number")
        sys.exit(1)
    
    print("Outlook Calendar Availability Checker")
    print("=====================================")
    mode_desc = "time blocks" if args.summary else "individual slots"
    print(f"Looking for {args.duration}-minute meeting {mode_desc} over the next {args.days} weekdays")
    
    # Get appointments from Outlook
    busy_times, start_date, end_date = get_outlook_appointments(days_ahead=args.days, weekdays_only=True)
    
    if not start_date:
        print("Failed to retrieve calendar data.")
        return
    
    if not busy_times:
        print(f"\nNo appointments found in the next {args.days} weekdays!")
        print("Your calendar appears to be completely free.")
    
    # Suggest available times
    available_slots = suggest_available_times(
        busy_times, 
        start_date, 
        end_date,
        work_start_hour=9,    # 9 AM
        work_end_hour=17,     # 5 PM
        meeting_duration_minutes=args.duration,
        summary_mode=args.summary
    )
    
    if not args.summary:
        print(f"\nFound {len(available_slots)} total available {args.duration}-minute slots over the next {args.days} weekdays.")

if __name__ == "__main__":
    main()