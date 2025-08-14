import streamlit as st
import pandas as pd
import numpy as np
import io
import xlsxwriter
from datetime import datetime, timedelta
from typing import Dict, List, Tuple, Optional, Union
from collections import defaultdict
import base64
import copy
import random
import traceback

# Set page configuration
st.set_page_config(
    page_title="Math/Stats Lab Schedule Generator",
    page_icon="📊",
    layout="wide"
)


# Function to create a download link for the Excel file

def get_excel_download_link(excel_content, filename):
    """Generates a link to download the Excel file"""

    b64 = base64.b64encode(excel_content).decode()
    return f'<a href="data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,{b64}" download="{filename}">Download Excel File</a>'


# Part 1: Core Classes and Time Management
class TimeSlotManager:
    """Manages time slot operations and normalization"""

    @staticmethod
    def get_standard_slots(start_hour=11, end_hour=19, use_half_hour=True):
        """Get list of standard time slots with configurable parameters"""
        slots = []

        for hour in range(start_hour, end_hour):
            # Convert to 12-hour format
            start_hour_12 = hour if hour <= 12 else hour - 12
            end_hour_12 = (hour + 1) if (hour + 1) <= 12 else (hour + 1) - 12

            # Handle 0 as 12
            if start_hour_12 == 0:
                start_hour_12 = 12
            if end_hour_12 == 0:
                end_hour_12 = 12

            # AM/PM designation
            start_ampm = "am" if hour < 12 else "pm"
            end_ampm = "am" if (hour + 1) < 12 else "pm"

            if use_half_hour:
                # First half-hour slot
                slots.append(f"{start_hour_12} {start_ampm} - {start_hour_12}:30 {start_ampm}")
                # Second half-hour slot
                slots.append(f"{start_hour_12}:30 {start_ampm} - {end_hour_12} {end_ampm}")
            else:
                # Full hour slot
                slots.append(f"{start_hour_12} {start_ampm} - {end_hour_12} {end_ampm}")

        return slots

    @staticmethod
    def parse_time(time_str: str) -> datetime:
        """Parse time string to datetime, handling various formats"""
        try:
            time_str = time_str.upper().strip()

            # List of possible time formats
            formats = [
                '%I:%M%p',  # 3:00PM
                '%I%p',  # 3PM
                '%H:%M',  # 15:00
                '%H%M'  # 1500
            ]

            for fmt in formats:
                try:
                    return datetime.strptime(time_str, fmt)
                except ValueError:
                    continue

            # If no format matches, try to clean the string
            try:
                # Remove spaces between time and AM/PM
                cleaned = time_str.replace(' ', '')
                # Add missing ':00' if needed
                if 'AM' in cleaned or 'PM' in cleaned:
                    if ':' not in cleaned:
                        cleaned = cleaned.replace('AM', ':00AM').replace('PM', ':00PM')
                return datetime.strptime(cleaned, '%I:%M%p')
            except ValueError:
                raise ValueError(f"Unable to parse time: {time_str}")
        except Exception as e:
            raise ValueError(f"Error parsing time '{time_str}': {str(e)}")

    @staticmethod
    def normalize_availability(time_range: str, standard_slots: List[str]) -> List[str]:
        """Convert availability time range to standard slot format"""
        if pd.isna(time_range) or not time_range.strip():
            return []

        try:
            # Split and clean range
            parts = time_range.split('-')
            if len(parts) != 2:
                return []

            start_str, end_str = [t.strip() for t in parts]

            try:
                start_time = TimeSlotManager.parse_time(start_str)
                end_time = TimeSlotManager.parse_time(end_str)
            except ValueError as e:
                st.warning(f"Could not parse time range '{time_range}': {str(e)}")
                return []

            # Map to standard slots
            available_slots = []

            for slot in standard_slots:
                slot_start, slot_end = slot.split(' - ')
                try:
                    slot_start_time = TimeSlotManager.parse_time(slot_start)
                    slot_end_time = TimeSlotManager.parse_time(slot_end)

                    # Include the slot if it falls within availability window
                    if start_time <= slot_start_time and end_time >= slot_end_time:
                        available_slots.append(slot)
                except ValueError:
                    continue

            return available_slots

        except Exception as e:
            st.error(f"Error processing time range {time_range}: {str(e)}")
            return []


class Tutor:
    """Represents a tutor with availability and scheduling information"""

    def __init__(self, first_name: str, last_name: str, subjects: str, weekly_hours: float,
                 max_daily_hours: float = 4.0):
        self.first_name = first_name
        self.last_name = last_name
        self.name = f"{first_name} {last_name}"
        self.subjects = subjects
        self.max_weekly_hours = weekly_hours
        self.max_daily_hours = max_daily_hours
        self.scheduled_slots: Dict[str, List[str]] = defaultdict(list)
        self.availability: Dict[str, List[str]] = defaultdict(list)

    def add_availability(self, day: str, time_ranges: str, standard_slots: List[str]):
        """Process and add tutor availability"""
        if pd.isna(time_ranges) or not time_ranges.strip():
            return

        # Process each time range (allow multiple ranges per day)
        for time_range in time_ranges.split(','):
            time_range = time_range.strip()
            if '-' in time_range:
                slots = TimeSlotManager.normalize_availability(time_range, standard_slots)
                self.availability[day].extend(slots)

        # Remove duplicates while maintaining order
        self.availability[day] = list(dict.fromkeys(self.availability[day]))

    def can_work(self, day: str, time_slot: str) -> bool:
        """Check if tutor can work at given time slot"""
        # Calculate current scheduled hours (account for half-hour slots)
        total_hours = 0
        for day_slots in self.scheduled_slots.values():
            # Count each slot by its duration (0.5 for half-hour, 1.0 for hour)
            for slot in day_slots:
                if ":30" in slot:  # Half-hour slot
                    total_hours += 0.5
                else:  # Full hour slot
                    total_hours += 1.0

        # Check weekly hours limit
        if total_hours >= self.max_weekly_hours:
            return False

        # Calculate daily hours
        daily_hours = 0
        for slot in self.scheduled_slots[day]:
            if ":30" in slot:  # Half-hour slot
                daily_hours += 0.5
            else:  # Full hour slot
                daily_hours += 1.0

        # Check daily hours limit
        if daily_hours >= self.max_daily_hours:
            return False

        # Check availability and existing assignments
        if time_slot not in self.availability[day]:
            return False
        if time_slot in self.scheduled_slots[day]:
            return False

        return True

    def add_scheduled_slot(self, day: str, time_slot: str):
        """Add a scheduled time slot"""
        if time_slot not in self.scheduled_slots[day]:
            self.scheduled_slots[day].append(time_slot)

    def get_scheduled_hours(self, day: str) -> float:
        """Get number of hours scheduled for a day"""
        hours = 0
        for slot in self.scheduled_slots[day]:
            if ":30" in slot:  # Half-hour slot
                hours += 0.5
            else:  # Full hour slot
                hours += 1.0
        return hours


class Schedule:
    """Represents the complete tutoring schedule"""

    def __init__(self, days=None, time_slots=None):
        self.days = days or ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
        self.time_slots = time_slots or TimeSlotManager.get_standard_slots()
        # Initialize the schedule with empty lists for each time slot and day
        self.schedule = {
            day: {
                slot: [] for slot in self.time_slots
            } for day in self.days
        }
        # Track lab closed times
        self.closed_slots = {day: [] for day in self.days}

    def add_tutor(self, day: str, time_slot: str, tutor_name: str, subject: str):
        """Add tutor to schedule"""
        if day in self.schedule and time_slot in self.schedule[day]:
            self.schedule[day][time_slot].append((tutor_name, subject))
        else:
            st.error(f"Cannot add tutor to invalid day/time slot: {day} / {time_slot}")

    def set_slot_closed(self, day: str, time_slot: str, is_closed: bool = True):
        """Mark a time slot as closed or open"""
        if is_closed and time_slot not in self.closed_slots[day]:
            self.closed_slots[day].append(time_slot)
        elif not is_closed and time_slot in self.closed_slots[day]:
            self.closed_slots[day].remove(time_slot)

    def is_slot_closed(self, day: str, time_slot: str) -> bool:
        """Check if a time slot is closed"""
        return time_slot in self.closed_slots[day]

    def get_slot_tutors(self, day: str, time_slot: str) -> List[Tuple[str, str]]:
        """Get tutors assigned to a slot"""
        if day in self.schedule and time_slot in self.schedule[day]:
            return self.schedule[day][time_slot]
        return []


class TutorManager:
    """Manages tutor data and assignments"""

    def __init__(self, standard_slots=None):
        self.tutors: Dict[str, Tutor] = {}
        self.standard_slots = standard_slots or TimeSlotManager.get_standard_slots()
        self.schedule = Schedule(time_slots=self.standard_slots)

    def add_tutor(self, first_name: str, last_name: str, subjects: str, weekly_hours: float,
                  availability: Dict[str, str], max_daily_hours: float = 4.0):
        """Add a tutor manually"""
        try:
            # Normalize subject input
            normalized_subjects = subjects.replace('Math/Stats', 'Math,Stat').replace('Math/Stat', 'Math,Stat')

            # Create tutor
            tutor = Tutor(
                first_name=first_name,
                last_name=last_name,
                subjects=normalized_subjects,
                weekly_hours=float(weekly_hours),
                max_daily_hours=max_daily_hours
            )

            # Process availability
            for day in self.schedule.days:
                if day in availability and availability[day]:
                    tutor.add_availability(day, availability[day], self.standard_slots)

            self.tutors[tutor.name] = tutor
            return tutor
        except Exception as e:
            st.error(f"Error adding tutor {first_name} {last_name}: {str(e)}")
            return None

    def load_tutors_from_dataframe(self, df: pd.DataFrame, replace=True):
        """Load tutor data from DataFrame"""
        success_count = 0
        error_count = 0

        # Make a backup copy of existing tutors if not replacing
        backup_tutors = {}
        if not replace:
            backup_tutors = copy.deepcopy(self.tutors)

        # Clear existing tutors if replacing
        if replace:
            self.tutors = {}

        for _, row in df.iterrows():
            try:
                # Skip invalid rows
                if pd.isna(row['First_Name']) or pd.isna(row['Last_Name']) or pd.isna(row['Subjects']) or pd.isna(
                        row['Weekly_Hours']):
                    continue

                # Create tutor
                tutor = Tutor(
                    first_name=str(row['First_Name']).strip(),
                    last_name=str(row['Last_Name']).strip(),
                    subjects=str(row['Subjects']).replace('Math/Stats', 'Math,Stat')
                    .replace('Math/Stat', 'Math,Stat'),
                    weekly_hours=float(row['Weekly_Hours']),
                    max_daily_hours=float(row.get('Max_Daily_Hours', 4.0))
                )

                # Process availability
                for day in self.schedule.days:
                    if day in row and not pd.isna(row[day]):
                        tutor.add_availability(day, str(row[day]), self.standard_slots)

                self.tutors[tutor.name] = tutor
                success_count += 1

            except Exception as e:
                st.error(f"Error loading tutor {row.get('First_Name', '')} {row.get('Last_Name', '')}: {str(e)}")
                error_count += 1

        # Restore from backup if all failed and we had previous data
        if success_count == 0 and backup_tutors:
            self.tutors = backup_tutors
            st.warning("No valid tutors found in the file. Previous tutor data has been preserved.")

        return success_count, error_count

    def get_available_tutors(self, day: str, time_slot: str) -> List[Tutor]:
        """Get list of available tutors for a time slot"""
        # Skip closed slots
        if self.schedule.is_slot_closed(day, time_slot):
            return []

        return [
            tutor for tutor in self.tutors.values()
            if tutor.can_work(day, time_slot)
        ]

    def convert_availability_to_time_ranges(self, tutor: Tutor) -> Dict[str, List[str]]:
        """Convert tutor's slot-based availability to time range format"""
        time_ranges = {}

        for day, slots in tutor.availability.items():
            if not slots:
                time_ranges[day] = []
                continue

            # Sort slots by time
            sorted_slots = sorted(slots, key=lambda s: s.split(' - ')[0])

            # Group consecutive slots
            ranges = []
            current_range = []

            for slot in sorted_slots:
                if not current_range:
                    current_range = [slot]
                    continue

                last_slot = current_range[-1]
                last_end = last_slot.split(' - ')[1]
                current_start = slot.split(' - ')[0]

                if last_end == current_start:
                    # Slots are consecutive
                    current_range.append(slot)
                else:
                    # End current range and start a new one
                    start_time = current_range[0].split(' - ')[0]
                    end_time = current_range[-1].split(' - ')[1]
                    ranges.append(f"{start_time} - {end_time}")
                    current_range = [slot]

            # Add the last range
            if current_range:
                start_time = current_range[0].split(' - ')[0]
                end_time = current_range[-1].split(' - ')[1]
                ranges.append(f"{start_time} - {end_time}")

            time_ranges[day] = ranges

        return time_ranges

    def update_tutor_availability_with_new_slots(self, old_slots: List[str], new_slots: List[str]) -> Dict[str, Tutor]:
        """Update all tutors' availability when time slots change"""
        updated_tutors = {}

        for name, tutor in self.tutors.items():
            # Get time ranges from current availability
            time_ranges = self.convert_availability_to_time_ranges(tutor)

            # Create a new tutor with same properties
            new_tutor = Tutor(
                first_name=tutor.first_name,
                last_name=tutor.last_name,
                subjects=tutor.subjects,
                weekly_hours=tutor.max_weekly_hours,
                max_daily_hours=tutor.max_daily_hours
            )

            # Add availability with new time slots
            for day, ranges in time_ranges.items():
                for time_range in ranges:
                    new_tutor.add_availability(day, time_range, new_slots)

            updated_tutors[name] = new_tutor

        return updated_tutors


# Part 2: Scheduling Optimizer
class SchedulingOptimizer:
    """Handles optimization of tutor assignments"""

    def __init__(self, tutor_manager: TutorManager):
        self.tutor_manager = tutor_manager
        self.schedule = tutor_manager.schedule
        self.primary_tutors = 3  # Default number of tutors per slot
        self.subject_ratios = {
            'ideal': {'Math': 2, 'Stat': 1},  # 2:1 ratio
            'alternate': {'Math': 1, 'Stat': 1, 'Math,Stat': 1}  # 1:1:1 ratio
        }
        # Track fairness metrics
        self.fairness_weights = {
            'weekly_utilization': 0.4,  # Weight for weekly hours utilized
            'daily_distribution': 0.3,  # Weight for even distribution across days
            'time_preference': 0.3,  # Weight for respecting preferred times
        }

    def create_schedule(self):
        """Create optimized schedule"""
        try:
            # First pass: assign tutors to all slots
            self._assign_primary_tutors()

            # Second pass: balance workload
            self._balance_workload()

            # Third pass: ensure fairness
            self._ensure_fairness()

            return True
        except Exception as e:
            st.error(f"Error in schedule creation: {str(e)}")
            st.error(traceback.format_exc())
            return False

    def _assign_primary_tutors(self):
        """First pass: assign primary tutors to all slots"""
        # Create list of all day-slot combinations for random ordering
        all_slots = []
        for day in self.schedule.days:
            for time_slot in self.schedule.time_slots:
                if not self.schedule.is_slot_closed(day, time_slot):
                    all_slots.append((day, time_slot))

        # Randomize order for fairness
        random.shuffle(all_slots)

        for day, time_slot in all_slots:
            available_tutors = self._get_sorted_available_tutors(day, time_slot)
            if not available_tutors or (not available_tutors.get('Math', []) and
                                        not available_tutors.get('Stat', []) and
                                        not available_tutors.get('Math,Stat', [])):
                continue

            # Try different assignment patterns
            assigned = self._try_assignment_patterns(day, time_slot, available_tutors)
            if not assigned:
                # If standard patterns fail, assign best available combination
                self._assign_best_available(day, time_slot, available_tutors)

    def _try_assignment_patterns(self, day: str, time_slot: str,
                                 available_tutors: Dict[str, List[Tutor]]) -> bool:
        """Try different tutor assignment patterns"""
        math_tutors = available_tutors.get('Math', [])
        stat_tutors = available_tutors.get('Stat', [])
        both_tutors = available_tutors.get('Math,Stat', [])

        # Try 2:1 ratio (2 Math, 1 Stats) or other custom ratio
        math_ratio = self.subject_ratios['ideal'].get('Math', 2)
        stat_ratio = self.subject_ratios['ideal'].get('Stat', 1)

        if (len(math_tutors) >= math_ratio and
                (len(stat_tutors) >= stat_ratio or len(both_tutors) >= stat_ratio)):

            # Assign math tutors
            for _ in range(min(math_ratio, len(math_tutors))):
                if math_tutors:
                    self._assign_tutor(math_tutors.pop(0), day, time_slot)

            # Assign stats tutors
            for _ in range(min(stat_ratio, len(stat_tutors) + len(both_tutors))):
                if stat_tutors:
                    self._assign_tutor(stat_tutors.pop(0), day, time_slot)
                elif both_tutors:
                    self._assign_tutor(both_tutors.pop(0), day, time_slot)
            return True

        # Try 1:1:1 ratio (1 Math, 1 Stats, 1 Both)
        elif (len(math_tutors) >= 1 and
              len(stat_tutors) >= 1 and
              len(both_tutors) >= 1):

            self._assign_tutor(math_tutors.pop(0), day, time_slot)
            self._assign_tutor(stat_tutors.pop(0), day, time_slot)
            self._assign_tutor(both_tutors.pop(0), day, time_slot)
            return True

        return False

    def _assign_best_available(self, day: str, time_slot: str,
                               available_tutors: Dict[str, List[Tutor]]):
        """Assign best available combination of tutors"""
        # Combine all available tutors
        all_tutors = []
        for subj in ['Math', 'Stat', 'Math,Stat']:
            if subj in available_tutors:
                all_tutors.extend(available_tutors[subj])

        if not all_tutors:
            return

        # Sort by availability and workload
        all_tutors.sort(key=lambda t: (
            -len(t.availability[day]),  # More availability is better
            sum(len(slots) for slots in t.scheduled_slots.values())  # Less workload is better
        ))

        # Assign up to primary_tutors
        for tutor in all_tutors[:min(self.primary_tutors, len(all_tutors))]:
            self._assign_tutor(tutor, day, time_slot)

    def _balance_workload(self):
        """Second pass: balance workload across tutors"""
        for day in self.schedule.days:
            overloaded_tutors = self._find_overloaded_tutors(day)
            for tutor in overloaded_tutors:
                self._redistribute_tutor_load(tutor, day)

    def _find_overloaded_tutors(self, day: str) -> List[Tutor]:
        """Find tutors with too many hours in a day"""
        return [
            tutor for tutor in self.tutor_manager.tutors.values()
            if tutor.get_scheduled_hours(day) > tutor.max_daily_hours
        ]

    def _redistribute_tutor_load(self, tutor: Tutor, day: str):
        """Redistribute assignments from overloaded tutor"""
        # Calculate how many slots to reassign
        current_hours = tutor.get_scheduled_hours(day)
        excess_hours = current_hours - tutor.max_daily_hours

        # Convert to number of slots to reassign (handling half-hour slots)
        excess_slots = []
        remaining_excess = excess_hours

        # Sort slots by time to keep consecutive slots together
        day_slots = sorted(tutor.scheduled_slots[day]) if day in tutor.scheduled_slots else []

        for slot in day_slots:
            if remaining_excess <= 0:
                break

            slot_duration = 0.5 if ":30" in slot else 1.0
            if slot_duration <= remaining_excess:
                excess_slots.append(slot)
                remaining_excess -= slot_duration

        if not excess_slots:
            return

        # Sort slots by number of available replacements
        excess_slots.sort(key=lambda slot:
        len(self._get_potential_replacements(day, slot, tutor)))

        # Reassign excess slots
        for time_slot in excess_slots:
            self._reassign_slot(day, time_slot, tutor)

    def _get_potential_replacements(self, day: str, time_slot: str,
                                    original_tutor: Tutor) -> List[Tutor]:
        """Get list of potential replacement tutors"""
        return [
            tutor for tutor in self.tutor_manager.get_available_tutors(day, time_slot)
            if tutor.name != original_tutor.name and
               tutor.get_scheduled_hours(day) < tutor.max_daily_hours
        ]

    def _reassign_slot(self, day: str, time_slot: str, original_tutor: Tutor):
        """Reassign a slot from one tutor to another"""
        replacements = self._get_potential_replacements(day, time_slot, original_tutor)
        if not replacements:
            return

        # Sort replacements by workload
        replacements.sort(key=lambda t: sum(len(slots)
                                            for slots in t.scheduled_slots.values()))

        # Find the tutor's subject
        tutor_subject = None
        tutor_list = self.schedule.get_slot_tutors(day, time_slot)
        idx_to_remove = None

        for i, (name, subj) in enumerate(tutor_list):
            if name == original_tutor.name:
                tutor_subject = subj
                idx_to_remove = i
                break

        if idx_to_remove is not None:
            tutor_list.pop(idx_to_remove)

        if day in original_tutor.scheduled_slots and time_slot in original_tutor.scheduled_slots[day]:
            original_tutor.scheduled_slots[day].remove(time_slot)

        # Assign new tutor (try to match subject if possible)
        matching_replacements = [t for t in replacements if t.subjects == tutor_subject or
                                 t.subjects == 'Math,Stat']

        if matching_replacements:
            self._assign_tutor(matching_replacements[0], day, time_slot)
        elif replacements:
            self._assign_tutor(replacements[0], day, time_slot)

    def _ensure_fairness(self):
        """Third pass: ensure fair treatment among tutors"""
        # Calculate target hours per tutor per week
        total_potential_slots = 0
        for day in self.schedule.days:
            for time_slot in self.schedule.time_slots:
                if not self.schedule.is_slot_closed(day, time_slot):
                    total_potential_slots += 1

        # Get total available tutor hours
        total_available_hours = sum(t.max_weekly_hours for t in self.tutor_manager.tutors.values())

        if total_available_hours > 0:
            # Calculate fairness scores for each tutor
            fairness_scores = self._calculate_fairness_scores()

            # Find tutors with lowest fairness scores
            tutors_by_fairness = sorted(
                self.tutor_manager.tutors.values(),
                key=lambda t: fairness_scores.get(t.name, 0)
            )

            # Try to reassign slots to improve fairness for the least fair tutors
            for tutor in tutors_by_fairness[:int(len(tutors_by_fairness) / 3)]:  # Focus on bottom third
                self._improve_tutor_fairness(tutor, fairness_scores)

    def _calculate_fairness_scores(self) -> Dict[str, float]:
        """Calculate fairness score for each tutor (higher is better)"""
        fairness_scores = {}

        # Get the total max weekly hours for all tutors
        total_max_hours = sum(t.max_weekly_hours for t in self.tutor_manager.tutors.values())
        if total_max_hours == 0:
            return fairness_scores

        for tutor in self.tutor_manager.tutors.values():
            # Calculate weekly utilization score
            scheduled_hours = sum(tutor.get_scheduled_hours(day) for day in self.schedule.days)
            utilization_ratio = scheduled_hours / tutor.max_weekly_hours if tutor.max_weekly_hours > 0 else 0
            weekly_score = min(1.0, utilization_ratio)  # Cap at 1.0

            # Calculate daily distribution score
            days_available = sum(1 for day in self.schedule.days if tutor.availability[day])
            days_scheduled = sum(1 for day in self.schedule.days if tutor.scheduled_slots[day])
            daily_score = days_scheduled / days_available if days_available > 0 else 0

            # Calculate time preference score (how many preferred slots were assigned)
            total_preferred_slots = sum(len(slots) for slots in tutor.availability.values())
            total_assigned_slots = sum(len(slots) for slots in tutor.scheduled_slots.values())
            time_score = total_assigned_slots / total_preferred_slots if total_preferred_slots > 0 else 0

            # Calculate weighted fairness score
            fairness_score = (
                    weekly_score * self.fairness_weights['weekly_utilization'] +
                    daily_score * self.fairness_weights['daily_distribution'] +
                    time_score * self.fairness_weights['time_preference']
            )

            fairness_scores[tutor.name] = fairness_score

        return fairness_scores

    def _improve_tutor_fairness(self, tutor: Tutor, fairness_scores: Dict[str, float]):
        """Try to improve fairness for a specific tutor"""
        # Find tutors with high fairness scores who could give up slots
        high_fairness_tutors = [
            t for t in self.tutor_manager.tutors.values()
            if t.name != tutor.name and fairness_scores.get(t.name, 0) > 0.7
        ]

        if not high_fairness_tutors:
            return

        # Find slots where the tutor is available but not scheduled
        available_slots = []
        for day in self.schedule.days:
            for time_slot in tutor.availability.get(day, []):
                if time_slot not in tutor.scheduled_slots.get(day, []) and not self.schedule.is_slot_closed(day,
                                                                                                            time_slot):
                    available_slots.append((day, time_slot))

        # Sort by slots where high-fairness tutors are already scheduled
        available_slots.sort(
            key=lambda slot: sum(1 for t in high_fairness_tutors
                                 if slot[0] in t.scheduled_slots and slot[1] in t.scheduled_slots[slot[0]]),
            reverse=True
        )

        # Try to reassign some slots to this tutor
        for day, time_slot in available_slots[:3]:  # Limit to 3 reassignments
            self._try_reassign_to_tutor(tutor, day, time_slot, high_fairness_tutors)

    def _try_reassign_to_tutor(self, tutor: Tutor, day: str, time_slot: str, candidates: List[Tutor]):
        """Try to reassign a slot from a high-fairness tutor to a low-fairness tutor"""
        # Check if there are tutors in this slot who are candidates for replacement
        slot_tutors = self.schedule.get_slot_tutors(day, time_slot)
        replaceable_tutors = []

        for name, subject in slot_tutors:
            # Find the tutor object
            for candidate in candidates:
                if candidate.name == name and subject in tutor.subjects.split(','):
                    replaceable_tutors.append((candidate, subject))

        if not replaceable_tutors:
            return

        # Pick a tutor to replace
        candidate, subject = replaceable_tutors[0]

        # Remove the candidate from the slot
        tutor_list = self.schedule.get_slot_tutors(day, time_slot)
        for i, (name, subj) in enumerate(tutor_list):
            if name == candidate.name:
                tutor_list.pop(i)
                break

        if day in candidate.scheduled_slots and time_slot in candidate.scheduled_slots[day]:
            candidate.scheduled_slots[day].remove(time_slot)

        # Assign the new tutor
        self._assign_tutor(tutor, day, time_slot)

    def _get_sorted_available_tutors(self, day: str, time_slot: str) -> Dict[str, List[Tutor]]:
        """Get and sort available tutors by subject"""
        available = {'Math': [], 'Stat': [], 'Math,Stat': []}
        for tutor in self.tutor_manager.get_available_tutors(day, time_slot):
            if tutor.subjects in available:
                available[tutor.subjects].append(tutor)

        # Sort each list by workload
        for subject in available:
            available[subject].sort(key=lambda t: self._calculate_workload_score(t, day))

        return available

    def _calculate_workload_score(self, tutor: Tutor, day: str) -> float:
        """Calculate workload score (lower is better)"""
        daily_hours = tutor.get_scheduled_hours(day)
        total_hours = sum(tutor.get_scheduled_hours(d) for d in self.schedule.days)

        daily_score = daily_hours / max(tutor.max_daily_hours, 0.1)  # Avoid division by zero
        weekly_score = total_hours / max(tutor.max_weekly_hours, 0.1)  # Avoid division by zero

        return daily_score * 0.6 + weekly_score * 0.4

    def _assign_tutor(self, tutor: Tutor, day: str, time_slot: str):
        """Assign tutor to schedule"""
        tutor.add_scheduled_slot(day, time_slot)
        self.schedule.add_tutor(day, time_slot, tutor.name, tutor.subjects)


# Part 3: Analysis
class ScheduleAnalyzer:
    """Analyzes schedule quality and statistics"""

    def __init__(self, schedule: Schedule, tutor_manager: TutorManager):
        self.schedule = schedule
        self.tutor_manager = tutor_manager

    def analyze(self) -> Dict:
        """Analyze complete schedule"""
        coverage = self._analyze_coverage()
        workload = self._analyze_workload()
        fairness = self._analyze_fairness()

        return {
            'coverage': coverage,
            'workload': workload,
            'fairness': fairness,
            'metrics': self._calculate_metrics(coverage, workload, fairness)
        }

    def _analyze_coverage(self) -> Dict:
        """Analyze schedule coverage"""
        coverage = {
            'by_day': defaultdict(lambda: defaultdict(int)),
            'by_time': defaultdict(lambda: defaultdict(int)),
            'by_subject': defaultdict(lambda: defaultdict(int)),
            'covered_slots': 0,
            'total_slots': 0,
            'closed_slots': 0
        }

        for day in self.schedule.days:
            for time_slot in self.schedule.time_slots:
                # Skip closed slots
                if self.schedule.is_slot_closed(day, time_slot):
                    coverage['closed_slots'] += 1
                    continue

                coverage['total_slots'] += 1
                tutors = self.schedule.get_slot_tutors(day, time_slot)

                # Count tutors
                if tutors:
                    coverage['covered_slots'] += 1

                # Count by subject
                for name, subject in tutors:
                    coverage['by_day'][day][subject] += 1
                    coverage['by_time'][time_slot][subject] += 1
                    coverage['by_subject'][subject]['total'] += 1
                    coverage['by_subject'][subject][day] += 1

        return coverage

    def _analyze_workload(self) -> Dict:
        """Analyze tutor workload distribution"""
        workload = {
            'by_tutor': {},
            'by_day': defaultdict(float),
            'overloaded_days': 0,
            'overloaded_tutors': 0,
            'underutilized_tutors': 0,
            'daily_stats': defaultdict(lambda: {'min': float('inf'), 'max': 0, 'avg': 0}),
            'overall_stats': {'min': float('inf'), 'max': 0, 'avg': 0}
        }

        total_hours = 0
        tutor_count = len(self.tutor_manager.tutors)

        for tutor in self.tutor_manager.tutors.values():
            tutor_total = 0
            tutor_data = {
                'daily_hours': {},
                'total_hours': 0,
                'utilization': 0,
                'overloaded_days': 0
            }

            for day in self.schedule.days:
                hours = tutor.get_scheduled_hours(day)
                tutor_total += hours
                tutor_data['daily_hours'][day] = hours
                workload['by_day'][day] += hours

                # Update daily stats
                if hours > 0:
                    workload['daily_stats'][day]['min'] = min(
                        workload['daily_stats'][day]['min'], hours)
                workload['daily_stats'][day]['max'] = max(
                    workload['daily_stats'][day]['max'], hours)

                if tutor_count > 0:
                    workload['daily_stats'][day]['avg'] += hours / tutor_count

                if hours > tutor.max_daily_hours:
                    tutor_data['overloaded_days'] += 1
                    workload['overloaded_days'] += 1

            tutor_data['total_hours'] = tutor_total
            tutor_data['utilization'] = tutor_total / tutor.max_weekly_hours if tutor.max_weekly_hours > 0 else 0
            workload['by_tutor'][tutor.name] = tutor_data

            # Update overall stats
            if tutor_total > 0:
                workload['overall_stats']['min'] = min(
                    workload['overall_stats']['min'], tutor_total)
            workload['overall_stats']['max'] = max(
                workload['overall_stats']['max'], tutor_total)
            total_hours += tutor_total

            # Count overloaded/underutilized tutors
            if tutor_total > tutor.max_weekly_hours:
                workload['overloaded_tutors'] += 1
            elif tutor_total < tutor.max_weekly_hours * 0.5:
                workload['underutilized_tutors'] += 1

        # Fix for edge case when no tutors have hours
        if workload['overall_stats']['min'] == float('inf'):
            workload['overall_stats']['min'] = 0

        # Calculate average hours if there are tutors
        if tutor_count > 0:
            workload['overall_stats']['avg'] = total_hours / tutor_count

        return workload

    def _analyze_fairness(self) -> Dict:
        """Analyze fairness of tutor assignments"""
        fairness = {
            'by_tutor': {},
            'gini_coefficient': 0,
            'utilization_variance': 0,
            'overall_fairness': 0
        }

        # Calculate utilization rates for all tutors
        utilization_rates = []
        for tutor in self.tutor_manager.tutors.values():
            total_scheduled = sum(tutor.get_scheduled_hours(day) for day in self.schedule.days)
            utilization = total_scheduled / tutor.max_weekly_hours if tutor.max_weekly_hours > 0 else 0
            utilization_rates.append(utilization)

            # Store individual fairness metrics
            fairness['by_tutor'][tutor.name] = {
                'utilization': utilization,
                'days_worked': sum(1 for day in self.schedule.days if tutor.scheduled_slots.get(day, [])),
                'days_available': sum(1 for day in self.schedule.days if tutor.availability.get(day, [])),
                'preferred_slots_assigned': sum(len(slots) for slots in tutor.scheduled_slots.values()) /
                                            max(sum(len(slots) for slots in tutor.availability.values()), 1)
            }

        # Calculate Gini coefficient (measure of inequality)
        if utilization_rates:
            n = len(utilization_rates)
            if n > 1:
                utilization_rates.sort()
                s1 = sum((i + 1) * util for i, util in enumerate(utilization_rates))
                s2 = sum(utilization_rates)
                if s2 > 0:
                    fairness['gini_coefficient'] = (2 * s1 / (n * s2)) - (n + 1) / n
                    # Invert so higher is better
                    fairness['gini_coefficient'] = 1 - fairness['gini_coefficient']

            # Calculate variance in utilization
            if len(utilization_rates) > 0:
                mean = sum(utilization_rates) / len(utilization_rates)
                variance = sum((x - mean) ** 2 for x in utilization_rates) / len(utilization_rates)
                fairness['utilization_variance'] = variance

                # Overall fairness score (0-1, higher is better)
                fairness['overall_fairness'] = 1 - min(1, variance * 5)  # Scale variance

        return fairness

    def _calculate_metrics(self, coverage: Dict, workload: Dict, fairness: Dict) -> Dict:
        """Calculate schedule quality metrics with zero-handling"""
        metrics = {}

        # Calculate coverage ratio
        if coverage['total_slots'] > 0:
            metrics['coverage_ratio'] = coverage['covered_slots'] / coverage['total_slots']
        else:
            metrics['coverage_ratio'] = 0

        # Calculate workload balance
        if workload['overall_stats']['max'] > 0:
            metrics['workload_balance'] = 1 - (workload['overall_stats']['max'] -
                                               workload['overall_stats']['min']) / \
                                          workload['overall_stats']['max']
        else:
            metrics['workload_balance'] = 0

        # Calculate utilization
        total_possible_hours = sum(t.max_weekly_hours
                                   for t in self.tutor_manager.tutors.values())
        num_tutors = len(self.tutor_manager.tutors)

        if total_possible_hours > 0 and num_tutors > 0:
            metrics['utilization'] = (workload['overall_stats']['avg'] /
                                      (total_possible_hours / num_tutors))
        else:
            metrics['utilization'] = 0

        # Add fairness metrics
        metrics['fairness'] = fairness['overall_fairness']

        return metrics


# Part 4: Excel Output Formatting
class ExcelFormatter:
    """Handles Excel output formatting"""

    def __init__(self, workbook):
        self.workbook = workbook
        self.formats = self._create_formats()

    def _create_formats(self) -> Dict:
        """Create Excel formats dictionary"""
        formats = {}

        # Header formats
        formats['header'] = self.workbook.add_format({
            'bold': True,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#4F81BD',
            'font_color': 'white',
            'border': 1
        })

        formats['summary_header'] = self.workbook.add_format({
            'bold': True,
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#4F81BD',
            'font_color': 'white',
            'border': 1
        })

        # Time slot format
        formats['time'] = self.workbook.add_format({
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#DCE6F1',
            'border': 1
        })

        # Subject-based formats
        formats['math'] = self.workbook.add_format({
            'align': 'left',
            'valign': 'vcenter',
            'bg_color': '#E6F0FF',  # Light blue
            'text_wrap': True,
            'border': 1
        })

        formats['stat'] = self.workbook.add_format({
            'align': 'left',
            'valign': 'vcenter',
            'bg_color': '#E6FFF0',  # Light green
            'text_wrap': True,
            'border': 1
        })

        formats['both'] = self.workbook.add_format({
            'align': 'left',
            'valign': 'vcenter',
            'bg_color': '#FFF0E6',  # Light orange
            'text_wrap': True,
            'border': 1
        })

        # Empty and closed formats
        formats['empty'] = self.workbook.add_format({
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#F2F2F2',  # Light gray
            'border': 1
        })

        formats['closed'] = self.workbook.add_format({
            'align': 'center',
            'valign': 'vcenter',
            'bg_color': '#E6E6E6',  # Gray
            'font_color': '#808080',  # Dark gray
            'bold': True,
            'border': 1
        })

        # Numeric formats
        formats['summary_number'] = self.workbook.add_format({
            'align': 'center',
            'num_format': '0.0',
            'border': 1
        })

        formats['total'] = self.workbook.add_format({
            'align': 'center',
            'bold': True,
            'num_format': '0.0',
            'bg_color': '#DCE6F1',
            'border': 1
        })

        formats['warning'] = self.workbook.add_format({
            'align': 'center',
            'bold': True,
            'num_format': '0.0',
            'bg_color': '#FFD9D9',  # Light red
            'border': 1
        })

        return formats


# Excel output functions
def write_schedule_sheet(writer, formatter: ExcelFormatter, schedule: Schedule):
    """Write and format main schedule sheet"""
    worksheet = writer.book.add_worksheet('Schedule')

    # Write headers
    headers = ['Time'] + schedule.days
    for col, header in enumerate(headers):
        worksheet.write(0, col, header, formatter.formats['header'])
        if col == 0:
            worksheet.set_column(col, col, 15)
        else:
            worksheet.set_column(col, col, 45)

    # Write schedule data
    for row, time_slot in enumerate(schedule.time_slots, 1):
        # Write time
        worksheet.write(row, 0, time_slot, formatter.formats['time'])

        # Write assignments for each day
        for col, day in enumerate(schedule.days, 1):
            # Check if slot is closed
            if schedule.is_slot_closed(day, time_slot):
                worksheet.write(row, col, "LAB CLOSED", formatter.formats['closed'])
                continue

            tutors = schedule.get_slot_tutors(day, time_slot)
            if not tutors:
                worksheet.write(row, col, '', formatter.formats['empty'])
                continue

            # Format cell based on first tutor's subject
            cell_format = formatter.formats['empty']
            if tutors:
                subject = tutors[0][1]
                if subject == 'Math':
                    cell_format = formatter.formats['math']
                elif subject == 'Stat':
                    cell_format = formatter.formats['stat']
                else:
                    cell_format = formatter.formats['both']

            # Build cell content
            content = []
            for name, subj in tutors:
                content.append(f'• {name} ({subj})')

            worksheet.write(row, col, '\n'.join(content), cell_format)

    # Adjust row heights
    worksheet.set_default_row(30)  # For half-hour rows
    worksheet.set_row(0, 30)  # Header row height


def write_tutor_summary_sheet(writer, formatter: ExcelFormatter, schedule: Schedule,
                              tutor_manager: TutorManager):
    """Write and format tutor hours summary sheet"""
    worksheet = writer.book.add_worksheet('Tutor Hours')

    # Write headers
    headers = ['Name', 'Subjects'] + schedule.days + ['Total Hours', 'Status']
    for col, header in enumerate(headers):
        worksheet.write(0, col, header, formatter.formats['summary_header'])
        worksheet.set_column(col, col, 15)

    # Write tutor data
    row = 1
    for tutor in sorted(tutor_manager.tutors.values(), key=lambda x: x.name):
        # Write basic info
        worksheet.write(row, 0, tutor.name)
        worksheet.write(row, 1, tutor.subjects)

        # Write daily hours
        total_hours = 0
        status_flags = []

        for col, day in enumerate(schedule.days, 2):
            hours = tutor.get_scheduled_hours(day)
            total_hours += hours

            # Use warning format if over daily limit
            cell_format = (formatter.formats['warning']
                           if hours > tutor.max_daily_hours
                           else formatter.formats['summary_number'])
            worksheet.write(row, col, hours, cell_format)

            if hours > tutor.max_daily_hours:
                status_flags.append(f"Over limit on {day}")

        # Write total hours
        total_format = (formatter.formats['warning']
                        if total_hours > tutor.max_weekly_hours
                        else formatter.formats['total'])
        worksheet.write(row, len(headers) - 2, total_hours, total_format)

        # Write status
        if total_hours > tutor.max_weekly_hours:
            status_flags.append("Over weekly limit")
        elif total_hours < tutor.max_weekly_hours * 0.5:
            status_flags.append("Under-utilized")

        status = ", ".join(status_flags) if status_flags else "OK"
        worksheet.write(row, len(headers) - 1, status)

        row += 1


def write_coverage_sheet(writer, formatter: ExcelFormatter, schedule: Schedule):
    """Write and format coverage analysis sheet"""
    worksheet = writer.book.add_worksheet('Coverage Analysis')

    # Write main headers
    worksheet.merge_range(0, 0, 0, 2, 'Time Slot', formatter.formats['header'])
    col = 3
    for day in schedule.days:
        worksheet.merge_range(0, col, 0, col + 2, day, formatter.formats['header'])
        col += 3

    # Write subject headers
    col = 0
    worksheet.write(1, col, '', formatter.formats['summary_header'])
    col += 1
    headers = ['Math', 'Stats', 'Math,Stat'] * (len(schedule.days) + 1)
    for header in headers:
        worksheet.write(1, col, header, formatter.formats['summary_header'])
        worksheet.set_column(col, col, 8)
        col += 1

    # Write coverage data
    row = 2
    for time_slot in schedule.time_slots:
        col = 0
        worksheet.write(row, col, time_slot, formatter.formats['time'])
        col += 1

        # Calculate and write counts for each day
        for day in schedule.days:
            # Skip if slot is closed
            if schedule.is_slot_closed(day, time_slot):
                worksheet.write(row, col, "X", formatter.formats['closed'])
                worksheet.write(row, col + 1, "X", formatter.formats['closed'])
                worksheet.write(row, col + 2, "X", formatter.formats['closed'])
                col += 3
                continue

            tutors = schedule.get_slot_tutors(day, time_slot)

            # Count tutors by subject
            math_count = sum(1 for _, subj in tutors if subj == 'Math')
            stats_count = sum(1 for _, subj in tutors if subj == 'Stat')
            both_count = sum(1 for _, subj in tutors if subj == 'Math,Stat')

            worksheet.write(row, col, math_count, formatter.formats['summary_number'])
            worksheet.write(row, col + 1, stats_count, formatter.formats['summary_number'])
            worksheet.write(row, col + 2, both_count, formatter.formats['summary_number'])
            col += 3

        row += 1

    # Add totals row
    row += 1
    worksheet.write(row, 0, 'Totals', formatter.formats['summary_header'])

    col = 1
    for day in schedule.days:
        math_total = 0
        stats_total = 0
        both_total = 0

        for time_slot in schedule.time_slots:
            # Skip closed slots
            if schedule.is_slot_closed(day, time_slot):
                continue

            tutors = schedule.get_slot_tutors(day, time_slot)
            math_total += sum(1 for _, subj in tutors if subj == 'Math')
            stats_total += sum(1 for _, subj in tutors if subj == 'Stat')
            both_total += sum(1 for _, subj in tutors if subj == 'Math,Stat')

        worksheet.write(row, col, math_total, formatter.formats['total'])
        worksheet.write(row, col + 1, stats_total, formatter.formats['total'])
        worksheet.write(row, col + 2, both_total, formatter.formats['total'])
        col += 3


def write_fairness_sheet(writer, formatter: ExcelFormatter, analysis: Dict):
    """Write fairness analysis sheet"""
    worksheet = writer.book.add_worksheet('Fairness Analysis')

    # Write header
    worksheet.write(0, 0, 'Tutor Name', formatter.formats['header'])
    worksheet.write(0, 1, 'Utilization %', formatter.formats['header'])
    worksheet.write(0, 2, 'Days Worked', formatter.formats['header'])
    worksheet.write(0, 3, 'Days Available', formatter.formats['header'])
    worksheet.write(0, 4, 'Preferred Slot %', formatter.formats['header'])
    worksheet.write(0, 5, 'Fairness Score', formatter.formats['header'])

    # Set column widths
    worksheet.set_column(0, 0, 20)
    worksheet.set_column(1, 5, 15)

    # Write tutor data
    row = 1
    fairness_data = analysis['fairness']['by_tutor']

    for tutor_name, data in sorted(fairness_data.items()):
        worksheet.write(row, 0, tutor_name)

        # Utilization
        util_pct = data['utilization'] * 100
        color_format = formatter.workbook.add_format({
            'num_format': '0.0%',
            'bg_color': _get_gradient_color(util_pct / 100, 0.4, 0.9)
        })
        worksheet.write(row, 1, data['utilization'], color_format)

        # Days worked vs available
        worksheet.write(row, 2, data['days_worked'])
        worksheet.write(row, 3, data['days_available'])

        # Preferred slots assigned
        pref_pct = data['preferred_slots_assigned'] * 100
        pref_format = formatter.workbook.add_format({
            'num_format': '0.0%',
            'bg_color': _get_gradient_color(pref_pct / 100, 0.4, 0.9)
        })
        worksheet.write(row, 4, data['preferred_slots_assigned'], pref_format)

        # Calculate fairness score (simple average)
        fairness_score = (data['utilization'] +
                          (data['days_worked'] / max(data['days_available'], 1)) +
                          data['preferred_slots_assigned']) / 3

        fair_format = formatter.workbook.add_format({
            'num_format': '0.00',
            'bg_color': _get_gradient_color(fairness_score, 0.3, 0.8)
        })
        worksheet.write(row, 5, fairness_score, fair_format)

        row += 1

    # Write summary stats
    row += 2
    worksheet.write(row, 0, 'Overall Metrics', formatter.formats['summary_header'])
    worksheet.write(row, 1, '', formatter.formats['summary_header'])

    row += 1
    worksheet.write(row, 0, 'Overall Fairness Score')
    worksheet.write(row, 1, analysis['fairness']['overall_fairness'],
                    formatter.formats['summary_number'])

    row += 1
    worksheet.write(row, 0, 'Gini Coefficient (Equity)')
    worksheet.write(row, 1, analysis['fairness']['gini_coefficient'],
                    formatter.formats['summary_number'])

    row += 1
    worksheet.write(row, 0, 'Utilization Variance')
    worksheet.write(row, 1, analysis['fairness']['utilization_variance'],
                    formatter.formats['summary_number'])


def _get_gradient_color(value, min_val=0, max_val=1):
    """Get a color from red-yellow-green gradient based on value"""
    # Clamp value to range
    v = max(min(value, max_val), min_val)

    # Normalize to 0-1 range
    normalized = (v - min_val) / (max_val - min_val)

    if normalized < 0.5:
        # Red to Yellow
        r = 255
        g = int(255 * normalized * 2)
        b = 0
    else:
        # Yellow to Green
        r = int(255 * (1 - (normalized - 0.5) * 2))
        g = 255
        b = 0

    # Convert to hex
    return f'#{r:02x}{g:02x}{b:02x}'


def write_analysis_summary_sheet(writer, formatter: ExcelFormatter, analysis: Dict, schedule: Schedule,
                                 tutor_manager: TutorManager):
    """Write a summary sheet with all key metrics"""
    worksheet = writer.book.add_worksheet('Summary')

    # Set column widths
    worksheet.set_column(0, 0, 25)
    worksheet.set_column(1, 1, 15)
    worksheet.set_column(2, 2, 35)

    # Write title
    title_format = writer.book.add_format({
        'bold': True,
        'font_size': 14,
        'align': 'center',
        'bg_color': '#4F81BD',
        'font_color': 'white'
    })
    worksheet.merge_range(0, 0, 0, 2, 'Math/Stats Lab Schedule Analysis', title_format)

    # Write coverage metrics
    row = 2
    worksheet.write(row, 0, 'Coverage Metrics', formatter.formats['summary_header'])
    row += 1

    coverage_metrics = [
        ('Total Time Slots', analysis['coverage']['total_slots']),
        ('Covered Slots', analysis['coverage']['covered_slots']),
        ('Coverage Ratio', f"{analysis['metrics']['coverage_ratio'] * 100:.1f}%"),
        ('Closed Slots', analysis['coverage']['closed_slots'])
    ]

    for label, value in coverage_metrics:
        worksheet.write(row, 0, label)
        worksheet.write(row, 1, value)
        row += 1

    # Write workload metrics
    row += 1
    worksheet.write(row, 0, 'Workload Metrics', formatter.formats['summary_header'])
    row += 1

    workload_metrics = [
        ('Average Hours/Tutor', f"{analysis['workload']['overall_stats']['avg']:.1f}"),
        ('Max Hours Assigned', f"{analysis['workload']['overall_stats']['max']:.1f}"),
        ('Min Hours Assigned', f"{analysis['workload']['overall_stats']['min']:.1f}"),
        ('Workload Balance', f"{analysis['metrics']['workload_balance'] * 100:.1f}%"),
        ('Overloaded Tutors', analysis['workload']['overloaded_tutors']),
        ('Underutilized Tutors', analysis['workload']['underutilized_tutors'])
    ]

    for label, value in workload_metrics:
        worksheet.write(row, 0, label)
        worksheet.write(row, 1, value)
        row += 1

    # Write fairness metrics
    row += 1
    worksheet.write(row, 0, 'Fairness Metrics', formatter.formats['summary_header'])
    row += 1

    fairness_metrics = [
        ('Overall Fairness Score', f"{analysis['fairness']['overall_fairness']:.2f}"),
        ('Gini Coefficient (Equity)', f"{analysis['fairness']['gini_coefficient']:.2f}"),
        ('Utilization Variance', f"{analysis['fairness']['utilization_variance']:.4f}")
    ]

    for label, value in fairness_metrics:
        worksheet.write(row, 0, label)
        worksheet.write(row, 1, value)
        row += 1

    # Add recommendations
    row += 2
    worksheet.write(row, 0, 'Recommendations', formatter.formats['summary_header'])
    row += 1

    # Generate dynamic recommendations based on metrics
    recommendations = []

    if analysis['metrics']['coverage_ratio'] < 0.8:
        recommendations.append("Coverage is below 80%. Consider recruiting more tutors or reducing lab hours.")

    if analysis['workload']['overloaded_tutors'] > 0:
        recommendations.append(
            f"There are {analysis['workload']['overloaded_tutors']} overloaded tutors. Consider redistributing their hours.")

    if analysis['workload']['underutilized_tutors'] > 0:
        recommendations.append(
            f"There are {analysis['workload']['underutilized_tutors']} underutilized tutors. Consider increasing their hours.")

    if analysis['metrics']['workload_balance'] < 0.7:
        recommendations.append("Workload is not well-balanced. Consider more even distribution of hours.")

    if analysis['fairness']['overall_fairness'] < 0.7:
        recommendations.append("Fairness score is low. Review tutor assignments to ensure equitable treatment.")

    # If everything looks good
    if not recommendations:
        recommendations.append("Schedule is well-balanced with good coverage and fair distribution of hours.")

    # Write recommendations
    for i, rec in enumerate(recommendations):
        worksheet.write(row + i, 0, f"{i + 1}. {rec}")

    # Add explanations column
    worksheet.write(2, 2, "Explanation", formatter.formats['summary_header'])

    explanations = {
        'Coverage Ratio': "Percentage of available time slots that have at least one tutor assigned.",
        'Workload Balance': "Measure of how evenly hours are distributed among tutors (100% is perfect balance).",
        'Overloaded Tutors': "Number of tutors assigned more than their maximum weekly hours.",
        'Underutilized Tutors': "Number of tutors assigned less than 50% of their maximum weekly hours.",
        'Overall Fairness Score': "Composite score measuring equity in assignments (higher is better).",
        'Gini Coefficient': "Measure of equality in hour distribution (higher is more equal).",
        'Utilization Variance': "Statistical variance in utilization rates (lower is more consistent)."
    }

    exp_row = 3
    for label in [item[0] for item in coverage_metrics + workload_metrics + fairness_metrics]:
        if label in explanations:
            worksheet.write(exp_row, 2, explanations[label])
        exp_row += 1


def format_tutor_schedule_for_display(tutor_manager: TutorManager, analyzer: ScheduleAnalyzer) -> pd.DataFrame:
    """Format tutor schedule data for Streamlit display"""
    data = []

    for tutor_name, tutor in tutor_manager.tutors.items():
        # Basic info
        tutor_data = {
            'Name': tutor_name,
            'Subjects': tutor.subjects,
            'Max Weekly': tutor.max_weekly_hours,
            'Max Daily': tutor.max_daily_hours
        }

        # Add daily hours
        total_hours = 0
        for day in tutor_manager.schedule.days:
            hours = tutor.get_scheduled_hours(day)
            tutor_data[day] = hours
            total_hours += hours

        # Add totals and status
        tutor_data['Total Hours'] = total_hours
        tutor_data[
            '% Utilized'] = f"{(total_hours / tutor.max_weekly_hours * 100) if tutor.max_weekly_hours > 0 else 0:.1f}%"

        # Add status
        status = []
        if total_hours > tutor.max_weekly_hours:
            status.append("⚠️ Over weekly limit")
        elif total_hours < tutor.max_weekly_hours * 0.5:
            status.append("⚠️ Under-utilized")

        # Check for daily overloading
        for day in tutor_manager.schedule.days:
            hours = tutor.get_scheduled_hours(day)
            if hours > tutor.max_daily_hours:
                status.append(f"⚠️ Over limit on {day}")

        tutor_data['Status'] = ", ".join(status) if status else "✅ OK"

        data.append(tutor_data)

    # Convert to DataFrame and sort by name
    df = pd.DataFrame(data)
    return df.sort_values('Name')


def generate_excel_output(schedule: Schedule, tutor_manager: TutorManager):
    """Generate Excel output file with analysis"""
    # Create a BytesIO object to store the Excel file
    output = io.BytesIO()

    try:
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            # Create formatter
            formatter = ExcelFormatter(writer.book)

            # Write main sheets
            write_schedule_sheet(writer, formatter, schedule)
            write_tutor_summary_sheet(writer, formatter, schedule, tutor_manager)
            write_coverage_sheet(writer, formatter, schedule)

            # Analyze schedule
            analyzer = ScheduleAnalyzer(schedule, tutor_manager)
            analysis = analyzer.analyze()

            # Add fairness sheet
            write_fairness_sheet(writer, formatter, analysis)

            # Add an analysis summary sheet
            write_analysis_summary_sheet(writer, formatter, analysis, schedule, tutor_manager)
    except Exception as e:
        st.error(f"Error generating Excel file: {str(e)}")
        st.error(traceback.format_exc())
        return None

    # Set the position to the beginning of the stream
    output.seek(0)
    return output


# Utility functions for sample data and templates
def create_sample_data():
    """Creates a sample DataFrame with tutor data"""
    sample_data = {
        "First_Name": ["John", "Maria", "Ahmed", "Emma", "Kai", "Priya"],
        "Last_Name": ["Smith", "Garcia", "Khan", "Wilson", "Zhao", "Patel"],
        "Subjects": ["Math", "Stat", "Math,Stat", "Math", "Stat", "Math"],
        "Weekly_Hours": [12, 8, 10, 6, 8, 10],
        "Max_Daily_Hours": [4, 4, 4, 4, 4, 4],
        "Monday": ["11am-3pm", "1pm-6pm", "3pm-7pm", "11am-3pm", "3pm-7pm", ""],
        "Tuesday": ["11am-3pm", "", "11am-3pm", "11am-4pm", "", "3pm-7pm"],
        "Wednesday": ["", "1pm-6pm", "3pm-7pm", "11am-3pm", "11am-3pm", "3pm-7pm"],
        "Thursday": ["11am-3pm", "1pm-6pm", "", "", "3pm-7pm", "11am-3pm"],
        "Friday": ["", "", "11am-3pm", "11am-3pm", "1pm-5pm", "3pm-7pm"]
    }
    return pd.DataFrame(sample_data)


def create_empty_template():
    """Creates an empty template CSV for tutors"""
    template_data = {
        "First_Name": [""],
        "Last_Name": [""],
        "Subjects": ["Math or Stat or Math,Stat"],
        "Weekly_Hours": [10],
        "Max_Daily_Hours": [4],
        "Monday": ["Format: 11am-3pm, 4pm-6pm"],
        "Tuesday": [""],
        "Wednesday": [""],
        "Thursday": [""],
        "Friday": [""],
        "Sunday": [""]
    }
    return pd.DataFrame(template_data)


def validate_tutor_data(df):
    """Validates tutor data from DataFrame"""
    errors = []

    # Check required columns
    required_columns = ["First_Name", "Last_Name", "Subjects", "Weekly_Hours"]
    missing_columns = [col for col in required_columns if col not in df.columns]
    if missing_columns:
        errors.append(f"Missing required columns: {', '.join(missing_columns)}")
        return errors

    # Check each row
    for i, row in df.iterrows():
        row_num = i + 2  # Add 2 for 1-indexing and header row

        # Check required fields
        if pd.isna(row['First_Name']) or str(row['First_Name']).strip() == "":
            errors.append(f"Row {row_num}: First name is required")

        if pd.isna(row['Last_Name']) or str(row['Last_Name']).strip() == "":
            errors.append(f"Row {row_num}: Last name is required")

        # Check subjects format
        if not pd.isna(row['Subjects']):
            subjects = str(row['Subjects']).strip()
            valid_subjects = ["Math", "Stat", "Math,Stat", "Math/Stat", "Math/Stats"]
            if subjects not in valid_subjects:
                errors.append(f"Row {row_num}: Invalid subject format '{subjects}'. Use 'Math', 'Stat', or 'Math,Stat'")
        else:
            errors.append(f"Row {row_num}: Subjects is required")

        # Check weekly hours
        try:
            if pd.isna(row['Weekly_Hours']):
                errors.append(f"Row {row_num}: Weekly hours is required")
            else:
                hours = float(row['Weekly_Hours'])
                if hours <= 0 or hours > 40:
                    errors.append(f"Row {row_num}: Weekly hours should be between 0 and 40")
        except (ValueError, TypeError):
            errors.append(f"Row {row_num}: Weekly hours must be a number")

        # Check availability format for each day
        day_columns = [col for col in df.columns if
                       col in ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Sunday']]
        for day in day_columns:
            if day in row and not pd.isna(row[day]) and str(row[day]).strip() != "":
                day_avail = str(row[day])
                time_ranges = [r.strip() for r in day_avail.split(',')]

                for time_range in time_ranges:
                    if '-' not in time_range:
                        errors.append(
                            f"Row {row_num}: Invalid time range format in {day}: '{time_range}'. Use format like '11am-3pm'")
                    else:
                        parts = time_range.split('-')
                        if len(parts) != 2:
                            errors.append(
                                f"Row {row_num}: Invalid time range format in {day}: '{time_range}'. Use format like '11am-3pm'")

    return errors


# Main application function
def main():
    """Main application function"""
    st.title("Math/Stats Lab Schedule Generator")

    # Initialize session state for tutors if it doesn't exist
    if 'tutors' not in st.session_state:
        st.session_state.tutors = {}

    if 'lab_closed_periods' not in st.session_state:
        st.session_state.lab_closed_periods = {}

    if 'break_counts' not in st.session_state:
        st.session_state.break_counts = {}

    if 'message_shown' not in st.session_state:
        st.session_state.message_shown = False

    if not st.session_state.message_shown:
        st.success(
            "Welcome to the improved Math/Stats Lab Schedule Generator! This version includes enhanced fairness features, better error handling, and improved schedule quality.")
        st.session_state.message_shown = True

    # Sidebar for configuration options
    st.sidebar.header("Configuration")

    # Time Configuration
    with st.sidebar.expander("Lab Hours Configuration", expanded=True):
        use_half_hour = st.checkbox("Use half-hour slots", value=True)

        # AM/PM time selection
        time_options = []
        for h in range(7, 21):  # 7AM to 8PM
            am_pm = "AM" if h < 12 else "PM"
            display_h = h if h <= 12 else h - 12
            time_options.append(f"{display_h}:00 {am_pm}")

        start_index = next((i for i, t in enumerate(time_options) if "11:00 AM" in t), 4)  # Default to 11:00 AM
        end_index = next((i for i, t in enumerate(time_options) if "7:00 PM" in t), 12)  # Default to 7:00 PM

        start_time_str = st.selectbox("Start Time", time_options, index=start_index)
        end_time_str = st.selectbox("End Time", time_options, index=end_index)

        # Convert to 24-hour for internal use
        def convert_to_24hr(time_str):
            parts = time_str.split(":")
            hour = int(parts[0])
            am_pm = parts[1].split(" ")[1]

            if am_pm == "PM" and hour < 12:
                hour += 12
            elif am_pm == "AM" and hour == 12:
                hour = 0

            return hour

        start_time = convert_to_24hr(start_time_str)
        end_time = convert_to_24hr(end_time_str)

        # Create time slots based on configuration
        time_slots = TimeSlotManager.get_standard_slots(start_hour=start_time,
                                                        end_hour=end_time,
                                                        use_half_hour=use_half_hour)

        st.write("Lab Break Times (Closed Periods)")
        st.info("If the lab closes during the day for breaks, add those periods here.")

        # Lab closed periods - create dictionary for each day
        lab_closed_periods = {}

        for day in ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']:
            # Create checkbox for each day with lab breaks
            has_breaks = st.checkbox(f"Add breaks for {day}", key=f"break_{day}")

            if has_breaks:
                # Container for this day's break periods
                day_breaks = st.container()

                # Initialize break count for this day if not exists
                if f"break_count_{day}" not in st.session_state:
                    st.session_state[f"break_count_{day}"] = 1

                break_count = st.session_state[f"break_count_{day}"]

                # Add breaks for this day
                for i in range(break_count):
                    cols = day_breaks.columns(2)

                    # Skip if no time slots available
                    if not time_slots:
                        break

                    # Typed break times in HH:MM or AM/PM (e.g., 13:30 or 1:30pm)
                    break_start_str = cols[0].text_input(
                        f"Break {i + 1} Start ({day}) (HH:MM)",
                        key=f"break_start_{day}_{i}"
                    )
                    break_end_str = cols[1].text_input(
                        f"Break {i + 1} End ({day}) (HH:MM)",
                        key=f"break_end_{day}_{i}"
                    )

                    # Validate and map to standard slots
                    start_dt = end_dt = None
                    if break_start_str and break_end_str:
                        try:
                            start_dt = TimeSlotManager.parse_time(break_start_str)
                            end_dt = TimeSlotManager.parse_time(break_end_str)
                        except ValueError:
                            st.warning(f"Break {i + 1} ({day}): please use HH:MM (24h) or forms like 1:30pm.")

                    if start_dt and end_dt:
                        if end_dt <= start_dt:
                            st.warning(f"Break {i + 1} ({day}): end time must be after start time.")
                        else:
                            if day not in lab_closed_periods:
                                lab_closed_periods[day] = []
                            # Add all standard slots fully inside the break window
                            for slot in time_slots:
                                try:
                                    slot_start_str, slot_end_str = slot.split(' - ')
                                    slot_start_dt = TimeSlotManager.parse_time(slot_start_str)
                                    slot_end_dt = TimeSlotManager.parse_time(slot_end_str)
                                    if slot_start_dt >= start_dt and slot_end_dt <= end_dt:
                                        if slot not in lab_closed_periods[day]:
                                            lab_closed_periods[day].append(slot)
                                except Exception:
                                    continue
                # Add button to add another break
                if day_breaks.button(f"Add another break for {day}", key=f"add_break_{day}"):
                    st.session_state[f"break_count_{day}"] = break_count + 1
                    st.rerun()

    # Scheduling Parameters
    with st.sidebar.expander("Scheduling Parameters", expanded=True):
        primary_tutors = st.number_input("Tutors Per Slot", min_value=1, max_value=10, value=3, step=1,
                                         help="Number of tutors to schedule for each time slot")
        max_daily_hours = st.number_input("Max Daily Hours", min_value=0.5, max_value=8.0, value=4.0, step=0.5,
                                          help="Maximum hours a tutor can work in one day")
        st.write("Subject Ratio Targets:")
        math_ratio = st.number_input("Math", min_value=0, max_value=5, value=2, step=1,
                                     help="Target ratio of Math tutors")
        stats_ratio = st.number_input("Stats", min_value=0, max_value=5, value=1, step=1,
                                      help="Target ratio of Stats tutors")

        # Fairness settings
        st.write("Fairness Weights:")
        weekly_weight = st.slider("Weekly Hours Balance", min_value=0.0, max_value=1.0, value=0.4, step=0.1,
                                  help="Weight given to balancing weekly hours")
        daily_weight = st.slider("Daily Distribution", min_value=0.0, max_value=1.0, value=0.3, step=0.1,
                                 help="Weight given to spreading hours across days")
        time_weight = st.slider("Time Preferences", min_value=0.0, max_value=1.0, value=0.3, step=0.1,
                                help="Weight given to honoring preferred time slots")

        # Normalize weights to sum to 1
        total_weight = weekly_weight + daily_weight + time_weight
        if total_weight > 0:
            weekly_weight = weekly_weight / total_weight
            daily_weight = daily_weight / total_weight
            time_weight = time_weight / total_weight

    # Check if time slots have changed
    time_slots_changed = False
    if 'previous_time_slots' in st.session_state:
        if time_slots != st.session_state.previous_time_slots:
            time_slots_changed = True

    # Store current time slots for future comparison
    st.session_state.previous_time_slots = time_slots

    # Create tutor manager with the configured time slots
    tutor_manager = TutorManager(standard_slots=time_slots)

    # Load tutors from session state
    tutor_manager.tutors = copy.deepcopy(st.session_state.tutors)

    # Show button to apply changes to existing tutors if needed
    if time_slots_changed and tutor_manager.tutors:
        if st.sidebar.button("Apply time changes to existing tutors"):
            try:
                # Update tutor availability with new time slots
                updated_tutors = tutor_manager.update_tutor_availability_with_new_slots(
                    st.session_state.previous_time_slots, time_slots)

                # Update session state and tutor manager
                st.session_state.tutors = updated_tutors
                tutor_manager.tutors = updated_tutors

                st.sidebar.success("Updated tutor availability with new time slots!")
            except Exception as e:
                st.sidebar.error(f"Error updating tutor availability: {str(e)}")
                st.sidebar.error("Please try again or recreate your tutor data.")

    # Create tabs for file upload and manual entry
    tab1, tab2 = st.tabs(["Upload CSV", "Manual Entry"])

    # Tab 1: File Upload Method
    with tab1:
        st.header("Upload Tutor Data")
        uploaded_file = st.file_uploader("Choose a CSV file with tutor information", type="csv")

        # Provide template for download
        st.write("Need a template? Download the sample CSV below:")

        # Create a sample CSV to download
        sample_df = create_sample_data()

        # Create a BytesIO object
        sample_csv = io.BytesIO()
        sample_df.to_csv(sample_csv, index=False)
        sample_csv.seek(0)

        # Add download button
        st.download_button(
            label="Download Template CSV",
            data=sample_csv,
            file_name="tutor_template.csv",
            mime="text/csv"
        )

        # Empty template download
        empty_df = create_empty_template()
        empty_csv = io.BytesIO()
        empty_df.to_csv(empty_csv, index=False)
        empty_csv.seek(0)

        st.download_button(
            label="Download Empty Template",
            data=empty_csv,
            file_name="empty_template.csv",
            mime="text/csv"
        )

        # Sample data checkbox
        use_sample_data = st.checkbox("Use sample data for demo")

        # Replace or append option
        replace_data = st.radio("When loading data:",
                                ["Replace existing tutor data", "Append to existing tutor data"],
                                index=0)

        # Load tutors from the file or sample data
        if uploaded_file is not None:
            try:
                df = pd.read_csv(uploaded_file)
                errors = validate_tutor_data(df)
                if errors:
                    st.error("Errors in CSV file:")
                    for error in errors:
                        st.error(error)
                else:
                    # Load data with appropriate replace flag
                    success_count, error_count = tutor_manager.load_tutors_from_dataframe(
                        df, replace=(replace_data == "Replace existing tutor data"))

                    if success_count > 0:
                        # Save to session state
                        st.session_state.tutors = copy.deepcopy(tutor_manager.tutors)
                        st.success(f"Successfully loaded {success_count} tutors from file." +
                                   (f" ({error_count} errors)" if error_count > 0 else ""))
                    else:
                        st.error("No valid tutors found in the file.")
            except Exception as e:
                st.error(f"Error reading file: {str(e)}")
                st.error(traceback.format_exc())

        elif use_sample_data:
            # Load sample data with appropriate replace flag
            tutor_manager.load_tutors_from_dataframe(
                sample_df, replace=(replace_data == "Replace existing tutor data"))

            # Save to session state
            st.session_state.tutors = copy.deepcopy(tutor_manager.tutors)
            st.success(f"Using sample data with {len(tutor_manager.tutors)} tutors.")

    # Tab 2: Manual Entry Method
    with tab2:
        st.header("Add Tutors Manually")

        # Form for adding a tutor
        with st.form(key="add_tutor_form"):
            cols = st.columns(2)
            first_name = cols[0].text_input("First Name")
            last_name = cols[1].text_input("Last Name")

            cols = st.columns(3)
            subjects = cols[0].selectbox("Subjects", ["Math", "Stat", "Math,Stat"])
            weekly_hours = cols[1].number_input("Weekly Hours", min_value=0.5, max_value=40.0, value=10.0, step=0.5)
            max_daily = cols[2].number_input("Max Daily Hours", min_value=0.5, max_value=8.0, value=4.0, step=0.5)

            st.write("Availability (enter time ranges like '11am-3pm, 4pm-6pm'):")

            # Create a column for each day
            cols = st.columns(len(tutor_manager.schedule.days))
            availability = {}

            for i, day in enumerate(tutor_manager.schedule.days):
                availability[day] = cols[i].text_input(day, key=f"avail_{day}")

            # Submit button
            submit_button = st.form_submit_button(label="Add Tutor")

        if submit_button:
            if not first_name or not last_name:
                st.error("First name and last name are required!")
            else:
                # Add the tutor
                tutor = tutor_manager.add_tutor(
                    first_name=first_name,
                    last_name=last_name,
                    subjects=subjects,
                    weekly_hours=weekly_hours,
                    availability=availability,
                    max_daily_hours=max_daily
                )

                if tutor:
                    # Save to session state
                    st.session_state.tutors[tutor.name] = tutor
                    st.success(f"Added {tutor.name} to the schedule.")

    # Display the current list of tutors
    if tutor_manager.tutors:
        st.subheader("Current Tutors")
        tutor_data = []
        for tutor_name, tutor_obj in tutor_manager.tutors.items():
            # Convert availability to more readable format
            avail_text = {}
            for day in tutor_manager.schedule.days:
                if day in tutor_obj.availability and tutor_obj.availability[day]:
                    time_ranges = tutor_manager.convert_availability_to_time_ranges(tutor_obj)
                    avail_text[day] = ", ".join(time_ranges.get(day, []))
                else:
                    avail_text[day] = ""

            tutor_data.append({
                "Name": tutor_obj.name,
                "Subjects": tutor_obj.subjects,
                "Weekly Hours": tutor_obj.max_weekly_hours,
                "Daily Max": tutor_obj.max_daily_hours,
                "Days Available": ", ".join([day for day in tutor_manager.schedule.days if avail_text[day]])
            })

        # Show tutor table with option to view full details
        tutor_df = pd.DataFrame(tutor_data)
        st.dataframe(tutor_df, use_container_width=True)

        # Option to view full availability details
        if st.checkbox("Show detailed availability"):
            for tutor_name, tutor_obj in tutor_manager.tutors.items():
                with st.expander(f"{tutor_name} ({tutor_obj.subjects})"):
                    avail_data = {}
                    for day in tutor_manager.schedule.days:
                        if day in tutor_obj.availability and tutor_obj.availability[day]:
                            time_ranges = tutor_manager.convert_availability_to_time_ranges(tutor_obj)
                            avail_data[day] = ", ".join(time_ranges.get(day, []))
                        else:
                            avail_data[day] = "Not available"

                    avail_df = pd.DataFrame([avail_data])
                    st.dataframe(avail_df, use_container_width=True)

        # Add a button to edit or remove a tutor
        if st.checkbox("Edit/Remove Tutors"):
            # Show a selectbox with all tutors
            tutor_to_edit = st.selectbox("Select tutor to edit/remove:",
                                         list(tutor_manager.tutors.keys()))

            # Show action options
            action = st.radio("Action:", ["Edit", "Remove"])

            if action == "Remove":
                if st.button(f"Confirm removal of {tutor_to_edit}"):
                    # Remove the tutor
                    if tutor_to_edit in st.session_state.tutors:
                        del st.session_state.tutors[tutor_to_edit]
                        st.success(f"Removed {tutor_to_edit} from the schedule.")
                        st.rerun()

            elif action == "Edit":
                # Get current tutor data
                tutor = tutor_manager.tutors[tutor_to_edit]

                # Create edit form
                with st.form(key="edit_tutor_form"):
                    cols = st.columns(2)
                    new_first_name = cols[0].text_input("First Name", value=tutor.first_name)
                    new_last_name = cols[1].text_input("Last Name", value=tutor.last_name)

                    cols = st.columns(3)
                    new_subjects = cols[0].selectbox("Subjects", ["Math", "Stat", "Math,Stat"],
                                                     index=["Math", "Stat", "Math,Stat"].index(tutor.subjects))
                    new_weekly_hours = cols[1].number_input("Weekly Hours",
                                                            min_value=0.5, max_value=40.0,
                                                            value=tutor.max_weekly_hours, step=0.5)
                    new_max_daily = cols[2].number_input("Max Daily Hours",
                                                         min_value=0.5, max_value=8.0,
                                                         value=tutor.max_daily_hours, step=0.5)

                    # Get availability in time range format
                    time_ranges = tutor_manager.convert_availability_to_time_ranges(tutor)

                    st.write("Availability (enter time ranges like '11am-3pm, 4pm-6pm'):")

                    # Create a column for each day
                    cols = st.columns(len(tutor_manager.schedule.days))
                    new_availability = {}

                    for i, day in enumerate(tutor_manager.schedule.days):
                        new_availability[day] = cols[i].text_input(
                            day,
                            value=", ".join(time_ranges.get(day, [])),
                            key=f"edit_avail_{day}"
                        )

                    # Submit button
                    submit_edit = st.form_submit_button(label="Save Changes")

                if submit_edit:
                    if not new_first_name or not new_last_name:
                        st.error("First name and last name are required!")
                    else:
                        # Remove old tutor
                        if tutor_to_edit in st.session_state.tutors:
                            del st.session_state.tutors[tutor_to_edit]

                        # Add updated tutor
                        updated_tutor = tutor_manager.add_tutor(
                            first_name=new_first_name,
                            last_name=new_last_name,
                            subjects=new_subjects,
                            weekly_hours=new_weekly_hours,
                            availability=new_availability,
                            max_daily_hours=new_max_daily
                        )

                        if updated_tutor:
                            # Save to session state
                            st.session_state.tutors[updated_tutor.name] = updated_tutor
                            st.success(f"Updated tutor information for {updated_tutor.name}.")
                            st.rerun()

        # Add a button to clear all tutors
        if st.button("Clear All Tutors"):
            if st.session_state.tutors:
                st.session_state.tutors = {}
                tutor_manager.tutors = {}
                st.success("All tutors have been cleared.")
                st.rerun()

    # Add any closed periods to the schedule
    if lab_closed_periods:
        for day, slots in lab_closed_periods.items():
            for slot in slots:
                tutor_manager.schedule.set_slot_closed(day, slot, True)

        # Save to session state
        st.session_state.lab_closed_periods = lab_closed_periods

    # Main processing and schedule generation (if tutors are available)
    if tutor_manager.tutors:
        st.header("Tutor Availability Overview")

        # Create a visualization of tutor availability
        days = tutor_manager.schedule.days

        # Create a heatmap of availability
        availability_data = []
        for day in days:
            day_data = []
            for slot in time_slots:
                if tutor_manager.schedule.is_slot_closed(day, slot):
                    day_data.append("CLOSED")
                else:
                    available_count = sum(1 for tutor in tutor_manager.tutors.values()
                                          if slot in tutor.availability[day])
                    day_data.append(available_count)
            availability_data.append(day_data)

        # Create a DataFrame for display
        availability_df = pd.DataFrame(availability_data, index=days, columns=time_slots)

        # Display as a heatmap using Streamlit
        st.subheader("Number of Available Tutors per Time Slot")

        # Style the dataframe with conditional formatting
        def color_availability(val):
            if val == "CLOSED":
                return 'background-color: #E6E6E6; color: #808080'
            elif val == 0:
                return 'background-color: #FFCDD2'  # Light red
            elif val <= 2:
                return 'background-color: #FFECB3'  # Light yellow
            elif val <= 4:
                return 'background-color: #C8E6C9'  # Light green
            else:
                return 'background-color: #A5D6A7'  # Medium green

        styled_df = availability_df.style.applymap(color_availability)
        st.dataframe(styled_df, use_container_width=True, height=400)

        # Generate the schedule
        if st.button("Generate Schedule"):
            if not tutor_manager.tutors:
                st.error("Please add tutors before generating a schedule.")
            else:
                with st.spinner("Generating schedule..."):
                    try:
                        # Create and configure the optimizer
                        optimizer = SchedulingOptimizer(tutor_manager)

                        # Apply custom parameters
                        optimizer.primary_tutors = primary_tutors
                        optimizer.subject_ratios = {
                            'ideal': {'Math': math_ratio, 'Stat': stats_ratio},
                            'alternate': {'Math': 1, 'Stat': 1, 'Math,Stat': 1}
                        }

                        # Apply fairness weights
                        optimizer.fairness_weights = {
                            'weekly_utilization': weekly_weight,
                            'daily_distribution': daily_weight,
                            'time_preference': time_weight
                        }

                        # Generate the schedule
                        success = optimizer.create_schedule()

                        if not success:
                            st.error("Failed to generate schedule. Please check input data and try again.")
                            return

                        # Analyze the schedule
                        analyzer = ScheduleAnalyzer(tutor_manager.schedule, tutor_manager)
                        analysis = analyzer.analyze()

                        # Display analytics
                        st.header("Schedule Analysis")

                        # Display key metrics
                        col1, col2, col3 = st.columns(3)
                        col1.metric("Coverage", f"{analysis['metrics']['coverage_ratio'] * 100:.1f}%")
                        col2.metric("Workload Balance", f"{analysis['metrics']['workload_balance'] * 100:.1f}%")
                        col3.metric("Avg Hours/Tutor", f"{analysis['workload']['overall_stats']['avg']:.1f}")

                        col1, col2, col3 = st.columns(3)
                        col1.metric("Overloaded Tutors", f"{analysis['workload']['overloaded_tutors']}")
                        col2.metric("Underutilized Tutors", f"{analysis['workload']['underutilized_tutors']}")
                        col3.metric("Fairness Score", f"{analysis['fairness']['overall_fairness']:.2f}")

                        # Display warnings
                        if analysis['workload']['overloaded_tutors'] > 0 or analysis['workload'][
                            'underutilized_tutors'] > 0:
                            st.warning("Schedule has workload distribution issues. Check the tutor assignments.")

                        if analysis['metrics']['coverage_ratio'] < 0.6:
                            st.warning("Schedule has low coverage. Consider adding more tutors or reducing lab hours.")

                        # Generate Excel file
                        excel_file = generate_excel_output(tutor_manager.schedule, tutor_manager)

                        if excel_file:
                            # Create download link
                            st.subheader("Download Schedule")
                            st.markdown(get_excel_download_link(excel_file.getvalue(), "MathStats_Lab_Schedule.xlsx"),
                                        unsafe_allow_html=True)

                            # Preview the schedule
                            st.header("Schedule Preview")

                            # Create a dataframe to display the schedule
                            schedule_data = []
                            for time_slot in time_slots:
                                row_data = {'Time': time_slot}

                                for day in days:
                                    if tutor_manager.schedule.is_slot_closed(day, time_slot):
                                        row_data[day] = "LAB CLOSED"
                                    else:
                                        tutors = tutor_manager.schedule.get_slot_tutors(day, time_slot)
                                        if tutors:
                                            tutor_list = [f"{name} ({subj})" for name, subj in tutors]
                                            row_data[day] = ", ".join(tutor_list)
                                        else:
                                            row_data[day] = "No tutors"

                                schedule_data.append(row_data)

                            schedule_df = pd.DataFrame(schedule_data)

                            # Style the schedule dataframe
                            def color_schedule(val):
                                if val == "LAB CLOSED":
                                    return 'background-color: #E6E6E6; color: #808080'
                                elif val == "No tutors":
                                    return 'background-color: #FFCDD2'  # Light red
                                elif "Math" in val and "Stat" in val:
                                    return 'background-color: #FFF0E6'  # Light orange
                                elif "Math" in val:
                                    return 'background-color: #E6F0FF'  # Light blue
                                elif "Stat" in val:
                                    return 'background-color: #E6FFF0'  # Light green
                                else:
                                    return ''

                            styled_schedule = schedule_df.style.applymap(color_schedule, subset=[day for day in days])
                            st.dataframe(styled_schedule, use_container_width=True, height=600)

                            # Display tutor workload summary
                            st.header("Tutor Workload Summary")
                            tutor_summary = format_tutor_schedule_for_display(tutor_manager, analyzer)

                            # Style the tutor summary
                            def color_summary(val, col_name):
                                if col_name == 'Status':
                                    if '⚠️' in str(val):
                                        return 'background-color: #FFCDD2'  # Light red
                                    else:
                                        return 'background-color: #C8E6C9'  # Light green
                                elif col_name == '% Utilized':
                                    try:
                                        pct = float(str(val).strip('%'))
                                        if pct > 100:
                                            return 'background-color: #FFCDD2'  # Light red
                                        elif pct < 50:
                                            return 'background-color: #FFECB3'  # Light yellow
                                        else:
                                            return 'background-color: #C8E6C9'  # Light green
                                    except:
                                        return ''
                                return ''

                            styled_summary = tutor_summary.style.apply(
                                lambda x: [color_summary(x[col], col) for col in tutor_summary.columns],
                                axis=1
                            )
                            st.dataframe(styled_summary, use_container_width=True)

                            # Add a section for fairness analysis
                            st.header("Fairness Analysis")

                            # Create a fairness dataframe
                            fairness_data = []
                            for name, data in analysis['fairness']['by_tutor'].items():
                                fairness_data.append({
                                    'Tutor': name,
                                    'Utilization': f"{data['utilization'] * 100:.1f}%",
                                    'Days Worked': data['days_worked'],
                                    'Days Available': data['days_available'],
                                    'Coverage': f"{data['days_worked'] / max(data['days_available'], 1) * 100:.1f}%",
                                    'Preferred Slots': f"{data['preferred_slots_assigned'] * 100:.1f}%"
                                })

                            fairness_df = pd.DataFrame(fairness_data)
                            st.dataframe(fairness_df, use_container_width=True)

                            # Add option to regenerate with different random seed
                            if st.button("Regenerate with Different Assignments"):
                                random.seed(int(datetime.now().timestamp()))
                                st.rerun()
                    except Exception as e:
                        st.error(f"Error generating schedule: {str(e)}")
                        st.error(traceback.format_exc())
                        st.error("Please check your input data and try again.")


# Run the application
if __name__ == "__main__":
    main()