import os
import pandas as pd
from filters.filter_by_column import filter_by_column
from helpers.file_helpers import get_valid_filename
from helpers.append_helpers import append_future, append_unmatched_teacher, append_matched
from helpers.clean_helpers import clean_data


# Initial setup and file handling
print("------------------Welcome to the Program-----------------------")
print("Please add your extension when you enter your file name (like: filename.xlsx)")
print("---------------------------------------------------------------")

# Excel file names with extension
teacher_file_name = get_valid_filename("File name of Teacher: ")
physicists_file_name = get_valid_filename("File name of Physicists: ")
out_file = get_valid_filename("What would you like to name your final matched excel file: ")

# Read Excel files
teachers_df = pd.read_excel(teacher_file_name)
physicists_df = pd.read_excel(physicists_file_name)

# Header mappings
teacher_headers = {
    't_hon':'Honorific',
    't_name': 'Name',
    't_email': 'Email',   
    'comment': 'Additional Comments',
    #followings are used for matching process       
    't_school': 'School Level',
    't_state': 'State',
    't_time_zone': 'Time Zone',

    'topic_1': 'Topic 1',
    'topic_2': 'Topic 2',
    'topic_3': 'Topic 3',

    'sci_lvl_1': 'Science Level 1',
    'sci_lvl_2': 'Science Level 2',
    'sci_lvl_3': 'Science Level 3',

    'num_classes_1':'Num of Class Topic 1',
    'num_classes_2':'Num of Class Topic 2',
    'num_classes_3':'Num of Class Topic 3',

    'class_time_1':'Topic Time 1',
    'class_time_2':'Topic Time 2',
    'class_time_3':'Topic Time 3',

    'meeting_option_1':'Additional Meetings 1', #for yes or no
    'meeting_option_2':'Additional Meetings 2',

    't_virt_room':'Virtual Room',
}

physicist_headers = {
    'p_hon':'Honorific',
    'p_name': 'Name',
    'p_topic': 'Topics',
    'p_email': 'Email',
    'p_school': 'School Level',
    'p_state': 'State',
    'p_time_zone': 'Time Zone',
    'comment': 'Additional Comments',
    'p_virt_room':'Virtual Room',
}

# Initialize lists for matched and unmatched records
# For Matched Groups
teachers_hon = []
physicists_hon = []

teachers_name = []
teachers_email = []
physicists_name = []
physicists_email = []
common_topic = []
topic_p = []
topic_t = []
timezone_p = []
timezone_t = []
school_t = []
school_p = []
science_level = []
location_p = []
location_t = []

num_class_t = []
class_time_t = []

# aps_p = []
comment_t = []
comment_p = []
# pronoun_t = []
# pronoun_p = []

virt_room_t = []
virt_room_p = []

# Lists for unmatched teachers
unmatched_teacher_hon = []
unmatched_teacher = []
email_unmatched_teacher = []

unmatched_teachers_topic_1 = []
unmatched_teachers_topic_2 = []
unmatched_teachers_topic_3 = []

unmatched_scilvl_1 = []
unmatched_scilvl_2 = []
unmatched_scilvl_3 = []

unmatched_class_time_1 =[]
unmatched_class_time_2 = []
unmatched_class_time_3 = []

reason = []

unmatched_timezone_t = []
unmatched_school_t = []
unmatched_location_t = []
unmatched_virt_room_t = []
unmatched_comment_t = []
# unmatched_pronoun_t = []

# Lists for unmatched physicists
unmatched_physicists_hon = []
unmatched_physicists = []
email_unmatched_physicists = []
unmatched_physicists_topic = []
unmatched_p_timezone = []
unmatched_p_school = []
unmatched_p_comment = []
unmatched_p_virt_room = []
unmatched_p_location = []

# Lists for future Teachers who got matched for their first topic and still have more
future_hon = []
future_name = []
future_email = []
future_state = []
future_time_zone = []
future_school = []
future_comment = []
future_virt_room = []

future_topic_2 = []
future_topic_3 = []

future_scilvl_2 = []
future_scilvl_3 = []

future_class_time_2 = []
future_class_time_3 = []


#-----
teachers_df  = teachers_df.fillna("BLANK")
physicists_df  = physicists_df.fillna("BLANK")


for _, teacher in teachers_df.iterrows():
    topics_1 = teacher[teacher_headers['topic_1']].split(', ')
    topics_2 = teacher[teacher_headers['topic_2']]
    topics_3 = teacher[teacher_headers['topic_3']]

    location = teacher[teacher_headers['state']]
    time_zone = teacher[teacher_headers['time_zone']]
    school = teacher[teacher_headers['school']]

    class_time_1 = teacher[teacher_headers['class_time_1']].split(', ')

    found_match = False# Flag to track if a match has been found
    is_unmatched = True  # Flag to track if teacher is unmatched overall

    for i, (topic_1, class_time) in enumerate(zip(topics_1, class_time_1)):
        matched_physicists = physicists_df[filter_by_column(physicists_df, physicist_headers['topic'], topic_1)]

        if matched_physicists.empty:
            reason_msg = "No Matching Topic"
            continue

        matched_physicists = matched_physicists.sort_values(by=physicist_headers['topic'], ascending=True)

        # First, try matching by state
        state_matched_physicists = matched_physicists[filter_by_column(matched_physicists, physicist_headers['state'], location)]

        if state_matched_physicists.empty:
            # If no state match, try matching by time zone
            time_zone_matched_physicists = matched_physicists[filter_by_column(matched_physicists, 'Time Zone', time_zone)]
            
            if time_zone_matched_physicists.empty:
                # No match by state or time zone
                reason_msg = "No Matching Location"
                continue  # Move to the next topic in topics_1

            else:
                # Match found by time zone, proceed to school check
                matched_physicists = time_zone_matched_physicists

        else:
            # Match found by state, proceed to school check
            matched_physicists = state_matched_physicists
        
        matched_physicists = matched_physicists.sort_values(by=physicist_headers['school'], ascending=True)
        matched_physicist = matched_physicists.iloc[0]

        if not filter_by_column(matched_physicists, physicist_headers['school'], school).any():
            reason_msg = "No Matching School Level"
            continue
                
        if topics_2 != "BLANK":
            append_future(teacher, 
                            future_hon,
                            future_name,
                            future_email,
                            future_state,
                            future_time_zone,
                            future_school,
                            future_comment,
                            future_virt_room,
                            future_topic_2,
                            future_topic_3,
                            future_scilvl_2,
                            future_scilvl_3,
                            future_class_time_2,
                            future_class_time_3,
                            teacher_headers)
 
        append_matched(teacher, matched_physicist, topic_1, class_time, teachers_hon, 
                        physicists_hon, 
                        teachers_name,
                        teachers_email, 
                        physicists_name, 
                        physicists_email, 
                        common_topic, 
                        topic_p, 
                        topic_t, 
                        timezone_p, 
                        timezone_t, 
                        school_t, 
                        school_p, 
                        science_level, 
                        location_p, 
                        location_t, 
                        num_class_t, 
                        class_time_t, 
                        comment_t, 
                        comment_p, 
                        virt_room_t, 
                        virt_room_p, teacher_headers, physicist_headers)
        physicists_df = physicists_df[physicists_df[physicist_headers['email']] != matched_physicist[physicist_headers['email']]]

        found_match = True  # A match has been found for this teacher, so we stop the loop
        is_unmatched = False  # Mark the teacher as matched
        break  # Exit the loop for topics_1 after finding a match
    # If no match is found for any topics, append teacher to the unmatched list only once
    if is_unmatched:
        append_unmatched_teacher(teacher, reason_msg , unmatched_teacher_hon,
                                unmatched_teacher,
                                email_unmatched_teacher,
                                unmatched_teachers_topic_1,
                                unmatched_teachers_topic_2,
                                unmatched_teachers_topic_3,
                                unmatched_scilvl_1,
                                unmatched_scilvl_2,
                                unmatched_scilvl_3,
                                unmatched_class_time_1,
                                unmatched_class_time_2,
                                unmatched_class_time_3,
                                unmatched_timezone_t,
                                unmatched_school_t,
                                unmatched_virt_room_t,
                                unmatched_comment_t,
                                unmatched_location_t,
                                reason,teacher_headers)

# After all matching is done, append any remaining physicists to the unmatched lists
if not physicists_df.empty:
    for _, physicist in physicists_df.iterrows():
        unmatched_physicists_hon.append(physicist[physicist_headers['hon']])
        unmatched_physicists.append(physicist[physicist_headers['name']])
        email_unmatched_physicists.append(physicist[physicist_headers['email']])
        unmatched_physicists_topic.append(physicist[physicist_headers['topic']])
        unmatched_p_timezone.append(physicist[physicist_headers['time_zone']])
        unmatched_p_location.append(physicist[physicist_headers['state']])
        unmatched_p_school.append(physicist[physicist_headers['school']])
        unmatched_p_comment.append(physicist[physicist_headers['comment']])
        unmatched_p_virt_room.append(physicist[physicist_headers['virt_room']])

# Prepare DataFrames from your lists

# Create the output file path if not already a full path
out_file = os.path.join(os.getcwd(), out_file)

# Diagnostic print statements
print(f"Saving to: {out_file}")


matched_df = pd.DataFrame({
    'Teacher_Honorific':teachers_hon,
    'Teacher_name': teachers_name,
    'Teacher_email': teachers_email,
    'Teacher Topic': topic_t,
    'Common Topics': common_topic,
    'Physicists Topic': topic_p,
    'Physicists_Honorific': physicists_hon,
    'Physicist_name': physicists_name,
    'Physicist_email': physicists_email,
    'Frequency of Class Requested': num_class_t,
    'Time selected for the Class': class_time_t,
    'Time Zone(T)': timezone_t,
    'State (T)':location_t,
    'School Level(T)': school_t,
    'Time Zone(P)': timezone_p,
    'State (P)': location_p,
    'School Level(P)': school_p,
    'Teacher Physics/Science class level': science_level,
    'Teacher Comment': comment_t,
    'Physicists Comment': comment_p
})

unmatched_teachers_df = pd.DataFrame({
    'Honorific': unmatched_teacher_hon,
    'Teachers Name': unmatched_teacher,
    'Email': email_unmatched_teacher,
    'Reason': reason,
    'Topic 1': unmatched_teachers_topic_1,
    'Topic 2': unmatched_teachers_topic_2,
    'Topic 3': unmatched_teachers_topic_3,
    'Teacher Physics/Science class level for Topic 1': unmatched_scilvl_1,
    'Teacher Physics/Science class level for Topic 2': unmatched_scilvl_2,
    'Teacher Physics/Science class level for Topic 3': unmatched_scilvl_3,
    'Topic Time 1': unmatched_class_time_1,
    'Topic Time 2': unmatched_class_time_2,
    'Topic Time 3': unmatched_class_time_3,

    'School Level': unmatched_school_t,
    'TimeZone': unmatched_timezone_t,
    'State': unmatched_location_t,
    'Virtual Room': unmatched_virt_room_t,
    'Comments': unmatched_comment_t
})

unmatched_physicists_df = pd.DataFrame({
    'Honorific': unmatched_physicists_hon,
    'Physicists Name': unmatched_physicists,
    'Email': email_unmatched_physicists,
    'Virtual Room': unmatched_p_virt_room,
    'Topic': unmatched_physicists_topic,
    'State' : unmatched_p_location,
    'Time Zone': unmatched_p_timezone,
    'School Level': unmatched_p_school,
    'Comments': unmatched_p_comment
})

future_teacher_df = pd.DataFrame({
    'Honorific': future_hon,
    'Teachers Name': future_name,
    'Email': future_email,

    'Topic 2': future_topic_2,
    'Topic 3': future_topic_3,

    'Teacher Physics/Science class level for Topic 2': future_scilvl_2,
    'Teacher Physics/Science class level for Topic 3': future_scilvl_3,

    'Topic Time 2': future_class_time_2,
    'Topic Time 3': future_class_time_3,

    'School Level': future_school,
    'TimeZone': future_time_zone,
    'State': future_state,
    'Virtual Room': future_virt_room,
    'Comments': future_comment
})

# Create a Pandas Excel writer using XlsxWriter as the engine
with pd.ExcelWriter(out_file, engine='xlsxwriter') as writer:
    matched_df.to_excel(writer, sheet_name='matched group', index=False)
    unmatched_teachers_df.to_excel(writer, sheet_name='unmatched teachers', index=False)
    unmatched_physicists_df.to_excel(writer, sheet_name='unmatched physicists', index=False)
    future_teacher_df.to_excel(writer, sheet_name='future teacher', index=False)

print('Excel file written successfully!\n')

