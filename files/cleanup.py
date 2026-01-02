import os

# List of files to be deleted
files_to_delete = [
    "employee_with_profile_profile_request.json",
    "employee_with_profile_employee_requests.json",
    "employee_with_profile.xlsx",
    "employee_with_profile_profile_requests.json"
]

def delete_files(file_list):
    for file_name in file_list:
        try:
            # Check if file exists
            if os.path.isfile(file_name):
                os.remove(file_name)
                print(f"Successfully deleted: {file_name}")
            else:
                print(f"File not found, skipping: {file_name}")
        except Exception as e:
            print(f"Error occurred while deleting {file_name}: {e}")

if __name__ == "__main__":
    delete_files(files_to_delete)
