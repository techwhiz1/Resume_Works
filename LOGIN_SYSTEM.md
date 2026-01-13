# Login System Documentation

## Overview

The application now includes a simple username-based login system that restricts which profiles each user can access.

## How It Works

1. **Login**: Users enter their username (e.g., `user_01`, `user_02`, `user_03`)
2. **Profile Filtering**: Based on the username, the system shows only allowed profiles
3. **Session Management**: Flask sessions maintain login state
4. **Default Selection**: The first profile in the user's allowed list is selected by default

## User to Profile Mapping

The mapping is configured via the `USER_PROFILE_MAPPING` environment variable as a JSON string:

```json
{
  "user_01": ["Michael_Hammonds"],
  "user_02": ["Mike_Fernandez"],
  "user_03": ["Kyle_Gantz"],
  "user_04": ["Michael_Hammonds", "Mike_Fernandez", "Kyle_Gantz"]
}
```

### Mapping Rules

- **Usernames**: Case-insensitive (e.g., `user_01`, `USER_01`, `User_01` all work)
- **Profile Names**: Must match folder names in the `profiles/` directory exactly
  - Use underscores: `Michael_Hammonds` not `Michael Hammonds`
  - Case-sensitive for profile names
- **Default Profile**: The first profile in the array is selected by default
- **Multiple Profiles**: Users can have access to multiple profiles (array)

## Example Mappings

### Single Profile Access
```json
{
  "user_01": ["Michael_Hammonds"],
  "user_02": ["Mike_Fernandez"],
  "user_03": ["Kyle_Gantz"]
}
```

### Multiple Profile Access
```json
{
  "user_04": ["Michael_Hammonds", "Mike_Fernandez", "Kyle_Gantz"]
}
```

### Complex Setup
```json
{
  "user_01": ["Michael_Hammonds"],
  "user_02": ["Mike_Fernandez"],
  "user_03": ["Kyle_Gantz"],
  "user_04": ["Michael_Hammonds", "Mike_Fernandez", "Kyle_Gantz"],
  "admin": ["Michael_Hammonds", "Mike_Fernandez", "Kyle_Gantz"]
}
```

## Setting Up User Mappings

### For Local Development

Create a `.env` file (if using python-dotenv) or set environment variables:

```bash
export USER_PROFILE_MAPPING='{"user_01": ["Michael_Hammonds"]}'
```

### For Cloud Run Deployment

Set the environment variable during deployment:

```bash
export USER_PROFILE_MAPPING='{"user_01": ["Michael_Hammonds"]}'

gcloud run deploy vertex-check \
  --image gcr.io/vertex-ai-for-search/vertex-check \
  --region us-central1 \
  --update-env-vars "USER_PROFILE_MAPPING=$USER_PROFILE_MAPPING"
```

Or update existing service:

```bash
gcloud run services update vertex-check \
  --region us-central1 \
  --update-env-vars "USER_PROFILE_MAPPING={\"user_01\": [\"Michael_Hammonds\"]}"
```

## Routes

- `/login` - Login page (GET/POST)
- `/logout` - Logout and clear session
- `/` - Main page (requires login)
- `/generate` - Generate resume (requires login)
- `/save` - Save resume (requires login)
- `/download` - Download resume (requires login)

## Security Notes

- **No Password**: This is a simple username-based system for access control, not security
- **Session-Based**: Uses Flask sessions (stored server-side)
- **Profile Validation**: All profile selections are validated against user's allowed list
- **Case-Insensitive Usernames**: Username matching is case-insensitive for convenience

## Troubleshooting

### User can't log in
- Check if username exists in `USER_PROFILE_MAPPING`
- Verify the JSON format is valid
- Check Cloud Run logs: `gcloud logging read "resource.type=cloud_run_revision AND resource.labels.service_name=vertex-check"`

### Wrong profiles showing
- Verify profile folder names match exactly (case-sensitive)
- Check `USER_PROFILE_MAPPING` environment variable
- Ensure profile folders exist in `profiles/` directory

### Default profile not working
- First profile in the user's array is selected by default
- If no profiles match, falls back to `DEFAULT_PERSON` constant

