# Login Instructions

## Valid Usernames

Based on your `.env` configuration, these usernames are valid:

- `user_01` → Can access: Michael_Hammonds
- `user_02` → Can access: Mike_Fernandez  
- `user_03` → Can access: Kyle_Gantz
- `user_04` → Can access: All profiles (Michael_Hammonds, Mike_Fernandez, Kyle_Gantz)

## Important Notes

1. **Use underscores, not hyphens or spaces**: `user_01` ✅ (NOT `user-01` or `user 01`)
2. **Case doesn't matter**: `user_01`, `USER_01`, `User_01` all work ✅
3. **Use zero before single digits**: `user_01` ✅ (NOT `user_1`)

## How to Login

1. Start the app: `python app.py`
2. Open browser: http://localhost:8007
3. You'll be redirected to `/login`
4. Enter one of the valid usernames above
5. Click "Log In"

## Troubleshooting

If login doesn't work:

1. Check the terminal output for debug messages
2. Visit http://localhost:8007/debug/mapping to see the current mapping
3. Verify your `.env` file has the correct format (no quotes around the JSON)
4. Make sure you're using the exact username format: `user_01`, `user_02`, `user_03`

## Test the Mapping

Run this to verify:
```bash
python3 -c "from app import USER_PROFILE_MAPPING; print('Available usernames:', list(USER_PROFILE_MAPPING.keys()))"
```
