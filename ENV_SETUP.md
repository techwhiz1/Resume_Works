# Environment Variables Setup for Cloud Run

## Important: Cloud Run doesn't use .env files!

Cloud Run services don't read `.env` files. Environment variables must be set during deployment or updated afterward.

## Required Environment Variables

1. **USER_PROFILE_MAPPING** (REQUIRED)
   - JSON string mapping usernames to allowed profile folders
   - Format: `{"user_01": ["Michael_Hammonds"], "user_02": ["Mike_Fernandez"], "user_03": ["Kyle_Gantz"]}`
   - Usernames are case-insensitive
   - Profile names must match folder names in the `profiles/` directory
   - First profile in list is selected by default
   - Example: `export USER_PROFILE_MAPPING='{"user_01": ["Michael_Hammonds"]}'`

2. **OPENAI_API_KEY** (optional but recommended)
   - Required for OpenAI API functionality
   - Get your key from: https://platform.openai.com/api-keys

3. **FLASK_SECRET_KEY** (optional)
   - Used for Flask session security
   - Defaults to "dev-secret" if not set
   - **Change this in production!**

4. **PORT** (automatic)
   - Set automatically by Cloud Run (default: 8080)
   - Don't set this manually

## Setting Environment Variables

### Option 1: Set before deployment

```bash
export OPENAI_API_KEY="your-openai-key-here"
export FLASK_SECRET_KEY="your-secret-key-here"
export USER_PROFILE_MAPPING='{"user_01": ["Michael_Hammonds"]}'

# Then deploy (the deploy script will pick them up)
python3 deploy.py
```

### Option 2: Set during deployment

```bash
gcloud run deploy vertex-check \
  --image gcr.io/vertex-ai-for-search/vertex-check \
  --region us-central1 \
  --set-env-vars "OPENAI_API_KEY=your-key,FLASK_SECRET_KEY=your-secret,USER_PROFILE_MAPPING={\"user_01\": [\"Michael_Hammonds\"]}"
```

### Option 3: Update after deployment

```bash
# Set the variables
export OPENAI_API_KEY="your-openai-key-here"
export FLASK_SECRET_KEY="your-secret-key-here"
export USER_PROFILE_MAPPING='{"user_01": ["Michael_Hammonds"]}'

# Run the update script
./set-env-vars.sh
```

Or manually:

```bash
gcloud run services update vertex-check \
  --region us-central1 \
  --update-env-vars "OPENAI_API_KEY=your-key,FLASK_SECRET_KEY=your-secret,USER_PROFILE_MAPPING={\"user_01\": [\"Michael_Hammonds\"]}"
```

## View Current Environment Variables

```bash
gcloud run services describe vertex-check \
  --region us-central1 \
  --format="value(spec.template.spec.containers[0].env)"
```

## Using Secret Manager (Recommended for Production)

For sensitive values like API keys, use Google Secret Manager:

```bash
# Create a secret
echo -n "your-openai-key" | gcloud secrets create openai-api-key --data-file=-

# Grant Cloud Run access
gcloud secrets add-iam-policy-binding openai-api-key \
  --member="serviceAccount:295037490706-compute@developer.gserviceaccount.com" \
  --role="roles/secretmanager.secretAccessor"

# Deploy with secret reference
gcloud run deploy vertex-check \
  --image gcr.io/vertex-ai-for-search/vertex-check \
  --region us-central1 \
  --update-secrets="OPENAI_API_KEY=openai-api-key:latest"
```


