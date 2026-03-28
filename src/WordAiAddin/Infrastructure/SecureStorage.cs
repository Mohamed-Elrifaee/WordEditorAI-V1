using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using WordAiAddin.Models;

namespace WordAiAddin.Infrastructure;

public sealed class SecureStorage
{
    private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("WordAiAddin.OpenRouter");
    private readonly string _storageDirectory;

    public SecureStorage(string? storageDirectory = null)
    {
        _storageDirectory = ResolveStorageDirectory(storageDirectory);
        Directory.CreateDirectory(_storageDirectory);
    }

    public OperationResult SaveSecret(string secretName, string secretValue)
    {
        try
        {
            byte[] plainBytes = Encoding.UTF8.GetBytes(secretValue);
            byte[] protectedBytes = ProtectedData.Protect(plainBytes, Entropy, DataProtectionScope.CurrentUser);
            File.WriteAllBytes(GetSecretPath(secretName), protectedBytes);

            return CreateSuccess("Secret saved securely.");
        }
        catch (Exception exception)
        {
            return CreateFailure("The secret could not be stored securely.", exception);
        }
    }

    public OperationResult<string> LoadSecret(string secretName)
    {
        try
        {
            string path = GetSecretPath(secretName);
            if (!File.Exists(path))
            {
                return CreateFailure<string>("The requested secret is not configured.");
            }

            byte[] protectedBytes = File.ReadAllBytes(path);
            byte[] plainBytes = ProtectedData.Unprotect(protectedBytes, Entropy, DataProtectionScope.CurrentUser);
            string secretValue = Encoding.UTF8.GetString(plainBytes);
            return CreateSuccess(secretValue, "Secret loaded securely.");
        }
        catch (Exception exception)
        {
            return CreateFailure<string>("The stored secret could not be read securely.", exception);
        }
    }

    public OperationResult DeleteSecret(string secretName)
    {
        try
        {
            string path = GetSecretPath(secretName);
            if (File.Exists(path))
            {
                File.Delete(path);
            }

            return CreateSuccess("Secret removed.");
        }
        catch (Exception exception)
        {
            return CreateFailure("The stored secret could not be removed.", exception);
        }
    }

    private static string ResolveStorageDirectory(string? storageDirectory)
    {
        if (!string.IsNullOrWhiteSpace(storageDirectory))
        {
            return storageDirectory!;
        }

        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(localAppData, "WordAiAddin", "SecureStorage");
    }

    private string GetSecretPath(string secretName)
    {
        string safeName = secretName;
        foreach (char invalidCharacter in Path.GetInvalidFileNameChars())
        {
            safeName = safeName.Replace(invalidCharacter, '_');
        }

        return Path.Combine(_storageDirectory, safeName + ".bin");
    }

    private static OperationResult CreateFailure(string message, Exception exception)
    {
        return new OperationResult
        {
            Success = false,
            Message = message + " " + exception.Message
        };
    }

    private static OperationResult<T> CreateFailure<T>(string message, Exception? exception = null)
    {
        return new OperationResult<T>
        {
            Success = false,
            Message = exception == null ? message : message + " " + exception.Message
        };
    }

    private static OperationResult CreateSuccess(string message)
    {
        return new OperationResult
        {
            Success = true,
            Message = message
        };
    }

    private static OperationResult<T> CreateSuccess<T>(T data, string message)
    {
        return new OperationResult<T>
        {
            Success = true,
            Message = message,
            Data = data
        };
    }
}

