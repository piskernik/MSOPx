using System;
using System.Collections.Generic;

namespace MSOPx.OpenProject
{
    public enum OpenProjectErrorKind
    {
        /// <summary>401: token missing, wrong or revoked.</summary>
        Authentication,

        /// <summary>403: the user lacks a permission.</summary>
        Permission,

        /// <summary>404. OpenProject also answers this way for objects the user may not see.</summary>
        NotFound,

        /// <summary>409: the lock version is outdated. Load again and compare again, never just retry.</summary>
        Conflict,

        /// <summary>422, see <see cref="OpenProjectException.Details"/>.</summary>
        Validation,

        /// <summary>
        /// No answer in time. A write may still have been carried out: search by GUID before creating again.
        /// </summary>
        Timeout,

        /// <summary>Server not reachable or connection lost. The same caution as for <see cref="Timeout"/> applies.</summary>
        Network,

        /// <summary>Any other error status.</summary>
        Server,

        /// <summary>The answer is not what the OpenProject API sends, for example a login page or a redirect.</summary>
        UnexpectedResponse,
    }

    /// <summary>The only exception of the client apart from cancellation. Never contains the token.</summary>
    public sealed class OpenProjectException : Exception
    {
        public OpenProjectException(OpenProjectErrorKind kind, string message, int? statusCode = null,
            IReadOnlyList<ErrorDetail>? details = null, Exception? inner = null)
            : base(message, inner)
        {
            Kind = kind;
            StatusCode = statusCode;
            Details = details ?? Array.Empty<ErrorDetail>();
        }

        public OpenProjectErrorKind Kind { get; }
        public int? StatusCode { get; }
        public IReadOnlyList<ErrorDetail> Details { get; }
    }

    public sealed class ErrorDetail
    {
        public ErrorDetail(string? attribute, string message)
        {
            Attribute = attribute;
            Message = message;
        }

        /// <summary>API name of the field, for example <c>subject</c>.</summary>
        public string? Attribute { get; }

        /// <summary>Text from OpenProject in the language of the user.</summary>
        public string Message { get; }
    }
}
